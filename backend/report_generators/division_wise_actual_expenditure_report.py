import os
import re
import time
from collections import defaultdict
from pathlib import Path

import openpyxl
import pandas as pd

from .report_generator import (
    _pay03_code_division,
    _pay03_find_source_data_sheet,
    clean_string,
    find_codes_file,
    read_codes,
    read_source_data,
    classify_transactions,
)

BASE_DIR = Path(__file__).resolve().parent.parent / "templates"
DEFAULT_TEMPLATE = BASE_DIR / "division-wise actual expenditure templete.xlsx"


def _normalize_key(value):
    text = clean_string(value)
    text = re.sub(r"\([^)]*\)", "", text)
    text = text.replace("&", " AND ")
    text = text.replace("/", " ")
    text = re.sub(r"[^A-Z0-9]+", "", text.upper())
    return text


def _safe_number(value, default=0.0):
    if value is None:
        return default
    try:
        return float(str(value).replace(",", "").strip())
    except (TypeError, ValueError):
        return default


def _display_date(report_date):
    if not report_date:
        return ""
    try:
        from datetime import datetime
        return datetime.strptime(report_date, "%Y-%m-%d").strftime("%d.%m.%Y")
    except Exception:
        return str(report_date)


def _read_pay03_division_totals(pay03_file):
    wb = openpyxl.load_workbook(pay03_file, data_only=True, read_only=True)
    try:
        source_ws, header_row = _pay03_find_source_data_sheet(wb)
        exact_map, code_map = _pay03_load_code_mapping()

        header_cols = {}
        for c in range(1, min(source_ws.max_column, 40) + 1):
            label = clean_string(source_ws.cell(header_row, c).value)
            if label:
                header_cols[_normalize_key(label)] = c

        def find_col(*aliases):
            for alias in aliases:
                key = _normalize_key(alias)
                if key in header_cols:
                    return header_cols[key]
            return None

        sanction_col = 1
        child_agency_col = 2
        child_limit_col = find_col("Child Expenditure Limit Assigned", "Child Expenditure Limit")
        success_col = find_col("Success", "Success(10)", "Success (10)")
        pending_col = find_col("Pending", "Pending(10)", "Pending (10)")
        reinit_col = find_col("Re-Initiated", "Re-initiated", "Reinitated")

        if child_limit_col is None or success_col is None or pending_col is None or reinit_col is None:
            return {}, defaultdict(float), defaultdict(int)

        records = []
        for row in source_ws.iter_rows(
            min_row=header_row + 2,
            max_row=source_ws.max_row,
            values_only=True,
        ):
            if not row or not row[0]:
                continue
            sanction = clean_string(row[sanction_col - 1])
            if not sanction:
                continue

            child_agency = clean_string(row[child_agency_col - 1] if child_agency_col - 1 < len(row) else "")
            if not child_agency or child_agency in {"-", "–", "—", "nan", "none", "null"}:
                continue

            try:
                limit = _safe_number(row[child_limit_col - 1] if child_limit_col - 1 < len(row) else None)
                success = _safe_number(row[success_col - 1] if success_col - 1 < len(row) else None)
                pending = _safe_number(row[pending_col - 1] if pending_col - 1 < len(row) else None)
                reinitiated = _safe_number(row[reinit_col - 1] if reinit_col - 1 < len(row) else None)
            except Exception:
                continue

            division = _pay03_code_division(sanction, exact_map, code_map)
            if not division:
                continue

            records.append({
                "sanction": sanction,
                "division": division,
                "limit": limit,
                "expenditure": success + pending + reinitiated,
                "child_agency": child_agency,
            })

        if not records:
            return {}, defaultdict(float), defaultdict(int)

        df = pd.DataFrame(records)
        division_totals = defaultdict(float)
        division_counts = defaultdict(int)
        for record in df.to_dict(orient="records"):
            division = clean_string(record["division"])
            if not division:
                continue
            division_totals[division] += float(record["expenditure"])
            division_counts[division] += 1

        return df, division_totals, division_counts
    finally:
        wb.close()


def _pay03_load_code_mapping():
    codes_file = find_codes_file()
    wb = openpyxl.load_workbook(codes_file, data_only=True, read_only=True)
    try:
        exact = {}
        code_map = {}

        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            for idx, row in enumerate(rows[:25]):
                normalized = {
                    re.sub(r"[^A-Z0-9]+", "", str(v).upper()): i
                    for i, v in enumerate(row)
                    if v is not None
                }
                if "SANCTIONNO" in normalized and "DIVISION" in normalized:
                    sanction_col = normalized["SANCTIONNO"]
                    division_col = normalized["DIVISION"]
                    for item in rows[idx + 1:]:
                        if sanction_col >= len(item) or division_col >= len(item):
                            continue
                        sanction = clean_string(item[sanction_col])
                        division = clean_string(item[division_col])
                        if sanction and division:
                            exact[sanction.upper()] = division
                    break

        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            for idx, row in enumerate(rows[:25]):
                normalized = {
                    re.sub(r"[^A-Z0-9]+", "", str(v).upper()): i
                    for i, v in enumerate(row)
                    if v is not None
                }
                if "CODE" in normalized and "DIVISIONS" in normalized:
                    code_col = normalized["CODE"]
                    division_col = normalized["DIVISIONS"]
                    for item in rows[idx + 1:]:
                        if code_col >= len(item) or division_col >= len(item):
                            continue
                        code = clean_string(item[code_col])
                        division = clean_string(item[division_col])
                        if code and division:
                            code_map[code.upper()] = division
                    break

        return exact, code_map
    finally:
        wb.close()


def _template_category_columns(ws):
    """
    Locate the existing template header dynamically.

    Category columns are every column after No. of Sanction and before
    the Grand Total column. No category names or fixed column count are
    hard-coded.
    """
    header_row = None

    for r in range(1, min(ws.max_row, 40) + 1):
        values = [
            clean_string(ws.cell(r, c).value)
            for c in range(1, ws.max_column + 1)
        ]
        normalized = [_normalize_key(v) for v in values]

        if "DIVISION" in normalized:
            if any("GRANDTOTAL" in value for value in normalized):
                header_row = r
                break

    if header_row is None:
        raise ValueError(
            "Could not locate the division template header row."
        )

    category_columns = []

    for c in range(4, ws.max_column + 1):
        label = clean_string(
            ws.cell(header_row, c).value
        )

        if not label:
            continue

        if _normalize_key(label) == "GRANDTOTAL":
            break

        category_columns.append((c, label))

    return header_row, category_columns


def _map_template_category(category_label, category_columns):
    if category_label is None:
        return None
    target = _normalize_key(category_label)
    for col, label in category_columns:
        if _normalize_key(label) == target:
            return col
        if target and _normalize_key(label) in target:
            return col
        if target in _normalize_key(label):
            return col
    return None


def _division_key(value):
    return _normalize_key(value).replace("AND", "")


def _account_code_key(value):
    text = clean_string(value)
    if not text:
        return ""

    text = text.replace(" ", "")
    code_match = re.search(r"(\d{10,}-\d{2})", text)
    if code_match:
        return code_match.group(1)

    compact = re.sub(r"[^0-9]+", "", text)
    if len(compact) >= 10:
        # Preserve the account-head format where possible. The first 13
        # digits are the main account code in the PFMS data; the final two
        # digits are the object/head suffix.
        if len(compact) >= 15:
            return f"{compact[:-2]}-{compact[-2:]}"
        return compact

    return _normalize_key(text)



def _normalize_sanction_key(value):
    """Normalize only formatting differences in sanction numbers."""
    text = clean_string(value)
    return re.sub(r"[^A-Z0-9]+", "", text.upper())


def _amount_key(value):
    """Stable numeric representation for the unique sanction key."""
    amount = _safe_number(value)
    if abs(amount - round(amount)) < 1e-9:
        return str(int(round(amount)))
    return f"{amount:.6f}".rstrip("0").rstrip(".")


def _make_unique_key(sanction, amount):
    return f"{clean_string(sanction)}|{_amount_key(amount)}"


def _pay03_header_columns(source_ws, header_row):
    """
    Pay-03 has a two-level header. Find columns dynamically from both
    header rows. For Success/Pending/Re-Initiated there are self and
    child-agency versions; the child version is the right-most match.
    """
    labels = []
    start = max(1, header_row - 1)
    end = min(source_ws.max_row, header_row + 1)

    for c in range(1, source_ws.max_column + 1):
        parts = []
        for r in range(start, end + 1):
            value = clean_string(source_ws.cell(r, c).value)
            if value:
                parts.append(value)
        labels.append(" ".join(parts))

    normalized = [_normalize_key(x) for x in labels]

    def first_match(*aliases):
        keys = [_normalize_key(a) for a in aliases]
        for key in keys:
            for idx, value in enumerate(normalized):
                if value == key or key in value:
                    return idx + 1
        return None

    def rightmost_match(*aliases):
        keys = [_normalize_key(a) for a in aliases]
        matches = []
        for idx, value in enumerate(normalized):
            if any(value == key or key in value for key in keys):
                matches.append(idx + 1)
        return max(matches) if matches else None

    return {
        "sanction": first_match("Assignment Sanction Number"),
        "child_agency": first_match(
            "Child Agency Name",
            "Child Agency",
            "Name of Child Agency",
        ),
        "limit": first_match(
            "Child Expenditure Limit Assigned",
            "Child Expenditure Limit",
        ),
        "success": rightmost_match(
            "Success",
            "Success (9)",
            "Success(9)",
        ),
        "pending": rightmost_match(
            "Pending",
            "Pending (10)",
            "Pending(10)",
        ),
        "reinitiated": rightmost_match(
            "Re-Initiated",
            "Re-initiated",
            "Reinitated",
            "Re Initiated",
        ),
    }


def _summarize_pay03_reconciliation(pay03_file):
    """
    Pay-03 aggregation rule:

    ONLY repeated occurrences of the same raw sanction number are summed.
    Different sanction numbers are never combined.

    For each unique sanction:
      Limit Assigned = SUM(duplicate Pay-03 rows)
      Success        = SUM(duplicate Pay-03 rows)
      Pending        = SUM(duplicate Pay-03 rows)
      Re-Initiated   = SUM(duplicate Pay-03 rows)

    Grand Total is ALWAYS recalculated as:
      Success + Pending + Re-Initiated

    Division is obtained using the existing dynamic Pay-03 code mapping.
    """
    wb = openpyxl.load_workbook(
        pay03_file,
        data_only=True,
        read_only=True,
    )
    try:
        source_ws, header_row = _pay03_find_source_data_sheet(wb)
        exact_map, code_map = _pay03_load_code_mapping()
        cols = _pay03_header_columns(source_ws, header_row)

        required = [
            "sanction",
            "limit",
            "success",
            "pending",
            "reinitiated",
        ]
        missing = [name for name in required if cols.get(name) is None]
        if missing:
            raise ValueError(
                "Could not locate Pay-03 columns dynamically: "
                + ", ".join(missing)
            )

        grouped = {}

        for row in source_ws.iter_rows(
            min_row=header_row + 1,
            max_row=source_ws.max_row,
            values_only=True,
        ):
            if not row:
                continue

            sanction = clean_string(
                row[cols["sanction"] - 1]
                if cols["sanction"] - 1 < len(row)
                else ""
            )
            if not sanction:
                continue

            limit_val = _safe_number(
                row[cols["limit"] - 1]
                if cols["limit"] - 1 < len(row)
                else None
            )
            success_val = _safe_number(
                row[cols["success"] - 1]
                if cols["success"] - 1 < len(row)
                else None
            )
            pending_val = _safe_number(
                row[cols["pending"] - 1]
                if cols["pending"] - 1 < len(row)
                else None
            )
            reinit_val = _safe_number(
                row[cols["reinitiated"] - 1]
                if cols["reinitiated"] - 1 < len(row)
                else None
            )
            child_agency = clean_string(
                row[cols["child_agency"] - 1]
                if cols.get("child_agency")
                and cols["child_agency"] - 1 < len(row)
                else ""
            )

            # The existing Pay-03 report counts only sanctions that have
            # a child agency. Keep the category-wise report on exactly the
            # same Pay-03 population. Do not count the five parent-only
            # sanctions that have no child-agency row.
            if not child_agency or child_agency in {
                "-", "–", "—", "nan", "none", "null"
            }:
                continue

            if sanction not in grouped:
                division = _pay03_code_division(
                    sanction,
                    exact_map,
                    code_map,
                )

                grouped[sanction] = {
                    "sanction_no": sanction,
                    "division": clean_string(division),
                    "agency_name": child_agency,
                    "limit_assigned": 0.0,
                    "success": 0.0,
                    "pending": 0.0,
                    "reinitiated": 0.0,
                    "grand_total": 0.0,
                    "balance": 0.0,
                    "unique_key": "",
                }

            record = grouped[sanction]

            if child_agency and not record["agency_name"]:
                record["agency_name"] = child_agency

            record["limit_assigned"] += limit_val
            record["success"] += success_val
            record["pending"] += pending_val
            record["reinitiated"] += reinit_val

        for record in grouped.values():
            record["grand_total"] = (
                record["success"]
                + record["pending"]
                + record["reinitiated"]
            )
            record["balance"] = (
                record["limit_assigned"]
                - record["grand_total"]
            )
            record["unique_key"] = _make_unique_key(
                record["sanction_no"],
                record["limit_assigned"],
            )
            record["normalized_sanction"] = _normalize_sanction_key(
                record["sanction_no"]
            )

        # The existing Pay-03 report uses mapped sanctions. Do not allow
        # unmapped sanctions to silently disappear from the category report.
        unmapped = [
            r["sanction_no"]
            for r in grouped.values()
            if not r["division"]
        ]
        if unmapped:
            raise ValueError(
                "Pay-03 division mapping is missing for "
                f"{len(unmapped)} sanction(s). First examples: "
                + ", ".join(unmapped[:10])
            )

        return grouped
    finally:
        wb.close()


def _pay01_sanctions_by_serial(pay01_file):
    workbook = openpyxl.load_workbook(
        pay01_file,
        data_only=True,
        read_only=True,
    )
    try:
        source_ws = None
        header_row = None
        serial_column = None

        for worksheet in workbook.worksheets:
            max_row = worksheet.max_row
            max_column = worksheet.max_column
            if max_row is None or max_column is None:
                worksheet.calculate_dimension(force=True)
                max_row = worksheet.max_row
                max_column = worksheet.max_column
            if max_row is None or max_column is None:
                continue

            for row_number in range(1, min(max_row, 40) + 1):
                headers = [
                    _normalize_key(worksheet.cell(row_number, column).value)
                    for column in range(1, max_column + 1)
                ]
                if "SRNO" in headers and "CREDITAMOUNT" in headers:
                    source_ws = worksheet
                    header_row = row_number
                    serial_column = headers.index("SRNO") + 1
                    break
            if source_ws is not None:
                break

        if source_ws is None:
            return {}

        current_sanction = ""
        sanctions_by_serial = {}
        for row in source_ws.iter_rows(
            min_row=header_row + 1,
            values_only=True,
        ):
            serial_value = row[serial_column - 1] if serial_column <= len(row) else None
            is_sanction_summary = any(
                _normalize_key(value).startswith("TOTALSANCTIONAMOUNT")
                for value in row
                if value is not None
            )
            if is_sanction_summary:
                current_sanction = clean_string(serial_value)
                continue

            serial_number = _safe_number(serial_value, default=None)
            if (
                current_sanction
                and serial_number is not None
                and serial_number.is_integer()
            ):
                sanctions_by_serial[int(serial_number)] = current_sanction

        return sanctions_by_serial
    finally:
        workbook.close()


def _summarize_pay01_reconciliation(pay01_file):
    """
    Pay-01 aggregation rule:

    ONLY repeated occurrences of the same sanction number are summed.
    Different sanction numbers are never combined.

    The category is resolved from the existing website classification
    logic; no category names are hard-coded here.
    """
    pay01_df = read_source_data(pay01_file)
    if pay01_df.empty:
        return {}

    sanctions_by_serial = _pay01_sanctions_by_serial(pay01_file)
    if sanctions_by_serial and "Sr. No." in pay01_df.columns:
        source_sanctions = pay01_df["Sr. No."].map(
            lambda value: sanctions_by_serial.get(
                int(_safe_number(value))
                if _safe_number(value).is_integer()
                else None
            )
        )
        matched_sanctions = source_sanctions.notna()
        pay01_df.loc[matched_sanctions, "_Sanction_No"] = source_sanctions[
            matched_sanctions
        ]

    # Existing project mapping supplies the dynamic category name.
    try:
        division_mapping, category_mapping_from_sanction, account_mapping, _ = (
            read_codes()
        )
        classified, _ = classify_transactions(
            pay01_df,
            division_mapping,
            category_mapping_from_sanction,
            account_mapping,
        )
    except Exception:
        classified = pay01_df.copy()

    if "_Sanction_No" not in classified.columns:
        raise ValueError("Pay-01 data does not contain _Sanction_No.")

    if "Credit Amount" not in classified.columns:
        raise ValueError("Pay-01 data does not contain Credit Amount.")

    classified["Credit Amount"] = pd.to_numeric(
        classified["Credit Amount"],
        errors="coerce",
    ).fillna(0)

    if "Final Category" not in classified.columns:
        classified["Final Category"] = ""

    grouped = {}

    for sanction, group in classified.groupby(
        "_Sanction_No",
        dropna=False,
    ):
        sanction = clean_string(sanction)
        if not sanction:
            continue

        credit_total = float(group["Credit Amount"].sum())

        account_heads_raw = []
        account_heads = []
        categories = []
        account_head_names = []
        ifd_values = []
        account_head_groups = {}

        # Keep the sanction-level aggregation required by the project,
        # but also retain a dynamic account-head-level aggregation. The
        # latter is needed only when one sanction contains more than one
        # account head and the Pay-03 limit matches exactly one of those
        # account-head totals. No account head is hard-coded.
        for row_index, source_row in group.iterrows():
            raw_head = clean_string(source_row.get("Account Head", ""))
            base_head = _account_code_key(raw_head)
            row_credit = _safe_number(source_row.get("Credit Amount", 0))

            if raw_head and raw_head not in account_heads_raw:
                account_heads_raw.append(raw_head)
            if base_head and base_head not in account_heads:
                account_heads.append(base_head)

            if base_head:
                subgroup = account_head_groups.setdefault(
                    base_head,
                    {
                        "credit_amount": 0.0,
                        "account_head_raw": [],
                        "account_head": base_head,
                        "account_head_name": [],
                        "category": [],
                        "ifd_number": [],
                    },
                )
                subgroup["credit_amount"] += row_credit

                if raw_head and raw_head not in subgroup["account_head_raw"]:
                    subgroup["account_head_raw"].append(raw_head)

                raw_name = clean_string(
                    source_row.get("Account Head Name", "")
                )
                if raw_name and raw_name not in subgroup["account_head_name"]:
                    subgroup["account_head_name"].append(raw_name)

                raw_category = clean_string(
                    source_row.get("Final Category", "")
                )
                if raw_category and raw_category not in subgroup["category"]:
                    subgroup["category"].append(raw_category)

                raw_ifd = clean_string(
                    source_row.get("_IFD_Number", "")
                )
                if raw_ifd and raw_ifd not in subgroup["ifd_number"]:
                    subgroup["ifd_number"].append(raw_ifd)

        for value in group["Final Category"].dropna().astype(str):
            value = clean_string(value)
            if value and value not in categories:
                categories.append(value)

        if "Account Head Name" in group.columns:
            for value in group["Account Head Name"].dropna().astype(str):
                value = clean_string(value)
                if value and value not in account_head_names:
                    account_head_names.append(value)

        if "_IFD_Number" in group.columns:
            for value in group["_IFD_Number"].dropna().astype(str):
                value = clean_string(value)
                if value and value not in ifd_values:
                    ifd_values.append(value)

        # Convert the subgroup lists to the same string representation used
        # by the sanction-level record.
        for subgroup in account_head_groups.values():
            subgroup["account_head_raw"] = "; ".join(
                subgroup["account_head_raw"]
            )
            subgroup["account_head_name"] = "; ".join(
                subgroup["account_head_name"]
            )
            subgroup["category"] = "; ".join(
                subgroup["category"]
            )
            subgroup["ifd_number"] = "; ".join(
                subgroup["ifd_number"]
            )
            subgroup["unique_key"] = _make_unique_key(
                sanction,
                subgroup["credit_amount"],
            )

        grouped[sanction] = {
            "sanction_no": sanction,
            "credit_amount": credit_total,
            "account_head_raw": "; ".join(account_heads_raw),
            "account_head": "; ".join(account_heads),
            "account_head_name": "; ".join(account_head_names),
            "category": "; ".join(categories),
            "ifd_number": "; ".join(ifd_values),
            "account_head_groups": account_head_groups,
            "unique_key": _make_unique_key(
                sanction,
                credit_total,
            ),
            "normalized_sanction": _normalize_sanction_key(sanction),
        }

    return grouped


def _resolve_pay01_for_pay03(pay03_record, pay01_map):
    """
    Resolve the Pay-01 account head for one Pay-03 sanction.

    Matching is based on the requested dynamic unique-key idea:

      Pay-03 unique key = sanction + summed Pay-03 limit
      Pay-01 unique key = sanction + summed Pay-01 credit

    The full sanction-level key is checked first. If one sanction contains
    multiple Pay-01 account heads, the same unique-key idea is then applied
    to each account-head subtotal. This lets the category be identified when
    one account-head subtotal exactly equals the Pay-03 limit. If there is
    only one account head for the sanction, that account head is used even
    when the sanction-level amounts differ; the Pay-03 expenditure remains
    unchanged and the amount difference is recorded as a mismatch.
    """
    sanction = pay03_record["sanction_no"]
    pay03_key = pay03_record["unique_key"]
    amount = float(pay03_record["limit_assigned"])

    # 1. Exact raw sanction + exact summed amount.
    exact = pay01_map.get(sanction)
    if exact and exact["unique_key"] == pay03_key:
        return exact, "Exact unique-key match"

    normalized = pay03_record["normalized_sanction"]

    # 2. Same sanction after formatting normalization, with the exact
    #    sanction-level summed amount.
    normalized_candidates = [
        record
        for record in pay01_map.values()
        if record["normalized_sanction"] == normalized
        and abs(float(record["credit_amount"]) - amount) < 0.01
    ]

    if len(normalized_candidates) == 1:
        return normalized_candidates[0], "Normalized unique-key match"

    # 3. If the sanction has multiple Pay-01 account heads, compare the
    #    Pay-03 unique amount with each account-head subtotal. This is still
    #    fully dynamic and uses no hard-coded category/account-head values.
    subgroup_candidates = []
    for record in pay01_map.values():
        if record["normalized_sanction"] != normalized:
            continue

        for subgroup in record.get("account_head_groups", {}).values():
            if abs(float(subgroup["credit_amount"]) - amount) < 0.01:
                resolved = dict(record)
                resolved.update(subgroup)
                # Keep the sanction-level Pay-01 unique key in the audit
                # field. The subgroup key is separately available here for
                # the matching status.
                resolved["sanction_level_unique_key"] = record["unique_key"]
                resolved["account_head_unique_key"] = subgroup["unique_key"]
                subgroup_candidates.append(resolved)

    if len(subgroup_candidates) == 1:
        return (
            subgroup_candidates[0],
            "Account-head unique-key match",
        )

    # 4. If exactly one account head exists for this sanction, it is the
    #    only dynamic category available. Use it for category allocation but
    #    retain the amount mismatch in Processed/Mismatched Data.
    sanction_candidates = [
        record
        for record in pay01_map.values()
        if record["normalized_sanction"] == normalized
    ]

    if len(sanction_candidates) == 1:
        record = sanction_candidates[0]
        groups = record.get("account_head_groups", {})
        if len(groups) == 1:
            subgroup = next(iter(groups.values()))
            resolved = dict(record)
            resolved.update(subgroup)
            resolved["sanction_level_unique_key"] = record["unique_key"]
            resolved["account_head_unique_key"] = subgroup["unique_key"]
            return (
                resolved,
                "Sanction matched; single account-head amount mismatch",
            )

    return None, "Pay-01 unique key not found"


def _append_reconciliation_sheets(template_wb, pay03_file, pay01_file):
    pay03_map = _summarize_pay03_reconciliation(pay03_file)
    pay01_map = _summarize_pay01_reconciliation(pay01_file)

    for sheet_name in ("Processed Data", "Mismatched Data"):
        if sheet_name in template_wb.sheetnames:
            del template_wb[sheet_name]

    processed_ws = template_wb.create_sheet("Processed Data")
    mismatched_ws = template_wb.create_sheet("Mismatched Data")

    headers = [
        "Sanction No",
        "Agency Name",
        "Division",
        "Unique Sanction Number (PAY03)",
        "Unique Sanction Number (PAY01)",
        "IFD Number",
        "Account Head Raw",
        "Account Head",
        "Account Head Name",
        "Category",
        "Limit Assigned",
        "Success",
        "Pending",
        "Re-Initiated",
        "Grand Total",
        "Balance",
        "Pay01 Credit Amount",
        "Unique Matched",
        "Match Status",
    ]

    for ws in (processed_ws, mismatched_ws):
        ws.append(headers)
        for idx in range(1, len(headers) + 1):
            ws.cell(1, idx).font = openpyxl.styles.Font(bold=True)
            ws.cell(1, idx).fill = openpyxl.styles.PatternFill(
                "solid",
                fgColor="D9EAF7",
            )

    processed_rows = []
    mismatched_rows = []

    for sanction, pay03_record in sorted(pay03_map.items()):
        pay01_record, match_status = _resolve_pay01_for_pay03(
            pay03_record,
            pay01_map,
        )

        exact_match = match_status in {
            "Exact unique-key match",
            "Normalized unique-key match",
        }

        unique_pay01 = (
            pay01_record.get("unique_key", "")
            if pay01_record
            else ""
        )

        row = [
            sanction,
            pay03_record.get("agency_name", ""),
            pay03_record.get("division", ""),
            pay03_record.get("unique_key", ""),
            unique_pay01,
            pay01_record.get("ifd_number", "") if pay01_record else "",
            pay01_record.get("account_head_raw", "") if pay01_record else "",
            pay01_record.get("account_head", "") if pay01_record else "",
            pay01_record.get("account_head_name", "") if pay01_record else "",
            pay01_record.get("category", "") if pay01_record else "",
            pay03_record.get("limit_assigned", 0.0),
            pay03_record.get("success", 0.0),
            pay03_record.get("pending", 0.0),
            pay03_record.get("reinitiated", 0.0),
            pay03_record.get("grand_total", 0.0),
            pay03_record.get("balance", 0.0),
            pay01_record.get("credit_amount", 0.0) if pay01_record else 0.0,
            "Yes" if exact_match else "No",
            match_status,
        ]

        # Every Pay-03 sanction is retained in Processed Data so its
        # total can always be reconciled to the existing Pay-03 report.
        processed_rows.append(row)

        if not exact_match:
            mismatched_rows.append(row)

    for row in processed_rows:
        processed_ws.append(row)
    for row in mismatched_rows:
        mismatched_ws.append(row)

    for ws in (processed_ws, mismatched_ws):
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "0.00"
        ws.freeze_panes = "A2"
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[
                openpyxl.utils.get_column_letter(col)
            ].width = 22
        ws.row_dimensions[1].height = 40


def _build_category_values(pay03_map, pay01_map, category_columns):
    """
    Put Pay-03 expenditure into categories.

    IMPORTANT:
    The value added to a category is NEVER Pay-01 Credit Amount.

    It is always the Pay-03 value:
        Success + Pending + Re-Initiated

    Pay-01 is used only to resolve the category/account head.
    """
    division_categories = defaultdict(lambda: defaultdict(float))
    division_totals = defaultdict(float)
    division_counts = defaultdict(int)
    unresolved = []

    # Template category lookup. Final Category comes from the existing
    # dynamic project mapping, so duplicate account codes such as -31
    # can still belong to different categories.
    def map_to_template_category(category):
        category = clean_string(category)
        if not category:
            return None

        target = _normalize_key(category)
        target_code = _account_code_key(category)

        for col, label in category_columns:
            label_key = _normalize_key(label)
            label_code = _account_code_key(label)

            # Account-head code is the dynamic category key. This is
            # important when Pay-01 supplies only the normalized code
            # (for example 3425602007601-31) while the template contains
            # the category name plus that code.
            if target_code and label_code and target_code == label_code:
                return label

            if target == label_key:
                return label
            if target and label_key in target:
                return label
            if target and target in label_key:
                return label

        return None

    for sanction, pay03_record in pay03_map.items():
        pay01_record, status = _resolve_pay01_for_pay03(
            pay03_record,
            pay01_map,
        )

        if pay01_record is None:
            unresolved.append(
                f"{sanction} ({status})"
            )
            continue

        # Some Pay-01 rows carry project titles or sanction labels in
        # Final Category. Those values are not template categories, so we
        # must fall back to the underlying account-head code(s) when the
        # template match is absent.
        candidates = []
        seen = set()

        for field in ("category", "account_head", "account_head_raw"):
            for value in str(pay01_record.get(field, "")).split(";"):
                cleaned = clean_string(value)
                if not cleaned:
                    continue
                if cleaned not in seen:
                    seen.add(cleaned)
                    candidates.append(cleaned)

        mapped_categories = []
        for category in candidates:
            mapped = map_to_template_category(category)
            if mapped and mapped not in mapped_categories:
                mapped_categories.append(mapped)

        if not mapped_categories:
            unresolved.append(
                f"{sanction} (category not found in template: "
                f"{pay01_record.get('category', '') or pay01_record.get('account_head', '')})"
            )
            continue

        if len(mapped_categories) > 1:
            unresolved.append(
                f"{sanction} (multiple categories for one unique sanction: "
                f"{'; '.join(mapped_categories)})"
            )
            continue

        category = mapped_categories[0]
        division = clean_string(pay03_record.get("division", ""))

        value = float(pay03_record["grand_total"])

        division_categories[division][category] += value
        division_totals[division] += value
        division_counts[division] += 1

    if unresolved:
        raise ValueError(
            "Could not resolve category for "
            f"{len(unresolved)} Pay-03 sanction(s). "
            "The category report was NOT generated because it would "
            "otherwise fail to exactly match Pay-03. Examples: "
            + " | ".join(unresolved[:15])
        )

    return division_categories, division_totals, division_counts




def _remove_external_workbook_links(workbook):
    """Remove stale external workbook links from the output workbook.

    The division-wise template can contain Excel external-link metadata from
    older source workbooks. Those links are not used by this report because
    all values are calculated in Python from the current Pay-01/Pay-03 files.
    Leaving the links in the generated XLSX makes Excel show a
    "repaired records: external formula reference" warning.
    """
    # Remove defined names created by Excel connections to external files.
    defined_names = getattr(workbook, "defined_names", None)
    if defined_names is not None:
        names_to_remove = []
        try:
            items = defined_names.items()
        except AttributeError:
            items = []

        for name, defined_name in items:
            attr_text = str(getattr(defined_name, "attr_text", "") or "")
            name_text = str(name or "")
            if (
                name_text.startswith("_xlcn.")
                or "[" in attr_text
                or "externalLink" in attr_text
            ):
                names_to_remove.append(name)

        for name in names_to_remove:
            try:
                del defined_names[name]
            except (KeyError, TypeError):
                pass

    # openpyxl writes the contents of this collection back as
    # xl/externalLinks/* parts and their relationships. Clear it so the
    # generated workbook contains no stale external-link package parts.
    if hasattr(workbook, "_external_links"):
        workbook._external_links = []



def _pay01_filtered_category_report(
    pay01_file,
    category_columns,
    division_names,
    bank_mode,
):
    """
    Build a category-wise Pay-01 payment section.

    Repeated occurrences of the SAME sanction number are aggregated by
    summing Credit Amount. Different sanction numbers are never combined.

    bank_mode:
      "blank"      -> Bank Name is blank only.
      "non_rbi"    -> Bank Name is neither blank nor Reserve Bank of India.

    The account-head/category is resolved dynamically from the existing
    project classification. No division, category, account code or amount
    is hard-coded here.
    """
    pay01_df = read_source_data(pay01_file)
    if pay01_df.empty:
        return defaultdict(lambda: defaultdict(float)), defaultdict(set)

    division_mapping, category_mapping_from_sanction, account_mapping, _ = read_codes()
    classified, _ = classify_transactions(
        pay01_df,
        division_mapping,
        category_mapping_from_sanction,
        account_mapping,
    )

    if "_Sanction_No" not in classified.columns:
        raise ValueError("Pay-01 data does not contain _Sanction_No.")
    if "Credit Amount" not in classified.columns:
        raise ValueError("Pay-01 data does not contain Credit Amount.")

    classified["Credit Amount"] = pd.to_numeric(
        classified["Credit Amount"], errors="coerce"
    ).fillna(0.0)

    division_col = (
        "Final Division" if "Final Division" in classified.columns
        else "DIVISION" if "DIVISION" in classified.columns
        else None
    )
    if division_col is None:
        raise ValueError("Pay-01 data does not contain a division field.")

    allowed = {
        _division_key(name): clean_string(name)
        for name in division_names
        if clean_string(name)
    }

    def bank_value(row):
        if "_Bank_Name" in row.index:
            return clean_string(row.get("_Bank_Name", ""))
        for name in ("Bank Name", "Bank_Name", "Bank"):
            if name in row.index:
                return clean_string(row.get(name, ""))
        return ""

    def bank_allowed(row):
        bank = bank_value(row)
        normalized_bank = re.sub(r"[^A-Z0-9]+", "", bank.upper())

        if bank_mode == "blank":
            return normalized_bank == ""

        # The supplied correct master report uses Non-CNA Direct Payment
        # for banks other than blank/RBI.
        if bank_mode == "non_rbi":
            return normalized_bank not in {"", "RBI", "RESERVEBANKOFINDIA"}

        if bank_mode == "rbi_or_blank":
            return normalized_bank in {"", "RBI", "RESERVEBANKOFINDIA"}

        return False

    def template_category(value):
        value = clean_string(value)
        if not value:
            return None

        value_key = _normalize_key(value)
        value_code = _account_code_key(value)

        for _col, label in category_columns:
            label_key = _normalize_key(label)
            label_code = _account_code_key(label)

            if value_code and label_code and value_code == label_code:
                return label
            if value_key == label_key:
                return label
            if value_key and (
                value_key in label_key or label_key in value_key
            ):
                return label

        return None

    division_categories = defaultdict(lambda: defaultdict(float))
    division_sanctions = defaultdict(set)

    # Filter the raw/classified Pay-01 transaction rows first. Then group by
    # sanction number + account-head category. This means repeated rows for
    # the same sanction are summed, while different sanctions remain separate.
    filtered = []

    for _, row in classified.iterrows():
        division = clean_string(row.get(division_col, ""))
        division_key = _division_key(division)
        if division_key not in allowed:
            continue
        if not bank_allowed(row):
            continue

        sanction = clean_string(row.get("_Sanction_No", ""))
        if not sanction:
            continue

        category = template_category(row.get("Final Category", ""))
        if category is None:
            category = template_category(row.get("Account Head", ""))
        if category is None:
            continue

        filtered.append({
            "sanction": sanction,
            "division": allowed[division_key],
            "category": category,
            "credit": float(row.get("Credit Amount", 0.0) or 0.0),
        })

    if not filtered:
        return division_categories, division_sanctions

    filtered_df = pd.DataFrame(filtered)

    # Only duplicate occurrences of the SAME sanction are summed. The
    # division/category are retained as dimensions; unrelated sanctions are
    # never merged together.
    grouped = (
        filtered_df
        .groupby(
            ["sanction", "division", "category"],
            dropna=False,
            as_index=False,
        )["credit"]
        .sum()
    )

    for record in grouped.to_dict(orient="records"):
        division = record["division"]
        category = record["category"]
        sanction = record["sanction"]
        division_categories[division][category] += float(record["credit"])
        division_sanctions[division].add(sanction)

    return division_categories, division_sanctions


def _clear_payment_sheet_data(ws, start_row):
    """Clear values from a copied template without changing its styles."""
    for r in range(start_row, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).value = None


def _create_payment_sheet(
    workbook,
    source_ws,
    title,
    pay01_file,
    payment_type,
):
    """Create one independent Pay-01 category sheet."""
    if title in workbook.sheetnames:
        del workbook[title]

    ws = workbook.copy_worksheet(source_ws)
    ws.title = title[:31]

    # The source sheet has already been populated with CNA/Pay-03 values.
    # Do NOT copy those values into these separate Pay-01 sections.
    # Keep the template formatting but clear all existing table values.
    header_row = 7
    _clear_payment_sheet_data(ws, header_row)

    ws["A3"] = title
    ws["A5"] = "Amount in Cr."
    ws["A6"] = title

    # Detect category columns from the original template header.
    # Clearing values above removed the header, so recover the labels from
    # the source worksheet, not from the copied/cleared sheet.
    _source_header_row, category_columns = _template_category_columns(source_ws)

    if payment_type == "scholarship":
        # Correct master-report rule: blank Bank Name.
        bank_mode = "blank"
    else:
        # Correct master-report rule: bank is neither blank nor RBI.
        bank_mode = "non_rbi"

    # Division order is read dynamically from the existing template.
    # No division names are hard-coded.
    template_divisions = []
    seen_template_divisions = set()
    for r in range(_source_header_row + 1, source_ws.max_row + 1):
        first = clean_string(source_ws.cell(r, 1).value)
        second = clean_string(source_ws.cell(r, 2).value)
        if "TOTAL" in _normalize_key(first) or "TOTAL" in _normalize_key(second):
            break
        if first and second:
            key = _division_key(second)
            if key not in seen_template_divisions:
                seen_template_divisions.add(key)
                template_divisions.append(second)

    division_categories, division_sanctions = _pay01_filtered_category_report(
        pay01_file,
        category_columns,
        template_divisions,
        bank_mode,
    )

    # Only divisions having records for this payment type are displayed.
    division_names = [
        division
        for division in template_divisions
        if division_sanctions.get(division)
    ]

    # Build a clean, compact section matching the existing template style.
    for c in range(1, ws.max_column + 1):
        ws.cell(header_row, c).value = None

    ws.cell(header_row, 1).value = "Sr.No."
    ws.cell(header_row, 2).value = "Division"
    ws.cell(header_row, 3).value = "No. of Sanction"

    for col, label in category_columns:
        ws.cell(header_row, col).value = label

    grand_col = ws.max_column
    ws.cell(header_row, grand_col).value = "Grand Total"

    # Remove any rows from the copied CNA table below the header by clearing
    # them; only rows needed by this payment type are populated.
    for r in range(header_row + 1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).value = None

    total_row = header_row + len(division_names) + 1
    grand_total = 0.0
    grand_count = 0

    for idx, division in enumerate(division_names, start=1):
        r = header_row + idx
        ws.cell(r, 1).value = idx
        ws.cell(r, 2).value = division
        ws.cell(r, 3).value = len(division_sanctions.get(division, set()))

        row_total = 0.0
        for col, label in category_columns:
            value = float(
                division_categories.get(division, {}).get(label, 0.0)
            )
            ws.cell(r, col).value = (
                round(value / 10_000_000.0, 4) if value else "-"
            )
            row_total += value

        ws.cell(r, grand_col).value = (
            round(row_total / 10_000_000.0, 4) if row_total else "-"
        )
        grand_total += row_total
        grand_count += len(division_sanctions.get(division, set()))

    ws.cell(total_row, 1).value = f"Total {title}"
    ws.cell(total_row, 3).value = int(grand_count)

    for col, label in category_columns:
        value = sum(
            division_categories.get(division, {}).get(label, 0.0)
            for division in division_names
        )
        ws.cell(total_row, col).value = (
            round(value / 10_000_000.0, 4) if value else 0
        )

    ws.cell(total_row, grand_col).value = (
        round(grand_total / 10_000_000.0, 4) if grand_total else 0
    )

    for r in range(header_row, total_row + 1):
        for c in range(3, grand_col + 1):
            ws.cell(r, c).number_format = "0.00"

    return ws


def _find_template_section(ws, section_title):
    """Find a report section and return its header row, data rows and total row."""
    target = _normalize_key(section_title)
    title_row = None
    for r in range(1, ws.max_row + 1):
        for c in range(1, min(ws.max_column, 3) + 1):
            if _normalize_key(ws.cell(r, c).value) == target:
                title_row = r
                break
        if title_row:
            break
    if title_row is None:
        raise ValueError(f"Template section not found: {section_title}")

    header_row = None
    for r in range(title_row + 1, min(ws.max_row, title_row + 5) + 1):
        if _normalize_key(ws.cell(r, 1).value) in {"SRNO", "SRTNO"} and _normalize_key(ws.cell(r, 2).value) == "DIVISION":
            header_row = r
            break
    if header_row is None:
        raise ValueError(f"Header row not found for section: {section_title}")

    total_row = None
    for r in range(header_row + 1, ws.max_row + 1):
        a = _normalize_key(ws.cell(r, 1).value)
        b = _normalize_key(ws.cell(r, 2).value)
        if "TOTAL" in a or "TOTAL" in b:
            total_row = r
            break
    if total_row is None:
        raise ValueError(f"Total row not found for section: {section_title}")

    division_rows = []
    for r in range(header_row + 1, total_row):
        division = clean_string(ws.cell(r, 2).value)
        if division:
            division_rows.append((r, division))

    return header_row, division_rows, total_row


def _pay01_category_limit_assigned(pay01_file, category_columns):
    """
    Build the Total Limit Assigned row from the existing Pay-01 report logic.

    IMPORTANT:
    The value required in the main report is the Pay-01 category-wise
    grand-total amount (the value before the "/" in the Pay-01 report),
    NOT the sanction-heading/limit amount from a raw Pay-01 heading row.

    Therefore:
      - repeated transaction rows for the same sanction are summed normally;
      - different sanctions are never combined;
      - the category is resolved dynamically from Pay-01 Account Head /
        Final Category;
      - the category totals must reproduce the category grand totals of
        the Pay-01 report.

    Example from the current Pay-01 report:
      GEN-GIA General = 390.63 Cr.
    The main report's Total Limit Assigned row must therefore show
    390.63 Cr. for GEN-GIA General as well.
    """
    pay01_df = read_source_data(pay01_file)
    if pay01_df.empty:
        return defaultdict(float)

    try:
        division_mapping, category_mapping_from_sanction, account_mapping, _ = (
            read_codes()
        )
        classified, _ = classify_transactions(
            pay01_df,
            division_mapping,
            category_mapping_from_sanction,
            account_mapping,
        )
    except Exception:
        classified = pay01_df.copy()

    if "Credit Amount" not in classified.columns:
        raise ValueError("Pay-01 data does not contain Credit Amount.")

    classified["Credit Amount"] = pd.to_numeric(
        classified["Credit Amount"],
        errors="coerce",
    ).fillna(0.0)

    def map_to_template_category(value):
        value = clean_string(value)
        if not value:
            return None

        value_key = _normalize_key(value)
        value_code = _account_code_key(value)

        for _col, label in category_columns:
            label_key = _normalize_key(label)
            label_code = _account_code_key(label)

            if value_code and label_code and value_code == label_code:
                return label

            if value_key == label_key:
                return label

            if value_key and (
                value_key in label_key or label_key in value_key
            ):
                return label

        return None

    category_totals = defaultdict(float)

    # Pay-01 report category totals are based on the credited transaction
    # amount. Do not read the sanction-heading amount here: that produces a
    # different number and is the source of the incorrect Total Limit
    # Assigned values.
    for _, row in classified.iterrows():
        category = map_to_template_category(
            row.get("Final Category", "")
        )

        if category is None:
            category = map_to_template_category(
                row.get("Account Head", "")
            )

        if category is None:
            continue

        category_totals[category] += _safe_number(
            row.get("Credit Amount", 0.0)
        )

    return category_totals


def _populate_pay01_section_on_template(
    ws,
    section_title,
    pay01_file,
    bank_mode,
):
    """Populate Scholarship/Non-CNA inside the existing single report sheet."""
    header_row, division_rows, total_row = _find_template_section(
        ws, section_title
    )

    _section_header_row, category_columns = _template_category_columns(ws)

    # Read categories directly from this section header so the code works
    # with any future template/category order.
    category_columns = []
    for c in range(4, ws.max_column + 1):
        label = clean_string(ws.cell(header_row, c).value)
        if label and _normalize_key(label) != "GRANDTOTAL":
            category_columns.append((c, label))

    division_names = [division for _, division in division_rows]
    division_categories, division_sanctions = _pay01_filtered_category_report(
        pay01_file,
        category_columns,
        division_names,
        bank_mode,
    )

    grand_total = 0.0
    grand_count = 0

    for row_no, division_name in division_rows:
        actual = next(
            (d for d in division_categories
             if _division_key(d) == _division_key(division_name)),
            None,
        )

        # Count is based on unique sanction numbers in the filtered Pay-01
        # data, independently of category matching.
        sanctions = division_sanctions.get(actual, set()) if actual else set()
        ws.cell(row_no, 3).value = int(len(sanctions))
        grand_count += len(sanctions)

        row_total = 0.0
        for col, label in category_columns:
            value = float(
                division_categories.get(actual, {}).get(label, 0.0)
                if actual else 0.0
            )
            ws.cell(row_no, col).value = round(value / 10_000_000.0, 4) if value else "-"
            row_total += value

        ws.cell(row_no, ws.max_column).value = round(row_total / 10_000_000.0, 4) if row_total else "-"
        grand_total += row_total

    ws.cell(total_row, 3).value = int(grand_count)
    for col, label in category_columns:
        value = sum(
            division_categories.get(d, {}).get(label, 0.0)
            for d in division_categories
        )
        value_cr = value / 10_000_000.0
        ws.cell(total_row, col).value = round(value_cr, 4) if abs(value_cr) > 1e-12 else "-"
    grand_total_cr = grand_total / 10_000_000.0
    ws.cell(total_row, ws.max_column).value = round(grand_total_cr, 4) if abs(grand_total_cr) > 1e-12 else "-"

    return {
        "count": grand_count,
        "total": grand_total,
        "categories": {
            label: sum(division_categories.get(d, {}).get(label, 0.0) for d in division_categories)
            for _col, label in category_columns
        },
    }

def generate_division_wise_actual_expenditure_report(
    pay03_file,
    pay01_file,
    output_file,
    financial_year,
    report_date,
):
    start = time.perf_counter()

    template_file = DEFAULT_TEMPLATE
    if not template_file.exists():
        raise FileNotFoundError(
            f"Division-wise actual expenditure template not found: "
            f"{template_file}"
        )

    template_wb = openpyxl.load_workbook(
        template_file,
        data_only=False,
    )
    template_ws = template_wb[template_wb.sheetnames[0]]

    display_date = _display_date(report_date)
    template_ws["A2"] = (
        f"FY: {financial_year} (Date:-{display_date})"
    )
    template_ws["A3"] = (
        "Division-wise Actual Expendtiture /  DBT Payment / "
        "Non-CNA Direct Payment"
    )
    template_ws["A5"] = "Amount in Cr."

    # ------------------------------------------------------------
    # 1. Read the two raw reports using the requested unique-sanction
    #    aggregation rule.
    # ------------------------------------------------------------
    pay03_map = _summarize_pay03_reconciliation(pay03_file)
    pay01_map = _summarize_pay01_reconciliation(pay01_file)

    if not pay03_map:
        raise ValueError("No valid Pay-03 sanction records found.")

    if not pay01_map:
        raise ValueError("No valid Pay-01 sanction records found.")

    # ------------------------------------------------------------
    # 2. Find the existing template categories dynamically.
    # ------------------------------------------------------------
    header_row, category_columns = _template_category_columns(
        template_ws
    )

    if not category_columns:
        raise ValueError(
            "No category columns were found in the division-wise "
            "actual expenditure template."
        )

    # ------------------------------------------------------------
    # 3. Resolve every Pay-03 sanction to a category using Pay-01.
    #    The amount written into the category is ALWAYS Pay-03:
    #       Success + Pending + Re-Initiated
    # ------------------------------------------------------------
    (
        division_categories,
        division_totals,
        _category_counts,
    ) = _build_category_values(
        pay03_map,
        pay01_map,
        category_columns,
    )

    # Sanction count MUST come directly from the unique Pay-03 sanctions.
    # It must not depend on category matching/account-head resolution.
    # Therefore every unique Pay-03 sanction is counted once in its
    # dynamically mapped division.
    division_counts = defaultdict(int)
    for pay03_record in pay03_map.values():
        division = clean_string(pay03_record.get("division", ""))
        if division:
            division_counts[division] += 1

    # ------------------------------------------------------------
    # 4. Locate division rows dynamically from the template.
    #    No division names or row numbers are hard-coded.
    # ------------------------------------------------------------
    division_cells = []
    total_rows = []

    # The Pay-03 category report is the CNA/RBI section of this existing
    # template. Locate that first section dynamically from the first
    # category header and stop at its first total row. This prevents the
    # same Pay-03 divisions from being copied into the later Scholarship
    # and Non-CNA sections, which are separate report types.
    first_total_row = None
    for r in range(header_row + 1, template_ws.max_row + 1):
        first_col = clean_string(template_ws.cell(r, 1).value)
        second_col = clean_string(template_ws.cell(r, 2).value)
        if "TOTAL" in _normalize_key(first_col) or "TOTAL" in _normalize_key(second_col):
            first_total_row = r
            break

    if first_total_row is None:
        raise ValueError(
            "Could not locate the total row for the Pay-03 RBI section."
        )

    total_rows = [first_total_row]

    for r in range(header_row + 1, first_total_row):
        division_name = clean_string(
            template_ws.cell(r, 2).value
        )
        serial_value = template_ws.cell(r, 1).value

        if division_name and serial_value is not None:
            division_cells.append((r, division_name))

    if not division_cells:
        raise ValueError(
            "Could not locate division rows in the Pay-03 RBI section."
        )

    # ------------------------------------------------------------
    # 5. Fill division-wise category values.
    # ------------------------------------------------------------
    for row_no, division_name in division_cells:

        actual_division = None
        for candidate in division_categories:
            if _division_key(candidate) == _division_key(
                division_name
            ):
                actual_division = candidate
                break

        # Clear category cells before writing.
        for col, _label in category_columns:
            template_ws.cell(row_no, col).value = 0

        if actual_division is None:
            template_ws.cell(row_no, 3).value = 0
            template_ws.cell(
                row_no,
                template_ws.max_column,
            ).value = 0
            continue

        # Unique sanction count from Pay-03, not Pay-01 rows.
        template_ws.cell(
            row_no,
            3,
        ).value = int(
            division_counts.get(actual_division, 0)
        )

        row_total = 0.0
        values = division_categories[actual_division]

        for col, label in category_columns:
            value = float(values.get(label, 0.0))

            # Crores, exactly like the existing report.
            value_cr = value / 10_000_000.0

            template_ws.cell(
                row_no,
                col,
            ).value = round(value_cr, 4) if abs(value_cr) > 1e-12 else "-"

            row_total += value

        # Grand Total is derived from the category columns and must
        # equal the existing Pay-03 Success+Pending+Re-Initiated total.
        expected = float(
            division_totals.get(actual_division, 0.0)
        )

        if abs(row_total - expected) > 0.01:
            raise AssertionError(
                f"Category total mismatch for division "
                f"'{division_name}': category={row_total}, "
                f"Pay03={expected}"
            )

        template_ws.cell(
            row_no,
            template_ws.max_column,
        ).value = round(
            row_total / 10_000_000.0,
            4,
        )

    # ------------------------------------------------------------
    # 6. Fill total row(s).
    # ------------------------------------------------------------
    total_pay03_sanctions = len(pay03_map)
    total_pay03_expenditure = sum(
        float(record["grand_total"])
        for record in pay03_map.values()
    )

    total_category_expenditure = sum(
        sum(values.values())
        for values in division_categories.values()
    )

    if abs(
        total_pay03_expenditure
        - total_category_expenditure
    ) > 0.01:
        raise AssertionError(
            "OVERALL CATEGORY RECONCILIATION FAILED: "
            f"Pay03={total_pay03_expenditure}, "
            f"Category={total_category_expenditure}"
        )

    # There can be more than one total row in some templates.
    for row_no in total_rows:
        template_ws.cell(
            row_no,
            3,
        ).value = total_pay03_sanctions

        for col, label in category_columns:
            total_value = sum(
                values.get(label, 0.0)
                for values in division_categories.values()
            )

            total_value_cr = total_value / 10_000_000.0
            template_ws.cell(
                row_no,
                col,
            ).value = round(total_value_cr, 4) if abs(total_value_cr) > 1e-12 else "-"

        total_value_cr = total_category_expenditure / 10_000_000.0
        template_ws.cell(
            row_no,
            template_ws.max_column,
        ).value = round(total_value_cr, 4) if abs(total_value_cr) > 1e-12 else "-"

    # ------------------------------------------------------------
    # 7. Final exact validations.
    # ------------------------------------------------------------
    report_sanction_count = sum(
        int(division_counts.get(d, 0))
        for d in division_counts
    )

    if report_sanction_count != total_pay03_sanctions:
        raise AssertionError(
            "SANCTION COUNT MISMATCH: "
            f"Pay03={total_pay03_sanctions}, "
            f"Category report={report_sanction_count}"
        )

    if abs(
        total_category_expenditure
        - total_pay03_expenditure
    ) > 0.01:
        raise AssertionError(
            "GRAND TOTAL MISMATCH: "
            f"Pay03={total_pay03_expenditure}, "
            f"Category report={total_category_expenditure}"
        )

    # ------------------------------------------------------------
    # 8. Formatting only; no values/categories are hard-coded.
    # ------------------------------------------------------------
    for r in range(
        header_row + 1,
        template_ws.max_row + 1,
    ):
        template_ws.cell(r, 3).number_format = "0"
        for c in range(4, template_ws.max_column + 1):
            cell = template_ws.cell(r, c)
            if isinstance(cell.value, (int, float)) and abs(float(cell.value)) < 1e-12:
                cell.value = "-"
            cell.number_format = "0.00"

    # ------------------------------------------------------------
    # 9. Fill Scholarship DBT and Non-CNA sections INSIDE THE SAME
    #    existing template sheet. Do not create separate report sheets.
    # ------------------------------------------------------------
    scholarship_result = _populate_pay01_section_on_template(
        template_ws,
        "Scholarship DBT Payment",
        pay01_file,
        "blank",
    )

    non_cna_result = _populate_pay01_section_on_template(
        template_ws,
        "Non-CNA Direct Payment",
        pay01_file,
        "non_rbi",
    )

    # Final combined section in the template. Category totals are the sum
    # of the three report sections. No category/amount is hard-coded.
    try:
        grand_row = next(
            r for r in range(1, template_ws.max_row + 1)
            if "GRANDTOTAL" in _normalize_key(template_ws.cell(r, 1).value)
        )
    except StopIteration:
        grand_row = None

    if grand_row is not None:
        # Find the total rows for the three sections.
        rbi_total_row = total_rows[0]
        _, _, scholarship_total_row = _find_template_section(
            template_ws, "Scholarship DBT Payment"
        )
        _, _, non_cna_total_row = _find_template_section(
            template_ws, "Non-CNA Direct Payment"
        )

        template_ws.cell(grand_row, 3).value = (
            _safe_number(template_ws.cell(rbi_total_row, 3).value)
            + _safe_number(template_ws.cell(scholarship_total_row, 3).value)
            + _safe_number(template_ws.cell(non_cna_total_row, 3).value)
        )

        for c in range(4, template_ws.max_column + 1):
            combined_value = (
                _safe_number(template_ws.cell(rbi_total_row, c).value)
                + _safe_number(template_ws.cell(scholarship_total_row, c).value)
                + _safe_number(template_ws.cell(non_cna_total_row, c).value)
            )
            template_ws.cell(grand_row, c).value = (
                round(combined_value, 4)
                if abs(combined_value) > 1e-12
                else "-"
            )

    # ------------------------------------------------------------
    # 10. Total Limit Assigned and Balance
    # ------------------------------------------------------------
    # Limit Assigned is derived dynamically from Pay-01 Sanction Amount
    # category-wise. Repeated transaction rows for the same sanction do
    # not multiply the sanction limit.
    limit_assigned_by_category = _pay01_category_limit_assigned(
        pay01_file,
        category_columns,
    )

    # Row 48 = Total Limit Assigned, Row 49 = Balance in the supplied
    # template. Locate them by their labels so future row movement does not
    # change the logic.
    limit_row = None
    balance_row = None
    for r in range(1, template_ws.max_row + 1):
        label = _normalize_key(template_ws.cell(r, 1).value)
        if label == "TOTALLIMITASSIGNED":
            limit_row = r
        elif label == "BALANCE":
            balance_row = r

    if limit_row is not None:
        # A:C is merged for this template row, so do not write to C.
        for col, label in category_columns:
            value = float(limit_assigned_by_category.get(label, 0.0)) / 10_000_000.0
            template_ws.cell(limit_row, col).value = (
                round(value, 4) if abs(value) > 1e-12 else "-"
            )
        total_limit = sum(limit_assigned_by_category.values()) / 10_000_000.0
        template_ws.cell(template_ws.cell(limit_row, 1).row, template_ws.max_column).value = (
            round(total_limit, 4) if abs(total_limit) > 1e-12 else "-"
        )

    if balance_row is not None:
        # A:C is merged for this template row, so do not write to C.
        grand_category_values = {}
        if grand_row is not None:
            for col, label in category_columns:
                grand_category_values[label] = _safe_number(
                    template_ws.cell(grand_row, col).value
                ) * 10_000_000.0

        balance_total = 0.0
        for col, label in category_columns:
            limit_value = float(limit_assigned_by_category.get(label, 0.0))
            expenditure_value = float(grand_category_values.get(label, 0.0))
            balance = (limit_value - expenditure_value) / 10_000_000.0
            balance_total += limit_value - expenditure_value
            template_ws.cell(balance_row, col).value = (
                round(balance, 4) if abs(balance) > 1e-12 else "-"
            )
        balance_total_cr = balance_total / 10_000_000.0
        template_ws.cell(balance_row, template_ws.max_column).value = (
            round(balance_total_cr, 4)
            if abs(balance_total_cr) > 1e-12
            else "-"
        )

    # ------------------------------------------------------------
    # 11. Audit sheets.
    # ------------------------------------------------------------
    _append_reconciliation_sheets(
        template_wb,
        pay03_file,
        pay01_file,
    )

    # Remove stale external references inherited from the Excel template
    # before saving. This prevents Excel from opening the generated report
    # with a "repaired records: external formula reference" warning.
    _remove_external_workbook_links(template_wb)

    template_wb.save(output_file)
    template_wb.close()

    elapsed = time.perf_counter() - start

    return {
        "report_type": "DIVISION_WISE_HTSA_03_CATEGORY",
        "generation_time_seconds": round(elapsed, 2),
        "output_file": str(output_file),
        "pay03_unique_sanctions": total_pay03_sanctions,
        "pay03_grand_total": total_pay03_expenditure,
        "category_grand_total": total_category_expenditure,
    }
