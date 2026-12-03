import re
import os
import shutil
import tempfile
from pathlib import Path
from copy import copy

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment

from .report_generator import (
    read_source_data,
    read_codes,
    classify_transactions,
    generate_pay03_report,
)
from .epms_pfms_report import (
    _load_codes as load_epms_codes,
    _prepare_epms,
    _prepare_pfms,
    _pending_epms_sanctions,
    _sanction_count,
)

BASE_DIR = Path(__file__).resolve().parent.parent / "templates"

TEMPLATE_CANDIDATES = [
    BASE_DIR / "full_overview_sheet_templete(3).xlsx",
    BASE_DIR / "full_overview_sheet_templete(2).xlsx",
    BASE_DIR / "full_overview_sheet_templete.xlsx",
]

FULL_OVERVIEW_TEMPLATE = next(
    (path for path in TEMPLATE_CANDIDATES if path.exists()),
    TEMPLATE_CANDIDATES[-1],
)
BUDGET_CANDIDATES = [
    BASE_DIR / "Budget updated(4).xlsx",
    BASE_DIR / "Budget updated.xlsx",
]
BUDGET_FILE = next(
    (path for path in BUDGET_CANDIDATES if path.exists()),
    BUDGET_CANDIDATES[-1],
)


def clean_text(value):
    if value is None:
        return ""

    return " ".join(
        str(value)
        .replace("\n", " ")
        .split()
    ).strip()


def normalize(value):
    return re.sub(
        r"[^A-Z0-9]+",
        "",
        clean_text(value).upper()
    )


def number(value):
    if value is None:
        return 0.0

    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()

    if not text:
        return 0.0

    text = (
        text
        .replace(",", "")
        .replace("₹", "")
        .strip()
    )

    if text in {"-", "–", "—"}:
        return 0.0

    try:
        return float(text)
    except Exception:
        return 0.0


def amount_cr(value):
    return number(value) / 10000000.0


def find_budget_sheet():
    if not BUDGET_FILE.exists():
        raise FileNotFoundError(
            f"Budget file not found: {BUDGET_FILE}"
        )

    wb = openpyxl.load_workbook(
        BUDGET_FILE,
        data_only=True,
        read_only=True
    )

    ws = wb[wb.sheetnames[0]]

    return wb, ws


def read_budget_data():
    wb, ws = find_budget_sheet()

    header_row = None
    division_column = None
    grand_total_row = None

    for r in range(1, min(ws.max_row, 20) + 1):
        values = [normalize(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        if "DIVISION" in values:
            header_row = r
            division_column = values.index("DIVISION") + 1
            break

    if header_row is None:
        wb.close()
        raise ValueError("Could not find DIVISION header in Budget updated.xlsx")

    headers = {c: clean_text(ws.cell(header_row, c).value) for c in range(1, ws.max_column + 1)}

    grand_total_column = None
    for c, value in headers.items():
        if "GRANDTOTAL" in normalize(value):
            grand_total_column = c
            break

    for r in range(header_row + 1, ws.max_row + 1):
        division_text = normalize(ws.cell(r, division_column).value)
        first_text = normalize(ws.cell(r, 1).value)
        if division_text == "GRANDTOTAL" or first_text == "GRANDTOTAL":
            grand_total_row = r
            break

    if grand_total_row is None:
        wb.close()
        raise ValueError("Grand Total row not found in Budget updated.xlsx")

    division_budgets = {}
    for r in range(header_row + 1, grand_total_row):
        division = clean_text(ws.cell(r, division_column).value)
        if not division:
            continue
        total = number(ws.cell(r, grand_total_column).value) if grand_total_column else 0.0
        if not total:
            total = sum(number(ws.cell(r, c).value) for c in range(division_column + 1, grand_total_column or ws.max_column + 1))
        division_budgets[division] = total

    category_budgets = {}
    category_headers = {}
    for c in range(division_column + 1, (grand_total_column or ws.max_column + 1)):
        header = clean_text(ws.cell(header_row, c).value)
        code = extract_account_code(header)
        if code:
            category_headers[code] = c
            category_budgets[code] = number(ws.cell(grand_total_row, c).value)

    scheme_budgets = {"central": {}, "other": {}}
    for r in range(1, ws.max_row + 1):
        left_scheme = clean_text(ws.cell(r, 2).value)
        left_budget = number(ws.cell(r, 3).value)
        right_scheme = clean_text(ws.cell(r, 5).value)
        right_budget = number(ws.cell(r, 6).value)
        if left_scheme and left_scheme.lower() not in {"scheme", "central sector schemes"}:
            scheme_budgets["central"][left_scheme] = left_budget
        if right_scheme and right_scheme.lower() not in {"scheme", "other central expenditure"}:
            scheme_budgets["other"][right_scheme] = right_budget

    wb.close()

    return {
        "division_budgets": division_budgets,
        "category_budgets": category_budgets,
        "scheme_budgets": scheme_budgets,
    }

def match_budget_division(
    template_name,
    budget_data
):
    target = normalize(template_name)

    for actual, value in budget_data.items():

        if normalize(actual) == target:
            return value

    aliases = {
        "STCB": "S&T Capacity Building (S&TCB)",
        "SANDTCB": "S&T Capacity Building (S&TCB)",
        "PRC": "PRC (incl. NSTMIS)",
        "NANO": "NAMD",
    }

    alias = aliases.get(target)

    if alias:

        for actual, value in budget_data.items():

            if normalize(actual) == normalize(alias):
                return value

    for actual, value in budget_data.items():

        actual_norm = normalize(actual)

        if (
            target
            and (
                target in actual_norm
                or actual_norm in target
            )
        ):
            return value

    return 0.0


def extract_account_code(header):
    match = re.search(
        r"\((\d{10,})-(\d+)\)",
        str(header or "")
    )

    if match:
        return (
            f"{match.group(1)}-"
            f"{match.group(2)}"
        )

    match = re.search(
        r"\((\d{10,})\)",
        str(header or "")
    )

    if match:
        return match.group(1)

    return ""


def get_template_categories(ws):
    categories = {}

    for c in range(
        7,
        23
    ):
        header = ws.cell(
            6,
            c
        ).value

        code = extract_account_code(
            header
        )

        if code:
            categories[c] = code

    return categories


def build_pfms_data(
    pfms_file
):
    transactions = read_source_data(
        pfms_file
    )

    (
        division_mapping,
        category_mapping,
        account_mapping,
        mapping_df,
    ) = read_codes()

    matched_transactions, unmatched_transactions = classify_transactions(
        transactions,
        division_mapping,
        category_mapping,
        account_mapping,
    )

    if not isinstance(matched_transactions, pd.DataFrame):
        raise TypeError(
            "classify_transactions() did not return a pandas DataFrame "
            "for matched transactions."
        )

    transactions = matched_transactions.copy()

    transactions["_Sanction_No"] = (
        transactions["_Sanction_No"]
        .astype(str)
        .str.strip()
    )

    transactions["Account Head"] = (
        transactions["Account Head"]
        .astype(str)
        .str.strip()
    )

    transactions["Credit Amount"] = pd.to_numeric(
        transactions["Credit Amount"],
        errors="coerce"
    ).fillna(0)

    transactions["Sanction Amount"] = pd.to_numeric(
        transactions.get(
            "Sanction Amount",
            0
        ),
        errors="coerce"
    ).fillna(0)

    return transactions


def fill_main_pfms_table(
    ws,
    transactions,
    division_budgets,
    category_budget_by_code=None
):
    category_columns = get_template_categories(ws)
    category_budget_by_code = category_budget_by_code or {}

    division_rows = {}

    for r in range(
        7,
        28
    ):

        division = clean_text(
            ws.cell(
                r,
                2
            ).value
        )

        if division:
            division_rows[
                division
            ] = r

    grouped = {}

    for division in division_rows:

        grouped[
            division
        ] = {
            "sanctions": set(),
            "paid_sanctions": set(),
            "sanction_amounts": {},
            "categories": {},
            "grand_total": 0.0,
        }

    # --------------------------------------------------------
    # Aggregate PFMS transactions
    # --------------------------------------------------------

    for _, row in transactions.iterrows():

        division = clean_text(
            row.get(
                "Final Division"
            )
        )

        if not division:
            continue

        target_row = None

        target_norm = normalize(
            division
        )

        for template_division, r in division_rows.items():

            if (
                normalize(template_division)
                == target_norm
            ):
                target_row = r
                break

            if (
                target_norm
                and normalize(template_division)
                in target_norm
            ):
                target_row = r
                break

            if (
                target_norm
                and target_norm
                in normalize(template_division)
            ):
                target_row = r
                break

        if target_row is None:
            continue

        template_division = clean_text(
            ws.cell(
                target_row,
                2
            ).value
        )

        sanction = clean_text(
            row.get(
                "_Sanction_No"
            )
        )

        if sanction:
            grouped[
                template_division
            ][
                "sanctions"
            ].add(
                sanction
            )

            sanction_amount = number(
                row.get(
                    "Sanction Amount"
                )
            )

            existing_sanction_amount = (
                grouped[
                    template_division
                ][
                    "sanction_amounts"
                ].get(
                    sanction,
                    0.0
                )
            )

            if sanction_amount > existing_sanction_amount:
                grouped[
                    template_division
                ][
                    "sanction_amounts"
                ][sanction] = sanction_amount

        credit = number(
            row.get(
                "Credit Amount"
            )
        )

        if sanction and credit > 0:
            grouped[
                template_division
            ][
                "paid_sanctions"
            ].add(
                sanction
            )

        grouped[
            template_division
        ][
            "grand_total"
        ] += amount_cr(
            credit
        )

        account_code = clean_text(
            row.get(
                "Account Code"
            )
        )

        if not account_code:

            account_head = clean_text(
                row.get(
                    "Account Head"
                )
            )

            account_code = (
                account_head.rsplit(
                    "-",
                    1
                )[0]
            )

        grouped[
            template_division
        ][
            "categories"
        ][account_code] = (
            grouped[
                template_division
            ][
                "categories"
            ].get(
                account_code,
                0.0
            )
            + amount_cr(credit)
        )

    total_budget = 0.0
    total_grand = 0.0
    total_sanctions = set()
    total_paid_sanctions = set()
    total_sanction_amounts = {}

    for division, r in division_rows.items():

        budget = match_budget_division(
            division,
            division_budgets
        )

        total_budget += budget

        ws.cell(
            r,
            3
        ).value = round(
            budget,
            2
        )

        data = grouped[
            division
        ]

        sanction_count = len(
            data["sanctions"]
        )

        epms_vetted_amount = (
            sum(
                data["sanction_amounts"].values()
            ) / 10000000.0
        )

        pfms_sanction_count = len(
            data["paid_sanctions"]
        )

        ws.cell(
            r,
            4
        ).value = sanction_count

        ws.cell(
            r,
            5
        ).value = round(
            epms_vetted_amount,
            2
        )

        ws.cell(
            r,
            6
        ).value = pfms_sanction_count

        for column, code in category_columns.items():

            value = data[
                "categories"
            ].get(
                code,
                0.0
            )

            cell = ws.cell(
                r,
                column
            )

            cell.value = (
                round(value, 2)
                if abs(value) > 1e-12
                else None
            )

        grand_total = data[
            "grand_total"
        ]

        ws.cell(
            r,
            23
        ).value = (
            round(grand_total, 2)
            if abs(grand_total) > 1e-12
            else None
        )

        balance = budget - grand_total

        ws.cell(
            r,
            24
        ).value = round(
            balance,
            2
        )

        total_grand += grand_total
        total_sanctions.update(
            data["sanctions"]
        )
        total_paid_sanctions.update(
            data["paid_sanctions"]
        )

        for sanction, sanction_amount in data[
            "sanction_amounts"
        ].items():
            previous = total_sanction_amounts.get(
                sanction,
                0.0
            )
            if sanction_amount > previous:
                total_sanction_amounts[
                    sanction
                ] = sanction_amount

    # --------------------------------------------------------
    # Grand Total row is row 27 in the supplied template.
    # Total Budget Allocation and Balance are rows 28 and 29.
    # --------------------------------------------------------

    set_cell_value_safe(
        ws,
        27,
        3,
        round(total_budget, 2),
    )

    set_cell_value_safe(
        ws,
        27,
        4,
        len(total_sanctions),
    )
    set_cell_value_safe(
        ws,
        27,
        5,
        round(
            sum(
                total_sanction_amounts.values()
            ) / 10000000.0,
            2,
        ),
    )
    set_cell_value_safe(
        ws,
        27,
        6,
        len(total_paid_sanctions),
    )
    for c in range(
        7,
        23
    ):

        total = 0.0

        for r in range(
            7,
            27
        ):

            total += number(
                ws.cell(
                    r,
                    c
                ).value
            )

        set_cell_value_safe(
            ws,
            27,
            c,
            round(total, 2) if abs(total) > 1e-12 else None,
        )

    set_cell_value_safe(
        ws,
        27,
        23,
        round(total_grand, 2),
    )

    set_cell_value_safe(
        ws,
        27,
        24,
        round(total_budget - total_grand, 2),
    )

    # --------------------------------------------------------
    # Budget and Balance rows in the supplied template are rows 28 and 29.
    # A28:F28 and A29:F29 are merged label cells, so only the value cells
    # beyond column F are written here.
    # --------------------------------------------------------

    for column, code in category_columns.items():
        budget_value = number(category_budget_by_code.get(code, 0.0))
        pfms_value = number(ws.cell(27, column).value)

        set_cell_value_safe(
            ws,
            28,
            column,
            round(budget_value, 2) if abs(budget_value) > 1e-12 else None,
        )
        balance_value = budget_value - pfms_value
        set_cell_value_safe(
            ws,
            29,
            column,
            round(balance_value, 2) if abs(balance_value) > 1e-12 else None,
        )

    set_cell_value_safe(ws, 28, 23, round(total_budget, 2))
    set_cell_value_safe(ws, 29, 23, round(total_budget - total_grand, 2))
    set_cell_value_safe(ws, 28, 24, None)
    set_cell_value_safe(ws, 29, 24, round(total_budget - total_grand, 2))

    return {
        "budget": total_budget,
        "grand_total": total_grand,
        "sanctions": len(total_sanctions),
        "epms_sanctions": len(total_sanctions),
        "epms_amount_cr": round(
            sum(
                total_sanction_amounts.values()
            ) / 10000000.0,
            2
        ),
        "pfms_sanctions": len(
            total_paid_sanctions
        ),
        "pfms_amount_cr": round(
            total_grand,
            2
        ),
    }


def read_scheme_report_summary(scheme_file):
    """
    Read a PFMS SanctionStatus scheme report.

    The Full Overview template expects the Limit to be the total of the
    scheme report's Credit Amount values, not the Sanction Amount values.
    The sanction count still comes from the summary rows, but the limit must
    be the actual credit total from the detailed entries.
    """
    if not scheme_file or not os.path.exists(scheme_file):
        return {
            "sanctions": 0,
            "limit_cr": 0.0,
        }

    raw = pd.read_excel(
        scheme_file,
        sheet_name=0,
        header=None,
    )

    if raw.empty:
        raise ValueError(
            f"Scheme report has an unexpected structure: {scheme_file}"
        )

    # Find the header row and the actual Credit Amount column.
    credit_col = None
    for idx in range(raw.shape[0]):
        row = raw.iloc[idx]
        for col_idx, value in enumerate(row):
            if isinstance(value, str) and "credit amount" in value.strip().lower():
                credit_col = col_idx
                break
        if credit_col is not None:
            header_row = idx
            break

    if credit_col is None:
        raise ValueError(
            f"Scheme report does not contain a Credit Amount column: {scheme_file}"
        )

    marker = raw.iloc[:, 2].astype(str).str.strip().str.lower()
    summary_rows = raw.loc[
        marker.str.contains(
            "total sanction amount (sanction wise)",
            na=False,
            regex=False,
        )
    ]

    sanction_amounts = {}
    for _, row in summary_rows.iterrows():
        sanction = clean_text(row.iloc[0])
        if not sanction:
            continue

        amount = number(row.iloc[11])
        if not amount:
            amount = number(row.iloc[12])

        if sanction not in sanction_amounts:
            sanction_amounts[sanction] = amount
        else:
            sanction_amounts[sanction] = max(
                sanction_amounts[sanction],
                amount,
            )

    credit_total = 0.0
    for _, row in raw.iloc[header_row + 1:].iterrows():
        amount = number(row.iloc[credit_col])
        if abs(amount) > 1e-9:
            credit_total += amount

    if abs(credit_total) <= 1e-9 and sanction_amounts:
        credit_total = sum(sanction_amounts.values())

    return {
        "sanctions": len(sanction_amounts),
        "limit_cr": round(
            credit_total / 10000000.0,
            2,
        ),
    }


def get_vigyan_dhara_grand_total(ws):
    for row in range(1, ws.max_row + 1):
        label = clean_text(ws.cell(row, 1).value)
        if normalize(label) == normalize("Grand Total"):
            sanction_value = ws.cell(row, 4).value
            limit_value = ws.cell(row, 23).value
            if sanction_value is None and ws.cell(row, 5).value is not None:
                sanction_value = ws.cell(row, 5).value
            if limit_value is None:
                limit_value = ws.cell(row, 24).value
            return {
                "sanctions": int(number(sanction_value)),
                "limit_cr": round(number(limit_value), 2),
            }

    return {
        "sanctions": 0,
        "limit_cr": 0.0,
    }


def fill_scheme_tables(
    ws,
    budget_data,
    scheme_files=None,
    pfms_transactions=None,
    pfms_summary=None,
):
    """
    Fill the exact scheme tables already present in the template.

    Actual template coordinates in the supplied workbook:
      - central sector table: columns J:N, rows 34:39
      - other central expenditure: columns P:T, rows 34:38

    Budget always comes from Budget updated.xlsx / Budget updated(4).xlsx.
    Sanction count and Limit come from the uploaded scheme report.
    Balance is calculated as Budget - Limit for the corresponding scheme.
    """
    scheme_files = scheme_files or {}
    scheme_budgets = budget_data.get("scheme_budgets", {})
    central_budgets = scheme_budgets.get("central", {})
    other_budgets = scheme_budgets.get("other", {})

    def find_budget(name, values):
        target = normalize(name)
        aliases = {
            "AI": "AIS",
            "AIS": "AI",
        }
        for actual, value in values.items():
            if normalize(actual) == target:
                return number(value)
        alias = aliases.get(target)
        if alias:
            for actual, value in values.items():
                if normalize(actual) == normalize(alias):
                    return number(value)
        return 0.0

    def fill_row(row, scheme_name, budget, summary, budget_col, sanction_col, limit_col, balance_col):
        limit_cr = summary.get("limit_cr", 0.0)
        balance = budget - limit_cr

        ws.cell(row, budget_col).value = round(budget, 2)
        ws.cell(row, sanction_col).value = int(summary.get("sanctions", 0))
        ws.cell(row, limit_col).value = round(limit_cr, 2)
        ws.cell(row, balance_col).value = round(balance, 2)

    # --------------------------------------------------------
    # Central Sector Schemes
    # J=Scheme, K=Budget, L=# of Sanction, M=Limit, N=Balance
    # --------------------------------------------------------
    for row in range(34, 40):
        scheme_name = clean_text(ws.cell(row, 10).value)
        if not scheme_name:
            continue

        budget = find_budget(scheme_name, central_budgets)

        if normalize(scheme_name) == normalize("Vigyan Dhara"):
            summary = get_vigyan_dhara_grand_total(ws)
        else:
            summary = read_scheme_report_summary(
                scheme_files.get(scheme_name)
            )

        fill_row(
            row,
            scheme_name,
            budget,
            summary,
            budget_col=11,
            sanction_col=12,
            limit_col=13,
            balance_col=14,
        )

    # --------------------------------------------------------
    # Other Central Expenditure
    # P=Scheme, Q=Budget, R=# of Sanction, S=Limit, T=Balance
    # --------------------------------------------------------
    for row in range(34, 39):
        scheme_name = clean_text(ws.cell(row, 16).value)
        if not scheme_name:
            continue

        budget = find_budget(scheme_name, other_budgets)
        summary = read_scheme_report_summary(
            scheme_files.get(scheme_name)
        )

        fill_row(
            row,
            scheme_name,
            budget,
            summary,
            budget_col=17,
            sanction_col=18,
            limit_col=19,
            balance_col=20,
        )


def fill_titles(
    ws,
    financial_year,
    report_date
):
    date_text = str(report_date or "")
    fy_text = str(financial_year or "")

    # Keep the template header structure intact and only populate the
    # workbook title cells that exist in the supplied template.
    ws["A1"] = "Data & Strategy Unit (DST-DSU)"
    ws["A2"] = f"FY:{fy_text}  (Date: {date_text})"


def set_cell_value_safe(ws, row, column, value):
    """
    Write to a worksheet cell even when the requested address is
    inside a merged range. OpenPyXL permits values only in the
    top-left cell of a merged range.
    """
    cell = ws.cell(row, column)

    if cell.__class__.__name__ == "MergedCell":
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                cell = ws.cell(
                    merged_range.min_row,
                    merged_range.min_col
                )
                break

    cell.value = value
    return cell


def fill_pay03_section(
    ws,
    pay03_file,
    agencies_mapped,
    financial_year,
    report_date
):
    """
    Reuse the existing PAY03 generator.

    The existing PAY03 code itself is NOT modified.
    """

    temp_output = Path(
        tempfile.mkstemp(
            suffix=".xlsx"
        )[1]
    )

    try:

        result = generate_pay03_report(
            source_file=pay03_file,
            output_file=str(
                temp_output
            ),
            financial_year=financial_year,
            report_date=report_date,
            agencies_mapped=agencies_mapped,
        )

        grand = result.get(
            "grand_total",
            {}
        )

        target_values = {
            33: agencies_mapped or 0,
            34: None,
            35: grand.get(
                "sanctions",
                0
            ),
            36: grand.get(
                "limit_assigned_cr",
                0
            ),
            37: grand.get(
                "success_pending_reinitiated_cr",
                0
            ),
            38: grand.get(
                "balance_cr",
                0
            ),
        }

        # Read the generated PAY03 workbook to get
        # the unique-agency count and preserve existing logic.
        pay03_wb = openpyxl.load_workbook(
            temp_output,
            data_only=True
        )

        pay03_ws = pay03_wb[
            result["sheet_name"]
        ]

        # Existing PAY03 lower summary values.
        unique_agencies = (
            pay03_ws["E27"].value
            if pay03_ws["E27"].value is not None
            else 0
        )

        target_values[34] = unique_agencies

        pay03_wb.close()

        for row, value in target_values.items():
            set_cell_value_safe(
                ws,
                row,
                7,
                value
            )

        return result

    finally:

        try:
            if temp_output.exists():
                temp_output.unlink()
        except Exception:
            pass




def _is_blank_bank(series):
    return (
        series.isna()
        | series.astype(str).str.strip().eq("")
        | series.astype(str).str.strip().str.lower().isin({"nan", "none", "null"})
    )


def _is_rbi_bank(series):
    normalized = (
        series.fillna("")
        .astype(str)
        .str.upper()
        .str.replace(r"[^A-Z0-9]", "", regex=True)
    )
    return normalized.eq("RESERVEBANKOFINDIA")


def _is_st_division(series):
    normalized = (
        series.fillna("")
        .astype(str)
        .str.upper()
        .str.replace(r"[^A-Z0-9]", "", regex=True)
    )
    return (
        normalized.str.contains("STCAPACITYBUILDING", regex=False)
        | normalized.eq("STCB")
        | normalized.str.contains("SCIENCEANDTECHNOLOGY", regex=False)
    )


def _find_loa_contribution_code(ws):
    """
    Find the account code used by the template's
    OTH-Contribution-(LOA) / Contributions column.

    This is read from the supplied template rather than hardcoded.
    """
    for row in range(1, min(ws.max_row, 10) + 1):
        for col in range(1, ws.max_column + 1):
            header = clean_text(ws.cell(row, col).value)
            if "contribut" not in header.lower():
                continue
            code = extract_account_code(header)
            if code:
                return code
    return ""


def calculate_cam_pay01_values(ws, transactions, pfms_summary, pay03_result):
    """
    Calculate the CAM (PAY-01 Report) block from the actual VD Pay-01 file.

    Rules implemented exactly as requested:
      1. Limit Assigned (PAO to CNA) = sum of Credit Amount across all rows.
      2. Scholarship (DBT) = Credit Amount where Division is S&T and Bank Name is blank.
      3. Other Contribution (LOA) = Credit Amount where Account Head ends with -32.
      4. SCSP/TSP/OTH ORE & OTH-FTE (DBT) = Credit Amount where Bank Name is blank
         and category is one of OTH-FTE / OTH-ORE / SCSP-ORE / TSP-ORE.
      5. Non-CNA Direct Payment = Credit Amount where Bank Name is neither blank nor RBI.

      Total DBT Payment = 2 + 3 + 4 + 5
      Total Limit Assigned = 1 - Total DBT Payment
      Total Expenditure = PAY03 Actual Expenditure + Total DBT Payment
    """
    if not isinstance(transactions, pd.DataFrame):
        raise TypeError("CAM calculation requires a pandas DataFrame.")

    data = transactions.copy()
    credit = pd.to_numeric(
        data.get("Credit Amount", 0),
        errors="coerce"
    ).fillna(0.0)

    bank = data.get("_Bank_Name", pd.Series("", index=data.index)).fillna("")
    division = data.get("Final Division", pd.Series("", index=data.index)).fillna("")
    category = data.get("Final Category", data.get("Category", pd.Series("", index=data.index))).fillna("")
    account_head = data.get("Account Head", pd.Series("", index=data.index)).fillna("")
    account_code = data.get("Account Code", pd.Series("", index=data.index)).fillna("")

    bank_text = bank.astype(str).str.strip()
    blank_bank = bank_text.eq("")
    rbi_bank = bank_text.str.upper().str.replace(r"[^A-Z0-9]", "", regex=True).eq("RESERVEBANKOFINDIA")
    st_division = (
        division.astype(str).str.strip().str.upper().str.replace(r"[^A-Z0-9]", "", regex=True)
        .str.contains("STCAPACITYBUILDING", regex=False)
        | division.astype(str).str.strip().str.upper().str.replace(r"[^A-Z0-9]", "", regex=True).eq("STCB")
    )

    source_account_codes = (
        account_code.astype(str)
        .str.strip()
        .str.upper()
    )

    scholarship_mask = (
        blank_bank
        & st_division
        & category.astype(str).str.strip().str.upper().str.endswith("-34")
    )
    scholarship_dbt_cr = credit[scholarship_mask].sum() / 10000000.0

    loa_mask = (
        blank_bank
        & source_account_codes.eq("3425602007601-32")
    )
    loa_contribution_cr = credit[loa_mask].sum() / 10000000.0

    scsp_tsp_mask = blank_bank & source_account_codes.isin(
        {
            "3425602007601-12",
            "3425602007601-49",
            "3425607891801-49",
            "3425607961901-49",
        }
    )
    scsp_tsp_oth_ore_fte_dbt_cr = credit[scsp_tsp_mask].sum() / 10000000.0

    non_cna_direct_mask = ~(blank_bank | rbi_bank)
    non_cna_direct_payment_cr = credit[non_cna_direct_mask].sum() / 10000000.0

    limit_assigned_cr = round(
        credit.sum() / 10000000.0,
        2,
    )

    total_dbt_cr = round(
        scholarship_dbt_cr
        + loa_contribution_cr
        + scsp_tsp_oth_ore_fte_dbt_cr
        + non_cna_direct_payment_cr,
        2,
    )

    total_limit_assigned_cr = round(
        limit_assigned_cr - total_dbt_cr,
        2,
    )

    pay03_grand = {}
    if isinstance(pay03_result, dict):
        pay03_grand = pay03_result.get("grand_total", {}) or {}

    actual_expenditure_cr = round(
        number(
            pay03_grand.get(
                "success_pending_reinitiated_cr",
                0.0
            )
        ),
        2,
    )

    total_expenditure_cr = round(
        actual_expenditure_cr + total_dbt_cr,
        2,
    )

    rbi_total_cr = round(
        credit[rbi_bank].sum() / 10000000.0,
        2,
    )

    return {
        "limit_assigned_cr": limit_assigned_cr,
        "scholarship_dbt_cr": round(scholarship_dbt_cr, 2),
        "loa_contribution_cr": round(loa_contribution_cr, 2),
        "scsp_tsp_oth_ore_fte_dbt_cr": round(scsp_tsp_oth_ore_fte_dbt_cr, 2),
        "non_cna_direct_payment_cr": round(non_cna_direct_payment_cr, 2),
        "total_dbt_payment_cr": total_dbt_cr,
        "total_limit_assigned_cr": total_limit_assigned_cr,
        "actual_expenditure_cr": actual_expenditure_cr,
        "total_expenditure_cr": total_expenditure_cr,
        "rbi_bank_credited_amount_cr": rbi_total_cr,
        "loa_account_code": "",
    }


def fill_cam_pay01_section(ws, cam_values):
    """
    Write the CAM (PAY-01 Report) values into the exact writable
    value column of the supplied Full Overview template.

    In the supplied template:
        A:G = merged labels
        H40:H47 = writable value cells
        I40:I46 = merged vertical CAM(PAY-01) label

    Therefore the labels and the vertical CAM cell are never overwritten.
    """
    row_values = {
        39: cam_values.get("limit_assigned_cr", 0.0),
        40: cam_values.get("scholarship_dbt_cr", 0.0),
        41: cam_values.get("loa_contribution_cr", 0.0),
        42: cam_values.get("scsp_tsp_oth_ore_fte_dbt_cr", 0.0),
        43: cam_values.get("non_cna_direct_payment_cr", 0.0),
        44: cam_values.get("total_dbt_payment_cr", 0.0),
        45: cam_values.get("total_limit_assigned_cr", 0.0),
        46: cam_values.get("total_expenditure_cr", 0.0),
    }

    for row, value in row_values.items():
        set_cell_value_safe(
            ws,
            row,
            7,
            round(number(value), 2)
        )


def fill_epms_pfms_summary(
    ws,
    pfms_summary
):
    """
    Fill only the existing 'e-PMS Booking vs PFMS Released'
    table in the supplied template.

        Values are derived from the uploaded PFMS Pay-01 source:
            e-PMS  -> unique sanction count and unique sanction amount
            PFMS   -> sanctions having positive credit and total credit
            Pending -> e-PMS minus PFMS
    Budget is the same total budget allocation for both modes.
    """
    mode_column = None
    budget_column = None
    sanction_column = None
    amount_column = None
    epms_row = None
    pfms_row = None
    pending_row = None

    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            value = normalize(
                ws.cell(row, col).value
            )

            if value == "MODE":
                mode_column = col
                header_row = row
                if normalize(ws.cell(row, col + 1).value) == "BUDGET":
                    budget_column = col + 1
                if normalize(ws.cell(row, col + 2).value) in {
                    "OFSANCTION",
                    "OFSANCTIONS",
                    "NOOFSANCTION",
                    "NOOFSANCTIONS",
                }:
                    sanction_column = col + 2
                if normalize(ws.cell(row, col + 3).value) in {
                    "AMTINCR",
                    "AMTINCR.",
                }:
                    amount_column = col + 3

    if mode_column is None:
        return

    for row in range(
        header_row + 1,
        min(ws.max_row, header_row + 6) + 1
    ):
        mode = normalize(
            ws.cell(row, mode_column).value
        )

        if mode == "EPMS":
            epms_row = row
        elif mode == "PFMS":
            pfms_row = row
        elif mode == "PENDING":
            pending_row = row

    if not all(
        value is not None
        for value in (
            budget_column,
            sanction_column,
            amount_column,
            epms_row,
            pfms_row,
            pending_row,
        )
    ):
        return

    budget = round(
        pfms_summary.get("budget", 0.0),
        2
    )

    epms_sanctions = int(
        pfms_summary.get(
            "epms_sanctions",
            0
        )
    )

    epms_amount = round(
        pfms_summary.get(
            "epms_amount_cr",
            0.0
        ),
        2
    )

    pfms_sanctions = int(
        pfms_summary.get(
            "pfms_sanctions",
            0
        )
    )

    pfms_amount = round(
        pfms_summary.get(
            "pfms_amount_cr",
            0.0
        ),
        2
    )

    pending_sanctions = int(
        pfms_summary.get(
            "pending_sanctions",
            epms_sanctions - pfms_sanctions,
        )
    )

    pending_amount = round(
        pfms_summary.get(
            "pending_amount_cr",
            epms_amount - pfms_amount,
        ),
        2,
    )

    values = {
        epms_row: (budget, epms_sanctions, epms_amount),
        pfms_row: (budget, pfms_sanctions, pfms_amount),
        pending_row: (None, pending_sanctions, pending_amount),
    }

    for row, (
        budget_value,
        sanction_value,
        amount_value,
    ) in values.items():

        set_cell_value_safe(
            ws,
            row,
            budget_column,
            budget_value
        )

        set_cell_value_safe(
            ws,
            row,
            sanction_column,
            sanction_value
        )

        set_cell_value_safe(
            ws,
            row,
            amount_column,
            amount_value
        )


def build_epms_pfms_overview_summary(
    epms_file,
    pfms_file,
    budget,
):
    """Build overview values from the same EPMS/PFMS source rules."""
    epms = _prepare_epms(epms_file, load_epms_codes())
    pfms = _prepare_pfms(pfms_file)

    if epms.empty:
        raise ValueError("No valid IFD numbers found in the e-PMS file.")
    if pfms.empty:
        raise ValueError("No valid sanctions found in the PFMS file.")

    pfms_positive = pfms[pfms["Credit"] > 0]
    pfms_sanctions = int(pfms.attrs.get("sanction_count", len(pfms_positive)))
    pfms_amount = float(pfms_positive["Credit"].sum())

    pending = _pending_epms_sanctions(epms, pfms)
    return {
        "budget": budget,
        "epms_sanctions": len(epms),
        "epms_amount_cr": round(
            epms["Vetting"].sum() / 10000000.0,
            2,
        ),
        "pfms_sanctions": pfms_sanctions,
        "pfms_amount_cr": round(pfms_amount / 10000000.0, 2),
        "pending_sanctions": _sanction_count(pending),
        "pending_amount_cr": round(
            pending["PendingAmount"].sum() / 10000000.0,
            2,
        ),
    }





def generate_full_overview_report(
    epms_file=None,
    pfms_file=None,
    pay03_file=None,
    output_file=None,
    financial_year=None,
    report_date=None,
    agencies_mapped=0,
    scheme_files=None,
    division_budgets=None,
    scheme_budgets=None,
):
    """
    Full Overview - Stage 1.

    Inputs:
        e-PMS Raw Excel (accepted for Full Overview processing)
        PFMS Pay-01 Excel
        PAY03 Excel
        Manual number of agencies mapped

    Output:
        Full Overview template with:
          - Main PFMS division table
          - PAY03 / HTSA-03 section
          - Vigyan Dhara scheme information
          - Scheme budgets from the frontend when provided,
            otherwise from Budget updated.xlsx

    Existing PAY01/PAY03/E-PMS vs PFMS generators are not modified.
    """

    if not os.path.exists(
        FULL_OVERVIEW_TEMPLATE
    ):
        raise FileNotFoundError(
            f"Full Overview template not found: "
            f"{FULL_OVERVIEW_TEMPLATE}"
        )

    if not epms_file or not os.path.exists(epms_file):
        raise FileNotFoundError(
            "The e-PMS Excel file is required for Full Overview."
        )

    if not pfms_file or not os.path.exists(pfms_file):
        raise FileNotFoundError(
            "The PFMS Excel file is required for Full Overview."
        )

    budget_data = read_budget_data()
    if isinstance(division_budgets, dict):
        normalized_division_overrides = {
            normalize(name): number(value)
            for name, value in division_budgets.items()
        }
        for division_name in budget_data["division_budgets"]:
            normalized_name = normalize(division_name)
            if normalized_name in normalized_division_overrides:
                budget_data["division_budgets"][division_name] = (
                    normalized_division_overrides[normalized_name]
                )

    if isinstance(scheme_budgets, dict):
        for group, budget_key in (
            ("central", "central"),
            ("other", "other"),
        ):
            overrides = scheme_budgets.get(group, {})
            if not isinstance(overrides, dict):
                continue

            normalized_overrides = {
                normalize(name): number(value)
                for name, value in overrides.items()
            }
            for scheme_name in budget_data["scheme_budgets"][budget_key]:
                normalized_name = normalize(scheme_name)
                if normalized_name in normalized_overrides:
                    budget_data["scheme_budgets"][budget_key][scheme_name] = (
                        normalized_overrides[normalized_name]
                    )

    transactions = build_pfms_data(
        pfms_file
    )

    wb = openpyxl.load_workbook(
        FULL_OVERVIEW_TEMPLATE
    )

    sheet_name = None
    if "overall_summary" in wb.sheetnames:
        sheet_name = "overall_summary"
    elif wb.sheetnames:
        sheet_name = wb.sheetnames[0]

    if sheet_name is None:
        wb.close()
        raise ValueError(
            "No worksheets were found in the Full Overview template."
        )

    ws = wb[sheet_name]
    ws.title = "full_overview_report"

    fill_titles(
        ws,
        financial_year,
        report_date
    )

    pfms_summary = fill_main_pfms_table(
        ws,
        transactions,
        budget_data[
            "division_budgets"
        ],
        budget_data[
            "category_budgets"
        ]
    )

    epms_pfms_summary = build_epms_pfms_overview_summary(
        epms_file,
        pfms_file,
        pfms_summary["budget"],
    )

    fill_epms_pfms_summary(
        ws,
        epms_pfms_summary
    )

    pay03_result = fill_pay03_section(
        ws,
        pay03_file,
        agencies_mapped,
        financial_year,
        report_date
    )

    cam_values = calculate_cam_pay01_values(
        ws,
        transactions,
        pfms_summary,
        pay03_result
    )

    fill_cam_pay01_section(
        ws,
        cam_values
    )

    fill_scheme_tables(
        ws,
        budget_data,
        scheme_files=scheme_files or {},
        pfms_transactions=transactions,
        pfms_summary=pfms_summary,
    )

    # --------------------------------------------------------
    # Preserve template formatting.
    # Only update values and number formats.
    # --------------------------------------------------------

    wb.save(
        output_file
    )

    wb.close()

    return {
        "success": True,
        "report_type": "FULL_OVERVIEW",
        "output_file": str(
            output_file
        ),
        "pfms": pfms_summary,
        "cam_pay01": cam_values,
    }