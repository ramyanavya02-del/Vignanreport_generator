from __future__ import annotations

import re
from copy import copy
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook

from .report_generator import (
    correct_ifd_number,
    preprocess_ifd_columns,
)


BASE_DIR = Path(__file__).resolve().parent.parent / "templates"
TEMPLATE_FILE = BASE_DIR / "e-PMS Booking templete.xlsx"
CODES_FILE = BASE_DIR / "codes.xlsx"
BUDGET_FILE = BASE_DIR / "Budget updated.xlsx"


DISPLAY_MAP = {
    "CEST": "Climate  Energy and Sustainable Technology (CEST)",
    "R&D SUPPORT": "R & D Infrastructure",
    "WISE KIRAN": "WISE KIRAN",
    "TTI": "Technology Translation and Innovation",
    "CSRI": "CSRI & SATYAM",
    "NANO": "Nano Mission",
    "NGP-NSDI": "NGP-NSDI",
    "ICD": "International Cooperation Division",
    "SHRI": "SHRI",
    "SEED": "Science for Equity Empowerment and Development (SEED)",
    "SSTP": "State S&T Program (SSTP)",
    "PCPM": "PCPM",
    "NCSTC": "NCSTC",
    "GLP": "Good Laboratory Practice",
    "S&T Capacity Building (S&TCB)": "S & T",
    "S & T": "S & T",
    "ADMIN": "ADMIN",
    "NSTMIS": "NSTMIS",
    "TRAINING": "TRAINING",
    "FFT": "FFT",
    "AI": "AI",
    "EXHIBITION & FAIRS": "EXHIBITION & FAIRS",
    "NSM": "NSM",
}


# Order used by the booking template/PDF. Any additional division found
# in the uploaded data is appended after these, rather than being dropped.
PROJECT_ORDER = [
    "R & D Infrastructure",
    "Climate  Energy and Sustainable Technology (CEST)",
    "WISE KIRAN",
    "Technology Translation and Innovation",
    "CSRI & SATYAM",
    "NGP-NSDI",
    "Science for Equity Empowerment and Development (SEED)",
    "International Cooperation Division",
    "SHRI",
    "PCPM",
    "State S&T Program (SSTP)",
    "Nano Mission",
    "NCSTC",
]

MEETING_ORDER = [
    "International Cooperation Division",
    "S & T",
    "WISE KIRAN",
    "Technology Translation and Innovation",
    "ADMIN",
    "PCPM",
    "Climate  Energy and Sustainable Technology (CEST)",
    "NSTMIS",
    "Good Laboratory Practice",
    "NGP-NSDI",
    "NCSTC",
    "TRAINING",
]


def _text(v: Any) -> str:
    if pd.isna(v):
        return ""
    return re.sub(r"\s+", " ", str(v).replace("\n", " ")).strip()


def _norm(v: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", _text(v).lower())


def _ifd_file_number(v: Any) -> str:
    """Return the numeric file number from the final IFD component."""
    parts = [part for part in re.split(r"[/\\]+", _text(v)) if part]
    if not parts:
        return ""

    digits = re.sub(r"[^0-9]", "", parts[-1])
    return digits.lstrip("0") or ("0" if digits else "")


def _find_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    exact = {_norm(c): c for c in df.columns}
    for candidate in candidates:
        if _norm(candidate) in exact:
            return exact[_norm(candidate)]

    for col in df.columns:
        nc = _norm(col)
        for candidate in candidates:
            n = _norm(candidate)
            if n and (n in nc or nc in n):
                return col
    return None


def _number(v: Any) -> float:
    if pd.isna(v):
        return 0.0
    s = str(v).replace(",", "").replace("₹", "").strip()
    return float(pd.to_numeric(s, errors="coerce") or 0.0)


def _read_epms(path: str) -> pd.DataFrame:
    df = pd.read_excel(path)
    if df.empty:
        raise ValueError("The e-PMS Excel file is empty.")

    required = [
        "Diary No.(General/Capital/Salary)",
        "Vetting Amt. (in INR)",
        "Project Type",
    ]
    if not all(_find_col(df, [x]) for x in required):
        raw = pd.read_excel(path, header=None)
        header = None
        for r in range(min(40, len(raw))):
            vals = [_norm(x) for x in raw.iloc[r].tolist()]
            if "diarynogeneralcapitalSalary".lower() in vals:
                header = r
                break
        if header is not None:
            df = pd.read_excel(path, header=header)

    return preprocess_ifd_columns(
        df,
        include_diary_columns=True,
    )


def _read_pfms(path: str) -> pd.DataFrame:
    raw = pd.read_excel(path, header=None)
    header = None
    for r in range(min(40, len(raw))):
        vals = [_norm(x) for x in raw.iloc[r].tolist()]
        if "ifdnumber" in vals and "creditamount" in vals:
            header = r
            break

    df = pd.read_excel(path, header=header) if header is not None else pd.read_excel(path)
    if df.empty:
        raise ValueError("The PFMS Excel file is empty.")
    return preprocess_ifd_columns(df)


def _load_codes() -> list[tuple[str, str]]:
    if not CODES_FILE.exists():
        raise FileNotFoundError(f"codes.xlsx not found: {CODES_FILE}")

    df = pd.read_excel(CODES_FILE)
    if len(df.columns) < 2:
        raise ValueError("codes.xlsx must have CODE and DIVISIONS columns.")

    pairs = []
    for _, row in df.iterrows():
        code = _text(row.iloc[0])
        division = _text(row.iloc[1])
        if code and division:
            pairs.append((code, division))

    # Longest first: e.g. DST/WIDUSHI is considered before WISE.
    return sorted(pairs, key=lambda x: len(_norm(x[0])), reverse=True)


def _code_matches(sanction_file: str, code: str) -> bool:
    """
    Match codes without false positives.

    Examples:
      DST/WISE-PDF/... -> WISE / WISE-PDF
      DST/INSPIREFellowship/... -> INSPIRE
      DST/INT/... -> INT
      Do NOT allow short code 'IC' to match the word 'SCIENCE'.
    """
    s = _text(sanction_file).upper()
    c = _text(code).upper()

    if not s or not c:
        return False

    # Full literal match for codes containing punctuation.
    if any(ch in c for ch in "/- &_."):
        return c in s

    # Exact token match.
    if re.search(rf"(?<![A-Z0-9]){re.escape(c)}(?![A-Z0-9])", s):
        return True

    # Prefix match for meaningful scheme codes (4+ chars).
    # This catches INSPIREFellowship, WISE-PDF, etc.
    if len(c) >= 4:
        parts = re.split(r"[/\s_\-]+", s)
        for part in parts:
            if part.startswith(c):
                return True

    return False


def _fallback_division(epms_division: str) -> str:
    """
    Used only when codes.xlsx has no matching code.
    The source e-PMS Division is retained; it is not a hardcoded amount/count.
    """
    d = _text(epms_division)
    aliases = {
        "INSPIRE": "S & T",
        "S&T Capacity Building": "S & T",
        "International Cooperation Division": "International Cooperation Division",
        "R & D Infrastructure": "R & D Infrastructure",
        "Climate Energy and Sustainable Technology (CEST)": "Climate  Energy and Sustainable Technology (CEST)",
        "Climate  Energy and Sustainable Technology (CEST)": "Climate  Energy and Sustainable Technology (CEST)",
        "Technology Translation and Innovation": "Technology Translation and Innovation",
        "CSRI & SATYAM": "CSRI & SATYAM",
        "Nano Mission": "Nano Mission",
        "State S&T Program (SSTP)": "State S&T Program (SSTP)",
        "WISE KIRAN": "WISE KIRAN",
        "Science for Equity Empowerment and Development (SEED)": "Science for Equity Empowerment and Development (SEED)",
        "SHRI": "SHRI",
        "PCPM": "PCPM",
        "NGP/NSDI": "NGP-NSDI",
        "NGP-NSDI": "NGP-NSDI",
        "NCSTC": "NCSTC",
        "Good Laboratory Practice": "Good Laboratory Practice",
        "ADMIN": "ADMIN",
        "NSTMIS": "NSTMIS",
    }
    return aliases.get(d, d)


def _classify(sanction_file: Any, source_division: Any, codes: list[tuple[str, str]]) -> str:
    sf = _text(sanction_file)

    for code, division in codes:
        if _code_matches(sf, code):
            return DISPLAY_MAP.get(division, division)

    return _fallback_division(source_division)


def _prepare_epms(path: str, codes: list[tuple[str, str]]) -> pd.DataFrame:
    df = _read_epms(path)

    ifd_col = _find_col(df, ["Diary No.(General/Capital/Salary)", "Diary No"])
    vet_col = _find_col(df, ["Vetting Amt. (in INR)", "Vetting Amt"])
    type_col = _find_col(df, ["Project Type"])
    sf_col = _find_col(df, ["Sanction File No."])
    div_col = _find_col(df, ["Division"])
    pfms_amount_col = _find_col(df, ["PFMS Amt (in INR)", "PFMS Amt"])

    missing = []
    for name, col in [
        ("Diary No.(General/Capital/Salary)", ifd_col),
        ("Vetting Amt. (in INR)", vet_col),
        ("Project Type", type_col),
    ]:
        if not col:
            missing.append(name)
    if missing:
        raise ValueError("e-PMS file is missing: " + ", ".join(missing))

    out = pd.DataFrame({
        "IFD": df[ifd_col].map(_text).map(correct_ifd_number),
        "Vetting": df[vet_col].map(_number).fillna(0.0),
        "ProjectType": df[type_col].map(_text),
        "SanctionFile": df[sf_col].map(_text) if sf_col else "",
        "SourceDivision": df[div_col].map(_text) if div_col else "",
        "PFMSAmount": (
            df[pfms_amount_col].map(_number)
            if pfms_amount_col else 0.0
        ),
    })

    # Zero and dash-only vetting amounts do not represent countable sanctions.
    out = out[out["IFD"].ne("") & out["Vetting"].ne(0)].copy()
    out["IFDFileNumber"] = out["IFD"].map(_ifd_file_number)
    out = out[out["IFDFileNumber"].ne("")].copy()

    # IMPORTANT: one IFD = one e-PMS sanction.
    # If the same IFD appears on several rows, do not count it repeatedly.
    # Vetting amount is normally repeated on duplicate rows, so retain the
    # maximum value for that IFD.
    out["Division"] = out.apply(
        lambda r: _classify(r["SanctionFile"], r["SourceDivision"], codes),
        axis=1,
    )

    grouped = (
        out.sort_values(["IFD", "Vetting"], ascending=[True, False])
        .groupby("IFD", as_index=False)
        .agg(
            Vetting=("Vetting", "first"),
            IFDFileNumber=("IFDFileNumber", "first"),
            ProjectType=("ProjectType", "first"),
            Division=("Division", "first"),
            SanctionFile=("SanctionFile", "first"),
            PFMSAmount=("PFMSAmount", "max"),
        )
    )

    return grouped


def _epms_vetting_total(path: str) -> float:
    """Return the raw e-PMS vetting total, including repeated source rows."""
    df = _read_epms(path)
    vet_col = _find_col(df, ["Vetting Amt. (in INR)", "Vetting Amt"])
    if not vet_col:
        raise ValueError("e-PMS file is missing: Vetting Amt. (in INR)")
    return float(df[vet_col].map(_number).sum())


def _epms_sanction_count(path: str) -> int:
    """Count unique e-PMS sanctions by IFD number."""
    df = _read_epms(path)
    ifd_col = _find_col(df, ["Diary No.(General/Capital/Salary)", "Diary No"])
    if not ifd_col:
        return 0
    corrected_ifds = (
        df[ifd_col]
        .map(_text)
        .map(correct_ifd_number)
        .replace("", pd.NA)
        .dropna()
    )
    return int(corrected_ifds.nunique())


def _prepare_pfms(path: str) -> pd.DataFrame:
    df = _read_pfms(path)

    ifd_col = _find_col(df, ["IFD Number"])
    credit_col = _find_col(df, ["Credit Amount"])
    if not ifd_col or not credit_col:
        raise ValueError("PFMS file must contain IFD Number and Credit Amount.")

    out = pd.DataFrame({
        "IFD": df[ifd_col].map(_text).map(correct_ifd_number),
        "Credit": df[credit_col].map(_number),
    })
    out = out[out["IFD"].ne("")].copy()
    out["IFDFileNumber"] = out["IFD"].map(_ifd_file_number)
    out = out[out["IFDFileNumber"].ne("")].copy()

    # PAY-01 identifies PFMS sanctions from the sanction heading in the
    # first source column. The heading is carried down to each transaction;
    # this preserves PAY-01's sanction count while summing all bank rows.
    sr_col = _find_col(df, ["Sr. No.", "Sr No"])
    if sr_col:
        sanction = df[sr_col].where(
            df[sr_col].astype(str).str.contains("/", na=False)
        ).ffill().map(_text)
        transaction = pd.to_numeric(df[sr_col], errors="coerce").notna()
        out["Sanction"] = sanction
        out = out.loc[
            transaction.loc[out.index].to_numpy()
            & out["Sanction"].ne("").to_numpy()
        ].copy()
        out = out[
            ~out["Sanction"].str.upper().str.startswith("TA/DA")
        ]
        sanction_count = int(out.loc[out["Credit"] > 0, "Sanction"].nunique())
        result = out.groupby("IFD", as_index=False).agg(
            Credit=("Credit", "sum"),
            IFDFileNumber=("IFDFileNumber", "first"),
        )
        result.attrs["sanction_count"] = sanction_count
        return result

    # Fallback for PFMS exports without sanction heading rows.
    result = out.groupby("IFD", as_index=False).agg(
        Credit=("Credit", "sum"),
        IFDFileNumber=("IFDFileNumber", "first"),
    )
    result.attrs["sanction_count"] = int(out.loc[out["Credit"] > 0, "IFD"].nunique())
    return result


def _pending_epms_sanctions(
    epms: pd.DataFrame,
    pfms: pd.DataFrame,
) -> pd.DataFrame:
    """Return e-PMS IFDs whose corrected IFD or full amount is unmatched."""
    credits = pfms.groupby("IFD")["Credit"].sum()
    pending = epms.copy()
    pending["Credit"] = pending["IFD"].map(credits).fillna(0.0)
    pending["PendingAmount"] = (
        pending["Vetting"] - pending["Credit"]
    ).clip(lower=0).round(2)
    return pending[
        pending["Vetting"].round(2).ne(pending["Credit"].round(2))
    ].copy()


def _sanction_count(data: pd.DataFrame) -> int:
    """Count distinct pending sanction files, falling back to IFD if absent."""
    if data.empty:
        return 0

    sanction_keys = data["SanctionFile"].map(_text)
    sanction_keys = sanction_keys.where(
        sanction_keys.ne(""),
        data["IFD"].map(_text),
    )
    return int(sanction_keys.nunique())


def _budget_allocation() -> float:
    raw = pd.read_excel(BUDGET_FILE, header=None)

    # Locate the header containing DIVISION and Grand Total.
    header_row = None
    grand_col = None

    for r in range(min(20, len(raw))):
        vals = [_text(x) for x in raw.iloc[r].tolist()]
        if any(_norm(x) == "division" for x in vals):
            header_row = r
            for c, v in enumerate(vals):
                if _norm(v) == "grandtotal":
                    grand_col = c
                    break
            break

    if header_row is None or grand_col is None:
        raise ValueError("Could not locate Grand Total in Budget updated.xlsx.")

    for r in range(header_row + 1, len(raw)):
        first_values = [_norm(raw.iloc[r, c]) for c in range(min(3, raw.shape[1]))]
        if "grandtotal" in first_values:
            value = pd.to_numeric(raw.iloc[r, grand_col], errors="coerce")
            if pd.notna(value):
                return float(value)

    raise ValueError("Budget Grand Total was not found.")


def _ordered_divisions(data: pd.DataFrame, preferred: list[str]) -> list[str]:
    present = [
        x for x in data["Division"].dropna().astype(str).unique()
        if _text(x)
    ]

    result = [x for x in preferred if x in present]
    extras = sorted([x for x in present if x not in result])
    return result + extras


def _copy_row_style(ws, source_row: int, target_row: int):
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height

    for c in range(1, ws.max_column + 1):
        src = ws.cell(source_row, c)
        dst = ws.cell(target_row, c)

        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.protection:
            dst.protection = copy(src.protection)


def _resize_section(ws, start_row: int, total_row: int, required_rows: int) -> int:
    """
    Resize the division table while retaining template formatting.

    Returns the new Grand Total row.
    """
    existing_rows = total_row - start_row

    if required_rows > existing_rows:
        source_style_row = total_row - 1
        ws.insert_rows(total_row, amount=required_rows - existing_rows)
        for r in range(total_row, total_row + required_rows - existing_rows):
            _copy_row_style(ws, source_style_row, r)

    elif required_rows < existing_rows:
        ws.delete_rows(
            start_row + required_rows,
            existing_rows - required_rows,
        )

    return start_row + required_rows


def _unmerge_dynamic_area(ws, start_row: int, end_row: int):
    """Remove stale template merges from dynamically resized rows."""
    for rng in list(ws.merged_cells.ranges):
        text = str(rng)
        m = re.match(r"A(\d+):([BD])?(\d+)", text)
        if not m:
            continue
        r1 = int(m.group(1))
        r2 = int(m.group(3))
        if r1 == r2 and start_row <= r1 <= end_row:
            if text.startswith("A") and (text.endswith(":B" + str(r1)) or text.endswith(":D" + str(r1))):
                ws.unmerge_cells(text)


def _write_section(
    ws,
    start_row: int,
    total_row: int,
    divisions: list[str],
    data: pd.DataFrame,
) -> tuple[int, float, int]:
    total_row_styles = [
        copy(ws.cell(total_row, column)._style)
        for column in range(1, ws.max_column + 1)
    ]
    total_row_height = ws.row_dimensions[total_row].height

    new_total_row = _resize_section(
        ws, start_row, total_row, len(divisions)
    )

    for column, style in enumerate(total_row_styles, start=1):
        ws.cell(new_total_row, column)._style = copy(style)
    ws.row_dimensions[new_total_row].height = total_row_height

    # Clear stale merges created by row insertion/deletion BEFORE writing
    # division values.
    _unmerge_dynamic_area(ws, start_row, new_total_row)

    total_count = 0
    total_amount = 0.0

    for idx, division in enumerate(divisions, start=1):
        row = start_row + idx - 1
        subset = data[data["Division"] == division]

        count_key = subset["IFD"].where(
            subset["ProjectType"].str.strip().str.lower().eq("projects"),
            subset["SanctionFile"].where(
                subset["SanctionFile"].ne(""), subset["IFD"]
            ),
        )
        count = int(count_key.nunique())
        amount = float(subset["Vetting"].sum())

        ws.cell(row, 1).value = idx
        ws.cell(row, 2).value = division
        ws.cell(row, 3).value = count
        ws.cell(row, 4).value = round(amount / 10_000_000, 2)

        total_count += count
        total_amount += amount

    ws.cell(new_total_row, 1).value = "Grand Total"
    ws.cell(new_total_row, 3).value = total_count
    ws.cell(new_total_row, 4).value = round(total_amount / 10_000_000, 2)

    # Align ONLY the Grand Total label across columns A:B.
    # This fixes the clipping caused by the narrow Sr.No. column A.
    # No other report/table alignment is changed.
    from openpyxl.styles import Alignment

    grand_total_a = ws.cell(new_total_row, 1)
    grand_total_b = ws.cell(new_total_row, 2)

    # Preserve the Grand Total row's existing appearance before merging A:B.
    if grand_total_b.fill:
        grand_total_a.fill = copy(grand_total_b.fill)
    if grand_total_b.font:
        grand_total_a.font = copy(grand_total_b.font)
    if grand_total_b.border:
        grand_total_a.border = copy(grand_total_b.border)
    if grand_total_b.number_format:
        grand_total_a.number_format = grand_total_b.number_format

    # Remove a stale A:B merge for this row if one exists, then merge the
    # Grand Total label across A:B so the complete text is visible.
    merge_range = f"A{new_total_row}:B{new_total_row}"
    if merge_range not in {str(rng) for rng in ws.merged_cells.ranges}:
        ws.merge_cells(merge_range)

    ws.cell(new_total_row, 1).alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=False,
    )

    return new_total_row, total_amount, total_count


def _display_date(value: Any) -> str:
    if value is None:
        return ""
    text = _text(value)
    parsed = pd.to_datetime(
        text,
        errors="coerce",
        dayfirst=False if re.match(r"^\d{4}[-/]", text) else True,
    )
    if pd.notna(parsed):
        return parsed.strftime("%d.%m.%Y")
    return _text(value)



def _style_header(ws, row=1):
    from openpyxl.styles import Font, PatternFill, Alignment
    for cell in ws[row]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = PatternFill(fill_type="solid", fgColor="D9EAF7")


def _autosize(ws, max_width=42):
    for column_cells in ws.columns:
        letter = column_cells[0].column_letter
        length = 0
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            length = max(length, len(value))
        ws.column_dimensions[letter].width = min(max(length + 2, 12), max_width)


def _add_pending_details_sheet(wb, pending):
    """Add one detail sheet containing only the e-PMS sanctions pending in PFMS.

    A sanction is one unique corrected IFD. No processed/unmatched sheets
    are created.
    """
    # Remove any old detail sheets so the downloaded workbook contains only
    # the requested Pending Details sheet in addition to the report sheet.
    for name in ("Processed Data", "Unmatched Review", "Unmatched Data", "Pending Details"):
        if name in wb.sheetnames:
            del wb[name]

    ws = wb.create_sheet("Pending Details")

    headers = [
        "Sr.No.",
        "IFD Number",
        "Division",
        "Project Type",
        "Sanction File No.",
        "Vetting Amount",
        "Vetting Amount (Cr)",
        "PFMS Credited Amount",
        "PFMS Credited Amount (Cr)",
        "Pending Balance",
        "Pending Balance (Cr)",
        "Status",
        "Distinct Pending Sanction Count (Division)",
    ]

    for col, value in enumerate(headers, 1):
        ws.cell(1, col, value)
    _style_header(ws)

    pending_unique = pending.sort_values(["IFD"]).copy()
    division_counts = {
        _text(division): _sanction_count(division_pending)
        for division, division_pending in pending_unique.groupby("Division")
    }

    for row_no, (_, row) in enumerate(pending_unique.iterrows(), 2):
        vetting = float(row.get("Vetting", 0) or 0)
        credit = float(row.get("Credit", 0) or 0)
        pending_amount = float(row.get("PendingAmount", 0) or 0)
        values = [
            row_no - 1,
            _text(row.get("IFD", "")),
            _text(row.get("Division", "")),
            _text(row.get("ProjectType", "")),
            _text(row.get("SanctionFile", "")),
            vetting,
            vetting / 10_000_000,
            credit,
            credit / 10_000_000,
            pending_amount,
            pending_amount / 10_000_000,
            "Pending in PFMS",
            division_counts.get(_text(row.get("Division", "")), 0),
        ]
        for col, value in enumerate(values, 1):
            ws.cell(row_no, col, value)

        ws.cell(row_no, 6).number_format = "#,##0.00"
        ws.cell(row_no, 7).number_format = "0.00"
        ws.cell(row_no, 8).number_format = "#,##0.00"
        ws.cell(row_no, 9).number_format = "0.00"
        ws.cell(row_no, 10).number_format = "#,##0.00"
        ws.cell(row_no, 11).number_format = "0.00"

    ws.freeze_panes = "A2"
    if len(pending_unique):
        ws.auto_filter.ref = f"A1:M{len(pending_unique) + 1}"

    _autosize(ws, max_width=50)

    return len(pending_unique)




def generate_epms_pfms_report(
    epms_file: str,
    pfms_file: str,
    output_file: str,
    financial_year: str,
    report_date: str,
) -> dict[str, Any]:

    codes = _load_codes()

    # ------------------------------------------------------------------
    # 1. Read BOTH raw files independently.
    # ------------------------------------------------------------------
    epms = _prepare_epms(epms_file, codes)
    pfms = _prepare_pfms(pfms_file)

    if epms.empty:
        raise ValueError("No valid IFD numbers found in the e-PMS file.")
    if pfms.empty:
        raise ValueError("No valid IFD numbers found in the PFMS file.")

    # ------------------------------------------------------------------
    # 2. TOP PFMS SUMMARY
    #    All PFMS IFDs with positive total credit.
    #    Multiple bank rows under one IFD are summed above.
    # ------------------------------------------------------------------
    pfms_positive = pfms[pfms["Credit"] > 0].copy()
    # Keep PAY-01's sanction count, while using aggregated IFD rows only
    # for cross-file matching and credit totals.
    pfms_count = int(pfms.attrs.get("sanction_count", len(pfms_positive)))
    pfms_amount = float(pfms_positive["Credit"].sum())

    # ------------------------------------------------------------------
    # 3. PENDING = unique corrected e-PMS IFDs whose vetting amount does not
    #    exactly match the summed PFMS credit for that corrected IFD.
    # ------------------------------------------------------------------
    pending = _pending_epms_sanctions(epms, pfms)

    # Headline e-PMS sanctions are unique corrected IFDs.
    epms_amount = float(epms["Vetting"].sum())
    pending_count = _sanction_count(pending)
    pending_amount = float(pending["PendingAmount"].sum())
    epms_count = len(epms)

    # ------------------------------------------------------------------
    # 5. Budget is read from Budget updated.xlsx.
    # ------------------------------------------------------------------
    budget = _budget_allocation()

    # ------------------------------------------------------------------
    # 6. Split pending e-PMS sanctions into Project / Meeting.
    # ------------------------------------------------------------------
    project = pending[
        pending["ProjectType"].str.strip().str.lower().eq("projects")
    ].copy()

    meeting = pending[
        ~pending["ProjectType"].str.strip().str.lower().eq("projects")
    ].copy()

    project_divisions = _ordered_divisions(project, PROJECT_ORDER)
    meeting_divisions = _ordered_divisions(meeting, MEETING_ORDER)

    # ------------------------------------------------------------------
    # 7. Load template.
    # ------------------------------------------------------------------
    wb = load_workbook(TEMPLATE_FILE)
    ws = wb[wb.sheetnames[0]]

    display_date = _display_date(report_date)
    ws["A2"] = f"   FY:{financial_year} (Date:{display_date})"
    ws["A4"] = (
        f"e-PMS Booking Summary report under Vigyan Dhara as on {display_date}"
    )
    ws["A8"] = (
        f"PFMS  Limit Assigned Summary report under Vigyan Dhara as on {display_date}"
    )
    ws["A14"] = (
        f"e-PMS Division wise Pending Reports as on {display_date}"
    )

    # Top summaries.
    ws["B6"] = budget
    ws["G6"] = epms_count
    ws["H6"] = round(epms_amount / 10_000_000, 2)

    ws["B10"] = budget
    ws["G10"] = pfms_count
    ws["H10"] = round(pfms_amount / 10_000_000, 2)

    # Pending is the unpaid balance after PFMS credits.
    ws["G12"] = pending_count
    ws["H12"] = round(pending_amount / 10_000_000, 2)

    table_start_row = 18
    table_total_row = 34
    table_footer_row = 35
    available_divisions = set(project_divisions + meeting_divisions)
    template_divisions = [
        _text(ws.cell(row, 2).value)
        for row in range(table_start_row, table_total_row)
    ]
    division_order = [
        division for division in template_divisions
        if division in available_divisions
    ]
    division_order.extend(sorted(available_divisions - set(division_order)))

    extra_rows = max(0, len(division_order) - (table_total_row - table_start_row))
    if extra_rows:
        total_styles = [
            copy(ws.cell(table_total_row, column)._style)
            for column in range(1, ws.max_column + 1)
        ]
        total_height = ws.row_dimensions[table_total_row].height
        footer_styles = [
            copy(ws.cell(table_footer_row, column)._style)
            for column in range(1, ws.max_column + 1)
        ]
        footer_height = ws.row_dimensions[table_footer_row].height
        ws.unmerge_cells(f"A{table_total_row}:B{table_total_row}")
        ws.unmerge_cells(f"A{table_footer_row}:H{table_footer_row}")
        ws.insert_rows(table_total_row, amount=extra_rows)
        for row in range(table_total_row, table_total_row + extra_rows):
            _copy_row_style(ws, table_total_row - 1, row)
        table_total_row += extra_rows
        table_footer_row += extra_rows
        for column, style in enumerate(total_styles, start=1):
            ws.cell(table_total_row, column)._style = copy(style)
        ws.row_dimensions[table_total_row].height = total_height
        for column, style in enumerate(footer_styles, start=1):
            ws.cell(table_footer_row, column)._style = copy(style)
        ws.row_dimensions[table_footer_row].height = footer_height
        ws.merge_cells(f"A{table_total_row}:B{table_total_row}")
        ws.merge_cells(f"A{table_footer_row}:H{table_footer_row}")

    for row in range(table_start_row, table_total_row):
        for column in range(1, 9):
            ws.cell(row, column).value = None

    project_report_count = _sanction_count(project)
    project_report_amount = float(project["PendingAmount"].sum())
    meeting_report_count = _sanction_count(meeting)
    meeting_report_amount = float(meeting["PendingAmount"].sum())

    for index, division in enumerate(division_order, start=1):
        row = table_start_row + index - 1
        project_subset = project[project["Division"] == division]
        meeting_subset = meeting[meeting["Division"] == division]
        project_count = _sanction_count(project_subset)
        project_amount = float(project_subset["PendingAmount"].sum())
        meeting_count = _sanction_count(meeting_subset)
        meeting_amount = float(meeting_subset["PendingAmount"].sum())
        division_count = _sanction_count(
            pending[pending["Division"] == division]
        )

        values = (
            index,
            division,
            project_count,
            round(project_amount / 10_000_000, 2),
            meeting_count,
            round(meeting_amount / 10_000_000, 2),
            division_count,
            round((project_amount + meeting_amount) / 10_000_000, 2),
        )
        for column, value in enumerate(values, start=1):
            ws.cell(row, column).value = value

    ws.cell(table_total_row, 1).value = "Grand Total"
    ws.cell(table_total_row, 3).value = project_report_count
    ws.cell(table_total_row, 4).value = round(project_report_amount / 10_000_000, 2)
    ws.cell(table_total_row, 5).value = meeting_report_count
    ws.cell(table_total_row, 6).value = round(meeting_report_amount / 10_000_000, 2)
    ws.cell(table_total_row, 7).value = pending_count
    ws.cell(table_total_row, 8).value = round(
        (project_report_amount + meeting_report_amount) / 10_000_000, 2
    )
    ws.cell(table_footer_row, 1).value = "* As per e-PMS Report"

    # Align ONLY the top title row.
    # No other report/table cell alignment is changed here.
    from openpyxl.styles import Alignment
    ws["A1"].alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True,
    )

    # Remove any stale rows after the footer that may remain from the
    # original template.
    if ws.max_row > table_footer_row:
        ws.delete_rows(table_footer_row + 1, ws.max_row - table_footer_row)

    # ---------------------------------------------------------------
    # FINAL GRAND TOTAL ALIGNMENT
    # Align ONLY the "Grand Total" labels in Project and Meeting.
    # Do this after all row insertion/deletion and formatting so no
    # later operation can overwrite the alignment.
    # ---------------------------------------------------------------
    from openpyxl.styles import Alignment

    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, 1).value).strip().lower() == "grand total":
            # Remove only a same-row merge touching columns A/B.
            for merged in list(ws.merged_cells.ranges):
                if (merged.min_row == r and merged.max_row == r and
                    merged.min_col <= 2 and merged.max_col >= 1):
                    ws.unmerge_cells(str(merged))

            # Preserve the existing Grand Total formatting from A/B.
            source = ws.cell(r, 2)
            target = ws.cell(r, 1)
            if source.fill:
                target.fill = copy(source.fill)
            if source.font:
                target.font = copy(source.font)
            if source.border:
                target.border = copy(source.border)

            # Merge ONLY A:B for the Grand Total label.
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)

            # Center the label across the full A:B area.
            ws.cell(r, 1).value = "Grand Total"
            ws.cell(r, 1).alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=False,
            )

    # Number formats.
    for cell in ("B6", "B10"):
        ws[cell].number_format = "0.00"

    for row in range(table_start_row, table_total_row + 1):
        for column in (4, 6, 8):
            ws.cell(row, column).number_format = "0.00"

    for cell in ("H6", "H10", "H12"):
        ws[cell].number_format = "0.00"

    pending_detail_count = _add_pending_details_sheet(wb, pending)

    wb.save(output_file)

    return {
        "success": True,
        "budget_allocation_cr": round(budget, 6),
        "epms_sanctions": epms_count,
        "epms_vetting_cr": round(epms_amount / 10_000_000, 2),
        "pfms_sanctions": pfms_count,
        "pfms_credited_cr": round(pfms_amount / 10_000_000, 2),
        "pending_sanctions": pending_count,
        "pending_vetting_cr": round(pending_amount / 10_000_000, 2),
        "project_sanctions": project_report_count,
        "project_vetting_cr": round(project_report_amount / 10_000_000, 2),
        "meeting_sanctions": meeting_report_count,
        "meeting_vetting_cr": round(meeting_report_amount / 10_000_000, 2),
        "pending_detail_records": pending_detail_count,
    }