import os
import re
import time
import json
from pathlib import Path
from typing import Dict, Any, Optional

import openpyxl
import pandas as pd

from copy import copy
from openpyxl.styles import Font, Alignment
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIGURATION
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent / "templates"

# These are SUPPORT files.
# The actual source Excel is uploaded from React and is passed
# to generate_report(source_file=...)
CODES_FILE = BASE_DIR / "codes.xlsx"

TEMPLATE_FILE = BASE_DIR / "Pay-01 templete.xlsx"

IFD_CORRECTION_FILE = BASE_DIR / "IFD_Wrong_and_Corrected_Numbers.xlsx"
IFD_CORRECTION_OVERRIDES_FILE = (
    BASE_DIR / "IFD_Wrong_and_Corrected_Numbers.overrides.json"
)

_IFD_CORRECTION_CACHE_MAP = {}
_IFD_CORRECTION_CACHE_SIGNATURE = None

# PAY-01 template candidates. The current template supplied by the user
# is "Pay-01 templete(1).xlsx". Prefer it when it exists so the generator
# follows the current column layout instead of an older copy.
TEMPLATE_CANDIDATES = [
    BASE_DIR / "Pay-01 templete(1).xlsx",
    TEMPLATE_FILE,
    BASE_DIR / "Pay-01 templete(2).xlsx",
    BASE_DIR / "Pay-01 template.xlsx",
    BASE_DIR / "Pay-01 template(1).xlsx",
]

PAY03_TEMPLATE_FILE = BASE_DIR / "pay-03 templete(3).xlsx"

# PAY03 template may be saved by Windows/Explorer with a duplicate suffix.
# Keep the original preferred filename, but automatically use an existing
# equivalent workbook when present.
PAY03_TEMPLATE_CANDIDATES = [
    # Newest/current template supplied by the user.
    PAY03_TEMPLATE_FILE,
    BASE_DIR / "pay-03 templete(2).xlsx",
    BASE_DIR / "pay-03 templete(1).xlsx",
    BASE_DIR / "pay-03 template.xlsx",
    BASE_DIR / "pay-03 template(1).xlsx",
]

def find_pay03_template_file() -> Path:
    """
    Find the PAY03 template by filename AND workbook structure.

    More than one PAY03 workbook can exist in the backend folder, for example:
        pay-03 templete.xlsx
        pay-03 templete(1).xlsx

    The first existing file is not necessarily the correct template.  A valid
    PAY03 template must contain the division-summary headers, so validate the
    workbook before selecting it.
    """
    # The current PAY03 template supplied by the user uses:
    #
    #   Division
    #   No.of Sanction
    #   Limit Assigned
    #   Expenditure(Success + Pending + Re-initated)
    #   Balance
    #
    # Older copies used "Success + Pending + Re-initated" directly.
    # Accept BOTH formats so the existing generator remains compatible.
    required_groups = [
        {"DIVISION"},
        {"NOOFSANCTION", "NOOFSANCTIONS", "NOOFSANCTIONNUMBER"},
        {"LIMITASSIGNED"},
        {
            "SUCCESSPENDINGREINITATED",
            "SUCCESSPENDINGREINITIATED",
            "EXPENDITURESUCCESSPENDINGREINITATED",
            "EXPENDITURESUCCESSPENDINGREINITIATED",
        },
        {"BALANCE"},
    ]

    def normalize_header(value):
        return re.sub(
            r"[^A-Z0-9]+",
            "",
            str(value or "").upper(),
        )

    def is_valid_pay03_workbook(path):
        try:
            # Do not use read_only=True here.  A few Excel files exported
            # by PFMS contain worksheet dimension metadata that makes
            # read_only cell-by-cell scanning extremely slow.  PAY03 templates
            # are small, so normal openpyxl loading is safer and fast.
            wb = openpyxl.load_workbook(
                path,
                read_only=False,
                data_only=False,
            )

            for ws in wb.worksheets:
                max_row = _safe_max_row(ws)
                max_col = _safe_max_column(ws)

                if max_row <= 0 or max_col <= 0:
                    continue

                scan_rows = min(max_row, 60)
                scan_cols = min(max_col, 10)

                for row in ws.iter_rows(
                    min_row=1,
                    max_row=scan_rows,
                    min_col=1,
                    max_col=scan_cols,
                    values_only=True,
                ):
                    found = {
                        normalize_header(value)
                        for value in row
                        if normalize_header(value)
                    }

                    if all(
                        any(alias in found for alias in group)
                        for group in required_groups
                    ):
                        wb.close()
                        return True

            wb.close()

        except Exception:
            return False

        return False

    # Preferred candidates first.
    for candidate in PAY03_TEMPLATE_CANDIDATES:
        if candidate.exists() and candidate.is_file():
            if is_valid_pay03_workbook(candidate):
                log(
                    f"PAY03 template validated: {candidate.name}"
                )
                return candidate

            log(
                f"PAY03 candidate rejected because its PAY03 summary "
                f"headers were not found: {candidate.name}"
            )

    # Fallback: search only likely PAY03-named workbooks.  Do NOT scan every
    # Excel file in the backend because the folder can also contain very
    # large uploaded HTSA-03 workbooks.
    fallback_candidates = []

    for path in BASE_DIR.glob("*.xlsx"):
        name = path.name.lower()
        if (
            "pay-03" in name
            or "pay03" in name
            or "htsa-03" in name
            or "htsa03" in name
        ):
            fallback_candidates.append(path)

    for candidate in sorted(
        fallback_candidates,
        key=lambda x: x.stat().st_mtime,
        reverse=True,
    ):
        if is_valid_pay03_workbook(candidate):
            log(
                f"PAY03 template discovered by workbook structure: "
                f"{candidate.name}"
            )
            return candidate

    available = sorted(
        p.name for p in BASE_DIR.glob("*.xlsx")
        if p.is_file()
    )

    raise FileNotFoundError(
        "PAY03 template was not found or does not contain the required "
        "PAY03 summary table. "
        f"Checked candidates: {[p.name for p in PAY03_TEMPLATE_CANDIDATES]}. "
        f"Available Excel files: {available}"
    )


# ============================================================
# LOGGING
# ============================================================



# IFD Number is read from the uploaded source workbook when available.
# It is never hardcoded.
def _get_ifd_number_from_row(row, ifd_column=None):
    if ifd_column is None:
        return ""
    try:
        value = row.get(ifd_column, "")
    except AttributeError:
        try:
            value = row[ifd_column]
        except Exception:
            value = ""
    if value is None:
        return ""
    return correct_ifd_number(value)


def _find_ifd_number_column(columns):
    """Find the IFD Number column in the uploaded source workbook."""
    aliases = [
        "IFD Number",
        "IFD No",
        "IFD No.",
        "IFD_Number",
        "IFD",
        "IFD NUMBER",
    ]
    normalized = {
        str(c).strip().lower().replace("_", " ").replace(".", "")
        .replace("-", " "): c
        for c in columns
    }
    for alias in aliases:
        key = alias.strip().lower().replace("_", " ").replace(".", "").replace("-", " ")
        if key in normalized:
            return normalized[key]
    return None


def log(message: str):
    print(f"[REPORT] {message}", flush=True)


# ============================================================
# NORMALIZATION
# ============================================================

def normalize_text(value) -> str:
    """
    Used only for matching names.
    It does NOT modify financial values.
    """
    if value is None:
        return ""

    return re.sub(
        r"[^A-Z0-9]",
        "",
        str(value).upper()
    )


def normalize_sanction_number(value) -> str:
    """Normalize sanction separators for PAY-01 code matching."""
    return re.sub(
        r"[^A-Z0-9]",
        "",
        clean_string(value).upper()
    )


def sanction_code_matches(sanction_value, code_value) -> bool:
    """Match sanction codes even when punctuation differs between source and workbook values."""
    sanction = clean_string(sanction_value).upper()
    code = clean_string(code_value).upper()

    if not sanction or not code:
        return False

    sanction_compact = normalize_sanction_number(sanction)
    code_compact = normalize_sanction_number(code)

    if not sanction_compact or not code_compact:
        return False

    if code_compact == sanction_compact:
        return True

    if code_compact in sanction_compact:
        return True

    # Allow punctuation variants such as "DSTWIDUSHI-A", "DSTWIDUSHI A",
    # "17.2.2013-NEB" and "17-2-2013 NEB" to match the same sanction.
    if re.search(
        rf"(?<![A-Z0-9]){re.escape(code)}(?![A-Z0-9])",
        sanction
    ):
        return True

    if re.search(
        rf"(?<![A-Z0-9]){re.escape(code_compact)}(?![A-Z0-9])",
        sanction_compact
    ):
        return True

    return False


REMOVED_DIVISION_NAMES = {
    "PCM",
    "PCPM",
}


def is_removed_division(value) -> bool:
    return normalize_text(value) in {
        normalize_text(name)
        for name in REMOVED_DIVISION_NAMES
    }


def clean_string(value) -> str:
    if value is None:
        return ""

    return str(value).strip()


def clean_ifd_number(value) -> str:
    """Trim IFD values and remove leading/trailing whitespace."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip())


def _ifd_lookup_key(value) -> str:
    # Lookup keys ignore punctuation and whitespace differences so values
    # such as "IFD/CVD/..." and "IFD/C/VD/..." resolve consistently.
    return re.sub(r"[^A-Z0-9]", "", clean_ifd_number(value).upper())


def _load_ifd_correction_map() -> Dict[str, str]:
    """Load wrong-to-corrected IFD mappings from the workbook and overrides."""
    global _IFD_CORRECTION_CACHE_MAP
    global _IFD_CORRECTION_CACHE_SIGNATURE

    workbook_signature = None
    if IFD_CORRECTION_FILE.exists():
        workbook_stat = IFD_CORRECTION_FILE.stat()
        workbook_signature = (workbook_stat.st_mtime_ns, workbook_stat.st_size)

    overrides_signature = None
    if IFD_CORRECTION_OVERRIDES_FILE.exists():
        overrides_stat = IFD_CORRECTION_OVERRIDES_FILE.stat()
        overrides_signature = (overrides_stat.st_mtime_ns, overrides_stat.st_size)

    current_signature = (workbook_signature, overrides_signature)
    if current_signature == _IFD_CORRECTION_CACHE_SIGNATURE:
        return _IFD_CORRECTION_CACHE_MAP

    if workbook_signature is None and overrides_signature is None:
        log(
            "IFD correction workbook not found; "
            f"using cleaned source IFD values only: {IFD_CORRECTION_FILE.name}"
        )
        _IFD_CORRECTION_CACHE_MAP = {}
        _IFD_CORRECTION_CACHE_SIGNATURE = current_signature
        return {}

    correction_map = {}
    if workbook_signature is not None:
        wb = openpyxl.load_workbook(
            IFD_CORRECTION_FILE,
            data_only=True,
            read_only=True,
        )
        try:
            for ws in wb.worksheets:
                header_row = None
                wrong_col = None
                corrected_col = None

                for r in range(1, min(_safe_max_row(ws), 30) + 1):
                    headers = {
                        re.sub(r"[^A-Z0-9]", "", str(ws.cell(r, c).value or "").upper()):
                        c
                        for c in range(1, _safe_max_column(ws) + 1)
                    }

                    if "WRONGIFDNUMBER" in headers and "CORRECTEDIFDNUMBER" in headers:
                        header_row = r
                        wrong_col = headers["WRONGIFDNUMBER"]
                        corrected_col = headers["CORRECTEDIFDNUMBER"]
                        break

                if header_row is None:
                    continue

                for r in range(header_row + 1, _safe_max_row(ws) + 1):
                    wrong = clean_ifd_number(
                        ws.cell(r, wrong_col).value
                    )
                    corrected = clean_ifd_number(
                        ws.cell(r, corrected_col).value
                    )
                    if wrong and corrected:
                        correction_map[
                            _ifd_lookup_key(wrong)
                        ] = corrected
        finally:
            wb.close()

    if overrides_signature is not None:
        with IFD_CORRECTION_OVERRIDES_FILE.open(
            "r",
            encoding="utf-8",
        ) as overrides_file:
            overrides = json.load(overrides_file)
        if not isinstance(overrides, list):
            raise ValueError(
                f"Invalid IFD correction overrides in "
                f"{IFD_CORRECTION_OVERRIDES_FILE.name}"
            )
        for correction in overrides:
            if not isinstance(correction, dict):
                raise ValueError(
                    f"Invalid IFD correction entry in "
                    f"{IFD_CORRECTION_OVERRIDES_FILE.name}"
                )
            wrong = clean_ifd_number(correction.get("wrong"))
            corrected = clean_ifd_number(correction.get("corrected"))
            if not wrong or not corrected:
                raise ValueError(
                    f"Invalid IFD correction entry in "
                    f"{IFD_CORRECTION_OVERRIDES_FILE.name}"
                )
            correction_map[_ifd_lookup_key(wrong)] = corrected

    log(
        f"Loaded {len(correction_map)} IFD correction mappings "
        f"from {IFD_CORRECTION_FILE.name} and its overrides"
    )
    _IFD_CORRECTION_CACHE_MAP = correction_map
    _IFD_CORRECTION_CACHE_SIGNATURE = current_signature
    return correction_map


def correct_ifd_number(value) -> str:
    """Clean an IFD number and replace it with the configured correction."""
    cleaned = clean_ifd_number(value)
    if not cleaned:
        return ""
    return _load_ifd_correction_map().get(
        _ifd_lookup_key(cleaned),
        cleaned,
    )


def preprocess_ifd_columns(dataframe, include_diary_columns=False):
    """Clean and correct IFD-like columns in an uploaded report dataframe."""
    normalized_aliases = {
        "IFD",
        "IFDNO",
        "IFDNUMBER",
    }
    if include_diary_columns:
        normalized_aliases.update({
            "DIARYNO",
            "DIARYNOGENERALCAPITALSALARY",
        })

    processed = dataframe.copy()
    for column in processed.columns:
        normalized_column = re.sub(
            r"[^A-Z0-9]",
            "",
            str(column or "").upper(),
        )
        if normalized_column in normalized_aliases:
            processed[column] = processed[column].map(correct_ifd_number)
    return processed


# ============================================================
# SAFE OPENPYXL WORKSHEET DIMENSIONS
# ============================================================
def _safe_sheet_dimension(ws, dimension_name: str) -> int:
    """
    Return a valid integer worksheet dimension.

    Some Excel workbooks contain blank/odd worksheets for which
    openpyxl (especially in read_only mode) can expose max_row or
    max_column as None. Using min(..., None) or None + 1 then causes:

        TypeError: '<' not supported between instances of 'int' and 'NoneType'

    This helper makes worksheet scanning safe without changing any
    report data or financial values.
    """
    value = getattr(ws, dimension_name, None)

    if isinstance(value, int) and value >= 0:
        return value

    # Try to recalculate the worksheet dimension when possible.
    try:
        dimension = ws.calculate_dimension(force=True)
        if dimension:
            match = re.match(
                r"^[A-Z]+(\d+):[A-Z]+(\d+)$",
                str(dimension).upper()
            )
            if match:
                start_row = int(match.group(1))
                end_row = int(match.group(2))

                col_match = re.match(
                    r"^([A-Z]+)\d+:([A-Z]+)\d+$",
                    str(dimension).upper()
                )

                if dimension_name == "max_row":
                    return max(start_row, end_row)

                if col_match:
                    def _col_number(col):
                        number = 0
                        for char in col:
                            number = number * 26 + (ord(char) - ord("A") + 1)
                        return number

                    return max(
                        _col_number(col_match.group(1)),
                        _col_number(col_match.group(2))
                    )
    except Exception:
        pass

    return 0


def _safe_max_row(ws) -> int:
    return _safe_sheet_dimension(ws, "max_row")


def _safe_max_column(ws) -> int:
    return _safe_sheet_dimension(ws, "max_column")




# ============================================================
# FIND SUPPORT FILES
# ============================================================

def _header_key(value):
    """Normalize an Excel header for reliable matching."""
    if value is None:
        return ""
    return re.sub(r"[^a-z0-9]+", "", str(value).strip().lower())


def _sheet_header_map(ws, max_scan_rows=15):
    """Return the first row containing useful headers as {normalized: original}."""
    for row in ws.iter_rows(
        min_row=1,
        max_row=min(_safe_max_row(ws), max_scan_rows),
        values_only=True
    ):
        header_map = {}
        for value in row:
            key = _header_key(value)
            if key:
                header_map[key] = clean_string(value)
        if header_map:
            return header_map
    return {}


def _find_sheet_by_headers(wb, required_headers):
    """Find a worksheet containing all required headers, regardless of sheet name."""
    required = {_header_key(x) for x in required_headers}
    for ws in wb.worksheets:
        header_map = _sheet_header_map(ws)
        if required.issubset(set(header_map.keys())):
            return ws, header_map
    return None, {}


def find_codes_file() -> Path:
    """
    Find the CURRENT classification workbook.

    IMPORTANT: PAY-01 must use the user's current ``codes.xlsx``.
    Older copies such as ``codes(3).xlsx`` must never silently win,
    because that can change division classification and therefore
    change sanction counts and division-wise amounts.

    Selection order:
      1. backend/codes.xlsx
      2. backend/codes(6).xlsx / other exact numbered copies
      3. newest remaining codes*.xlsx fallback
    """

    # 1. The canonical/current file is always preferred.
    canonical = BASE_DIR / "codes.xlsx"
    if canonical.exists() and canonical.is_file():
        log(f"Using CURRENT classification workbook: {canonical.name}")
        return canonical

    # 2. Prefer the highest numbered copy when codes.xlsx is not present.
    numbered = []
    for file in BASE_DIR.glob("codes*.xlsx"):
        if file.name.lower() == "codes.xlsx":
            continue

        match = re.fullmatch(
            r"codes\((\d+)\)\.xlsx",
            file.name,
            flags=re.IGNORECASE
        )
        if match:
            numbered.append((int(match.group(1)), file))

    if numbered:
        numbered.sort(key=lambda item: item[0], reverse=True)
        selected = numbered[0][1]
        log(
            f"Using numbered classification workbook fallback: {selected.name}"
        )
        return selected

    # 3. Final fallback for any other renamed codes*.xlsx file.
    candidates = sorted(
        BASE_DIR.glob("codes*.xlsx"),
        key=lambda x: x.stat().st_mtime,
        reverse=True
    )

    if candidates:
        log(
            f"Using classification workbook fallback: {candidates[0].name}"
        )
        return candidates[0]

    raise FileNotFoundError(
        "Classification workbook not found. Please keep codes.xlsx in the backend folder:\n"
        f"{BASE_DIR}"
    )

def find_template_file() -> Path:
    """
    Find the PAY-01 report template by workbook structure.

    The current PAY-01 template places the user-entered Division
    Budget Allocation column immediately after DIVISION (column C),
    while GRAND TOTAL and BALANCE are at the right side.

    Do not assume that Budget Allocation is after Grand Total.
    The actual header in the supplied template is the source of truth.
    """

    def normalize_header(value):
        return re.sub(
            r"[^A-Z0-9]+",
            "",
            str(value or "").upper()
        )

    def is_valid_pay01(path):
        try:
            wb = openpyxl.load_workbook(
                path,
                read_only=False,
                data_only=False
            )

            for ws in wb.worksheets:
                header_row = None

                for r in range(
                    1,
                    min(_safe_max_row(ws), 15) + 1
                ):
                    values = [
                        normalize_header(ws.cell(r, c).value)
                        for c in range(
                            1,
                            _safe_max_column(ws) + 1
                        )
                    ]

                    if (
                        "DIVISION" in values
                        and "GRANDTOTAL" in values
                    ):
                        header_row = r
                        break

                if header_row is None:
                    continue

                headers = {
                    normalize_header(ws.cell(header_row, c).value)
                    for c in range(
                        1,
                        _safe_max_column(ws) + 1
                    )
                }

                if "BUDGETALLOCATION" in headers:
                    wb.close()
                    return True

            wb.close()

        except Exception:
            return False

        return False

    # Prefer the current explicitly named PAY-01 template.
    for candidate in TEMPLATE_CANDIDATES:
        if candidate.exists() and candidate.is_file():
            if is_valid_pay01(candidate):
                log(
                    f"PAY-01 template validated: {candidate.name}"
                )
                return candidate

    # Final fallback: discover a PAY-01 workbook by its headers.
    candidates = [
        p for p in BASE_DIR.glob("*.xlsx")
        if p.name.lower() != "codes.xlsx"
    ]

    for path in candidates:
        if is_valid_pay01(path):
            log(
                f"PAY-01 template discovered: {path.name}"
            )
            return path

    raise FileNotFoundError(
        "PAY-01 report template Excel file was not found."
    )


# ============================================================
# READ TEMPLATE METADATA
# ============================================================

def read_template_metadata() -> Dict[str, Any]:

    template_file = find_template_file()

    wb = openpyxl.load_workbook(
        template_file,
        read_only=True,
        data_only=False
    )

    template_ws = None

    for ws in wb.worksheets:

        found = []

        for row in ws.iter_rows(
            min_row=1,
            max_row=min(_safe_max_row(ws), 10),
            values_only=True
        ):

            for value in row:

                if value is not None:
                    found.append(
                        str(value).strip().upper()
                    )

        if (
            any("DIVISION" in x for x in found)
            and
            any("GRAND TOTAL" in x for x in found)
        ):

            template_ws = ws
            break

    if template_ws is None:

        wb.close()

        raise ValueError(
            "Could not find report sheet in template."
        )

    header_row = None

    for r in range(
        1,
        min(_safe_max_row(ws), 15) + 1
    ):

        row_values = [
            str(
                template_ws.cell(r, c).value or ""
            ).upper()
            for c in range(
                1,
                _safe_max_column(ws) + 1
            )
        ]

        if (
            any("DIVISION" in x for x in row_values)
            and
            any("GRAND TOTAL" in x for x in row_values)
        ):

            header_row = r
            break

    if header_row is None:

        wb.close()

        raise ValueError(
            "Could not identify template header row."
        )

    division_column = None
    grand_total_column = None

    for c in range(
        1,
        _safe_max_column(ws) + 1
    ):

        value = clean_string(
            template_ws.cell(
                header_row,
                c
            ).value
        ).upper()

        if value == "DIVISION":
            division_column = c

        if "GRAND TOTAL" in value:
            grand_total_column = c

    if division_column is None:
        wb.close()
        raise ValueError(
            "DIVISION column not found."
        )

    if grand_total_column is None:
        wb.close()
        raise ValueError(
            "GRAND TOTAL column not found."
        )

    divisions = []

    for r in range(
        header_row + 1,
        _safe_max_row(ws) + 1
    ):

        value = template_ws.cell(
            r,
            division_column
        ).value

        if value is None:
            continue

        value = clean_string(value)

        if not value:
            continue

        if value.lower() in [
            "grand total",
            "total budget allocation",
            "balance"
        ]:
            continue

        if is_removed_division(value):
            continue

        divisions.append(value)

    # Find the real Total No. of Sanctions column before
    # discovering category columns. The PAY-01 template can
    # contain e-PMS/reference columns between DIVISION and the
    # actual category columns.
    metadata_sanction_count_column = None

    for c in range(
        division_column + 1,
        grand_total_column
    ):

        value = clean_string(
            template_ws.cell(
                header_row,
                c
            ).value
        ).upper()

        normalized = re.sub(
            r"[^A-Z0-9]+",
            "",
            value
        )

        if (
            "SANCTION" in normalized
            and "TOTAL" in normalized
            and "EPM" not in normalized
            and "VETTED" not in normalized
        ):
            metadata_sanction_count_column = c
            break

    if metadata_sanction_count_column is None:

        for c in range(
            division_column + 1,
            grand_total_column
        ):

            value = clean_string(
                template_ws.cell(
                    header_row,
                    c
                ).value
            ).upper()

            normalized = re.sub(
                r"[^A-Z0-9]+",
                "",
                value
            )

            if normalized in {
                "NOOFSANCTION",
                "NOOFSANCTIONS",
                "NOOFSANCTIONNUMBER",
                "TOTALNOOFSANCTION",
                "TOTALNOOFSANCTIONS"
            }:
                metadata_sanction_count_column = c
                break

    if metadata_sanction_count_column is None:
        raise ValueError(
            "Total No. of Sanctions column could not be found "
            "in the PAY-01 template metadata."
        )

    categories = []

    for c in range(
        metadata_sanction_count_column + 1,
        grand_total_column
    ):

        header_cell = template_ws.cell(
            header_row,
            c
        )

        if isinstance(header_cell, MergedCell):
            continue

        header = clean_string(
            header_cell.value
        )

        if not header:
            continue

        matches = re.findall(
            r"\(([^()]+)\)",
            header
        )

        account_code = None

        for item in matches:

            item = item.strip()

            if (
                "-" in item
                and re.search(r"\d", item)
            ):
                account_code = item
                break

        if account_code is None:
            continue

        categories.append({
            "name": header,
            "account_code": account_code
        })

    wb.close()

    return {
        "template_file": template_file.name,
        "sheet_name": template_ws.title,
        "header_row": header_row,
        "division_column": division_column,
        "grand_total_column": grand_total_column,
        "divisions": divisions,
        "categories": categories
    }


# ============================================================
# FIND SOURCE SHEET
# ============================================================

def find_source_sheet(source_wb):

    for ws in source_wb.worksheets:

        found = set()

        for r in range(
            1,
            min(_safe_max_row(ws), 15) + 1
        ):

            for c in range(
                1,
                _safe_max_column(ws) + 1
            ):

                value = ws.cell(
                    r,
                    c
                ).value

                if value is not None:
                    found.add(
                        clean_string(value)
                    )

        if (
            "Sanction No" in found
            and
            "Credit Amount" in found
            and
            "Account Head" in found
        ):

            return ws

    raise ValueError(
        "Could not find SanctionStatus source sheet."
    )


# ============================================================
# FIND SOURCE HEADER
# ============================================================

def find_source_header_row(ws):

    for r in range(
        1,
        min(_safe_max_row(ws), 20) + 1
    ):

        values = [
            clean_string(
                ws.cell(r, c).value
            )
            for c in range(
                1,
                _safe_max_column(ws) + 1
            )
        ]

        if (
            "Sanction No" in values
            and
            "Credit Amount" in values
            and
            "Account Head" in values
        ):

            return r

    raise ValueError(
        "Source header row could not be identified."
    )


# ============================================================
# READ SOURCE DATA
# ============================================================

def read_source_data(source_file: str):

    log("Opening uploaded source Excel...")

    source_wb = openpyxl.load_workbook(
        source_file,
        data_only=True,
        read_only=True
    )

    source_ws = find_source_sheet(
        source_wb
    )

    log(
        f"Source sheet: {source_ws.title}"
    )

    header_row = find_source_header_row(
        source_ws
    )

    log(
        f"Source header row: {header_row}"
    )

    rows = source_ws.iter_rows(
        min_row=header_row,
        values_only=True
    )

    rows = list(rows)

    source_headers = [
        clean_string(x)
        for x in rows[0]
    ]

    required = [
        "Sr. No.",
        "Sanction No",
        "Account Head",
        "Credit Amount"
    ]

    for col in required:

        if col not in source_headers:

            source_wb.close()

            raise ValueError(
                f"Required source column not found: {col}"
            )

    source_df = pd.DataFrame(
        rows[1:],
        columns=source_headers
    )
    source_wb.close()

    # --------------------------------------------------------
    # Sanction heading rows
    # --------------------------------------------------------

    sanction_labels = (
        source_df["Sr. No."]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    numeric_serials = pd.to_numeric(
        source_df["Sr. No."],
        errors="coerce"
    )
    source_df["_Sanction_Header"] = sanction_labels.where(
        sanction_labels.ne("")
        & numeric_serials.isna()
    )

    source_df["_Sanction_No"] = (
        source_df["_Sanction_Header"]
        .ffill()
    )

    # --------------------------------------------------------
    # Carry sanction-level beneficiary/bank details down to all
    # transaction rows. These fields can be present on the sanction
    # heading row in the uploaded source workbook.
    # --------------------------------------------------------

    def _find_source_column(*candidates):
        normalized = {clean_string(col).lower(): col for col in source_df.columns}
        for candidate in candidates:
            key = clean_string(candidate).lower()
            if key in normalized:
                return normalized[key]
        return None

    pd_source_col = _find_source_column("PD User Name", "PD_Name", "PD")
    bank_source_col = _find_source_column("Bank Name", "Bank_Name", "Bank")
    bank_account_source_col = _find_source_column(
        "Bank Transaction ID",
        "Bank Account Number",
        "Bank Account No",
        "Bank Account No.",
        "Bank A/C Number",
        "Bank A/C No",
        "Bank A/C No.",
        "Account Number",
        "Account No",
        "Account No."
    )
    credit_status_date_source_col = _find_source_column(
        "Credit Status Date"
    )

    # --------------------------------------------------------
    # IFD Number
    #
    # In the uploaded SanctionStatus source used by this project,
    # IFD Number is stored in source column 11 (Excel column K).
    # Some versions of the source file have an explicit header,
    # while others do not. Prefer the header when available and
    # otherwise use column 11 for this same source format.
    # --------------------------------------------------------
    ifd_source_col = _find_source_column(
        "IFD Number",
        "IFD No",
        "IFD No.",
        "IFD_Number",
        "IFD"
    )

    if ifd_source_col is None and len(source_df.columns) >= 11:
        ifd_source_col = source_df.columns[10]
        log(
            f"IFD Number header not detected; using source column 11 "
            f"('{ifd_source_col}') as IFD Number."
        )

    # Carry sanction-level fields down to every transaction belonging
    # to that sanction. This is important because these values can be
    # present only on the sanction heading row.
    source_df["_PD_Name"] = (
        source_df[pd_source_col].ffill() if pd_source_col else ""
    )
    source_df["_Bank_Name"] = (
        source_df[bank_source_col].ffill() if bank_source_col else ""
    )
    source_df["_Bank_Account_Number"] = (
        source_df[bank_account_source_col].ffill()
        if bank_account_source_col else ""
    )
    source_df["_Credit_Status_Date"] = (
        source_df[credit_status_date_source_col].ffill()
        if credit_status_date_source_col else ""
    )
    transaction_mask = (
        pd.to_numeric(
            source_df["Sr. No."],
            errors="coerce"
        ).notna()
    )

    raw_ifd_numbers = (
        source_df[ifd_source_col].fillna("").map(clean_ifd_number)
        if ifd_source_col
        else pd.Series("", index=source_df.index, dtype=object)
    )

    sanctions_by_ifd = {}
    for ifd_number, sanction in zip(
        raw_ifd_numbers.loc[transaction_mask],
        source_df.loc[transaction_mask, "_Sanction_No"]
    ):
        sanction = clean_string(sanction)
        if ifd_number and sanction:
            sanctions_by_ifd.setdefault(ifd_number, set()).add(sanction)

    correction_candidates = {
        ifd_number: correct_ifd_number(ifd_number)
        for ifd_number in raw_ifd_numbers.unique()
        if ifd_number
    }

    correction_sources_by_target = {}
    for original, corrected in correction_candidates.items():
        if corrected != original:
            correction_sources_by_target.setdefault(
                corrected,
                []
            ).append(original)

    blocked_corrections = set()
    for corrected, originals in correction_sources_by_target.items():
        existing_sanctions = sanctions_by_ifd.get(corrected, set())
        if existing_sanctions:
            blocked_corrections.update(
                original
                for original in originals
                if sanctions_by_ifd.get(original, set()) - existing_sanctions
            )
            continue

        mapped_sanctions = set()
        for original in originals:
            mapped_sanctions.update(
                sanctions_by_ifd.get(original, set())
            )

        if len(mapped_sanctions) > 1:
            blocked_corrections.update(originals)

    if blocked_corrections:
        log(
            f"Skipped {len(blocked_corrections)} IFD correction(s) "
            "to prevent duplicate numbers across sanctions."
        )

    source_df["_IFD_Number"] = raw_ifd_numbers.map(
        lambda ifd_number: (
            ifd_number
            if ifd_number in blocked_corrections
            else correction_candidates.get(ifd_number, ifd_number)
        )
    )

    log(
        "Source beneficiary fields: "
        f"PD={pd_source_col or 'NOT FOUND'}, "
        f"Bank={bank_source_col or 'NOT FOUND'}, "
        f"Bank Transaction ID={bank_account_source_col or 'NOT FOUND'}, "
        f"IFD Number={ifd_source_col or 'NOT FOUND'}"
    )

    # --------------------------------------------------------
    # Actual transaction rows
    # --------------------------------------------------------

    transactions = source_df[
        transaction_mask
    ].copy()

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

    transactions["Credit Amount"] = (
        pd.to_numeric(
            transactions["Credit Amount"],
            errors="coerce"
        )
        .fillna(0)
    )

    log(
        f"Transaction rows: {len(transactions)}"
    )

    log(
        "Source sanctions: "
        f"{transactions['_Sanction_No'].nunique()}"
    )

    log(
        "Source amount: "
        f"{transactions['Credit Amount'].sum() / 10000000:.2f} Cr"
    )

    return transactions


# ============================================================
# READ CODES.XLSX
# ============================================================

def read_codes():
    """
    Read the project's classification workbook.

    Supported workbook formats:
      A) Current/simple codes.xlsx:
         sheet "code" with columns CODE, DIVISIONS.
         The CODE is matched against the sanction number.
         Category is taken from the uploaded source Excel's
         "Account Head Name" (or from the report template header).

      B) Older codes.xlsx:
         SanctionStatus + ACC HEAD sheets.  The older exact
         sanction/account-head mapping is still supported.

    No division names, category names, or budget amounts are hardcoded.
    """
    codes_file = find_codes_file()
    log(f"Reading classification file: {codes_file.name}")

    wb = openpyxl.load_workbook(
        codes_file,
        data_only=True,
        read_only=True
    )

    # ------------------------------------------------------------
    # FORMAT A: simple "code" sheet
    # ------------------------------------------------------------
    code_ws = None
    for sheet_name in wb.sheetnames:
        if clean_string(sheet_name).lower() == "code":
            code_ws = wb[sheet_name]
            break

    if code_ws is not None:
        rows = list(code_ws.iter_rows(values_only=True))

        header_index = None
        code_col = None
        division_col = None

        for idx, row in enumerate(rows[:15]):
            normalized = {
                _header_key(v): pos
                for pos, v in enumerate(row)
                if v is not None
            }

            if (
                _header_key("CODE") in normalized
                and _header_key("DIVISIONS") in normalized
            ):
                header_index = idx
                code_col = normalized[_header_key("CODE")]
                division_col = normalized[_header_key("DIVISIONS")]
                break

        if header_index is not None:
            code_mapping = {}

            for row in rows[header_index + 1:]:
                if code_col >= len(row) or division_col >= len(row):
                    continue

                code = clean_string(row[code_col])
                division = clean_string(row[division_col])

                if not code or not division:
                    continue

                code_mapping[code.upper()] = division

            if code_mapping:
                wb.close()

                log(
                    f"Classification mapping sheet: {code_ws.title}"
                )
                log(
                    f"Code -> division mappings: {len(code_mapping)}"
                )

                # Empty dataframes are intentional.  Category
                # classification is taken from the uploaded source
                # Account Head Name or the template.
                empty_mapping = pd.DataFrame(
                    columns=[
                        "Sanction No",
                        "DIVISION",
                        "Account Head",
                        "Account Head Name"
                    ]
                )

                return (
                    {"__CODE_MAPPING__": code_mapping},
                    {},
                    {},
                    empty_mapping
                )

    # ------------------------------------------------------------
    # FORMAT B: original SanctionStatus + ACC HEAD workbook
    # ------------------------------------------------------------
    required_mapping_columns = [
        "Sanction No",
        "DIVISION",
        "Account Head",
        "Account Head Name"
    ]

    sanction_ws, sanction_headers = _find_sheet_by_headers(
        wb,
        required_mapping_columns
    )

    if sanction_ws is None:
        available = ", ".join(wb.sheetnames)
        wb.close()
        raise ValueError(
            "No supported classification mapping was found in "
            f"{codes_file.name}. Available sheets: {available}. "
            "The workbook must contain either a 'code' sheet with "
            "CODE and DIVISIONS columns, or a sheet containing "
            "Sanction No, DIVISION, Account Head and Account Head Name."
        )

    log(f"Classification mapping sheet: {sanction_ws.title}")

    rows = list(sanction_ws.iter_rows(values_only=True))
    if not rows:
        wb.close()
        raise ValueError(
            f"Classification sheet '{sanction_ws.title}' is empty."
        )

    header_index = None
    normalized_required = {
        _header_key(x)
        for x in required_mapping_columns
    }

    for idx, row in enumerate(rows[:15]):
        keys = {
            _header_key(v)
            for v in row
            if v is not None
        }
        if normalized_required.issubset(keys):
            header_index = idx
            break

    if header_index is None:
        wb.close()
        raise ValueError(
            f"Could not identify the header row in '{sanction_ws.title}'."
        )

    raw_headers = [
        clean_string(x)
        for x in rows[header_index]
    ]

    header_lookup = {
        _header_key(h): h
        for h in raw_headers
        if h
    }

    def actual_header(name):
        return header_lookup[_header_key(name)]

    sanction_no_col = actual_header("Sanction No")
    division_col = actual_header("DIVISION")
    account_head_col = actual_header("Account Head")
    account_name_col = actual_header("Account Head Name")

    mapping_df = pd.DataFrame(
        rows[header_index + 1:],
        columns=raw_headers
    ).dropna(how="all").copy()

    mapping_df = mapping_df.rename(columns={
        sanction_no_col: "Sanction No",
        division_col: "DIVISION",
        account_head_col: "Account Head",
        account_name_col: "Account Head Name"
    })

    for col in required_mapping_columns:
        mapping_df[col] = (
            mapping_df[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    division_mapping = {}
    category_mapping_from_sanction = {}

    for _, row in mapping_df.iterrows():
        sanction = clean_string(row["Sanction No"])
        account_head = clean_string(row["Account Head"])
        division = clean_string(row["DIVISION"])
        category = clean_string(row["Account Head Name"])

        if not sanction or not account_head:
            continue

        key = (
            sanction,
            account_head
        )

        if division and key not in division_mapping:
            division_mapping[key] = division

        if category and key not in category_mapping_from_sanction:
            category_mapping_from_sanction[key] = category

    # ACC HEAD is optional.  If it exists, use it for category mapping.
    account_mapping = {}

    acc_ws = None
    for sheet_name in wb.sheetnames:
        if clean_string(sheet_name).lower() == "acc head":
            acc_ws = wb[sheet_name]
            break

    if acc_ws is not None:
        acc_rows = list(acc_ws.iter_rows(values_only=True))
        acc_header_index = None
        acc_required = {
            _header_key("Account Head"),
            _header_key("Account Head Name")
        }

        for idx, row in enumerate(acc_rows[:15]):
            keys = {
                _header_key(v)
                for v in row
                if v is not None
            }
            if acc_required.issubset(keys):
                acc_header_index = idx
                break

        if acc_header_index is not None:
            acc_headers_raw = [
                clean_string(x)
                for x in acc_rows[acc_header_index]
            ]
            acc_lookup = {
                _header_key(h): h
                for h in acc_headers_raw
                if h
            }

            acc_head_col = acc_lookup[
                _header_key("Account Head")
            ]
            acc_name_col = acc_lookup[
                _header_key("Account Head Name")
            ]

            acc_df = pd.DataFrame(
                acc_rows[acc_header_index + 1:],
                columns=acc_headers_raw
            ).dropna(how="all").copy()

            for _, row in acc_df.iterrows():
                full_account_head = row.get(acc_head_col)
                category = row.get(acc_name_col)

                if (
                    pd.isna(full_account_head)
                    or pd.isna(category)
                ):
                    continue

                full_account_head = clean_string(
                    full_account_head
                )
                category = clean_string(category)

                if not full_account_head or not category:
                    continue

                account_code = full_account_head.rsplit(
                    "-",
                    1
                )[0]

                account_mapping[
                    account_code
                ] = category

    wb.close()

    log(
        f"Account-head mappings: {len(account_mapping)}"
    )
    log(
        f"Sanction mappings: {len(division_mapping)}"
    )

    return (
        division_mapping,
        category_mapping_from_sanction,
        account_mapping,
        mapping_df
    )


# ============================================================
# CLASSIFY SOURCE DATA
# ============================================================

def classify_transactions(
    transactions,
    division_mapping,
    category_mapping_from_sanction,
    account_mapping
):
    """
    Classify source transactions without hardcoded values.

    For the current simple codes.xlsx format:
        CODE -> DIVISIONS
    is matched against the sanction number.

    For the older workbook:
        Sanction No + Account Head -> DIVISION
    remains supported.

    Category is resolved in this order:
        1. Account Head mapping from ACC HEAD, if available
        2. Account Head Name from the uploaded source Excel
        3. Older SanctionStatus Account Head Name mapping
    """

    log("Classifying source transactions...")

    transactions = transactions.copy()

    # ------------------------------------------------------------
    # Account Code
    # ------------------------------------------------------------
    transactions["Account Code"] = (
        transactions["Account Head"]
        .astype(str)
        .str.rsplit("-", n=1)
        .str[0]
    )

    # ------------------------------------------------------------
    # Category
    # ------------------------------------------------------------
    if account_mapping:
        transactions["Category"] = (
            transactions["Account Code"].map(account_mapping)
        )
    else:
        transactions["Category"] = None

    # The uploaded SanctionStatus/source Excel already contains
    # "Account Head Name" in the same row in the current format.
    if "Account Head Name" in transactions.columns:
        source_categories = (
            transactions["Account Head Name"]
            .where(
                transactions["Account Head Name"].notna(),
                None
            )
        )

        transactions.loc[
            transactions["Category"].isna(),
            "Category"
        ] = source_categories.loc[
            transactions["Category"].isna()
        ]

    # ------------------------------------------------------------
    # Division
    # ------------------------------------------------------------
    code_mapping = {}

    if isinstance(division_mapping, dict):
        code_mapping = division_mapping.get(
            "__CODE_MAPPING__",
            {}
        )

    def find_code_division(sanction_no):
        sanction = clean_string(sanction_no).upper()
        sanction_compact = normalize_sanction_number(sanction)

        if not sanction or not code_mapping:
            return None

        # Longest codes first prevents a short code such as IC
        # from winning over ICD.
        candidates = sorted(
            code_mapping.items(),
            key=lambda item: len(item[0]),
            reverse=True
        )

        for code, division in candidates:
            code_upper = code.upper().strip()
            if not code_upper:
                continue

            if sanction_code_matches(sanction, code_upper):
                return division

        return None

    final_divisions = []

    for sanction, account_head in zip(
        transactions["_Sanction_No"],
        transactions["Account Head"]
    ):
        division = None

        # Old workbook format: exact sanction + account-head lookup.
        if code_mapping:
            division = find_code_division(sanction)
        else:
            key = (
                clean_string(sanction),
                clean_string(account_head)
            )
            division = division_mapping.get(key)

        final_divisions.append(division)

    transactions["Final Division"] = final_divisions

    # ------------------------------------------------------------
    # Category fallback from old SanctionStatus mapping
    # ------------------------------------------------------------
    if category_mapping_from_sanction:
        sanction_categories = []

        for sanction, account_head in zip(
            transactions["_Sanction_No"],
            transactions["Account Head"]
        ):
            key = (
                clean_string(sanction),
                clean_string(account_head)
            )
            sanction_categories.append(
                category_mapping_from_sanction.get(key)
            )

        transactions["Mapped Category"] = (
            sanction_categories
        )

        transactions.loc[
            transactions["Category"].isna(),
            "Category"
        ] = transactions.loc[
            transactions["Category"].isna(),
            "Mapped Category"
        ]
    else:
        transactions["Mapped Category"] = None

    # If the current simple codes.xlsx is being used, there is no
    # category master in that workbook.  The account code itself is
    # therefore used as the stable internal category key.  The visible
    # category name is taken from the report template header later.
    transactions.loc[
        transactions["Category"].isna(),
        "Category"
    ] = transactions.loc[
        transactions["Category"].isna(),
        "Account Code"
    ]

    transactions["Final Category"] = (
        transactions["Category"]
    )

    # Compatibility aliases for any legacy code.
    transactions["Final_Division"] = (
        transactions["Final Division"]
    )
    transactions["Final_Category"] = (
        transactions["Final Category"]
    )

    matched = transactions[
        transactions["Final Division"].notna()
        & (
            transactions["Final Division"]
            .astype(str)
            .str.strip()
            != ""
        )
        & ~transactions["Final Division"].map(is_removed_division)
    ].copy()

    unmatched = transactions[
        transactions["Final Division"].isna()
        | (
            transactions["Final Division"]
            .astype(str)
            .str.strip()
            == ""
        )
    ].copy()

    log(
        f"Matched transactions: {len(matched)}"
    )

    log(
        f"Unmatched transactions: {len(unmatched)}"
    )

    log(
        f"Matched sanctions: "
        f"{matched['_Sanction_No'].nunique()}"
    )

    log(
        f"Unmatched sanctions: "
        f"{unmatched['_Sanction_No'].nunique()}"
    )

    return matched, unmatched


# ============================================================
# FIND TEMPLATE SHEET
# ============================================================

def find_template_sheet(wb):

    for ws in wb.worksheets:

        values = []

        for row in ws.iter_rows(
            min_row=1,
            max_row=min(_safe_max_row(ws), 10),
            values_only=True
        ):

            values.extend(
                str(v).upper()
                for v in row
                if v is not None
            )

        joined = " ".join(values)

        if (
            "DIVISION" in joined
            and
            "GRAND TOTAL" in joined
        ):

            return ws

    raise ValueError(
        "Could not find report sheet in template."
    )


# ============================================================
# FIND TEMPLATE STRUCTURE
# ============================================================

def find_template_structure(ws):

    # --------------------------------------------------------
    # Header row
    # --------------------------------------------------------

    header_row = None

    for r in range(
        1,
        min(_safe_max_row(ws), 15) + 1
    ):

        row_values = [
            clean_string(
                ws.cell(r, c).value
            ).upper()
            for c in range(
                1,
                _safe_max_column(ws) + 1
            )
        ]

        if (
            any("DIVISION" in x for x in row_values)
            and
            any("GRAND TOTAL" in x for x in row_values)
        ):

            header_row = r
            break

    if header_row is None:

        raise ValueError(
            "Template header row not found."
        )

    # --------------------------------------------------------
    # Division column
    # --------------------------------------------------------

    division_column = None

    for c in range(
        1,
        _safe_max_column(ws) + 1
    ):

        value = clean_string(
            ws.cell(
                header_row,
                c
            ).value
        ).upper()

        if value == "DIVISION":

            division_column = c
            break

    if division_column is None:

        raise ValueError(
            "DIVISION column not found."
        )

    # --------------------------------------------------------
    # Grand total column
    # --------------------------------------------------------

    grand_total_column = None

    for c in range(
        1,
        _safe_max_column(ws) + 1
    ):

        value = clean_string(
            ws.cell(
                header_row,
                c
            ).value
        ).upper()

        if "GRAND TOTAL" in value:

            grand_total_column = c
            break

    if grand_total_column is None:

        raise ValueError(
            "GRAND TOTAL column not found."
        )

    # --------------------------------------------------------
    # User-entered Budget Allocation column
    # --------------------------------------------------------
    #
    # Current PAY-01 layout:
    #   A = Sr.No.
    #   B = DIVISION
    #   C = Budget Allocation
    #   D = e-PMS sanctions
    #   E = e-PMS vetted amount
    #   F = Total No. of Sanctions
    #   G:V = account categories
    #   W = Grand Total
    #   X = Balance
    #
    # Detect this from the actual template header. Never calculate
    # it as Grand Total + 1.
    # --------------------------------------------------------

    budget_allocation_column = None

    for c in range(
        division_column + 1,
        grand_total_column
    ):

        value = clean_string(
            ws.cell(
                header_row,
                c
            ).value
        ).upper()

        normalized = re.sub(
            r"[^A-Z0-9]+",
            "",
            value
        )

        if normalized == "BUDGETALLOCATION":
            budget_allocation_column = c
            break

    # Backward-compatible fallback for an older template where
    # Budget Allocation was after Grand Total.
    if budget_allocation_column is None:

        for c in range(
            grand_total_column + 1,
            _safe_max_column(ws) + 1
        ):

            value = clean_string(
                ws.cell(
                    header_row,
                    c
                ).value
            ).upper()

            normalized = re.sub(
                r"[^A-Z0-9]+",
                "",
                value
            )

            if normalized == "BUDGETALLOCATION":
                budget_allocation_column = c
                break

    if budget_allocation_column is None:

        raise ValueError(
            "Budget Allocation column could not be found "
            "in the PAY-01 template."
        )

    # --------------------------------------------------------
    # Balance column
    # --------------------------------------------------------

    balance_column = None

    for c in range(
        grand_total_column + 1,
        _safe_max_column(ws) + 1
    ):

        value = clean_string(
            ws.cell(
                header_row,
                c
            ).value
        ).upper()

        normalized = re.sub(
            r"[^A-Z0-9]+",
            "",
            value
        )

        if normalized == "BALANCE":
            balance_column = c
            break

    # --------------------------------------------------------
    # Total sanction count column
    # --------------------------------------------------------
    #
    # IMPORTANT:
    # Do NOT assume that Total No. of Sanctions is immediately
    # after DIVISION. The current PAY-01 template contains
    # additional reference columns between DIVISION and the
    # actual category columns, including the e-PMS fields.
    #
    # The Total Budget Allocation row can have those reference
    # columns merged across several cells. If those columns are
    # accidentally treated as category columns, openpyxl returns
    # MergedCell objects and writing a budget to them causes:
    #
    #     AttributeError:
    #     'MergedCell' object attribute 'value' is read-only
    #
    # Therefore find the real "Total No. of Sanctions" header
    # dynamically from the template.
    # --------------------------------------------------------

    sanction_count_column = None

    for c in range(
        division_column + 1,
        grand_total_column
    ):

        value = clean_string(
            ws.cell(
                header_row,
                c
            ).value
        ).upper()

        normalized = re.sub(
            r"[^A-Z0-9]+",
            "",
            value
        )

        if (
            "SANCTION" in normalized
            and "TOTAL" in normalized
            and "EPM" not in normalized
            and "VETTED" not in normalized
        ):
            sanction_count_column = c
            break

    # Fallback for older templates where the header is simply
    # "No. of Sanctions".
    if sanction_count_column is None:

        for c in range(
            division_column + 1,
            grand_total_column
        ):

            value = clean_string(
                ws.cell(
                    header_row,
                    c
                ).value
            ).upper()

            normalized = re.sub(
                r"[^A-Z0-9]+",
                "",
                value
            )

            if normalized in {
                "NOOFSANCTION",
                "NOOFSANCTIONS",
                "NOOFSANCTIONNUMBER",
                "TOTALNOOFSANCTION",
                "TOTALNOOFSANCTIONS"
            }:
                sanction_count_column = c
                break

    if sanction_count_column is None:

        raise ValueError(
            "Total No. of Sanctions column could not be found "
            "in the PAY-01 template."
        )

    # --------------------------------------------------------
    # Category columns
    # --------------------------------------------------------
    #
    # Category columns begin AFTER the real sanction-count
    # column. This deliberately excludes the e-PMS/reference
    # columns before it.
    # --------------------------------------------------------

    category_columns = {}

    for c in range(
        sanction_count_column + 1,
        grand_total_column
    ):

        header_cell = ws.cell(
            header_row,
            c
        )

        # Never treat a MergedCell placeholder as a category.
        if isinstance(header_cell, MergedCell):
            continue

        header = clean_string(
            header_cell.value
        )

        if not header:
            continue

        matches = re.findall(
            r"\(([^()]+)\)",
            header
        )

        account_code = None

        for item in matches:

            item = item.strip()

            # Account-code headers contain a hyphen and digits.
            # This prevents unrelated parenthetical text from
            # becoming a category.
            if (
                "-" in item
                and re.search(r"\d", item)
            ):
                account_code = item
                break

        if account_code is None:
            continue

        category_columns[c] = {
            "header": header,
            "account_code": account_code
        }

    if not category_columns:
        raise ValueError(
            "No PAY-01 category columns with account codes were "
            "found between the Total No. of Sanctions and Grand "
            "Total columns."
        )

    return {
        "header_row": header_row,
        "division_column": division_column,
        "budget_allocation_column": budget_allocation_column,
        "sanction_count_column": sanction_count_column,
        "grand_total_column": grand_total_column,
        "balance_column": balance_column,
        "category_columns": category_columns
    }


# ============================================================
# GET CATEGORY NAME FOR TEMPLATE COLUMN
# ============================================================


def get_template_category(
    account_code,
    account_mapping,
    mapping_df
):
    """
    Resolve category name from an account code when a mapping workbook
    is available.  The current simple codes.xlsx does not contain
    categories, so fill_template() falls back to the category label
    already present in the report template header.
    """

    category = account_mapping.get(
        account_code
    ) if account_mapping else None

    if category:
        return str(category).strip()

    if (
        mapping_df is not None
        and not mapping_df.empty
        and "Account Head" in mapping_df.columns
        and "Account Head Name" in mapping_df.columns
    ):
        possible = mapping_df[
            mapping_df["Account Head"]
            .astype(str)
            .str.startswith(
                str(account_code) + "-"
            )
        ]

        if not possible.empty:
            values = (
                possible["Account Head Name"]
                .dropna()
                .astype(str)
                .str.strip()
            )

            if len(values) > 0:
                return values.iloc[0]

    return None


# ============================================================
# DIVISION MATCHING
# ============================================================

def match_division(
    template_name,
    available_divisions
):

    template_norm = normalize_text(
        template_name
    )

    if not template_norm:
        return None

    # --------------------------------------------------------
    # Exact normalized match
    # --------------------------------------------------------

    for actual in available_divisions:

        if (
            template_norm
            ==
            normalize_text(actual)
        ):

            return actual

    # --------------------------------------------------------
    # Acronym / short-name matching
    # --------------------------------------------------------

    for actual in available_divisions:

        actual_norm = normalize_text(
            actual
        )

        if (
            template_norm
            and
            template_norm in actual_norm
        ):

            return actual

    # --------------------------------------------------------
    # Significant token matching
    # --------------------------------------------------------

    template_words = [
        x
        for x in re.findall(
            r"[A-Z0-9]+",
            str(template_name).upper()
        )
        if len(x) > 1
    ]

    if template_words:

        for actual in available_divisions:

            actual_upper = str(
                actual
            ).upper()

            if all(
                word in actual_upper
                for word in template_words
            ):

                return actual

    return None


# ============================================================
# FIND TOTAL ROWS
# ============================================================

def find_total_rows(ws):

    grand_total_row = None
    budget_row = None
    balance_row = None

    for r in range(
        1,
        _safe_max_row(ws) + 1
    ):

        # Check first few columns because
        # merged cells may put the label elsewhere.
        values = [
            clean_string(
                ws.cell(r, c).value
            ).lower()
            for c in range(
                1,
                min(_safe_max_column(ws), 5) + 1
            )
        ]

        if "grand total" in values:

            grand_total_row = r

        elif "total budget allocation" in values:

            budget_row = r

        elif "balance" in values:

            balance_row = r

    if grand_total_row is None:

        raise ValueError(
            "Grand Total row not found."
        )

    return (
        grand_total_row,
        budget_row,
        balance_row
    )


# ============================================================
# CONVERT BUDGET DATA TO NUMBERS
# ============================================================

def convert_budget_dict(data):
    """
    Convert budget input from React into a clean dictionary.

    Supported formats:
      1. {"S & T CB": 10, "R&D SUPPORT": 20}
      2. [{"name": "S & T CB", "value": 10}, ...]
      3. [{"key": "S & T CB", "name": "S & T CB", "value": 10}, ...]
    """
    if data is None:
        return {}

    result = {}

    def to_number(value):
        try:
            if value is None:
                return 0.0

            if isinstance(value, str):
                cleaned = (
                    value
                    .replace(",", "")
                    .replace("Cr", "")
                    .strip()
                )
                return float(cleaned) if cleaned else 0.0

            return float(value)

        except Exception:
            return 0.0

    if isinstance(data, dict):
        for key, value in data.items():
            result[str(key).strip()] = to_number(value)
        return result

    if isinstance(data, list):
        for item in data:
            if not isinstance(item, dict):
                continue

            key = (
                item.get("name")
                or item.get("key")
                or item.get("division")
                or item.get("category")
            )

            if key is None:
                continue

            value = item.get(
                "value",
                item.get(
                    "budget",
                    item.get("amount", 0)
                )
            )

            result[str(key).strip()] = to_number(value)

        return result

    return {}



# ============================================================
# READ DIVISION-WISE CATEGORY BUDGETS FROM BUDGET WORKBOOK
# ============================================================

BUDGET_WORKBOOK_CANDIDATES = [
    BASE_DIR / "Budget updated.xlsx",
    BASE_DIR / "Budget updated(1).xlsx",
    BASE_DIR / "Budget updated(2).xlsx",
    BASE_DIR / "Budget updated.xlsx",
    BASE_DIR / "Budget updated(1).xlsx",
    BASE_DIR / "Budget updated(2).xlsx",
]


def _find_budget_workbook():
    """
    Find the fixed Budget Updated workbook used for the
    Actual/Budget PAY-01 sheet.

    The workbook is NOT expected to be uploaded together with
    every PFMS source report. It is a fixed support workbook
    kept in the backend/templates folder or backend folder.
    """

    for candidate in BUDGET_WORKBOOK_CANDIDATES:
        if candidate.exists() and candidate.is_file():
            return candidate

    # Final fallback: search only the backend/templates and backend
    # directories for an Excel file whose name contains "budget".
    search_dirs = [
        BASE_DIR,
        BASE_DIR,
    ]

    seen = set()

    for directory in search_dirs:
        if not directory.exists():
            continue

        for candidate in directory.glob("*.xlsx"):
            resolved = str(candidate.resolve())

            if resolved in seen:
                continue

            seen.add(resolved)

            if "budget" in candidate.stem.lower():
                return candidate

    return None


def _budget_normalize(value):
    """
    Normalize budget workbook text while preserving enough
    information for safe division/category matching.
    """
    return normalize_text(value)


def _budget_account_code(value):
    """
    Extract the account code from a category header.

    Example:
        GEN-GIA General
        (3425602007601-31)

    -> 3425602007601-31
    """
    if value is None:
        return None

    text_value = str(value).strip()

    match = re.search(
        r"(\d{8,}-\d+)",
        text_value
    )

    if match:
        return match.group(1).upper()

    return None


def _budget_to_number(value):
    """
    Convert an Excel budget value to Cr.
    '-' / blank / text values become zero.
    """
    if value is None:
        return 0.0

    if isinstance(value, str):
        cleaned = (
            value
            .replace(",", "")
            .replace("Cr", "")
            .strip()
        )

        if cleaned in {"", "-", "—", "–", "NA", "N/A"}:
            return 0.0

        try:
            return float(cleaned)
        except Exception:
            return 0.0

    try:
        return float(value)
    except Exception:
        return 0.0


def _read_division_category_budget_workbook():
    """
    Read the division x category budget matrix from
    'Budget updated.xlsx'.

    The current workbook structure is:

        Sr. No. | DIVISION | GEN-GIA ... | GEN-Capital ... |
                 ... | TSP-ORE ... | Grand Total

    Example:

        S&T Capacity Building (S&TCB)
        GEN-GIA = 130

    This function returns:

        {
            "division_budgets": {
                normalized_division: {
                    account_code: amount,
                    normalized_category: amount
                }
            },
            "category_totals": {
                account_code: total,
                normalized_category: total
            }
        }

    IMPORTANT:
    The values are read from the actual budget workbook row by row.
    We do NOT use the overall category total for every division.
    """

    budget_file = _find_budget_workbook()

    if budget_file is None:
        raise FileNotFoundError(
            "Budget Updated workbook was not found. "
            "Please keep 'Budget updated.xlsx' in the backend "
            "or backend/templates folder."
        )

    log(
        f"[ACTUAL-BUDGET] Reading division/category budgets from: "
        f"{budget_file}"
    )

    budget_wb = openpyxl.load_workbook(
        budget_file,
        data_only=True,
        read_only=False
    )

    try:
        selected_ws = None
        header_row = None
        division_column = None
        grand_total_budget_column = None
        category_columns = {}

        # --------------------------------------------------------
        # Discover the PAY-01 budget matrix dynamically.
        # --------------------------------------------------------

        for candidate_ws in budget_wb.worksheets:

            max_row = _safe_max_row(candidate_ws)
            max_col = _safe_max_column(candidate_ws)

            if max_row <= 0 or max_col <= 0:
                continue

            for row in range(1, min(max_row, 20) + 1):

                row_values = [
                    candidate_ws.cell(row, col).value
                    for col in range(1, max_col + 1)
                ]

                normalized_values = [
                    _budget_normalize(value)
                    for value in row_values
                ]

                if "DIVISION" not in normalized_values:
                    continue

                division_column = (
                    normalized_values.index("DIVISION")
                    + 1
                )

                discovered = {}

                for col in range(
                    division_column + 1,
                    max_col + 1
                ):

                    value = candidate_ws.cell(
                        row,
                        col
                    ).value

                    norm_value = _budget_normalize(
                        value
                    )

                    if not norm_value:
                        continue

                    if norm_value == "GRANDTOTAL":
                        grand_total_budget_column = col
                        break

                    account_code = _budget_account_code(
                        value
                    )

                    if account_code:
                        discovered[col] = {
                            "header": str(value).strip(),
                            "account_code": account_code,
                        }
                    else:
                        # Keep categories without an account code too.
                        discovered[col] = {
                            "header": str(value).strip(),
                            "account_code": None,
                        }

                # We need at least one real category column.
                if discovered:
                    selected_ws = candidate_ws
                    header_row = row
                    category_columns = discovered
                    break

            if selected_ws is not None:
                break

        if selected_ws is None:
            raise ValueError(
                f"Could not find the DIVISION/category budget matrix "
                f"in {budget_file.name}."
            )

        log(
            f"[ACTUAL-BUDGET] Budget sheet: "
            f"{selected_ws.title}; header row={header_row}; "
            f"categories={len(category_columns)}; "
            f"grand_total_column={grand_total_budget_column}"
        )

        # --------------------------------------------------------
        # Locate Grand Total row.
        # --------------------------------------------------------

        grand_total_budget_row = None

        for row in range(
            header_row + 1,
            _safe_max_row(selected_ws) + 1
        ):

            # In the supplied Budget updated workbook, the
            # "Grand Total" label is in column A while the DIVISION
            # column (B) is blank on that row. Therefore search the
            # complete row rather than only the DIVISION column.
            row_has_grand_total = False

            for col in range(
                1,
                _safe_max_column(selected_ws) + 1
            ):
                if (
                    _budget_normalize(
                        selected_ws.cell(
                            row,
                            col
                        ).value
                    )
                    == "GRANDTOTAL"
                ):
                    row_has_grand_total = True
                    break

            if row_has_grand_total:
                grand_total_budget_row = row
                break

        if grand_total_budget_row is None:
            raise ValueError(
                f"Grand Total row was not found in "
                f"{budget_file.name}."
            )

        # --------------------------------------------------------
        # Build category lookup keys.
        # --------------------------------------------------------

        column_keys = {}

        for column, info in category_columns.items():

            keys = set()

            header = info.get(
                "header",
                ""
            )

            account_code = info.get(
                "account_code"
            )

            if account_code:
                keys.add(
                    account_code.upper()
                )

            header_norm = _budget_normalize(
                header
            )

            if header_norm:
                keys.add(
                    header_norm
                )

            # Also keep a cleaned header without the account code.
            header_without_code = re.sub(
                r"\(\s*\d{8,}-\d+\s*\)",
                "",
                header
            )

            header_without_code = re.sub(
                r"\s+",
                " ",
                header_without_code
            ).strip()

            header_without_code_norm = (
                _budget_normalize(
                    header_without_code
                )
            )

            if header_without_code_norm:
                keys.add(
                    header_without_code_norm
                )

            column_keys[column] = keys

        # --------------------------------------------------------
        # Read division-wise budgets.
        # --------------------------------------------------------

        division_budgets = {}

        for row in range(
            header_row + 1,
            grand_total_budget_row
        ):

            division_value = selected_ws.cell(
                row,
                division_column
            ).value

            division_name = str(
                division_value or ""
            ).strip()

            if not division_name:
                continue

            division_norm = _budget_normalize(
                division_name
            )

            if not division_norm:
                continue

            row_budget = {}

            for column, info in category_columns.items():

                amount = _budget_to_number(
                    selected_ws.cell(
                        row,
                        column
                    ).value
                )

                account_code = info.get(
                    "account_code"
                )

                header = info.get(
                    "header",
                    ""
                )

                if account_code:
                    row_budget[
                        account_code.upper()
                    ] = amount

                header_norm = _budget_normalize(
                    header
                )

                if header_norm:
                    row_budget[
                        header_norm
                    ] = amount

                header_without_code = re.sub(
                    r"\(\s*\d{8,}-\d+\s*\)",
                    "",
                    header
                )

                header_without_code = re.sub(
                    r"\s+",
                    " ",
                    header_without_code
                ).strip()

                header_without_code_norm = (
                    _budget_normalize(
                        header_without_code
                    )
                )

                if header_without_code_norm:
                    row_budget[
                        header_without_code_norm
                    ] = amount

            # The Budget workbook also has a division-level Grand Total
            # column. Keep that value separately so the Actual-Budget sheet
            # can show: Actual Division Grand Total / Budget Division Grand Total.
            division_grand_total = 0.0

            if grand_total_budget_column is not None:
                division_grand_total = _budget_to_number(
                    selected_ws.cell(
                        row,
                        grand_total_budget_column
                    ).value
                )
            else:
                # Safe fallback: if the budget workbook does not expose a
                # Grand Total column, use the sum of the discovered category
                # values for that division.
                division_grand_total = sum(
                    float(value or 0)
                    for value in row_budget.values()
                )

            division_budgets[
                division_norm
            ] = {
                "division_name": division_name,
                "values": row_budget,
                "grand_total": division_grand_total
            }

        # --------------------------------------------------------
        # Read category grand totals.
        # --------------------------------------------------------

        category_totals = {}

        for column, info in category_columns.items():

            amount = _budget_to_number(
                selected_ws.cell(
                    grand_total_budget_row,
                    column
                ).value
            )

            account_code = info.get(
                "account_code"
            )

            header = info.get(
                "header",
                ""
            )

            if account_code:
                category_totals[
                    account_code.upper()
                ] = amount

            header_norm = _budget_normalize(
                header
            )

            if header_norm:
                category_totals[
                    header_norm
                ] = amount

            header_without_code = re.sub(
                r"\(\s*\d{8,}-\d+\s*\)",
                "",
                header
            )

            header_without_code = re.sub(
                r"\s+",
                " ",
                header_without_code
            ).strip()

            header_without_code_norm = (
                _budget_normalize(
                    header_without_code
                )
            )

            if header_without_code_norm:
                category_totals[
                    header_without_code_norm
                ] = amount

        log(
            f"[ACTUAL-BUDGET] Loaded "
            f"{len(division_budgets)} division rows "
            f"and {len(category_columns)} categories."
        )

        return {
            "division_budgets": division_budgets,
            "category_totals": category_totals,
        }

    finally:
        budget_wb.close()


def _find_budget_division_values(
    budget_data,
    division_name
):
    """
    Match a PAY-01 template division to the corresponding
    division row in Budget updated.xlsx.

    Handles cases such as:

        Template: S & T CB
        Budget:   S&T Capacity Building (S&TCB)

    by using normalized exact/containment matching.
    """

    division_budgets = (
        budget_data.get(
            "division_budgets",
            {}
        )
    )

    target = _budget_normalize(
        division_name
    )

    if not target:
        return None

    # Exact normalized match.
    if target in division_budgets:
        return division_budgets[
            target
        ]

    # Safe containment match.
    candidates = []

    for key, item in division_budgets.items():

        if (
            target in key
            or key in target
        ):
            candidates.append(
                item
            )

    if len(candidates) == 1:
        return candidates[0]

    # Prefer the longest common substring-like match.
    if candidates:
        candidates.sort(
            key=lambda item: len(
                _budget_normalize(
                    item.get(
                        "division_name",
                        ""
                    )
                )
            ),
            reverse=True
        )

        return candidates[0]

    return None


def _get_division_category_budget(
    budget_data,
    division_name,
    category_name,
    account_code=None
):
    """
    Return the budget for ONE division + ONE category.

    This is the important correction for the Actual-Budget sheet.

    We do NOT return the category grand total here.

    Example:

        S&T Capacity Building + GEN-GIA
        -> 130.00

        R&D SUPPORT + GEN-GIA
        -> 14.00

    rather than incorrectly putting 569.20 into every division row.
    """

    division_data = _find_budget_division_values(
        budget_data,
        division_name
    )

    if not division_data:
        return 0.0

    values = division_data.get(
        "values",
        {}
    )

    if account_code:

        code = str(
            account_code
        ).strip().upper()

        if code in values:
            return _budget_to_number(
                values[code]
            )

    category_norm = _budget_normalize(
        category_name
    )

    if category_norm in values:
        return _budget_to_number(
            values[category_norm]
        )

    # Final normalized/containment fallback.
    for key, value in values.items():

        if (
            category_norm
            and (
                category_norm in key
                or key in category_norm
            )
        ):
            return _budget_to_number(
                value
            )

    return 0.0


def _get_division_grand_total_budget(
    budget_data,
    division_name
):
    """
    Return the Grand Total budget for one division from the fixed
    Budget Updated workbook.

    This is used for the Grand Total column of the Actual-Budget sheet,
    so a division row becomes for example:

        80.91/427.80

    instead of using the overall category Grand Total as the denominator.
    """

    division_data = _find_budget_division_values(
        budget_data,
        division_name
    )

    if not division_data:
        return 0.0

    return _budget_to_number(
        division_data.get(
            "grand_total",
            0.0
        )
    )


def _get_category_grand_total_budget(
    budget_data,
    category_name,
    account_code=None
):
    """
    Return the GRAND TOTAL budget for one category.

    This is used only for the Grand Total row of Actual-Budget.
    """

    totals = budget_data.get(
        "category_totals",
        {}
    )

    if account_code:

        code = str(
            account_code
        ).strip().upper()

        if code in totals:
            return _budget_to_number(
                totals[code]
            )

    category_norm = _budget_normalize(
        category_name
    )

    if category_norm in totals:
        return _budget_to_number(
            totals[category_norm]
        )

    for key, value in totals.items():

        if (
            category_norm
            and (
                category_norm in key
                or key in category_norm
            )
        ):
            return _budget_to_number(
                value
            )

    return 0.0



# ============================================================
# FIND BUDGET VALUE
# ============================================================

def get_budget_value(
    budget_dict,
    name,
    account_code=None
):
    """
    Resolve a user-entered budget safely.

    Division budgets are keyed by the template display name.
    Category budgets may be keyed by display name, display name
    + account code, or account code.

    Matching order:
      1. exact key
      2. normalized exact key
      3. account-code match
      4. name without account-code text
      5. whitespace/punctuation-insensitive containment
    """

    if not budget_dict:
        return 0.0

    def number(value):
        try:
            return float(value or 0)
        except Exception:
            return 0.0

    def norm(value):
        return normalize_text(value)

    def extract_codes(value):
        if value is None:
            return set()

        value = str(value).strip().upper()

        return set(
            re.findall(
                r"[A-Z0-9]+-[A-Z0-9-]+",
                value
            )
        )

    target_name = str(name or "").strip()
    target_norm = norm(target_name)

    target_codes = set()

    if account_code:
        target_codes.add(
            str(account_code).strip().upper()
        )

    target_codes.update(
        extract_codes(target_name)
    )

    # 1. Exact key
    if target_name in budget_dict:
        return number(
            budget_dict[target_name]
        )

    # 2. Normalized exact key
    for key, value in budget_dict.items():
        if norm(key) == target_norm:
            return number(value)

    # 3. Account-code match
    if target_codes:
        for key, value in budget_dict.items():
            key_text = str(key).strip().upper()
            key_codes = extract_codes(key_text)

            if any(
                code in key_codes
                for code in target_codes
            ):
                return number(value)

            if any(
                norm(key_text) == norm(code)
                for code in target_codes
            ):
                return number(value)

    # 4. Remove account-code / parenthetical text
    def remove_code_text(value):
        value = str(value or "")

        value = re.sub(
            r"\([^()]*-[^()]*\)",
            "",
            value
        )

        value = re.sub(
            r"\([^()]*\)",
            "",
            value
        )

        return norm(value)

    target_name_only = remove_code_text(
        target_name
    )

    if target_name_only:
        for key, value in budget_dict.items():
            if (
                remove_code_text(key)
                == target_name_only
            ):
                return number(value)

    # 5. Final tolerant match.
    # This is intentionally used only after the safer
    # exact/name/code matches above.
    if target_norm:
        for key, value in budget_dict.items():
            key_norm = norm(key)

            # Do not allow tiny keys such as "AI" to match a longer
            # division/category merely because those two letters occur
            # inside the name.  Containment is only safe when the shorter
            # normalized name has at least five characters.
            if (
                len(target_norm) >= 4
                and len(key_norm) >= 4
                and (
                    target_norm in key_norm
                    or key_norm in target_norm
                )
            ):
                return number(value)

    # 6. Small spelling differences in real budget workbooks are common,
    # e.g. "Exhibation & Fairs" vs "EXHIBITION & FAIRS".  Use a high
    # similarity threshold only after all safer matching methods fail.
    # This does NOT hardcode any division/category names.
    try:
        from difflib import SequenceMatcher

        candidates = []
        for key, value in budget_dict.items():
            key_norm = norm(key)
            if not key_norm or not target_norm:
                continue
            ratio = SequenceMatcher(
                None,
                target_norm,
                key_norm
            ).ratio()
            candidates.append((ratio, key, value))

        if candidates:
            candidates.sort(
                key=lambda item: item[0],
                reverse=True
            )
            best_ratio, best_key, best_value = candidates[0]
            if best_ratio >= 0.88:
                log(
                    f"Budget name fuzzy match: '{target_name}' "
                    f"-> '{best_key}' ({best_ratio:.3f})"
                )
                return number(best_value)
    except Exception:
        pass

    return 0.0


# ============================================================
# SWAP GRAND TOTAL / TOTAL BUDGET ALLOCATION COLUMNS
# ============================================================

def swap_excel_columns(ws, col1, col2):
    """
    Swap two existing worksheet columns without changing the
    rest of the template structure. This is used because the
    supplied template has Grand Total before Total Budget
    Allocation, while the required output is:

        ... categories | Total Budget Allocation | Grand Total

    Values, formulas, styles, number formats, borders, fills,
    fonts, alignment, protection, hyperlinks and comments are
    swapped cell-by-cell. Column widths are swapped as well.
    """
    if col1 == col2:
        return

    max_row = _safe_max_row(ws)

    for row in range(1, max_row + 1):
        a = ws.cell(row=row, column=col1)
        b = ws.cell(row=row, column=col2)

        # Merged cells are read-only placeholders in openpyxl.
        # They must NOT be assigned to during a column swap.
        # Only the top-left cell of a merged range is writable.
        if isinstance(a, MergedCell) or isinstance(b, MergedCell):
            continue

        # Save complete cell state.
        a_value = a.value
        a_style = copy(a._style)
        a_numfmt = a.number_format
        a_font = copy(a.font)
        a_fill = copy(a.fill)
        a_border = copy(a.border)
        a_alignment = copy(a.alignment)
        a_protection = copy(a.protection)
        a_hyperlink = a.hyperlink
        a_comment = a.comment

        b_value = b.value
        b_style = copy(b._style)
        b_numfmt = b.number_format
        b_font = copy(b.font)
        b_fill = copy(b.fill)
        b_border = copy(b.border)
        b_alignment = copy(b.alignment)
        b_protection = copy(b.protection)
        b_hyperlink = b.hyperlink
        b_comment = b.comment

        a.value = b_value
        a._style = b_style
        a.number_format = b_numfmt
        a.font = b_font
        a.fill = b_fill
        a.border = b_border
        a.alignment = b_alignment
        a.protection = b_protection
        a._hyperlink = b_hyperlink
        a.comment = b_comment

        b.value = a_value
        b._style = a_style
        b.number_format = a_numfmt
        b.font = a_font
        b.fill = a_fill
        b.border = a_border
        b.alignment = a_alignment
        b.protection = a_protection
        b._hyperlink = a_hyperlink
        b.comment = a_comment

    # Swap column widths so the visual layout remains identical.
    letter1 = get_column_letter(col1)
    letter2 = get_column_letter(col2)
    dim1 = ws.column_dimensions[letter1]
    dim2 = ws.column_dimensions[letter2]

    dim1_width = dim1.width
    dim2_width = dim2.width
    dim1_hidden = dim1.hidden
    dim2_hidden = dim2.hidden

    dim1.width = dim2_width
    dim2.width = dim1_width
    dim1.hidden = dim2_hidden
    dim2.hidden = dim1_hidden


# ============================================================
# WRITE REPORT
# ============================================================


# ============================================================
# WRITE USER-SELECTED REPORT PERIOD INTO TEMPLATE
# ============================================================

def write_report_period(
    ws,
    financial_year,
    report_date
):
    """
    Write the user-selected Financial Year and Report Date into
    the existing report title in the Excel template.

    The function discovers the title cell from the template instead
    of assuming a fixed row/column. This keeps the generator usable
    with templates that have the same structure but different
    merged-cell ranges.

    No financial year or date value is hardcoded.
    """

    financial_year = clean_string(financial_year)
    report_date = clean_string(report_date)

    if not financial_year:
        raise ValueError(
            "Financial Year is required."
        )

    if not report_date:
        raise ValueError(
            "Report Date is required."
        )

    # Convert HTML/date-input format YYYY-MM-DD to DD.MM.YYYY
    # for the report title. If the supplied value is already in
    # another format, preserve it rather than failing.
    display_date = report_date

    try:
        from datetime import datetime

        display_date = datetime.strptime(
            report_date,
            "%Y-%m-%d"
        ).strftime("%d.%m.%Y")
    except ValueError:
        pass

    # Search only the title area of the worksheet.
    # The actual title cell is the top-left cell of a merged range,
    # which is writable. Other cells inside the merged range are
    # MergedCell placeholders and must not be assigned to.
    title_cell = None

    for row in ws.iter_rows(
        min_row=1,
        max_row=min(_safe_max_row(ws), 10)
    ):
        for cell in row:

            if isinstance(cell, MergedCell):
                continue

            value = clean_string(cell.value)

            if "VIGYAN DHARA" in value.upper():
                title_cell = cell
                break

        if title_cell is not None:
            break

    if title_cell is None:
        # Fallback: locate a cell containing both FY and Date.
        for row in ws.iter_rows(
            min_row=1,
            max_row=min(_safe_max_row(ws), 10)
        ):
            for cell in row:

                if isinstance(cell, MergedCell):
                    continue

                value = clean_string(cell.value)
                upper = value.upper()

                if "FY" in upper and "DATE" in upper:
                    title_cell = cell
                    break

            if title_cell is not None:
                break

    if title_cell is None:
        raise ValueError(
            "Could not find the Vigyan Dhara title cell in the "
            "Excel template to write Financial Year and Report Date."
        )

    existing_title = clean_string(
        title_cell.value
    )

    # Preserve the title wording from the uploaded/template file
    # wherever possible. The PAY-01 FY is shown only in the separate
    # red header field, so remove FY from this non-red title.
    updated_title = existing_title

    fy_replaced = False
    date_replaced = False

    # Replace common FY forms:
    # (FY), (FY:2025-26), (FY 2025-26), FY:2025-26, etc.
    fy_patterns = [
        r"\(\s*FY(?:\s*[:\-]?\s*[0-9]{4}\s*-\s*[0-9]{2})?\s*\)",
        r"\bFY\s*[:\-]?\s*[0-9]{4}\s*-\s*[0-9]{2}\b",
        r"\(\s*FY\s*:\s*\)",
        r"\(\s*FY\s*\)"
    ]

    for pattern in fy_patterns:
        if re.search(
            pattern,
            updated_title,
            flags=re.IGNORECASE
        ):
            updated_title = re.sub(
                pattern,
                "",
                updated_title,
                count=1,
                flags=re.IGNORECASE
            )
            fy_replaced = True
            break

    # Replace an existing "as on ..." part.
    if re.search(
        r"\bas\s+on\b.*$",
        updated_title,
        flags=re.IGNORECASE
    ):
        updated_title = re.sub(
            r"\bas\s+on\b.*$",
            f"as on {display_date}",
            updated_title,
            count=1,
            flags=re.IGNORECASE
        )
        date_replaced = True

    # If the template has "Date" as a placeholder but no "as on".
    if not date_replaced and re.search(
        r"\bdate\b",
        updated_title,
        flags=re.IGNORECASE
    ):
        updated_title = re.sub(
            r"\bdate\b",
            display_date,
            updated_title,
            count=1,
            flags=re.IGNORECASE
        )
        date_replaced = True

    # If there was no date placeholder, append the selected date.
    if not date_replaced:
        updated_title = (
            f"{updated_title} as on {display_date}"
        )

    title_cell.value = re.sub(
        r"\s{2,}",
        " ",
        updated_title,
    ).strip()

    log(
        f"Report period written to {title_cell.coordinate}: "
        f"FY={financial_year}, Date={display_date}"
    )

    return {
        "financial_year": financial_year,
        "report_date": display_date,
        "title_cell": title_cell.coordinate
    }



def rename_report_sheet_to_report(wb, ws):
    """
    Rename the main downloadable report sheet to exactly ``REPORT``.

    The source/template workbook may have a date-based sheet name such as
    ``17.08.2026 (3)``.  The downloaded report must always expose the main
    report sheet as ``REPORT`` for both PAY-01 and PAY-03.
    """
    desired_name = "REPORT"

    # If the selected worksheet is already REPORT, nothing is required.
    if ws.title == desired_name:
        return ws

    # Avoid a duplicate-name error if a template already contains REPORT.
    if desired_name in wb.sheetnames:
        existing = wb[desired_name]
        if existing is not ws:
            del wb[desired_name]

    ws.title = desired_name
    log(f"Main report sheet renamed to: {desired_name}")
    return ws


def write_pay01_unit_name(ws):
    """
    Ensure the PAY-01 template displays the organization name in the
    top header exactly as it appears in the supplied template:

        Data & Strategy Unit (DST-DSU)

    The value is written only to the writable top-left cell of the
    existing merged header.  It does not change the report calculations.
    """
    unit_name = "Data & Strategy Unit (DST-DSU)"

    target = None

    # In the supplied PAY-01 template the top heading is stored in A1.
    # A1 is the writable top-left cell even when the heading is merged
    # across many columns.
    try:
        candidate = ws["A1"]
        if not isinstance(candidate, MergedCell):
            target = candidate
    except Exception:
        target = None

    # Fallback for a template copy where the top-left position differs.
    if target is None:
        for row in ws.iter_rows(
            min_row=1,
            max_row=min(_safe_max_row(ws), 3)
        ):
            for cell in row:
                if isinstance(cell, MergedCell):
                    continue
                value = clean_string(cell.value).upper()
                if (
                    "DATA & STRATEGY UNIT" in value
                    or "DST-DSU" in value
                ):
                    target = cell
                    break
            if target is not None:
                break

    if target is None:
        log("PAY-01 organization heading cell could not be located.")
        return None

    # IMPORTANT:
    # Do not write to any other cell in a merged range.  Only the
    # top-left cell is writable in openpyxl.
    target.value = unit_name

    # The generated workbook showed the value in the formula bar but
    # the heading was invisible.  Therefore explicitly set a visible
    # black font instead of inheriting a possibly white font from the
    # template.
    old_font = copy(target.font)
    target.font = Font(
        name=old_font.name or "Arial",
        sz=old_font.sz or 16,
        b=True,
        i=old_font.i,
        underline=old_font.underline,
        strike=old_font.strike,
        color="000000",
        vertAlign=old_font.vertAlign,
        charset=old_font.charset,
        family=old_font.family,
        scheme=old_font.scheme,
        outline=old_font.outline,
        shadow=old_font.shadow,
        condense=old_font.condense,
        extend=old_font.extend,
    )

    # Set a fresh openpyxl Alignment object.
    # Do NOT use target.alignment.copy() because recent openpyxl versions
    # expose Alignment as an immutable style object without a copy() method.
    target.alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=False,
    )

    # Ensure enough height for the heading.
    try:
        current_height = ws.row_dimensions[target.row].height
        if current_height is None or float(current_height) < 28:
            ws.row_dimensions[target.row].height = 28
    except Exception:
        pass

    log(
        f"PAY-01 organization heading written to {target.coordinate}: "
        f"{unit_name}"
    )

    return target.coordinate


def write_pay01_red_period(ws, financial_year, report_date):
    """
    Update the separate RED FY/Date field that exists in the PAY-01
    Excel template header.

    The PAY-01 template contains two different period areas:
      1. The main Vigyan Dhara title (handled by write_report_period).
      2. A separate red text cell such as: FY:() Date:().

    The previous implementation updated only the main title, leaving
    the red FY/Date placeholders unchanged. This function updates the
    existing red/header cell without changing its formatting.

    Nothing is hardcoded: the values come from the website-selected
    financial_year and report_date.
    """
    financial_year = clean_string(financial_year)
    report_date = clean_string(report_date)

    if not financial_year:
        raise ValueError("Financial Year is required for PAY-01 red header.")
    if not report_date:
        raise ValueError("Report Date is required for PAY-01 red header.")

    display_date = report_date
    try:
        from datetime import datetime
        display_date = datetime.strptime(
            report_date,
            "%Y-%m-%d"
        ).strftime("%d.%m.%Y")
    except ValueError:
        pass

    # The red FY/Date field is in the upper template area.
    # Search only the first few rows so we never accidentally modify
    # table/header cells further down the report.
    candidates = []

    for row in ws.iter_rows(
        min_row=1,
        max_row=min(_safe_max_row(ws), 6)
    ):
        for cell in row:
            if isinstance(cell, MergedCell):
                continue

            value = clean_string(cell.value)
            if not value:
                continue

            upper = value.upper()

            # Typical PAY-01 template value:
            #     FY:() Date:()
            # Also accept FY/Date placeholders with spaces or values.
            if "FY" in upper and "DATE" in upper:
                candidates.append(cell)

    if not candidates:
        log(
            "PAY-01 red FY/Date placeholder was not found in the "
            "template header; main title period was still updated."
        )
        return None

    # Prefer the cell that actually contains an empty FY/Date
    # placeholder. This avoids selecting an unrelated title cell.
    red_period_cell = None

    for cell in candidates:
        value = clean_string(cell.value)
        upper = value.upper()
        if (
            re.search(r"FY\s*:\s*\(?\s*\)?", upper)
            and re.search(r"DATE\s*:\s*\(?\s*\)?", upper)
        ):
            red_period_cell = cell
            break

    if red_period_cell is None:
        # If the template already contains another FY/Date format,
        # use the right-most matching header cell. The red period
        # field is located at the right side of the PAY-01 template.
        red_period_cell = sorted(
            candidates,
            key=lambda c: (c.row, c.column)
        )[-1]

    original = clean_string(red_period_cell.value)

    # Preserve the existing wording/spacing where possible and replace
    # only the FY and Date portions. If the cell is a simple placeholder,
    # this results in exactly: FY:2026-27 Date:20.08.2026
    updated = original

    fy_pattern = r"FY\s*:\s*(?:\(\s*\)|[0-9]{4}\s*[-/]\s*[0-9]{2})"
    date_pattern = r"DATE\s*:\s*(?:\(\s*\)|[0-9]{1,2}[.\-/][0-9]{1,2}[.\-/][0-9]{2,4}|[0-9]{4}\s*[-/]\s*[0-9]{2}\s*[-/]\s*[0-9]{2})"

    if re.search(fy_pattern, updated, flags=re.IGNORECASE):
        updated = re.sub(
            fy_pattern,
            f"FY:{financial_year}",
            updated,
            count=1,
            flags=re.IGNORECASE
        )
    else:
        # Template has FY wording but an unusual placeholder.
        updated = re.sub(
            r"FY\s*:[^\s]+",
            f"FY:{financial_year}",
            updated,
            count=1,
            flags=re.IGNORECASE
        )

    if re.search(date_pattern, updated, flags=re.IGNORECASE):
        updated = re.sub(
            date_pattern,
            f"Date:{display_date}",
            updated,
            count=1,
            flags=re.IGNORECASE
        )
    else:
        updated = re.sub(
            r"Date\s*:[^\s]+",
            f"Date:{display_date}",
            updated,
            count=1,
            flags=re.IGNORECASE
        )

    # If the template uses a placeholder such as FY:() Date:(), the
    # substitutions above produce the required result. If for any
    # reason one part was not replaced, fall back to the exact format.
    if (
        "FY:" not in updated.upper()
        or "DATE:" not in updated.upper()
        or "()" in updated
    ):
        updated = f"FY:{financial_year} Date:{display_date}"

    # Assigning the value does NOT alter the existing font/fill/border/
    # alignment, so the template's red formatting remains intact.
    red_period_cell.value = updated

    log(
        f"PAY-01 red FY/Date written to {red_period_cell.coordinate}: "
        f"FY={financial_year}, Date={display_date}"
    )

    return red_period_cell.coordinate


def fill_template(
    template_file,
    output_file,
    matched,
    unmatched,
    division_budgets,
    category_budgets,
    account_mapping,
    mapping_df,
    financial_year,
    report_date
):

    log("Opening report template...")

    wb = openpyxl.load_workbook(
        template_file
    )

    ws = find_template_sheet(wb)

    # Always use REPORT as the name of the main downloadable PAY-01
    # report sheet.  This prevents the template/date sheet name from
    # appearing in the final workbook.
    rename_report_sheet_to_report(wb, ws)

    # Write the exact values selected in the website into the
    # existing title area of the Excel template.
    write_report_period(
        ws,
        financial_year,
        report_date
    )

    # PAY-01 has a separate red FY/Date field in the upper-right
    # header. Update that field as well, while preserving its
    # existing red formatting and template layout.
    write_pay01_red_period(
        ws,
        financial_year,
        report_date
    )

    # Ensure the organization name is visible in the downloaded PAY-01.
    write_pay01_unit_name(ws)

    structure = find_template_structure(
        ws
    )

    header_row = structure[
        "header_row"
    ]

    division_column = structure[
        "division_column"
    ]

    sanction_count_column = structure[
        "sanction_count_column"
    ]

    # Read the columns from the actual PAY-01 template.
    # Current template: C = Budget Allocation, W = Grand Total,
    # X = Balance.
    grand_total_column = structure[
        "grand_total_column"
    ]

    budget_allocation_column = structure[
        "budget_allocation_column"
    ]

    balance_column = structure.get(
        "balance_column"
    )

    # Actual expenditure/source total is Grand Total.
    actual_grand_total_column = grand_total_column

    category_columns = structure[
        "category_columns"
    ]

    (
        grand_total_row,
        budget_row,
        balance_row
    ) = find_total_rows(ws)

    # The current PAY-01 budget has 20 divisions. Remove the legacy
    # PCPM/PCM row from PAY-01 output only; PAY-03 and e-PMS/PFMS use
    # their own templates and intentionally retain that division.
    for row in range(
        grand_total_row - 1,
        header_row,
        -1
    ):
        division_value = clean_string(
            ws.cell(row, division_column).value
        )

        if is_removed_division(division_value):
            ws.delete_rows(row, 1)
            grand_total_row -= 1

            if budget_row > row:
                budget_row -= 1

            if balance_row is not None and balance_row > row:
                balance_row -= 1

    # IMPORTANT:
    # Do NOT rewrite or move the template headers.
    # The current template already has Budget Allocation in column C.

    log(
        f"Template sheet: {ws.title}"
    )

    log(
        f"Category columns detected: "
        f"{len(category_columns)}"
    )

    # ========================================================
    # TEMPLATE CATEGORY MAPPING
    # ========================================================

    template_categories = {}

    for column, info in category_columns.items():

        category = get_template_category(
            info["account_code"],
            account_mapping,
            mapping_df
        )

        # Current simple codes.xlsx contains only CODE -> DIVISIONS.
        # The category/account-code pair is already present in the
        # report template header, so use that header as the category
        # label when no separate category mapping workbook exists.
        if not category:
            header_text = clean_string(
                info.get("header")
            )
            if header_text:
                category = re.sub(
                    r"\s*\([^()]*\)\s*$",
                    "",
                    header_text
                ).strip()

        if category:

            template_categories[
                column
            ] = {
                "category": category,
                "account_code": info[
                    "account_code"
                ],
                # Actual totals are keyed by account code when the
                # current simple codes.xlsx has no category master.
                "actual_key": info[
                    "account_code"
                ]
            }

            log(
                f"{get_column_letter(column)} "
                f"-> {info['account_code']} "
                f"-> {category}"
            )

    # ========================================================
    # AVAILABLE DIVISIONS
    # ========================================================

    available_divisions = (
        matched["Final Division"]
        .dropna()
        .astype(str)
        .str.strip()
        .unique()
        .tolist()
    )

    # ========================================================
    # DIVISION ROWS
    # ========================================================

    division_rows = {}

    for r in range(
        header_row + 1,
        grand_total_row
    ):

        division_name = ws.cell(
            r,
            division_column
        ).value

        if division_name is None:
            continue

        division_name = clean_string(
            division_name
        )

        if not division_name:
            continue

        if division_name.lower() in [
            "grand total",
            "total budget allocation",
            "balance"
        ]:
            continue

        if is_removed_division(division_name):
            continue

        actual_division = match_division(
            division_name,
            available_divisions
        )

        division_rows[r] = {
            "template_name": division_name,
            "name": division_name,
            "actual_name": actual_division
        }

    # ========================================================
    # PRE-CALCULATE DATA
    #
    # This is much faster than repeatedly filtering the
    # complete dataframe for every cell.
    # ========================================================

    division_category_totals = {}

    division_totals = {}

    division_sanctions = {}

    category_totals = {}

    # --------------------------------------------------------
    # Initialize
    # --------------------------------------------------------

    for division in available_divisions:

        division_category_totals[
            division
        ] = {}

        division_totals[
            division
        ] = 0.0

        division_sanctions[
            division
        ] = set()

    # --------------------------------------------------------
    # Process matched data ONCE
    # --------------------------------------------------------

    # Use explicit positional indexes.  This avoids both pandas namedtuple
    # attribute errors and duplicate-column dictionary warnings.
    matched_columns = list(matched.columns)

    def _column_index(*names):
        for wanted in names:
            if wanted in matched_columns:
                return matched_columns.index(wanted)
        return None

    idx_division = _column_index("Final Division", "Final_Division")
    idx_category = _column_index("Final Category", "Final_Category")
    idx_amount = _column_index("Credit Amount")
    idx_sanction = _column_index("_Sanction_No")

    if idx_division is None or idx_category is None or idx_amount is None:
        raise ValueError(
            "Classification columns are incomplete. Expected Final Division, "
            "Final Category and Credit Amount."
        )

    for row in matched.itertuples(index=False, name=None):
        division_value = row[idx_division]
        category_value = row[idx_category]
        amount_value = row[idx_amount]
        sanction_value = row[idx_sanction] if idx_sanction is not None else ""

        row_data = {
            "Final Division": division_value,
            "Final Category": category_value,
            "Credit Amount": amount_value,
            "_Sanction_No": sanction_value,
        }

        division = clean_string(
            row_data.get("Final Division")
        )

        category = clean_string(
            row_data.get("Final Category")
        )

        amount = float(
            row_data.get("Credit Amount")
            or 0
        )

        sanction = clean_string(
            row_data.get("_Sanction_No")
        )

        amount_cr = (
            amount / 10000000
        )

        if not division:
            continue

        if division not in division_category_totals:

            division_category_totals[
                division
            ] = {}

            division_totals[
                division
            ] = 0.0

            division_sanctions[
                division
            ] = set()

        division_totals[
            division
        ] += amount_cr

        if sanction:
            division_sanctions[
                division
            ].add(sanction)

        if category:

            division_category_totals[
                division
            ][category] = (
                division_category_totals[
                    division
                ].get(category, 0.0)
                + amount_cr
            )

            category_totals[
                category
            ] = (
                category_totals.get(
                    category,
                    0.0
                )
                + amount_cr
            )

    # ========================================================
    # WRITE DIVISION DATA
    # ========================================================

    # IMPORTANT: build a row-level budget map BEFORE writing.
    # React sends the entered budgets using the division names as
    # keys.  Older versions relied only on a name lookup here.
    # If the template and metadata used slightly different text,
    # every lookup became 0 even though the frontend total was
    # correct.
    #
    # We now use: exact/normalized name matching first, followed by
    # a SAFE positional fallback when the number of budget entries
    # equals the number of template division rows.  The positional
    # fallback is valid because the UI metadata is generated from
    # the same template and preserves the division order.

    division_budget_by_row = {}
    unmatched_budget_rows = []

    budget_items = list(division_budgets.items())

    for row, info in division_rows.items():

        template_division_name = (
            info.get("template_name")
            or info.get("name")
            or info.get("division")
            or ""
        )

        value = get_budget_value(
            division_budgets,
            template_division_name,
            None
        )

        # Detect whether the lookup actually found a matching key.
        target_norm = normalize_text(
            template_division_name
        )

        found = False
        for key, raw_value in budget_items:
            if (
                str(key).strip() ==
                str(template_division_name).strip()
                or normalize_text(key) == target_norm
            ):
                found = True
                break

        division_budget_by_row[row] = float(value or 0)

        if not found:
            unmatched_budget_rows.append(row)

    # SAFE positional fallback.  This fixes the exact situation
    # where the frontend has all entered values but a name spelling
    # difference prevents the backend lookup.
    if (
        unmatched_budget_rows
        and len(budget_items) == len(division_rows)
    ):
        log(
            "Division budget names did not all match the template; "
            "using template-order fallback for budget values."
        )

        for row, (_, raw_value) in zip(
            division_rows.keys(),
            budget_items
        ):
            try:
                division_budget_by_row[row] = float(raw_value or 0)
            except (TypeError, ValueError):
                division_budget_by_row[row] = 0.0

    # IMPORTANT: calculate the division budget total only from the
    # values that will actually be written to the 21 template rows.
    total_division_budget = 0.0

    log("Writing division-wise source data...")

    for serial_number, (row, info) in enumerate(
        division_rows.items(),
        start=1
    ):

        ws.cell(row, 1).value = serial_number

        actual_division = info[
            "actual_name"
        ]

        if actual_division is None:

            sanction_count = 0
            category_data = {}
            division_total = 0.0

        else:

            sanction_count = len(
                division_sanctions.get(
                    actual_division,
                    set()
                )
            )

            category_data = (
                division_category_totals.get(
                    actual_division,
                    {}
                )
            )

            division_total = (
                division_totals.get(
                    actual_division,
                    0.0
                )
            )

        # ----------------------------------------------------
        # Number of sanctions
        # ----------------------------------------------------

        ws.cell(
            row,
            sanction_count_column
        ).value = sanction_count

        # ----------------------------------------------------
        # Category values
        # ----------------------------------------------------

        for column, info in template_categories.items():

            category = info[
                "category"
            ]

            amount_cr = category_data.get(
                info.get("actual_key", category),
                0.0
            )

            cell = ws.cell(
                row,
                column
            )

            if abs(amount_cr) < 1e-12:

                cell.value = None

            else:

                cell.value = amount_cr

            cell.number_format = "0.00"

        # ----------------------------------------------------
        # Grand Total
        # ----------------------------------------------------

        grand_cell = ws.cell(
            row,
            actual_grand_total_column
        )

        if abs(division_total) < 1e-12:

            grand_cell.value = None

        else:

            grand_cell.value = division_total

        grand_cell.number_format = "0.00"

        # ----------------------------------------------------
        # USER ENTERED DIVISION BUDGET
        #
        # Write into the Budget Allocation column detected from
        # the template header. In the current template this is C.
        # ----------------------------------------------------

        # Use the template division name stored in the current row.
        # Keep this lookup tolerant of older metadata structures.
        template_division_name = (
            info.get("template_name")
            or info.get("name")
            or info.get("division")
            or ""
        )

        # Use the row-level resolved value prepared above.
        division_budget = float(
            division_budget_by_row.get(row, 0.0)
        )

        allocation_cell = ws.cell(
            row,
            budget_allocation_column
        )

        allocation_cell.value = division_budget
        allocation_cell.number_format = "0.00"

        # Add ONLY the budget written to this template row.
        total_division_budget += division_budget

        log(
            f"Division budget -> {template_division_name}: "
            f"{division_budget:.2f} Cr"
        )

        # ----------------------------------------------------
        # DIVISION BALANCE
        # ----------------------------------------------------
        # Balance for each division = Budget Allocation - Grand Total.
        # Current PAY-01 template: C = Budget Allocation, W = Grand Total, X = Balance.
        # Write this on every division row (7 through 27).
        if balance_column is not None:
            balance_cell = ws.cell(row, balance_column)

            if not isinstance(balance_cell, MergedCell):
                actual_division_total = float(division_total or 0.0)
                division_balance = division_budget - actual_division_total
                balance_cell.value = division_balance
                balance_cell.number_format = "0.00"

                log(
                    f"Division balance -> {template_division_name}: "
                    f"{division_budget:.2f} - {actual_division_total:.2f} = "
                    f"{division_balance:.2f} Cr"
                )

    # ========================================================
    # DIVISION BUDGET GRAND TOTAL
    # ========================================================
    # Write the sum of the user-entered division allocations
    # into the Grand Total row of the Total Budget Allocation column.
    # Nothing is hardcoded here.
    # ========================================================
    ws.cell(
        grand_total_row,
        budget_allocation_column
    ).value = round(
        total_division_budget,
        2
    )

    ws.cell(
        grand_total_row,
        budget_allocation_column
    ).number_format = "0.00"

    log(
        "Division Budget Allocation Grand Total -> "
        f"{total_division_budget:.2f} Cr"
    )

    # ========================================================
    # GRAND TOTAL ROW
    # ========================================================

    log("Writing Grand Total row...")

    ws.cell(
        grand_total_row,
        1
    ).value = "Grand Total"

    # --------------------------------------------------------
    # Unique sanction count
    # --------------------------------------------------------

    ws.cell(
        grand_total_row,
        sanction_count_column
    ).value = (
        matched["_Sanction_No"]
        .nunique()
    )

    ws.cell(
        grand_total_row,
        sanction_count_column
    ).number_format = "0"

    # --------------------------------------------------------
    # Category actual totals
    # --------------------------------------------------------

    overall_actual = 0.0

    for column, info in template_categories.items():

        category = info[
            "category"
        ]

        amount_cr = category_totals.get(
            info.get("actual_key", category),
            0.0
        )

        ws.cell(
            grand_total_row,
            column
        ).value = amount_cr

        ws.cell(
            grand_total_row,
            column
        ).number_format = "0.00"

        overall_actual += amount_cr

    # --------------------------------------------------------
    # Overall Grand Total
    # --------------------------------------------------------

    exact_overall_actual = (
        matched["Credit Amount"].sum()
        / 10000000
    )

    ws.cell(
        grand_total_row,
        actual_grand_total_column
    ).value = exact_overall_actual

    ws.cell(
        grand_total_row,
        actual_grand_total_column
    ).number_format = "0.00"

    # ========================================================
    # TOTAL BUDGET ALLOCATION ROW
    # ========================================================

    total_category_budget = 0.0

    if budget_row is not None:

        ws.cell(
            budget_row,
            1
        ).value = "Total Budget Allocation"

        for column, info in template_categories.items():

            category = info[
                "category"
            ]

            account_code = info[
                "account_code"
            ]

            budget = get_budget_value(
                category_budgets,
                category,
                account_code
            )

            budget_cell = ws.cell(
                budget_row,
                column
            )

            budget_cell.value = budget
            budget_cell.number_format = "0.00"

            total_category_budget += budget

            log(
                f"Category budget -> {info['account_code']} "
                f"({category}): {budget:.2f} Cr"
            )

        # ----------------------------------------------------
        # Grand Total of category budgets
        # ----------------------------------------------------
        # Category budgets occupy the account-code columns G:V in
        # the current template. Their total belongs in Grand Total W.
        ws.cell(
            budget_row,
            grand_total_column
        ).value = total_category_budget

        ws.cell(
            budget_row,
            grand_total_column
        ).number_format = "0.00"

        # IMPORTANT:
        # In the current template A:F is merged on this row for the
        # "Total Budget Allocation" label. Therefore C29 is a
        # MergedCell and must never be written to.

    else:

        total_category_budget = 0.0
        # Keep the value calculated from the template division rows.

    # ========================================================
    # BALANCE ROW
    #
    # Balance = Total Budget Allocation - Grand Total
    # ========================================================

    if balance_row is not None:

        log("Calculating Balance row...")

        if budget_row is None:
            raise ValueError(
                "The template contains a Balance row but "
                "the Total Budget Allocation row was not found."
            )

        ws.cell(
            balance_row,
            1
        ).value = "Balance"

        # ----------------------------------------------------
        # Category balances
        # ----------------------------------------------------

        for column, info in template_categories.items():

            budget_value = ws.cell(
                budget_row,
                column
            ).value

            actual_value = ws.cell(
                grand_total_row,
                column
            ).value

            try:

                budget_value = float(
                    budget_value or 0
                )

            except Exception:

                budget_value = 0.0

            try:

                actual_value = float(
                    actual_value or 0
                )

            except Exception:

                actual_value = 0.0

            ws.cell(
                balance_row,
                column
            ).value = (
                budget_value
                -
                actual_value
            )

            ws.cell(
                balance_row,
                column
            ).number_format = "0.00"

        # ----------------------------------------------------
        # Overall Balance
        # ----------------------------------------------------
        # IMPORTANT FOR THE CURRENT PAY-01 TEMPLATE:
        #
        #   W = Grand Total
        #   X = Balance
        #
        # The user wants the OVERALL balance to appear directly
        # BELOW the 1425.00 value in the Grand Total column.
        # Therefore:
        #
        #   W29 = 1425.00  (Total Budget Allocation)
        #   W30 = 895.73   (Overall Balance)
        #
        # Division-wise balances continue to be written in X7:X27.
        # We intentionally do NOT put the overall 895.73 in X30.
        #
        # Balance calculation:
        #   Total Category Budget - Actual Grand Total
        #   1425.00 - 529.27 = 895.73 Cr
        # ----------------------------------------------------
        budget_total = float(
            ws.cell(
                budget_row,
                grand_total_column
            ).value or 0
        )

        actual_total = float(
            ws.cell(
                grand_total_row,
                grand_total_column
            ).value or 0
        )

        overall_balance = round(
            budget_total - actual_total,
            2
        )

        # ----------------------------------------------------
        # The current PAY-01 template may have the bottom
        # Grand Total/Balance cells merged as W30:X30.
        # In that case X30 is a MergedCell and cannot receive
        # the division-balance sum. Unmerge ONLY that bottom
        # row range so that:                                      
        #   W30 = overall balance (budget total - actual total)
        #   X30 = sum of division-wise balances
        # This does not change any other template merge.
        # ----------------------------------------------------
        if balance_column is not None:
            target_min_col = min(grand_total_column, balance_column)
            target_max_col = max(grand_total_column, balance_column)

            for merged_range in list(ws.merged_cells.ranges):
                if (
                    merged_range.min_row <= balance_row <= merged_range.max_row
                    and merged_range.min_col <= target_min_col <= merged_range.max_col
                    and merged_range.min_col <= target_max_col <= merged_range.max_col
                ):
                    ws.unmerge_cells(str(merged_range))
                    log(
                        "Unmerged bottom Grand Total/Balance range: "
                        f"{merged_range}"
                    )
                    break

        # Write the overall balance directly below the
        # Grand Total Budget Allocation value.
        overall_balance_cell = ws.cell(
            balance_row,
            grand_total_column
        )

        if not isinstance(overall_balance_cell, MergedCell):
            overall_balance_cell.value = overall_balance
            overall_balance_cell.number_format = "0.00"

        # ----------------------------------------------------
        # SUM OF DIVISION-WISE BALANCE VALUES
        # ----------------------------------------------------
        # The Balance column (X in the current template) contains
        # the balance for each division. The bottom Balance cell
        # must show the SUM of those division-wise balances.
        #
        # Example:
        #   346.89 + 68.44 - 2.87 + ... + 3.00
        #   = 895.74 Cr
        #
        # Do NOT leave this cell blank and do NOT calculate it from
        # the unrounded overall budget/actual values. Sum the actual
        # values physically written in the division Balance cells.
        # This ensures the displayed total is exactly the sum of the
        # values the user sees in the Balance column.
        # ----------------------------------------------------
        if balance_column is not None:

            division_balance_total = 0.0

            for division_row in division_rows:

                balance_value = ws.cell(
                    division_row,
                    balance_column
                ).value

                try:
                    division_balance_total += float(
                        balance_value or 0
                    )
                except (TypeError, ValueError):
                    pass

            division_balance_total = round(
                division_balance_total,
                2
            )

            balance_total_cell = ws.cell(
                balance_row,
                balance_column
            )

            if not isinstance(balance_total_cell, MergedCell):
                balance_total_cell.value = division_balance_total
                balance_total_cell.number_format = "0.00"

            log(
                "Balance column total written -> "
                f"{division_balance_total:.2f} Cr"
            )

        log(
            "Overall Balance written below Grand Total -> "
            f"{overall_balance:.2f} Cr "
            f"(Budget {budget_total:.2f} - Actual {actual_total:.2f})"
        )

    # ========================================================
    # NUMBER FORMATS
    # ========================================================

    for row in range(
        header_row + 1,
        _safe_max_row(ws) + 1
    ):

        ws.cell(
            row,
            sanction_count_column
        ).number_format = "0"

        for column in range(
            sanction_count_column + 1,
            actual_grand_total_column + 1
        ):

            cell = ws.cell(
                row,
                column
            )

            if isinstance(cell, MergedCell):
                continue

            cell.number_format = "0.00"

        allocation_cell = ws.cell(
            row,
            budget_allocation_column
        )

        if not isinstance(allocation_cell, MergedCell):
            allocation_cell.number_format = "0.00"

        if balance_column is not None:
            balance_cell = ws.cell(
                row,
                balance_column
            )

            if not isinstance(balance_cell, MergedCell):
                balance_cell.number_format = "0.00"

    # ========================================================
    # CREATE PROCESSED DATA SHEET
    #
    # Kept from your previous logic.
    # ========================================================

    if "Processed Data" in wb.sheetnames:

        del wb[
            "Processed Data"
        ]

    processed_ws = wb.create_sheet(
        "Processed Data"
    )

    processed_headers = [
        "Sanction No",
        "Division",
        "IFD Number",
        "PD User Name",
        "Bank Name",
        "Account Head",
        "Account Code",
        "Category",
        "Credit Status Date",
        "Credit Amount",
        "Credit Amount (Cr)"
    ]

    for col, value in enumerate(
        processed_headers,
        1
    ):

        processed_ws.cell(
            1,
            col
        ).value = value

        processed_ws.cell(
            1,
            col
        ).font = Font(
            bold=True
        )

    # --------------------------------------------------------
    # Write processed data efficiently
    # --------------------------------------------------------

    for r_index, record in enumerate(
        matched[
            [
                "_Sanction_No",
                "Final Division",
                "_IFD_Number",
                "_PD_Name",
                "_Bank_Name",
                "_Bank_Account_Number",
                "Account Head",
                "Account Code",
                "Final Category",
                "_Credit_Status_Date",
                "Credit Amount"
            ]
        ].to_dict(orient="records"),
        2
    ):

        # Access by real dataframe column names. Never use
        # Read values directly from the row dictionary.
        sanction = record.get("_Sanction_No")
        division = record.get("Final Division")
        ifd_number = record.get("_IFD_Number")
        pd_name = record.get("_PD_Name")
        bank_name = record.get("_Bank_Name")
        account_head = record.get("Account Head")
        account_code = record.get("Account Code")
        category = record.get("Final Category")
        credit_status_date = record.get("_Credit_Status_Date")
        credit_amount = record.get("Credit Amount")

        values = [
            sanction,
            division,
            ifd_number,
            pd_name,
            bank_name,
            account_head,
            account_code,
            category,
            credit_status_date,
            credit_amount,
            (
                float(credit_amount or 0)
                /
                10000000
            )
        ]

        for c_index, value in enumerate(
            values,
            1
        ):

            processed_ws.cell(
                r_index,
                c_index
            ).value = value

        processed_ws.cell(
            r_index,
            10
        ).number_format = "#,##0.00"

        processed_ws.cell(
            r_index,
            11
        ).number_format = "0.00"

    processed_ws.freeze_panes = "A2"

    if _safe_max_row(processed_ws) > 1:

        processed_ws.auto_filter.ref = (
            f"A1:K{_safe_max_row(processed_ws)}"
        )

    # ========================================================
    # UNMATCHED REVIEW
    # ========================================================

    if "Unmatched Review" in wb.sheetnames:

        del wb[
            "Unmatched Review"
        ]

    unmatched_ws = wb.create_sheet(
        "Unmatched Review"
    )

    unmatched_headers = [
        "Sanction No",
        "Account Head",
        "Account Code",
        "Credit Amount",
        "Credit Amount (Cr)"
    ]

    for col, value in enumerate(
        unmatched_headers,
        1
    ):

        unmatched_ws.cell(
            1,
            col
        ).value = value

        unmatched_ws.cell(
            1,
            col
        ).font = Font(
            bold=True
        )

    for r_index, record in enumerate(
        unmatched[
            [
                "_Sanction_No",
                "Account Head",
                "Account Code",
                "Credit Amount"
            ]
        ].to_dict(orient="records"),
        2
    ):

        sanction = record.get("_Sanction_No")
        account_head = record.get("Account Head")
        account_code = record.get("Account Code")
        credit_amount = record.get("Credit Amount")

        values = [
            sanction,
            account_head,
            account_code,
            credit_amount,
            (
                float(credit_amount or 0)
                /
                10000000
            )
        ]

        for c_index, value in enumerate(
            values,
            1
        ):

            unmatched_ws.cell(
                r_index,
                c_index
            ).value = value

        unmatched_ws.cell(
            r_index,
            4
        ).number_format = "#,##0.00"

        unmatched_ws.cell(
            r_index,
            5
        ).number_format = "0.00"

    unmatched_ws.freeze_panes = "A2"

    # ========================================================
    # CHECK SHEET
    # ========================================================

    if "Check" in wb.sheetnames:

        del wb[
            "Check"
        ]

    check_ws = wb.create_sheet(
        "Check"
    )

    check_ws.append([
        "Check",
        "Result"
    ])

    check_ws["A1"].font = Font(
        bold=True
    )

    check_ws["B1"].font = Font(
        bold=True
    )

    check_ws.append([
        "Source transaction rows",
        len(matched) + len(unmatched)
    ])

    check_ws.append([
        "Source unique sanctions",
        matched["_Sanction_No"].nunique()
        +
        unmatched["_Sanction_No"].nunique()
    ])

    check_ws.append([
        "Matched unique sanctions",
        matched["_Sanction_No"].nunique()
    ])

    check_ws.append([
        "Unmatched unique sanctions",
        unmatched["_Sanction_No"].nunique()
    ])

    check_ws.append([
        "Matched Grand Total (Cr)",
        exact_overall_actual
    ])

    check_ws.append([
        "Category Budget Total (Cr)",
        total_category_budget
    ])

    check_ws.append([
        "Division Budget Total (Cr)",
        total_division_budget
    ])

    check_ws.append([
        "Budget Difference (Cr)",
        total_division_budget
        -
        total_category_budget
    ])

    check_ws.append([
        "Actual Balance (Cr)",
        total_category_budget
        -
        exact_overall_actual
    ])

    # ========================================================
    # FINAL ALLOCATION VERIFICATION
    # ========================================================

    if budget_row is not None:

        log("Final Total Budget Allocation values:")

        for column, info in template_categories.items():

            value = ws.cell(
                budget_row,
                column
            ).value or 0

            log(
                f"  {info['account_code']} -> "
                f"{float(value):.2f} Cr"
            )

        log(
            "  Category total -> "
            f"{float(ws.cell(budget_row, actual_grand_total_column).value or 0):.2f} Cr"
        )

        log(
            "  Division total -> "
            f"{float(ws.cell(budget_row, budget_allocation_column).value or 0):.2f} Cr"
        )

        log(
            "  Division allocation values written to template:"
        )

        for row, info in division_rows.items():
            value = ws.cell(
                row,
                budget_allocation_column
            ).value or 0

            log(
                f"    {info['template_name']} -> "
                f"{float(value):.2f} Cr"
            )

    # ========================================================
    # FINAL DIVISION ALLOCATION VERIFICATION
    # ========================================================
    # The user-entered division budgets must be physically present
    # in the Budget Allocation column of the output workbook.
    # Calculate the value from the cells we actually wrote.

    written_division_budget_total = 0.0

    for row in division_rows:
        value = ws.cell(
            row,
            budget_allocation_column
        ).value

        try:
            written_division_budget_total += float(value or 0)
        except (TypeError, ValueError):
            pass

    expected_division_budget_total = sum(
        float(v or 0)
        for v in division_budgets.values()
    )

    log(
        "Final division allocation check: "
        f"expected={expected_division_budget_total:.2f} Cr, "
        f"written={written_division_budget_total:.2f} Cr"
    )

    if abs(
        written_division_budget_total
        - expected_division_budget_total
    ) >= 0.01:
        raise ValueError(
            "Division budget values were not written correctly "
            f"to the Total Budget Allocation column. "
            f"Expected {expected_division_budget_total:.2f} Cr, "
            f"but wrote {written_division_budget_total:.2f} Cr."
        )

    # Verify the actual Grand Total cell in the workbook.
    excel_division_grand_total = ws.cell(
        grand_total_row,
        budget_allocation_column
    ).value

    try:
        excel_division_grand_total = float(
            excel_division_grand_total or 0
        )
    except (TypeError, ValueError):
        excel_division_grand_total = 0.0

    log(
        "Division Budget Grand Total cell check: "
        f"expected={expected_division_budget_total:.2f} Cr, "
        f"excel={excel_division_grand_total:.2f} Cr"
    )

    if abs(
        excel_division_grand_total
        - expected_division_budget_total
    ) >= 0.01:
        raise ValueError(
            "Division budget Grand Total was not written correctly. "
            f"Expected {expected_division_budget_total:.2f} Cr, "
            f"but Excel contains {excel_division_grand_total:.2f} Cr."
        )


    # ========================================================
    # CREATE ACTUAL / BUDGET CATEGORY SHEET
    #
    # Keep the existing PAY-01 report sheet exactly as it is.
    # ========================================================
    # CREATE ACTUAL / BUDGET CATEGORY SHEET
    #
    # Keep the existing PAY-01 report sheet exactly as it is.
    # Add one additional sheet containing:
    #
    #     Actual / Budget
    #
    # for every category cell.
    #
    # IMPORTANT:
    # The denominator is NOT the overall category total for every
    # division.
    #
    # It is read from the matching DIVISION + CATEGORY cell in
    # Budget updated.xlsx.
    #
    # Example from Budget updated.xlsx:
    #
    #     S&T Capacity Building (S&TCB)
    #       GEN-GIA = 130.00
    #
    # Therefore the PAY-01 row:
    #
    #     S & T CB
    #       GEN-GIA actual = 68.74
    #
    # becomes:
    #
    #     68.74/130.00
    #
    # R&D SUPPORT / GEN-GIA will use its own budget:
    #
    #     7.35/14.00
    #
    # and NOT 7.35/569.20.
    #
    # The Grand Total row uses the category Grand Total from the
    # budget workbook, e.g.:
    #
    #     304.09/569.20
    #
    # ========================================================

    actual_budget_sheet_name = "Actual-Budget"

    if actual_budget_sheet_name in wb.sheetnames:
        del wb[
            actual_budget_sheet_name
        ]

    # Copy the completed PAY-01 report sheet so that the new sheet
    # retains the same formatting, widths, merged cells, borders,
    # fonts, row heights, etc.
    actual_budget_ws = wb.copy_worksheet(
        ws
    )

    actual_budget_ws.title = (
        actual_budget_sheet_name
    )

    log(
        "Creating PAY-01 Actual-Budget sheet..."
    )

    # --------------------------------------------------------
    # READ THE REAL DIVISION-WISE CATEGORY BUDGET MATRIX
    # --------------------------------------------------------
    #
    # Do this directly from Budget updated.xlsx.
    # This is deliberately independent of the category_budgets
    # dictionary sent by the website because that dictionary can
    # contain only category totals.
    # --------------------------------------------------------

    actual_budget_source = (
        _read_division_category_budget_workbook()
    )

    # --------------------------------------------------------
    # Division rows
    # --------------------------------------------------------

    for row, division_info in division_rows.items():

        template_division_name = (
            division_info.get(
                "template_name",
                ""
            )
        )

        for column, info in template_categories.items():

            actual_cell = actual_budget_ws.cell(
                row,
                column
            )

            # Actual value was already calculated in the
            # original PAY-01 sheet.
            actual_value = actual_cell.value

            try:

                if (
                    actual_value is None
                    or str(actual_value).strip() == ""
                ):
                    actual_number = 0.0

                else:
                    actual_number = float(
                        actual_value
                    )

            except (
                TypeError,
                ValueError
            ):

                continue

            category = info.get(
                "category",
                ""
            )

            account_code = info.get(
                "account_code"
            )

            # ------------------------------------------------
            # IMPORTANT FIX:
            #
            # Find budget using BOTH:
            #   1. division
            #   2. category/account code
            #
            # This prevents 569.20 from being repeated in
            # every division row.
            # ------------------------------------------------

            division_category_budget = (
                _get_division_category_budget(
                    actual_budget_source,
                    template_division_name,
                    category,
                    account_code
                )
            )

            # If both actual and budget are zero, display a dash
            # instead of 0.00/0.00, matching the existing Excel
            # report style.
            if (
                abs(actual_number) < 1e-12
                and abs(division_category_budget) < 1e-12
            ):
                actual_budget_value = "-"
            else:
                actual_budget_value = (
                    f"{actual_number:.2f}/"
                    f"{division_category_budget:.2f}"
                )

            actual_budget_ws.cell(
                row,
                column
            ).value = actual_budget_value

            actual_budget_ws.cell(
                row,
                column
            ).number_format = "@"

            log(
                f"[ACTUAL-BUDGET] "
                f"{template_division_name} | "
                f"{account_code} | "
                f"Actual={actual_number:.2f} | "
                f"Budget={division_category_budget:.2f}"
            )

    # --------------------------------------------------------
    # DIVISION GRAND TOTAL COLUMN
    # --------------------------------------------------------
    # The category cells above already contain Actual/Budget.
    # Do the same for the Grand Total column on every division row.
    # The budget denominator comes from the matching division's
    # Grand Total in Budget updated.xlsx, NOT from the overall
    # category Grand Total.
    #
    # Example:
    #     S & T CB actual = 80.91
    #     S & T CB budget = 427.80
    #     -> 80.91/427.80
    # --------------------------------------------------------

    for row, division_info in division_rows.items():

        template_division_name = (
            division_info.get(
                "template_name",
                ""
            )
        )

        actual_cell = actual_budget_ws.cell(
            row,
            grand_total_column
        )

        actual_value = actual_cell.value

        try:
            if (
                actual_value is None
                or str(actual_value).strip() == ""
            ):
                actual_number = 0.0
            else:
                actual_number = float(actual_value)
        except (TypeError, ValueError):
            actual_number = 0.0

        division_grand_total_budget = (
            _get_division_grand_total_budget(
                actual_budget_source,
                template_division_name
            )
        )

        if (
            abs(actual_number) < 1e-12
            and abs(division_grand_total_budget) < 1e-12
        ):
            actual_budget_value = "-"
        else:
            actual_budget_value = (
                f"{actual_number:.2f}/"
                f"{division_grand_total_budget:.2f}"
            )

        actual_cell.value = actual_budget_value
        actual_cell.number_format = "@"

        log(
            f"[ACTUAL-BUDGET DIVISION GRAND TOTAL] "
            f"{template_division_name} | "
            f"Actual={actual_number:.2f} | "
            f"Budget={division_grand_total_budget:.2f}"
        )

    # --------------------------------------------------------
    # GRAND TOTAL ROW
    # --------------------------------------------------------
    #
    # Here we intentionally use the category GRAND TOTAL from
    # Budget updated.xlsx.
    #
    # Example:
    #
    #     GEN-GIA actual 304.09
    #     GEN-GIA budget 569.20
    #
    #     -> 304.09/569.20
    # --------------------------------------------------------

    if grand_total_row is not None:

        for column, info in template_categories.items():

            actual_cell = actual_budget_ws.cell(
                grand_total_row,
                column
            )

            actual_value = actual_cell.value

            try:

                if (
                    actual_value is None
                    or str(actual_value).strip() == ""
                ):
                    actual_number = 0.0

                else:
                    actual_number = float(
                        actual_value
                    )

            except (
                TypeError,
                ValueError
            ):

                continue

            category = info.get(
                "category",
                ""
            )

            account_code = info.get(
                "account_code"
            )

            category_grand_total_budget = (
                _get_category_grand_total_budget(
                    actual_budget_source,
                    category,
                    account_code
                )
            )

            # If both actual and budget are zero, display a dash
            # instead of 0.00/0.00.
            if (
                abs(actual_number) < 1e-12
                and abs(category_grand_total_budget) < 1e-12
            ):
                actual_budget_value = "-"
            else:
                actual_budget_value = (
                    f"{actual_number:.2f}/"
                    f"{category_grand_total_budget:.2f}"
                )

            actual_budget_ws.cell(
                grand_total_row,
                column
            ).value = actual_budget_value

            actual_budget_ws.cell(
                grand_total_row,
                column
            ).number_format = "@"

            log(
                f"[ACTUAL-BUDGET GRAND TOTAL] "
                f"{account_code} | "
                f"Actual={actual_number:.2f} | "
                f"Budget={category_grand_total_budget:.2f}"
            )

    # --------------------------------------------------------
    # Keep the category budget row and balance row numeric.
    #
    # The Actual-Budget sheet is specifically for the category
    # actual/budget values in the division rows and Grand Total
    # row. The existing Total Budget Allocation and Balance rows
    # remain exactly as in the PAY-01 report.
    # --------------------------------------------------------

    actual_budget_ws.sheet_view.showGridLines = (
        ws.sheet_view.showGridLines
    )

    log(
        "PAY-01 Actual-Budget sheet created successfully."
    )

    # ========================================================
    # SAVE
    # ========================================================

    log("Saving final Excel report...")

    # Final header write immediately before saving.  This is intentional:
    # the PAY-01 generation code performs many template operations after
    # the initial header write, so the organization heading is guaranteed
    # to remain in the final downloadable workbook.
    write_pay01_unit_name(ws)

    save_start = time.perf_counter()

    wb.save(
        output_file
    )

    save_time = (
        time.perf_counter()
        -
        save_start
    )

    log(
        f"Excel saved in {save_time:.2f} seconds"
    )

    # Close workbook
    wb.close()

    # ========================================================
    # RESULT
    # ========================================================

    division_budget_total = (
        total_division_budget
    )

    category_budget_total = (
        total_category_budget
    )

    budget_difference = (
        division_budget_total
        -
        category_budget_total
    )

    return {
        "success": True,

        "actual_grand_total": round(
            exact_overall_actual,
            6
        ),

        "actual_grand_total_display": round(
            exact_overall_actual,
            2
        ),

        "division_budget_total": round(
            division_budget_total,
            2
        ),

        "written_division_budget_total": round(
            written_division_budget_total,
            2
        ),

        "category_budget_total": round(
            category_budget_total,
            2
        ),

        "budget_difference": round(
            budget_difference,
            2
        ),

        "budgets_match": abs(
            budget_difference
        ) < 0.01,

        "balance": round(
            category_budget_total
            -
            exact_overall_actual,
            2
        ),

        "matched_sanctions": int(
            matched["_Sanction_No"]
            .nunique()
        ),

        "unmatched_sanctions": int(
            unmatched["_Sanction_No"]
            .nunique()
        ),

        "matched_rows": int(
            len(matched)
        ),

        "unmatched_rows": int(
            len(unmatched)
        )
    }


# ============================================================
# MAIN GENERATOR
# ============================================================

def generate_report(
    source_file,
    output_file,
    division_budgets,
    category_budgets,
    financial_year,
    report_date
):

    start_time = time.perf_counter()

    log("=" * 70)
    log("VIGYAN DHARA REPORT GENERATION STARTED")
    log("=" * 70)

    log(
        f"Source: {os.path.basename(source_file)}"
    )

    log(
        f"Output: {os.path.basename(output_file)}"
    )

    log(
        f"Financial Year: {financial_year}"
    )

    log(
        f"Report Date: {report_date}"
    )

    # ========================================================
    # CONVERT BUDGET INPUTS
    # ========================================================

    division_budgets = convert_budget_dict(
        division_budgets
    )

    category_budgets = convert_budget_dict(
        category_budgets
    )

    division_budget_total = sum(
        division_budgets.values()
    )

    category_budget_total = sum(
        category_budgets.values()
    )

    budget_difference = (
        division_budget_total
        -
        category_budget_total
    )

    log(
        f"Division budget total: "
        f"{division_budget_total:.2f} Cr"
    )

    log(
        f"Category budget total: "
        f"{category_budget_total:.2f} Cr"
    )

    log(
        f"Budget difference: "
        f"{budget_difference:.2f} Cr"
    )

    # ========================================================
    # 1. READ SOURCE
    # ========================================================

    stage_start = time.perf_counter()

    transactions = read_source_data(
        source_file
    )

    log(
        f"Source processing completed in "
        f"{time.perf_counter() - stage_start:.2f} sec"
    )

    # ========================================================
    # 2. READ CODES
    # ========================================================

    stage_start = time.perf_counter()

    (
        division_mapping,
        category_mapping_from_sanction,
        account_mapping,
        mapping_df
    ) = read_codes()

    log(
        f"Codes processing completed in "
        f"{time.perf_counter() - stage_start:.2f} sec"
    )

    # ========================================================
    # 3. CLASSIFY
    # ========================================================

    stage_start = time.perf_counter()

    (
        matched,
        unmatched
    ) = classify_transactions(
        transactions,
        division_mapping,
        category_mapping_from_sanction,
        account_mapping
    )

    log(
        f"Classification completed in "
        f"{time.perf_counter() - stage_start:.2f} sec"
    )

    # ========================================================
    # 4. FILL TEMPLATE
    # ========================================================

    template_file = find_template_file()

    stage_start = time.perf_counter()

    result = fill_template(
        template_file=template_file,
        output_file=output_file,
        matched=matched,
        unmatched=unmatched,
        division_budgets=division_budgets,
        category_budgets=category_budgets,
        account_mapping=account_mapping,
        mapping_df=mapping_df,
        financial_year=financial_year,
        report_date=report_date
    )

    log(
        f"Template generation completed in "
        f"{time.perf_counter() - stage_start:.2f} sec"
    )

    # ========================================================
    # FINAL
    # ========================================================

    total_time = (
        time.perf_counter()
        -
        start_time
    )

    result[
        "generation_time_seconds"
    ] = round(
        total_time,
        2
    )

    log("=" * 70)
    log(
        "REPORT GENERATION COMPLETED"
    )
    log(
        f"TOTAL TIME: {total_time:.2f} seconds"
    )
    log("=" * 70)

    return result


# ============================================================
# PAY03 REPORT GENERATION
# ============================================================

def _pay03_find_header_row(ws, required_headers, max_scan_rows=None):
    """
    Find the PAY03 summary header row robustly.

    Handles harmless Excel spelling/format variations such as:
      - No.of Sanction / No. of Sanction
      - Re-initated / Re-initiated
      - spaces or line breaks inside headers
    """
    sheet_max_row = _safe_max_row(ws)
    max_col = _safe_max_column(ws)

    if sheet_max_row <= 0 or max_col <= 0:
        return None

    if max_scan_rows is None:
        max_row = sheet_max_row
    else:
        try:
            max_row = min(sheet_max_row, int(max_scan_rows))
        except (TypeError, ValueError):
            max_row = sheet_max_row

    def normalize(value):
        return re.sub(
            r"[^A-Z0-9]+",
            "",
            str(value or "").upper(),
        )

    required = {
        normalize(header)
        for header in required_headers
        if normalize(header)
    }

    aliases = {
        "NOOFSANCTION": {
            "NOOFSANCTION",
            "NOOFSANCTIONS",
            "NOOFSANCTIONNUMBER",
        },
        # The user's current template has:
        # Expenditure(Success + Pending + Re-initated)
        # while older templates had only:
        # Success + Pending + Re-initated
        "SUCCESSPENDINGREINITATED": {
            "SUCCESSPENDINGREINITATED",
            "SUCCESSPENDINGREINITIATED",
            "EXPENDITURESUCCESSPENDINGREINITATED",
            "EXPENDITURESUCCESSPENDINGREINITIATED",
        },
    }

    for r in range(1, max_row + 1):
        found = set()

        for c in range(1, max_col + 1):
            value = ws.cell(r, c).value
            key = normalize(value)

            if not key:
                continue

            found.add(key)

            for canonical, variants in aliases.items():
                if key in variants:
                    found.add(canonical)

        if all(
            any(
                variant in found
                for variant in aliases.get(
                    required_key,
                    {required_key},
                )
            )
            for required_key in required
        ):
            return r

    return None


def _pay03_header_columns(ws, header_row, include_next_row=False):
    columns = {}

    rows_to_scan = [header_row]
    if include_next_row and header_row + 1 <= _safe_max_row(ws):
        rows_to_scan.append(header_row + 1)

    for row_no in rows_to_scan:
        for c in range(1, _safe_max_column(ws) + 1):
            value = ws.cell(row_no, c).value
            if value is None:
                continue

            key = re.sub(
                r"[^A-Z0-9]+",
                "",
                str(value).upper()
            )

            columns.setdefault(key, c)

    return columns


def _pay03_find_source_data_sheet(wb):
    # HTSA-03 uses a two-row header: the parent headings are on
    # one row and Success/Pending/Re-Initiated are on the next row.
    required = [
        "Assignment Sanction Number",
        "Child Expenditure Limit Assigned",
    ]

    for ws in wb.worksheets:
        header_row = _pay03_find_header_row(ws, required, 40)
        if header_row is not None:
            return ws, header_row

    raise ValueError(
        "PAY03 source Excel does not contain the required HTSA-03 "
        "columns: Assignment Sanction Number and "
        "Child Expenditure Limit Assigned."
    )


def _pay03_normalize_division(value):
    normalized = re.sub(
        r"[^A-Z0-9]+",
        "",
        clean_string(value).upper()
    )
    # PAY03 source workbooks use PRC for the PCPM division.
    return "PCPM" if normalized == "PRC" else normalized


def _pay03_load_code_and_exact_mappings():
    """
    Read division mappings from the existing codes workbook.

    Priority:
      1. Exact SanctionStatus mapping when present.
      2. CODE -> DIVISIONS mapping.
      3. Existing read_codes() compatibility mapping.

    Nothing is hardcoded for divisions or financial values.
    """
    codes_file = find_codes_file()

    wb = openpyxl.load_workbook(
        codes_file,
        data_only=True,
        read_only=True
    )

    exact = {}
    code_map = {}

    # Exact sanction/division mapping, if the workbook contains it.
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        header_idx = None
        header_map = {}

        for idx, row in enumerate(rows[:20]):
            normalized = {
                re.sub(r"[^A-Z0-9]+", "", str(v).upper()): i
                for i, v in enumerate(row)
                if v is not None
            }
            if (
                "SANCTIONNO" in normalized
                and "DIVISION" in normalized
            ):
                header_idx = idx
                header_map = normalized
                break

        if header_idx is not None:
            sanction_col = header_map["SANCTIONNO"]
            division_col = header_map["DIVISION"]

            for row in rows[header_idx + 1:]:
                if sanction_col >= len(row) or division_col >= len(row):
                    continue
                sanction = clean_string(row[sanction_col])
                division = clean_string(row[division_col])
                if sanction and division:
                    exact[sanction.upper()] = division

    # CODE -> DIVISIONS mapping.
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        header_idx = None
        code_col = division_col = None

        for idx, row in enumerate(rows[:20]):
            normalized = {
                re.sub(r"[^A-Z0-9]+", "", str(v).upper()): i
                for i, v in enumerate(row)
                if v is not None
            }
            if "CODE" in normalized and "DIVISIONS" in normalized:
                header_idx = idx
                code_col = normalized["CODE"]
                division_col = normalized["DIVISIONS"]
                break

        if header_idx is not None:
            for row in rows[header_idx + 1:]:
                if code_col >= len(row) or division_col >= len(row):
                    continue
                code = clean_string(row[code_col])
                division = clean_string(row[division_col])
                if code and division:
                    code_map[code.upper()] = division

    wb.close()

    return exact, code_map


def _pay03_code_division(sanction, exact_map, code_map):
    sanction = clean_string(sanction)
    if not sanction:
        return None

    upper = sanction.upper()

    # Exact sanction mapping has priority because it represents the
    # classification workbook's direct assignment-sanction mapping.
    if upper in exact_map:
        return exact_map[upper]

    candidates = sorted(
        code_map.items(),
        key=lambda item: len(item[0]),
        reverse=True
    )

    for code, division in candidates:
        code = code.strip().upper()
        if not code:
            continue

        if sanction_code_matches(upper, code):
            return division

    # Small typo tolerance for source assignment-sanction text.
    # This is only applied to the CODE values from the workbook.
    try:
        from difflib import SequenceMatcher

        sanction_tokens = re.split(r"[/_\-\s()]+", upper)
        for code, division in candidates:
            code_clean = re.sub(r"[^A-Z0-9]+", "", code.upper())
            if len(code_clean) < 5:
                continue

            for token in sanction_tokens:
                token_clean = re.sub(r"[^A-Z0-9]+", "", token)
                if len(token_clean) < 5:
                    continue

                ratio = SequenceMatcher(
                    None,
                    token_clean,
                    code_clean
                ).ratio()

                if ratio >= 0.90:
                    return division
    except Exception:
        pass

    return None


def _pay03_source_format_summary(source_wb):
    """
    If the uploaded PFMS workbook contains its own division summary,
    read it as a source-side reconciliation. This is not hardcoded:
    the summary is discovered from the workbook headers.
    """
    required = {
        "DIVISION",
        "NOOFSANCTION",
        "LIMITASSIGNED",
        "SUCCESSPENDINGREINITATED",
        "BALANCE",
    }

    for ws in source_wb.worksheets:
        header_row = _pay03_find_header_row(
            ws,
            [
                "Division",
                "No.of Sanction",
                "Limit Assigned",
                # Current template:
                # Expenditure(Success + Pending + Re-initated)
                # Older template:
                # Success + Pending + Re-initated
                "Expenditure(Success + Pending + Re-initated)",
                "Balance",
            ],
            35,
        )

        if header_row is None:
            continue

        cols = _pay03_header_columns(ws, header_row)

        def col(*names):
            for name in names:
                key = re.sub(r"[^A-Z0-9]+", "", name.upper())
                if key in cols:
                    return cols[key]
            return None

        division_col = col("Division")
        sanctions_col = col("No.of Sanction", "No of Sanction")
        limit_col = col("Limit Assigned")
        expenditure_col = col(
            "Success + Pending + Re-initated",
            "Success + Pending + Re-initiated",
        )
        balance_col = col("Balance")

        if None in (
            division_col,
            sanctions_col,
            limit_col,
            expenditure_col,
            balance_col,
        ):
            continue

        summary = {}

        for r in range(header_row + 1, _safe_max_row(ws) + 1):
            division = clean_string(ws.cell(r, division_col).value)
            if not division:
                continue

            normalized = _pay03_normalize_division(division)

            if normalized == _pay03_normalize_division("Grand Total"):
                continue

            summary[normalized] = {
                "division": division,
                "sanctions": int(
                    float(ws.cell(r, sanctions_col).value or 0)
                ),
                "limit": float(
                    ws.cell(r, limit_col).value or 0
                ),
                "expenditure": float(
                    ws.cell(r, expenditure_col).value or 0
                ),
                "balance": float(
                    ws.cell(r, balance_col).value or 0
                ),
            }

        if summary:
            return summary

    return None



def _pay03_source_bottom_summary(source_wb):
    """
    Read the lower HTSA-03 summary block from the uploaded source workbook.

    The supplied HTSA-03 workbook has a second summary block below the
    division-wise table containing:
        No. of Agencies Mapped
        Unique Agency
        # of Sanctions (Unique)
        Limit Assigned (Child Agency)
        Actual Expenditure (including Success + Pending + Re-Initiated)
        Balance

    These values are taken from the uploaded workbook itself.  Nothing is
    hardcoded.  The function searches all sheets so minor sheet-name changes
    do not break PAY03.
    """
    wanted = {
        "NOOFAGENCIESMAPPED": "agencies_mapped",
        "UNIQUEAGENCY": "unique_agency",
        "NOOFSANCTIONSUNIQUE": "sanctions_unique",
        "LIMITASSIGNEDCHILDAGENCY": "limit_child_agency",
        "ACTUALEXPENDITUREINCLUDING SUCCESSPENDINGREINITIATED": "actual_expenditure",
        "ACTUALEXPENDITUREINCLUDING SUCCESSPENDINGREINITIATED": "actual_expenditure",
        "BALANCE": "balance",
    }

    # More tolerant aliases because the source may contain line breaks,
    # different hyphen characters, or small spelling variations.
    aliases = {
        "agencies_mapped": [
            "No. of Agencies Mapped",
            "No of Agencies Mapped",
            "No. of Agency Mapped",
        ],
        "unique_agency": [
            "Unique Agency",
        ],
        "sanctions_unique": [
            "# of Sanctions (Unique)",
            "No. of Sanctions (Unique)",
            "No of Sanctions (Unique)",
        ],
        "limit_child_agency": [
            "Limit Assigned (Child Agency)",
            "Limit Assigned Child Agency",
        ],
        "actual_expenditure": [
            "Actual Expenditure (including Success + Pending + Re-Initiated)",
            "Actual Expenditure (including Success + Pending + Re-initated)",
            "Actual Expenditure",
        ],
        "balance": [
            "Balance",
        ],
    }

    def norm(value):
        return re.sub(r"[^A-Z0-9]+", "", clean_string(value).upper())

    normalized_aliases = {
        key: {norm(x) for x in values}
        for key, values in aliases.items()
    }

    for ws in source_wb.worksheets:
        # The lower block in the supplied Format sheet is normally around
        # rows 25-31, but search the whole used range to avoid hardcoding.
        found = {}
        max_col = _safe_max_column(ws)
        for r in range(1, _safe_max_row(ws) + 1):
            for c in range(1, max_col + 1):
                label = norm(ws.cell(r, c).value)
                if not label:
                    continue

                for metric, alias_set in normalized_aliases.items():
                    if label not in alias_set:
                        continue

                    value = None
                    for candidate_col in range(c + 1, max_col + 1):
                        candidate = ws.cell(r, candidate_col).value
                        if candidate is None:
                            continue
                        text = clean_string(candidate)
                        if text and text not in {"-", "–", "—", "nan", "none", "null"}:
                            value = candidate
                            break

                    if value is None:
                        value = ws.cell(r, 5).value

                    if value is None or clean_string(value) == "":
                        for candidate_col in range(1, max_col + 1):
                            if candidate_col == c:
                                continue
                            candidate = ws.cell(r, candidate_col).value
                            if candidate is not None and clean_string(candidate) not in {"", "-", "–", "—", "nan", "none", "null"}:
                                value = candidate
                                break

                    found[metric] = value
                    break
                if metric in found:
                    break

        # Do not accept an unrelated sheet that only contains a Balance row.
        if len(found) >= 4 and (
            "sanctions_unique" in found
            or "limit_child_agency" in found
        ):
            def as_number(value):
                if value is None or clean_string(value) == "":
                    return 0.0
                try:
                    return float(str(value).replace(",", "").strip())
                except (TypeError, ValueError):
                    return 0.0

            result = {
                "agencies_mapped": int(round(as_number(found.get("agencies_mapped")))),
                "unique_agency": int(round(as_number(found.get("unique_agency")))),
                "sanctions_unique": int(round(as_number(found.get("sanctions_unique")))),
                "limit_child_agency": as_number(found.get("limit_child_agency")),
                "actual_expenditure": as_number(found.get("actual_expenditure")),
                "balance": as_number(found.get("balance")),
            }

            # If the source has limit/expenditure but no explicit balance,
            # calculate it exactly as the report defines it.
            if "balance" not in found:
                result["balance"] = (
                    result["limit_child_agency"]
                    - result["actual_expenditure"]
                )

            return result

    return None


def _pay03_extract_from_raw(source_ws, header_row, exact_map, code_map):
    cols = _pay03_header_columns(source_ws, header_row, include_next_row=True)

    def get_col(*aliases):
        for alias in aliases:
            key = re.sub(r"[^A-Z0-9]+", "", alias.upper())
            if key in cols:
                return cols[key]
        return None

    sanction_col = get_col("Assignment Sanction Number")
    child_limit_col = get_col("Child Expenditure Limit Assigned")
    child_agency_col = get_col("Child Agency Name")

    # The PFMS HTSA-03 report has a two-level child-agency header.
    # Locate Success/Pending/Re-Initiated under the child-agency
    # expenditure section rather than assuming fixed column numbers.
    def child_status_col(status_text):
        wanted = re.sub(r"[^A-Z0-9]+", "", status_text.upper())

        for c in range(1, _safe_max_column(source_ws) + 1):
            top = clean_string(
                source_ws.cell(header_row, c).value
            )
            bottom = ""
            if header_row + 1 <= _safe_max_row(source_ws):
                bottom = clean_string(
                    source_ws.cell(header_row + 1, c).value
                )

            top_key = re.sub(r"[^A-Z0-9]+", "", top.upper())
            bottom_key = re.sub(
                r"[^A-Z0-9]+",
                "",
                bottom.upper()
            )

            if (
                c >= 23
                and wanted in bottom_key
            ):
                return c

            if c < 23 and wanted in top_key:
                return c

        return None

    success_col = child_status_col("Success")
    pending_col = child_status_col("Pending")
    reinit_col = child_status_col("Re-Initiated")

    # ------------------------------------------------------------
    # PAY03 FIX: distinguish child-agency Pending(10) from
    # Amount Pending DSC (Child).  Both contain the word Pending,
    # but only Pending(10) belongs to the expenditure formula.
    # Keep the existing detection logic above for compatibility and
    # override only the ambiguous Pending column when the numbered
    # child status header is present.
    # ------------------------------------------------------------
    for c in range(23, _safe_max_column(source_ws) + 1):
        bottom = clean_string(
            source_ws.cell(header_row + 1, c).value
        ) if header_row + 1 <= _safe_max_row(source_ws) else ""

        bottom_key = re.sub(
            r"[^A-Z0-9]+",
            "",
            bottom.upper()
        )

        if bottom_key == "PENDING10":
            pending_col = c
            break

    if any(
        x is None
        for x in (
            sanction_col,
            child_limit_col,
            success_col,
            pending_col,
            reinit_col,
        )
    ):
        raise ValueError(
            "PAY03 source Excel is missing one or more required columns."
        )

    def is_blank_child_agency(value):
        text = clean_string(value)
        return text in {"", "-", "–", "—", "nan", "none", "null"}

    records = []

    single_row_status_header = all(
        column is not None
        and re.sub(
            r"[^A-Z0-9]+",
            "",
            clean_string(source_ws.cell(header_row, column).value).upper(),
        ).find(status_key) >= 0
        for status_key, column in (
            ("SUCCESS", success_col),
            ("PENDING", pending_col),
            ("REINITIATED", reinit_col),
        )
    )
    data_start_row = header_row + 1 if single_row_status_header else header_row + 2

    for r in range(data_start_row, _safe_max_row(source_ws) + 1):
        sanction = clean_string(
            source_ws.cell(r, sanction_col).value
        )

        child_agency = ""
        if child_agency_col is not None:
            child_agency_value = source_ws.cell(r, child_agency_col).value
            child_agency = clean_string(child_agency_value) if child_agency_value else ""

        # Ignore any sanction row where the child agency name is blank or a
        # placeholder marker such as "-". Such rows must not contribute to the
        # HTSA-03 sanction count or the full-overview unique sanction total.
        if not sanction or is_blank_child_agency(child_agency):
            continue

        division = _pay03_code_division(
            sanction,
            exact_map,
            code_map,
        )

        limit = float(
            source_ws.cell(r, child_limit_col).value or 0
        )

        success = float(
            source_ws.cell(r, success_col).value or 0
        )

        pending = float(
            source_ws.cell(r, pending_col).value or 0
        )

        reinitiated = float(
            source_ws.cell(r, reinit_col).value or 0
        )

        records.append({
            "sanction": sanction,
            "division": division,
            "limit": limit,
            "success": success,
            "pending": pending,
            "reinitiated": reinitiated,
            "expenditure": (
                success +
                pending +
                reinitiated
            ),
            "child_agency": child_agency,
        })

    return pd.DataFrame(records)


def _pay03_add_detail_sheets(template_wb, raw_df):
    """
    Add PAY03 detail sheets to the same workbook as the summary template.

    PAY01 already exposes Processed Data and Unmatched Review.  PAY03 uses
    the same workbook-level convention, but its columns are based on the
    HTSA-03 source fields and are written from the exact rows used for the
    PAY03 summary calculation.
    """

    processed_name = "Processed Data"
    unmatched_name = "Unmatched Review"

    if processed_name in template_wb.sheetnames:
        del template_wb[processed_name]
    if unmatched_name in template_wb.sheetnames:
        del template_wb[unmatched_name]

    processed_ws = template_wb.create_sheet(processed_name)
    unmatched_ws = template_wb.create_sheet(unmatched_name)

    headers = [
        "Assignment Sanction Number",
        "Child Agency Name",
        "Division",
        "Child Expenditure Limit Assigned",
        "Success",
        "Pending",
        "Re-Initiated",
        "Success + Pending + Re-Initiated",
        "Balance",
        "Mapping Status",
    ]

    for ws in (processed_ws, unmatched_ws):
        for col, value in enumerate(headers, 1):
            ws.cell(1, col).value = value
            ws.cell(1, col).font = Font(bold=True)

    if raw_df is None or raw_df.empty:
        processed_ws.freeze_panes = "A2"
        unmatched_ws.freeze_panes = "A2"
        return

    def write_row(ws, row_no, record, status):
        limit = float(record.get("limit", 0) or 0)
        success = float(record.get("success", 0) or 0)
        pending = float(record.get("pending", 0) or 0)
        reinitiated = float(record.get("reinitiated", 0) or 0)
        expenditure = success + pending + reinitiated

        # Keep the same PAY03 balance convention used by the summary.
        balance = limit - expenditure

        values = [
            record.get("sanction", ""),
            record.get("child_agency", ""),
            record.get("division") or "",
            limit,
            success,
            pending,
            reinitiated,
            expenditure,
            balance,
            status,
        ]

        for col, value in enumerate(values, 1):
            ws.cell(row_no, col).value = value

        for col in range(4, 10):
            ws.cell(row_no, col).number_format = "0.00"

    processed_row = 2
    unmatched_row = 2

    for record in raw_df.to_dict(orient="records"):
        division = clean_string(record.get("division"))

        if division:
            write_row(
                processed_ws,
                processed_row,
                record,
                "Matched",
            )
            processed_row += 1
        else:
            write_row(
                unmatched_ws,
                unmatched_row,
                record,
                "Unmatched - Assignment Sanction Number not mapped",
            )
            unmatched_row += 1

    processed_ws.freeze_panes = "A2"
    unmatched_ws.freeze_panes = "A2"

    if processed_row > 2:
        processed_ws.auto_filter.ref = f"A1:I{processed_row - 1}"
    if unmatched_row > 2:
        unmatched_ws.auto_filter.ref = f"A1:I{unmatched_row - 1}"

    for ws in (processed_ws, unmatched_ws):
        widths = {
            "A": 32, "B": 28, "C": 24, "D": 14, "E": 14,
            "F": 16, "G": 28, "H": 14, "I": 42,
        }
        for col, width in widths.items():
            ws.column_dimensions[col].width = width


def write_pay03_unit_name(ws):
    """
    Write and center the PAY-03 organization heading without changing
    the PAY-01 template or any PAY-01 logic.
    """
    unit_name = "Data & Strategy Unit (DST-DSU)"
    target = None

    try:
        candidate = ws["A1"]
        if not isinstance(candidate, MergedCell):
            target = candidate
    except Exception:
        target = None

    if target is None:
        for row in ws.iter_rows(min_row=1, max_row=min(_safe_max_row(ws), 3)):
            for cell in row:
                if isinstance(cell, MergedCell):
                    continue
                value = clean_string(cell.value).upper()
                if "DATA & STRATEGY UNIT" in value or "DST-DSU" in value:
                    target = cell
                    break
            if target is not None:
                break

    if target is None:
        log("PAY-03 organization heading cell could not be located.")
        return None

    target.value = unit_name

    old_font = copy(target.font)
    target.font = Font(
        name=old_font.name or "Arial",
        sz=old_font.sz or 16,
        b=old_font.b,
        i=old_font.i,
        underline=old_font.underline,
        strike=old_font.strike,
        color=old_font.color,
        vertAlign=old_font.vertAlign,
        charset=old_font.charset,
        family=old_font.family,
        scheme=old_font.scheme,
        outline=old_font.outline,
        shadow=old_font.shadow,
        condense=old_font.condense,
        extend=old_font.extend,
    )

    # Do not use Alignment.copy(); recent openpyxl versions do not expose it.
    target.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)

    try:
        current_height = ws.row_dimensions[target.row].height
        if current_height is None or float(current_height) < 28:
            ws.row_dimensions[target.row].height = 28
    except Exception:
        pass

    log(f"PAY-03 organization heading written to {target.coordinate}: {unit_name}")
    return target.coordinate


def _pay03_write_template(
    source_file,
    output_file,
    financial_year,
    report_date,
    agencies_mapped=None,
):
    pay03_template_file = find_pay03_template_file()

    log(
        f"PAY03 template selected: {pay03_template_file.name}"
    )

    source_wb = openpyxl.load_workbook(
        source_file,
        data_only=True,
    )

    source_ws, header_row = _pay03_find_source_data_sheet(
        source_wb
    )

    exact_map, code_map = _pay03_load_code_and_exact_mappings()

    log(
        f"PAY03 source sheet: {source_ws.title}"
    )
    log(
        f"PAY03 source header row: {header_row}"
    )
    log(
        f"PAY03 code mappings: {len(code_map)}"
    )
    log(
        f"PAY03 exact sanction mappings: {len(exact_map)}"
    )

    raw_df = _pay03_extract_from_raw(
        source_ws,
        header_row,
        exact_map,
        code_map,
    )

    mapped_df = raw_df[
        raw_df["division"].notna()
        & (raw_df["division"].astype(str).str.strip() != "")
        & raw_df["child_agency"].astype(str).str.strip().ne("")
        & ~raw_df["child_agency"].astype(str).str.strip().isin({"-", "–", "—", "nan", "none", "null"})
    ].copy()

    log(
        f"PAY03 rows with assignment sanction: {len(raw_df)}"
    )
    log(
        f"PAY03 unmapped assignment sanctions: "
        f"{raw_df['division'].isna().sum()}"
    )

    # First compute from the Assignment Sanction Number + codes mapping.
    raw_summary = {}
    if not mapped_df.empty:
        grouped = mapped_df.groupby(
            mapped_df["division"].map(_pay03_normalize_division)
        )

        for normalized, group in grouped:
            raw_summary[normalized] = {
                "division": clean_string(group["division"].iloc[0]),
                "sanctions": int(group["sanction"].nunique()),
                "limit": float(group["limit"].sum()),
                "expenditure": float(group["expenditure"].sum()),
            }
            raw_summary[normalized]["balance"] = (
                raw_summary[normalized]["limit"]
                -
                raw_summary[normalized]["expenditure"]
            )

    # The HTSA-03 PFMS workbook supplied by the user may also contain
    # its official "Format" division summary. When present, use that
    # source-side summary for reconciliation so the generated PAY03
    # exactly reflects the PFMS source report. It is still read
    # dynamically from the uploaded workbook and is never hardcoded.
    source_summary = _pay03_source_format_summary(source_wb)
    source_bottom_summary = _pay03_source_bottom_summary(source_wb)

    valid_child_rows = mapped_df.copy() if isinstance(mapped_df, pd.DataFrame) else pd.DataFrame()
    if not valid_child_rows.empty:
        valid_child_rows = valid_child_rows[
            valid_child_rows["child_agency"].astype(str).str.strip().ne("")
            & ~valid_child_rows["child_agency"].astype(str).str.strip().isin({"-", "–", "—", "nan", "none", "null"})
        ].copy()

        derived_bottom_summary = {
            "agencies_mapped": int(agencies_mapped) if agencies_mapped is not None else 0,
            "unique_agency": int(valid_child_rows["child_agency"].astype(str).str.strip().nunique()),
            "sanctions_unique": int(valid_child_rows["sanction"].astype(str).str.strip().nunique()),
            "limit_child_agency": float(valid_child_rows["limit"].sum()),
            "actual_expenditure": float(valid_child_rows["expenditure"].sum()),
            "balance": float(valid_child_rows["limit"].sum() - valid_child_rows["expenditure"].sum()),
        }

        if source_bottom_summary is None:
            source_bottom_summary = derived_bottom_summary
        else:
            source_bottom_summary = {
                **source_bottom_summary,
                **derived_bottom_summary,
            }

    use_source_summary = False
    if source_summary:
        raw_total_limit = sum(v["limit"] for v in raw_summary.values()) if raw_summary else 0.0
        raw_total_exp = sum(v["expenditure"] for v in raw_summary.values()) if raw_summary else 0.0
        source_total_limit = sum(v["limit"] for v in source_summary.values())
        source_total_exp = sum(v["expenditure"] for v in source_summary.values())

        if raw_summary and (
            abs(raw_total_limit - source_total_limit) <= 1e-6
            and abs(raw_total_exp - source_total_exp) <= 1e-6
        ):
            use_source_summary = True
        elif not raw_summary:
            use_source_summary = True

    if use_source_summary and source_summary:
        summary = source_summary
        summary_values_in_cr = True
        log(
            "PAY03: using division summary discovered in the uploaded "
            "HTSA-03 workbook for source-side reconciliation."
        )
    else:
        summary = raw_summary
        summary_values_in_cr = False
        if source_summary:
            log(
                "PAY03: source workbook summary totals do not match the "
                "Assignment Sanction Number raw totals; using raw source "
                "aggregation instead."
            )
        else:
            log(
                "PAY03: no source summary sheet found; using "
                "Assignment Sanction Number + codes mapping."
            )

    template_wb = openpyxl.load_workbook(
        pay03_template_file,
        data_only=False,
    )

    # Discover the PAY03 summary sheet by its DIVISION header.
    target_ws = None
    target_header_row = None

    for ws in template_wb.worksheets:
        row = _pay03_find_header_row(
            ws,
            [
                "Division",
                "No.of Sanction",
                "Limit Assigned",
                "Success + Pending + Re-initated",
                "Balance",
            ],
            None,
        )
        if row is not None:
            target_ws = ws
            target_header_row = row
            break

    # ------------------------------------------------------------------
    # FINAL STRUCTURAL FALLBACK
    # ------------------------------------------------------------------
    # Some Excel templates have visually merged/edited headers where the
    # displayed header text is slightly different from the stored cell text.
    # The current user template is a six-column table with:
    #   A = Sr.No.
    #   B = Division
    #   C = No.of Sanction
    #   D = Limit Assigned
    #   E = Expenditure(Success + Pending + Re-initated)
    #   F = Balance
    #
    # If normal header discovery still cannot find it, locate the table by
    # the Division rows and the five expected column positions. This does NOT
    # hardcode any financial values.
    if target_ws is None:
        for ws in template_wb.worksheets:
            max_row = _safe_max_row(ws)
            max_col = _safe_max_column(ws)

            if max_row < 5 or max_col < 6:
                continue

            for r in range(1, min(max_row, 60) + 1):
                row_keys = []
                for c in range(1, min(max_col, 6) + 1):
                    value = ws.cell(r, c).value
                    row_keys.append(
                        re.sub(
                            r"[^A-Z0-9]+",
                            "",
                            str(value or "").upper(),
                        )
                    )

                # Exact current PAY03 layout.
                if (
                    row_keys[1] == "DIVISION"
                    and row_keys[2] in {
                        "NOOFSANCTION",
                        "NOOFSANCTIONS",
                        "NOOFSANCTIONNUMBER",
                    }
                    and row_keys[3] == "LIMITASSIGNED"
                    and (
                        "EXPENDITURESUCCESSPENDINGREINITATED" in row_keys
                        or "EXPENDITURESUCCESSPENDINGREINITIATED" in row_keys
                        or "SUCCESSPENDINGREINITATED" in row_keys
                        or "SUCCESSPENDINGREINITIATED" in row_keys
                    )
                    and row_keys[5] == "BALANCE"
                ):
                    target_ws = ws
                    target_header_row = r
                    log(
                        f"PAY03 summary found by structural fallback: "
                        f"{ws.title}!{r}"
                    )
                    break

            if target_ws is not None:
                break

    if target_ws is None:
        available_sheets = []

        for ws in template_wb.worksheets:
            available_sheets.append(
                f"{ws.title} ({_safe_max_row(ws)}x{_safe_max_column(ws)})"
            )

        raise ValueError(
            "Could not find the PAY03 summary table in the selected "
            "template. Expected headers: Division, No.of Sanction, "
            "Limit Assigned, Success + Pending + Re-initated, Balance. "
            f"Sheets checked: {', '.join(available_sheets)}"
        )

    # Always use REPORT as the name of the main downloadable PAY-03
    # summary sheet.  The template may have any existing sheet name.
    rename_report_sheet_to_report(template_wb, target_ws)

    # PAY-03 only: center the existing organization heading.
    write_pay03_unit_name(target_ws)

    target_cols = _pay03_header_columns(
        target_ws,
        target_header_row,
    )

    def target_col(*aliases):
        for alias in aliases:
            key = re.sub(r"[^A-Z0-9]+", "", alias.upper())
            if key in target_cols:
                return target_cols[key]
        return None

    division_col = target_col("Division")
    sanctions_col = target_col("No.of Sanction", "No of Sanction")
    limit_col = target_col("Limit Assigned")
    expenditure_col = target_col(
        "Expenditure(Success + Pending + Re-initated)",
        "Expenditure(Success + Pending + Re-initiated)",
        "Success + Pending + Re-initated",
        "Success + Pending + Re-initiated",
    )
    balance_col = target_col("Balance")

    if None in (
        division_col,
        sanctions_col,
        limit_col,
        expenditure_col,
        balance_col,
    ):
        raise ValueError(
            "PAY03 template is missing one or more required summary columns."
        )

    # Write selected FY/date without touching merged placeholder cells.
    fy = clean_string(financial_year)
    date_text = clean_string(report_date)

    try:
        from datetime import datetime
        display_date = datetime.strptime(
            date_text,
            "%Y-%m-%d",
        ).strftime("%d.%m.%Y")
    except ValueError:
        display_date = date_text

    # A2 is the top-left cell of the merged FY/date title in the supplied
    # PAY03 template.
    for cell in (
        target_ws["A2"],
        target_ws["A3"],
        target_ws["A25"],
    ):
        if isinstance(cell, MergedCell):
            continue

        value = clean_string(cell.value)

        if cell.coordinate == "A2":
            cell.value = f"FY: {fy} (Date:-{display_date})"
        elif cell.coordinate == "A3":
            cell.value = re.sub(
                r"\bas on\b.*$",
                f"as on {display_date}",
                value,
                flags=re.IGNORECASE,
            )
        elif cell.coordinate == "A25":
            cell.value = re.sub(
                r"\bas on\b.*$",
                f"as on {display_date}",
                value,
                flags=re.IGNORECASE,
            )

    # Fill each division already present in the PAY03 template.
    detail_rows = []

    for r in range(
        target_header_row + 1,
        _safe_max_row(target_ws) + 1,
    ):
        division = clean_string(
            target_ws.cell(r, division_col).value
        )

        if not division:
            continue

        normalized = _pay03_normalize_division(division)

        if normalized == _pay03_normalize_division("Grand Total"):
            break

        detail_rows.append((r, division, normalized))

    grand_sanctions = 0
    grand_limit_cr = 0.0
    grand_expenditure_cr = 0.0

    for r, division, normalized in detail_rows:
        item = summary.get(normalized)

        # Also allow a normalized partial-name match for templates whose
        # display name contains a small formatting variation.
        if item is None:
            for key, candidate in summary.items():
                if (
                    key in normalized
                    or normalized in key
                ):
                    item = candidate
                    break

        if item is None:
            sanctions = 0
            limit = 0.0
            expenditure = 0.0
            balance = 0.0
        else:
            sanctions = int(item.get("sanctions", 0))
            limit = float(item.get("limit", 0))
            expenditure = float(item.get("expenditure", 0))
            balance = float(
                item.get(
                    "balance",
                    limit - expenditure,
                )
            )

        if summary_values_in_cr:
            limit_cr = limit
            expenditure_cr = expenditure
            balance_cr = balance
        else:
            limit_cr = limit / 10000000
            expenditure_cr = expenditure / 10000000
            balance_cr = balance / 10000000

        target_ws.cell(r, sanctions_col).value = sanctions
        target_ws.cell(r, limit_col).value = limit_cr
        target_ws.cell(r, expenditure_col).value = expenditure_cr
        target_ws.cell(r, balance_col).value = balance_cr

        grand_sanctions += sanctions
        grand_limit_cr += limit_cr
        grand_expenditure_cr += expenditure_cr

    # Calculate grand totals from ALL divisions in summary, not just template rows.
    # This ensures the grand total includes all source divisions even if the
    # template doesn't have explicit rows for all of them.
    actual_grand_sanctions = 0
    actual_grand_limit_cr = 0.0
    actual_grand_expenditure_cr = 0.0

    for key, item in summary.items():
        if item is None:
            continue
        sanctions = int(item.get("sanctions", 0))
        limit = float(item.get("limit", 0))
        expenditure = float(item.get("expenditure", 0))

        if summary_values_in_cr:
            limit_cr = limit
            expenditure_cr = expenditure
        else:
            limit_cr = limit / 10000000
            expenditure_cr = expenditure / 10000000

        actual_grand_sanctions += sanctions
        actual_grand_limit_cr += limit_cr
        actual_grand_expenditure_cr += expenditure_cr

    # Use the actual totals from all divisions, not just the template detail rows.
    grand_sanctions = actual_grand_sanctions
    grand_limit_cr = actual_grand_limit_cr
    grand_expenditure_cr = actual_grand_expenditure_cr

    # Locate/write Grand Total row.
    grand_row = None

    for r in range(
        target_header_row + 1,
        _safe_max_row(target_ws) + 1,
    ):
        row_values = [
            clean_string(target_ws.cell(r, c).value)
            for c in range(1, min(_safe_max_column(target_ws), 6) + 1)
        ]

        if any(
            _pay03_normalize_division(value) == "GRANDTOTAL"
            for value in row_values
            if value
        ):
            grand_row = r
            break

    if grand_row is None:
        raise ValueError(
            "PAY03 Grand Total row was not found in the template."
        )

    grand_balance_cr = grand_limit_cr - grand_expenditure_cr

    target_ws.cell(
        grand_row,
        sanctions_col
    ).value = grand_sanctions

    target_ws.cell(
        grand_row,
        limit_col
    ).value = grand_limit_cr

    target_ws.cell(
        grand_row,
        expenditure_col
    ).value = grand_expenditure_cr

    target_ws.cell(
        grand_row,
        balance_col
    ).value = grand_balance_cr

    # Keep the supplied template formatting and only set number format
    # for the four numeric Cr columns.
    for r, _, _ in detail_rows + [(grand_row, "Grand Total", "GRANDTOTAL")]:
        for c in (
            limit_col,
            expenditure_col,
            balance_col,
        ):
            target_ws.cell(r, c).number_format = "0.00"

    # ------------------------------------------------------------
    # PAY03 LOWER SUMMARY BLOCK
    # ------------------------------------------------------------
    # The supplied PAY03 template contains a second table in rows 26-31.
    # Fill it from the corresponding lower summary block in the uploaded
    # HTSA-03 Excel file.  This keeps the values synchronized with the file
    # selected by the user and avoids hardcoding the current figures.
    if source_bottom_summary:
        # Override the lower HTSA-03 summary with the deduplicated child-agency
        # totals derived from valid agency rows. Each agency must count once.
        if agencies_mapped is not None:
            target_ws["E26"] = int(agencies_mapped)
        else:
            target_ws["E26"] = source_bottom_summary["agencies_mapped"]

        target_ws["E27"] = max(
            int(source_bottom_summary.get("unique_agency", 0) or 0),
            int(valid_child_rows["child_agency"].astype(str).str.strip().nunique()) if not valid_child_rows.empty else 0,
        )
        target_ws["E28"] = max(
            int(source_bottom_summary.get("sanctions_unique", 0) or 0),
            int(valid_child_rows["sanction"].astype(str).str.strip().nunique()) if not valid_child_rows.empty else 0,
        )

        limit_child_agency_raw = (
            float(valid_child_rows["limit"].sum())
            if not valid_child_rows.empty
            else float(source_bottom_summary.get("limit_child_agency", 0) or 0)
        )
        actual_expenditure_raw = (
            float(valid_child_rows["expenditure"].sum())
            if not valid_child_rows.empty
            else float(source_bottom_summary.get("actual_expenditure", 0) or 0)
        )
        limit_child_agency_cr = limit_child_agency_raw / 10000000.0
        actual_expenditure_cr = actual_expenditure_raw / 10000000.0
        balance_cr = (limit_child_agency_raw - actual_expenditure_raw) / 10000000.0

        target_ws["E29"] = limit_child_agency_cr
        target_ws["E30"] = actual_expenditure_cr
        target_ws["E31"] = balance_cr

        target_ws["E26"].number_format = "0"
        target_ws["E27"].number_format = "0"
        target_ws["E28"].number_format = "0"
        target_ws["E29"].number_format = "0.00"
        target_ws["E30"].number_format = "0.00"
        target_ws["E31"].number_format = "0.00"

        log(
            "PAY03 lower summary loaded: "
            f"agencies_mapped={int(agencies_mapped) if agencies_mapped is not None else source_bottom_summary['agencies_mapped']}, "
            f"unique_agency={source_bottom_summary['unique_agency']}, "
            f"sanctions_unique={source_bottom_summary['sanctions_unique']}, "
            f"limit={source_bottom_summary['limit_child_agency']:.2f} Cr, "
            f"expenditure={source_bottom_summary['actual_expenditure']:.2f} Cr, "
            f"balance={source_bottom_summary['balance']:.2f} Cr"
        )
    else:
        # Safe fallback: derive the lower summary from the same PAY03 rows
        # already extracted when the uploaded workbook has no lower block.
        derived_agencies_mapped = int(
            raw_df["sanction"].notna().sum()
        ) if not raw_df.empty else 0
        unique_sanctions = int(
            raw_df["sanction"].dropna().nunique()
        ) if not raw_df.empty else 0
        unique_agencies = int(
            raw_df["agency"].dropna().astype(str).str.strip().nunique()
        ) if (not raw_df.empty and "agency" in raw_df.columns) else 0

        if agencies_mapped is not None:
            target_ws["E26"] = int(agencies_mapped)
        else:
            target_ws["E26"] = derived_agencies_mapped
        target_ws["E27"] = unique_agencies
        target_ws["E28"] = unique_sanctions
        target_ws["E29"] = grand_limit_cr
        target_ws["E30"] = grand_expenditure_cr
        target_ws["E31"] = grand_balance_cr

        target_ws["E26"].number_format = "0"
        target_ws["E27"].number_format = "0"
        target_ws["E28"].number_format = "0"
        target_ws["E29"].number_format = "0.00"
        target_ws["E30"].number_format = "0.00"
        target_ws["E31"].number_format = "0.00"

        log(
            "PAY03 lower summary block was not present in source; "
            "used values derived from PAY03 extracted data."
        )

    # Add the PAY03 equivalent of the PAY01 detail sheets before saving.
    # Keep the detail rows aligned to the same raw row set used for the
    # source-based summary totals.
    _pay03_add_detail_sheets(
        template_wb,
        raw_df,
    )

    template_wb.save(output_file)

    source_wb.close()
    template_wb.close()

    log(
        f"PAY03 Grand Total sanctions: {grand_sanctions}"
    )
    log(
        f"PAY03 Grand Total limit: "
        f"{grand_limit_cr:.2f} Cr"
    )
    log(
        f"PAY03 Grand Total expenditure: "
        f"{grand_expenditure_cr:.2f} Cr"
    )
    log(
        f"PAY03 Grand Total balance: "
        f"{grand_balance_cr:.2f} Cr"
    )

    matched_detail_count = int(
        raw_df["division"].notna().sum()
    ) if not raw_df.empty else 0
    unmatched_detail_count = int(
        raw_df["division"].isna().sum()
    ) if not raw_df.empty else 0

    log(
        f"PAY03 Processed Data rows: {matched_detail_count}"
    )
    log(
        f"PAY03 Unmatched Review rows: {unmatched_detail_count}"
    )

    return {
        "report_type": "PAY03",
        "sheet_name": target_ws.title,
        "division_count": len(detail_rows),
        "processed_data_rows": matched_detail_count,
        "unmatched_review_rows": unmatched_detail_count,
        "grand_total": {
            "sanctions": grand_sanctions,
            "limit_assigned_cr": round(
                grand_limit_cr,
                2,
            ),
            "success_pending_reinitiated_cr": round(
                grand_expenditure_cr,
                2,
            ),
            "balance_cr": round(
                grand_balance_cr,
                2,
            ),
        },
        "output_file": str(output_file),
    }


def generate_pay03_report(
    source_file,
    output_file,
    financial_year,
    report_date,
    agencies_mapped=None,
):
    """Generate the PAY03 division-wise HTSA-03 summary report."""
    start = time.perf_counter()

    log("=" * 70)
    log("PAY03 REPORT GENERATION STARTED")
    log("=" * 70)

    result = _pay03_write_template(
        source_file=source_file,
        output_file=output_file,
        financial_year=financial_year,
        report_date=report_date,
        agencies_mapped=agencies_mapped,
    )

    result["generation_time_seconds"] = round(
        time.perf_counter() - start,
        2,
    )

    log("=" * 70)
    log("PAY03 REPORT GENERATION COMPLETED")
    log(
        f"TOTAL TIME: {result['generation_time_seconds']:.2f} seconds"
    )
    log("=" * 70)

    return result