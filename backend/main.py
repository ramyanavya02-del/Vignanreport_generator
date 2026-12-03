from fastapi import (
    FastAPI,
    UploadFile,
    File,
    Form,
    Body,
    HTTPException
)

from fastapi.responses import FileResponse
from fastapi.middleware.cors import CORSMiddleware

import json
import math
import os
import re
import shutil
import uuid
import asyncio
import traceback
from threading import Lock
from pathlib import Path

from openpyxl import load_workbook

from report_generators.report_generator import (
    IFD_CORRECTION_FILE,
    IFD_CORRECTION_OVERRIDES_FILE,
    generate_report,
    generate_pay03_report,
    read_template_metadata,
)

from report_generators.epms_pfms_report import generate_epms_pfms_report

from report_generators.full_overview_report import generate_full_overview_report
from report_generators.division_wise_actual_expenditure_report import (
    generate_division_wise_actual_expenditure_report,
)
from report_generators.sanction_status_summary_report import (
    generate_sanction_status_summary_report,
)


# ============================================================
# APP
# ============================================================

app = FastAPI(
    title="Vigyan Dhara Report Generator"
)


# ============================================================
# CORS
# ============================================================

# Include local development origins and the deployed Vercel frontend.
# Render environment variables can add/update frontend origins without code changes.
frontend_origins = [
    "http://localhost:5173",
    "http://127.0.0.1:5173",
    "https://vignanreport-generatorfrontend.vercel.app",
]

frontend_url = os.getenv("FRONTEND_URL", "").strip().rstrip("/")
if frontend_url:
    frontend_origins.append(frontend_url)

# Optional: comma-separated list for additional Vercel/custom frontend URLs.
for origin in os.getenv("FRONTEND_URLS", "").split(","):
    origin = origin.strip().rstrip("/")
    if origin:
        frontend_origins.append(origin)

# Remove duplicates while preserving order.
frontend_origins = list(dict.fromkeys(frontend_origins))

app.add_middleware(
    CORSMiddleware,
    allow_origins=frontend_origins,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# ============================================================
# FOLDERS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
BUDGET_ALLOCATION_OVERRIDES_FILE = (
    BASE_DIR / "budget_allocation_overrides.json"
)

UPLOAD_FOLDER = BASE_DIR / "uploads"
OUTPUT_FOLDER = BASE_DIR / "outputs"
TEMPLATES_FOLDER = BASE_DIR / "templates"
IFD_CORRECTIONS_LOCK = Lock()

UPLOAD_FOLDER.mkdir(
    parents=True,
    exist_ok=True
)

OUTPUT_FOLDER.mkdir(
    parents=True,
    exist_ok=True
)


def _date_folder_name(report_date):
    text = (report_date or "").strip()
    if not text:
        return "unspecified_date"

    cleaned = re.sub(
        r"[^A-Za-z0-9._-]+",
        "-",
        text
    )
    cleaned = cleaned.strip("-._")
    return cleaned or "unspecified_date"


def _ensure_date_folder(base_dir, report_date):
    folder = base_dir / _date_folder_name(report_date)
    folder.mkdir(
        parents=True,
        exist_ok=True
    )
    return folder


# ============================================================
# HOME
# ============================================================

@app.get("/")
def home():

    return {
        "success": True,
        "message": "Vigyan Dhara Report Generator is running"
    }


# ============================================================
# TEMPLATE METADATA
# ============================================================

@app.get("/template-metadata")
def template_metadata():

    try:

        metadata = read_template_metadata()

        return {
            "success": True,
            "metadata": metadata
        }

    except Exception as e:

        print(
            f"[ERROR] template-metadata: {e}",
            flush=True
        )

        traceback.print_exc()

        raise HTTPException(
            status_code=500,
            detail=str(e)
        )


# ============================================================
# BUDGET ALLOCATION METADATA
# ============================================================

@app.post("/budget-metadata")
async def budget_metadata(
    budget_file: UploadFile = File(...),
):
    """Read a division/category budget workbook without hardcoding names or amounts."""

    if not budget_file.filename:
        raise HTTPException(
            status_code=400,
            detail="No budget Excel file was selected."
        )

    if not budget_file.filename.lower().endswith(
        (".xlsx", ".xlsm")
    ):
        raise HTTPException(
            status_code=400,
            detail="Please upload an .xlsx or .xlsm budget file."
        )

    temp_path = (
        UPLOAD_FOLDER
        / f"budget_{uuid.uuid4()}_{os.path.basename(budget_file.filename)}"
    )

    def numeric(value):
        if value is None:
            return 0.0

        if isinstance(value, (int, float)):
            return float(value)

        text = str(value).strip().replace(",", "")

        if not text or text in {"-", "–", "—", "na", "n/a"}:
            return 0.0

        try:
            return float(text)
        except (TypeError, ValueError):
            return 0.0

    def clean_text(value):
        return " ".join(
            str(value or "").replace("\n", " ").split()
        ).strip()

    try:
        with open(temp_path, "wb") as buffer:
            shutil.copyfileobj(
                budget_file.file,
                buffer
            )

        workbook = load_workbook(
            filename=str(temp_path),
            data_only=True,
            read_only=True
        )

        # Prefer the allocation sheet when it exists.
        sheet_name = (
            "Budget Allocation"
            if "Budget Allocation" in workbook.sheetnames
            else workbook.sheetnames[0]
        )

        worksheet = workbook[sheet_name]

        header_row = None
        division_col = None
        grand_total_col = None

        # Detect the real header row dynamically.
        for r in range(
            1,
            min(worksheet.max_row, 25) + 1
        ):
            values = [
                worksheet.cell(r, c).value
                for c in range(
                    1,
                    worksheet.max_column + 1
                )
            ]

            normalized = [
                clean_text(v).lower()
                for v in values
            ]

            for c, value in enumerate(
                normalized,
                start=1
            ):
                if value == "division" or value.startswith("division"):
                    header_row = r
                    division_col = c
                    break

            if header_row is not None:
                for c, value in enumerate(
                    normalized,
                    start=1
                ):
                    if "grand total" in value:
                        grand_total_col = c
                        break
                break

        if header_row is None or division_col is None:
            raise ValueError(
                "Could not find the DIVISION header in the budget allocation Excel file."
            )

        headers = [
            clean_text(
                worksheet.cell(
                    header_row,
                    c
                ).value
            )
            for c in range(
                1,
                worksheet.max_column + 1
            )
        ]

        category_columns = []

        for c in range(
            division_col + 1,
            worksheet.max_column + 1
        ):
            header = headers[c - 1]

            if not header:
                continue

            if "grand total" in header.lower():
                continue

            category_columns.append(
                (c, header)
            )

        divisions_result = []

        category_totals = {
            header: 0.0
            for _, header in category_columns
        }

        for r in range(
            header_row + 1,
            worksheet.max_row + 1
        ):
            division_name = clean_text(
                worksheet.cell(
                    r,
                    division_col
                ).value
            )

            if not division_name:
                continue

            lower_name = division_name.lower()

            if lower_name in {
                "grand total",
                "total",
                "overall total"
            }:
                continue

            row_total = 0.0

            for c, header in category_columns:

                amount = numeric(
                    worksheet.cell(
                        r,
                        c
                    ).value
                )

                row_total += amount
                category_totals[header] += amount

            # Use Grand Total from the uploaded budget file when it is
            # present and numeric; otherwise calculate it from categories.
            if grand_total_col:

                grand_value = worksheet.cell(
                    r,
                    grand_total_col
                ).value

                if (
                    grand_value is not None
                    and str(grand_value).strip()
                    not in {"", "-"}
                ):
                    division_total = numeric(
                        grand_value
                    )
                else:
                    division_total = row_total

            else:
                division_total = row_total

            divisions_result.append(
                {
                    "name": division_name,
                    "budget": round(
                        division_total,
                        2
                    )
                }
            )

        categories_result = [
            {
                "name": header,
                "budget": round(
                    total,
                    2
                )
            }
            for header, total
            in category_totals.items()
        ]

        workbook.close()

        return {
            "success": True,
            "sheet_name": sheet_name,
            "divisions": divisions_result,
            "categories": categories_result,
            "division_total": round(
                sum(
                    item["budget"]
                    for item in divisions_result
                ),
                2
            ),
            "category_total": round(
                sum(
                    item["budget"]
                    for item in categories_result
                ),
                2
            )
        }

    except Exception as e:

        print(
            "[ERROR] Budget allocation reading failed:",
            str(e),
            flush=True
        )

        traceback.print_exc()

        raise HTTPException(
            status_code=400,
            detail=f"Unable to read budget allocation Excel: {str(e)}"
        )

    finally:

        try:
            await budget_file.close()
        except Exception:
            pass

        try:
            if temp_path.exists():
                temp_path.unlink()
        except Exception:
            pass


# ============================================================
# DEFAULT BUDGET ALLOCATION
# ============================================================

def _clean_budget_text(value):
    """Normalize Excel text for matching."""
    return " ".join(
        str(value or "")
        .replace("\n", " ")
        .replace("\r", " ")
        .split()
    ).strip()


def _budget_number(value):
    """Convert Excel numeric/text values to float."""
    if value is None:
        return 0.0

    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip().replace(",", "")

    if text in {"", "-", "–", "—", "na", "n/a", "None"}:
        return 0.0

    try:
        return float(text)
    except (TypeError, ValueError):
        return 0.0


def _extract_account_code(value):
    import re

    match = re.search(
        r"\d{10,}-\d{2}",
        str(value or "")
    )

    return match.group(0) if match else ""


def _find_budget_sheet(workbook):
    """
    Find the budget sheet by its structure.

    The current budget workbook does NOT have to be named
    'Budget Allocation' and does NOT have to contain a sheet with
    that exact name.  We detect the sheet containing both DIVISION
    and Grand Total.
    """
    preferred_names = [
        "Budget Allocation",
        "Sheet1",
        "Budget",
        "BE",
    ]

    ordered_sheets = []

    for name in preferred_names:
        if name in workbook.sheetnames and name not in ordered_sheets:
            ordered_sheets.append(name)

    for name in workbook.sheetnames:
        if name not in ordered_sheets:
            ordered_sheets.append(name)

    for sheet_name in ordered_sheets:
        ws = workbook[sheet_name]

        max_scan_row = min(ws.max_row, 30)

        has_division = False
        has_grand_total = False

        for row in ws.iter_rows(
            min_row=1,
            max_row=max_scan_row,
            values_only=True
        ):
            values = [
                _clean_budget_text(value).lower()
                for value in row
            ]

            if any(
                value == "division" or value.startswith("division")
                for value in values
            ):
                has_division = True

            if any(
                "grand total" in value
                for value in values
            ):
                has_grand_total = True

            if has_division and has_grand_total:
                return ws

    return None


def _find_current_budget_workbook():
    """
    Find the budget workbook already stored in the backend folder.

    No budget file is uploaded from the website.

    The workbook is detected from its actual structure, so it does
    NOT need to have a 'Budget Allocation' sheet name.
    """

    candidates = []

    for pattern in ("*.xlsx", "*.xlsm"):
        candidates.extend(TEMPLATES_FOLDER.glob(pattern))

    # Prefer files whose names clearly indicate a budget workbook.
    candidates.sort(
        key=lambda p: (
            not any(
                word in p.stem.lower()
                for word in ("budget", "allocation", "be")
            ),
            -p.stat().st_mtime,
        )
    )

    seen = set()

    for workbook_path in candidates:
        resolved = str(workbook_path.resolve())

        if resolved in seen:
            continue

        seen.add(resolved)

        try:
            workbook = load_workbook(
                filename=str(workbook_path),
                read_only=True,
                data_only=True
            )

            worksheet = _find_budget_sheet(workbook)

            if worksheet is not None:
                sheet_name = worksheet.title
                workbook.close()

                print(
                    f"[BUDGET] Found workbook: {workbook_path.name} "
                    f"(sheet: {sheet_name})",
                    flush=True
                )

                return workbook_path

            workbook.close()

        except Exception as exc:
            print(
                f"[BUDGET] Skipping {workbook_path.name}: {exc}",
                flush=True
            )

    return None



def _read_budget_schemes(worksheet):
    """
    Read the scheme information from the scheme section of the same
    budget workbook used for the division/category allocations.

    Expected structure (the actual workbook is detected dynamically):

        Central Sector Schemes          Other Central Expenditure
        Sr.No. | Scheme | Budget        Sr.No. | Scheme | Budget

    Scheme values are returned for website display and Full Overview
    generation. They remain separate from the PAY01/PAY03 allocations.
    """
    result = {
        "central_sector_schemes": [],
        "other_central_expenditure": [],
    }

    max_row = worksheet.max_row or 0
    max_col = worksheet.max_column or 0

    if not max_row or not max_col:
        return result

    def clean(value):
        return _clean_budget_text(value).strip()

    # Locate the section labels dynamically.
    section_locations = {}

    for row_number in range(1, max_row + 1):
        for column_number in range(1, max_col + 1):
            text = clean(
                worksheet.cell(row_number, column_number).value
            ).lower()

            if not text:
                continue

            if "central sector schemes" in text:
                section_locations["central_sector_schemes"] = (
                    row_number,
                    column_number,
                )

            elif "other central expenditure" in text:
                section_locations["other_central_expenditure"] = (
                    row_number,
                    column_number,
                )

    def read_section(section_key):
        location = section_locations.get(section_key)

        if not location:
            return []

        section_row, label_column = location

        # The row immediately below the section label contains:
        # Sr.No. | Scheme | Budget
        header_row = section_row + 1

        if header_row > max_row:
            return []

        scheme_column = None
        budget_column = None

        # Search to the right of the section label for Scheme/Budget.
        # Find the FIRST Scheme/Budget pair belonging to this section.
        # The supplied workbook has two scheme tables on the same rows:
        #   A:C = Central Sector Schemes
        #   D:F = Other Central Expenditure
        # Therefore we must not let the second table overwrite the
        # first table's Scheme/Budget columns.
        for start_column in range(
            label_column,
            min(max_col - 1, label_column + 6) + 1
        ):
            first_header = clean(
                worksheet.cell(
                    header_row,
                    start_column
                ).value
            ).lower()

            second_header = clean(
                worksheet.cell(
                    header_row,
                    start_column + 1
                ).value
            ).lower()

            if (
                first_header == "scheme"
                and second_header == "budget"
            ):
                scheme_column = start_column
                budget_column = start_column + 1
                break

        if scheme_column is None or budget_column is None:
            return []

        schemes = []

        # Read until the first row where the scheme cell is empty.
        # This matches the structure of the supplied budget workbook.
        for row_number in range(
            header_row + 1,
            max_row + 1
        ):
            scheme_value = worksheet.cell(
                row_number,
                scheme_column
            ).value

            scheme_name = clean(scheme_value)

            if not scheme_name:
                # Allow blank rows at the end, but stop once the
                # actual scheme list has already started.
                if schemes:
                    break
                continue

            # Do not accidentally include another section header.
            if scheme_name.lower() in {
                "central sector schemes",
                "other central expenditure",
                "grand total",
            }:
                continue

            budget_value = worksheet.cell(
                row_number,
                budget_column
            ).value

            schemes.append(
                {
                    "name": scheme_name,
                    "budget": round(
                        _budget_number(budget_value),
                        2
                    ),
                    "index": len(schemes),
                }
            )

        return schemes

    result["central_sector_schemes"] = read_section(
        "central_sector_schemes"
    )
    result["other_central_expenditure"] = read_section(
        "other_central_expenditure"
    )

    result["central_sector_total"] = round(
        sum(
            item["budget"]
            for item in result["central_sector_schemes"]
        ),
        2
    )

    result["other_central_total"] = round(
        sum(
            item["budget"]
            for item in result["other_central_expenditure"]
        ),
        2
    )

    print(
        "[BUDGET] Central Sector Schemes:",
        len(result["central_sector_schemes"]),
        f"Total={result['central_sector_total']:.2f}",
        flush=True,
    )

    print(
        "[BUDGET] Other Central Expenditure:",
        len(result["other_central_expenditure"]),
        f"Total={result['other_central_total']:.2f}",
        flush=True,
    )

    return result

def _read_saved_budget_allocation():
    if not BUDGET_ALLOCATION_OVERRIDES_FILE.exists():
        return {
            "divisions": {},
            "categories": {},
            "schemes": {
                "central": {},
                "other": {},
            },
        }

    with open(
        BUDGET_ALLOCATION_OVERRIDES_FILE,
        "r",
        encoding="utf-8"
    ) as allocation_file:
        allocation = json.load(allocation_file)

    if not isinstance(allocation, dict):
        raise ValueError("Saved budget allocation has an invalid format.")

    return allocation


def _validate_budget_values(values, label):
    if not isinstance(values, dict):
        raise HTTPException(
            status_code=400,
            detail=f"{label} must be an object."
        )

    validated = {}
    for key, value in values.items():
        if not isinstance(key, str) or not key.strip():
            raise HTTPException(
                status_code=400,
                detail=f"{label} names must be non-empty strings."
            )

        try:
            amount = float(value or 0)
        except (TypeError, ValueError):
            raise HTTPException(
                status_code=400,
                detail=f"Invalid budget amount for {key}."
            )

        if not math.isfinite(amount) or amount < 0:
            raise HTTPException(
                status_code=400,
                detail=f"Invalid budget amount for {key}."
            )

        validated[key] = amount

    return validated


def _read_current_budget_allocation():
    """
    Read the existing budget workbook.

    IMPORTANT:
    - Division values come ONLY from the division rows' Grand Total column.
    - Category values come ONLY from the Grand Total row.
    - Nothing is hardcoded.
    """

    workbook_path = _find_current_budget_workbook()

    if workbook_path is None:
        raise FileNotFoundError(
            "No budget allocation workbook was found in the backend "
            "folder. The workbook must contain a DIVISION column, "
            "category columns, and a Grand Total column."
        )

    workbook = load_workbook(
        filename=str(workbook_path),
        read_only=True,
        data_only=True
    )

    worksheet = _find_budget_sheet(workbook)

    if worksheet is None:
        workbook.close()
        raise ValueError(
            "Could not find a budget sheet containing DIVISION "
            "and Grand Total."
        )

    # --------------------------------------------------------
    # Find the real header row and columns dynamically.
    # --------------------------------------------------------

    header_row = None
    division_column = None
    grand_total_column = None

    for row_number in range(
        1,
        min(worksheet.max_row, 30) + 1
    ):
        values = [
            worksheet.cell(
                row_number,
                column
            ).value
            for column in range(
                1,
                worksheet.max_column + 1
            )
        ]

        row_division_column = None
        row_grand_total_column = None

        for column_index, value in enumerate(
            values,
            start=1
        ):
            text = _clean_budget_text(value).lower()

            if (
                text == "division"
                or text.startswith("division")
            ):
                row_division_column = column_index

            if "grand total" in text:
                row_grand_total_column = column_index

        if (
            row_division_column is not None
            and row_grand_total_column is not None
        ):
            header_row = row_number
            division_column = row_division_column
            grand_total_column = row_grand_total_column
            break

    if (
        header_row is None
        or division_column is None
        or grand_total_column is None
    ):
        workbook.close()
        raise ValueError(
            "Unable to identify DIVISION and Grand Total columns "
            "in the budget workbook."
        )

    # --------------------------------------------------------
    # Find the Grand Total row.
    # --------------------------------------------------------

    grand_total_row = None

    for row_number in range(
        header_row + 1,
        worksheet.max_row + 1
    ):
        division_value = worksheet.cell(
            row_number,
            division_column
        ).value

        first_value = worksheet.cell(
            row_number,
            1
        ).value

        division_text = _clean_budget_text(
            division_value
        ).lower()

        first_text = _clean_budget_text(
            first_value
        ).lower()

        if (
            division_text == "grand total"
            or first_text == "grand total"
        ):
            grand_total_row = row_number
            break

    if grand_total_row is None:
        workbook.close()
        raise ValueError(
            "Grand Total row was not found in the budget workbook."
        )

    # --------------------------------------------------------
    # Identify category columns.
    #
    # Category headers in the budget file contain account codes
    # such as 3425602007601-31.  Using the account code makes
    # this work even when line wrapping/spacing changes.
    # --------------------------------------------------------

    category_columns = []

    for column_index in range(
        division_column + 1,
        grand_total_column
    ):
        header_value = worksheet.cell(
            header_row,
            column_index
        ).value

        header_text = _clean_budget_text(header_value)

        if not header_text:
            continue

        account_code = _extract_account_code(
            header_text
        )

        # If the column has an account code, it is a category.
        # This avoids accidentally treating Sr.No. or other
        # non-budget columns as categories.
        if account_code:
            category_columns.append(
                (
                    column_index,
                    header_text,
                    account_code
                )
            )

    if not category_columns:
        workbook.close()
        raise ValueError(
            "No category columns with account codes were found "
            "in the budget workbook."
        )

    # --------------------------------------------------------
    # Read DIVISION Grand Total values.
    #
    # Do NOT calculate these by summing categories.
    # The user specifically wants the Grand Total amount
    # already present for each division.
    # --------------------------------------------------------

    divisions = []

    division_index = 0

    for row_number in range(
        header_row + 1,
        grand_total_row
    ):
        division_value = worksheet.cell(
            row_number,
            division_column
        ).value

        division_name = _clean_budget_text(
            division_value
        )

        if not division_name:
            continue

        if division_name.lower() in {
            "grand total",
            "total",
            "overall total"
        }:
            continue

        grand_value = worksheet.cell(
            row_number,
            grand_total_column
        ).value

        divisions.append(
            {
                "name": division_name,
                "code": _extract_account_code(
                    division_name
                ),
                "budget": round(
                    _budget_number(grand_value),
                    2
                ),
                "index": division_index,
            }
        )

        division_index += 1

    # --------------------------------------------------------
    # Read CATEGORY Grand Total values.
    #
    # These are taken directly from the Grand Total row.
    # --------------------------------------------------------

    categories = []

    for category_index, (
        column_index,
        category_name,
        account_code
    ) in enumerate(category_columns):

        value = worksheet.cell(
            grand_total_row,
            column_index
        ).value

        categories.append(
            {
                "name": category_name,
                "code": account_code,
                "budget": round(
                    _budget_number(value),
                    2
                ),
                "index": category_index,
            }
        )

    saved_allocation = _read_saved_budget_allocation()
    division_overrides = saved_allocation.get("divisions", {})
    if isinstance(division_overrides, dict):
        for division in divisions:
            if division["name"] in division_overrides:
                division["budget"] = round(
                    _budget_number(division_overrides[division["name"]]),
                    2
                )

    category_overrides = saved_allocation.get("categories", {})
    if isinstance(category_overrides, dict):
        for category in categories:
            if category["code"] in category_overrides:
                category["budget"] = round(
                    _budget_number(category_overrides[category["code"]]),
                    2
                )

    # --------------------------------------------------------
    # Read the overall Grand Total from the same row.
    # --------------------------------------------------------

    source_total = worksheet.cell(
        grand_total_row,
        grand_total_column
    ).value

    source_total = round(
        _budget_number(source_total),
        2
    )

    division_total = round(
        sum(item["budget"] for item in divisions),
        2
    )

    category_total = round(
        sum(item["budget"] for item in categories),
        2
    )

    # The supplied BE workbook contains both division-row Grand Totals
    # and a Grand Total-row allocation. They are read from the workbook;
    # no amount is hardcoded here.
    if abs(division_total - source_total) < 0.01:
        print(
            "[BUDGET] Division Grand Totals match workbook Grand Total.",
            flush=True
        )
    else:
        print(
            "[BUDGET] WARNING: Division row Grand Totals differ from "
            f"workbook Grand Total by {division_total - source_total:.2f} Cr.",
            flush=True
        )

    if abs(category_total - source_total) < 0.01:
        print(
            "[BUDGET] Category Grand Total row matches workbook Grand Total.",
            flush=True
        )
    else:
        print(
            "[BUDGET] WARNING: Category Grand Total row differs from "
            f"workbook Grand Total by {category_total - source_total:.2f} Cr.",
            flush=True
        )

    print(
        f"[BUDGET] Workbook: {workbook_path.name}",
        flush=True
    )
    print(
        f"[BUDGET] Sheet: {worksheet.title}",
        flush=True
    )
    print(
        f"[BUDGET] Divisions: {len(divisions)} "
        f"Total={division_total:.2f} Cr",
        flush=True
    )
    print(
        f"[BUDGET] Categories: {len(categories)} "
        f"Total={category_total:.2f} Cr",
        flush=True
    )
    print(
        f"[BUDGET] Source Grand Total: "
        f"{source_total:.2f} Cr",
        flush=True
    )

    # --------------------------------------------------------
    # Read scheme information separately from division/category
    # allocations. Scheme values are used by Full Overview only.
    # --------------------------------------------------------
    schemes = _read_budget_schemes(worksheet)
    saved_scheme_overrides = saved_allocation.get("schemes", {})
    if isinstance(saved_scheme_overrides, dict):
        for group, list_key in (
            ("central", "central_sector_schemes"),
            ("other", "other_central_expenditure"),
        ):
            group_overrides = saved_scheme_overrides.get(group, {})
            if not isinstance(group_overrides, dict):
                continue
            for scheme in schemes[list_key]:
                if scheme["name"] in group_overrides:
                    scheme["budget"] = round(
                        _budget_number(group_overrides[scheme["name"]]),
                        2
                    )

    schemes["central_sector_total"] = round(
        sum(item["budget"] for item in schemes["central_sector_schemes"]),
        2
    )
    schemes["other_central_total"] = round(
        sum(item["budget"] for item in schemes["other_central_expenditure"]),
        2
    )

    workbook.close()

    return {
        "source_file": workbook_path.name,
        "sheet_name": worksheet.title,
        "divisions": divisions,
        "categories": categories,
        "source_total": source_total,
        "division_total": division_total,
        "category_total": category_total,
        "schemes": schemes,
    }


@app.get("/default-budget")
def default_budget():

    try:

        result = _read_current_budget_allocation()

        print(
            "[BUDGET] Automatically loaded:",
            result["source_file"],
            flush=True
        )

        print(
            "[BUDGET] Divisions:",
            len(result["divisions"]),
            flush=True
        )

        print(
            "[BUDGET] Categories:",
            len(result["categories"]),
            flush=True
        )

        print(
            "[BUDGET] Division Grand Total loaded:",
            f"{result.get('division_total', 0):.2f} Cr",
            flush=True
        )

        print(
            "[BUDGET] Category Grand Total loaded:",
            f"{result.get('category_total', 0):.2f} Cr",
            flush=True
        )

        print(
            "[BUDGET] Workbook Grand Total:",
            f"{result.get('source_total', 0):.2f} Cr",
            flush=True
        )

        return {
            "success": True,
            **result
        }

    except Exception as e:

        print(
            "[ERROR] default-budget:",
            str(e),
            flush=True
        )

        traceback.print_exc()

        raise HTTPException(
            status_code=500,
            detail=str(e)
        )


@app.put("/budget-allocation")
def save_budget_allocation(allocation: dict = Body(...)):
    if not isinstance(allocation, dict):
        raise HTTPException(
            status_code=400,
            detail="Budget allocation must be an object."
        )

    schemes = allocation.get("schemes", {})
    if not isinstance(schemes, dict):
        raise HTTPException(
            status_code=400,
            detail="Scheme allocations must be an object."
        )

    normalized_allocation = {
        "divisions": _validate_budget_values(
            allocation.get("divisions"),
            "Division allocations"
        ),
        "categories": _validate_budget_values(
            allocation.get("categories"),
            "Category allocations"
        ),
        "schemes": {
            "central": _validate_budget_values(
                schemes.get("central"),
                "Central Sector Scheme allocations"
            ),
            "other": _validate_budget_values(
                schemes.get("other"),
                "Other Central Expenditure allocations"
            ),
        },
    }

    temporary_path = BUDGET_ALLOCATION_OVERRIDES_FILE.with_name(
        f".budget_allocation_overrides.{uuid.uuid4().hex}.tmp"
    )
    try:
        with open(temporary_path, "w", encoding="utf-8") as allocation_file:
            json.dump(normalized_allocation, allocation_file, indent=2)
        os.replace(
            temporary_path,
            BUDGET_ALLOCATION_OVERRIDES_FILE
        )
    except OSError as e:
        if temporary_path.exists():
            temporary_path.unlink()
        raise HTTPException(
            status_code=500,
            detail=f"Unable to save the budget allocation: {e}"
        )

    return {
        "success": True,
        "message": "Budget allocation saved."
    }


@app.post("/ifd-corrections")
def append_ifd_corrections(payload: dict = Body(...)):
    corrections = payload.get("corrections")
    if not isinstance(corrections, list) or not corrections:
        raise HTTPException(
            status_code=400,
            detail="Add at least one wrong and corrected IFD number."
        )

    validated_corrections = []
    for index, correction in enumerate(corrections, start=1):
        if not isinstance(correction, dict):
            raise HTTPException(
                status_code=400,
                detail=f"IFD correction row {index} is invalid."
            )

        wrong = str(correction.get("wrong", "") or "").strip()
        corrected = str(correction.get("corrected", "") or "").strip()
        if not wrong or not corrected:
            raise HTTPException(
                status_code=400,
                detail=f"Enter both IFD numbers in row {index}."
            )
        validated_corrections.append((wrong, corrected))

    if not IFD_CORRECTION_FILE.is_file():
        raise HTTPException(
            status_code=500,
            detail=f"IFD correction workbook not found: {IFD_CORRECTION_FILE.name}"
        )

    temporary_path = IFD_CORRECTION_FILE.with_name(
        f".{IFD_CORRECTION_FILE.stem}.{uuid.uuid4().hex}.tmp.xlsx"
    )

    try:
        with IFD_CORRECTIONS_LOCK:
            workbook = load_workbook(IFD_CORRECTION_FILE)
            try:
                correction_sheet = None
                header_row = None
                serial_column = None
                wrong_column = None
                corrected_column = None

                for worksheet in workbook.worksheets:
                    for row_number in range(
                        1,
                        min(worksheet.max_row or 1, 30) + 1
                    ):
                        headers = {
                            re.sub(
                                r"[^A-Z0-9]",
                                "",
                                str(worksheet.cell(row_number, column).value or "").upper()
                            ): column
                            for column in range(
                                1,
                                (worksheet.max_column or 1) + 1
                            )
                        }
                        if (
                            "WRONGIFDNUMBER" in headers
                            and "CORRECTEDIFDNUMBER" in headers
                        ):
                            correction_sheet = worksheet
                            header_row = row_number
                            serial_column = headers.get("SNO")
                            wrong_column = headers["WRONGIFDNUMBER"]
                            corrected_column = headers["CORRECTEDIFDNUMBER"]
                            break
                    if correction_sheet is not None:
                        break

                if correction_sheet is None:
                    raise HTTPException(
                        status_code=500,
                        detail=(
                            "The IFD correction workbook is missing the "
                            "Wrong IFD Number and Corrected IFD Number headers."
                        )
                    )

                last_data_row = header_row
                next_serial = 1
                for row_number in range(
                    header_row + 1,
                    (correction_sheet.max_row or header_row) + 1
                ):
                    wrong_value = correction_sheet.cell(
                        row_number,
                        wrong_column
                    ).value
                    corrected_value = correction_sheet.cell(
                        row_number,
                        corrected_column
                    ).value
                    if (
                        str(wrong_value or "").strip()
                        or str(corrected_value or "").strip()
                    ):
                        last_data_row = row_number

                    if serial_column is not None:
                        serial_value = correction_sheet.cell(
                            row_number,
                            serial_column
                        ).value
                        try:
                            next_serial = max(
                                next_serial,
                                int(float(serial_value)) + 1
                            )
                        except (TypeError, ValueError):
                            continue

                for offset, (wrong, corrected) in enumerate(
                    validated_corrections
                ):
                    target_row = last_data_row + offset + 1
                    if serial_column is not None:
                        correction_sheet.cell(
                            target_row,
                            serial_column
                        ).value = next_serial + offset
                    correction_sheet.cell(
                        target_row,
                        wrong_column
                    ).value = wrong
                    correction_sheet.cell(
                        target_row,
                        corrected_column
                    ).value = corrected

                workbook.save(temporary_path)
            finally:
                workbook.close()

            os.replace(temporary_path, IFD_CORRECTION_FILE)
    except OSError as error:
        try:
            with IFD_CORRECTIONS_LOCK:
                overrides = []
                if IFD_CORRECTION_OVERRIDES_FILE.exists():
                    with IFD_CORRECTION_OVERRIDES_FILE.open(
                        "r",
                        encoding="utf-8",
                    ) as overrides_file:
                        overrides = json.load(overrides_file)
                    if not isinstance(overrides, list):
                        raise ValueError("The IFD correction fallback file is invalid.")

                overrides.extend(
                    {
                        "wrong": wrong,
                        "corrected": corrected,
                    }
                    for wrong, corrected in validated_corrections
                )
                overrides_temporary_path = IFD_CORRECTION_OVERRIDES_FILE.with_name(
                    f".{IFD_CORRECTION_OVERRIDES_FILE.stem}."
                    f"{uuid.uuid4().hex}.tmp"
                )
                try:
                    with overrides_temporary_path.open(
                        "w",
                        encoding="utf-8",
                    ) as overrides_file:
                        json.dump(overrides, overrides_file, ensure_ascii=False, indent=2)
                    os.replace(
                        overrides_temporary_path,
                        IFD_CORRECTION_OVERRIDES_FILE,
                    )
                finally:
                    if overrides_temporary_path.exists():
                        overrides_temporary_path.unlink()
        except (OSError, ValueError, json.JSONDecodeError) as fallback_error:
            raise HTTPException(
                status_code=500,
                detail=(
                    f"Unable to append IFD corrections: {error}. "
                    f"Unable to save the fallback corrections: {fallback_error}"
                ),
            ) from fallback_error

        return {
            "success": True,
            "added": len(validated_corrections),
            "message": (
                f"Saved {len(validated_corrections)} IFD correction(s) for "
                "report generation. The Excel workbook is locked, so the "
                "corrections were saved in the application's fallback store."
            ),
            "stored_in_workbook": False,
        }
    finally:
        if temporary_path.exists():
            temporary_path.unlink()

    return {
        "success": True,
        "added": len(validated_corrections),
        "message": f"Added {len(validated_corrections)} IFD correction(s).",
        "stored_in_workbook": True,
    }


# ============================================================
# GENERATE REPORT
# ============================================================

@app.post("/generate-report")
async def generate_report_api(

    file: UploadFile = File(...),

    division_budgets: str = Form(...),

    category_budgets: str = Form(...),

    # User-selected values to be printed in the generated Excel
    financial_year: str = Form(...),

    report_date: str = Form(...),

    # PAY01 / PAY03 selected in the website
    report_type: str = Form("PAY01"),

    # PAY03-only website input. Printed into PAY03 E26.
    agencies_mapped: str = Form(""),

):

    print(
        "\n" + "=" * 80,
        flush=True
    )

    print(
        "GENERATE REPORT REQUEST RECEIVED",
        flush=True
    )

    print(
        f"Uploaded file: {file.filename}",
        flush=True
    )

    print(
        f"Financial Year: {financial_year}",
        flush=True
    )

    print(
        f"Report Date: {report_date}",
        flush=True
    )

    print(
        "=" * 80,
        flush=True
    )

    report_type = (report_type or "PAY01").strip().upper()

    if report_type not in ("PAY01", "PAY03"):
        raise HTTPException(
            status_code=400,
            detail="Invalid report type. Select PAY01 or PAY03."
        )

    print(
        f"Report Type: {report_type}",
        flush=True
    )


    # ========================================================
    # PAY03 AGENCIES MAPPED INPUT
    # ========================================================

    agencies_mapped_value = None

    if report_type == "PAY03":
        agencies_mapped_text = (agencies_mapped or "").strip()

        if not agencies_mapped_text:
            raise HTTPException(
                status_code=400,
                detail="Please enter the No. of Agencies Mapped for PAY03."
            )

        try:
            agencies_mapped_value = int(float(agencies_mapped_text))
        except (TypeError, ValueError):
            raise HTTPException(
                status_code=400,
                detail="No. of Agencies Mapped must be a valid whole number."
            )

        if agencies_mapped_value < 0:
            raise HTTPException(
                status_code=400,
                detail="No. of Agencies Mapped cannot be negative."
            )

        print(
            f"PAY03 No. of Agencies Mapped: {agencies_mapped_value}",
            flush=True
        )


    # ========================================================
    # VALIDATE FINANCIAL YEAR / REPORT DATE
    # ========================================================

    financial_year = (financial_year or "").strip()
    report_date = (report_date or "").strip()

    if not financial_year:

        raise HTTPException(
            status_code=400,
            detail="Please select the Financial Year."
        )

    if not report_date:

        raise HTTPException(
            status_code=400,
            detail="Please select the Report Date."
        )


    # ========================================================
    # VALIDATE FILE
    # ========================================================

    if not file.filename:

        raise HTTPException(
            status_code=400,
            detail="No Excel file was selected."
        )


    if not file.filename.lower().endswith(
        (
            ".xlsx",
            ".xlsm"
        )
    ):

        raise HTTPException(
            status_code=400,
            detail="Please upload an .xlsx or .xlsm Excel file."
        )


    # ========================================================
    # PARSE DIVISION BUDGET
    # ========================================================

    try:

        division_budget_data = json.loads(
            division_budgets
        )

    except json.JSONDecodeError as e:

        raise HTTPException(
            status_code=400,
            detail=f"Invalid division budget data: {e}"
        )


    # ========================================================
    # PARSE CATEGORY BUDGET
    # ========================================================

    try:

        category_budget_data = json.loads(
            category_budgets
        )

    except json.JSONDecodeError as e:

        raise HTTPException(
            status_code=400,
            detail=f"Invalid category budget data: {e}"
        )


    # ========================================================
    # LOG RECEIVED BUDGET KEYS
    # ========================================================

    print(
        "Received division budget keys:",
        list(division_budget_data.keys())
        if isinstance(division_budget_data, dict)
        else "LIST",
        flush=True
    )

    print(
        "Received category budget keys:",
        list(category_budget_data.keys())
        if isinstance(category_budget_data, dict)
        else "LIST",
        flush=True
    )


    # ========================================================
    # FILE PATHS
    # ========================================================

    report_id = str(
        uuid.uuid4()
    )

    upload_date_folder = _ensure_date_folder(
        UPLOAD_FOLDER,
        report_date
    )
    output_date_folder = _ensure_date_folder(
        OUTPUT_FOLDER,
        report_date
    )

    safe_filename = os.path.basename(
        file.filename
    )

    source_path = (
        upload_date_folder
        / f"{report_id}_{safe_filename}"
    )

    # Keep the internal file unique, while the download endpoint below
    # presents the user-friendly PAY01/PAY03 filename.
    output_path = (
        output_date_folder
        / f"Vigyan_Dhara_Report_{report_type.lower()}_{report_id}.xlsx"
    )


    try:

        # ====================================================
        # SAVE UPLOADED EXCEL
        # ====================================================

        print(
            "[1/3] Saving uploaded Excel...",
            flush=True
        )

        with open(
            source_path,
            "wb"
        ) as buffer:

            shutil.copyfileobj(
                file.file,
                buffer
            )

        print(
            f"      Saved: {source_path}",
            flush=True
        )


        # ====================================================
        division_total = 0.0
        category_total = 0.0
        difference = 0.0

        # ====================================================
        # PAY01 BUDGET TOTAL CALCULATION ONLY
        # ====================================================
        if report_type == "PAY01":

            # ====================================================

            def number(value):

                try:

                    return float(
                        value or 0
                    )

                except (
                    TypeError,
                    ValueError
                ):

                    return 0.0


            def budget_total(data):

                # Dictionary format
                if isinstance(data, dict):

                    return sum(
                        number(value)
                        for value in data.values()
                    )

                # List format
                if isinstance(data, list):

                    total = 0.0

                    for item in data:

                        if not isinstance(item, dict):
                            continue

                        total += number(
                            item.get(
                                "value",
                                item.get(
                                    "budget",
                                    item.get("amount", 0)
                                )
                            )
                        )

                    return total

                return 0.0


            division_total = round(
                budget_total(
                    division_budget_data
                ),
                2
            )


            category_total = round(
                budget_total(
                    category_budget_data
                ),
                2
            )


            difference = round(
                division_total -
                category_total,
                2
            )


            print(
                f"Division budget total: "
                f"{division_total:.2f} Cr",
                flush=True
            )

            print(
                f"Category budget total: "
                f"{category_total:.2f} Cr",
                flush=True
            )

            print(
                f"Budget difference: "
                f"{difference:.2f} Cr",
                flush=True
            )


            # ====================================================
            # VALIDATION
            # ====================================================

            if abs(difference) >= 0.01:

                print(
                    "VALIDATION FAILED - "
                    "report was not generated.",
                    flush=True
                )

                return {

                    "success": False,

                    "validation_error": True,

                    "message":
                        "Division and category "
                        "budget totals are different. "
                        "Please check the entered values.",

                    "division_budget_total":
                        division_total,

                    "category_budget_total":
                        category_total,

                    "difference":
                        difference
                }


            # ====================================================
        # GENERATE REPORT
        # ====================================================

        print(
            "[2/3] Starting report generation...",
            flush=True
        )

        generation_start = __import__(
            "time"
        ).perf_counter()


        # Run Excel processing in a worker thread.
        # This keeps FastAPI responsive.

        if report_type == "PAY03":
            result = await asyncio.to_thread(
                generate_pay03_report,
                source_file=str(source_path),
                output_file=str(output_path),
                financial_year=financial_year,
                report_date=report_date,
                agencies_mapped=agencies_mapped_value,
            )
        else:
            result = await asyncio.to_thread(
                generate_report,
                source_file=str(source_path),
                output_file=str(output_path),
                division_budgets=division_budget_data,
                category_budgets=category_budget_data,
                financial_year=financial_year,
                report_date=report_date,
            )


        generation_time = (
            __import__(
                "time"
            ).perf_counter()
            -
            generation_start
        )


        print(
            f"[2/3] Report generation "
            f"completed in "
            f"{generation_time:.3f} seconds",
            flush=True
        )

        # The generator performs a cell-level verification of the
        # division allocation column before saving the workbook.
        if isinstance(result, dict):
            print(
                "Generated division allocation: "
                f"{result.get('written_division_budget_total', division_total):.2f} Cr",
                flush=True
            )


        # ====================================================
        # CHECK GENERATED FILE
        # ====================================================

        print(
            "[3/3] Checking generated Excel...",
            flush=True
        )


        if not output_path.exists():

            raise Exception(
                "Report generation completed "
                "but output Excel file was not created."
            )


        output_size = (
            output_path.stat().st_size
        )


        print(
            f"Generated file size: "
            f"{output_size} bytes",
            flush=True
        )


        # ====================================================
        # PREPARE RESULT
        # ====================================================

        if result is None:

            result = {}


        if not isinstance(
            result,
            dict
        ):

            result = {}


        result.setdefault(
            "total_division_budget",
            division_total
        )


        result.setdefault(
            "total_category_budget",
            category_total
        )


        # ====================================================
        # RESPONSE
        # ====================================================

        print(
            "\nREPORT GENERATION COMPLETED",
            flush=True
        )

        print(
            f"Generation time: "
            f"{generation_time:.3f} seconds",
            flush=True
        )


        return {

            "success":
                True,

            "message":
                "Report generated successfully.",

            "file_id":
                report_id,

            "download_url":
                f"/download/{report_id}",

            "preview_url":
                f"/preview/{report_id}",

            "financial_year":
                financial_year,

            "report_date":
                report_date,

            "preview":
                result,

            "generation_time_seconds":
                round(
                    generation_time,
                    3
                )
        }


    except Exception as e:

        print(
            "\n[ERROR] REPORT GENERATION FAILED",
            flush=True
        )

        print(
            repr(e),
            flush=True
        )

        traceback.print_exc()

        raise HTTPException(
            status_code=500,
            detail=str(e)
        )


    finally:

        try:

            await file.close()

        except Exception:

            pass




# ============================================================
# FULL OVERVIEW REPORT
# ============================================================
# This is a completely separate flow.
# Existing PAY01, PAY03 and E-PMS vs PFMS flows are unchanged.
# ============================================================

@app.post("/generate-full-overview-report")
async def generate_full_overview_report_api(
    epms_file: UploadFile = File(...),
    pfms_file: UploadFile = File(...),
    pay03_file: UploadFile = File(...),
    nqm_file: UploadFile = File(None),
    nmicps_file: UploadFile = File(None),
    anrf_file: UploadFile = File(None),
    ai_file: UploadFile = File(None),
    serb_file: UploadFile = File(None),
    ngm_file: UploadFile = File(None),
    nsm_file: UploadFile = File(None),
    rdi_file: UploadFile = File(None),
    tdb_file: UploadFile = File(None),
    financial_year: str = Form(...),
    report_date: str = Form(...),
    agencies_mapped: str = Form(...),
    division_budgets: str = Form("{}"),
    scheme_budgets: str = Form("{}"),
):
    print("\n" + "=" * 80, flush=True)
    print("FULL OVERVIEW GENERATE REQUEST RECEIVED", flush=True)
    print(f"e-PMS file: {epms_file.filename}", flush=True)
    print(f"PFMS file: {pfms_file.filename}", flush=True)
    print(f"PAY03 file: {pay03_file.filename}", flush=True)
    print(f"NQM file: {nqm_file.filename if nqm_file else None}", flush=True)
    print(f"NMICPS file: {nmicps_file.filename if nmicps_file else None}", flush=True)
    print(f"ANRF file: {anrf_file.filename if anrf_file else None}", flush=True)
    print(f"AI file: {ai_file.filename if ai_file else None}", flush=True)
    print(f"SERB file: {serb_file.filename if serb_file else None}", flush=True)
    print(f"NGM file: {ngm_file.filename if ngm_file else None}", flush=True)
    print(f"NSM file: {nsm_file.filename if nsm_file else None}", flush=True)
    print(f"RDI file: {rdi_file.filename if rdi_file else None}", flush=True)
    print(f"TDB file: {tdb_file.filename if tdb_file else None}", flush=True)
    print(f"Financial Year: {financial_year}", flush=True)
    print(f"Report Date: {report_date}", flush=True)
    print(f"Agencies Mapped: {agencies_mapped}", flush=True)
    print("=" * 80, flush=True)

    allowed_extensions = (".xlsx", ".xlsm")

    if not epms_file.filename:
        raise HTTPException(
            status_code=400,
            detail="Please upload the e-PMS Excel file."
        )

    if not pfms_file.filename:
        raise HTTPException(
            status_code=400,
            detail="Please upload the PFMS Excel file."
        )

    if not pay03_file.filename:
        raise HTTPException(
            status_code=400,
            detail="Please upload the PAY03 Excel file."
        )

    scheme_uploads = {
        "NQM": nqm_file,
        "NMICPS": nmicps_file,
        "ANRF": anrf_file,
        "AI": ai_file,
        "SERB": serb_file,
        "NGM": ngm_file,
        "NSM": nsm_file,
        "RDI": rdi_file,
        "TDB": tdb_file,
    }

    for scheme_name, uploaded in scheme_uploads.items():
        if uploaded is not None and uploaded.filename:
            continue

    if not epms_file.filename.lower().endswith(allowed_extensions):
        raise HTTPException(
            status_code=400,
            detail="The e-PMS file must be an .xlsx or .xlsm Excel file."
        )

    if not pfms_file.filename.lower().endswith(allowed_extensions):
        raise HTTPException(
            status_code=400,
            detail="The PFMS file must be an .xlsx or .xlsm Excel file."
        )

    if not pay03_file.filename.lower().endswith(allowed_extensions):
        raise HTTPException(
            status_code=400,
            detail="The PAY03 file must be an .xlsx or .xlsm Excel file."
        )

    for scheme_name, uploaded in scheme_uploads.items():
        if uploaded is None or not uploaded.filename:
            continue
        if not uploaded.filename.lower().endswith(allowed_extensions):
            raise HTTPException(
                status_code=400,
                detail=f"The {scheme_name} file must be an .xlsx or .xlsm Excel file."
            )

    financial_year = (financial_year or "").strip()
    report_date = (report_date or "").strip()
    agencies_mapped = (agencies_mapped or "").strip()

    if not financial_year:
        raise HTTPException(
            status_code=400,
            detail="Please select the Financial Year."
        )

    if not report_date:
        raise HTTPException(
            status_code=400,
            detail="Please select the Report Date."
        )

    if not agencies_mapped:
        raise HTTPException(
            status_code=400,
            detail="Please enter the No. of Agencies Mapped."
        )

    try:
        agencies_mapped_value = int(
            float(agencies_mapped)
        )
    except (TypeError, ValueError):
        raise HTTPException(
            status_code=400,
            detail="No. of Agencies Mapped must be a valid whole number."
        )

    if agencies_mapped_value < 0:
        raise HTTPException(
            status_code=400,
            detail="No. of Agencies Mapped cannot be negative."
        )

    try:
        division_budget_data = json.loads(division_budgets)
    except json.JSONDecodeError as e:
        raise HTTPException(
            status_code=400,
            detail=f"Invalid division budget data: {e}"
        )

    division_budget_data = _validate_budget_values(
        division_budget_data,
        "Division allocations"
    )

    try:
        scheme_budget_data = json.loads(scheme_budgets)
    except json.JSONDecodeError as e:
        raise HTTPException(
            status_code=400,
            detail=f"Invalid scheme budget data: {e}"
        )

    if not isinstance(scheme_budget_data, dict):
        raise HTTPException(
            status_code=400,
            detail="Scheme budget data must be an object."
        )

    for group in ("central", "other"):
        group_budgets = scheme_budget_data.get(group, {})
        if not isinstance(group_budgets, dict):
            raise HTTPException(
                status_code=400,
                detail=f"{group} scheme budgets must be an object."
            )
        for scheme_name, value in group_budgets.items():
            if not isinstance(scheme_name, str):
                raise HTTPException(
                    status_code=400,
                    detail="Scheme budget names must be strings."
                )
            try:
                amount = float(value or 0)
            except (TypeError, ValueError):
                raise HTTPException(
                    status_code=400,
                    detail=f"Invalid budget amount for {scheme_name}."
                )
            if not math.isfinite(amount) or amount < 0:
                raise HTTPException(
                    status_code=400,
                    detail=f"Invalid budget amount for {scheme_name}."
                )
            group_budgets[scheme_name] = amount

    report_id = str(uuid.uuid4())

    upload_date_folder = _ensure_date_folder(
        UPLOAD_FOLDER,
        report_date
    )
    output_date_folder = _ensure_date_folder(
        OUTPUT_FOLDER,
        report_date
    )

    epms_filename = os.path.basename(
        epms_file.filename
    )

    pfms_filename = os.path.basename(
        pfms_file.filename
    )

    pay03_filename = os.path.basename(
        pay03_file.filename
    )

    epms_path = (
        upload_date_folder
        / f"{report_id}_full_overview_epms_{epms_filename}"
    )

    pfms_path = (
        upload_date_folder
        / f"{report_id}_full_overview_pfms_{pfms_filename}"
    )

    pay03_path = (
        upload_date_folder
        / f"{report_id}_full_overview_pay03_{pay03_filename}"
    )

    scheme_files = {
        "NQM": nqm_file,
        "NMICPS": nmicps_file,
        "ANRF": anrf_file,
        "AI": ai_file,
        "SERB": serb_file,
        "NGM": ngm_file,
        "NSM": nsm_file,
        "RDI": rdi_file,
        "TDB": tdb_file,
    }

    scheme_paths = {}
    for scheme_name, uploaded in scheme_files.items():
        if uploaded is None or not uploaded.filename:
            continue
        safe_name = os.path.basename(uploaded.filename)
        scheme_paths[scheme_name] = (
            upload_date_folder
            / f"{report_id}_full_overview_{scheme_name.lower()}_{safe_name}"
        )

    output_path = (
        output_date_folder
        / f"Vigyan_Dhara_Report_full_overview_{report_id}.xlsx"
    )

    try:
        print(
            "[1/3] Saving Full Overview input files...",
            flush=True
        )

        with open(
            epms_path,
            "wb"
        ) as buffer:
            shutil.copyfileobj(
                epms_file.file,
                buffer
            )

        with open(
            pfms_path,
            "wb"
        ) as buffer:
            shutil.copyfileobj(
                pfms_file.file,
                buffer
            )

        with open(
            pay03_path,
            "wb"
        ) as buffer:
            shutil.copyfileobj(
                pay03_file.file,
                buffer
            )

        for scheme_name, uploaded in scheme_files.items():
            if uploaded is None or not uploaded.filename:
                continue
            with open(
                scheme_paths[scheme_name],
                "wb"
            ) as buffer:
                shutil.copyfileobj(
                    uploaded.file,
                    buffer
                )

        print(
            f"      e-PMS saved: {epms_path}",
            flush=True
        )

        print(
            f"      PFMS saved: {pfms_path}",
            flush=True
        )

        print(
            f"      PAY03 saved: {pay03_path}",
            flush=True
        )

        for scheme_name, scheme_path in scheme_paths.items():
            print(
                f"      {scheme_name} saved: {scheme_path}",
                flush=True
            )

        print(
            "[2/3] Starting Full Overview generation...",
            flush=True
        )

        generation_start = __import__(
            "time"
        ).perf_counter()

        result = await asyncio.to_thread(
            generate_full_overview_report,
            epms_file=str(epms_path),
            pfms_file=str(pfms_path),
            pay03_file=str(pay03_path),
            output_file=str(output_path),
            financial_year=financial_year,
            report_date=report_date,
            agencies_mapped=agencies_mapped_value,
            scheme_files=scheme_paths,
            division_budgets=division_budget_data,
            scheme_budgets=scheme_budget_data,
        )

        generation_time = (
            __import__("time").perf_counter()
            - generation_start
        )

        print(
            f"      Full Overview generated in "
            f"{generation_time:.3f} seconds",
            flush=True
        )

        print(
            "[3/3] Checking generated Full Overview Excel...",
            flush=True
        )

        if not output_path.exists():
            raise Exception(
                "Full Overview generation completed "
                "but the output Excel file was not created."
            )

        output_size = output_path.stat().st_size

        print(
            f"      Generated file size: {output_size} bytes",
            flush=True
        )

        if not isinstance(result, dict):
            result = {}

        return {
            "success": True,
            "message": "Full Overview report generated successfully.",
            "file_id": report_id,
            "download_url": f"/download/{report_id}",
            "preview_url": f"/preview/{report_id}",
            "financial_year": financial_year,
            "report_date": report_date,
            "preview": result,
            "generation_time_seconds": round(
                generation_time,
                3
            ),
        }

    except Exception as e:
        print(
            "\n[ERROR] FULL OVERVIEW REPORT GENERATION FAILED",
            flush=True
        )

        print(
            repr(e),
            flush=True
        )

        traceback.print_exc()

        raise HTTPException(
            status_code=500,
            detail=str(e)
        )

    finally:
        try:
            await epms_file.close()
        except Exception:
            pass

        try:
            await pfms_file.close()
        except Exception:
            pass

        try:
            await pay03_file.close()
        except Exception:
            pass


# ============================================================
# DIVISION-WISE HTSA-03 ACTUAL EXPENDITURE REPORT
# ============================================================
# This endpoint is intentionally separate from /generate-report.
# Existing PAY01, PAY03 and Full Overview flows are unchanged.
# ============================================================

@app.post("/generate-division-wise-htsa-03-report")
async def generate_division_wise_htsa_03_report_api(
    pay03_file: UploadFile = File(...),
    pay01_file: UploadFile = File(...),
    financial_year: str = Form(...),
    report_date: str = Form(...),
):
    print("\n" + "=" * 80, flush=True)
    print("DIVISION-WISE HTSA-03 REPORT GENERATE REQUEST RECEIVED", flush=True)
    print(f"HTSA-03 file: {pay03_file.filename}", flush=True)
    print(f"PAY01 raw file: {pay01_file.filename}", flush=True)
    print(f"Financial Year: {financial_year}", flush=True)
    print(f"Report Date: {report_date}", flush=True)
    print("=" * 80, flush=True)

    allowed_extensions = (".xlsx", ".xlsm")

    if not pay03_file.filename:
        raise HTTPException(status_code=400, detail="Please upload the HTSA-03 Excel file.")

    if not pay01_file.filename:
        raise HTTPException(status_code=400, detail="Please upload the PAY01 raw Excel file.")

    if not pay03_file.filename.lower().endswith(allowed_extensions):
        raise HTTPException(status_code=400, detail="The HTSA-03 file must be an .xlsx or .xlsm Excel file.")

    if not pay01_file.filename.lower().endswith(allowed_extensions):
        raise HTTPException(status_code=400, detail="The PAY01 raw file must be an .xlsx or .xlsm Excel file.")

    financial_year = (financial_year or "").strip()
    report_date = (report_date or "").strip()

    if not financial_year:
        raise HTTPException(status_code=400, detail="Please select the Financial Year.")

    if not report_date:
        raise HTTPException(status_code=400, detail="Please select the Report Date.")

    report_id = str(uuid.uuid4())
    upload_date_folder = _ensure_date_folder(UPLOAD_FOLDER, report_date)
    output_date_folder = _ensure_date_folder(OUTPUT_FOLDER, report_date)

    pay03_filename = os.path.basename(pay03_file.filename)
    pay01_filename = os.path.basename(pay01_file.filename)

    pay03_path = upload_date_folder / f"{report_id}_division_wise_htsa03_{pay03_filename}"
    pay01_path = upload_date_folder / f"{report_id}_division_wise_pay01_{pay01_filename}"
    output_path = output_date_folder / f"Vigyan_Dhara_HTSA_03_Division_Wise_AE_{report_id}.xlsx"

    try:
        with open(pay03_path, "wb") as buffer:
            shutil.copyfileobj(pay03_file.file, buffer)

        with open(pay01_path, "wb") as buffer:
            shutil.copyfileobj(pay01_file.file, buffer)

        generation_start = __import__("time").perf_counter()

        result = await asyncio.to_thread(
            generate_division_wise_actual_expenditure_report,
            pay03_file=str(pay03_path),
            pay01_file=str(pay01_path),
            output_file=str(output_path),
            financial_year=financial_year,
            report_date=report_date,
        )

        generation_time = __import__("time").perf_counter() - generation_start

        if not output_path.exists():
            raise Exception("Division-wise HTSA-03 generation completed but the output Excel file was not created.")

        print(f"Division-wise HTSA-03 report generated in {generation_time:.3f} seconds", flush=True)

        return {
            "success": True,
            "message": "Division-wise HTSA-03 report generated successfully.",
            "file_id": report_id,
            "download_url": f"/download/{report_id}",
            "preview_url": f"/preview/{report_id}",
            "financial_year": financial_year,
            "report_date": report_date,
            "preview": result,
            "generation_time_seconds": round(generation_time, 3),
        }

    except Exception as e:
        print("\n[ERROR] DIVISION-WISE HTSA-03 REPORT GENERATION FAILED", flush=True)
        print(repr(e), flush=True)
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(e))

    finally:
        try:
            await pay03_file.close()
        except Exception:
            pass

        try:
            await pay01_file.close()
        except Exception:
            pass


@app.post("/generate-sanction-status-summary-report")
async def generate_sanction_status_summary_report_api(
    epms_file: UploadFile = File(...),
    pay01_file: UploadFile = File(...),
    pay03_file: UploadFile = File(...),
    financial_year: str = Form(...),
    report_date: str = Form(...),
):
    print("\n" + "=" * 80, flush=True)
    print("SANCTION STATUS SUMMARY GENERATE REQUEST RECEIVED", flush=True)
    print(f"e-PMS file: {epms_file.filename}", flush=True)
    print(f"PAY01 file: {pay01_file.filename}", flush=True)
    print(f"PAY03 file: {pay03_file.filename}", flush=True)
    print(f"Financial Year: {financial_year}", flush=True)
    print(f"Report Date: {report_date}", flush=True)
    print("=" * 80, flush=True)

    allowed_extensions = (".xlsx", ".xlsm")
    uploads = (
        (epms_file, "e-PMS"),
        (pay01_file, "PAY01"),
        (pay03_file, "PAY03"),
    )
    for upload, label in uploads:
        if not upload.filename:
            raise HTTPException(
                status_code=400,
                detail=f"Please upload the {label} Excel file.",
            )
        if not upload.filename.lower().endswith(allowed_extensions):
            raise HTTPException(
                status_code=400,
                detail=f"The {label} file must be an .xlsx or .xlsm Excel file.",
            )

    financial_year = (financial_year or "").strip()
    report_date = (report_date or "").strip()
    if not financial_year:
        raise HTTPException(status_code=400, detail="Please select the Financial Year.")
    if not report_date:
        raise HTTPException(status_code=400, detail="Please select the Report Date.")

    report_id = str(uuid.uuid4())
    upload_folder = _ensure_date_folder(UPLOAD_FOLDER, report_date)
    output_folder = _ensure_date_folder(OUTPUT_FOLDER, report_date)
    epms_path = upload_folder / f"{report_id}_summary_epms_{os.path.basename(epms_file.filename)}"
    pay01_path = upload_folder / f"{report_id}_summary_pay01_{os.path.basename(pay01_file.filename)}"
    pay03_path = upload_folder / f"{report_id}_summary_pay03_{os.path.basename(pay03_file.filename)}"
    output_path = output_folder / f"Vigyan_Dhara_Sanction_Status_Summary_{report_id}.xlsx"

    try:
        for upload, path in (
            (epms_file, epms_path),
            (pay01_file, pay01_path),
            (pay03_file, pay03_path),
        ):
            with open(path, "wb") as buffer:
                shutil.copyfileobj(upload.file, buffer)

        generation_start = __import__("time").perf_counter()
        result = await asyncio.to_thread(
            generate_sanction_status_summary_report,
            epms_file=str(epms_path),
            pay01_file=str(pay01_path),
            pay03_file=str(pay03_path),
            output_file=str(output_path),
            financial_year=financial_year,
            report_date=report_date,
        )
        generation_time = __import__("time").perf_counter() - generation_start

        if not output_path.exists():
            raise RuntimeError("Sanction status summary was not created.")

        return {
            "success": True,
            "message": "Sanction status summary report generated successfully.",
            "file_id": report_id,
            "download_url": f"/download/{report_id}",
            "preview_url": f"/preview/{report_id}",
            "financial_year": financial_year,
            "report_date": report_date,
            "preview": result,
            "generation_time_seconds": round(generation_time, 3),
        }
    except Exception as exc:
        print("\n[ERROR] SANCTION STATUS SUMMARY GENERATION FAILED", flush=True)
        print(repr(exc), flush=True)
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(exc))
    finally:
        for upload, _label in uploads:
            try:
                await upload.close()
            except Exception:
                pass


# ============================================================
# E-PMS VS PFMS REPORT
# ============================================================
# This endpoint is intentionally separate from /generate-report.
# PAY01 and PAY03 continue using their existing endpoint and code.
# ============================================================

@app.post("/generate-epms-pfms-report")
async def generate_epms_pfms_report_api(
    epms_file: UploadFile = File(...),
    pfms_file: UploadFile = File(...),
    financial_year: str = Form(...),
    report_date: str = Form(...),
):
    print("\n" + "=" * 80, flush=True)
    print("E-PMS VS PFMS GENERATE REQUEST RECEIVED", flush=True)
    print(f"e-PMS file: {epms_file.filename}", flush=True)
    print(f"PFMS file: {pfms_file.filename}", flush=True)
    print(f"Financial Year: {financial_year}", flush=True)
    print(f"Report Date: {report_date}", flush=True)
    print("=" * 80, flush=True)

    if not epms_file.filename or not pfms_file.filename:
        raise HTTPException(
            status_code=400,
            detail="Please upload both the e-PMS and PFMS raw Excel files."
        )

    allowed_extensions = (".xlsx", ".xlsm")

    if not epms_file.filename.lower().endswith(allowed_extensions):
        raise HTTPException(
            status_code=400,
            detail="The e-PMS file must be an .xlsx or .xlsm Excel file."
        )

    if not pfms_file.filename.lower().endswith(allowed_extensions):
        raise HTTPException(
            status_code=400,
            detail="The PFMS file must be an .xlsx or .xlsm Excel file."
        )

    financial_year = (financial_year or "").strip()
    report_date = (report_date or "").strip()

    if not financial_year:
        raise HTTPException(
            status_code=400,
            detail="Please select the Financial Year."
        )

    if not report_date:
        raise HTTPException(
            status_code=400,
            detail="Please select the Report Date."
        )

    report_id = str(uuid.uuid4())

    upload_date_folder = _ensure_date_folder(
        UPLOAD_FOLDER,
        report_date
    )
    output_date_folder = _ensure_date_folder(
        OUTPUT_FOLDER,
        report_date
    )

    epms_filename = os.path.basename(epms_file.filename)
    pfms_filename = os.path.basename(pfms_file.filename)

    epms_path = upload_date_folder / f"{report_id}_epms_{epms_filename}"
    pfms_path = upload_date_folder / f"{report_id}_pfms_{pfms_filename}"

    output_path = (
        output_date_folder
        / f"Vigyan_Dhara_Report_epms_pfms_{report_id}.xlsx"
    )

    try:
        with open(epms_path, "wb") as buffer:
            shutil.copyfileobj(epms_file.file, buffer)

        with open(pfms_path, "wb") as buffer:
            shutil.copyfileobj(pfms_file.file, buffer)

        generation_start = __import__("time").perf_counter()

        result = await asyncio.to_thread(
            generate_epms_pfms_report,
            epms_file=str(epms_path),
            pfms_file=str(pfms_path),
            output_file=str(output_path),
            financial_year=financial_year,
            report_date=report_date,
        )

        generation_time = (
            __import__("time").perf_counter() - generation_start
        )

        if not output_path.exists():
            raise Exception(
                "E-PMS vs PFMS generation completed but the output Excel file was not created."
            )

        print(
            f"E-PMS vs PFMS report generated in {generation_time:.3f} seconds",
            flush=True
        )

        return {
            "success": True,
            "message": "E-PMS vs PFMS report generated successfully.",
            "file_id": report_id,
            "download_url": f"/download/{report_id}",
            "preview_url": f"/preview/{report_id}",
            "financial_year": financial_year,
            "report_date": report_date,
            "preview": result,
            "generation_time_seconds": round(generation_time, 3),
        }

    except Exception as e:
        print(
            "\n[ERROR] E-PMS VS PFMS REPORT GENERATION FAILED",
            flush=True
        )
        print(repr(e), flush=True)
        traceback.print_exc()

        raise HTTPException(
            status_code=500,
            detail=str(e)
        )

    finally:
        try:
            await epms_file.close()
        except Exception:
            pass

        try:
            await pfms_file.close()
        except Exception:
            pass


# ============================================================
# PREVIEW GENERATED EXCEL
# ============================================================

@app.get("/preview/{report_id}")
def preview_report(
    report_id: str
):

    print(
        "\n" + "=" * 70,
        flush=True
    )

    print(
        "EXCEL PREVIEW REQUEST",
        flush=True
    )

    print(
        f"Report ID: {report_id}",
        flush=True
    )

    print(
        "=" * 70,
        flush=True
    )


    # ========================================================
    # FIND GENERATED FILE
    # ========================================================

    matching_files = list(
        OUTPUT_FOLDER.rglob(
            f"*{report_id}*.xlsx"
        )
    )


    if not matching_files:

        print(
            "Preview file not found.",
            flush=True
        )

        raise HTTPException(
            status_code=404,
            detail="Generated report not found."
        )


    file_path = matching_files[0]


    print(
        f"Preview file: {file_path}",
        flush=True
    )


    # ========================================================
    # READ EXCEL
    # ========================================================

    try:

        workbook = load_workbook(

            filename=str(
                file_path
            ),

            data_only=False,

            read_only=True
        )


        # Use the first worksheet.
        sheet_name = (
            workbook.sheetnames[0]
        )

        worksheet = workbook[
            sheet_name
        ]


        rows = []


        # ----------------------------------------------------
        # Read rows
        # ----------------------------------------------------

        for row in worksheet.iter_rows(
            values_only=True
        ):

            rows.append([

                ""
                if value is None
                else value

                for value
                in row

            ])


        total_rows = len(
            rows
        )

        total_columns = (
            worksheet.max_column
        )


        workbook.close()


        print(
            f"Preview sheet: {sheet_name}",
            flush=True
        )

        print(
            f"Preview rows: {total_rows}",
            flush=True
        )

        print(
            f"Preview columns: {total_columns}",
            flush=True
        )


        # ====================================================
        # RETURN PREVIEW
        # ====================================================

        return {

            "success":
                True,

            "sheet_name":
                sheet_name,

            "total_rows":
                total_rows,

            "total_columns":
                total_columns,

            "rows":
                rows
        }


    except Exception as e:

        print(
            "[ERROR] Excel preview failed:",
            str(e),
            flush=True
        )

        traceback.print_exc()


        raise HTTPException(
            status_code=500,
            detail=
                f"Unable to preview Excel: {str(e)}"
        )


# ============================================================
# DOWNLOAD GENERATED EXCEL
# ============================================================

@app.get(
    "/download/{report_id}"
)
def download_report(
    report_id: str
):

    print(
        "\nDOWNLOAD REQUEST:",
        report_id,
        flush=True
    )


    # ========================================================
    # FIND GENERATED FILE
    # ========================================================

    matches = list(
        OUTPUT_FOLDER.rglob(
            f"*{report_id}*.xlsx"
        )
    )


    if not matches:

        print(
            "Download file not found.",
            flush=True
        )

        raise HTTPException(
            status_code=404,
            detail="Generated report not found."
        )


    file_path = matches[0]

    # Select the final browser download name from the generated report.
    # PAY01/PAY03 are encoded in the internal output filename above.
    internal_name = file_path.name.lower()
    if "_epms_pfms_" in internal_name:
        download_filename = "filled_e_pms_vs_pfms_booking_report.xlsx"
    elif "_full_overview_" in internal_name:
        download_filename = "filled_vigyan_dhara_full_overview_report.xlsx"
    elif "division_wise_htsa03" in internal_name or "division_wise_htsa_03" in internal_name or "htsa_03_division_wise" in internal_name or "vigyan_dhara_htsa_03_division_wise_ae" in internal_name:
        download_filename = "filled_vigyan_dhara_htsa_03_division_wise_ae.xlsx"
    elif "_pay03_" in internal_name:
        download_filename = "filled_vigyan_dhara_report_pay03.xlsx"
    else:
        download_filename = "filled_vigyan_dhara_report_pay01.xlsx"


    print(
        f"Downloading report: "
        f"{file_path}",
        flush=True
    )


    # ========================================================
    # DOWNLOAD
    # ========================================================

    return FileResponse(

        path=str(
            file_path
        ),

        filename=
            download_filename,

        media_type=
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
    )
