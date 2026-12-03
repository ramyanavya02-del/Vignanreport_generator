from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook

from report_generators.division_wise_actual_expenditure_report import (
    _division_key,
    _normalize_sanction_key,
    _pay01_filtered_category_report,
    _summarize_pay03_reconciliation,
    _template_category_columns,
)
from report_generators.epms_pfms_report import (
    _classify,
    _find_col,
    _load_codes,
    _number,
    _prepare_epms,
    _read_epms,
    _text,
)
from report_generators.report_generator import (
    classify_transactions,
    read_codes,
    read_source_data,
)


BASE_DIR = Path(__file__).resolve().parent.parent
TEMPLATE_FILE = (
    BASE_DIR
    / "templates"
    / "Division-wise e-PMS, PAO & CNA Sanction status Summary Report templete.xlsx"
)
BUDGET_FILE = BASE_DIR / "templates" / "Budget updated.xlsx"
ACTUAL_TEMPLATE_FILE = (
    BASE_DIR / "templates" / "division-wise actual expenditure templete.xlsx"
)


DIVISION_ALIASES = {
    "S&T": "S&T Capacity Building (S&TCB)",
    "S & T": "S&T Capacity Building (S&TCB)",
    "INSPIRE": "S&T Capacity Building (S&TCB)",
    "R & D Infrastructure": "R&D SUPPORT",
    "International Cooperation Division": "ICD",
    "Climate  Energy and Sustainable Technology (CEST)": "CEST",
    "Technology Translation and Innovation": "TTI",
    "CSRI & SATYAM": "CSRI",
    "Science for Equity Empowerment and Development (SEED)": "SEED",
    "State S&T Program (SSTP)": "SSTP",
    "Nano Mission": "NANO",
    "NAMD": "NANO",
    "Good Laboratory Practice": "GLP",
    "National Geospatial Programme": "NGP-NSDI",
    "NSDI": "NGP-NSDI",
    "Frontier and Futuristic Technologies": "FFT",
    "PRC (incl. NSTMIS)": "PRC",
    "NSTMIS": "PRC",
    "PCPM": "PRC",
}


def _division_lookup(template_divisions: list[str]) -> dict[str, str]:
    lookup = {_division_key(name): name for name in template_divisions}
    for alias, target in DIVISION_ALIASES.items():
        target_key = _division_key(target)
        if target_key in lookup:
            lookup[_division_key(alias)] = lookup[target_key]
    return lookup


def _map_division(value: Any, lookup: dict[str, str]) -> str | None:
    text = _text(value)
    if not text:
        return None
    return lookup.get(_division_key(text))


def _budget_by_division(template_divisions: list[str]) -> dict[str, float]:
    if not BUDGET_FILE.exists():
        raise FileNotFoundError(f"Budget workbook not found: {BUDGET_FILE}")

    workbook = load_workbook(BUDGET_FILE, data_only=True, read_only=True)
    try:
        worksheet = workbook.active
        header_row = None
        division_column = None
        grand_total_column = None

        for row_number in range(1, min(worksheet.max_row, 20) + 1):
            values = [
                re.sub(
                    r"[^A-Z0-9]+",
                    "",
                    _text(worksheet.cell(row_number, column).value).upper(),
                )
                for column in range(1, worksheet.max_column + 1)
            ]
            if "DIVISION" not in values or "GRANDTOTAL" not in values:
                continue
            header_row = row_number
            division_column = values.index("DIVISION") + 1
            grand_total_column = values.index("GRANDTOTAL") + 1
            break

        if header_row is None or division_column is None or grand_total_column is None:
            raise ValueError("Could not locate division budgets in Budget updated.xlsx.")

        lookup = _division_lookup(template_divisions)
        budgets: dict[str, float] = defaultdict(float)

        for row_number in range(header_row + 1, worksheet.max_row + 1):
            name = _text(worksheet.cell(row_number, division_column).value)
            name_key = re.sub(r"[^A-Z0-9]+", "", name.upper())
            if not name or "GRANDTOTAL" in name_key or "TOTALBUDGET" in name_key:
                continue

            division = _map_division(name, lookup)
            if division is None:
                continue

            total_value = pd.to_numeric(
                worksheet.cell(row_number, grand_total_column).value,
                errors="coerce",
            )
            if pd.notna(total_value):
                budgets[division] += float(total_value)
            else:
                budgets[division] += sum(
                    _number(worksheet.cell(row_number, column).value)
                    for column in range(division_column + 1, grand_total_column)
                )

        return dict(budgets)
    finally:
        workbook.close()


def _epms_summary(epms_file: str, template_divisions: list[str]):
    lookup = _division_lookup(template_divisions)
    codes = _load_codes()
    raw = _read_epms(epms_file)

    sanction_file_column = _find_col(raw, ["Sanction File No.", "Sanction File No"])
    diary_column = _find_col(raw, ["Diary No.(General/Capital/Salary)", "Diary No"])
    division_column = _find_col(raw, ["Division"])
    if not diary_column or not division_column:
        raise ValueError("e-PMS file must contain Diary No. and Division columns.")

    sanction_keys: dict[str, set[str]] = defaultdict(set)
    for _, row in raw.iterrows():
        diary = _text(row.get(diary_column, ""))
        sanction_file = _text(row.get(sanction_file_column, "")) if sanction_file_column else ""
        if not diary and not sanction_file:
            continue

        division = _map_division(
            _classify(sanction_file, row.get(division_column, ""), codes),
            lookup,
        )
        if division:
            sanction_keys[division].add(sanction_file or diary)

    prepared = _prepare_epms(epms_file, codes)
    amounts: dict[str, float] = defaultdict(float)
    for _, row in prepared.iterrows():
        division = _map_division(row.get("Division", ""), lookup)
        if division:
            amounts[division] += float(row.get("Vetting", 0.0))

    return sanction_keys, amounts


def _pay01_release_summary(pay01_file: str, template_divisions: list[str]):
    source = read_source_data(pay01_file)
    division_mapping, category_mapping, account_mapping, _ = read_codes()
    matched, _ = classify_transactions(
        source,
        division_mapping,
        category_mapping,
        account_mapping,
    )
    if matched.empty:
        raise ValueError("No matched PAY01 sanctions were found.")

    lookup = _division_lookup(template_divisions)
    counts: dict[str, set[str]] = defaultdict(set)
    amounts: dict[str, float] = defaultdict(float)
    matched["Credit Amount"] = pd.to_numeric(
        matched["Credit Amount"], errors="coerce"
    ).fillna(0.0)

    for _, row in matched.iterrows():
        division = _map_division(row.get("Final Division", ""), lookup)
        sanction = _text(row.get("_Sanction_No", ""))
        if not division or not sanction:
            continue
        counts[division].add(sanction)
        amounts[division] += float(row["Credit Amount"])

    return counts, amounts


def generate_sanction_status_summary_report(
    epms_file: str,
    pay01_file: str,
    pay03_file: str,
    output_file: str,
    financial_year: str,
    report_date: str,
) -> dict[str, Any]:
    if not TEMPLATE_FILE.exists():
        raise FileNotFoundError(f"Sanction status template not found: {TEMPLATE_FILE}")

    workbook = load_workbook(TEMPLATE_FILE)
    worksheet = workbook[workbook.sheetnames[0]]
    worksheet["A2"] = f"FY: {financial_year} (Date: {report_date})"

    data_start = 9
    total_row = 29
    template_divisions = [
        _text(worksheet.cell(row, 2).value)
        for row in range(data_start, total_row)
        if _text(worksheet.cell(row, 2).value)
    ]
    division_lookup = _division_lookup(template_divisions)

    budget = _budget_by_division(template_divisions)
    epms_sanctions, epms_amounts = _epms_summary(epms_file, template_divisions)
    pay01_sanctions, pay01_amounts = _pay01_release_summary(pay01_file, template_divisions)

    actual_template = load_workbook(ACTUAL_TEMPLATE_FILE, data_only=False, read_only=True)
    try:
        actual_worksheet = actual_template[actual_template.sheetnames[0]]
        actual_header, category_columns = _template_category_columns(actual_worksheet)
        actual_divisions = [
            _text(actual_worksheet.cell(row, 2).value)
            for row in range(actual_header + 1, actual_worksheet.max_row + 1)
            if _text(actual_worksheet.cell(row, 2).value)
            and "TOTAL" not in _text(actual_worksheet.cell(row, 2).value).upper()
        ]
    finally:
        actual_template.close()

    pay03 = _summarize_pay03_reconciliation(pay03_file)
    actual_sanctions: dict[str, set[str]] = defaultdict(set)
    actual_amounts: dict[str, float] = defaultdict(float)

    for record in pay03.values():
        division = _map_division(record.get("division", ""), division_lookup)
        sanction = _normalize_sanction_key(record.get("sanction_no", ""))
        if division and sanction:
            actual_sanctions[division].add(sanction)
            actual_amounts[division] += float(record.get("grand_total", 0.0))

    for bank_mode in ("blank", "non_rbi"):
        category_amounts, section_sanctions = _pay01_filtered_category_report(
            pay01_file,
            category_columns,
            actual_divisions,
            bank_mode,
        )
        for source_division, categories in category_amounts.items():
            division = _map_division(source_division, division_lookup)
            if division:
                actual_amounts[division] += sum(categories.values())
        for source_division, sanctions in section_sanctions.items():
            division = _map_division(source_division, division_lookup)
            if division:
                actual_sanctions[division].update(
                    _normalize_sanction_key(sanction)
                    for sanction in sanctions
                    if _normalize_sanction_key(sanction)
                )

    totals = [0.0] * 7
    for row, division in enumerate(template_divisions, start=data_start):
        budget_value = budget.get(division, 0.0)
        epms_count = len(epms_sanctions.get(division, set()))
        epms_amount = epms_amounts.get(division, 0.0)
        pay01_count = len(pay01_sanctions.get(division, set()))
        pay01_amount = pay01_amounts.get(division, 0.0)
        actual_count = len(actual_sanctions.get(division, set()))
        actual_amount = actual_amounts.get(division, 0.0)

        values = (
            budget_value,
            epms_count,
            epms_amount / 10_000_000,
            pay01_count,
            pay01_amount / 10_000_000,
            actual_count,
            actual_amount / 10_000_000,
        )
        for column, value in enumerate(values, start=3):
            worksheet.cell(row, column).value = (
                round(value, 2) if column in (3, 5, 7, 9) else int(value)
            )
        totals = [current + value for current, value in zip(totals, values)]

    for column, value in enumerate(totals, start=3):
        worksheet.cell(total_row, column).value = (
            round(value, 2) if column in (3, 5, 7, 9) else int(value)
        )

    for row in range(data_start, total_row + 1):
        for column in (3, 5, 7, 9):
            worksheet.cell(row, column).number_format = "0.00"
        for column in (4, 6, 8):
            worksheet.cell(row, column).number_format = "#,##0"

    workbook.save(output_file)
    workbook.close()

    return {
        "success": True,
        "divisions": len(template_divisions),
        "budget_cr": round(totals[0], 2),
        "epms_sanctions": int(totals[1]),
        "epms_vetting_cr": round(totals[2], 2),
        "pay01_sanctions": int(totals[3]),
        "pay01_release_cr": round(totals[4], 2),
        "actual_sanctions": int(totals[5]),
        "actual_expenditure_cr": round(totals[6], 2),
    }