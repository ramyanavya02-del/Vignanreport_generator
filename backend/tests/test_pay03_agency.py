import importlib

import pandas as pd


def test_pay03_normalizes_prc_as_pcpm():
    mod = importlib.import_module("report_generators.report_generator")

    assert mod._pay03_normalize_division("PRC") == "PCPM"
    assert mod._pay03_normalize_division("PCPM") == "PCPM"


def test_classify_transactions_matches_codes_with_dots_and_dashes():
    mod = importlib.import_module("report_generators.report_generator")

    transactions = pd.DataFrame([
        {
            "_Sanction_No": "DSTWIDUSHI-A",
            "Account Head": "ABC-01",
            "Account Head Name": "General Head",
        },
        {
            "_Sanction_No": "DSTWIDUSHI-A-SR-2024-7 (G)",
            "Account Head": "DEF-01",
            "Account Head Name": "General Head",
        },
        {
            "_Sanction_No": "17.2.2013-NEB",
            "Account Head": "XYZ-01",
            "Account Head Name": "General Head",
        },
    ])

    division_mapping = {
        "__CODE_MAPPING__": {
            "DSTWIDUSHI-A": "Division 1",
            "17.2.2013-NEB": "Division 2",
        }
    }

    matched, unmatched = mod.classify_transactions(
        transactions,
        division_mapping,
        {},
        {},
    )

    assert matched["Final Division"].tolist() == [
        "Division 1",
        "Division 1",
        "Division 2",
    ]
    assert len(unmatched) == 0


def test_preprocess_ifd_columns_corrects_pfms_and_epms_fields():
    mod = importlib.import_module("report_generators.report_generator")
    source = pd.DataFrame({
        "IFD Number": ["  IFD/C/VD/080726/01924  "],
        "Diary No.(General/Capital/Salary)": [
            "IFD/C/VD/080726/01924"
        ],
    })

    processed = mod.preprocess_ifd_columns(
        source,
        include_diary_columns=True,
    )
    expected = "IFD/C/VD/080726/31/01924"

    assert processed.loc[0, "IFD Number"] == expected
    assert processed.loc[0, "Diary No.(General/Capital/Salary)"] == expected
    assert source.loc[0, "IFD Number"] == "  IFD/C/VD/080726/01924  "


def test_ifd_correction_endpoint_appends_rows(tmp_path, monkeypatch):
    from openpyxl import Workbook, load_workbook

    mod = importlib.import_module("main")
    workbook_path = tmp_path / "IFD_Wrong_and_Corrected_Numbers.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append([
        "S. No.",
        "Wrong IFD Number",
        "Corrected IFD Number",
    ])
    worksheet.append([
        1,
        "wrong-existing",
        "correct-existing",
    ])
    workbook.save(workbook_path)
    workbook.close()
    monkeypatch.setattr(mod, "IFD_CORRECTION_FILE", workbook_path)

    result = mod.append_ifd_corrections({
        "corrections": [
            {"wrong": "wrong-new-1", "corrected": "correct-new-1"},
            {"wrong": "wrong-new-2", "corrected": "correct-new-2"},
        ]
    })

    assert result["added"] == 2
    saved = load_workbook(workbook_path, data_only=True)
    rows = list(saved.active.iter_rows(values_only=True))
    saved.close()
    assert rows[-2:] == [
        (2, "wrong-new-1", "correct-new-1"),
        (3, "wrong-new-2", "correct-new-2"),
    ]


def test_ifd_correction_endpoint_uses_fallback_when_workbook_is_locked(
    tmp_path,
    monkeypatch,
):
    from openpyxl import Workbook

    endpoint = importlib.import_module("main")
    generator = importlib.import_module("report_generators.report_generator")
    workbook_path = tmp_path / "IFD_Wrong_and_Corrected_Numbers.xlsx"
    overrides_path = tmp_path / "IFD_Wrong_and_Corrected_Numbers.overrides.json"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append([
        "S. No.",
        "Wrong IFD Number",
        "Corrected IFD Number",
    ])
    workbook.save(workbook_path)
    workbook.close()
    monkeypatch.setattr(endpoint, "IFD_CORRECTION_FILE", workbook_path)
    monkeypatch.setattr(endpoint, "IFD_CORRECTION_OVERRIDES_FILE", overrides_path)
    monkeypatch.setattr(generator, "IFD_CORRECTION_FILE", workbook_path)
    monkeypatch.setattr(generator, "IFD_CORRECTION_OVERRIDES_FILE", overrides_path)
    monkeypatch.setattr(generator, "_IFD_CORRECTION_CACHE_MAP", {})
    monkeypatch.setattr(generator, "_IFD_CORRECTION_CACHE_SIGNATURE", None)

    replace_file = endpoint.os.replace

    def reject_workbook_replace(source, destination):
        if destination == workbook_path:
            raise PermissionError(13, "Access is denied", str(workbook_path))
        return replace_file(source, destination)

    monkeypatch.setattr(endpoint.os, "replace", reject_workbook_replace)
    wrong = "IDF/C/VD/290626/31/01713"
    corrected = "IFD/C/VD/290626/31/01713"

    result = endpoint.append_ifd_corrections({
        "corrections": [{"wrong": wrong, "corrected": corrected}]
    })

    assert result["success"] is True
    assert result["stored_in_workbook"] is False
    assert "fallback store" in result["message"]
    assert generator.correct_ifd_number(wrong) == corrected


def test_build_category_values_uses_account_head_code_when_final_category_is_non_template():
    mod = importlib.import_module(
        "report_generators.division_wise_actual_expenditure_report"
    )

    pay03_map = {
        "S1": {
            "sanction_no": "S1",
            "division": "S&T Capacity Building (S&TCB)",
            "agency_name": "DST/TDT/SHRI 02/2021 (G)",
            "limit_assigned": 100.0,
            "success": 5.0,
            "pending": 3.0,
            "reinitiated": 2.0,
            "grand_total": 10.0,
            "balance": 90.0,
            "unique_key": "S1|100",
            "normalized_sanction": "S1",
        }
    }

    pay01_map = {
        "S1": {
            "sanction_no": "S1",
            "credit_amount": 100.0,
            "account_head_raw": "3425602007601-31",
            "account_head": "342560200760131",
            "account_head_name": "GEN-GIA General",
            "category": "DST/TDT/SHRI 02/2021 (G)",
            "ifd_number": "IFD-1",
            "unique_key": "S1|100",
            "normalized_sanction": "S1",
        }
    }

    category_columns = [
        (4, "GEN-GIA General\n(3425602007601-31)"),
        (5, "GEN-Capital\n(3425602007601-35)"),
    ]

    division_categories, _, _ = mod._build_category_values(
        pay03_map,
        pay01_map,
        category_columns,
    )

    assert (
        division_categories["S&T Capacity Building (S&TCB)"][
            "GEN-GIA General\n(3425602007601-31)"
        ]
        == 10.0
    )
