import importlib

import pandas as pd


def test_pending_uses_corrected_ifd_and_full_credit_amount():
    from openpyxl import Workbook

    mod = importlib.import_module("report_generators.epms_pfms_report")
    epms = pd.DataFrame([
        {
            "IFD": "IFD/A/31/001",
            "Vetting": 100.0,
            "Division": "S & T",
            "ProjectType": "Meeting",
            "SanctionFile": "SHARED",
        },
        {
            "IFD": "IFD/A/31/002",
            "Vetting": 100.0,
            "Division": "S & T",
            "ProjectType": "Meeting",
            "SanctionFile": "SHARED",
        },
        {
            "IFD": "IFD/B/31/001",
            "Vetting": 100.0,
            "Division": "OTHER",
            "ProjectType": "Meeting",
            "SanctionFile": "OTHER",
        },
    ])
    pfms = pd.DataFrame([
        {"IFD": "IFD/A/31/001", "Credit": 25.0},
        {"IFD": "IFD/A/31/001", "Credit": 25.0},
        {"IFD": "IFD/A/31/002", "Credit": 100.0},
    ])

    pending = mod._pending_epms_sanctions(epms, pfms)

    assert pending["IFD"].tolist() == [
        "IFD/A/31/001",
        "IFD/B/31/001",
    ]
    assert pending["Credit"].tolist() == [50.0, 0.0]
    assert pending["PendingAmount"].tolist() == [50.0, 100.0]
    assert len(pending) == 2
    assert mod._sanction_count(pending) == 2
    assert mod._sanction_count(pending[pending["Division"] == "S & T"]) == 1

    workbook = Workbook()
    detail_count = mod._add_pending_details_sheet(workbook, pending)
    sheet = workbook["Pending Details"]
    assert detail_count == len(pending)
    assert sheet.max_row == len(pending) + 1
    assert sheet["J2"].value == 50.0
    assert sheet["M2"].value == 1


def test_prepare_epms_excludes_zero_and_dash_vetting(tmp_path):
    mod = importlib.import_module("report_generators.epms_pfms_report")
    source = pd.DataFrame([
        {
            "Diary No.(General/Capital/Salary)": "IFD/C/VD/010126/31/00001",
            "Vetting Amt. (in INR)": 0,
            "Project Type": "Projects",
        },
        {
            "Diary No.(General/Capital/Salary)": "IFD/C/VD/010126/31/00002",
            "Vetting Amt. (in INR)": "-",
            "Project Type": "Projects",
        },
        {
            "Diary No.(General/Capital/Salary)": "IFD/C/VD/010126/31/00003",
            "Vetting Amt. (in INR)": 100.0,
            "Project Type": "Projects",
        },
        {
            "Diary No.(General/Capital/Salary)": "IFD/C/VD/010126/31/00003",
            "Vetting Amt. (in INR)": "-",
            "Project Type": "Projects",
        },
    ])
    path = tmp_path / "epms.xlsx"
    source.to_excel(path, index=False)

    prepared = mod._prepare_epms(str(path), [])

    assert prepared["IFD"].tolist() == ["IFD/C/VD/010126/31/00003"]
    assert prepared["Vetting"].tolist() == [100.0]
