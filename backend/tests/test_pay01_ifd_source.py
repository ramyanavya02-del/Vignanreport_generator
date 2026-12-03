from importlib import import_module

from openpyxl import Workbook


def test_read_source_data_corrects_ifds_without_cross_sanction_duplicates(
    tmp_path,
    monkeypatch,
):
    generator = import_module("report_generators.report_generator")
    source_file = tmp_path / "source.xlsx"
    corrections = {
        "IFD/SOURCE/COLLISION": "IFD/SOURCE/ORIGINAL",
        "IFD/SOURCE/WRONG": "IFD/SOURCE/CORRECTED",
    }

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "SanctionStatus"
    worksheet.append([
        "Sr. No.",
        "Sanction No",
        "Account Head",
        "Credit Amount",
        "IFD Number",
    ])
    worksheet.append(["DST/SANCTION/ONE", None, None, None, None])
    worksheet.append([
        1,
        None,
        "3425602007601-31-5",
        100,
        "IFD/SOURCE/ORIGINAL",
    ])
    worksheet.append(["DST/SANCTION/TWO", None, None, None, None])
    worksheet.append([
        2,
        None,
        "3425602007601-31-5",
        200,
        "IFD/SOURCE/COLLISION",
    ])
    worksheet.append(["DST/SANCTION/THREE", None, None, None, None])
    worksheet.append([
        3,
        None,
        "3425602007601-31-5",
        300,
        "IFD/SOURCE/WRONG",
    ])
    workbook.save(source_file)
    workbook.close()

    monkeypatch.setattr(
        generator,
        "correct_ifd_number",
        lambda value: corrections.get(value, value),
    )

    transactions = generator.read_source_data(str(source_file))

    assert transactions["_IFD_Number"].tolist() == [
        "IFD/SOURCE/ORIGINAL",
        "IFD/SOURCE/COLLISION",
        "IFD/SOURCE/CORRECTED",
    ]


def test_read_source_data_recognizes_non_slash_sanction_labels(
    tmp_path,
    monkeypatch,
):
    generator = import_module("report_generators.report_generator")
    source_file = tmp_path / "source.xlsx"
    sanctions = [
        "17.2.2013-NEB",
        "DSTWIDUSHI-A-SR-2024-7 (G)",
        "FIST-ENGGSCIENCE-EXPERTCOMMITTEEMEETING-Part(1)",
    ]

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "SanctionStatus"
    worksheet.append([
        "Sr. No.",
        "Sanction No",
        "Account Head",
        "Credit Amount",
        "IFD Number",
    ])
    for serial, sanction in enumerate(sanctions, start=1):
        worksheet.append([sanction, None, None, None, None])
        worksheet.append([
            serial,
            None,
            "3425602007601-31-5",
            100,
            f"IFD/SOURCE/{serial}",
        ])
    workbook.save(source_file)
    workbook.close()

    monkeypatch.setattr(
        generator,
        "correct_ifd_number",
        lambda value: value,
    )

    transactions = generator.read_source_data(str(source_file))

    assert transactions["_Sanction_No"].tolist() == sanctions
