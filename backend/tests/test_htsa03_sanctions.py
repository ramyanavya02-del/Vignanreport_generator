from importlib import import_module
from types import SimpleNamespace


def test_pay01_serial_scan_recovers_missing_worksheet_dimensions(monkeypatch):
    module = import_module(
        "report_generators.division_wise_actual_expenditure_report"
    )

    class Worksheet:
        def __init__(self, rows, max_row, max_column):
            self.rows = rows
            self.max_row = max_row
            self.max_column = max_column

        def cell(self, row, column):
            return SimpleNamespace(value=self.rows[row - 1][column - 1])

        def iter_rows(self, min_row, values_only):
            yield from self.rows[min_row - 1:]

        def calculate_dimension(self, force=False):
            assert force is True
            self.max_row = len(self.rows)
            self.max_column = max(len(row) for row in self.rows)
            return f"A1:B{self.max_row}"

    class Workbook:
        worksheets = [
            Worksheet([
                ["Sr. No.", "Credit Amount"],
                ["SANCTION/ONE", "Total Sanction Amount :"],
                [1, 100],
            ], None, None),
        ]

        def close(self):
            pass

    monkeypatch.setattr(
        module.openpyxl,
        "load_workbook",
        lambda *args, **kwargs: Workbook(),
    )

    assert module._pay01_sanctions_by_serial("unused.xlsx") == {
        1: "SANCTION/ONE",
    }
