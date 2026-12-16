import tempfile
import unittest
from pathlib import Path

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from infrastructure.repository_memory import InMemoryCellRepository
from infrastructure.xlsx_io import XlsxCellIO, _export_cells_grid
from tests import test_xlsx_linear_fit

SUMMARY_SHEET = "Cells data"


def grid_values(count: int) -> list[tuple[str, str, str, str]]:
    """What the «Запись» grid hands to the export: name, drift, RnS and RnS error texts per cell."""
    return [(f"Cell {n}", f"Уход: 0.{n}", f"RnS: {n}0.5", "Ошибка RnS: 1.00%") for n in range(1, count + 1)]


def summary_row(sheet: Worksheet, row: int) -> list:
    return [sheet.cell(row=row, column=col).value for col in range(1, sheet.max_column + 1)]


class XlsxCellsGridTests(unittest.TestCase):
    def test_summary_sheet_has_three_cells_per_row(self) -> None:
        sheet = openpyxl.Workbook().active
        _export_cells_grid(sheet, grid_values(7))
        # Each grid row becomes a block of 4 sheet rows: name header, drift, RnS, RnS error.
        assert sheet.max_column == 3
        assert sheet.max_row == 12
        assert summary_row(sheet, 1) == ["Cell 1", "Cell 2", "Cell 3"]
        assert summary_row(sheet, 5) == ["Cell 4", "Cell 5", "Cell 6"]
        assert summary_row(sheet, 9) == ["Cell 7", None, None]
        assert summary_row(sheet, 2) == [0.1, 0.2, 0.3]
        assert summary_row(sheet, 11) == [70.5, None, None]
        assert summary_row(sheet, 12) == [1.0, None, None]
        assert sheet.cell(row=5, column=2).font.bold
        assert not sheet.cell(row=6, column=2).font.bold

    def test_summary_rows_show_units_and_stay_numeric(self) -> None:
        sheet = openpyxl.Workbook().active
        texts = [
            ("RQC-04-12", "Уход: -0.769", "RnS: 2038.8", "Ошибка RnS: 1.92%"),
            ("", "", "", ""),
            ("No RnS", "Уход: 0.0", "RnS: 0", "Ошибка RnS: --%"),
        ]
        _export_cells_grid(sheet, texts)
        assert [sheet.cell(row, 1).value for row in range(1, 5)] == [
            "RQC-04-12",
            -0.769,
            2038.8,
            1.92,
        ]
        # The percent sign is escaped: a bare one would show 192,00 %.
        formats = ["General", '0.000" мкм"', '0" Ω·мкм²"', '0.00" "\\%']
        assert [sheet.cell(row, 1).number_format for row in range(1, 5)] == formats
        assert [sheet.cell(row, 2).value for row in range(2, 5)] == [None] * 3
        assert [sheet.cell(row, 3).value for row in range(1, 5)] == [
            "No RnS",
            0,
            0,
            "Ошибка RnS: --%",
        ]

    def test_summary_columns_fit_the_text_with_units(self) -> None:
        sheet = openpyxl.Workbook().active
        _export_cells_grid(
            sheet,
            [
                ("A", "Уход: -0.769", "RnS: 1234567.8", "Ошибка RnS: 1.92%"),
                ("B", "", "", ""),
            ],
        )
        assert sheet.column_dimensions["A"].width == len("1234568 Ω·мкм²") + 2
        assert sheet.column_dimensions["B"].width == 12

    def test_save_writes_summary_like_the_ui_grid(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "summary.xlsx"
            XlsxCellIO().save(str(output), grid_values(9), InMemoryCellRepository())
            sheet = openpyxl.load_workbook(output)[SUMMARY_SHEET]
            assert sheet.max_column == 3
            assert [summary_row(sheet, row)[0] for row in (1, 5, 9)] == ["Cell 1", "Cell 4", "Cell 7"]
            assert summary_row(sheet, 9) == ["Cell 7", "Cell 8", "Cell 9"]

    def test_cells_beyond_the_old_sixteen_round_trip(self) -> None:
        for number in (7, 8, 17, 123):
            with self.subTest(cell=number), tempfile.TemporaryDirectory() as tmp:
                output = Path(tmp) / "many-cells.xlsx"
                repo = test_xlsx_linear_fit.XlsxLinearFitTests.repo_with_cell(cell=number)
                XlsxCellIO().save(str(output), grid_values(number), repo)
                assert f"Cell №{number} Обычный расчёт" in openpyxl.load_workbook(output).sheetnames
                loaded, errors = XlsxCellIO().load(str(output))
                assert errors == []
                assert [(item["cell"], item["name"]) for item in loaded] == [(number, "Обычный расчёт")]

    def test_files_with_four_cells_per_summary_row_still_load(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            current = Path(tmp) / "current.xlsx"
            repo = test_xlsx_linear_fit.XlsxLinearFitTests.repo_with_cell(cell=8)
            XlsxCellIO().save(str(current), grid_values(9), repo)
            old_layout = Path(tmp) / "old-layout.xlsx"
            workbook = openpyxl.load_workbook(current)
            del workbook[SUMMARY_SHEET]
            _export_cells_grid(workbook.create_sheet(SUMMARY_SHEET, 0), grid_values(16), columns=4)
            workbook.save(old_layout)
            assert openpyxl.load_workbook(old_layout)[SUMMARY_SHEET].max_column == 4

            expected, expected_errors = XlsxCellIO().load(str(current))
            loaded, errors = XlsxCellIO().load(str(old_layout))
            assert errors == expected_errors == []
            assert [(item["cell"], item["name"], item["slope"]) for item in loaded] == [
                (item["cell"], item["name"], item["slope"]) for item in expected
            ]

    def test_extension_in_capitals_is_not_doubled(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "CELLS.XLSX"
            XlsxCellIO().save(str(path), grid_values(6), InMemoryCellRepository())
            assert [file.name for file in Path(directory).iterdir()] == ["CELLS.XLSX"]


if __name__ == "__main__":
    unittest.main()
