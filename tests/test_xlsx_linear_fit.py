import tempfile
import unittest
from pathlib import Path

import openpyxl

from domain.constants import DataTableColumns, ParamTableColumns
from domain.models import InitialDataItem, InitialDataItemList
from domain.utils import calculate_drift, calculate_rn_sqrt, calculate_rns, linear_fit
from infrastructure.repository_memory import InMemoryCellRepository
from infrastructure.xlsx_io import XlsxCellIO


class XlsxLinearFitTests(unittest.TestCase):
    @staticmethod
    def repo_with_cell(
        last_row: int = 3,
        mode: str = "diameter",
        cell: int = 1,
    ) -> InMemoryCellRepository:
        repo = InMemoryCellRepository()
        initial_data = InitialDataItemList()
        for row, diameter, resistance in (
            (0, 1.0, 8.0),
            (1, 2.0, 4.0),
            (2, 4.0, 2.0),
            (last_row, 8.0, 1.0),
        ):
            values = {
                DataTableColumns.NUMBER: row + 1,
                DataTableColumns.NAME: f"Sample {row + 1}",
                DataTableColumns.SELECT: True,
                DataTableColumns.DIAMETER: diameter,
                DataTableColumns.RESISTANCE: resistance,
            }
            for col, value in values.items():
                measurement = InitialDataItem(value=value, row=row, col=col.index)
                initial_data.append(measurement)
        diameters = [1.0, 2.0, 4.0, 8.0]
        resistances = (8, 4, 2, 1)
        transformed = [calculate_rn_sqrt(resistance, 0.0) for resistance in resistances]
        slope, intercept = linear_fit(diameters, transformed)
        repo.update_or_create_item(
            cell=cell,
            name="Обычный расчёт",
            diameter_list=diameters,
            rn_sqrt_list=transformed,
            slope=slope,
            intercept=intercept,
            drift=calculate_drift(slope, intercept),
            rns=calculate_rns(slope),
            drift_error=0.0,
            rns_error=0.0,
            initial_data=initial_data,
            mean_excluded=True,
            sample_size_input_mode=mode,
        )
        return repo

    def test_export_uses_ordinary_formulas_and_excel_trendline(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "ordinary.xlsx"
            repo = self.repo_with_cell()
            XlsxCellIO().save(str(output), [("Cell 1", "Ordinary", "")], repo)
            sheet = openpyxl.load_workbook(output).worksheets[1]
            headers = {cell.value: cell.column for cell in sheet[1] if cell.value}
            assert headers[ParamTableColumns.SLOPE.name] == 15  # after K-M drift columns and a gap
            assert sheet.cell(2, headers[ParamTableColumns.SLOPE.name]).value == (
                '=IF(COUNT(J2:J5)<2,"",IFERROR(SLOPE(J2:J5,D2:D5),""))'
            )
            intercept_col = headers[ParamTableColumns.INTERCEPT.name]
            assert "INTERCEPT(J2:J5,D2:D5)" in sheet.cell(2, intercept_col).value
            assert len(sheet._charts) == 1
            assert len(sheet._charts[0].series) == 1
            assert sheet._charts[0].series[0].trendline.trendlineType == "linear"
            assert sheet._charts[0].series[0].xVal.numRef.f.endswith("$D$2:$D$5")
            assert not any(dim.hidden for dim in sheet.column_dimensions.values())

    def test_chart_keeps_its_size_under_the_results(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "chart.xlsx"
            XlsxCellIO().save(str(output), [("Cell 1", "Ordinary", "")], self.repo_with_cell())
            sheet = openpyxl.load_workbook(output).worksheets[1]
            headers = {cell.value: cell.column for cell in sheet[1] if cell.value}
            anchor = sheet._charts[0].anchor
            assert anchor._from.col == headers[ParamTableColumns.SLOPE.name] - 1
            assert anchor.to.col - anchor._from.col == 6  # L-Q in release 111
            assert anchor.to.row - anchor._from.row == 19

    def test_final_ui_row_is_in_formulas_and_chart(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "last-row.xlsx"
            XlsxCellIO().save(str(output), [], self.repo_with_cell(last_row=79))
            sheet = openpyxl.load_workbook(output).worksheets[1]
            headers = {cell.value: cell.column for cell in sheet[1] if cell.value}
            slope_col = headers[ParamTableColumns.SLOPE.name]
            assert "SLOPE(J2:J81,D2:D81)" in sheet.cell(2, slope_col).value
            assert sheet["J81"].data_type == "f"
            assert sheet._charts[0].series[0].xVal.numRef.f.endswith("$D$2:$D$81")

    def test_round_trip_recalculates_ordinary_fit_and_preserves_metadata(self) -> None:
        for mode in ("diameter", "area"):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as tmp:
                repo = self.repo_with_cell(mode=mode)
                output = Path(tmp) / "round-trip.xlsx"
                XlsxCellIO().save(str(output), [], repo)
                loaded, errors = XlsxCellIO().load(str(output))
                assert errors == []
                assert len(loaded) == 1
                assert abs(loaded[0]["slope"] - repo.get(cell=1).slope) < 1e-12
                assert abs(loaded[0]["intercept"] - repo.get(cell=1).intercept) < 1e-12
                assert loaded[0]["mean_excluded"]
                assert loaded[0]["sample_size_input_mode"] == mode
                assert loaded[0]["diameter_list"] == [1, 2, 4, 8]
                resistance_col = DataTableColumns.RESISTANCE.index
                numeric = loaded[0]["initial_data"].get(row=0, col=resistance_col).value
                assert isinstance(numeric, float)

    def test_unselected_and_empty_measurements_are_not_imported_into_fit(self) -> None:
        repo = self.repo_with_cell()
        cell = repo.get(cell=1)
        cell.initial_data.get(row=3, col=DataTableColumns.SELECT.index).value = False
        cell.initial_data.get(row=2, col=DataTableColumns.RESISTANCE.index).value = ""
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "empty.xlsx"
            XlsxCellIO().save(str(output), [], repo)
            loaded, errors = XlsxCellIO().load(str(output))
            assert errors == []
            transformed = [calculate_rn_sqrt(8, 0), calculate_rn_sqrt(4, 0)]
            expected = linear_fit([1, 2], transformed)
            assert abs(loaded[0]["slope"] - expected[0]) < 1e-12
            resistance_col = DataTableColumns.RESISTANCE.index
            assert loaded[0]["initial_data"].get(row=2, col=resistance_col).value == ""


if __name__ == "__main__":
    unittest.main()
