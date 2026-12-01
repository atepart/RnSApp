import tempfile
import unittest
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

from domain.constants import DataTableColumns, ParamTableColumns
from infrastructure.xlsx_io import XlsxCellIO
from infrastructure.xlsx_sample_drift import SAMPLE_DRIFT_HEADERS, SampleDriftRefs, sample_drift_formulas
from tests import test_xlsx_linear_fit


class SampleDriftFormulaTests(unittest.TestCase):
    def test_formulas_follow_the_agreed_definitions(self) -> None:
        refs = SampleDriftRefs(diameter="D5", rns_over_rn="I5", total_drift="$O$2", selected="$C5")
        assert sample_drift_formulas(refs, sample_drift="K5", drift_error="L5") == (
            '=IF($C5,IFERROR(D5-SQRT(4*I5/PI()),""),"")',
            '=IF($C5,IFERROR(K5-$O$2,""),"")',
            '=IF($C5,IFERROR(L5/$O$2*100,""),"")',
        )

    def test_without_selection_column_only_errors_are_guarded(self) -> None:
        refs = SampleDriftRefs(diameter="D2", rns_over_rn="I2", total_drift="$O$2")
        assert sample_drift_formulas(refs, "K2", "L2")[0] == '=IFERROR(D2-SQRT(4*I2/PI()),"")'


class SampleDriftExportTests(unittest.TestCase):
    def test_export_appends_drift_columns_after_the_data_block(self) -> None:
        repo = test_xlsx_linear_fit.XlsxLinearFitTests.repo_with_cell()
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "drift.xlsx"
            XlsxCellIO().save(str(path), [("Обычный расчёт", "", "", "")], repo)
            workbook = openpyxl.load_workbook(path)
            sheet = workbook[workbook.sheetnames[1]]
            headers = {sheet.cell(1, col).value: col for col in range(1, sheet.max_column + 1)}

            first = headers[SAMPLE_DRIFT_HEADERS[0]]
            assert get_column_letter(first) == "K"
            assert [sheet.cell(1, first + offset).value for offset in range(3)] == list(SAMPLE_DRIFT_HEADERS)
            assert headers[ParamTableColumns.SLOPE.name] == first + 4  # one gap column before results

            drift_ref = f"${get_column_letter(headers[ParamTableColumns.DRIFT.name])}$2"
            diameter = get_column_letter(headers[DataTableColumns.DIAMETER.slug])
            square = get_column_letter(headers[DataTableColumns.SQUARE.slug])
            select = get_column_letter(headers[DataTableColumns.SELECT.slug])
            assert sheet.cell(3, first).value == f'=IF(${select}3,IFERROR({diameter}3-SQRT(4*{square}3/PI()),""),"")'
            assert sheet.cell(3, first + 1).value == f'=IF(${select}3,IFERROR(K3-{drift_ref},""),"")'
            assert sheet.cell(3, first + 2).value == f'=IF(${select}3,IFERROR(L3/{drift_ref}*100,""),"")'

    def test_round_trip_ignores_drift_columns(self) -> None:
        repo = test_xlsx_linear_fit.XlsxLinearFitTests.repo_with_cell()
        original = repo.get(cell=1)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "drift.xlsx"
            XlsxCellIO().save(str(path), [("Обычный расчёт", "", "", "")], repo)
            loaded, errors = XlsxCellIO().load(str(path))
        assert errors == []
        assert len(loaded) == 1
        assert abs(loaded[0]["drift"] - original.drift) < 1e-9
        assert abs(loaded[0]["rns"] - original.rns) < 1e-9


if __name__ == "__main__":
    unittest.main()
