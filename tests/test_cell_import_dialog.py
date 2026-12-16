"""«Импорт из файла»: a file's cells as cards, one is chosen (GitHub #20)."""

import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from PySide6 import QtWidgets

from domain.constants import DataTableColumns
from domain.models import InitialDataItem
from infrastructure.xlsx_io import XlsxCellIO
from tests import test_xlsx_linear_fit
from tests.qt_case import QtTestCase
from ui.cell_import_dialog import CellImportDialog, used_samples
from ui.theme import Theme, apply_application_theme
from ui.ui_scale import UiScale, apply_application_font
from ui.widgets.cell import CellWidget


def sample(row: int, select: object, diameter: object, rn_sqrt: object) -> list:
    values = (
        (DataTableColumns.SELECT, select),
        (DataTableColumns.DIAMETER, diameter),
        (DataTableColumns.RN_SQRT, rn_sqrt),
    )
    return [InitialDataItem(value=v, row=row, col=column.index) for column, v in values]


def cell(number: int, name: str = "", **values: object) -> dict:
    defaults = {"drift": 0.12345, "rns": 34.567, "rns_error": 0.71, "initial_data": []}
    return {"cell": number, "name": name or f"T-{number}", **defaults, **values}


class CellImportDialogTests(QtTestCase):
    def open(self, items: list[dict]) -> CellImportDialog:
        dialog = self.keep(CellImportDialog(items))
        dialog.show()
        self.process_events()
        return dialog

    def test_texts_match_the_recorded_cell(self) -> None:
        param_table = SimpleNamespace()
        for drift, rns, rns_error in (
            (0.12345, 34.567, 0.71),
            (-0.4567, 1034.5, 12.345),
            (0.0, 0.0, 0.5),
            (2.0, 30.0, -0.3),
        ):
            with self.subTest(drift=drift, rns=rns):
                recorded = self.keep(CellWidget(None, 4, param_table, None))
                recorded.set_summary(drift=drift, rns=rns, rns_error=rns_error)
                values = {"drift": drift, "rns": rns, "rns_error": rns_error}
                card = self.open([cell(4, **values)]).cards[0]
                assert card.number.text() == recorded.number.text()
                assert card.drift.text() == recorded.drift.text()
                assert card.rns.text() == recorded.rns.text()
                assert card.rns_error.text() == recorded.rns_error.text()

    def test_missing_values_are_shown_as_dashes(self) -> None:
        items = [cell(1, drift=None, rns=None, rns_error=None), {"cell": 2}]
        for card in self.open(items).cards:
            assert card.drift.text() == "Уход: --"
            assert card.rns.text() == "RnS: --"
            assert card.rns_error.text() == "Ошибка RnS: --%"
            assert card.samples.text() == "Образцов: 0"

    def test_counts_only_the_samples_of_the_fit(self) -> None:
        data = [
            *sample(0, "True", 1.5, 0.2),
            *sample(1, True, 2.5, 0.3),
            *sample(2, "False", 3.5, 0.4),
            *sample(3, "True", "", 0.5),
            *sample(4, "True", 4.5, None),
        ]
        assert used_samples(cell(1, initial_data=data)) == 2

    def test_three_cards_in_a_row_by_cell_number(self) -> None:
        dialog = self.open([cell(number) for number in (9, 2, 17, 1, 5)])
        numbers = [card.number.text() for card in dialog.cards]
        assert numbers == ["№1", "№2", "№5", "№9", "№17"]
        tops = [card.y() for card in dialog.cards]
        assert tops[0] == tops[1] == tops[2] < tops[3] == tops[4]
        lefts = [card.x() for card in dialog.cards]
        assert lefts[0] == lefts[3] < lefts[1] == lefts[4] < lefts[2]

    def test_choosing_returns_the_same_item(self) -> None:
        items = [cell(3), cell(1), cell(2)]
        dialog = self.open(items)
        assert dialog.selected_item is None
        dialog.cards[1].choose_button.click()
        assert dialog.selected_item is items[2]
        assert dialog.result() == QtWidgets.QDialog.DialogCode.Accepted

    def test_cancelling_returns_nothing(self) -> None:
        dialog = self.open([cell(1)])
        dialog.findChild(QtWidgets.QDialogButtonBox).buttons()[0].click()
        assert dialog.selected_item is None
        assert dialog.result() == QtWidgets.QDialog.DialogCode.Rejected

    def test_file_without_cells(self) -> None:
        dialog = self.open([])
        assert dialog.cards == []
        assert dialog.hint.text() == "В файле нет записанных ячеек"

    def test_names_are_shown_as_written(self) -> None:
        name = "<b>A</b> & B"
        card = self.open([cell(1, name=name)]).cards[0]
        assert card.name.text() == name
        assert card.name.sizeHint().width() > card.number.sizeHint().width()

    def test_many_cells_scroll_down_only(self) -> None:
        for theme in Theme:
            for preset in ("normal", "max"):
                with self.subTest(theme=theme.value, preset=preset):
                    apply_application_theme(self.app, theme)
                    apply_application_font(UiScale(preset))
                    dialog = self.open([cell(n, rns=1034.5) for n in range(1, 61)])
                    area = dialog.scroll_area
                    hidden = area.horizontalScrollBar().maximum()
                    assert hidden == 0, (dialog.size(), hidden)
                    assert area.verticalScrollBar().maximum() > 0
                    screen = dialog.screen().availableSize()
                    assert dialog.height() <= screen.height()
                    for label in dialog.cards[0].findChildren(QtWidgets.QLabel):
                        assert label.width() >= label.minimumSizeHint().width()

    def test_cell_of_a_saved_file(self) -> None:
        repo = test_xlsx_linear_fit.XlsxLinearFitTests.repo_with_cell(cell=7)
        with tempfile.TemporaryDirectory() as folder:
            path = str(Path(folder) / "Ячейки.xlsx")
            XlsxCellIO().save(path, [("", "", "", "")] * 7, repo)
            items, errors = XlsxCellIO().load(path)
        assert errors == []
        dialog = self.open(items)
        (card,) = dialog.cards
        assert card.number.text() == "№7"
        assert card.name.text() == repo.get(cell=7).name
        assert card.samples.text() == f"Образцов: {len(items[0]['rn_sqrt_list'])}"
        card.choose_button.click()
        assert dialog.selected_item is items[0]


if __name__ == "__main__":
    unittest.main()
