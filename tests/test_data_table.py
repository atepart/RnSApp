"""The data table: column widths, extra rows, undo and what counts as entered data
(GitHub #20).
"""

from PySide6 import QtCore, QtTest, QtWidgets

from domain.constants import DataTableColumns
from domain.models import InitialDataItem
from domain.sample_content import same_content, saved_content
from tests.qt_case import QtTestCase
from ui.widgets import DataTable

NAME = DataTableColumns.NAME.index
SELECT = DataTableColumns.SELECT.index
DIAMETER = DataTableColumns.DIAMETER.index
AREA = DataTableColumns.SAMPLE_AREA.index
RESISTANCE = DataTableColumns.RESISTANCE.index
RNS = DataTableColumns.RNS.index
SQUARE = DataTableColumns.SQUARE.index
Key = QtCore.Qt.Key


class DataTableTestCase(QtTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.table = self.keep(DataTable(rows=80))
        self.table.resize(900, 600)
        self.table.show()
        self.process_events()
        self.changes = 0
        self.table.content_changed.connect(self._count_change)

    def _count_change(self) -> None:
        self.changes += 1

    def text(self, row: int, column: int) -> str:
        return self.table.item(row, column).text()

    def is_checked(self, row: int) -> bool:
        return self.table.get_row_checkbox(row).isChecked()

    def type_text(
        self,
        row: int,
        column: int,
        text: str,
        end_key: Key | None = Key.Key_Return,
    ) -> None:
        """Edit a cell as the user does; without `end_key` the editor stays open."""
        self.table.setCurrentCell(row, column)
        self.table.editItem(self.table.item(row, column))
        editors = self.table.findChildren(QtWidgets.QLineEdit)
        editor = next(line for line in editors if line.isVisible())
        editor.selectAll()
        QtTest.QTest.keyClicks(editor, text)
        if end_key is not None:
            QtTest.QTest.keyClick(editor, end_key)
            self.process_events()

    def paste(self, text: str, row: int, column: int) -> None:
        self.app.clipboard().setText(text)
        self.table.setCurrentCell(row, column)
        self.table.paste_data()


class ColumnWidthTests(DataTableTestCase):
    def test_size_and_ratio_columns_can_be_resized(self) -> None:
        for column in (DIAMETER, SQUARE):
            self.table.horizontalHeader().resizeSection(column, 231)
            assert self.table.columnWidth(column) == 231

    def test_size_column_keeps_its_width_when_the_input_mode_changes(self) -> None:
        default_width = self.table.columnWidth(DIAMETER)
        self.table.set_sample_size_input_mode("area")
        assert self.table.columnWidth(AREA) == default_width
        self.table.horizontalHeader().resizeSection(AREA, 207)
        self.table.set_sample_size_input_mode("diameter")
        assert self.table.columnWidth(DIAMETER) == 207
        self.table.set_sample_size_input_mode("area")
        assert self.table.columnWidth(AREA) == 207

    def test_headers_fit_into_the_default_widths(self) -> None:
        header = self.table.horizontalHeader()
        for mode, column in (("diameter", DIAMETER), ("area", AREA), ("area", SQUARE)):
            self.table.set_sample_size_input_mode(mode)
            text = DataTableColumns.get_by_index(column).name
            text_width = header.fontMetrics().horizontalAdvance(text)
            assert self.table.columnWidth(column) > text_width

    def test_only_widths_set_by_the_user_are_saved(self) -> None:
        self.table.set_sample_size_input_mode("area")
        self.table.set_text_scale(1.5)
        self.table.set_sample_size_input_mode("diameter")
        assert self.table.column_widths() == {}

    def test_widths_survive_a_restart_at_any_scale(self) -> None:
        for scale in (1.0, 1.25):
            with self.subTest(scale=scale):
                self.table.set_text_scale(scale)
                expected = {NAME: 321, DIAMETER: 188, RESISTANCE: 93, SQUARE: 222}
                for column, width in expected.items():
                    self.table.setColumnWidth(column, width)
                widths = self.table.column_widths()
                for apply_scale_first in (True, False):
                    reopened = self.keep(DataTable(rows=80))
                    if apply_scale_first:
                        reopened.set_text_scale(scale)
                    reopened.restore_column_widths(widths)
                    reopened.set_text_scale(scale)
                    actual = {col: reopened.columnWidth(col) for col in expected}
                    assert actual == expected

    def test_scale_change_enlarges_widths_set_by_the_user(self) -> None:
        self.table.setColumnWidth(NAME, 300)
        self.table.set_text_scale(1.5)
        assert self.table.columnWidth(NAME) == 450
        self.table.set_text_scale(1.0)
        assert self.table.columnWidth(NAME) == 300

    def test_unusable_saved_widths_are_ignored(self) -> None:
        default = self.table.columnWidth(NAME)
        for value in ("abc", None, 0, -5, 1e9, float("nan")):
            self.table.restore_column_widths({"NAME": value, "REMOVED_COLUMN": 100})
            assert self.table.columnWidth(NAME) == default

    def test_header_check_mark_stays_over_its_column_when_scrolled(self) -> None:
        header = self.table.horizontalHeader()
        checkbox = header.checkbox
        self.table.resize(300, 400)
        self.process_events()
        bar = self.table.horizontalScrollBar()
        bar.setValue(bar.maximum())  # the table scrolls by whole columns
        self.process_events()
        assert bar.value() > header.visualIndex(SELECT)  # the first column in sight is past it
        assert not header.rect().intersects(checkbox.geometry())  # it was left over «Диаметр»
        bar.setValue(0)
        self.process_events()
        assert checkbox.geometry().topLeft() == QtCore.QPoint(header.sectionViewportPosition(SELECT), 0)


class RowTests(DataTableTestCase):
    def test_enter_in_the_last_row_adds_ten_rows(self) -> None:
        keys = (Key.Key_Return, Key.Key_Enter)
        for step, (column, key) in enumerate(zip((NAME, RESISTANCE), keys), start=1):
            last = self.table.rowCount() - 1
            self.table.setCurrentCell(last, column)
            QtTest.QTest.keyClick(self.table, key)
            assert self.table.rowCount() == 80 + 10 * step
            assert self.table.currentRow() == last + 1
            assert self.table.currentColumn() == column
        assert [
            self.text(
                row,
                DataTableColumns.NUMBER.index,
            )
            for row in (80, 99)
        ] == ["81", "100"]
        assert self.is_checked(99)

    def test_enter_in_another_row_only_moves_down(self) -> None:
        self.table.setCurrentCell(78, NAME)
        QtTest.QTest.keyClick(self.table, Key.Key_Return)
        assert (self.table.rowCount(), self.table.currentRow()) == (80, 79)

    def test_enter_while_editing_the_last_row_keeps_the_text_and_adds_rows(
        self,
    ) -> None:
        self.type_text(79, RESISTANCE, "12.5")
        assert self.text(79, RESISTANCE) == "12.5"
        assert (self.table.rowCount(), self.table.currentRow()) == (90, 80)

    def test_paste_adds_the_missing_rows(self) -> None:
        self.paste(
            "\r\n".join(f"{n},5\t{n}" for n in range(1, 101)),
            row=10,
            column=DIAMETER,
        )
        assert self.table.rowCount() == 110
        assert self.text(109, DIAMETER) == "100.5"
        assert self.text(109, RESISTANCE) == "100"
        assert self.is_checked(109)
        assert self.text(109, DataTableColumns.NUMBER.index) == "110"

    def test_paste_ignores_values_past_the_last_column(self) -> None:
        self.table.set_sample_size_input_mode("area")
        self.paste("1\t2\t3", row=0, column=AREA)
        assert self.text(0, AREA) == "1"
        assert self.text(0, RNS) == ""

    def test_loaded_rows_past_the_last_one_are_shown(self) -> None:
        self.table.load_data([InitialDataItem(value=7.0, row=94, col=DIAMETER)])
        assert self.table.rowCount() == 95
        assert self.text(94, DIAMETER) == "7.0"
        self.table.load_data([])
        assert self.table.rowCount() == 80

    def test_reset_returns_the_initial_rows_and_all_check_marks(self) -> None:
        self.paste("1\n" * 100, row=0, column=DIAMETER)
        self.table.header.checkbox.setChecked(False)
        self.table.reset()
        assert self.table.rowCount() == 80
        assert not self.table.has_content()
        assert self.table.header.checkbox.isChecked()
        assert all(self.is_checked(row) for row in range(80))
        self.table.clear_all()
        self.table.reset()
        assert all(self.is_checked(row) for row in range(80))


class UndoTests(DataTableTestCase):
    def test_typed_value_and_its_check_mark_are_one_step(self) -> None:
        self.table.clear_all()
        self.table.clear_undo_history()
        self.type_text(3, RESISTANCE, "12")
        assert self.is_checked(3)
        assert self.table.undo()
        assert self.text(3, RESISTANCE) == ""
        assert not self.is_checked(3)
        assert not self.table.undo()

    def test_steps_are_undone_from_the_last_one(self) -> None:
        for text in ("a", "b", "c"):
            self.type_text(0, NAME, text)
        seen = []
        while self.table.undo():
            seen.append(self.text(0, NAME))
        assert seen == ["b", "a", ""]

    def test_paste_delete_and_header_check_mark_are_one_step_each(self) -> None:
        self.paste("a\t\t1\t10\nb\t\t2\t20", row=0, column=NAME)
        pasted = self.table.content_snapshot()
        rows = [(row.name, row.size, row.resistance) for row in pasted]
        assert rows == [("a", 1, 10), ("b", 2, 20)]

        self.table.selectAll()
        QtTest.QTest.keyClick(self.table, Key.Key_Delete)
        assert not self.table.has_content()
        self.table.undo()
        assert self.table.content_snapshot() == pasted

        self.table.header.checkbox.setChecked(False)
        assert not self.is_checked(0)
        self.table.undo()
        assert self.table.content_snapshot() == pasted

        self.table.undo()
        assert not self.table.has_content()

    def test_clearing_is_undone_with_the_check_marks(self) -> None:
        self.paste("1\t10\n2\t20", row=0, column=DIAMETER)
        self.table.get_row_checkbox(1).setChecked(False)
        before = self.table.content_snapshot()
        for clear in (self.table.clear_rn, self.table.clear_all):
            clear()
            assert self.table.content_snapshot() != before
            self.table.undo()
            assert self.table.content_snapshot() == before

    def test_open_editor_is_committed_before_the_table_changes(self) -> None:
        self.type_text(0, DIAMETER, "5", end_key=None)
        self.table.end_editing()
        assert self.text(0, DIAMETER) == "5"

    def test_program_changes_are_not_undone(self) -> None:
        self.type_text(0, DIAMETER, "2")
        changes = self.changes
        self.table.uncheck_rows_with_empty_rn()
        self.table.sync_sample_size_columns()
        self.table.clear_calculations()
        assert self.text(0, AREA)
        assert self.changes == changes
        assert self.table.undo()
        assert self.text(0, DIAMETER) == ""
        assert not self.table.undo()

    def test_loading_starts_a_new_history(self) -> None:
        self.type_text(0, NAME, "old")
        changes = self.changes
        self.table.load_data([InitialDataItem(value="new", row=0, col=NAME)])
        assert self.changes == changes
        assert not self.table.undo()
        assert self.text(0, NAME) == "new"


class ContentTests(DataTableTestCase):
    def test_rows_are_checked_after_clearing_rn(self) -> None:
        self.paste("1\t10", row=0, column=DIAMETER)
        self.table.clear_all()
        self.table.clear_rn()
        self.type_text(5, RESISTANCE, "3")
        assert self.is_checked(5)

    def test_clearing_rn_keeps_the_check_marks(self) -> None:
        self.paste("1\t10", row=0, column=DIAMETER)
        self.table.clear_rn()
        assert self.is_checked(0)
        assert (self.text(0, DIAMETER), self.text(0, RESISTANCE)) == ("1", "")

    def test_recorded_data_is_recognised_after_loading(self) -> None:
        self.paste("a\t\t1\t10\nb\t\t2\t20\n\t\t3\t", row=0, column=NAME)
        self.table.sync_sample_size_columns()
        saved = self.table.dump_data()
        for mode in ("diameter", "area"):
            with self.subTest(mode=mode):
                self.table.load_data(saved)
                self.table.set_sample_size_input_mode(mode)
                assert same_content(
                    self.table.content_snapshot(),
                    saved_content(saved, mode),
                )
                self.table.uncheck_rows_with_empty_rn()
                assert same_content(
                    self.table.content_snapshot(),
                    saved_content(saved, mode),
                )

    def test_every_edit_differs_from_the_recorded_data(self) -> None:
        self.paste("a\t\t1\t10", row=0, column=NAME)
        saved = self.table.dump_data()
        edits = (
            lambda: self.type_text(0, NAME, "b"),
            lambda: self.type_text(0, DIAMETER, "1.5"),
            lambda: self.type_text(0, RESISTANCE, "11"),
            lambda: self.type_text(4, RESISTANCE, "11"),
            lambda: self.table.get_row_checkbox(0).click(),
        )
        for edit in edits:
            edit()
            assert not same_content(
                self.table.content_snapshot(),
                saved_content(saved, "diameter"),
            )
            self.table.undo()
            assert same_content(
                self.table.content_snapshot(),
                saved_content(saved, "diameter"),
            )

    def test_equal_numbers_written_differently_are_the_same_data(self) -> None:
        self.paste("a\t\t1\t10", row=0, column=NAME)
        saved = self.table.dump_data()
        self.type_text(0, DIAMETER, "1,0")
        self.type_text(0, RESISTANCE, "10.00")
        assert same_content(
            self.table.content_snapshot(),
            saved_content(saved, "diameter"),
        )
