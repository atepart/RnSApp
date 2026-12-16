import contextlib
import functools
import logging
from collections.abc import Iterator, Mapping
from typing import List

import numpy as np
from PySide6 import QtCore, QtGui, QtWidgets
from PySide6.QtWidgets import QHeaderView

from domain.constants import DataTableColumns
from domain.models import InitialDataItem
from domain.sample_content import SIZE_COLUMNS, SampleContent, sample_content
from domain.utils import calculate_area_from_diameter, calculate_diameter_from_area
from ui.ui_scale import scaled_widget_font
from ui.widgets.delegates import RoundedDelegate
from ui.widgets.tables.item import TableWidgetItem
from ui.widgets.tables.mixins import TableMixin
from ui.widgets.tables.undo import InputChange, UndoHistory

logger = logging.getLogger(__name__)


class Header(QHeaderView):
    def __init__(self, parent) -> None:
        super(Header, self).__init__(QtCore.Qt.Orientation.Horizontal, parent)
        self.checkbox = QtWidgets.QCheckBox(self)
        self.checkbox.stateChanged.connect(self.on_state_changed)

    def on_state_changed(self, state):
        with self.parent().user_action():
            for row in range(self.parent().rowCount()):
                cb = self.parent().get_row_checkbox(row)
                if cb is not None:
                    cb.setChecked(bool(state))

    def paintEvent(self, event: QtGui.QPaintEvent) -> None:  # noqa: N802 - Qt override
        # paintSection below is not called for a column scrolled out of sight, so the
        # checkbox would stay over the neighbouring column. It is moved away, not hidden:
        # hiding takes its focus to the table, which then scrolls back to the current cell.
        select = DataTableColumns.SELECT.index
        left = self.sectionViewportPosition(select)
        if left + self.sectionSize(select) <= 0 or left >= self.viewport().width():
            self.checkbox.move(-self.checkbox.width(), 0)
        super().paintEvent(event)

    def paintSection(self, painter, rect, logicalIndex):
        painter.save()
        super().paintSection(painter, rect, logicalIndex)
        painter.restore()
        if logicalIndex == DataTableColumns.SELECT.index:
            self.checkbox.setGeometry(rect)


class DataTable(TableMixin, QtWidgets.QTableWidget):
    # The user edited the data, also with undo; not emitted by loading, calculating or
    # clearing for a new file.
    content_changed = QtCore.Signal()

    FIXED_VISUAL_COLUMN_ORDER = (
        DataTableColumns.NUMBER,
        DataTableColumns.NAME,
        DataTableColumns.SELECT,
        DataTableColumns.DIAMETER,
        DataTableColumns.SAMPLE_AREA,
        DataTableColumns.RESISTANCE,
        DataTableColumns.RNS,
        DataTableColumns.RNS_ERROR,
        DataTableColumns.DRIFT,
        DataTableColumns.SQUARE,
        DataTableColumns.RN_SQRT,
    )
    # Interactive columns with a fixed width at the normal text size; the interface scale widens them (#19).
    FIXED_COLUMN_WIDTHS = (
        (DataTableColumns.NAME, 160),
        (DataTableColumns.RESISTANCE, 160),
        (DataTableColumns.RNS, 100),
        (DataTableColumns.RN_SQRT, 100),
    )
    # Only one of the two is shown, so they share a width: switching the input mode does
    # not change it (#20).
    SIZE_COLUMNS = (DataTableColumns.DIAMETER, DataTableColumns.SAMPLE_AREA)
    HEADER_PADDING = 24
    MAX_COLUMN_WIDTH = 2000

    TEXT_INPUT_COLUMNS = frozenset(
        column.index
        for column in (
            DataTableColumns.NUMBER,
            DataTableColumns.NAME,
            DataTableColumns.DIAMETER,
            DataTableColumns.SAMPLE_AREA,
            DataTableColumns.RESISTANCE,
        )
    )
    ROWS_ADDED_BY_ENTER = 10

    def __init__(self, rows) -> None:
        super(DataTable, self).__init__(rows, len(DataTableColumns.get_all_names()))
        self._initial_rows = rows
        self.sample_size_input_mode = "diameter"
        # What the input cells hold, by (row, column): Qt does not tell the old value of
        # a changed item.
        self._inputs: dict[tuple[int, int], str | bool] = {}
        self._history = UndoHistory()
        self._action: list[InputChange] | None = None
        self._silent = 0
        self._auto_check = True
        # Widths chosen by the user, at the normal text size.
        self._user_widths: dict[DataTableColumns, float] = {}
        self._fitting_columns = False
        self.header = Header(self)
        self.setHorizontalHeader(self.header)
        # Header bold font and bottom black border
        try:
            f = self.horizontalHeader().font()
            f.setBold(True)
            self.horizontalHeader().setFont(f)
        except Exception:
            pass
        self.horizontalHeader().setDefaultAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.setHorizontalHeaderLabels(DataTableColumns.get_all_names())
        self._fit_columns_to_text()

        self.header.setSectionResizeMode(DataTableColumns.NUMBER.index, QHeaderView.ResizeMode.ResizeToContents)
        self.header.setSectionResizeMode(DataTableColumns.SELECT.index, QHeaderView.ResizeMode.ResizeToContents)
        self.header.setSectionResizeMode(DataTableColumns.DRIFT.index, QHeaderView.ResizeMode.ResizeToContents)
        self.header.sectionResized.connect(self._on_column_resized)

        self.verticalHeader().setVisible(False)
        self.setShowGrid(True)
        self.setGridStyle(QtCore.Qt.PenStyle.SolidLine)
        # Center default alignment (items set to center in TableWidgetItem already)
        self.setStyleSheet("QTableWidget { gridline-color: palette(mid); } QTableWidget::item { text-align: center; }")

        self.itemChanged.connect(self.on_item_changed)

        self.set_read_only_columns(
            [
                DataTableColumns.RNS.index,
                DataTableColumns.RN_SQRT.index,
                DataTableColumns.DRIFT.index,
                DataTableColumns.SQUARE.index,
            ]
        )

        self.setItemDelegateForColumn(DataTableColumns.DRIFT.index, RoundedDelegate(rounded=3, parent=self))
        self.setItemDelegateForColumn(DataTableColumns.RNS.index, RoundedDelegate(rounded=1, parent=self))
        self.setItemDelegateForColumn(DataTableColumns.DIAMETER.index, RoundedDelegate(rounded=2, parent=self))
        self.setItemDelegateForColumn(DataTableColumns.SQUARE.index, RoundedDelegate(rounded=2, parent=self))
        self.setItemDelegateForColumn(DataTableColumns.RN_SQRT.index, RoundedDelegate(rounded=2, parent=self))
        self.setItemDelegateForColumn(DataTableColumns.SAMPLE_AREA.index, RoundedDelegate(rounded=2, parent=self))

        self.setColumnHidden(DataTableColumns.DRIFT.index, True)
        self.setColumnHidden(DataTableColumns.RNS_ERROR.index, True)
        self.setColumnHidden(DataTableColumns.RN_SQRT.index, True)
        self.apply_fixed_visual_column_order()
        self.set_sample_size_input_mode("diameter")
        self.reset()

    # ----- Editing and undo -----
    @contextlib.contextmanager
    def user_action(self, auto_check: bool = True) -> Iterator[None]:
        """Everything the user changes inside is undone by one Ctrl+Z.

        With auto_check, filling or erasing a measurement updates its check mark.
        """
        outermost = self._action is None
        if outermost:
            self._action = []
        previous_auto_check = self._auto_check
        self._auto_check = previous_auto_check and auto_check
        try:
            yield
        finally:
            self._auto_check = previous_auto_check
            if outermost:
                changes, self._action = self._action, None
                if changes:
                    self._history.push(changes)
                    self.content_changed.emit()

    @contextlib.contextmanager
    def silently(self) -> Iterator[None]:
        """Changes made by the program: nothing to undo, no automatic check marks, no
        `content_changed`.
        """
        self._silent += 1
        try:
            yield
        finally:
            self._silent -= 1

    def undo(self) -> bool:
        """Take back the user's last action; the calculated columns are left for the
        next calculation.
        """
        self.end_editing()
        changes = self._history.pop()
        if changes is None:
            return False
        with self.silently():
            for change in reversed(changes):
                if change.column == DataTableColumns.SELECT.index:
                    self._ensure_checkbox(change.row, checked=change.old)
                else:
                    self._set_text(change.row, change.column, change.old)
        first = changes[0]
        if not self.isColumnHidden(first.column):
            self.setCurrentCell(first.row, first.column)
        self.content_changed.emit()
        return True

    def clear_undo_history(self) -> None:
        self._history.clear()

    def end_editing(self):
        """Commit and close the open cell editor, if any."""
        if self.state() != QtWidgets.QAbstractItemView.State.EditingState:
            return
        direct = QtCore.Qt.FindChildOption.FindDirectChildrenOnly
        for editor in self.viewport().findChildren(QtWidgets.QLineEdit, options=direct):
            if not editor.isHidden():  # a closed editor is hidden until Qt deletes it
                self.commitData(editor)
                self.closeEditor(
                    editor,
                    QtWidgets.QAbstractItemDelegate.EndEditHint.NoHint,
                )

    def on_item_changed(self, item):
        column = item.column()
        if column not in self.TEXT_INPUT_COLUMNS:
            return
        row = item.row()
        with self.user_action():
            self._record(row, column, item.text())
            labels = (DataTableColumns.NUMBER.index, DataTableColumns.NAME.index)
            is_measurement = column not in labels
            if is_measurement and self._auto_check and not self._silent:
                self._ensure_checkbox(row, checked=bool(item.text()))

    def _on_row_checked(self, row: int, checked: bool) -> None:
        with self.user_action():
            self._record(row, DataTableColumns.SELECT.index, checked)

    def _record(self, row: int, column: int, value: str | bool) -> None:
        old = self._input(row, column)
        if value == old:
            return
        self._inputs[row, column] = value
        if not self._silent:
            self._action.append(InputChange(row, column, old, value))

    def _input(self, row: int, column: int) -> str | bool:
        return self._inputs.get(
            (row, column),
            False if column == DataTableColumns.SELECT.index else "",
        )

    def _set_text(self, row: int, column: int, text: str) -> None:
        item = self.item(row, column)
        if item is None:
            self.setItem(row, column, TableWidgetItem(text))
        else:
            item.setText(text)

    # ----- Content -----
    def content_snapshot(self) -> tuple[SampleContent, ...]:
        """The filled rows as entered, to compare with a recorded cell
        (`domain.sample_content`).
        """
        size = SIZE_COLUMNS[self.sample_size_input_mode].index
        contents = (
            sample_content(
                row=row,
                name=self._input(row, DataTableColumns.NAME.index),
                selected=self._input(row, DataTableColumns.SELECT.index),
                size=self._input(row, size),
                resistance=self._input(row, DataTableColumns.RESISTANCE.index),
            )
            for row in range(self.rowCount())
        )
        return tuple(content for content in contents if content is not None)

    def has_content(self) -> bool:
        """Any name, size or Rn entered."""
        columns = self.TEXT_INPUT_COLUMNS - {DataTableColumns.NUMBER.index}
        inputs = self._inputs.items()
        return any(col in columns and str(v).strip() for (_, col), v in inputs)

    # ----- Rows -----
    def append_rows(self, count: int) -> None:
        """Add empty numbered rows at the end, checked like the header."""
        with self.silently():
            self._resize_rows(
                self.rowCount() + count,
                checked=self.header.checkbox.isChecked(),
            )

    def ensure_row_count(self, count: int) -> None:
        if count > self.rowCount():
            self.append_rows(count - self.rowCount())

    def reset(self) -> None:
        """The table of a new document: the initial number of empty rows, all of them
        checked.
        """
        self.end_editing()
        with self.silently():
            self._resize_rows(self._initial_rows, checked=True)
            self._clear_rows(checked=True)
            self._check_header()
        self.set_sample_size_input_mode(self.sample_size_input_mode)
        self.clear_undo_history()

    def _resize_rows(self, count: int, checked: bool) -> None:
        first_new = self.rowCount()
        self.setRowCount(count)
        inputs = self._inputs.items()
        self._inputs = {cell: value for cell, value in inputs if cell[0] < count}
        for row in range(first_new, count):
            self._clear_row(row, checked)

    def _clear_rows(self, checked: bool) -> None:
        for row in range(self.rowCount()):
            self._clear_row(row, checked)

    def _clear_row(self, row: int, checked: bool) -> None:
        for column in DataTableColumns:
            if column is DataTableColumns.SELECT:
                self._ensure_checkbox(row, checked=checked)
            else:
                text = str(row + 1) if column is DataTableColumns.NUMBER else ""
                self.setItem(row, column.index, TableWidgetItem(text))

    def _check_header(self) -> None:
        """Check the header's box without touching the rows."""
        blocker = QtCore.QSignalBlocker(self.header.checkbox)
        self.header.checkbox.setChecked(True)
        del blocker

    def _ensure_checkbox(self, row: int, checked: bool | None = None) -> QtWidgets.QCheckBox | None:
        if not (0 <= row < self.rowCount()):
            return None
        w = self.cellWidget(row, DataTableColumns.SELECT.index)
        cb = None
        if isinstance(w, QtWidgets.QCheckBox):
            cb = w
        elif isinstance(w, QtWidgets.QWidget):
            cbs = w.findChildren(QtWidgets.QCheckBox)
            cb = cbs[0] if cbs else None

        if cb is None:
            cb = QtWidgets.QCheckBox()
            container = QtWidgets.QWidget()
            lay = QtWidgets.QHBoxLayout(container)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            lay.addWidget(cb)
            self.setCellWidget(row, DataTableColumns.SELECT.index, container)
            cb.toggled.connect(functools.partial(self._on_row_checked, row))
            self._inputs[row, DataTableColumns.SELECT.index] = False

        if self.item(row, DataTableColumns.SELECT.index) is None:
            # Keep an item so the cell stays selectable
            self.setItem(row, DataTableColumns.SELECT.index, QtWidgets.QTableWidgetItem(""))

        if checked is not None and cb is not None:
            cb.setChecked(checked)
        return cb

    def get_row_checkbox(self, row: int) -> QtWidgets.QCheckBox | None:
        return self._ensure_checkbox(row)

    def uncheck_rows_with_empty_rn(self):
        """Uncheck selection for rows where Rn (Ω) is empty."""
        self.end_editing()
        with self.silently():
            for row in range(self.rowCount()):
                if not self._input(row, DataTableColumns.RESISTANCE.index).strip():
                    self._ensure_checkbox(row, checked=False)

    def _move_to_next_row(self) -> None:
        row = self.currentRow()
        col = self.currentColumn()
        if row == self.rowCount() - 1:
            self.append_rows(self.ROWS_ADDED_BY_ENTER)
        self.setCurrentCell(row + 1, col)

    def keyPressEvent(self, event):
        if event.key() in (QtCore.Qt.Key.Key_Enter, QtCore.Qt.Key.Key_Return):
            # Qt queues commitData when Return is pressed in an editor.
            # Moving first destroys that editor before the queued commit.
            if self.state() == QtWidgets.QAbstractItemView.State.EditingState:
                QtCore.QTimer.singleShot(0, self._move_to_next_row)
            else:
                self._move_to_next_row()
        elif event.key() in (QtCore.Qt.Key.Key_Delete, QtCore.Qt.Key.Key_Backspace):
            self.end_editing()
            selected_items = self.selectedItems()
            protected_rows = {}
            for idx in self.selectedIndexes():
                if idx.column() == DataTableColumns.SELECT.index:
                    cb = self.get_row_checkbox(idx.row())
                    protected_rows[idx.row()] = bool(cb.isChecked()) if cb else False
            with self.user_action():
                for item in selected_items:
                    if item.column() not in [
                        DataTableColumns.SELECT.index,
                        DataTableColumns.RNS.index,
                        DataTableColumns.RN_SQRT.index,
                        DataTableColumns.DRIFT.index,
                        DataTableColumns.SQUARE.index,
                    ]:
                        self.setItem(item.row(), item.column(), TableWidgetItem(""))
                for row, checked in protected_rows.items():
                    self._ensure_checkbox(row, checked=checked)
            event.accept()
            return
        elif event.matches(QtGui.QKeySequence.StandardKey.Paste):
            self.paste_data()
        elif event.matches(QtGui.QKeySequence.StandardKey.Copy):
            self.copy_data()
        else:
            super(DataTable, self).keyPressEvent(event)

    def copy_data(self):
        clipboard = QtWidgets.QApplication.clipboard()
        ranges = self.selectedRanges()
        if not ranges:
            return
        r = ranges[0]
        rows_out = []
        for i in range(r.topRow(), r.bottomRow() + 1):
            row_vals = []
            for j in range(r.leftColumn(), r.rightColumn() + 1):
                item = self.item(i, j)
                text = item.text() if item else ""
                col_def = DataTableColumns.get_by_index(j)
                if col_def and col_def.dtype is float and text:
                    # For numeric columns: use decimal comma without quoting
                    text = text.replace(".", ",")
                else:
                    # Escape only for non-numeric cells if needed
                    if text and any(ch in text for ch in ["\t", "\n", '"']):
                        text = '"' + text.replace('"', '""') + '"'
                row_vals.append(text)
            rows_out.append("\t".join(row_vals))
        clipboard.setText("\n".join(rows_out))

    def paste_data(self):
        self.end_editing()
        clipboard = QtWidgets.QApplication.clipboard()
        data = clipboard.text().replace("\r\n", "\n").replace("\r", "\n")
        rows = data.split("\n")
        # Drop trailing empty line to prevent clearing the next row
        if rows and rows[-1].strip() == "":
            rows = rows[:-1]
        start_row = self.currentRow()
        start_col = self.currentColumn()
        if start_col not in [
            DataTableColumns.DIAMETER.index,
            DataTableColumns.SAMPLE_AREA.index,
            DataTableColumns.RESISTANCE.index,
            DataTableColumns.NUMBER.index,
            DataTableColumns.NAME.index,
        ]:
            return
        self.ensure_row_count(start_row + len(rows))
        with self.user_action():
            for i, row in enumerate(rows):
                if not row.strip():
                    continue
                values = row.split("\t")
                for j, value in enumerate(values):
                    # Check marks and calculated columns are not input; a wide selection
                    # may also run off the table.
                    if start_col + j not in self.TEXT_INPUT_COLUMNS:
                        continue
                    if start_col in [
                        DataTableColumns.DIAMETER.index,
                        DataTableColumns.SAMPLE_AREA.index,
                        DataTableColumns.RESISTANCE.index,
                    ]:
                        value = value.replace(",", ".")
                    self.setItem(start_row + i, start_col + j, TableWidgetItem(value))

    def get_column_values(self, column: DataTableColumns):
        values = []
        for row in range(self.rowCount()):
            cb = self.get_row_checkbox(row)
            if not (cb and cb.isChecked()):
                continue
            value = self.item(row, column.index)
            try:
                values.append(column.parse(value.text()))
            except (ValueError, AttributeError):
                values.append("")
        return values

    def get_column_value(self, row: int, column: DataTableColumns):
        cb = self.get_row_checkbox(row)
        if not (cb and cb.isChecked()):
            return None
        return super().get_column_value(row, column)

    def clear_all(self):
        self.end_editing()
        with self.user_action():
            self._clear_rows(checked=False)
            self.set_sample_size_input_mode(self.sample_size_input_mode)
            self.header.checkbox.setChecked(True)

    def clear_rn(self):
        """Erase Rn and what was calculated from it; the check marks stay for the next
        measurement.
        """
        self.end_editing()
        with self.user_action(auto_check=False):
            for row in range(self.rowCount()):
                for column in (
                    DataTableColumns.RNS,
                    DataTableColumns.DRIFT,
                    DataTableColumns.RESISTANCE,
                    DataTableColumns.RN_SQRT,
                    DataTableColumns.SQUARE,
                ):
                    self.setItem(row, column.index, TableWidgetItem(""))

    # ----- Columns -----
    def column_widths(self) -> dict[str, float]:
        """Widths set by the user, at the normal text size; the interface scale does not
        affect them.
        """
        widths = self._user_widths.items()
        return {col._name_: round(width, 2) for col, width in widths}

    def restore_column_widths(self, widths: Mapping[str, object]) -> None:
        """Apply `column_widths()` of an earlier run; unknown columns and unusable
        numbers keep the default.
        """
        self._user_widths = {}
        for column in self._resizable_columns():
            try:
                width = float(widths[column._name_])
            except (KeyError, TypeError, ValueError):
                continue
            if self.header.minimumSectionSize() <= width <= self.MAX_COLUMN_WIDTH:
                self._user_widths[column] = width
        self._fit_columns_to_text()

    def _resizable_columns(self) -> tuple[DataTableColumns, ...]:
        fixed = tuple(column for column, _ in self.FIXED_COLUMN_WIDTHS)
        return (*fixed, self.SIZE_COLUMNS[0], DataTableColumns.SQUARE)

    def _default_column_widths(self) -> dict[DataTableColumns, float]:
        font = scaled_widget_font(self.header, 1.0)
        font.setBold(True)
        metrics = QtGui.QFontMetrics(font)
        size_width = max(metrics.horizontalAdvance(c.name) for c in self.SIZE_COLUMNS)
        square_width = metrics.horizontalAdvance(DataTableColumns.SQUARE.name)
        return {
            **dict(self.FIXED_COLUMN_WIDTHS),
            self.SIZE_COLUMNS[0]: size_width + self.HEADER_PADDING,
            DataTableColumns.SQUARE: square_width + self.HEADER_PADDING,
        }

    def _fit_columns_to_text(self) -> None:
        self._fitting_columns = True
        try:
            widths = self._default_column_widths() | self._user_widths
            for column, width in widths.items():
                sizes = self.SIZE_COLUMNS
                for shown in sizes if column is sizes[0] else (column,):
                    self.setColumnWidth(shown.index, round(width * self._text_scale))
        finally:
            self._fitting_columns = False

    def _on_column_resized(
        self,
        logical_index: int,
        old_size: int,
        new_size: int,
    ) -> None:
        # A zero size is a column being hidden or shown, not resized.
        if self._fitting_columns or not old_size or not new_size:
            return
        column = DataTableColumns.get_by_index(logical_index)
        if column in self.SIZE_COLUMNS:
            column = self.SIZE_COLUMNS[0]
        if column not in self._resizable_columns():
            return
        self._user_widths[column] = new_size / self._text_scale
        if column is self.SIZE_COLUMNS[0]:
            self._fit_columns_to_text()

    def set_sample_size_input_mode(self, mode: str):
        if mode not in ("diameter", "area"):
            mode = "diameter"
        self.sample_size_input_mode = mode
        self.apply_fixed_visual_column_order()
        self.setColumnHidden(DataTableColumns.DIAMETER.index, mode != "diameter")
        self.setColumnHidden(DataTableColumns.SAMPLE_AREA.index, mode != "area")

    def apply_fixed_visual_column_order(self):
        header = self.horizontalHeader()
        for visual_index, column in enumerate(self.FIXED_VISUAL_COLUMN_ORDER):
            current_visual_index = header.visualIndex(column.index)
            if current_visual_index != visual_index:
                header.moveSection(current_visual_index, visual_index)

    def sync_sample_size_columns(self):
        """Fill the size column that is not shown from the one the user types in."""
        self.end_editing()
        is_area = self.sample_size_input_mode == "area"
        source, target = reversed(self.SIZE_COLUMNS) if is_area else self.SIZE_COLUMNS
        convert = calculate_area_from_diameter
        if is_area:
            convert = calculate_diameter_from_area
        with self.silently():
            for row in range(self.rowCount()):
                text = self._input(row, source.index).strip()
                if not text:
                    continue
                try:
                    size = float(text.replace(",", "."))
                    if size <= 0:
                        continue
                    converted = float(convert(size))
                    if np.isfinite(converted):
                        self._set_text(row, target.index, str(converted))
                except Exception:
                    continue

    def clear_calculations(self):
        self.end_editing()
        for row in range(self.rowCount()):
            self.setItem(row, DataTableColumns.RNS.index, TableWidgetItem(""))
            self.setItem(row, DataTableColumns.DRIFT.index, TableWidgetItem(""))
            self.setItem(row, DataTableColumns.RN_SQRT.index, TableWidgetItem(""))
            self.setItem(row, DataTableColumns.SQUARE.index, TableWidgetItem(""))

    def dump_data(self):
        data = []
        for row in range(self.rowCount()):
            for col in range(self.columnCount()):
                if col == DataTableColumns.SELECT.index:
                    cb = self.get_row_checkbox(row)
                    value = "True" if (cb and cb.isChecked()) else ""
                else:
                    item = self.item(row, col)
                    if not item:
                        value = ""
                        logger.debug(f"DataTable item row={row} col={col} is None")
                    else:
                        text = item.text() if item.text() else ""
                        if text in ("None", "none"):
                            value = ""
                        else:
                            value = self._dump_value(DataTableColumns.get_by_index(col), text)
                data.append(InitialDataItem(value=value, row=row, col=col))
        return data

    @staticmethod
    def _dump_value(column: DataTableColumns, text: str) -> object:
        """Typed cell value; unreadable text is kept as typed so recording a cell never fails on it."""
        if not text:
            return ""
        try:
            return column.parse(text)
        except ValueError:
            return text

    def load_data(self, data: List[InitialDataItem]):
        """Show the samples of a recorded cell or a template, with as many rows as they
        take.
        """
        self.end_editing()
        rows = max((item["row"] + 1 for item in data), default=0)
        with self.silently():
            self._resize_rows(max(rows, self._initial_rows), checked=False)
            self._clear_rows(checked=False)
            self._check_header()
            for item in data:
                if item["col"] == DataTableColumns.SELECT.index:
                    self._ensure_checkbox(item["row"], checked=item["value"] == "True")
                else:
                    v = item["value"]
                    text = "" if v in (None, "None", "") else f"{v}"
                    self.setItem(item["row"], item["col"], TableWidgetItem(text))
            if not any(
                self._input(
                    row,
                    DataTableColumns.SELECT.index,
                )
                for row in range(self.rowCount())
            ):
                for row in range(self.rowCount()):
                    self._ensure_checkbox(row, checked=True)
        self.clear_undo_history()
