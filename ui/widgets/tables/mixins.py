from PySide6.QtCore import QSignalBlocker, Qt

from domain.constants import TableColumns
from ui.theme import APPEARANCES, TableColors, Theme
from ui.widgets.delegates import ReadOnlyDelegate

_ERROR_ROLE = Qt.ItemDataRole.UserRole + 1


class TableMixin:
    _table_colors = APPEARANCES[Theme.DEFAULT].table

    def apply_theme(self, colors: TableColors) -> None:
        self._table_colors = colors
        border = f"border-bottom: 2px solid {colors.header_border}"
        self.horizontalHeader().setStyleSheet(f"QHeaderView::section {{ {border}; }}")
        brushes = {error: colors.brushes(error=error) for error in (False, True)}
        with QSignalBlocker(self):
            for row in range(self.rowCount()):
                for col in range(self.columnCount()):
                    item = self.item(row, col)
                    if item is None:
                        continue
                    error = item.data(_ERROR_ROLE)
                    if error is not None:
                        background, text = brushes[error]
                        item.setBackground(background)
                        item.setForeground(text)

    def set_row_error(self, row: int, error: bool) -> None:
        background, text = self._table_colors.brushes(error=error)
        with QSignalBlocker(self):
            for col in range(self.columnCount()):
                item = self.item(row, col)
                if item is not None:
                    item.setData(_ERROR_ROLE, error)
                    item.setBackground(background)
                    item.setForeground(text)

    def get_column_value(self, row: int, column: TableColumns):
        try:
            return column.dtype(self.item(row, column.index).text())
        except (ValueError, AttributeError):
            return None

    def get_column_values(self, column: TableColumns):
        values = []
        for row in range(self.rowCount()):
            value = self.item(row, column.index)
            try:
                values.append(column.dtype(value.text()))
            except (ValueError, AttributeError):
                values.append("")
        return values

    def set_read_only_columns(self, columns):
        for col in columns:
            self.setItemDelegateForColumn(col, ReadOnlyDelegate(self))
