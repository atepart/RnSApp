from PySide6.QtCore import QSignalBlocker, Qt
from PySide6.QtWidgets import QStyle

from domain.constants import TableColumns
from ui.theme import APPEARANCES, TableColors, Theme
from ui.ui_scale import scaled_widget_font
from ui.widgets.delegates import ReadOnlyDelegate

_ERROR_ROLE = Qt.ItemDataRole.UserRole + 1


class TableMixin:
    _table_colors = APPEARANCES[Theme.DEFAULT].table
    # Text scale the column widths were last fitted to (interface scale, #19).
    _text_scale = 1.0

    def set_text_scale(self, factor: float) -> None:
        """Cells, the bold header and the row height at *factor* × their platform size (#19)."""
        font = scaled_widget_font(self, factor)
        self.setFont(font)
        # Cell editors are children of the viewport, which has a font of its own after the scale's refresh.
        self.viewport().setFont(font)
        header = self.horizontalHeader()
        header_font = scaled_widget_font(header, factor)
        header_font.setBold(True)
        header.setFont(header_font)
        # The header paints its sections on its viewport, which keeps an explicit font after the refresh.
        header.viewport().setFont(header_font)
        rows = self.verticalHeader()
        rows.setFont(scaled_widget_font(rows, factor))
        # Qt's own default row height, from the scaled font: the style's height or the text with its margins.
        style_height = rows.style().pixelMetric(QStyle.PixelMetric.PM_HeaderDefaultSectionSizeVertical, None, rows)
        rows.setDefaultSectionSize(max(style_height, rows.minimumSectionSize()))
        if factor != self._text_scale:
            self._text_scale = factor
            self._fit_columns_to_text()

    def _fit_columns_to_text(self) -> None:
        """Column widths for a new text scale; tables with widths of their own override it."""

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
            return column.parse(self.item(row, column.index).text())
        except (ValueError, AttributeError):
            return None

    def get_column_values(self, column: TableColumns):
        values = []
        for row in range(self.rowCount()):
            value = self.item(row, column.index)
            try:
                values.append(column.parse(value.text()))
            except (ValueError, AttributeError):
                values.append("")
        return values

    def set_read_only_columns(self, columns):
        for col in columns:
            self.setItemDelegateForColumn(col, ReadOnlyDelegate(self))
