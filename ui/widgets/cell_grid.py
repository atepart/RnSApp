from collections.abc import Callable

from PySide6 import QtWidgets

from domain.cell_layout import CELLS_PER_ROW, INITIAL_CELL_ROWS, cell_position, rows_for_cells
from ui.widgets.cell import CellWidget

CellFactory = Callable[[QtWidgets.QWidget, int], CellWidget]


class CellGrid(QtWidgets.QWidget):
    """The «Запись» cells, COLUMNS per row, with the «Добавить ячейки» button right after the last cell.

    Cells are numbered from 1 and are only ever added, a whole row at a time.
    `cell_factory(parent, number)` builds each cell, so the grid knows nothing about the application.
    """

    COLUMNS = CELLS_PER_ROW
    INITIAL_ROWS = INITIAL_CELL_ROWS
    ADD_BUTTON_TEXT = "Добавить ячейки"

    def __init__(self, cell_factory: CellFactory, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self._cell_factory = cell_factory
        self._cells: list[CellWidget] = []
        self._active_color: str | None = None
        self._layout = QtWidgets.QGridLayout(self)
        self._layout.setContentsMargins(0, 0, 0, 0)
        self.add_button = QtWidgets.QPushButton(self.ADD_BUTTON_TEXT, self)
        self.add_button.setToolTip(f"Добавить ряд из {self.COLUMNS} ячеек")
        self.add_button.clicked.connect(self.add_row)
        self._add_rows(self.INITIAL_ROWS)

    @property
    def cells(self) -> tuple[CellWidget, ...]:
        """All cells in number order: cells[n - 1] is cell №n."""
        return tuple(self._cells)

    def row_count(self) -> int:
        return rows_for_cells(len(self._cells), self.COLUMNS)

    def add_row(self) -> None:
        self._add_rows(1)

    def ensure_count(self, count: int) -> None:
        """Add whole rows until cell №`count` exists; existing cells are kept."""
        self._add_rows(rows_for_cells(count, self.COLUMNS) - self.row_count())

    def apply_theme(self, active_color: str) -> None:
        """Theme every cell, including the ones added later."""
        self._active_color = active_color
        for cell in self._cells:
            cell.apply_theme(active_color)

    def _add_rows(self, rows: int) -> None:
        if rows <= 0:
            return
        first = len(self._cells) + 1
        for number in range(first, first + rows * self.COLUMNS):
            self._add_cell(number)
        self._place_add_button()

    def _add_cell(self, number: int) -> None:
        cell = self._cell_factory(self, number)
        if self._active_color is not None:
            cell.apply_theme(self._active_color)
        self._layout.addWidget(cell, *cell_position(number, self.COLUMNS))
        self._cells.append(cell)

    def _place_add_button(self) -> None:
        self._layout.removeWidget(self.add_button)
        self._layout.addWidget(self.add_button, *cell_position(len(self._cells) + 1, self.COLUMNS))
