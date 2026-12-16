"""«Импорт из файла» (GitHub #20): choose one of an XLSX file's recorded cells."""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Mapping, Sequence
from typing import Any

from PySide6 import QtCore, QtWidgets

from domain.cell_layout import cell_position
from domain.constants import DataTableColumns

CellData = Mapping[str, Any]
NO_VALUE = "--"


def _rounded(value: object, digits: int) -> str:
    try:
        return str(round(float(value), digits))
    except (TypeError, ValueError):
        return NO_VALUE


def _rns_error_percent(rns: object, rns_error: object) -> str:
    try:
        return f"{abs(float(rns_error)) / abs(float(rns)) * 100:.2f}"
    except (TypeError, ValueError, ZeroDivisionError):
        return NO_VALUE


def used_samples(item: CellData) -> int:
    """Checked samples with a size and a resistance: those the fit is made of.

    The lists of old files also hold the samples without a check mark, hence the table.
    """
    rows: defaultdict[int, dict[int, object]] = defaultdict(dict)
    for value in item.get("initial_data") or ():
        rows[value.row][value.col] = value.value
    return sum(
        str(row.get(DataTableColumns.SELECT.index)) == "True"
        and row.get(DataTableColumns.DIAMETER.index) not in (None, "")
        and row.get(DataTableColumns.RN_SQRT.index) not in (None, "")
        for row in rows.values()
    )


class CellCard(QtWidgets.QGroupBox):
    """One cell of the file, with the texts of a recorded cell of «Запись»."""

    chosen = QtCore.Signal()

    def __init__(self, item: CellData, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        rns, rns_error = item.get("rns"), item.get("rns_error")
        error = _rns_error_percent(rns, rns_error)
        self.number = self._label(f"№{item.get('cell')}")
        self.name = self._label(str(item.get("name") or ""))
        self.name.setWordWrap(True)
        self.drift = self._label(f"Уход: {_rounded(item.get('drift'), 3)}")
        self.rns = self._label(f"RnS: {_rounded(rns, 1)}")
        self.rns_error = self._label(f"Ошибка RnS: {error}%")
        self.samples = self._label(f"Образцов: {used_samples(item)}")
        self.samples.setToolTip("Образцы с галочкой, по которым сделан расчёт")
        self.choose_button = QtWidgets.QPushButton("Выбрать", self)
        self.choose_button.setAutoDefault(False)
        self.choose_button.clicked.connect(self.chosen)

        layout = QtWidgets.QVBoxLayout(self)
        for row in ((self.number, self.name), (self.drift, self.rns)):
            line = QtWidgets.QHBoxLayout()
            for label in row:
                # At the top: a long name takes several lines.
                line.addWidget(label, 1, QtCore.Qt.AlignmentFlag.AlignTop)
            layout.addLayout(line)
        layout.addWidget(self.rns_error)
        layout.addWidget(self.samples)
        layout.addStretch(1)
        layout.addWidget(self.choose_button)

    def _label(self, text: str) -> QtWidgets.QLabel:
        label = QtWidgets.QLabel(text, self)
        label.setTextFormat(QtCore.Qt.TextFormat.PlainText)  # names come from the file
        return label


class CellImportDialog(QtWidgets.QDialog):
    """The file's cells in a grid like «Запись»; `selected_item` holds the chosen one.

    `items` are the dicts of ``CellDataIO.load()``; the chosen one is passed on as is.
    """

    def __init__(
        self,
        items: Sequence[CellData],
        parent: QtWidgets.QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Импорт из файла")
        self.selected_item: CellData | None = None
        self.cards: list[CellCard] = []

        grid_widget = QtWidgets.QWidget(self)
        grid = QtWidgets.QGridLayout(grid_widget)
        for position, item in enumerate(sorted(items, key=self._number), start=1):
            card = CellCard(item, grid_widget)
            card.chosen.connect(lambda chosen=item: self._choose(chosen))
            row, column = cell_position(position)
            grid.addWidget(card, row, column)
            grid.setColumnStretch(column, 1)
            self.cards.append(card)
        grid.setRowStretch(grid.rowCount(), 1)

        self.scroll_area = QtWidgets.QScrollArea(self)
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setWidget(grid_widget)
        text = "Выберите ячейку" if items else "В файле нет записанных ячеек"
        self.hint = QtWidgets.QLabel(text, self)
        buttons = QtWidgets.QDialogButtonBox(
            QtWidgets.QDialogButtonBox.StandardButton.Cancel,
        )
        buttons.rejected.connect(self.reject)

        layout = QtWidgets.QVBoxLayout(self)
        layout.addWidget(self.hint)
        layout.addWidget(self.scroll_area)
        layout.addWidget(buttons)
        self._fit_to_cards(grid_widget.sizeHint())

    @staticmethod
    def _number(item: CellData) -> int:
        return int(item.get("cell") or 0)

    def _choose(self, item: CellData) -> None:
        self.selected_item = item
        self.accept()

    def _fit_to_cards(self, cards: QtCore.QSize) -> None:
        """Show three cards side by side and as many rows as the screen allows."""
        bar = self.scroll_area.verticalScrollBar().sizeHint().width()
        frame = 2 * self.scroll_area.frameWidth()
        around = self.sizeHint() - self.scroll_area.sizeHint()
        wanted = cards + QtCore.QSize(bar + frame, frame) + around
        screen = self.screen().availableSize()
        # All of the width if needed: scrolling sideways would hide whole cards.
        limit = QtCore.QSize(screen.width(), screen.height() * 4 // 5)
        self.resize(wanted.boundedTo(limit))
