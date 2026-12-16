"""The shortcuts of the main window (GitHub #20) and the window that lists them.

One table for both: the main window binds ``shortcut(...).sequences()`` to its actions,
«Справка → Сочетания клавиш» shows every row.  ``Ctrl`` is Qt's name for the main
modifier: ⌘ on macOS, Ctrl elsewhere.
"""

from __future__ import annotations

import sys
from dataclasses import dataclass
from enum import StrEnum

from PySide6 import QtGui, QtWidgets


class ShortcutId(StrEnum):
    NEW = "new"
    OPEN = "open"
    SAVE = "save"
    SAVE_AS = "save_as"
    CALCULATE = "calculate"
    REWRITE_CELL = "rewrite_cell"
    NEXT_CELL = "next_cell"
    RESTORE_PLOT = "restore_plot"
    UNDO = "undo"
    SCALE_LARGER = "scale_larger"
    SCALE_SMALLER = "scale_smaller"
    SCALE_NORMAL = "scale_normal"


@dataclass(frozen=True)
class Shortcut:
    """An action's keys; the first sequence is the one shown to the user."""

    id: ShortcutId
    text: str
    keys: tuple[str, ...]
    mac_keys: tuple[str, ...] = ()

    def sequences(self) -> list[QtGui.QKeySequence]:
        """Everything to bind on this platform, for ``QAction.setShortcuts``."""
        keys = (sys.platform == "darwin" and self.mac_keys) or self.keys
        return [QtGui.QKeySequence(key) for key in keys]

    def label(self) -> str:
        """The keys as the platform writes them: «Ctrl+Shift+S», «⇧⌘S»."""
        native = QtGui.QKeySequence.SequenceFormat.NativeText
        return self.sequences()[0].toString(native)


# Qt tells the main Enter (Return) from the keypad's (Enter), so both are bound. macOS
# marks them ↵ and ⌤, and its keyboards usually have only the first.
# Cmd+Tab switches applications on macOS; Qt calls the physical Control key Meta there.
# The scale keys belong to ui/scale_menu.py, which binds them itself.
SHORTCUTS: tuple[Shortcut, ...] = (
    Shortcut(ShortcutId.NEW, "Создать", ("Ctrl+N",)),
    Shortcut(ShortcutId.OPEN, "Открыть", ("Ctrl+O",)),
    Shortcut(ShortcutId.SAVE, "Сохранить", ("Ctrl+S",)),
    Shortcut(ShortcutId.SAVE_AS, "Сохранить как", ("Ctrl+Shift+S",)),
    Shortcut(
        ShortcutId.CALCULATE,
        "Рассчитать",
        keys=("Ctrl+Enter", "Ctrl+Return"),
        mac_keys=("Ctrl+Return", "Ctrl+Enter"),
    ),
    Shortcut(
        ShortcutId.REWRITE_CELL,
        "Перезаписать ячейку",
        keys=("Ctrl+Alt+Enter", "Ctrl+Alt+Return"),
        mac_keys=("Ctrl+Alt+Return", "Ctrl+Alt+Enter"),
    ),
    Shortcut(
        ShortcutId.NEXT_CELL,
        "Показать следующую записанную ячейку",
        keys=("Ctrl+Tab",),
        mac_keys=("Meta+Tab",),
    ),
    Shortcut(ShortcutId.RESTORE_PLOT, "Восстановить масштаб графика", ("Ctrl+R",)),
    Shortcut(ShortcutId.UNDO, "Отменить последнюю правку таблицы данных", ("Ctrl+Z",)),
    Shortcut(ShortcutId.SCALE_LARGER, "Интерфейс крупнее", ("Ctrl+=", "Ctrl++")),
    Shortcut(ShortcutId.SCALE_SMALLER, "Интерфейс мельче", ("Ctrl+-",)),
    Shortcut(ShortcutId.SCALE_NORMAL, "Обычный размер интерфейса", ("Ctrl+0",)),
)


def shortcut(shortcut_id: ShortcutId) -> Shortcut:
    return next(entry for entry in SHORTCUTS if entry.id is shortcut_id)


class ShortcutsDialog(QtWidgets.QDialog):
    """«Сочетания клавиш»: the keys and what they do."""

    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Сочетания клавиш")
        self.table = self._create_table()
        buttons = QtWidgets.QDialogButtonBox(
            QtWidgets.QDialogButtonBox.StandardButton.Close,
        )
        buttons.rejected.connect(self.reject)
        layout = QtWidgets.QVBoxLayout(self)
        layout.addWidget(self.table)
        layout.addWidget(buttons)

    def _create_table(self) -> QtWidgets.QTableWidget:
        table = QtWidgets.QTableWidget(len(SHORTCUTS), 2, self)
        table.setHorizontalHeaderLabels(["Сочетание", "Действие"])
        table.verticalHeader().hide()
        table.setEditTriggers(table.EditTrigger.NoEditTriggers)
        table.setSelectionMode(table.SelectionMode.NoSelection)
        for row, entry in enumerate(SHORTCUTS):
            table.setItem(row, 0, QtWidgets.QTableWidgetItem(entry.label()))
            table.setItem(row, 1, QtWidgets.QTableWidgetItem(entry.text))
        # The window opens at the size of the whole table, at any interface scale.
        table.setSizeAdjustPolicy(table.SizeAdjustPolicy.AdjustToContents)
        table.resizeColumnsToContents()
        table.resizeRowsToContents()
        table.horizontalHeader().setStretchLastSection(True)
        return table
