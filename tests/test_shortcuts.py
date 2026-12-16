"""The table of shortcuts and its window (GitHub #20)."""

import unittest
from unittest import mock

from PySide6 import QtGui, QtWidgets

from tests.qt_case import QtTestCase
from ui.russian import install_russian
from ui.scale_menu import ScaleMenu
from ui.shortcuts import SHORTCUTS, ShortcutId, ShortcutsDialog, shortcut
from ui.theme import Theme, apply_application_theme
from ui.ui_scale import UiScale, apply_application_font


def bound(shortcut_id: ShortcutId, platform: str) -> list[str]:
    portable = QtGui.QKeySequence.SequenceFormat.PortableText
    with mock.patch("ui.shortcuts.sys.platform", platform):
        return [key.toString(portable) for key in shortcut(shortcut_id).sequences()]


class ShortcutTableTests(QtTestCase):
    def test_every_identifier_has_one_row(self) -> None:
        assert sorted(entry.id for entry in SHORTCUTS) == sorted(ShortcutId)

    def test_no_keys_are_bound_twice(self) -> None:
        for platform in ("win32", "darwin"):
            keys = [key for entry in SHORTCUTS for key in bound(entry.id, platform)]
            assert "" not in keys
            assert len(keys) == len(set(keys)), platform

    def test_both_enter_keys_are_bound(self) -> None:
        for platform in ("win32", "darwin"):
            calculate = bound(ShortcutId.CALCULATE, platform)
            rewrite = bound(ShortcutId.REWRITE_CELL, platform)
            assert set(calculate) == {"Ctrl+Return", "Ctrl+Enter"}
            assert set(rewrite) == {"Ctrl+Alt+Return", "Ctrl+Alt+Enter"}

    def test_next_cell_leaves_cmd_tab_to_macos(self) -> None:
        assert bound(ShortcutId.NEXT_CELL, "win32") == ["Ctrl+Tab"]
        assert bound(ShortcutId.NEXT_CELL, "darwin") == ["Meta+Tab"]

    def test_scale_rows_repeat_the_scale_menu(self) -> None:
        menu = ScaleMenu(self.keep(QtWidgets.QWidget()))
        for shortcut_id, action in (
            (ShortcutId.SCALE_LARGER, menu.larger_action),
            (ShortcutId.SCALE_SMALLER, menu.smaller_action),
            (ShortcutId.SCALE_NORMAL, menu.normal_action),
        ):
            assert shortcut(shortcut_id).sequences() == action.shortcuts()


class ShortcutsDialogTests(QtTestCase):
    def test_window_lists_every_shortcut_in_two_columns(self) -> None:
        install_russian(self.app)
        dialog = self.keep(ShortcutsDialog())
        table = dialog.table
        headers = [table.horizontalHeaderItem(column).text() for column in (0, 1)]
        rows = []
        for row in range(table.rowCount()):
            rows.append((table.item(row, 0).text(), table.item(row, 1).text()))
        assert dialog.windowTitle() == "Сочетания клавиш"
        assert headers == ["Сочетание", "Действие"]
        assert rows == [(entry.label(), entry.text) for entry in SHORTCUTS]
        assert all(keys and text for keys, text in rows)
        close = dialog.findChild(QtWidgets.QDialogButtonBox).buttons()[0]
        assert close.text() == "Закрыть"
        close.click()
        assert dialog.result() == QtWidgets.QDialog.DialogCode.Rejected

    def test_whole_table_is_visible_at_every_scale_and_theme(self) -> None:
        for preset in ("small", "normal", "max"):
            for theme in Theme:
                apply_application_theme(self.app, theme)
                apply_application_font(UiScale(preset))
                dialog = self.keep(ShortcutsDialog())
                dialog.show()
                self.process_events()
                table = dialog.table
                assert not table.verticalScrollBar().isVisible(), (preset, theme)
                assert not table.horizontalScrollBar().isVisible(), (preset, theme)


if __name__ == "__main__":
    unittest.main()
