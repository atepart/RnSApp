"""Dark theme: the dock buttons are visible, icons found or not (BUG-20261212-1)."""

import re
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from PySide6 import QtGui, QtWidgets
from PySide6QtAds import CDockManager, CDockWidget, DockWidgetArea

from tests.qt_case import QtTestCase, contrast
from ui import theme as theme_module
from ui.theme import Theme, apply_application_theme, dock_stylesheet

ROOT = Path(__file__).resolve().parents[1]
ICONS = ROOT / "assets" / "theme-dark"


def icon_contrast(button: QtWidgets.QAbstractButton, title_bar: QtGui.QImage) -> float:
    """The strongest contrast inside *button* against its own background."""
    ratio = title_bar.devicePixelRatio()
    top_left = button.mapTo(button.window(), button.rect().topLeft())
    colors = [
        title_bar.pixelColor(
            round((top_left.x() + x) * ratio),
            round((top_left.y() + y) * ratio),
        ).name()
        for x in range(2, button.width() - 2)
        for y in range(2, button.height() - 2)
    ]
    background = max(set(colors), key=colors.count)
    return max(contrast(background, color) for color in set(colors))


class DarkIconTests(QtTestCase):
    def visible_buttons(self) -> dict[str, float]:
        """Icon contrast of every button on the title bars: «widget/button» → ratio."""
        apply_application_theme(self.app, Theme.DARK)
        window = self.keep(QtWidgets.QMainWindow())
        manager = CDockManager(window)
        titles = ("Данные", "Расчёт", "График")
        docks = [CDockWidget(manager, title) for title in titles]
        for dock in docks:
            dock.setWidget(QtWidgets.QLabel(dock.windowTitle()))
        left = manager.addDockWidget(DockWidgetArea.LeftDockWidgetArea, docks[0])
        center = DockWidgetArea.CenterDockWidgetArea
        manager.addDockWidget(center, docks[1], left)
        manager.addDockWidget(DockWidgetArea.RightDockWidgetArea, docks[2])
        manager.setStyleSheet(dock_stylesheet(Theme.DARK, manager.styleSheet()))
        window.resize(900, 400)
        window.show()
        self.process_events()
        image = window.grab().toImage()
        found = {}
        for dock in docks:
            places = [dock.tabWidget(), dock.dockAreaWidget().titleBar()]
            for place in places:
                for button in place.findChildren(QtWidgets.QAbstractButton):
                    if button.isVisible() and button.width() > 4:
                        name = f"{dock.windowTitle()}/{button.objectName()}"
                        found[name] = icon_contrast(button, image)
        return found

    def assert_visible(self) -> None:
        buttons = self.visible_buttons()
        names = {name.partition("/")[2] for name in buttons}
        assert {"tabCloseButton", "dockAreaCloseButton", "detachGroupButton"} <= names
        faint = {name: ratio for name, ratio in buttons.items() if ratio < 3}
        assert not faint, faint

    def test_icons_are_visible(self) -> None:
        assert len(list(ICONS.glob("*.svg"))) >= 3
        self.assert_visible()

    def test_missing_icons_leave_visible_buttons(self) -> None:
        with mock.patch.object(theme_module, "_DARK_ICONS", ROOT / "no-such-folder"):
            assert "no-such-folder" not in dock_stylesheet(Theme.DARK, "")
            self.assert_visible()

    def test_folder_with_spaces_and_russian_letters(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            icons = Path(folder) / "Мои программы (1)" / "theme-dark"
            shutil.copytree(ICONS, icons)
            with mock.patch.object(theme_module, "_DARK_ICONS", icons):
                assert icons.as_posix() in dock_stylesheet(Theme.DARK, "")
                self.assert_visible()


class BuildScriptTests(unittest.TestCase):
    def test_both_builds_bundle_the_icons(self) -> None:
        for script in ("build.sh", "build.bat"):
            with self.subTest(script=script):
                text = (ROOT / script).read_text(encoding="utf-8")
                (command,) = re.findall(r"(?im)^pyinstaller main\.py .*$", text)
                assert re.search(r'--add-data[= ]"assets[:;]assets"', command)


if __name__ == "__main__":
    unittest.main()
