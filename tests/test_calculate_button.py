"""«Рассчитать» stands out and stays readable in every theme (GitHub #20)."""

import unittest
from dataclasses import fields

from PySide6 import QtCore, QtWidgets

from tests.qt_case import QtTestCase, contrast
from ui import theme as theme_module
from ui.theme import APPEARANCES, Theme, apply_application_theme
from ui.ui_scale import UI_SCALE_PRESETS, UiScale, apply_application_font


class CalculateButtonTests(QtTestCase):
    def show_button(self, theme: Theme, scale: str = "normal") -> QtWidgets.QPushButton:
        """The button beside a plain one, as in the «Действия» row."""
        apply_application_theme(self.app, theme)
        apply_application_font(UiScale(scale))
        window = self.keep(QtWidgets.QWidget())
        layout = QtWidgets.QHBoxLayout(window)
        button = QtWidgets.QPushButton("Рассчитать")
        button.setStyleSheet(theme_module.calculate_button_stylesheet(theme))
        self.neighbour = QtWidgets.QPushButton("Очистить")
        layout.addWidget(self.neighbour)
        layout.addWidget(button)
        window.show()
        window.activateWindow()
        self.process_events()
        return button

    @staticmethod
    def color_at(button: QtWidgets.QPushButton, x: int) -> str:
        return button.grab().toImage().pixelColor(x, button.height() // 2).name()

    def test_colors_of_the_issue(self) -> None:
        for theme, expected in (
            (Theme.DEFAULT, "#ffc6c6"),
            (Theme.LIGHT, "#ffc6c6"),
            (Theme.DARK, "#bc7c7c"),
        ):
            with self.subTest(theme=theme.value):
                button = self.show_button(theme)
                assert self.color_at(button, 6) == expected

    def test_text_is_readable_in_every_state(self) -> None:
        for theme in Theme:
            colors = APPEARANCES[theme].calculate_button
            for background in (colors.background, colors.hover, colors.pressed):
                assert contrast(background, colors.text) >= 4.5, (theme, background)
            assert contrast(colors.disabled_background, colors.disabled_text) >= 4.5

    def test_states_look_different(self) -> None:
        for theme in Theme:
            with self.subTest(theme=theme.value):
                colors = APPEARANCES[theme].calculate_button
                assert len(fields(colors)) == 8
                button = self.show_button(theme)
                button.setDown(True)
                assert self.color_at(button, 6) == colors.pressed
                button.setDown(False)
                button.setFocus(QtCore.Qt.FocusReason.TabFocusReason)
                assert button.hasFocus()
                assert self.color_at(button, 1) == colors.focus
                button.setEnabled(False)
                assert self.color_at(button, 6) == colors.disabled_background

    def test_is_as_tall_as_its_neighbours(self) -> None:
        # Not the default theme: macOS counts an invisible margin into its buttons.
        for theme in (Theme.LIGHT, Theme.DARK):
            for preset in UI_SCALE_PRESETS:
                with self.subTest(theme=theme.value, preset=preset):
                    button = self.show_button(theme, preset)
                    assert abs(button.height() - self.neighbour.height()) <= 2

    def test_focus_does_not_resize_the_button(self) -> None:
        button = self.show_button(Theme.LIGHT)
        before = button.sizeHint()
        button.setFocus()
        self.process_events()
        assert button.sizeHint() == before


if __name__ == "__main__":
    unittest.main()
