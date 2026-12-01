"""The toolbar's «Масштаб» (GitHub #19): the menu and the controller that applies the scale.

The same menu as the SMC app's «Вид → Масштаб»: presets, «Крупнее» / «Мельче» /
«Обычный размер» with Ctrl+= / Ctrl+− / Ctrl+0, and a submenu per area.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping

from PySide6.QtCore import QObject, Qt, Signal
from PySide6.QtGui import QAction, QActionGroup, QKeySequence
from PySide6.QtWidgets import QMenu, QToolButton, QWidget

from ui.ui_scale import (
    AREA_SCALE_STEPS,
    DEFAULT_UI_SCALE,
    UI_SCALE_AREAS,
    UI_SCALE_PRESETS,
    TextScalable,
    UiScale,
    apply_application_font,
    load_ui_scale,
    refresh_widget_fonts,
    save_ui_scale,
)


class ScaleMenu(QMenu):
    """«Масштаб»: the presets, «Крупнее» / «Мельче» / «Обычный размер» and a submenu per area.

    Only the view: the user's choice leaves through the signals, and
    :meth:`show_scale` checks the entries of the scale in effect.
    """

    preset_chosen = Signal(str)
    area_chosen = Signal(str, float)
    step_chosen = Signal(int)

    def __init__(self, window: QWidget) -> None:
        super().__init__("Масштаб", window)
        self.setObjectName("scale_menu")
        self.preset_actions: dict[str, QAction] = {}
        presets = QActionGroup(self)
        for key, (title, factor) in UI_SCALE_PRESETS.items():
            action = self.addAction(f"{title} ({factor:.0%})")
            action.setCheckable(True)
            action.triggered.connect(lambda _checked, current=key: self.preset_chosen.emit(current))
            presets.addAction(action)
            self.preset_actions[key] = action
        self.addSeparator()
        # Ctrl is Cmd on macOS; «+» is Shift+= on most layouts, so both are bound.
        self.larger_action = self._add_shortcut_action(window, "Крупнее", ("Ctrl+=", "Ctrl++"))
        self.larger_action.triggered.connect(lambda: self.step_chosen.emit(1))
        self.smaller_action = self._add_shortcut_action(window, "Мельче", ("Ctrl+-",))
        self.smaller_action.triggered.connect(lambda: self.step_chosen.emit(-1))
        self.normal_action = self._add_shortcut_action(window, "Обычный размер", ("Ctrl+0",))
        self.normal_action.triggered.connect(lambda: self.preset_chosen.emit(DEFAULT_UI_SCALE))
        self.addSeparator()
        self.area_actions: dict[tuple[str, float], QAction] = {}
        # Built with an explicit parent and kept here: a submenu made by addMenu(title) has no Python
        # reference, and PySide destroys it, so the area entries would vanish.
        self.area_menus: dict[str, QMenu] = {}
        for area, title in UI_SCALE_AREAS.items():
            area_menu = QMenu(title, self)
            area_menu.setObjectName(f"area_scale_{area}")
            self.addMenu(area_menu)
            self.area_menus[area] = area_menu
            group = QActionGroup(area_menu)
            for factor in AREA_SCALE_STEPS:
                action = area_menu.addAction(f"{factor:.0%}")
                action.setCheckable(True)
                action.triggered.connect(
                    lambda _checked, current=area, value=factor: self.area_chosen.emit(current, value)
                )
                group.addAction(action)
                self.area_actions[(area, factor)] = action

    def _add_shortcut_action(self, window: QWidget, title: str, shortcuts: tuple[str, ...]) -> QAction:
        action = self.addAction(title)
        action.setShortcuts([QKeySequence(shortcut) for shortcut in shortcuts])
        action.setShortcutContext(Qt.ShortcutContext.ApplicationShortcut)
        # The window owns it too, so the shortcut works while the menu is closed.
        window.addAction(action)
        return action

    def show_scale(self, scale: UiScale) -> None:
        """Check the preset and every area's factor of *scale*."""
        self.preset_actions[scale.preset].setChecked(True)
        for area in UI_SCALE_AREAS:
            self.area_actions[(area, scale.area(area))].setChecked(True)

    def create_button(self, parent: QWidget) -> QToolButton:
        """The toolbar button «Масштаб» that opens this menu at once."""
        button = QToolButton(parent)
        button.setObjectName("scale_button")
        button.setText("Масштаб")
        button.setToolTip("Размер интерфейса: Мелкий … Максимальный (Ctrl+= / Ctrl+− / Ctrl+0) и отдельно по областям")
        button.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        button.setMenu(self)
        return button


class ScaleController(QObject):
    """Keeps the interface scale, saves it and applies it to a window.

    Creating it applies the saved preset to the application font at once, so
    widgets built afterwards start from it.  Call :meth:`apply` once the window
    is built and after anything that resets fonts — a theme switch
    (``QApplication.setStyle`` restores the platform's class fonts).
    """

    def __init__(self, window: QWidget) -> None:
        super().__init__(window)
        self._window = window
        self._scale = load_ui_scale()
        self._targets: dict[str, tuple[TextScalable, ...]] = {}
        apply_application_font(self._scale)
        self.menu = ScaleMenu(window)
        self.menu.show_scale(self._scale)
        self.menu.preset_chosen.connect(self.set_preset)
        self.menu.area_chosen.connect(self.set_area)
        self.menu.step_chosen.connect(self.step)
        self.button = self.menu.create_button(window)

    @property
    def scale(self) -> UiScale:
        return self._scale

    def set_targets(self, targets: Mapping[str, Iterable[TextScalable]]) -> None:
        """The parts whose texts follow each area; they take the scale at the next :meth:`apply`."""
        unknown = set(targets) - set(UI_SCALE_AREAS)
        if unknown:
            raise ValueError(f"Неизвестные области: {sorted(unknown)}")
        self._targets = {area: tuple(parts) for area, parts in targets.items()}

    def set_preset(self, preset: str) -> None:
        """Switch the interface preset on the fly and remember it."""
        self._change(self._scale.with_preset(preset))

    def set_area(self, area: str, factor: float) -> None:
        """Enlarge one area — the tables or the plot — on top of the preset."""
        self._change(self._scale.with_area(area, factor))

    def step(self, direction: int) -> None:
        """The next larger (+1) or smaller (−1) preset."""
        self._change(self._scale.stepped(direction))

    def apply(self) -> None:
        """Re-apply every font that depends on the scale; data, curves and the plot's view stay."""
        apply_application_font(self._scale)
        refresh_widget_fonts(self._window)
        for area, parts in self._targets.items():
            factor = self._scale.text_factor(area)
            for part in parts:
                part.set_text_scale(factor)

    def _change(self, scale: UiScale) -> None:
        save_ui_scale(scale)
        changed = scale != self._scale
        self._scale = scale
        self.menu.show_scale(scale)
        if changed:
            self.apply()
