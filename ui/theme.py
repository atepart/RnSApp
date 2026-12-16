"""Appearance profiles for Qt widgets and pyqtgraph."""

from dataclasses import dataclass, replace
from enum import StrEnum
from pathlib import Path

from PySide6.QtCore import QSettings
from PySide6.QtGui import QBrush, QColor, QPalette
from PySide6.QtWidgets import QApplication

THEME_SETTINGS_KEY = "Appearance/theme"
_NATIVE_STYLE = "rnsNativeStyle"
_NATIVE_PALETTE = "rnsNativePalette"
_DARK_ICONS = Path(__file__).resolve().parents[1] / "assets" / "theme-dark"


class Theme(StrEnum):
    DEFAULT = "default"
    LIGHT = "light"
    DARK = "dark"


THEME_TITLES = {
    Theme.DEFAULT: "По умолчанию",
    Theme.LIGHT: "Светлая",
    Theme.DARK: "Тёмная",
}


@dataclass(frozen=True)
class PlotColors:
    background: str
    axis: str
    label: str
    series: str
    data_stroke: str
    grid_alpha: float
    cells: tuple[str, ...]

    def cell(self, number: int) -> str:
        return self.cells[(number - 1) % len(self.cells)]


@dataclass(frozen=True)
class TableColors:
    normal_background: str | None
    normal_text: str | None
    error_background: str
    error_text: str
    header_border: str

    def brushes(self, *, error: bool) -> tuple[QBrush, QBrush]:
        background = self.error_background if error else self.normal_background
        text = self.error_text if error else self.normal_text
        return (
            QBrush(QColor(background)) if background else QBrush(),
            QBrush(QColor(text)) if text else QBrush(),
        )


@dataclass(frozen=True)
class WidgetColors:
    window: str
    base: str
    button: str
    text: str
    muted: str
    border: str
    accent: str
    accent_text: str


@dataclass(frozen=True)
class ButtonColors:
    """A coloured button; the text stays readable (4.5:1) on every background."""

    background: str
    hover: str
    pressed: str
    border: str
    focus: str
    text: str
    disabled_background: str
    disabled_text: str


@dataclass(frozen=True)
class Appearance:
    plot: PlotColors
    table: TableColors
    calculate_button: ButtonColors
    active_cell: str
    release_accent: str
    release_background: str
    release_text: str
    widgets: WidgetColors | None = None


_DEFAULT = Appearance(
    plot=PlotColors(
        background="#ffffff",
        axis="#969696",
        label="#413c58",
        series="#000000",
        data_stroke="#c8c8c8",
        grid_alpha=0.5,
        cells=(
            "#3357FF",
            "#FF3333",
            "#33FF57",
            "#FF33A1",
            "#00FFFF",
            "#FFFF33",
            "#333333",
            "#33A1FF",
            "#F34949",
            "#6AF16C",
            "#E66BAD",
            "#8CE8E8",
            "#E0E05C",
            "#666666",
            "#05FFA2",
            "#FF5B2E",
        ),
    ),
    table=TableColors("#ffffff", "#000000", "#f56b6b", "#ffffff", "#000000"),
    calculate_button=ButtonColors(
        background="#ffc6c6",
        hover="#ffd9d9",
        pressed="#eda6a6",
        border="#c98c8c",
        focus="#a12c2c",
        text="#3b1212",
        disabled_background="#f3e3e3",
        disabled_text="#735656",
    ),
    active_cell="#ffe6eb",
    release_accent="#d35400",
    release_background="#ffff00",
    release_text="#000000",
)

APPEARANCES = {
    Theme.DEFAULT: _DEFAULT,
    Theme.LIGHT: replace(
        _DEFAULT,
        widgets=WidgetColors(
            window="#f3f3f3",
            base="#ffffff",
            button="#fafafa",
            text="#202124",
            muted="#646970",
            border="#c4c4c4",
            accent="#ff9900",
            accent_text="#20160a",
        ),
        table=TableColors(None, None, "#fbd7da", "#79212c", "#c4c4c4"),
        release_accent="#914900",
        release_background="#ffe5b8",
        release_text="#532c07",
        plot=PlotColors(
            background="#ffffff",
            axis="#575c66",
            label="#413c58",
            series="#22252b",
            data_stroke="#667184",
            grid_alpha=0.24,
            cells=(
                "#2354c4",
                "#bc2637",
                "#187845",
                "#a92275",
                "#007b87",
                "#846600",
                "#424550",
                "#146fa7",
                "#b64222",
                "#527823",
                "#7044b3",
                "#257a79",
                "#7b5a1d",
                "#626975",
                "#008054",
                "#ad4c08",
            ),
        ),
    ),
    Theme.DARK: Appearance(
        widgets=WidgetColors(
            window="#2b2b2b",
            base="#232323",
            button="#3c3c3c",
            text="#e6e6e6",
            muted="#a1a1a1",
            border="#515151",
            accent="#ff9900",
            accent_text="#20160a",
        ),
        table=TableColors(None, None, "#6d2e39", "#ffe4e8", "#515151"),
        calculate_button=ButtonColors(
            background="#bc7c7c",
            hover="#cc9090",
            pressed="#a96b6b",
            border="#8d5c5c",
            focus="#ffffff",
            text="#1c0909",
            disabled_background="#564545",
            disabled_text="#cdb9b9",
        ),
        active_cell="#57353d",
        release_accent="#ffb557",
        release_background="#61401b",
        release_text="#ffebca",
        plot=PlotColors(
            background="#1e1e1e",
            axis="#bcc2ce",
            label="#e6e9f0",
            series="#f1f3f8",
            data_stroke="#778296",
            grid_alpha=0.23,
            cells=(
                "#8aa8ff",
                "#ff777d",
                "#68dd9a",
                "#ff8cc9",
                "#63dce8",
                "#f4d96b",
                "#d0d3dd",
                "#63baff",
                "#ff936f",
                "#b0dc71",
                "#b99aff",
                "#79cfca",
                "#dfb373",
                "#9ca6bf",
                "#51e1b0",
                "#ffa657",
            ),
        ),
    ),
}


def load_theme() -> Theme:
    value = QSettings().value(THEME_SETTINGS_KEY, Theme.DEFAULT.value, type=str)
    try:
        return Theme(value)
    except ValueError:
        return Theme.DEFAULT


def save_theme(theme: Theme) -> None:
    QSettings().setValue(THEME_SETTINGS_KEY, theme.value)


def _native_palette(app: QApplication) -> QPalette:
    palette = app.palette()
    # Mark inherited roles explicit so Qt cannot merge in colors from Fusion
    # on the way back to the platform style (e.g. LinkVisited on macOS).
    group_type = QPalette.ColorGroup
    groups = (group_type.Active, group_type.Inactive, group_type.Disabled)
    for group in groups:
        for role in QPalette.ColorRole:
            if role not in (QPalette.ColorRole.NoRole, QPalette.ColorRole.NColorRoles):
                palette.setBrush(group, role, palette.brush(group, role))
    return palette


def apply_application_theme(app: QApplication, theme: Theme) -> None:
    native_style = app.property(_NATIVE_STYLE)
    if native_style is None:
        native_style = app.style().name()
        app.setProperty(_NATIVE_STYLE, native_style)
        app.setProperty(_NATIVE_PALETTE, _native_palette(app))
    colors = APPEARANCES[theme].widgets
    style = "fusion" if colors else native_style
    if app.style().name() != style:
        app.setStyle(style)
    if colors is None:
        app.setPalette(app.property(_NATIVE_PALETTE))
        return

    palette = app.style().standardPalette()
    role = QPalette.ColorRole
    for roles, color in (
        ((role.Window, role.AlternateBase, role.ToolTipBase), colors.window),
        ((role.Base,), colors.base),
        ((role.Button,), colors.button),
        ((role.WindowText, role.Text, role.ButtonText, role.ToolTipText), colors.text),
        ((role.PlaceholderText,), colors.muted),
        ((role.Mid, role.Dark, role.Shadow), colors.border),
        ((role.Light, role.Midlight), colors.button),
        ((role.Highlight, role.Accent), colors.accent),
        ((role.HighlightedText,), colors.accent_text),
        ((role.Link, role.LinkVisited), APPEARANCES[theme].release_accent),
    ):
        for color_role in roles:
            palette.setColor(color_role, QColor(color))
    for color_role in (role.WindowText, role.Text, role.ButtonText):
        palette.setColor(QPalette.ColorGroup.Disabled, color_role, QColor(colors.muted))
    app.setPalette(palette)


def dock_stylesheet(theme: Theme, original: str) -> str:
    colors = APPEARANCES[theme].widgets
    if colors is None:
        return original
    sheet = (
        original
        + f"""
ads--CDockContainerWidget, ads--CDockSplitter::handle {{ background: {colors.border}; }}
ads--CDockAreaWidget, ads--CDockWidget {{ background: {colors.window}; }}
ads--CDockAreaTitleBar {{
    background: {colors.button}; border-bottom: 2px solid {colors.accent};
}}
ads--CDockWidgetTab {{ background: {colors.button}; border: 0; padding: 0 4px; }}
ads--CDockWidgetTab QLabel {{ color: {colors.text}; }}
ads--CDockWidgetTab[activeTab="true"] {{ background: {colors.accent}; }}
ads--CDockWidgetTab[activeTab="true"] QLabel {{
    color: {colors.accent_text}; font-weight: bold;
}}
ads--CTitleBarButton:hover, #tabCloseButton:hover {{ background: {colors.border}; }}
"""
    )
    if theme is Theme.DARK:
        sheet += _dark_dock_icons(colors)
    return sheet


def _dark_dock_icons(colors: WidgetColors) -> str:
    """Light icons for the dark title bars.

    QtAds draws its own dark icons: right for the orange active tab, lost on a dark
    title bar. A button whose light icon file is missing gets a light background.
    """
    rules = ""
    for selector, icon in (
        ("tabsMenuButton", "tabs-menu-button"),
        ("dockAreaCloseButton", "close-button"),
        ("tabCloseButton", "close-button"),
        ("detachGroupButton", "detach-button"),
    ):
        path = _DARK_ICONS / f"{icon}.svg"
        if path.is_file():
            url = path.as_posix()
            rules += f'#{selector} {{ qproperty-icon: url("{url}"); }}\n'
        else:
            rules += f"#{selector} {{ background: {colors.muted}; }}\n"
            rules += f"#{selector}:hover {{ background: {colors.text}; }}\n"
    active_close = 'ads--CDockWidgetTab[activeTab="true"] > #tabCloseButton'
    return f"""{rules}
{active_close} {{
    background: none; qproperty-icon: url(:/ads/images/close-button.svg);
}}
{active_close}:hover {{ background: rgba(255, 255, 255, 96); }}
"""


def calculate_button_stylesheet(theme: Theme) -> str:
    """The highlighted «Рассчитать» (GitHub #20), as tall as its plain neighbours."""
    colors = APPEARANCES[theme].calculate_button
    return f"""
QPushButton {{
    background-color: {colors.background}; color: {colors.text};
    border: 1px solid {colors.border}; border-radius: 3px; padding: 3px 12px;
}}
QPushButton:hover {{ background-color: {colors.hover}; }}
QPushButton:pressed {{ background-color: {colors.pressed}; }}
QPushButton:focus {{ border: 2px solid {colors.focus}; padding: 2px 11px; }}
QPushButton:disabled {{
    background-color: {colors.disabled_background}; color: {colors.disabled_text};
}}
"""
