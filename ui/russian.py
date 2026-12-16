"""Russian texts of what the libraries draw: Qt dialogs, docks, pyqtgraph menus.

Two translators answer for the whole application: Qt's own ``qtbase_ru.qm`` and the
table below for QtAds and pyqtgraph, which ship no Russian texts.  pyqtgraph writes a
few texts without asking for a translation; :func:`localize_plot` replaces those once
a plot exists.

``QLocale`` is never touched: numbers keep the decimal point that ``main.py`` sets.
"""

from __future__ import annotations

import logging

import pyqtgraph as pg
from PySide6 import QtCore, QtWidgets

logger = logging.getLogger(__name__)

_NO_MAXIMUM = 16777215  # QWIDGETSIZE_MAX, which PySide does not export
_QT_TRANSLATOR = "russian_qt_texts"
_LIBRARY_TRANSLATOR = "russian_library_texts"

# Hand-wrapped: Black would join the halves of a sentence into lines over 88 columns.
# fmt: off
# Tooltips of pyqtgraph's axis submenus; pyqtgraph wraps each of them in HTML.
_AXIS_HINTS = (
    (
        "Automatically resize this axis whenever the displayed data is changed.",
        "Подбирать масштаб оси автоматически при изменении данных.",
    ),
    (
        "Enables mouse interaction (panning, scaling) for this axis.",
        "Разрешить сдвигать и масштабировать эту ось мышью.",
    ),
    (
        "Inverts the display of this axis. "
        "(+y points downward instead of upward)",
        "Перевернуть ось: +Y будет направлена вниз, а не вверх.",
    ),
    (
        "Links this axis with another view. "
        "When linked, both views will display the same data range.",
        "Связать ось с другим графиком: оба покажут один и тот же диапазон данных.",
    ),
    (
        "Maximum value to display for this axis.",
        "Наибольшее значение на оси.",
    ),
    (
        "Minimum value to display for this axis.",
        "Наименьшее значение на оси.",
    ),
    (
        "Percent of data to be visible when auto-scaling. It may be useful "
        "to decrease this value for data with spiky noise.",
        "Доля данных, видимая при автоматическом масштабе. "
        "Уменьшите её, если в данных есть резкие выбросы.",
    ),
    (
        # The space at the end is pyqtgraph's.
        "Set the range for this axis manually. This disables automatic scaling. ",
        "Задать диапазон оси вручную. Автоматический масштаб при этом отключается.",
    ),
    (
        "When checked, the axis will automatically pan to center on the current "
        "data, but the scale along this axis will not change.",
        "Сдвигать ось к центру текущих данных, не меняя её масштаб.",
    ),
    (
        "When checked, the axis will only auto-scale to data that is visible "
        "along the orthogonal axis.",
        "Подбирать масштаб только по данным, видимым вдоль другой оси.",
    ),
)
# Tooltips of pyqtgraph's «Параметры графика».
_PLOT_HINTS = (
    (
        "Automatically downsample data based on the visible range. "
        "This assumes X values are uniformly spaced.",
        "Подбирать прореживание по видимому диапазону. "
        "Значения X должны идти с равным шагом.",
    ),
    (
        "Display averages of the curves displayed in this plot. The parameter list "
        "allows you to choose parameters to average over (if any are available).",
        "Показать средние кривые графика. "
        "В списке выбираются параметры усреднения, если они есть.",
    ),
    (
        "Downsample by drawing a saw wave that follows the min and max of the "
        "original data. This method produces the best visual representation of the "
        "data but is slower.",
        "Прореживать пилообразной линией по наименьшим и наибольшим значениям. "
        "Лучше всего передаёт вид данных, но работает медленнее.",
    ),
    (
        "Downsample by taking the first of N samples. "
        "This method is fastest and least accurate.",
        "Прореживать по первой из N точек. Самый быстрый и наименее точный способ.",
    ),
    (
        "Downsample by taking the mean of N samples.",
        "Прореживать по среднему из N точек.",
    ),
    (
        "Downsample data before plotting. (plot every Nth sample)",
        "Прореживать данные перед построением (каждая N-я точка).",
    ),
    (
        "If MaxTraces is checked, remove curves from memory after they are hidden "
        "(saves memory, but traces can not be un-hidden).",
        "Удалять скрытые кривые из памяти, если включено «Кривых не больше». "
        "Вернуть их на график будет нельзя.",
    ),
    (
        'If multiple curves are displayed in this plot, check "Max Traces" and set '
        "this value to limit the number of traces that are displayed.",
        "Наибольшее число показанных кривых, если включено «Кривых не больше».",
    ),
    (
        "If multiple curves are displayed in this plot, check this box to limit "
        "the number of traces that are displayed.",
        "Ограничить число кривых, показанных на графике.",
    ),
    (
        "Plot only the portion of each curve that is visible. "
        "This assumes X values are uniformly spaced.",
        "Рисовать только видимую часть каждой кривой. "
        "Значения X должны идти с равным шагом.",
    ),
)
# fmt: on


def _axis_hint(text: str) -> str:
    return f"<html><head/><body><p>{text}</p></body></html>"


# Translation context (as the library names it) → source text → Russian text.
LIBRARY_TEXTS: dict[str, dict[str, str]] = {
    # QtAds: tooltips and context menus of the docks.
    "QObject": {
        "Close Tab": "Закрыть вкладку",
        "Detach Group": "Открепить группу",
        "List All Tabs": "Список вкладок",
        "Minimize": "Свернуть",
    },
    "ads::CDockAreaTitleBar": {
        "Close Active Tab": "Закрыть активную вкладку",
        "Close Group": "Закрыть группу",
        "Close Other Groups": "Закрыть другие группы",
        "Detach Group": "Открепить группу",
        "Pin Active Tab (Press Ctrl to Pin Group)": "Закрепить вкладку (Ctrl — группу)",
    },
    "ads::CDockManager": {
        "Show View": "Показать виджет",
    },
    "ads::CDockWidgetTab": {
        "Close": "Закрыть",
        "Close Others": "Закрыть другие",
        "Detach": "Открепить",
    },
    # Qt's own file dialog: the kinds that qtbase_ru.qm leaves in English.
    "QAbstractFileIconProvider": {
        "Alias": "Псевдоним",
        "Drive": "Диск",
        "File Folder": "Папка",
        "Folder": "Папка",
        "Shortcut": "Ярлык",
        "Unknown": "Неизвестно",
    },
    # pyqtgraph: the plot's context menu.
    "GraphicsScene": {
        "Export...": "Экспорт…",
    },
    "ViewBox": {
        "1 button": "1 кнопка (увеличить область)",
        "3 button": "3 кнопки (сдвинуть график)",
        "Mouse Mode": "Режим мыши",
        "View All": "Показать всё",
        "ViewBox options": "Параметры области графика",
        "axis": "ось",
    },
    "PlotItem": {
        "Alpha": "Прозрачность",
        "Average": "Усреднение",
        "Downsample": "Прореживание",
        "Grid": "Сетка",
        "Plot Options": "Параметры графика",
        "Points": "Точки",
        "Transforms": "Преобразования",
    },
    # pyqtgraph names every form «Form»: the axis submenus, the plot options and the
    # export window share this context.
    "Form": {
        "Alpha": "Прозрачность",
        "Auto": "Авто",
        "Auto Pan Only": "Только сдвиг",
        "Average": "Усреднение",
        "Clip to View": "Только видимая часть",
        "Close": "Закрыть",
        "Copy": "Копировать",
        "Downsample": "Прореживание",
        "Export": "Экспорт",
        "Export format": "Формат:",
        "Export options": "Параметры:",
        "Forget hidden traces": "Удалять скрытые кривые",
        "Invert Axis": "Перевернуть ось",
        "Item to export:": "Что экспортировать:",
        "Link Axis:": "Связать с осью:",
        "Log X": "Логарифмическая ось X",
        "Log Y": "Логарифмическая ось Y",
        "Manual": "Вручную",
        "Max Traces:": "Кривых не больше:",
        "Mean": "Среднее",
        "Mouse Enabled": "Управлять мышью",
        "Opacity": "Непрозрачность",
        "Peak": "Пики",
        "Points": "Точки",
        "Power Spectrum (FFT)": "Спектр мощности (БПФ)",
        "Show X Grid": "Сетка по X",
        "Show Y Grid": "Сетка по Y",
        "Subsample": "Каждая N-я точка",
        "Visible Data Only": "Только видимые данные",
        "Y vs. Y'": "Y от Y'",
        **{_axis_hint(text): _axis_hint(russian) for text, russian in _AXIS_HINTS},
        **dict(_PLOT_HINTS),
    },
    "Exporter": {
        "CSV of original plot data": "Исходные данные (CSV)",
        "Image File (PNG, TIF, JPG, ...)": "Изображение (PNG, TIF, JPG…)",
        "Matplotlib Window": "Окно Matplotlib",
        "Scalable Vector Graphics": "Векторный рисунок",
        "Scalable Vector Graphics (SVG)": "Векторный рисунок (SVG)",
        "antialias": "Сглаживание",
        "background": "Фон",
        "columnMode": "Столбцы",
        "height": "Высота",
        "invertValue": "Обратить яркость",
        "precision": "Точность",
        "scaling stroke": "Менять толщину линий",
        "separator": "Разделитель",
        "width": "Ширина",
    },
}

# pyqtgraph compares the values of these lists in code, so only the captions change.
_EXPORT_CHOICES: dict[str, dict[str, str]] = {
    "separator": {"запятая": "comma", "табуляция": "tab"},
    "columnMode": {
        "(x, y) для каждой кривой": "(x,y) per plot",
        "(x, y, y, y) для всех кривых": "(x,y,y,y) for all plots",
    },
}
_EXPORT_HINTS = {
    "scaling stroke": "Если выключено, толщина линий не зависит от масштаба.",
}
_EXPORT_ITEMS = {
    "Entire Scene": "Всё изображение",
    "Plot": "График с осями",
    "ViewBox": "Только область данных",
}


class _LibraryTranslator(QtCore.QTranslator):
    """Answers from :data:`LIBRARY_TEXTS`; other texts go to the next translator.

    Qt asks it on the GUI thread only (checked for Qt 6.8, its file dialog included).
    If a later Qt asks from a worker thread that the GUI thread waits for, this needs
    to become a compiled .qm file: a Python method would wait for the GIL.
    """

    def isEmpty(self) -> bool:  # noqa: N802 - Qt override
        return False

    def translate(
        self,
        context: str,
        source_text: str,
        _disambiguation: str | None = None,
        _n: int = -1,
    ) -> str | None:
        return LIBRARY_TEXTS.get(context, {}).get(source_text)


def install_russian(app: QtCore.QCoreApplication) -> None:
    """Show the texts of Qt, the docks and pyqtgraph in Russian.

    Call it right after creating the application: widgets take their texts when they
    are built.  The translators belong to *app*, so a second call changes nothing.
    """
    if app.findChild(QtCore.QTranslator, _LIBRARY_TRANSLATOR) is None:
        library = _LibraryTranslator(app)
        library.setObjectName(_LIBRARY_TRANSLATOR)
        app.installTranslator(library)
    if app.findChild(QtCore.QTranslator, _QT_TRANSLATOR) is None:
        # PyInstaller collects this folder with QtCore and points QLibraryInfo at it.
        location = QtCore.QLibraryInfo.LibraryPath.TranslationsPath
        folder = QtCore.QLibraryInfo.path(location)
        qt_texts = QtCore.QTranslator()
        if not qt_texts.load("qtbase_ru", folder):
            logger.warning("Нет перевода Qt: qtbase_ru.qm не найден в %s", folder)
            return
        qt_texts.setParent(app)
        qt_texts.setObjectName(_QT_TRANSLATOR)
        app.installTranslator(qt_texts)


def localize_plot(plot: pg.PlotWidget) -> None:
    """Replace what pyqtgraph writes untranslated: axis submenus, export window.

    Call it after ``PlotService.prepare_plot()``, which creates the export window.
    Safe to repeat.
    """
    menu = plot.getPlotItem().getViewBox().menu
    for form in menu.ctrl:
        # pyqtgraph allows 200 px, enough for its English captions only.
        form.mouseCheck.parentWidget().setMaximumWidth(_NO_MAXIMUM)
    for action in menu.actions():
        # «X axis»: pyqtgraph puts the letter first and translates only the word.
        axis, _, word = action.text().partition(" ")
        if axis in ("X", "Y") and word:
            action.setText(f"Ось {axis}")
    dialog = getattr(plot.scene(), "exportDialog", None)
    if dialog is not None and dialog.findChild(_ExportDialogTexts) is None:
        _ExportDialogTexts(dialog)


class _ExportDialogTexts(QtCore.QObject):
    """Keeps the export window Russian: it rebuilds its lists on every opening."""

    def __init__(self, dialog: QtWidgets.QWidget) -> None:
        super().__init__(dialog)
        dialog.ui.itemTree.model().rowsInserted.connect(self._rename_items)
        # Connected after the window's own handler, so the new format's options exist.
        dialog.ui.formatList.currentItemChanged.connect(self._translate_options)

    @QtCore.Slot(QtCore.QModelIndex, int, int)
    def _rename_items(self, parent: QtCore.QModelIndex, first: int, last: int) -> None:
        tree = self.parent().ui.itemTree
        for row in range(first, last + 1):
            item = tree.itemFromIndex(tree.model().index(row, 0, parent))
            if item is not None and item.text(0) in _EXPORT_ITEMS:
                item.setText(0, _EXPORT_ITEMS[item.text(0)])

    @QtCore.Slot()
    def _translate_options(self) -> None:
        exporter = self.parent().currentExporter
        options = exporter.parameters() if exporter is not None else None
        if options is None:
            return
        options.setOpts(title="Настройки")  # otherwise its name is shown: «params»
        for option in options:
            if option.name() in _EXPORT_CHOICES:
                option.setLimits(_EXPORT_CHOICES[option.name()])
                for item in option.items:
                    item.updateDisplayLabel()
            if option.name() in _EXPORT_HINTS:
                option.setOpts(tip=_EXPORT_HINTS[option.name()])
