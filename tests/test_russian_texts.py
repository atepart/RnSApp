"""Everything that pops up speaks Russian: Qt, the docks and pyqtgraph (GitHub #20)."""

import gc
import re
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import pyqtgraph as pg
from PySide6 import QtCore, QtGui, QtWidgets
from PySide6QtAds import CDockManager, CDockWidget, DockWidgetArea

from tests.qt_case import QtTestCase
from ui.plotting_service import PlotService
from ui.russian import LIBRARY_TEXTS, install_russian, localize_plot
from ui.ui_scale import UiScale, apply_application_font

LATIN_WORD = re.compile(r"[A-Za-z]{2,}")
# Formats and products keep their names; the rest is notation without a Russian form.
NAMES = re.compile(r"\b(CSV|HTML|JPG|OK|PNG|SVG|TIF)\b")
KEPT = {"PyQtGraph", "dy/dx", "x", "%", "0"}


class RequestLog(QtCore.QTranslator):
    """Installed first, so Qt asks it last: it sees the texts nobody translated."""

    def __init__(self, parent: QtCore.QObject) -> None:
        super().__init__(parent)
        self.missing: set[tuple[str, str]] = set()

    def isEmpty(self) -> bool:  # noqa: N802 - Qt override
        return False

    def translate(
        self,
        context: str,
        source_text: str,
        _disambiguation: str | None = None,
        _n: int = -1,
    ) -> str | None:
        if context in LIBRARY_TEXTS and source_text not in KEPT:
            self.missing.add((context, source_text))
        return None


class RussianTextsTestCase(QtTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.log = RequestLog(self.app)
        self.app.installTranslator(self.log)
        install_russian(self.app)

    def assert_russian(self, texts: list[str]) -> None:
        assert texts
        for text in texts:
            plain = text.split("\t")[0]  # a menu text carries its shortcut after a tab
            assert plain
            assert not LATIN_WORD.search(NAMES.sub("", plain)), text


class InstallTests(RussianTextsTestCase):
    def test_second_call_changes_nothing(self) -> None:
        before = self.app.findChildren(QtCore.QTranslator)
        install_russian(self.app)
        assert self.app.findChildren(QtCore.QTranslator) == before
        assert len(before) == 3  # the two of the application and this test's log

    def test_translators_survive_garbage_collection(self) -> None:
        gc.collect()
        translate = QtCore.QCoreApplication.translate
        assert translate("QPlatformTheme", "&Yes") == "&Да"
        assert translate("QObject", "Close Tab") == "Закрыть вкладку"

    def test_unknown_texts_stay_as_they_are(self) -> None:
        translate = QtCore.QCoreApplication.translate
        assert translate("Form", "No such text") == "No such text"
        assert translate("NoSuchContext", "Close Tab") == "Close Tab"

    def test_numbers_keep_the_decimal_point(self) -> None:
        self.addCleanup(QtCore.QLocale.setDefault, QtCore.QLocale())
        point = QtCore.QLocale(QtCore.QLocale.Language.C)
        QtCore.QLocale.setDefault(point)
        install_russian(self.app)
        box = self.keep(QtWidgets.QDoubleSpinBox())
        box.setValue(0.45)
        assert QtCore.QLocale() == point
        assert box.text() == "0.45"


class MissingQtTranslationTests(QtTestCase):
    def test_docks_and_plots_are_still_russian(self) -> None:
        folder = mock.patch.object(QtCore.QLibraryInfo, "path", return_value="/none")
        with folder, self.assertLogs("ui.russian", "WARNING"):
            install_russian(self.app)
        translate = QtCore.QCoreApplication.translate
        assert translate("QObject", "Close Tab") == "Закрыть вкладку"
        assert translate("QPlatformTheme", "&Yes") == "&Yes"


class QtDialogTests(RussianTextsTestCase):
    def test_message_box_buttons(self) -> None:
        box = self.keep(QtWidgets.QMessageBox())
        kind = QtWidgets.QMessageBox.StandardButton
        texts = []
        for button in (kind.Yes, kind.No, kind.Cancel, kind.Close, kind.Save):
            texts.append(box.addButton(button).text().replace("&", ""))
        assert texts == ["Да", "Нет", "Отмена", "Закрыть", "Сохранить"]

    def test_input_dialog_and_text_menus(self) -> None:
        dialog = self.keep(QtWidgets.QInputDialog())
        dialog.setLabelText("Имя")
        dialog.show()
        buttons = dialog.findChildren(QtWidgets.QPushButton)
        assert {button.text() for button in buttons} == {"OK", "Отмена"}
        line = self.keep(QtWidgets.QLineEdit("текст"))
        menu = self.keep(line.createStandardContextMenu())
        self.assert_russian([a.text() for a in menu.actions() if not a.isSeparator()])

    def test_file_dialog(self) -> None:
        dialog = QtWidgets.QFileDialog(None, "Сохранить", tempfile.gettempdir())
        self.keep(dialog)
        dialog.setOption(QtWidgets.QFileDialog.Option.DontUseNativeDialog)
        dialog.setAcceptMode(QtWidgets.QFileDialog.AcceptMode.AcceptSave)
        dialog.show()
        self.process_events()
        texts = [label.text() for label in dialog.findChildren(QtWidgets.QLabel)]
        buttons = dialog.findChildren(QtWidgets.QPushButton)
        tools = dialog.findChildren(QtWidgets.QToolButton)
        texts += [button.text() for button in buttons]
        texts += [button.toolTip() for button in tools]
        texts += [action.text() for action in dialog.findChildren(QtGui.QAction)]
        model = dialog.findChild(QtWidgets.QTreeView).model()
        horizontal = QtCore.Qt.Orientation.Horizontal
        texts += [model.headerData(column, horizontal) for column in range(4)]
        self.assert_russian([text for text in texts if text])


class DockTests(RussianTextsTestCase):
    def setUp(self) -> None:
        super().setUp()
        window = self.keep(QtWidgets.QMainWindow())
        manager = CDockManager(window)
        self.docks = []
        for title in ("Данные", "График"):
            dock = CDockWidget(manager, title)
            dock.setWidget(QtWidgets.QLabel(title))
            manager.addDockWidget(DockWidgetArea.RightDockWidgetArea, dock)
            self.docks.append(dock)
        window.resize(900, 500)
        window.show()
        self.process_events()

    def test_tooltips(self) -> None:
        title_bar = self.docks[0].dockAreaWidget().titleBar()
        buttons = title_bar.findChildren(QtWidgets.QAbstractButton)
        tips = {button.toolTip() for button in buttons if button.isVisible()}
        assert tips == {
            "Закрыть вкладку",
            "Закрыть группу",
            "Открепить группу",
            "Список вкладок",
        }
        assert not self.log.missing

    def test_context_menus(self) -> None:
        tab = self.docks[0].tabWidget()
        assert self.context_menu(tab) == ["Открепить", "Закрыть"]
        title_bar = self.docks[0].dockAreaWidget().titleBar()
        assert self.context_menu(title_bar) == [
            "Открепить группу",
            "Закрыть группу",
            "Закрыть другие группы",
        ]
        assert not self.log.missing

    def context_menu(self, widget: QtWidgets.QWidget) -> list[str]:
        texts: list[str] = []

        def read_and_close() -> None:
            menu = self.app.activePopupWidget()
            texts.extend(a.text() for a in menu.actions() if not a.isSeparator())
            menu.close()

        QtCore.QTimer.singleShot(50, read_and_close)
        point = widget.rect().center()
        reason = QtGui.QContextMenuEvent.Reason.Mouse
        event = QtGui.QContextMenuEvent(reason, point, widget.mapToGlobal(point))
        self.app.sendEvent(widget, event)
        return texts


class PlotTests(RussianTextsTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.plot = self.keep(pg.PlotWidget())
        self.plot.plot([1, 2, 3], [1.5, 4, 9], name="Data")
        PlotService(self.plot, None, None).prepare_plot()
        localize_plot(self.plot)
        self.plot.resize(800, 500)
        self.plot.show()
        self.process_events()
        self.dialog = self.plot.scene().exportDialog
        self.addCleanup(self.dialog.close)

    def open_export_window(self) -> None:
        scene = self.plot.scene()
        scene.contextMenuItem = self.plot.getPlotItem().getViewBox()
        scene.showExportDialog()
        self.process_events()

    def choose_format(self, title: str) -> pg.parametertree.Parameter:
        formats = self.dialog.ui.formatList
        found = formats.findItems(title, QtCore.Qt.MatchFlag.MatchExactly)
        formats.setCurrentItem(found[0])
        self.process_events()
        return self.dialog.currentExporter.parameters()

    def test_context_menu(self) -> None:
        item = self.plot.getPlotItem()
        texts = [action.text() for action in item.getViewBox().menu.actions()]
        assert texts == ["Показать всё", "Ось X", "Ось Y", "Режим мыши"]
        assert item.ctrlMenu.title() == "Параметры графика"
        self.assert_russian([action.text() for action in item.ctrlMenu.actions()])
        self.assert_russian([a.text() for a in self.plot.scene().contextMenu])
        assert not self.log.missing

    def test_localizing_twice_changes_nothing(self) -> None:
        before = len(self.dialog.children())
        localize_plot(self.plot)
        menu = self.plot.getPlotItem().getViewBox().menu
        assert [a.text() for a in menu.actions()][1:3] == ["Ось X", "Ось Y"]
        assert len(self.dialog.children()) == before

    def test_export_window(self) -> None:
        self.open_export_window()
        form = self.dialog.ui
        assert self.dialog.windowTitle() == "Экспорт"
        scene = form.itemTree.topLevelItem(0)
        assert scene.text(0) == "Всё изображение"
        assert scene.child(0).text(0) == "График с осями"
        assert scene.child(0).child(0).text(0) == "Только область данных"
        buttons = (form.copyBtn, form.exportBtn, form.closeBtn)
        self.assert_russian([button.text() for button in buttons])
        for title in (
            "Изображение (PNG, TIF, JPG…)",
            "Исходные данные (CSV)",
            "Векторный рисунок (SVG)",
        ):
            options = self.choose_format(title)
            self.assert_russian([option.title() for option in options])
        self.assert_russian([options.child("scaling stroke").opts["tip"]])
        assert not self.log.missing

    def test_axis_captions_are_not_cut_off(self) -> None:
        for preset in ("normal", "max"):
            apply_application_font(UiScale(preset))
            menu = self.plot.getPlotItem().getViewBox().menu
            for submenu, form in zip(menu.findChildren(QtWidgets.QMenu), menu.ctrl):
                submenu.popup(QtCore.QPoint(0, 0))
                self.process_events()
                for name in ("visibleOnlyCheck", "autoPanCheck", "invertCheck"):
                    box = getattr(form, name)
                    visible = box.visibleRegion().boundingRect().width()
                    assert visible >= box.sizeHint().width(), (preset, box.text())
                submenu.close()

    def test_options_are_shown_in_russian(self) -> None:
        self.open_export_window()
        options = self.choose_format("Исходные данные (CSV)")
        assert self.shown_text(options.child("separator")) == "запятая"
        columns = self.shown_text(options.child("columnMode"))
        assert columns == "(x, y) для каждой кривой"
        options["separator"] = "tab"
        assert self.shown_text(options.child("separator")) == "табуляция"
        header = self.dialog.ui.paramTree.topLevelItem(0)
        assert header.text(0) == "Настройки"

    @staticmethod
    def shown_text(option: pg.parametertree.Parameter) -> str:
        (item,) = option.items
        return item.displayLabel.text()

    def test_reopened_export_window_is_still_russian(self) -> None:
        self.open_export_window()
        self.dialog.close()
        self.open_export_window()
        scene = self.dialog.ui.itemTree.topLevelItem(0)
        assert scene.text(0) == "Всё изображение"

    def test_translated_csv_choices_still_work(self) -> None:
        self.open_export_window()
        options = self.choose_format("Исходные данные (CSV)")
        separator = options.child("separator")
        assert list(separator.opts["limits"]) == ["запятая", "табуляция"]
        assert options["separator"] == "comma"
        separator.setValue("tab")
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "data.csv"
            self.dialog.currentExporter.export(fileName=str(path))
            rows = path.read_text(encoding="utf-8").splitlines()
        assert len(rows) == 4
        assert [float(value) for value in rows[1].split("\t")] == [1.0, 1.5]


if __name__ == "__main__":
    unittest.main()
