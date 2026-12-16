"""The main window of GitHub #20: menus, files, shortcuts, the star and importing one
cell.
"""

import tempfile
from pathlib import Path
from unittest import mock

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from domain.constants import DataTableColumns
from infrastructure.repository_memory import InMemoryCellRepository
from infrastructure.xlsx_io import XlsxCellIO
from tests.qt_case import QtTestCase
from ui import ui_scale
from ui.app import RnSApp
from ui.cell_import_dialog import CellImportDialog
from ui.shortcuts import SHORTCUTS, ShortcutId, shortcut
from ui.theme import Theme, calculate_button_stylesheet
from ui.widgets import TableWidgetItem
from ui.widgets.cell import NameDialog

NAME = DataTableColumns.NAME.index
DIAMETER = DataTableColumns.DIAMETER.index
RESISTANCE = DataTableColumns.RESISTANCE.index
SQUARE = DataTableColumns.SQUARE.index
ASK_NAME = "ui.widgets.cell.ask_name"
LOSS_QUESTION = "Текущие изменения будут потеряны, продолжить?"
Buttons = QtWidgets.QMessageBox.StandardButton


class MainWindowTestCase(QtTestCase):
    def setUp(self) -> None:
        super().setUp()
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)
        self.messages = {}
        for kind in ("question", "information", "warning", "critical"):
            patcher = mock.patch.object(
                QtWidgets.QMessageBox,
                kind,
                return_value=Buttons.Yes,
            )
            self.messages[kind] = patcher.start()
            self.addCleanup(patcher.stop)
        self.window = self.create_window()

    def create_window(self) -> RnSApp:
        window = self.keep(RnSApp(repo=InMemoryCellRepository(), excel_io=XlsxCellIO()))
        window.resize(1400, 900)
        window.show()
        window.activateWindow()
        self.process_events()
        return window

    def asked(self, kind: str = "question") -> list[str]:
        """The texts of the shown messages; forgets them."""
        texts = [call.args[2] for call in self.messages[kind].call_args_list]
        self.messages[kind].reset_mock()
        return texts

    def answer(self, button: Buttons) -> None:
        self.messages["question"].return_value = button

    def press(self, shortcut_id: ShortcutId) -> None:
        """Press the real keys: the binding is tested as well."""
        keys = shortcut(shortcut_id).sequences()[0][0]
        QtTest.QTest.keyClick(self.window, keys.key(), keys.keyboardModifiers())
        self.process_events()

    def fill(self, *rows: tuple[float, float], first: int = 0) -> None:
        table = self.window.data_table
        for row, (diameter, resistance) in enumerate(rows, start=first):
            table.setItem(row, DIAMETER, TableWidgetItem(str(diameter)))
            table.setItem(row, RESISTANCE, TableWidgetItem(str(resistance)))

    def record(self, cell: int, name: str, resistance: float = 2.5) -> None:
        self.window.data_table.reset()
        self.fill((1, 16), (2, 6.25), (4, resistance))
        self.window.calculate_results()
        with mock.patch(ASK_NAME, return_value=(name, True)):
            self.window.cell_widgets[cell - 1].writeButton.click()
        assert self.window.repo.get(cell=cell).name == name

    def names(self) -> dict[int, str]:
        return {item.cell: item.name for item in self.window.repo}

    def choose_file(self, path: Path | str) -> mock._patch:
        return mock.patch.object(
            QtWidgets.QFileDialog,
            "getOpenFileName",
            return_value=(str(path), ""),
        )

    def choose_save_path(self, path: Path | str) -> mock._patch:
        return mock.patch.object(
            QtWidgets.QFileDialog,
            "getSaveFileName",
            return_value=(str(path), ""),
        )

    def saved_file(self, name: str = "cells.xlsx") -> Path:
        path = self.directory / name
        with self.choose_save_path(path):
            self.window.cell_save_button.click()
        assert path.exists()
        return path


class MenuTests(MainWindowTestCase):
    @staticmethod
    def texts(menu: QtWidgets.QMenu) -> list[str]:
        return [action.text() for action in menu.actions() if not action.isSeparator()]

    def test_file_menu_shows_the_shortcuts(self) -> None:
        menu = self.window.file_menu
        assert self.texts(menu) == ["Создать", "Сохранить", "Сохранить как", "Открыть"]
        ids = (ShortcutId.NEW, ShortcutId.SAVE, ShortcutId.SAVE_AS, ShortcutId.OPEN)
        for action, shortcut_id in zip(menu.actions(), ids):
            assert action.shortcut() == shortcut(shortcut_id).sequences()[0]
            assert action.isShortcutVisibleInContextMenu()

    def test_template_and_widget_menus(self) -> None:
        assert self.texts(self.window.template_menu) == ["Создать", "Открыть"]
        self.window._refresh_dock_widgets_menu()
        actions = self.window.dock_widgets_menu.actions()
        first, *docks = [a for a in actions if not a.isSeparator()]
        assert first.text() == "Восстановить виджеты"
        assert not first.isCheckable()
        assert all(dock.isCheckable() for dock in docks)
        self.window.calc_dock.toggleView(False)
        first.trigger()
        assert not self.window.calc_dock.isClosed()

    def test_help_menu_opens_the_shortcut_table(self) -> None:
        help_menu = self.window.help_menu
        assert self.texts(help_menu) == [
            "О программе",
            "Сочетания клавиш",
            "Сообщить об ошибке или предложении",
            "Проверить обновления",
        ]
        with mock.patch("ui.app.ShortcutsDialog") as dialog:
            help_menu.actions()[1].trigger()
        dialog.return_value.exec.assert_called_once()

    def test_every_listed_shortcut_is_bound_once(self) -> None:
        actions = self.window.findChildren(QtGui.QAction)
        for entry in SHORTCUTS:
            owners = [a for a in actions if a.shortcuts() == entry.sequences()]
            assert len(owners) == 1, entry.text

    def test_actions_and_area_fields_fit_the_initial_window(self) -> None:
        window = self.window
        window.resize(1400, 826)
        self.process_events()
        buttons = window.actions_group.findChildren(QtWidgets.QPushButton)
        fields = (
            window.planned_drift,
            window.s_custom1,
            window.s_custom2,
            window.s_custom3,
        )
        for widget in (*buttons, *fields, window.allowed_error, window.rn_consistent):
            assert widget.visibleRegion().boundingRect() == widget.rect(), widget

    def test_action_buttons(self) -> None:
        buttons = self.window.actions_group.findChildren(QtWidgets.QPushButton)
        expected = {
            "Рассчитать",
            "Очистить Rn",
            "Очистить таблицы",
            "Открыть файл",
            "Сохранить",
        }
        assert {button.text() for button in buttons} == expected

    def test_calculate_button_follows_the_theme(self) -> None:
        for theme in (Theme.DARK, Theme.LIGHT, Theme.DEFAULT):
            self.window.set_theme(theme)
            style = calculate_button_stylesheet(theme)
            assert self.window.result_button.styleSheet() == style


class FileTests(MainWindowTestCase):
    def test_new_file_clears_everything(self) -> None:
        self.record(1, "First")
        self.window.cell_widgets[0].checkbox.click()
        self.window.cell_grid.add_row()
        self.saved_file()
        self.window.data_table.append_rows(10)
        self.window.allowed_error.setValue(4)
        self.press(ShortcutId.NEW)
        window = self.window
        assert self.asked() == ["Все текущие данные будут очищены, продолжить?"]
        assert self.names() == {}
        assert len(window.cell_widgets) == 6
        assert window.cell_widgets[0].name.text() == ""
        assert window.cell_widgets[0].writeButton.isVisible()
        assert window.mean_rns.text() == "Средний RnS: --"
        assert window.param_table.is_empty()
        assert window.plot.getPlotItem().listDataItems() == []
        assert window.data_table.rowCount() == 80
        assert not window.data_table.has_content()
        checkbox = window.data_table.get_row_checkbox
        assert all(checkbox(row).isChecked() for row in range(80))
        assert window.active_cell_index is None
        assert window.current_file is None
        assert window.allowed_error.value() == 4
        self.press(ShortcutId.NEW)
        assert self.asked() == []  # nothing to lose

    def test_refusing_a_new_file_keeps_the_data(self) -> None:
        self.record(1, "First")
        self.answer(Buttons.No)
        self.window.create_new()
        assert self.names() == {1: "First"}
        assert self.window.data_table.has_content()

    def test_opening_asks_only_when_there_is_something_to_lose(self) -> None:
        def enter_diameter() -> None:
            self.fill((1, ""))

        def record_cell() -> None:
            self.record(1, "First")
            self.window.clean_all()

        def calculate() -> None:
            self.fill((1, 16), (2, 6.25))
            self.window.calculate_results()
            self.window.data_table.reset()

        with self.choose_file("") as dialog:
            self.press(ShortcutId.OPEN)
            assert self.asked() == []
            assert dialog.call_count == 1
            self.answer(Buttons.No)
            for prepare in (enter_diameter, record_cell, calculate):
                with self.subTest(prepare=prepare.__name__):
                    self.window._clear_document()
                    prepare()
                    self.window.btn_load_cell_data.click()
                    assert self.asked() == [
                        "Все текущие данные будут очищены, продолжить?",
                    ]
                    assert dialog.call_count == 1

    def test_failed_opening_keeps_the_data(self) -> None:
        self.record(1, "First")
        path = self.saved_file()
        broken = self.directory / "broken.xlsx"
        broken.write_text("not a workbook")
        empty = self.directory / "empty.xlsx"
        XlsxCellIO().save(str(empty), [("", "", "", "")] * 6, InMemoryCellRepository())
        for file_name, kind in (("", None), (broken, "critical"), (empty, "critical")):
            with self.subTest(file=file_name), self.choose_file(file_name):
                self.window.load_cell_data()
                assert self.names() == {1: "First"}
                assert self.window.data_table.has_content()
                assert self.window.current_file == str(path)
                if kind is not None:
                    assert len(self.asked(kind)) == 1
        assert self.asked("information") == []

    def test_opened_file_becomes_the_current_one(self) -> None:
        self.record(1, "First")
        self.record(6, "Sixth")
        path = self.saved_file()
        self.window.create_new()
        self.window.cell_grid.add_row()
        with self.choose_file(path):
            self.press(ShortcutId.OPEN)
        assert self.names() == {1: "First", 6: "Sixth"}
        assert len(self.window.cell_widgets) == 6
        assert self.window.active_cell_index == 1
        assert self.window.current_file == str(path)
        assert self.window.windowTitle().endswith("cells.xlsx")

    def test_samples_past_the_80th_row_survive_the_file(self) -> None:
        rows = [(n, round(1 / (0.05 * n + 0.1) ** 2, 3)) for n in range(1, 96)]
        self.window.data_table.ensure_row_count(95)
        self.fill(*rows)
        self.window.calculate_results()
        with mock.patch(ASK_NAME, return_value=("Long", True)):
            self.window.cell_widgets[0].writeButton.click()
        path = self.saved_file()
        self.window.create_new()
        assert self.window.data_table.rowCount() == 80
        with self.choose_file(path):
            self.window.load_cell_data()
        content = self.window.data_table.content_snapshot()
        assert [(round(row.size, 6), row.resistance) for row in content] == rows

    def test_save_writes_to_the_current_file_without_a_dialog(self) -> None:
        self.record(1, "First")
        path = self.saved_file()
        self.record(2, "Second")
        with self.choose_save_path("") as dialog:
            self.press(ShortcutId.SAVE)
            dialog.assert_not_called()
            self.press(ShortcutId.SAVE_AS)
            assert dialog.call_args.args[2] == str(path)
        items, errors = XlsxCellIO().load(str(path))
        assert [item["name"] for item in items] == ["First", "Second"]
        assert errors == []

    def test_save_asks_for_a_name_when_there_is_no_file(self) -> None:
        self.record(1, "First")
        with self.choose_save_path(self.directory / "new") as dialog:
            self.press(ShortcutId.SAVE)
        assert dialog.call_count == 1
        assert self.window.current_file == str(self.directory / "new.xlsx")
        assert (self.directory / "new.xlsx").exists()

    def test_name_without_extension_does_not_replace_a_file_silently(self) -> None:
        self.record(1, "First")
        path = self.saved_file()
        before = path.read_bytes()
        self.record(2, "Second")
        self.answer(Buttons.No)
        self.asked()
        with self.choose_save_path(path.with_suffix("")):
            self.window.save_cell_data()
        assert self.asked() == ["Файл cells.xlsx уже существует. Заменить его?"]
        assert path.read_bytes() == before

    def test_failed_save_is_reported_and_keeps_the_file(self) -> None:
        self.record(1, "First")
        path = self.saved_file()
        before = path.read_bytes()
        with mock.patch("openpyxl.Workbook.save", side_effect=PermissionError("занят")):
            self.press(ShortcutId.SAVE)
        (text,) = self.asked("critical")
        assert "занят" in text
        assert path.read_bytes() == before

    def test_template_menu_saves_and_restores_the_samples(self) -> None:
        create, open_ = self.window.template_menu.actions()
        self.fill((1, 16), (2, 6.25))
        path = self.directory / "template.xlsx"
        with self.choose_save_path(path.with_suffix("")):
            create.trigger()
        self.window.create_new()
        self.asked()
        with self.choose_file(path):
            open_.trigger()
        rows = self.window.data_table.content_snapshot()
        assert [(row.size, row.resistance) for row in rows] == [(1, ""), (2, "")]
        assert self.asked("information") == ["Шаблон сохранён.", "Шаблон загружен."]
        # Ctrl+S must not write the cells into the template
        assert self.window.current_file is None

    def test_partly_read_file_is_not_overwritten_by_ctrl_s(self) -> None:
        self.record(1, "First")
        path = self.saved_file()
        self.window.create_new()
        items, _ = XlsxCellIO().load(str(path))
        with (
            self.choose_file(path),
            mock.patch.object(
                self.window.excel_io,
                "load",
                return_value=(items, ["Неверное имя листа: x"]),
            ),
        ):
            self.window.load_cell_data()
        assert self.asked("warning") == ["Неверное имя листа: x"]
        assert self.names() == {1: "First"}
        assert self.window.current_file is None


class StarTests(MainWindowTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.record(1, "First")
        self.record(2, "Second", resistance=3)
        self.asked()

    def star(self, cell: int = 2) -> bool:
        return "*" in self.window.cell_widgets[cell - 1].number.text()

    def test_star_follows_edits_undo_and_parameters(self) -> None:
        assert not self.star()
        self.fill((3, 4), first=3)
        assert self.star()
        for _ in range(2):
            self.press(ShortcutId.UNDO)
        assert not self.star()
        self.window.planned_drift.setValue(0.5)
        assert self.star()
        self.window.planned_drift.setValue(0.45)
        assert not self.star()
        self.window.clean_rn()
        assert self.star()
        self.press(ShortcutId.UNDO)
        assert not self.star()

    def test_calculating_unchanged_data_gives_no_star(self) -> None:
        for mode in ("diameter", "area"):
            self.window.set_sample_size_input_mode(mode)
            self.window.calculate_results()
            assert not self.star()

    def test_cell_without_a_star_is_left_without_a_question(self) -> None:
        self.window.cell_widgets[0].showData()
        assert self.asked() == []
        assert self.window.active_cell_index == 1
        assert float(self.window.data_table.item(2, RESISTANCE).text()) == 2.5

    def test_cell_with_a_star_asks_first(self) -> None:
        self.fill((4, 5), first=2)
        self.answer(Buttons.No)
        self.window.cell_widgets[0].showData()
        assert self.asked() == [LOSS_QUESTION]
        assert self.window.active_cell_index == 2
        assert self.window.data_table.item(2, RESISTANCE).text() == "5"
        self.answer(Buttons.Yes)
        self.press(ShortcutId.NEXT_CELL)
        assert self.asked() == [LOSS_QUESTION]
        assert self.window.active_cell_index == 1
        assert not self.star()

    def test_data_of_no_cell_is_not_lost_silently(self) -> None:
        self.window.clean_all()
        self.window.cell_widgets[0].showData()
        assert self.asked() == []
        self.window.clean_all()
        self.fill((1, 16))
        self.window.cell_widgets[0].showData()
        assert self.asked() == [LOSS_QUESTION]

    def test_loaded_cells_have_no_star(self) -> None:
        path = self.saved_file()
        with self.choose_file(path):
            self.window.load_cell_data()
        self.asked()
        self.window._update_active_cell_star()
        assert not self.star(1)
        self.window.calculate_results()
        assert not self.star(1)
        self.press(ShortcutId.NEXT_CELL)
        assert self.asked() == []


class ShortcutTests(MainWindowTestCase):
    def test_next_cell_goes_round_the_recorded_ones(self) -> None:
        self.press(ShortcutId.NEXT_CELL)  # nothing recorded
        for cell in (1, 3, 4):
            self.record(cell, f"Cell {cell}")
        visited = []
        for _ in range(4):
            self.press(ShortcutId.NEXT_CELL)
            visited.append(self.window.active_cell_index)
        assert visited == [1, 3, 4, 1]

    def test_calculate_takes_the_number_being_typed(self) -> None:
        self.fill((1, 16), (2, 6.25), (4, 1))
        table = self.window.data_table
        table.setCurrentCell(2, RESISTANCE)
        table.editItem(table.item(2, RESISTANCE))
        editors = table.findChildren(QtWidgets.QLineEdit)
        editor = next(line for line in editors if line.isVisible())
        editor.selectAll()
        QtTest.QTest.keyClicks(editor, "2,5")
        keys = shortcut(ShortcutId.CALCULATE).sequences()[0][0]
        QtTest.QTest.keyClick(editor, keys.key(), keys.keyboardModifiers())
        self.process_events()
        assert table.item(2, RESISTANCE).text() == "2.5"
        assert not self.window.param_table.is_empty()

    def test_rewrite_active_cell(self) -> None:
        self.press(ShortcutId.REWRITE_CELL)
        assert len(self.asked("information")) == 1
        self.record(1, "First")
        self.fill((4, 3), first=2)
        self.window.calculate_results()
        with mock.patch.object(
            QtWidgets.QDialog,
            "exec",
            return_value=QtWidgets.QDialog.DialogCode.Accepted,
        ):
            self.press(ShortcutId.REWRITE_CELL)
        saved = self.window.repo.get(cell=1).initial_data
        values = [it.value for it in saved if (it.row, it.col) == (2, RESISTANCE)]
        assert values == [3.0]
        assert "*" not in self.window.cell_widgets[0].number.text()

    def test_rewriting_without_results_is_refused(self) -> None:
        self.record(1, "First")
        self.window.param_table.clear_all()
        self.window.cell_widgets[0].openRewriteDataDialog()
        assert len(self.asked("warning")) == 1
        assert self.window.repo.get(cell=1).rns

    def test_restore_plot_scale(self) -> None:
        self.record(1, "First")
        view = self.window.plot.getPlotItem().getViewBox()
        self.window.plot.setRange(xRange=(100, 101), yRange=(100, 101), padding=0)
        assert not any(view.autoRangeEnabled())
        self.press(ShortcutId.RESTORE_PLOT)
        assert all(view.autoRangeEnabled())
        (low, high), _ = self.window.plot.viewRange()
        assert low <= 1
        assert 4 <= high < 100


class CellNameTests(MainWindowTestCase):
    def test_names_are_suggested_from_the_previous_cell(self) -> None:
        self.record(1, "RQC-04-11")
        self.record(3, "RQC-05-21")
        with mock.patch(ASK_NAME, return_value=("", False)) as ask:
            for cell, suggestion in ((2, "RQC-04-"), (5, "RQC-05-")):
                self.window.cell_widgets[cell - 1].writeButton.click()
                assert ask.call_args.args[3] == suggestion
            self.window.cell_widgets[0].openRenameDialog()
            assert ask.call_args.args[3] == "RQC-04-"

    def test_typing_continues_the_suggestion(self) -> None:
        dialog = self.keep(
            NameDialog(
                self.window,
                "Запись",
                "Введите уникальное имя:",
                "RQC-04-",
            )
        )
        dialog.show()
        self.process_events()
        QtTest.QTest.keyClicks(dialog.findChild(QtWidgets.QLineEdit), "12")
        assert dialog.textValue() == "RQC-04-12"


class ImportTests(MainWindowTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.record(1, "First")
        self.record(2, "Second", resistance=3)
        self.path = self.saved_file()
        self.window.create_new()
        self.asked()

    def import_cell(self, target: int, position: int | None) -> None:
        """«Импорт из файла» in the menu of the target, then «Выбрать» on a card of the
        file.
        """

        def choose(dialog: CellImportDialog) -> int:
            if position is None:
                dialog.reject()
            else:
                dialog.cards[position].choose_button.click()
            return dialog.result()

        menu = self.window.cell_widgets[target - 1].create_context_menu()
        action = next(a for a in menu.actions() if a.text() == "Импорт из файла")
        with self.choose_file(self.path), mock.patch.object(
            CellImportDialog,
            "exec",
            choose,
        ):
            action.trigger()

    def test_empty_cell_offers_only_the_import(self) -> None:
        cell = self.window.cell_widgets[0]
        assert cell.contextMenuPolicy() == QtCore.Qt.ContextMenuPolicy.CustomContextMenu
        assert MenuTests.texts(cell.create_context_menu()) == ["Импорт из файла"]
        self.record(1, "First")
        expected = [
            "Показать данные",
            "Переименовать",
            "Перезаписать",
            "Импорт из файла",
            "Очистить",
        ]
        assert MenuTests.texts(cell.create_context_menu()) == expected

    def test_import_into_an_empty_cell(self) -> None:
        self.import_cell(target=5, position=1)
        assert self.names() == {5: "Second"}
        assert self.asked() == []
        cell = self.window.cell_widgets[4]
        assert cell.name.text() == "Second"
        assert cell.checkbox.isVisible()
        assert self.window.mean_rns.text() != "Средний RnS: --"
        cell.showData()
        assert float(self.window.data_table.item(2, RESISTANCE).text()) == 3
        assert self.window.current_file is None

    def test_cancelled_import_changes_nothing(self) -> None:
        self.import_cell(target=5, position=None)
        assert self.names() == {}

    def test_taken_name_gets_a_number(self) -> None:
        self.import_cell(target=1, position=0)
        self.import_cell(target=2, position=0)
        assert self.names() == {1: "First", 2: "First (2)"}

    def test_recorded_cell_is_replaced_after_a_question(self) -> None:
        self.record(1, "Mine")
        self.answer(Buttons.No)
        self.import_cell(target=1, position=1)
        assert self.names() == {1: "Mine"}
        self.answer(Buttons.Yes)
        self.asked()
        self.import_cell(target=1, position=1)
        assert self.asked() == ["Данные ячейки №1 будут заменены, продолжить?"]
        assert self.names() == {1: "Second"}
        # The replaced cell was open, so the tables show the new data.
        assert self.window.active_cell_index == 1
        assert float(self.window.data_table.item(2, RESISTANCE).text()) == 3


class SettingsTests(MainWindowTestCase):
    def test_column_widths_are_restored_in_the_next_run(self) -> None:
        for preset in ("normal", "large"):
            with self.subTest(preset=preset):
                self.window.scale_controller.set_preset(preset)
                widths = {NAME: 321, DIAMETER: 188, RESISTANCE: 93, SQUARE: 222}
                for column, width in widths.items():
                    self.window.data_table.setColumnWidth(column, width)
                self.window.close()
                self.window = self.create_window()
                table = self.window.data_table
                assert {c: table.columnWidth(c) for c in widths} == widths
        self.window.scale_controller.set_preset(ui_scale.DEFAULT_UI_SCALE)

    def test_settings_of_version_113_do_not_lock_the_columns(self) -> None:
        header = self.window.data_table.horizontalHeader()
        header.setSectionResizeMode(
            DIAMETER,
            QtWidgets.QHeaderView.ResizeMode.ResizeToContents,
        )
        settings = QtCore.QSettings()
        settings.setValue("DataTable/horizontal_header_state", header.saveState())
        self.window = self.create_window()
        self.window.data_table.setColumnWidth(DIAMETER, 188)
        assert self.window.data_table.columnWidth(DIAMETER) == 188
