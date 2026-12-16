import os
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl
from pyqtgraph import AxisItem
from pyqtgraph.exporters import ImageExporter, SVGExporter
from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from domain.constants import DataTableColumns, ParamTableColumns
from infrastructure.repository_memory import InMemoryCellRepository
from infrastructure.xlsx_io import XlsxCellIO
from ui import ui_scale
from ui.app import RnSApp
from ui.plotting_service import SCREEN_AXIS_LABEL_SIZE, SCREEN_LEGEND_TEXT_SIZE
from ui.theme import APPEARANCES, THEME_SETTINGS_KEY, Theme
from ui.widgets import TableWidgetItem

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

ASK_NAME = "ui.widgets.cell.ask_name"


class RealUiWorkflowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp_dir = None
        artifact_dir = os.environ.get("RNS_UI_ARTIFACT_DIR")
        if artifact_dir:
            cls.artifact_dir = Path(artifact_dir)
            cls.artifact_dir.mkdir(parents=True, exist_ok=True)
        else:
            cls.temp_dir = tempfile.TemporaryDirectory()
            cls.artifact_dir = Path(cls.temp_dir.name)

        QtCore.QCoreApplication.setOrganizationName("RnSAppTests")
        QtCore.QCoreApplication.setApplicationName("RealUiWorkflow")
        QtCore.QSettings.setDefaultFormat(QtCore.QSettings.Format.IniFormat)
        QtCore.QSettings.setPath(
            QtCore.QSettings.Format.IniFormat,
            QtCore.QSettings.Scope.UserScope,
            str(cls.artifact_dir / "settings"),
        )
        cls.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    @classmethod
    def tearDownClass(cls):
        if cls.temp_dir is not None:
            cls.temp_dir.cleanup()

    def setUp(self):
        QtCore.QSettings().clear()
        self.repo = InMemoryCellRepository()
        self.xlsx_io = XlsxCellIO()
        self.window = RnSApp(repo=self.repo, excel_io=self.xlsx_io)
        self.window.resize(1920, 1039)
        self.window.show()
        self.app.processEvents()

    def tearDown(self):
        self.window.close()
        self.window.deleteLater()
        QtWidgets.QApplication.sendPostedEvents(None, QtCore.QEvent.Type.DeferredDelete.value)
        self.app.processEvents()

    def select_exporter(self, kind: type) -> object:
        dialog = self.window.plot.scene().exportDialog
        dialog.updateItemList(select=self.window.plot.getPlotItem())
        formats = dialog.ui.formatList
        for row in range(formats.count()):
            if formats.item(row).expClass is kind:
                formats.setCurrentRow(row)
                dialog.selectBox.hide()  # as in exportClicked()
                return dialog.currentExporter
        raise AssertionError(f"Missing export format {kind}")

    def test_calculate_record_plot_export_and_save(self):
        assert self.window.planned_drift.value() == 0.45
        expected_slope = 0.05
        expected_intercept = 0.1
        for row, diameter in enumerate((1.0, 2.0, 4.0, 8.0)):
            transformed_y = expected_slope * diameter + expected_intercept
            resistance = 1.0 / transformed_y**2
            self.window.data_table.setItem(row, DataTableColumns.NAME.index, TableWidgetItem(f"Sample {row + 1}"))
            self.window.data_table.setItem(row, DataTableColumns.DIAMETER.index, TableWidgetItem(str(diameter)))
            self.window.data_table.setItem(
                row,
                DataTableColumns.RESISTANCE.index,
                TableWidgetItem(f"{resistance:.12f}"),
            )

        QtTest.QTest.mouseClick(self.window.result_button, QtCore.Qt.MouseButton.LeftButton)
        self.app.processEvents()
        slope = self.window.param_table.get_column_value(0, ParamTableColumns.SLOPE)
        intercept = self.window.param_table.get_column_value(0, ParamTableColumns.INTERCEPT)
        self.assertAlmostEqual(slope, expected_slope, places=9)
        self.assertAlmostEqual(intercept, expected_intercept, places=9)
        params = self.window.param_table
        planned_drift = params.get_column_value(0, ParamTableColumns.PLANNED_DRIFT)
        assert planned_drift == 0.45
        assert (self.artifact_dir / "01-calculated-layout.png").parent.exists()
        assert self.window.grab().save(str(self.artifact_dir / "01-calculated-layout.png"))

        cell = self.window.cell_widgets[0]
        long_name = "Ordinary integration cell with a long legend name"
        with mock.patch(ASK_NAME, return_value=(long_name, True)):
            QtTest.QTest.mouseClick(cell.writeButton, QtCore.Qt.MouseButton.LeftButton)
        self.app.processEvents()
        assert self.repo.get(cell=1) is not None
        assert cell.checkbox.isVisible()
        assert self.window.plot_data(1)
        cell.checkbox.click()
        self.app.processEvents()
        assert cell.checkbox.isChecked()
        assert self.window.grab().save(str(self.artifact_dir / "02-recorded-cell-and-legend.png"))

        plot_export = self.artifact_dir / "03-large-font-plot-export.png"
        exporter = self.select_exporter(ImageExporter)
        exporter.parameters()["width"] = 1800
        image = exporter.export(toBytes=True)
        assert image.save(str(plot_export))
        QtWidgets.QApplication.clipboard().setImage(image)
        assert not QtWidgets.QApplication.clipboard().image().isNull()
        QtWidgets.QApplication.clipboard().clear()
        assert plot_export.exists()
        assert plot_export.stat().st_size > 0

        xlsx_path = self.artifact_dir / "04-ordinary-fit.xlsx"
        grid_values = [
            (widget.name.text(), widget.drift.text(), widget.rns.text(), widget.rns_error.text())
            for widget in self.window.cell_widgets
        ]
        self.xlsx_io.save(str(xlsx_path), grid_values, self.repo)
        assert xlsx_path.exists()
        assert xlsx_path.stat().st_size > 0

    def test_calculation_uses_equal_influence_for_noisy_measurements(self) -> None:
        data = self.window.data_table
        params = self.window.param_table
        diameter_col = DataTableColumns.DIAMETER.index
        resistance_col = DataTableColumns.RESISTANCE.index
        measurements = zip((1, 2, 4, 8), (0.15, 0.2, 0.35, 0.48))
        for row, (diameter, y) in enumerate(measurements):
            data.setItem(row, diameter_col, TableWidgetItem(str(diameter)))
            data.setItem(row, resistance_col, TableWidgetItem(str(1 / y**2)))
        button = self.window.result_button
        QtTest.QTest.mouseClick(button, QtCore.Qt.MouseButton.LeftButton)
        self.app.processEvents()
        slope = params.get_column_value(0, ParamTableColumns.SLOPE)
        intercept = params.get_column_value(0, ParamTableColumns.INTERCEPT)
        assert abs(slope - 5.46 / 115) < 1e-12
        assert abs(intercept - (0.295 - (5.46 / 115) * 3.75)) < 1e-12

    def test_theme_switch_preserves_series_and_zoom(self) -> None:
        window = self.window
        table = window.data_table
        original_palette = self.app.palette()
        click = QtTest.QTest.mouseClick
        left_button = QtCore.Qt.MouseButton.LeftButton
        window._theme_actions[Theme.DARK].trigger()
        diameter_col = DataTableColumns.DIAMETER.index
        resistance_col = DataTableColumns.RESISTANCE.index
        samples = zip((1, 2, 4, 8), (0.15, 0.2, 0.35, 0.48))
        for row, (diameter, y) in enumerate(samples):
            for col, value in ((diameter_col, diameter), (resistance_col, 1 / y**2)):
                table.setCurrentCell(row, col)
                table.editItem(table.item(row, col))
                editors = table.findChildren(QtWidgets.QLineEdit)
                editor = next(widget for widget in editors if widget.isVisible())
                editor.selectAll()
                QtTest.QTest.keyClicks(editor, str(value))
                QtTest.QTest.keyClick(editor, QtCore.Qt.Key.Key_Return)
                self.app.processEvents()
                assert table.item(row, col).text() == str(value)
        window._theme_actions[Theme.DEFAULT].trigger()
        click(window.result_button, left_button)
        cell = window.cell_widgets[0]
        # A user can name a saved cell "Fit". It must not replace the current fit.
        with mock.patch(ASK_NAME, return_value=("Fit", True)):
            click(cell.writeButton, left_button)
        cell.checkbox.click()
        plot_item = window.plot.getPlotItem()
        series = plot_item.listDataItems()
        assert len(series) == 4
        error_item = table.item(2, DataTableColumns.RNS_ERROR.index)
        original_error = error_item.background().color()
        normal_item = table.item(12, DataTableColumns.NUMBER.index)
        original_dock_style = window.dock_manager.styleSheet()
        original_style = self.app.style().name()
        window.plot.setRange(xRange=(1, 6), yRange=(0.1, 0.5), padding=0)
        initial_range = window.plot.viewRange()
        axis = plot_item.getAxis("bottom")
        label = axis.labelText

        for theme in (Theme.DARK, Theme.LIGHT, Theme.DEFAULT):
            window._theme_actions[theme].trigger()
            self.app.processEvents()
            assert window.plot.viewRange() == initial_range
            assert plot_item.listDataItems() == series
            assert axis.labelText == label
            assert cell.checkbox.isChecked()
            assert QtCore.QSettings().value(THEME_SETTINGS_KEY) == theme.value
            background = window.plot.backgroundBrush().color()
            legend_label = plot_item.legend.items[0][1]
            legend_text = legend_label.item.document().begin().begin().fragment()
            legend_color = legend_text.charFormat().foreground().color()
            assert legend_color == axis.textPen().color()
            assert (background.lightness() < 128) == (theme is Theme.DARK)
            error_restored = error_item.background().color() == original_error
            assert error_restored == (theme is Theme.DEFAULT)
            if theme is not Theme.DEFAULT:
                assert normal_item.background().style() == QtCore.Qt.BrushStyle.NoBrush
                for item in series:
                    pen = item.opts["pen"]
                    color = pen.color() if pen else item.opts["symbolBrush"].color()
                    assert (color.lightness() > 128) == (theme is Theme.DARK)
            if theme is Theme.DARK:
                png = self.select_exporter(ImageExporter)
                image = png.export(toBytes=True)
                assert image.pixelColor(0, 0) == background
                assert image.save(str(self.artifact_dir / "theme-dark-export.png"))
                svg = self.select_exporter(SVGExporter)
                markup = svg.export(toBytes=True)
                assert f'fill="{background.name()}"'.encode() in markup
            screenshot = self.artifact_dir / f"theme-{theme.value}.png"
            assert window.grab().save(str(screenshot))

        assert window.dock_manager.styleSheet() == original_dock_style
        assert self.app.style().name() == original_style
        assert self.app.palette() == original_palette
        cell.checkbox.click()
        assert plot_item.listDataItems() == series[:2]

    def test_saved_theme_is_used_on_startup(self) -> None:
        settings = QtCore.QSettings()
        settings.setValue(THEME_SETTINGS_KEY, Theme.DARK.value)
        reopened = RnSApp(repo=self.repo, excel_io=self.xlsx_io)
        try:
            dark_window = self.app.palette().color(QtGui.QPalette.ColorRole.Window)
            assert dark_window.lightness() < 128
            assert reopened._theme_actions[Theme.DARK].isChecked()
            reopened.clean_all()
            assert reopened.plot.backgroundBrush().color().lightness() < 128
        finally:
            reopened.close()
            self.window.set_theme(Theme.DEFAULT)

    def test_identical_diameters_show_warning_and_allow_retry(self) -> None:
        data = self.window.data_table
        diameter_col = DataTableColumns.DIAMETER.index
        resistance_col = DataTableColumns.RESISTANCE.index
        button = self.window.result_button
        for row, resistance in enumerate((8, 4)):
            data.setItem(row, diameter_col, TableWidgetItem("1"))
            data.setItem(row, resistance_col, TableWidgetItem(str(resistance)))
        with mock.patch.object(QtWidgets.QMessageBox, "warning") as warning:
            QtTest.QTest.mouseClick(button, QtCore.Qt.MouseButton.LeftButton)
            assert warning.call_count == 1
        data.setItem(1, diameter_col, TableWidgetItem("2"))
        QtTest.QTest.mouseClick(button, QtCore.Qt.MouseButton.LeftButton)
        params = self.window.param_table
        assert params.get_column_value(0, ParamTableColumns.SLOPE) > 0

    def test_horizontal_fit_shows_warning_instead_of_dividing_by_zero(self) -> None:
        data = self.window.data_table
        diameter_col = DataTableColumns.DIAMETER.index
        resistance_col = DataTableColumns.RESISTANCE.index
        for row, diameter in enumerate((1, 2)):
            data.setItem(row, diameter_col, TableWidgetItem(str(diameter)))
            data.setItem(row, resistance_col, TableWidgetItem("4"))
        button = self.window.result_button
        with mock.patch.object(QtWidgets.QMessageBox, "warning") as warning:
            QtTest.QTest.mouseClick(button, QtCore.Qt.MouseButton.LeftButton)
            assert warning.call_count == 1

    def test_decimal_comma_rows_take_part_in_calculation(self) -> None:
        data = self.window.data_table
        resistance_col = DataTableColumns.RESISTANCE.index
        diameters = ("1", "2,0", "4", "8,0")
        for row, diameter in enumerate(diameters):
            resistance = f"{1.0 / (0.05 * float(diameter.replace(',', '.')) + 0.1) ** 2:.12f}"
            if row % 2:
                resistance = resistance.replace(".", ",")
            data.setItem(row, DataTableColumns.DIAMETER.index, TableWidgetItem(diameter))
            data.setItem(row, resistance_col, TableWidgetItem(resistance))
        with mock.patch.object(QtWidgets.QMessageBox, "warning") as warning:
            QtTest.QTest.mouseClick(self.window.result_button, QtCore.Qt.MouseButton.LeftButton)
        assert warning.call_count == 0
        assert data.item(1, DataTableColumns.DIAMETER.index).text() == "2.0"
        assert "," not in data.item(3, resistance_col).text()
        for row in range(len(diameters)):
            assert data.item(row, DataTableColumns.RN_SQRT.index).text()
            assert data.item(row, DataTableColumns.RNS.index).text()
        params = self.window.param_table
        assert abs(params.get_column_value(0, ParamTableColumns.SLOPE) - 0.05) < 1e-9
        assert abs(params.get_column_value(0, ParamTableColumns.INTERCEPT) - 0.1) < 1e-9

    def test_decimal_comma_in_area_mode_updates_diameter(self) -> None:
        data = self.window.data_table
        self.window.set_sample_size_input_mode("area", save=False)
        for row, (area, resistance) in enumerate((("0,785398", "16"), ("3,141593", "6.25"))):
            data.setItem(row, DataTableColumns.SAMPLE_AREA.index, TableWidgetItem(area))
            data.setItem(row, DataTableColumns.RESISTANCE.index, TableWidgetItem(resistance))
        with mock.patch.object(QtWidgets.QMessageBox, "warning") as warning:
            QtTest.QTest.mouseClick(self.window.result_button, QtCore.Qt.MouseButton.LeftButton)
        assert warning.call_count == 0
        assert data.item(0, DataTableColumns.SAMPLE_AREA.index).text() == "0.785398"
        assert abs(float(data.item(1, DataTableColumns.DIAMETER.index).text()) - 2.0) < 1e-5

    def test_unreadable_numbers_stop_calculation_with_sample_numbers(self) -> None:
        data = self.window.data_table
        rows = (("1", "16"), ("2,5,0", "9"), ("3", "4"), ("4", "1.2,3"))
        for row, (diameter, resistance) in enumerate(rows):
            data.setItem(row, DataTableColumns.DIAMETER.index, TableWidgetItem(diameter))
            data.setItem(row, DataTableColumns.RESISTANCE.index, TableWidgetItem(resistance))
        with mock.patch.object(QtWidgets.QMessageBox, "warning") as warning:
            QtTest.QTest.mouseClick(self.window.result_button, QtCore.Qt.MouseButton.LeftButton)
        assert warning.call_count == 1
        assert warning.call_args.args[2] == "Проверьте диаметр образца 2\nПроверьте сопротивление образца 4"
        assert self.window.param_table.get_column_value(0, ParamTableColumns.SLOPE) is None
        assert data.get_column_value(0, DataTableColumns.RN_SQRT) is None

    def _calculate_three_samples(self) -> None:
        data = self.window.data_table
        for row, (diameter, resistance) in enumerate((("1", "16"), ("2", "6.25"), ("4", "2.5"))):
            data.setItem(row, DataTableColumns.DIAMETER.index, TableWidgetItem(diameter))
            data.setItem(row, DataTableColumns.RESISTANCE.index, TableWidgetItem(resistance))
        with mock.patch.object(QtWidgets.QMessageBox, "warning") as warning:
            QtTest.QTest.mouseClick(self.window.result_button, QtCore.Qt.MouseButton.LeftButton)
        assert warning.call_count == 0

    def test_cell_records_decimal_comma_typed_after_calculation(self) -> None:
        self._calculate_three_samples()
        data = self.window.data_table
        data.setItem(2, DataTableColumns.RESISTANCE.index, TableWidgetItem("2,5"))
        cell = self.window.cell_widgets[0]
        with (
            mock.patch(ASK_NAME, return_value=("A", True)),
            mock.patch.object(QtWidgets.QMessageBox, "warning") as warning,
        ):
            QtTest.QTest.mouseClick(cell.writeButton, QtCore.Qt.MouseButton.LeftButton)
        assert warning.call_count == 0
        assert self.repo.get(cell=1) is not None
        assert data.item(2, DataTableColumns.RESISTANCE.index).text() == "2.5"
        assert not cell.writeButton.isVisible()

    def test_cell_write_refuses_unreadable_number_typed_after_calculation(self) -> None:
        self._calculate_three_samples()
        self.window.data_table.setItem(1, DataTableColumns.DIAMETER.index, TableWidgetItem("2,,0"))
        cell = self.window.cell_widgets[0]
        with (
            mock.patch(ASK_NAME, return_value=("A", True)) as get_text,
            mock.patch.object(QtWidgets.QMessageBox, "warning") as warning,
        ):
            QtTest.QTest.mouseClick(cell.writeButton, QtCore.Qt.MouseButton.LeftButton)
        assert warning.call_count == 1
        assert warning.call_args.args[2] == "Проверьте диаметр образца 2"
        get_text.assert_not_called()
        assert self.repo.get(cell=1) is None
        assert cell.writeButton.isVisible()

    def _cell_grid_position(self, window: RnSApp, widget: QtWidgets.QWidget) -> tuple[int, int]:
        layout = window.cell_grid.layout()
        row, column, _, _ = layout.getItemPosition(layout.indexOf(widget))
        return row, column

    def _assert_add_button_under_the_cells(self, window: RnSApp, row: int) -> None:
        layout = window.cell_grid.layout()
        position = layout.getItemPosition(layout.indexOf(window.cell_grid.add_button))
        assert position == (row, 0, 1, 3)  # as wide as the three cells

    def _click_add_cells(self) -> None:
        QtTest.QTest.mouseClick(self.window.cell_grid.add_button, QtCore.Qt.MouseButton.LeftButton)
        self.app.processEvents()

    def test_cell_block_starts_with_two_rows_of_three_cells(self) -> None:
        cells = self.window.cell_widgets
        add_button = self.window.cell_grid.add_button
        assert [cell.index for cell in cells] == [1, 2, 3, 4, 5, 6]
        positions = [self._cell_grid_position(self.window, cell) for cell in cells]
        assert positions == [(0, 0), (0, 1), (0, 2), (1, 0), (1, 1), (1, 2)]
        assert add_button.text() == "+"
        assert add_button.isVisible()
        self._assert_add_button_under_the_cells(self.window, row=2)

    def test_add_cells_button_adds_a_themed_row_after_the_last_cell(self) -> None:
        self.window.set_theme(Theme.DARK)
        try:
            self._click_add_cells()
            cells = self.window.cell_widgets
            assert [cell.index for cell in cells] == list(range(1, 10))
            new_cells = cells[6:]
            assert [self._cell_grid_position(self.window, cell) for cell in new_cells] == [(2, 0), (2, 1), (2, 2)]
            self._assert_add_button_under_the_cells(self.window, row=3)
            for cell in new_cells:
                assert cell.isVisible()
                assert cell.writeButton.isVisible()
                assert not cell.checkbox.isVisible()
                assert cell.number.text() == f"№{cell.index}"
            new_cells[0].set_active(True)
            assert APPEARANCES[Theme.DARK].active_cell in new_cells[0].styleSheet()
            new_cells[0].set_active(False)
            assert self.window.grab().save(str(self.artifact_dir / "05-cell-block-added-row.png"))

            self._click_add_cells()
            assert len(self.window.cell_widgets) == 12
            assert self._cell_grid_position(self.window, self.window.cell_widgets[-1]) == (3, 2)
            self._assert_add_button_under_the_cells(self.window, row=4)
        finally:
            self.window.set_theme(Theme.DEFAULT)

    def test_added_cell_records_and_survives_xlsx_round_trip(self) -> None:
        self._calculate_three_samples()
        self._click_add_cells()
        cell = self.window.cell_widgets[7]
        assert cell.index == 8
        with (
            mock.patch(ASK_NAME, return_value=("Eighth", True)),
            mock.patch.object(QtWidgets.QMessageBox, "warning") as warning,
        ):
            QtTest.QTest.mouseClick(cell.writeButton, QtCore.Qt.MouseButton.LeftButton)
        self.app.processEvents()
        warning.assert_not_called()
        assert self.repo.get(cell=8).name == "Eighth"
        assert cell.name.text() == "Eighth"
        assert not cell.writeButton.isVisible()
        assert cell.rns.text().startswith("RnS: ")
        assert cell.contextMenuPolicy() == QtCore.Qt.ContextMenuPolicy.CustomContextMenu
        assert self.window.active_cell_index == 8
        assert self.window.mean_rns.text() != "Средний RnS: --"
        cell.checkbox.click()
        self.app.processEvents()
        assert cell.checkbox.isChecked()

        QtTest.QTest.mouseClick(self.window.clean_all_button, QtCore.Qt.MouseButton.LeftButton)
        self.app.processEvents()
        assert len(self.window.cell_widgets) == 9
        assert not cell.checkbox.isChecked()

        xlsx_path = self.artifact_dir / "06-cell-beyond-initial-grid.xlsx"
        with mock.patch.object(QtWidgets.QFileDialog, "getSaveFileName", return_value=(str(xlsx_path), "")):
            QtTest.QTest.mouseClick(self.window.cell_save_button, QtCore.Qt.MouseButton.LeftButton)
        summary = openpyxl.load_workbook(xlsx_path)["Cells data"]
        assert summary.max_column == 3
        assert [summary.cell(row=9, column=col).value for col in (1, 2, 3)] == [None, "Eighth", None]

        with mock.patch.object(QtWidgets.QMessageBox, "question", return_value=QtWidgets.QMessageBox.Yes):
            cell.openClearDataDialog()
        assert self.repo.get(cell=8) is None
        assert len(self.window.cell_widgets) == 9
        assert cell.writeButton.isVisible()

        reopened = RnSApp(repo=InMemoryCellRepository(), excel_io=XlsxCellIO())
        try:
            assert len(reopened.cell_widgets) == 6
            with (
                mock.patch.object(QtWidgets.QMessageBox, "question", return_value=QtWidgets.QMessageBox.Yes),
                mock.patch.object(QtWidgets.QFileDialog, "getOpenFileName", return_value=(str(xlsx_path), "")),
                mock.patch.object(QtWidgets.QMessageBox, "information") as information,
                mock.patch.object(QtWidgets.QMessageBox, "warning") as load_warning,
                mock.patch.object(QtWidgets.QMessageBox, "critical") as critical,
            ):
                reopened.load_cell_data()
            critical.assert_not_called()
            load_warning.assert_not_called()
            assert information.call_count == 1
            restored = reopened.cell_widgets
            assert [widget.index for widget in restored] == list(range(1, 10))
            assert [widget.name.text() for widget in restored] == ["", "", "", "", "", "", "", "Eighth", ""]
            assert restored[7].drift.text().startswith("Уход: ")
            assert reopened.repo.get(cell=8).name == "Eighth"
            assert reopened.active_cell_index == 8
            assert self._cell_grid_position(reopened, restored[7]) == (2, 1)
            self._assert_add_button_under_the_cells(reopened, row=3)
        finally:
            reopened.close()
            reopened.deleteLater()

    # ----- Toolbar order and interface scale (#19) -----

    def _toolbar_texts(self) -> list[str]:
        toolbar = next(bar for bar in self.window.findChildren(QtWidgets.QToolBar) if bar.windowTitle() == "Вид")
        return [
            toolbar.widgetForAction(action).text()
            for action in toolbar.actions()
            if action.isVisible() and not action.isSeparator()
        ]

    def _scale_action(self, text: str, menu: QtWidgets.QMenu | None = None) -> QtGui.QAction:
        menu = menu if menu is not None else self.window.scale_controller.menu
        return next(action for action in menu.actions() if action.text() == text)

    def _restore_normal_scale(self) -> None:
        """Fonts are process-wide: leave the next tests at «Обычный» with every area at 100 %."""
        controller = self.window.scale_controller
        for area in ui_scale.UI_SCALE_AREAS:
            controller.set_area(area, 1.0)
        controller.set_preset(ui_scale.DEFAULT_UI_SCALE)
        controller.apply()
        self.app.processEvents()
        assert QtWidgets.QApplication.font().pointSizeF() == ui_scale.base_point_size()

    def test_toolbar_puts_functional_buttons_first_and_appearance_last(self) -> None:
        assert self._toolbar_texts() == [
            "Файл",
            "Ввод: Диаметр",
            "Шаблон",
            "Виджеты",
            "Масштаб",
            "Тема",
        ]
        controller = self.window.scale_controller
        assert controller.button.menu() is controller.menu
        assert controller.button.popupMode() == QtWidgets.QToolButton.ToolButtonPopupMode.InstantPopup
        entries = [action.text() for action in controller.menu.actions() if not action.isSeparator()]
        assert entries == [
            "Мелкий (90%)",
            "Обычный (100%)",
            "Крупный (125%)",
            "Максимальный (150%)",
            "Крупнее",
            "Мельче",
            "Обычный размер",
            "Таблицы",
            "График",
        ]
        for area in ("Таблицы", "График"):
            factors = [action.text() for action in self._scale_action(area).menu().actions()]
            assert factors == ["100%", "125%", "150%", "175%", "200%"]
        assert controller.menu.preset_actions["normal"].isChecked()

    def test_scale_preset_resizes_fonts_is_saved_and_ctrl_0_restores(self) -> None:
        controller = self.window.scale_controller
        base = ui_scale.base_point_size()
        button_size = controller.button.font().pointSizeF()
        assert QtWidgets.QApplication.font().pointSizeF() == base
        larger = self._scale_action("Крупнее")
        smaller = self._scale_action("Мельче")
        normal = self._scale_action("Обычный размер")
        try:
            self._scale_action("Крупный (125%)").trigger()
            self.app.processEvents()
            assert QtWidgets.QApplication.font().pointSizeF() == round(base * 1.25, 1)
            assert controller.button.font().pointSizeF() > button_size
            assert controller.scale.preset == "large"
            assert controller.menu.preset_actions["large"].isChecked()
            assert QtCore.QSettings().value(ui_scale.SETTINGS_PRESET_KEY) == "large"

            application_shortcut = QtCore.Qt.ShortcutContext.ApplicationShortcut
            for action, keys in ((larger, ("Ctrl+=", "Ctrl++")), (smaller, ("Ctrl+-",)), (normal, ("Ctrl+0",))):
                assert action.shortcuts() == [QtGui.QKeySequence(key) for key in keys]
                assert action.shortcutContext() == application_shortcut
                assert action in self.window.actions()
            normal.trigger()
            self.app.processEvents()
            assert QtWidgets.QApplication.font().pointSizeF() == base
            assert controller.button.font().pointSizeF() == button_size
            assert QtCore.QSettings().value(ui_scale.SETTINGS_PRESET_KEY) == "normal"
            assert controller.menu.preset_actions["normal"].isChecked()

            for _ in range(3):
                larger.trigger()
            assert controller.scale.preset == "max"
            assert QtWidgets.QApplication.font().pointSizeF() == round(base * 1.5, 1)
            smaller.trigger()
            assert controller.scale.preset == "large"
        finally:
            self._restore_normal_scale()
        assert controller.button.font().pointSizeF() == button_size

    def test_theme_switch_keeps_interface_scale(self) -> None:
        controller = self.window.scale_controller
        base = ui_scale.base_point_size()
        tool_button_base = ui_scale.base_class_point_sizes().get("QToolButton", base)
        try:
            self._scale_action("Крупный (125%)").trigger()
            self.app.processEvents()
            button_size = controller.button.font().pointSizeF()
            for theme in (Theme.DARK, Theme.LIGHT, Theme.DEFAULT):
                self.window._theme_actions[theme].trigger()
                self.app.processEvents()
                assert QtWidgets.QApplication.font().pointSizeF() == round(base * 1.25, 1)
                assert QtWidgets.QApplication.font("QToolButton").pointSizeF() == round(tool_button_base * 1.25, 1)
                assert controller.button.font().pointSizeF() == button_size
                assert controller.scale.preset == "large"
                assert controller.menu.preset_actions["large"].isChecked()
        finally:
            self.window.set_theme(Theme.DEFAULT)
            self._restore_normal_scale()

    def test_plot_area_scale_enlarges_axis_labels_and_keeps_the_view(self) -> None:
        plot_item = self.window.plot.getPlotItem()
        axis = plot_item.getAxis("bottom")
        label = axis.labelText
        assert axis.labelStyle["font-size"] == SCREEN_AXIS_LABEL_SIZE
        tick_size = axis.style["tickFont"].pointSize()
        table_size = self.window.data_table.font().pointSizeF()
        self.window.plot.setRange(xRange=(1, 6), yRange=(0.1, 0.5), padding=0)
        view = self.window.plot.viewRange()
        try:
            self._scale_action("150%", self._scale_action("График").menu()).trigger()
            self.app.processEvents()
            assert axis.labelStyle["font-size"] == ui_scale.scale_css_size(SCREEN_AXIS_LABEL_SIZE, 1.5)
            assert axis.style["tickFont"].pointSize() == round(tick_size * 1.5)
            assert plot_item.legend.labelTextSize() == ui_scale.scale_css_size(SCREEN_LEGEND_TEXT_SIZE, 1.5)
            assert axis.labelText == label
            assert self.window.plot.viewRange() == view
            assert self.window.data_table.font().pointSizeF() == table_size
            assert float(QtCore.QSettings().value(ui_scale.SETTINGS_AREA_KEY.format("plot"))) == 1.5
            assert self.window.scale_controller.menu.area_actions[("plot", 1.5)].isChecked()

            # The area factor works on top of the preset and survives «Очистить таблицы».
            self._scale_action("Крупный (125%)").trigger()
            expected = ui_scale.scale_css_size(SCREEN_AXIS_LABEL_SIZE, 1.25 * 1.5)
            assert axis.labelStyle["font-size"] == expected
            self.window.clean_all()
            self.app.processEvents()
            assert axis.labelStyle["font-size"] == expected
        finally:
            self._restore_normal_scale()
        assert axis.labelStyle["font-size"] == SCREEN_AXIS_LABEL_SIZE
        assert axis.style["tickFont"].pointSize() == tick_size

    def test_tables_area_scale_enlarges_cells_and_keeps_a_bold_header(self) -> None:
        data, params = self.window.data_table, self.window.param_table
        header = data.horizontalHeader()
        name_column = DataTableColumns.NAME.index
        name_width = dict(type(data).FIXED_COLUMN_WIDTHS)[DataTableColumns.NAME]
        assert data.columnWidth(name_column) == name_width
        params_height = params.maximumHeight()
        try:
            self._scale_action("200%", self._scale_action("Таблицы").menu()).trigger()
            self.app.processEvents()
            assert data.font().pointSizeF() == round(ui_scale.natural_point_size(data) * 2, 1)
            assert params.font().pointSizeF() == round(ui_scale.natural_point_size(params) * 2, 1)
            assert header.font().bold()
            assert header.viewport().font().bold()  # sections are painted with the viewport's font
            assert header.font().pointSizeF() == round(ui_scale.natural_point_size(header) * 2, 1)
            assert data.rowHeight(0) >= QtGui.QFontMetrics(data.font()).height()
            assert data.columnWidth(name_column) == name_width * 2
            assert params.maximumHeight() > params_height
            assert self.window.plot.getPlotItem().getAxis("bottom").labelStyle["font-size"] == SCREEN_AXIS_LABEL_SIZE
        finally:
            self._restore_normal_scale()
        assert data.font().pointSizeF() == round(ui_scale.natural_point_size(data), 1)
        assert header.font().bold()
        assert header.viewport().font().bold()
        assert data.columnWidth(name_column) == name_width

    def test_saved_scale_is_applied_on_startup(self) -> None:
        settings = QtCore.QSettings()
        settings.setValue(ui_scale.SETTINGS_PRESET_KEY, "large")
        settings.setValue(ui_scale.SETTINGS_AREA_KEY.format("plot"), 1.5)
        reopened = RnSApp(repo=self.repo, excel_io=self.xlsx_io)
        try:
            assert QtWidgets.QApplication.font().pointSizeF() == round(ui_scale.base_point_size() * 1.25, 1)
            assert reopened.scale_controller.menu.preset_actions["large"].isChecked()
            assert reopened.scale_controller.menu.area_actions[("plot", 1.5)].isChecked()
            axis = reopened.plot.getPlotItem().getAxis("bottom")
            assert axis.labelStyle["font-size"] == ui_scale.scale_css_size(SCREEN_AXIS_LABEL_SIZE, 1.25 * 1.5)
        finally:
            reopened.close()
            reopened.deleteLater()
            self._restore_normal_scale()

    @staticmethod
    def _axis_label_fits(axis: AxisItem) -> bool:
        """The rotated label ends inside the 0.8 of its height pyqtgraph reserves (it starts 5 px outside)."""
        margin = axis.label.document().documentMargin()
        height = axis.label.boundingRect().height()
        return -5 + margin + (height - 2 * margin) <= 0.8 * height + 0.5

    def test_large_plot_label_keeps_clear_of_ticks_and_follows_scale_after_export(self) -> None:
        plot_service = self.window.plot_service
        axis = self.window.plot.getPlotItem().getAxis("left")
        controller = self.window.scale_controller
        try:
            with plot_service.export_font_profile():
                self.app.processEvents()
            width_after_export = axis.width()
            controller.set_preset("max")
            controller.set_area("plot", 2.0)
            self.app.processEvents()
            assert self._axis_label_fits(axis)
            assert axis.fixedWidth is None
            assert axis.width() > width_after_export
        finally:
            self._restore_normal_scale()
        assert self._axis_label_fits(axis)


if __name__ == "__main__":
    unittest.main()
