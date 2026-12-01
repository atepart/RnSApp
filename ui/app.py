import contextlib
import logging
import os

import numpy as np
import pyqtgraph as pg
from PySide6 import QtCore, QtWidgets
from PySide6.QtCore import QSettings
from PySide6.QtGui import QAction, QActionGroup, QDesktopServices, QIcon
from PySide6.QtWidgets import QApplication
from PySide6QtAds import CDockManager, CDockWidget, DockWidgetArea

from application.calculations import CalculationService
from application.sample_inputs import check_sample_inputs, describe_invalid_inputs
from application.version import REPO_SLUG, __version__
from domain.constants import DataTableColumns, ParamTableColumns
from domain.ports import CellDataIO
from infrastructure.repository_memory import InMemoryCellRepository
from infrastructure.template_io import load_template, save_template
from infrastructure.xlsx_io import XlsxCellIO
from ui import theme as appearance_settings
from ui.plotting_service import PlotService
from ui.scale_menu import ScaleController
from ui.theme import Theme
from ui.update_dialogs import FetchReleasesWorker, ReleasePickerDialog
from ui.widgets import CellGrid, CellWidget, DataTable, ParamTable
from ui.widgets.tables.sample_inputs import apply_input_corrections, read_sample_inputs

logger = logging.getLogger(__name__)


class RnSApp(QtWidgets.QMainWindow):
    def __init__(self, repo: InMemoryCellRepository | None = None, excel_io: CellDataIO | None = None) -> None:
        super(RnSApp, self).__init__()
        self.setWindowTitle(f"RnSApp — {__version__}")
        self.setGeometry(100, 100, 1400, 900)
        # Keep references to background workers/threads to prevent GC-related crashes
        self._update_fetch_thread = None
        self._update_fetch_worker = None
        self._update_fetch_timer = None
        self._update_spinner = None

        self.setWindowIcon(QIcon("./assets/rns-logo-alt.ico"))
        # Interface scale (#19): the saved preset sets the application font before the widgets are built.
        self.scale_controller = ScaleController(self)
        # Табличка с данными без заголовка-лейбла
        self.data_table = DataTable(rows=80)

        self.plot = pg.PlotWidget()

        # Таблица с расчетом без заголовка-лейбла
        self.param_table = ParamTable()

        # Контейнер действий без рамки группы
        self.actions_group = QtWidgets.QWidget()
        self.actions_layout = QtWidgets.QHBoxLayout()
        self.actions_layout.setContentsMargins(0, 0, 0, 0)
        self.actions_layout.setSpacing(6)

        self.result_button = QtWidgets.QPushButton("Рассчитать")
        self.result_button.setToolTip("Произвести расчеты")
        self.result_button.clicked.connect(self.calculate_results)

        self.clean_rn_button = QtWidgets.QPushButton("Очистить Rn")
        self.clean_rn_button.setToolTip("Очистить стоблец Rn и таблицу с расчетом")
        self.clean_rn_button.clicked.connect(self.clean_rn)

        self.clean_all_button = QtWidgets.QPushButton("Очистить таблицы")
        self.clean_all_button.setToolTip("Очистить график и таблицы с даными и расчетом")
        self.clean_all_button.clicked.connect(self.clean_all)

        self.open_template_button = QtWidgets.QPushButton("Открыть шаблон")
        self.open_template_button.setToolTip("Загрузить шаблон данных (имена, диаметры, площади)")
        self.open_template_button.clicked.connect(self.open_template)

        self.btn_load_cell_data = QtWidgets.QPushButton("Открыть файл")
        self.btn_load_cell_data.setToolTip("Открыть данные из xlsx файла")
        self.btn_load_cell_data.clicked.connect(self.load_cell_data)

        self.cell_save_button = QtWidgets.QPushButton("Сохранить")
        self.cell_save_button.setToolTip("Сохранить записанные данные с RnS")
        self.cell_save_button.clicked.connect(self.save_cell_data)

        action_buttons = (
            self.result_button,
            self.clean_rn_button,
            self.clean_all_button,
            self.open_template_button,
            self.btn_load_cell_data,
            self.cell_save_button,
        )
        for btn in action_buttons:
            btn.setSizePolicy(QtWidgets.QSizePolicy.Policy.Expanding, QtWidgets.QSizePolicy.Policy.Fixed)
            self.actions_layout.addWidget(btn)
        self.actions_group.setLayout(self.actions_layout)

        # Поля параметров ввода как аккуратные лейблы + спинбоксы
        self.rn_consistent = QtWidgets.QDoubleSpinBox(self)
        self.rn_consistent.setRange(0, 200)
        self.rn_consistent.setDecimals(2)
        self.rn_consistent.setValue(0)
        self.rn_consistent.setSuffix(" Ω")

        self.allowed_error = QtWidgets.QDoubleSpinBox(self)
        self.allowed_error.setRange(0, 100)
        self.allowed_error.setDecimals(2)
        self.allowed_error.setValue(2.5)
        self.allowed_error.setSuffix(" %")

        planned_hint = "Разница между вводимым и желаемым диаметрами"
        self.planned_drift = QtWidgets.QDoubleSpinBox(self)
        self.planned_drift.setDecimals(3)
        self.planned_drift.setRange(0, 100000)
        self.planned_drift.setValue(0.45)
        self.planned_drift.setToolTip(planned_hint)
        self.planned_drift.setSuffix(" μm")

        # Площади (S1-S3) и диаметры (D1-D3)
        self.s_custom1 = QtWidgets.QDoubleSpinBox(self)
        self.s_custom1.setDecimals(3)
        self.s_custom1.setRange(0, 100000)
        self.s_custom1.setValue(1.0)
        self.s_custom1.setSuffix(" μm²")
        self.s_custom2 = QtWidgets.QDoubleSpinBox(self)
        self.s_custom2.setDecimals(3)
        self.s_custom2.setRange(0, 100000)
        self.s_custom2.setValue(1.0)
        self.s_custom2.setSuffix(" μm²")
        self.s_custom3 = QtWidgets.QDoubleSpinBox(self)
        self.s_custom3.setDecimals(3)
        self.s_custom3.setRange(0, 100000)
        self.s_custom3.setValue(1.0)
        self.s_custom3.setSuffix(" μm²")

        # Контейнер без заголовка; сами ячейки остаются группами
        self.cell_group = QtWidgets.QWidget()
        self.cell_v_layout = QtWidgets.QVBoxLayout()
        self.cell_h_layout = QtWidgets.QHBoxLayout()
        self.cell_grid = CellGrid(
            lambda parent, number: CellWidget(parent, number, self.param_table, self),
            self.cell_group,
        )

        self.mean_drift = QtWidgets.QLabel("Средний уход: --", self)
        self.mean_rns = QtWidgets.QLabel("Средний RnS: --", self)

        self.cell_h_layout.addWidget(self.mean_drift)
        self.cell_h_layout.addWidget(self.mean_rns)
        self.cell_h_layout.addStretch(1)

        self.cell_v_layout.addWidget(self.cell_grid)
        self.cell_v_layout.addLayout(self.cell_h_layout)
        self.cell_group.setLayout(self.cell_v_layout)

        self._configure_dock_manager_features()

        self.dock_manager = CDockManager(self)
        self._native_dock_stylesheet = self.dock_manager.styleSheet()

        data_container = QtWidgets.QWidget(self)
        data_layout = QtWidgets.QVBoxLayout()
        data_layout.setContentsMargins(6, 6, 6, 6)
        data_layout.setSpacing(6)
        data_layout.addWidget(self.data_table)
        data_container.setLayout(data_layout)
        self.data_dock = CDockWidget("Данные")
        self.data_dock.setWidget(data_container)

        # Объединенные параметры ввода + действия
        inputs_container = QtWidgets.QWidget(self)
        inputs_layout = QtWidgets.QVBoxLayout()
        inputs_layout.setContentsMargins(6, 6, 6, 6)
        inputs_layout.setSpacing(6)

        def add_action_labeled(
            layout: QtWidgets.QHBoxLayout, label: str, widget: QtWidgets.QWidget, tooltip: str | None = None
        ):
            lbl = QtWidgets.QLabel(label)
            if tooltip:
                lbl.setToolTip(tooltip)
                widget.setToolTip(tooltip)
            widget.setMinimumWidth(120)
            widget.setSizePolicy(QtWidgets.QSizePolicy.Policy.Expanding, QtWidgets.QSizePolicy.Policy.Fixed)
            layout.addWidget(lbl)
            layout.addWidget(widget, 1)

        inputs_row = QtWidgets.QHBoxLayout()
        inputs_row.setContentsMargins(0, 0, 0, 0)
        inputs_row.setSpacing(8)
        add_action_labeled(inputs_row, "Допустимое отклонение:", self.allowed_error)
        add_action_labeled(inputs_row, "Последовательное R:", self.rn_consistent)
        inputs_row.addStretch(1)

        inputs_layout.addLayout(inputs_row)
        inputs_layout.addStretch(1)
        inputs_layout.addWidget(self.actions_group)
        inputs_container.setLayout(inputs_layout)
        self.inputs_dock = CDockWidget("Действия")
        self.inputs_dock.setWidget(inputs_container)

        area_calc_container = QtWidgets.QWidget(self)
        area_calc_layout = QtWidgets.QHBoxLayout()
        area_calc_layout.setContentsMargins(6, 6, 6, 6)
        area_calc_layout.setSpacing(8)

        def add_inline_labeled(
            layout: QtWidgets.QHBoxLayout, label: str, widget: QtWidgets.QWidget, tooltip: str | None = None
        ):
            lbl = QtWidgets.QLabel(label)
            if tooltip:
                lbl.setToolTip(tooltip)
                widget.setToolTip(tooltip)
            widget.setSizePolicy(QtWidgets.QSizePolicy.Policy.Fixed, QtWidgets.QSizePolicy.Policy.Fixed)
            layout.addWidget(lbl)
            layout.addWidget(widget)

        add_inline_labeled(area_calc_layout, "Заложенный уход:", self.planned_drift, planned_hint)
        add_inline_labeled(area_calc_layout, "Заданная площадь S1 (μm²):", self.s_custom1)
        add_inline_labeled(area_calc_layout, "Заданная площадь S2 (μm²):", self.s_custom2)
        add_inline_labeled(area_calc_layout, "Заданная площадь S3 (μm²):", self.s_custom3)
        area_calc_layout.addStretch(1)
        area_calc_container.setLayout(area_calc_layout)
        area_calc_container.setSizePolicy(QtWidgets.QSizePolicy.Policy.Preferred, QtWidgets.QSizePolicy.Policy.Fixed)
        self.area_calc_dock = CDockWidget("Расчёт площади")
        self.area_calc_dock.setWidget(area_calc_container)

        calc_container = QtWidgets.QWidget(self)
        calc_layout = QtWidgets.QVBoxLayout()
        calc_layout.setContentsMargins(6, 6, 6, 6)
        calc_layout.setSpacing(6)
        calc_layout.addWidget(self.param_table)
        calc_layout.addStretch(1)
        calc_container.setLayout(calc_layout)
        self.calc_dock = CDockWidget("Расчет")
        self.calc_dock.setWidget(calc_container)

        self.plot_dock = CDockWidget("График")
        self.plot_dock.setWidget(self.plot)

        cells_container = QtWidgets.QWidget(self)
        cells_container_layout = QtWidgets.QVBoxLayout()
        cells_container_layout.setContentsMargins(6, 6, 6, 6)
        cells_container_layout.setSpacing(6)
        cells_container_layout.addWidget(self.cell_group)
        cells_container_layout.addStretch(1)
        cells_container.setLayout(cells_container_layout)
        self.cells_dock = CDockWidget("Запись")
        self.cells_dock.setWidget(cells_container)

        left_area = self.dock_manager.addDockWidget(DockWidgetArea.LeftDockWidgetArea, self.data_dock)
        self.dock_manager.addDockWidget(DockWidgetArea.BottomDockWidgetArea, self.cells_dock, left_area)

        right_area = self.dock_manager.addDockWidget(DockWidgetArea.RightDockWidgetArea, self.plot_dock)
        bottom_right_area = self.dock_manager.addDockWidget(
            DockWidgetArea.BottomDockWidgetArea, self.calc_dock, right_area
        )
        self.dock_manager.addDockWidget(DockWidgetArea.BottomDockWidgetArea, self.area_calc_dock, bottom_right_area)
        self.dock_manager.addDockWidget(DockWidgetArea.RightDockWidgetArea, self.inputs_dock, bottom_right_area)

        self.dock_widgets = (
            self.data_dock,
            self.inputs_dock,
            self.area_calc_dock,
            self.calc_dock,
            self.plot_dock,
            self.cells_dock,
        )
        for dock in self.dock_widgets:
            try:
                feats = dock.features()
                feats |= CDockWidget.DockWidgetFeature.DockWidgetClosable
                feats &= ~CDockWidget.DockWidgetFeature.DockWidgetFloatable
                feats &= ~CDockWidget.DockWidgetFeature.DockWidgetPinnable
                dock.setFeatures(feats)
            except Exception:
                pass

        self._apply_default_dock_sizes()

        # Save the new versioned default dock layout for restoring on demand.
        with contextlib.suppress(Exception):
            self.default_dock_state = self.dock_manager.saveState()

        # Top toolbar: functional buttons first, layout and appearance last (#19)
        toolbar = QtWidgets.QToolBar("Вид")
        self.addToolBar(toolbar)
        self.sample_size_mode_button = QtWidgets.QToolButton(self)
        self.sample_size_mode_button.setPopupMode(QtWidgets.QToolButton.ToolButtonPopupMode.InstantPopup)
        self.sample_size_mode_menu = QtWidgets.QMenu(self.sample_size_mode_button)
        act_diameter_mode = self.sample_size_mode_menu.addAction("Диаметр")
        act_diameter_mode.triggered.connect(lambda: self.set_sample_size_input_mode("diameter"))
        act_area_mode = self.sample_size_mode_menu.addAction("Площадь")
        act_area_mode.triggered.connect(lambda: self.set_sample_size_input_mode("area"))
        self.sample_size_mode_button.setMenu(self.sample_size_mode_menu)
        toolbar.addWidget(self.sample_size_mode_button)
        self.set_sample_size_input_mode(getattr(self.data_table, "sample_size_input_mode", "diameter"), save=False)
        act_create_template = QAction("Создать шаблон", self)
        act_create_template.setToolTip("Сохранить шаблон с именами, диаметрами и площадями")
        act_create_template.triggered.connect(self.create_template)
        toolbar.addAction(act_create_template)
        act_restore = QAction("Восстановить виджеты", self)
        act_restore.setToolTip("Построить расположение панелей по умолчанию")
        act_restore.triggered.connect(self.restore_default_layout)
        toolbar.addAction(act_restore)
        self.dock_widgets_menu = QtWidgets.QMenu("Виджеты", self)
        self.dock_widgets_menu.aboutToShow.connect(self._refresh_dock_widgets_menu)
        dock_widgets_button = QtWidgets.QToolButton(self)
        dock_widgets_button.setText("Виджеты")
        dock_widgets_button.setPopupMode(QtWidgets.QToolButton.ToolButtonPopupMode.InstantPopup)
        dock_widgets_button.setMenu(self.dock_widgets_menu)
        toolbar.addWidget(dock_widgets_button)
        toolbar.addWidget(self.scale_controller.button)
        self.theme_button = QtWidgets.QToolButton(self)
        self.theme_button.setText("Тема")
        self.theme_button.setPopupMode(QtWidgets.QToolButton.ToolButtonPopupMode.InstantPopup)
        self.theme_menu = QtWidgets.QMenu(self.theme_button)
        self.theme_button.setMenu(self.theme_menu)
        theme_group = QActionGroup(self.theme_menu)
        self._theme_actions = {}
        for theme, title in appearance_settings.THEME_TITLES.items():
            action = self.theme_menu.addAction(title)
            action.setCheckable(True)
            theme_group.addAction(action)
            action.triggered.connect(lambda _, selected=theme: self.set_theme(selected))
            self._theme_actions[theme] = action
        toolbar.addWidget(self.theme_button)

        # Menu: Help
        help_menu = self.menuBar().addMenu("Справка")
        act_about = QAction("О программе", self)
        act_about.triggered.connect(self.show_about)
        help_menu.addAction(act_about)
        act_check_update = QAction("Проверить обновления", self)
        act_check_update.triggered.connect(self.check_updates)
        help_menu.addAction(act_check_update)

        self.repo = repo or InMemoryCellRepository()
        self.excel_io: CellDataIO = excel_io or XlsxCellIO()
        self.active_cell_index: int | None = None
        self.calc = CalculationService(
            data_table=self.data_table,
            param_table=self.param_table,
            rn_consistent_widget=self.rn_consistent,
            allowed_error_widget=self.allowed_error,
            s_custom1_widget=self.s_custom1,
            s_custom2_widget=self.s_custom2,
            s_custom3_widget=self.s_custom3,
            planned_drift_widget=self.planned_drift,
        )
        self.plot_service = PlotService(self.plot, self.data_table, self.param_table)
        self.plot_service.prepare_plot()
        self.scale_controller.set_targets({"tables": (self.data_table, self.param_table), "plot": (self.plot_service,)})

        # Restore persisted layout and geometry if available
        with contextlib.suppress(Exception):
            self.restore_settings()
        with contextlib.suppress(Exception):
            self._clear_legacy_auto_hide_state()
        self._apply_theme(appearance_settings.load_theme())

    @property
    def cell_widgets(self) -> tuple[CellWidget, ...]:
        """Cells of the «Запись» grid: cell_widgets[n - 1] is cell №n."""
        return self.cell_grid.cells

    def set_theme(self, theme: Theme) -> None:
        self._apply_theme(theme)
        appearance_settings.save_theme(theme)

    def _apply_theme(self, theme: Theme) -> None:
        appearance = appearance_settings.APPEARANCES[theme]
        appearance_settings.apply_application_theme(QApplication.instance(), theme)
        # setStyle restores the platform's class fonts: scale them and the areas again (#19).
        self.scale_controller.apply()
        original = self._native_dock_stylesheet
        dock_style = appearance_settings.dock_stylesheet(theme, original)
        self.dock_manager.setStyleSheet(dock_style)
        self.data_table.apply_theme(appearance.table)
        self.param_table.apply_theme(appearance.table)
        self.cell_grid.apply_theme(appearance.active_cell)
        self.plot_service.apply_theme(appearance.plot)
        self._theme_actions[theme].setChecked(True)

    def set_sample_size_input_mode(self, mode: str, save: bool = True) -> None:
        mode = mode if mode in ("diameter", "area") else "diameter"
        self.data_table.set_sample_size_input_mode(mode)
        label = "Диаметр" if mode == "diameter" else "Площадь"
        self.sample_size_mode_button.setText(f"Ввод: {label}")
        self.sample_size_mode_button.setToolTip("Выбор столбца ввода размера образцов")
        if save:
            with contextlib.suppress(Exception):
                self.save_settings()

    @staticmethod
    def _configure_dock_manager_features() -> None:
        with contextlib.suppress(Exception):
            CDockManager.setAutoHideConfigFlag(CDockManager.eAutoHideFlag.AutoHideFeatureEnabled, False)
            CDockManager.setAutoHideConfigFlag(CDockManager.eAutoHideFlag.DockAreaHasAutoHideButton, False)
            CDockManager.setAutoHideConfigFlag(CDockManager.eAutoHideFlag.AutoHideButtonTogglesArea, False)

    def _refresh_dock_widgets_menu(self) -> None:
        self.dock_widgets_menu.clear()
        for dock in self.dock_widgets:
            action = self.dock_widgets_menu.addAction(dock.windowTitle())
            action.setCheckable(True)
            action.setChecked(not dock.isClosed())
            action.setToolTip("Отмечено = показан")
            action.triggered.connect(lambda checked, current_dock=dock: self._set_dock_visible(current_dock, checked))

    def _set_dock_visible(self, dock: CDockWidget, visible: bool) -> None:
        with contextlib.suppress(Exception):
            dock.toggleView(visible)
        with contextlib.suppress(Exception):
            self.save_settings()

    def _clear_legacy_auto_hide_state(self) -> None:
        has_auto_hide = False
        for dock in self.dock_widgets:
            with contextlib.suppress(Exception):
                if dock.isAutoHide():
                    has_auto_hide = True
                    break
        if has_auto_hide and getattr(self, "default_dock_state", None):
            with contextlib.suppress(Exception):
                self.dock_manager.restoreState(self.default_dock_state)
                self.save_settings()

    def _apply_default_dock_sizes(self) -> None:
        """Approximate the reference 1920x1039 layout using splitter ratios."""

        with contextlib.suppress(Exception):
            containers = self.dock_manager.dockContainers()
            if containers:
                containers[0].rootSplitter().setSizes([1, 2])

        with contextlib.suppress(Exception):
            self.data_dock.dockAreaWidget().parentSplitter().setSizes([5, 4])

        with contextlib.suppress(Exception):
            self.plot_dock.dockAreaWidget().parentSplitter().setSizes([12, 2, 1])

        with contextlib.suppress(Exception):
            self.calc_dock.dockAreaWidget().parentSplitter().setSizes([1, 1])

    # ----- Settings helpers for file dialogs -----
    def _get_initial_directory(self) -> str:
        """Return a starting directory for file dialogs.

        Uses last successful path from settings; otherwise falls back to filesystem root.
        """
        settings = QSettings()
        settings.beginGroup("FileDialog")
        last_dir = settings.value("last_dir", type=str)
        settings.endGroup()
        if isinstance(last_dir, str) and last_dir and os.path.isdir(last_dir):
            return last_dir
        # Fallback: filesystem root to show all volumes (Unix '/')
        try:
            from PySide6.QtCore import QDir

            return QDir.rootPath()
        except Exception:
            return os.path.abspath(os.sep)

    def _remember_path(self, path: str) -> None:
        """Store the directory part of the given path into settings."""
        if not path:
            return
        directory = path if os.path.isdir(path) else os.path.dirname(path)
        if not directory:
            return
        settings = QSettings()
        settings.beginGroup("FileDialog")
        settings.setValue("last_dir", directory)
        settings.endGroup()

    def save_settings(self):
        settings = QSettings()
        settings.beginGroup("MainWindow")
        settings.setValue("geometry", self.saveGeometry())
        settings.endGroup()

        settings.beginGroup("DockManager")
        with contextlib.suppress(Exception):
            settings.setValue("state", self.dock_manager.saveState())
            settings.remove("layout_version")

        settings.endGroup()

        settings.beginGroup("DataTable")
        with contextlib.suppress(Exception):
            settings.setValue("horizontal_header_state", self.data_table.horizontalHeader().saveState())
            settings.setValue("sample_size_input_mode", getattr(self.data_table, "sample_size_input_mode", "diameter"))
        settings.endGroup()

    def restore_settings(self):
        settings = QSettings()
        settings.beginGroup("MainWindow")
        geometry = settings.value("geometry")
        if geometry:
            with contextlib.suppress(Exception):
                self.restoreGeometry(geometry)
        settings.endGroup()

        settings.beginGroup("DockManager")
        state = settings.value("state")
        restored_layout = False
        if state:
            with contextlib.suppress(Exception):
                restored_layout = bool(self.dock_manager.restoreState(state))
        settings.endGroup()

        settings.beginGroup("DataTable")
        header_state = settings.value("horizontal_header_state")
        if header_state:
            with contextlib.suppress(Exception):
                self.data_table.horizontalHeader().restoreState(header_state)
        with contextlib.suppress(Exception):
            self.data_table.apply_fixed_visual_column_order()
        mode = settings.value("sample_size_input_mode", "diameter", type=str)
        with contextlib.suppress(Exception):
            self.set_sample_size_input_mode(mode, save=False)
        settings.endGroup()
        return restored_layout

    def restore_default_layout(self):
        # Restore dock layout to the default captured state
        with contextlib.suppress(Exception):
            if hasattr(self, "default_dock_state") and self.default_dock_state:
                self.dock_manager.restoreState(self.default_dock_state)
        # Ensure all docks are visible
        with contextlib.suppress(Exception):
            for dock in self.dock_widgets:
                if dock.isClosed():
                    dock.toggleView(True)
        # Persist current layout as the new state
        with contextlib.suppress(Exception):
            self.save_settings()

    def show_about(self):
        QtWidgets.QMessageBox.information(
            self,
            "О программе",
            f"RnSApp\nВерсия: {__version__}",
        )

    def check_updates(self):
        # Phase 1: fetch releases in a worker thread
        spinner = QtWidgets.QProgressDialog("Получение списка релизов...", "Отмена", 0, 0, self)
        spinner.setWindowModality(QtCore.Qt.WindowModality.ApplicationModal)
        spinner.setAutoClose(True)
        spinner.show()
        self._update_spinner = spinner

        # Таймер на 10 секунд: по истечении — ошибка и закрытие
        timer = QtCore.QTimer(self)
        timer.setSingleShot(True)
        timer.setInterval(10_000)
        self._update_fetch_timer = timer
        logger.info("Starting release fetch in background thread")

        thread = QtCore.QThread(self)
        worker = FetchReleasesWorker(REPO_SLUG, limit=10)
        worker.moveToThread(thread)
        # Keep Python references to avoid premature GC that can crash Qt threads
        self._update_fetch_thread = thread
        self._update_fetch_worker = worker

        thread.started.connect(worker.run)
        connection_type = QtCore.Qt.QueuedConnection
        worker.finished.connect(self._on_update_fetch_finished, connection_type)
        worker.error.connect(self._on_update_fetch_error, connection_type)
        worker.status.connect(self._on_update_fetch_status, connection_type)
        worker.finished.connect(worker.deleteLater)
        worker.error.connect(worker.deleteLater)
        worker.status.connect(lambda *_: None)
        thread.finished.connect(thread.deleteLater)
        thread.start()
        timer.timeout.connect(self._on_update_fetch_timeout, connection_type)
        timer.start()

    @QtCore.Slot(list)
    def _on_update_fetch_finished(self, releases: list):
        self._stop_update_timer()
        self._cleanup_update_thread(wait=True)
        spinner = self._update_spinner
        self._update_spinner = None

        if not releases:
            if spinner:
                spinner.close()
            QtWidgets.QMessageBox.critical(self, "Ошибка", "Не удалось получить список релизов. Попробуйте позже.")
            return

        if spinner:
            spinner.close()

        # Show picker dialog on main thread
        dlg = ReleasePickerDialog(releases, parent=self, current_version=__version__)
        res = dlg.exec()
        if res == QtWidgets.QDialog.DialogCode.Rejected or not dlg.selected:
            return

        selected = dlg.selected
        if not getattr(selected, "asset", None) or not selected.asset.download_url:
            QtWidgets.QMessageBox.information(self, "Нет файла", "В выбранном релизе нет файла для вашей платформы.")
            return

        url = selected.asset.download_url
        logger.info(f"Selected release: {selected.tag}, asset: {url}")

        if res == QtWidgets.QDialog.DialogCode.Accepted + 1:
            # Manual download
            QDesktopServices.openUrl(QtCore.QUrl(url))
        else:
            # Начинаем автоматическое скачивание и обновление
            self._start_download_update(url)

    @QtCore.Slot(str)
    def _on_update_fetch_error(self, msg: str):
        self._stop_update_timer()
        self._cleanup_update_thread(wait=True)
        if self._update_spinner:
            self._update_spinner.close()
        self._update_spinner = None
        QtWidgets.QMessageBox.critical(self, "Ошибка", f"Не удалось получить список релизов: {msg}")

    @QtCore.Slot(str)
    def _on_update_fetch_status(self, text: str):
        spinner = self._update_spinner
        if spinner:
            with contextlib.suppress(Exception):
                spinner.setLabelText(text)

    @QtCore.Slot()
    def _on_update_fetch_timeout(self):
        self._stop_update_timer()
        self._cleanup_update_thread(wait=True)
        if self._update_spinner:
            self._update_spinner.close()
        self._update_spinner = None
        QtWidgets.QMessageBox.critical(self, "Ошибка", "Таймаут: не удалось получить список релизов за 10 секунд")

    def _stop_update_timer(self):
        timer = self._update_fetch_timer
        if timer:
            with contextlib.suppress(Exception):
                timer.stop()
        self._update_fetch_timer = None

    def _cleanup_update_thread(self, wait: bool = False):
        thread = self._update_fetch_thread
        if thread:
            with contextlib.suppress(Exception):
                thread.requestInterruption()
                thread.quit()
                if wait:
                    thread.wait(3000)
        self._update_fetch_thread = None
        self._update_fetch_worker = None

    def closeEvent(self, event):
        with contextlib.suppress(Exception):
            self.save_settings()
        for window in QApplication.topLevelWidgets():
            if window is self:
                continue
            with contextlib.suppress(Exception):
                window.close()
        super().closeEvent(event)

    def _start_download_update(self, url: str):
        from ui.update_dialogs import DownloadReleaseWorker

        self._download_progress_dlg = QtWidgets.QProgressDialog("Скачивание обновления...", "Отмена", 0, 100, self)
        self._download_progress_dlg.setWindowTitle("Обновление")
        self._download_progress_dlg.setWindowModality(QtCore.Qt.WindowModality.WindowModal)
        self._download_progress_dlg.setMinimumDuration(0)
        self._download_progress_dlg.setValue(0)

        self._download_thread = QtCore.QThread(self)
        self._download_worker = DownloadReleaseWorker(url)
        self._download_worker.moveToThread(self._download_thread)

        self._download_thread.started.connect(self._download_worker.run)

        self._download_worker.progress.connect(self._on_download_progress)
        self._download_worker.status.connect(self._download_progress_dlg.setLabelText)
        self._download_worker.finished.connect(self._on_download_finished)
        self._download_worker.error.connect(self._on_download_error)

        self._download_progress_dlg.canceled.connect(self._cancel_download)

        self._download_progress_dlg.show()
        self._download_thread.start()

    @QtCore.Slot(int, int, float)
    def _on_download_progress(self, downloaded: int, total: int, speed_mbps: float):
        if total > 0:
            percent = int((downloaded / total) * 100)
            self._download_progress_dlg.setValue(percent)
            dl_mb = downloaded / 1024 / 1024
            tot_mb = total / 1024 / 1024
            self._download_progress_dlg.setLabelText(
                f"Скачивание обновления... {dl_mb:.1f} / {tot_mb:.1f} МБ ({speed_mbps:.1f} МБ/с)"
            )

    @QtCore.Slot(str)
    def _on_download_finished(self, src_dir: str):
        self._cleanup_download_thread()
        self._download_progress_dlg.close()

        reply = QtWidgets.QMessageBox.question(
            self,
            "Обновление готово",
            "Обновление скачано и готово к установке. Приложение будет перезапущено.\n\nПродолжить?",
            QtWidgets.QMessageBox.StandardButton.Yes | QtWidgets.QMessageBox.StandardButton.No,
        )
        if reply == QtWidgets.QMessageBox.StandardButton.Yes:
            self._apply_update(src_dir)

    @QtCore.Slot(str)
    def _on_download_error(self, msg: str):
        self._cleanup_download_thread()
        self._download_progress_dlg.close()
        QtWidgets.QMessageBox.critical(self, "Ошибка скачивания", f"Не удалось скачать обновление: {msg}")

    def _cancel_download(self):
        self._cleanup_download_thread(wait=True)

    def _cleanup_download_thread(self, wait: bool = False):
        thread = getattr(self, "_download_thread", None)
        if thread and thread.isRunning():
            import contextlib

            with contextlib.suppress(Exception):
                thread.requestInterruption()
                thread.quit()
                if wait:
                    thread.wait(3000)
        self._download_thread = None
        self._download_worker = None

    def _apply_update(self, src_dir: str):
        import os
        import shutil
        import subprocess
        import sys
        import tempfile

        app_exe = sys.executable

        if getattr(sys, "frozen", False):
            install_dir = os.path.dirname(app_exe)
            if sys.platform == "darwin" and "/Contents/MacOS" in app_exe:
                install_dir = os.path.dirname(os.path.dirname(os.path.dirname(app_exe)))
                app_exe = install_dir
        else:
            QtWidgets.QMessageBox.warning(
                self,
                "Внимание",
                "Автообновление доступно только в скомпилированной версии. Файлы скачаны во временную папку.",
            )
            logger.info(f"Update downloaded to: {src_dir}")
            return

        updater_exe_name = "updater" if sys.platform == "darwin" else "updater.exe"
        if sys.platform == "darwin" and "/Contents/MacOS" in sys.executable:
            updater_exe_path = os.path.join(os.path.dirname(sys.executable), updater_exe_name)
        else:
            updater_exe_path = os.path.join(install_dir, updater_exe_name)

        if not os.path.exists(updater_exe_path):
            QtWidgets.QMessageBox.critical(
                self,
                "Ошибка",
                f"Файл {updater_exe_name} не найден по пути:\n{updater_exe_path}\nНевозможно установить обновление.",
            )
            return

        pid = os.getpid()

        # Copy updater to a temp directory so it doesn't lock the installation folder (crucial for macOS .app bundles)
        temp_dir = tempfile.mkdtemp(prefix="rnsapp_updater_run_")
        temp_updater_path = os.path.join(temp_dir, updater_exe_name)

        try:
            shutil.copy2(updater_exe_path, temp_updater_path)
            # Ensure it is executable
            os.chmod(temp_updater_path, 0o755)
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Ошибка", f"Не удалось скопировать updater: {e}")
            return

        cmd = [temp_updater_path, "--pid", str(pid), "--src", src_dir, "--dst", install_dir, "--exe", app_exe]
        try:
            logger.info(f"Starting updater from temp location: {cmd}")
            subprocess.Popen(cmd)
            self.close()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Ошибка", f"Не удалось запустить updater: {e}")

    def calculate_means(self):
        rns_list = []
        drift_list = []
        for cell in self.cell_widgets:
            if getattr(cell, "mean_excluded_checkbox", None) and cell.mean_excluded_checkbox.isChecked():
                continue
            _, drift, rns = self.parse_cell(cell)
            if drift:
                drift_list.append(drift)
            if rns:
                rns_list.append(rns)
        if drift_list:
            self.mean_drift.setText(f"Средний уход: {round(np.mean(drift_list), 3)}")
        else:
            self.mean_drift.setText("Средний уход: --")
        if rns_list:
            self.mean_rns.setText(f"Средний RnS: {round(np.mean(rns_list), 1)}")
        else:
            self.mean_rns.setText("Средний RnS: --")

    def clear_means(self):
        self.mean_drift.setText("Средний уход: --")
        self.mean_rns.setText("Средний RnS: --")

    def calculate_rn05(self):
        return self.calc.calculate_rn05()

    def calculate_main_params(self):
        return self.calc.calculate_main_params()

    def calculate_error_params(self):
        return self.calc.calculate_error_params()

    def calculate_rns_drift_square_per_sample(self):
        return self.calc.calculate_rns_drift_square_per_sample()

    def calculate_results(self):
        # Uncheck rows where Rn (Ω) is empty before calculations; this also commits an open editor
        self.data_table.uncheck_rows_with_empty_rn()
        if not self.prepare_sample_inputs():
            return
        self.data_table.sync_sample_size_columns()
        if not self.calc.calculate_results():
            return
        self.plot_current_data()
        # Update dirty flag for active cell if any
        with contextlib.suppress(Exception):
            if self.active_cell_index:
                self._update_dirty_flag_for_cell(self.active_cell_index)

    def prepare_sample_inputs(self) -> bool:
        """Accept decimal commas in the typed sizes and Rn; refuse to calculate with unreadable numbers."""
        report = check_sample_inputs(read_sample_inputs(self.data_table))
        apply_input_corrections(self.data_table, report.corrections)
        if report.is_valid:
            return True
        QtWidgets.QMessageBox.warning(self, "Некорректные данные", describe_invalid_inputs(report))
        return False

    def plot_current_data(self):
        return self.plot_service.plot_current_data()

    def addCellData(self, cell: int, name: str):
        cell_data = self.repo.update_or_create_item(
            cell=cell,
            name=name,
            diameter_list=self.data_table.get_column_values(DataTableColumns.DIAMETER),
            rn_sqrt_list=self.data_table.get_column_values(DataTableColumns.RN_SQRT),
            slope=self.param_table.get_column_value(0, ParamTableColumns.SLOPE),
            intercept=self.param_table.get_column_value(0, ParamTableColumns.INTERCEPT),
            drift=self.param_table.get_column_value(0, ParamTableColumns.DRIFT),
            rns=self.param_table.get_column_value(0, ParamTableColumns.RNS),
            drift_error=self.param_table.get_column_value(0, ParamTableColumns.DRIFT_ERROR),
            rns_error=self.param_table.get_column_value(0, ParamTableColumns.RNS_ERROR),
            initial_data=self.data_table.dump_data(),
            rn_consistent=self.rn_consistent.value(),
            allowed_error=self.allowed_error.value(),
            s_custom1=self.s_custom1.value(),
            s_custom2=self.s_custom2.value(),
            s_custom3=self.s_custom3.value(),
            planned_drift=self.planned_drift.value(),
            s_real_custom1=self.param_table.get_column_value(0, ParamTableColumns.S_REAL_CUSTOM1),
            s_real_custom2=self.param_table.get_column_value(0, ParamTableColumns.S_REAL_CUSTOM2),
            s_real_custom3=self.param_table.get_column_value(0, ParamTableColumns.S_REAL_CUSTOM3),
            mean_excluded=self.cell_widgets[cell - 1].mean_excluded_checkbox.isChecked(),
            sample_size_input_mode=getattr(self.data_table, "sample_size_input_mode", "diameter"),
        )
        self.set_active_cell(cell)
        # After saving, clear dirty indicator for this cell
        with contextlib.suppress(Exception):
            self.cell_widgets[cell - 1].set_dirty(False)
        with contextlib.suppress(Exception):
            if self.cell_widgets[cell - 1].checkbox.isChecked():
                self.remove_plot(cell)
                is_plotted = bool(self.plot_data(cell))
                cell_data.is_plot = is_plotted
                if not is_plotted:
                    blocker = QtCore.QSignalBlocker(self.cell_widgets[cell - 1].checkbox)
                    self.cell_widgets[cell - 1].checkbox.setChecked(False)
                    del blocker

    # ---- Helpers to detect unsaved changes for active cell ----
    def _param_table_snapshot(self) -> dict:
        values = {}
        for col in ParamTableColumns:
            with contextlib.suppress(Exception):
                values[col.slug] = self.param_table.get_column_value(0, col)
        return values

    @staticmethod
    def _float_equal(a, b, tol: float = 1e-6) -> bool:
        if a in (None, "") and b in (None, ""):
            return True
        try:
            fa = float(a)
            fb = float(b)
            return abs(fa - fb) <= tol
        except Exception:
            return a == b

    def _update_dirty_flag_for_cell(self, cell: int) -> None:
        item = self.repo.get(cell=cell)
        if not item:
            return
        snap = self._param_table_snapshot()
        snap.update(
            {
                ParamTableColumns.RN_CONSISTENT.slug: self.rn_consistent.value(),
                ParamTableColumns.ALLOWED_ERROR.slug: self.allowed_error.value(),
                ParamTableColumns.S_CUSTOM1.slug: self.s_custom1.value(),
                ParamTableColumns.S_CUSTOM2.slug: self.s_custom2.value(),
                ParamTableColumns.S_CUSTOM3.slug: self.s_custom3.value(),
                ParamTableColumns.PLANNED_DRIFT.slug: self.planned_drift.value(),
            }
        )
        compare_cols = [
            ParamTableColumns.SLOPE,
            ParamTableColumns.INTERCEPT,
            ParamTableColumns.DRIFT,
            ParamTableColumns.RNS,
            ParamTableColumns.DRIFT_ERROR,
            ParamTableColumns.RNS_ERROR,
            ParamTableColumns.RN_CONSISTENT,
            ParamTableColumns.ALLOWED_ERROR,
            ParamTableColumns.PLANNED_DRIFT,
            ParamTableColumns.S_REAL_CUSTOM1,
            ParamTableColumns.S_REAL_CUSTOM2,
            ParamTableColumns.S_REAL_CUSTOM3,
            ParamTableColumns.S_CUSTOM1,
            ParamTableColumns.S_CUSTOM2,
            ParamTableColumns.S_CUSTOM3,
        ]
        is_dirty = False
        for col in compare_cols:
            saved_val = getattr(item, col.slug, None)
            curr_val = snap.get(col.slug)
            if not self._float_equal(saved_val, curr_val):
                is_dirty = True
                break
        with contextlib.suppress(Exception):
            self.cell_widgets[cell - 1].set_dirty(is_dirty)

    def plot_data(self, cell: int):
        return self.plot_service.plot_cell(cell=cell, repo=self.repo)

    def remove_plot(self, cell: int):
        return self.plot_service.remove_cell_plot(cell)

    def prepare_plot(self):
        return self.plot_service.prepare_plot()

    def clean_rn(self):
        self.data_table.clear_rn()
        self.param_table.clear_all()

    def clean_all(self):
        self.data_table.clear_all()
        self.param_table.clear_all()
        self.plot.clear()
        self.plot_service.prepare_plot()
        self._clear_plot_checkboxes()
        self.set_active_cell(0)

    def _clear_plot_checkboxes(self):
        for cell_widget in self.cell_widgets:
            blocker = QtCore.QSignalBlocker(cell_widget.checkbox)
            cell_widget.checkbox.setChecked(False)
            del blocker
        for cell_data in self.repo:
            cell_data.is_plot = False

    @staticmethod
    def parse_cell(cell):
        drift = float(cell.drift.text().split("Уход: ")[1]) if cell.drift.text() else ""
        rns = float(cell.rns.text().split("RnS: ")[1]) if cell.rns.text() else ""
        return [cell.name.text(), drift, rns]

    def clear_saved_cell(self, cell: int) -> None:
        cell_data = self.repo.get(cell=cell)
        if not cell_data:
            return
        self.remove_plot(cell)
        self.repo.delete_item(cell)
        self.cell_widgets[cell - 1].clear()
        self.calculate_means()
        if self.active_cell_index == cell:
            self.set_active_cell(0)

    def save_cell_data(self):
        options = QtWidgets.QFileDialog.Options()
        options |= QtWidgets.QFileDialog.DontUseNativeDialog
        start_dir = self._get_initial_directory()
        file_name, _ = QtWidgets.QFileDialog.getSaveFileName(
            self,
            "Save Cell Data",
            start_dir,
            "Excel Files (*.xlsx);;All Files (*)",
            options=options,
        )
        if not file_name:
            return
        self._remember_path(file_name)
        self.data_table.sync_sample_size_columns()
        init_data = [
            (cell.name.text(), cell.drift.text(), cell.rns.text(), cell.rns_error.text()) for cell in self.cell_widgets
        ]
        self.excel_io.save(
            file_name=file_name,
            cell_grid_values=init_data,
            repo=self.repo,
        )

    def create_template(self):
        start_dir = self._get_initial_directory()
        file_name, _ = QtWidgets.QFileDialog.getSaveFileName(
            self,
            "Сохранить шаблон",
            start_dir,
            "Excel Files (*.xlsx);;All Files (*)",
        )
        if not file_name:
            return
        if not file_name.endswith(".xlsx"):
            file_name += ".xlsx"
        self.data_table.sync_sample_size_columns()

        rows: list[dict] = []
        for row in range(self.data_table.rowCount()):
            num_item = self.data_table.item(row, DataTableColumns.NUMBER.index)
            number_val = None
            if num_item and num_item.text():
                with contextlib.suppress(Exception):
                    # Keep numeric if possible to preserve ordering in Excel
                    number_val = int(float(num_item.text()))
            name_item = self.data_table.item(row, DataTableColumns.NAME.index)
            name_val = name_item.text().strip() if name_item and name_item.text() else ""
            diam_item = self.data_table.item(row, DataTableColumns.DIAMETER.index)
            diam_val = None
            if diam_item and diam_item.text():
                with contextlib.suppress(Exception):
                    diam_val = float(str(diam_item.text()).replace(",", "."))
            area_item = self.data_table.item(row, DataTableColumns.SAMPLE_AREA.index)
            area_val = None
            if area_item and area_item.text():
                with contextlib.suppress(Exception):
                    area_val = float(str(area_item.text()).replace(",", "."))
            if any([name_val, diam_val not in (None, ""), area_val not in (None, "")]):
                rows.append(
                    {
                        "number": number_val if number_val not in (None, "") else row + 1,
                        "name": name_val,
                        "selected": True,
                        "diameter": diam_val,
                        "sample_area": area_val,
                    }
                )

        if not rows:
            QtWidgets.QMessageBox.warning(self, "Нет данных", "Не заполнено ни одной строки для шаблона.")
            return

        areas = {
            "s_custom1": float(self.s_custom1.value()) if self.s_custom1 is not None else None,
            "s_custom2": float(self.s_custom2.value()) if self.s_custom2 is not None else None,
            "s_custom3": float(self.s_custom3.value()) if self.s_custom3 is not None else None,
            "planned_drift": float(self.planned_drift.value()) if self.planned_drift is not None else None,
            "sample_size_input_mode": getattr(self.data_table, "sample_size_input_mode", "diameter"),
        }

        try:
            saved_path = save_template(file_path=file_name, sheet_name="template", rows=rows, areas=areas)
            self._remember_path(saved_path)
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Ошибка сохранения", f"Не удалось сохранить шаблон: {e}")
            logger.exception(e, exc_info=True)
            return

        QtWidgets.QMessageBox.information(self, "Готово", "Шаблон сохранён.")

    def open_template(self):
        options = QtWidgets.QFileDialog.Options()
        start_dir = self._get_initial_directory()
        file_name, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "Открыть шаблон",
            start_dir,
            "Excel Files (*.xlsx);;All Files (*)",
            options=options,
        )
        if not file_name:
            return
        self._remember_path(file_name)

        try:
            initial_data, areas, errors = load_template(file_name)
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Ошибка чтения", f"Не удалось открыть шаблон: {e}")
            logger.exception(e, exc_info=True)
            return

        self.clean_all()
        self.data_table.load_data(initial_data)
        with contextlib.suppress(Exception):
            self.set_sample_size_input_mode(areas.get("sample_size_input_mode") or "diameter")
        with contextlib.suppress(Exception):
            if areas.get("s_custom1") is not None:
                self.s_custom1.setValue(float(areas["s_custom1"]))
            if areas.get("s_custom2") is not None:
                self.s_custom2.setValue(float(areas["s_custom2"]))
            if areas.get("s_custom3") is not None:
                self.s_custom3.setValue(float(areas["s_custom3"]))
            if areas.get("planned_drift") is not None:
                self.planned_drift.setValue(float(areas["planned_drift"]))

        if errors:
            QtWidgets.QMessageBox.warning(self, "Шаблон загружен с предупреждениями", "\n".join(errors))
        else:
            QtWidgets.QMessageBox.information(self, "Готово", "Шаблон загружен.")

    def reload_tables_from_cell_data(self, cell: int):
        cell_data = self.repo.get(cell=cell)
        if not cell_data:
            return
        self.data_table.load_data(data=cell_data.initial_data)
        with contextlib.suppress(Exception):
            self.set_sample_size_input_mode(getattr(cell_data, "sample_size_input_mode", "diameter"))
        self.param_table.load_data(data=cell_data)
        self.plot_current_data()
        self.set_active_cell(cell)
        self.rn_consistent.setValue(cell_data.rn_consistent)
        self.allowed_error.setValue(cell_data.allowed_error)
        # Load nominal custom areas into input fields if present
        with contextlib.suppress(Exception):
            if getattr(cell_data, "s_custom1", None) not in (None, ""):
                self.s_custom1.setValue(float(cell_data.s_custom1))
        with contextlib.suppress(Exception):
            if getattr(cell_data, "s_custom2", None) not in (None, ""):
                self.s_custom2.setValue(float(cell_data.s_custom2))
        with contextlib.suppress(Exception):
            if getattr(cell_data, "s_custom3", None) not in (None, ""):
                self.s_custom3.setValue(float(cell_data.s_custom3))
        with contextlib.suppress(Exception):
            if getattr(cell_data, "planned_drift", None) not in (None, ""):
                self.planned_drift.setValue(float(cell_data.planned_drift))
        # Clear dirty flag on load
        with contextlib.suppress(Exception):
            self.cell_widgets[cell - 1].set_dirty(False)

    def set_active_cell(self, cell: int):
        self.active_cell_index = cell if cell else None
        for cw in self.cell_widgets:
            is_active = cw.index == cell
            cw.set_active(is_active)
            # Star appears only on active cell; hide for others when switching
            with contextlib.suppress(Exception):
                if not is_active:
                    cw.set_dirty(False)

    def load_cell_data(self):
        reply = QtWidgets.QMessageBox.question(
            self,
            "Загрузка данных их файла",
            "Все текущие данные будут очищены, продолжить?",
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
            QtWidgets.QMessageBox.No,
        )
        if reply != QtWidgets.QMessageBox.Yes:
            return
        for cell in self.cell_widgets:
            cell.clear()
        self.repo.clear()
        self.clear_means()
        self.clean_all()
        self.set_active_cell(0)

        options = QtWidgets.QFileDialog.Options()
        start_dir = self._get_initial_directory()
        fileName, _ = QtWidgets.QFileDialog.getOpenFileName(
            None, "Выберите файл XLSX", start_dir, "Excel Files (*.xlsx);;All Files (*)", options=options
        )
        if not fileName:
            return
        self._remember_path(fileName)

        is_some_errors = False
        some_errors_text = ""
        try:
            items, errors = self.excel_io.load(fileName)
            first_cell = None
            for kw in items:
                cell_item = self.repo.update_or_create_item(**kw)
                if first_cell is None:
                    first_cell = cell_item.cell
                self.cell_grid.ensure_count(cell_item.cell)
                cell_widget = self.cell_widgets[cell_item.cell - 1]
                cell_widget.name.setText(cell_item.name)
                cell_widget.set_summary(
                    drift=cell_item.drift,
                    rns=cell_item.rns,
                    rns_error=getattr(cell_item, "rns_error", 0),
                )
                cell_widget.updateUI()
                blocker = QtCore.QSignalBlocker(cell_widget.mean_excluded_checkbox)
                cell_widget.mean_excluded_checkbox.setChecked(bool(getattr(cell_item, "mean_excluded", False)))
                del blocker
                self.calculate_means()

            # Load first imported cell into current tables (so ParamTable shows S_real_* etc.)
            if first_cell is not None:
                self.reload_tables_from_cell_data(first_cell)

            if errors:
                is_some_errors = True
                some_errors_text = "\n".join(errors)
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Ошибка чтения", f"Возникли ошибки чтения файла: {str(e)}")
            logger.exception(f"{e}", exc_info=True)
            return

        if is_some_errors:
            QtWidgets.QMessageBox.warning(self, "Файл прочитался с ошибками", some_errors_text)
            return
        QtWidgets.QMessageBox.information(self, "Файл успешно прочитан", "Все данные успешно загружены")
