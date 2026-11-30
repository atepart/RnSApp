from PySide6 import QtCore, QtGui, QtWidgets

from domain.constants import ParamTableColumns
from ui.theme import APPEARANCES, Theme


class CellWidget(QtWidgets.QGroupBox):
    def __init__(self, parent, index: int, param_table, app) -> None:
        super().__init__(parent)
        self.index = index
        self.param_table = param_table
        self.app = app
        self._is_active = False
        self._is_dirty = False
        self._active_color = APPEARANCES[Theme.DEFAULT].active_cell
        self.initUI()

    def initUI(self):
        layout = QtWidgets.QVBoxLayout()
        hlayout1 = QtWidgets.QHBoxLayout()
        hlayout2 = QtWidgets.QHBoxLayout()
        hlayout3 = QtWidgets.QHBoxLayout()

        self.number = QtWidgets.QLabel(self)
        self._update_number_text()
        hlayout1.addWidget(self.number)

        self.name = QtWidgets.QLabel(self)
        hlayout1.addWidget(self.name)

        self.drift = QtWidgets.QLabel(self)
        self.drift.setToolTip("Уход")
        hlayout2.addWidget(self.drift)
        self.drift.setVisible(False)

        self.rns = QtWidgets.QLabel(self)
        self.rns.setToolTip("RnS")
        hlayout2.addWidget(self.rns)
        self.rns.setVisible(False)

        self.rns_error = QtWidgets.QLabel(self)
        self.rns_error.setToolTip("Ошибка RnS, %")
        hlayout3.addWidget(self.rns_error)
        hlayout3.addStretch(1)
        self.rns_error.setVisible(False)

        layout.addLayout(hlayout1)
        layout.addLayout(hlayout2)
        layout.addLayout(hlayout3)

        self.writeButton = QtWidgets.QPushButton("Записать")
        self.writeButton.clicked.connect(self.openWriteDialog)
        layout.addWidget(self.writeButton)

        self.checkbox = QtWidgets.QCheckBox("Построить")
        self.checkbox.setVisible(False)
        self.checkbox.stateChanged.connect(self.buildGraph)
        layout.addWidget(self.checkbox)

        self.mean_excluded_checkbox = QtWidgets.QCheckBox("Не учитывать")
        self.mean_excluded_checkbox.setVisible(False)
        self.mean_excluded_checkbox.stateChanged.connect(self.on_mean_excluded_changed)
        layout.addWidget(self.mean_excluded_checkbox)

        self.setLayout(layout)

        self.customContextMenuRequested.connect(self.showContextMenu)

    def openWriteDialog(self):
        if self.param_table.is_empty():
            QtWidgets.QMessageBox.warning(
                self, "Нет рассчитанных данных!", "Сперва нужно занести данные и сделать расчет, после записывать!"
            )
            return
        if not self.app.prepare_sample_inputs():
            return
        name, ok = QtWidgets.QInputDialog.getText(self, "Запись", "Введите уникальное имя:")
        if ok and name:
            if self.app.repo.__iter__() and any(it.name == name and it.cell != self.index for it in self.app.repo):
                QtWidgets.QMessageBox.warning(self, "Ошибка", "Это имя уже существует. Пожалуйста, введите другое имя.")
                return
            self.name.setText(name)
            self.writeData()
            self.updateUI()

    def writeData(self):
        rns = self.param_table.get_column_value(0, ParamTableColumns.RNS)
        drift = self.param_table.get_column_value(0, ParamTableColumns.DRIFT)
        rns_error = self.param_table.get_column_value(0, ParamTableColumns.RNS_ERROR)
        self.set_summary(drift=drift, rns=rns, rns_error=rns_error)
        self.app.calculate_means()
        self.app.addCellData(cell=self.index, name=self.name.text())

    def set_summary(self, drift, rns, rns_error):
        self.rns.setText(f"RnS: {round(rns, 1)}")
        self.drift.setText(f"Уход: {round(drift, 3)}")
        self.rns_error.setText(f"Ошибка RnS: {self._format_rns_error_percent(rns, rns_error)}%")

    @staticmethod
    def _format_rns_error_percent(rns, rns_error):
        try:
            if not rns:
                return "--"
            return f"{abs(float(rns_error)) / abs(float(rns)) * 100:.2f}"
        except Exception:
            return "--"

    def updateUI(self):
        if self.rns.text() is not None and self.drift.text() is not None:
            self.writeButton.setVisible(False)
            self.rns.setVisible(True)
            self.drift.setVisible(True)
            self.rns_error.setVisible(True)
            self.checkbox.setVisible(True)
            self.mean_excluded_checkbox.setVisible(True)
            self.setContextMenuPolicy(QtCore.Qt.ContextMenuPolicy.CustomContextMenu)

    def buildGraph(self, state: int):
        cell_data = self.app.repo.get(cell=self.index)
        if cell_data is None and self.name.text():
            self.app.addCellData(cell=self.index, name=self.name.text())
            cell_data = self.app.repo.get(cell=self.index)
        if state == QtCore.Qt.CheckState.Checked.value:
            is_plotted = bool(self.app.plot_data(self.index))
            if cell_data:
                cell_data.is_plot = is_plotted
            if not is_plotted:
                blocker = QtCore.QSignalBlocker(self.checkbox)
                self.checkbox.setChecked(False)
                del blocker
        else:
            self.app.remove_plot(self.index)
            if cell_data:
                cell_data.is_plot = False

    def on_mean_excluded_changed(self, state: int):
        cell_data = self.app.repo.get(cell=self.index)
        if cell_data is not None:
            cell_data.mean_excluded = state == QtCore.Qt.CheckState.Checked.value
        self.app.calculate_means()

    def openRenameDialog(self):
        # Prefill dialog with current name
        current = self.name.text() or ""
        name, ok = QtWidgets.QInputDialog.getText(
            self,
            "Переименование",
            "Введите новое имя:",
            QtWidgets.QLineEdit.EchoMode.Normal,
            current,
        )
        if ok:
            name = name.strip()
        if name and ok:
            if any(it.name == name and it.cell != self.index for it in self.app.repo):
                QtWidgets.QMessageBox.warning(self, "Ошибка", "Это имя уже существует. Пожалуйста, введите другое имя.")
                return
            self.name.setText(name)
            self.app.remove_plot(cell=self.index)
            cell_data = self.app.repo.update_or_create_item(cell=self.index, name=name)
            if cell_data.is_plot:
                is_plotted = bool(self.app.plot_data(cell=self.index))
                cell_data.is_plot = is_plotted
                if not is_plotted:
                    blocker = QtCore.QSignalBlocker(self.checkbox)
                    self.checkbox.setChecked(False)
                    del blocker

    def openRewriteDataDialog(self):
        if not self.app.prepare_sample_inputs():
            return
        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle("Перезапись данных")
        dialog.setLayout(QtWidgets.QVBoxLayout())

        label = QtWidgets.QLabel(f"Вы уверены, что хотите перезаписать данные для ячейки {self.name.text()}?")
        dialog.layout().addWidget(label)

        buttonBox = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        dialog.layout().addWidget(buttonBox)

        cancelButton = buttonBox.button(QtWidgets.QDialogButtonBox.Cancel)
        cancelButton.setDefault(True)

        buttonBox.accepted.connect(dialog.accept)
        buttonBox.rejected.connect(dialog.reject)

        if dialog.exec() == QtWidgets.QDialog.Accepted:
            self.writeData()

    def openClearDataDialog(self):
        cell_name = self.name.text() or f"№{self.index}"
        reply = QtWidgets.QMessageBox.question(
            self,
            "Очистить ячейку",
            f"Все сохраненные данные ячейки {cell_name} будут удалены. Продолжить?",
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
            QtWidgets.QMessageBox.No,
        )
        if reply == QtWidgets.QMessageBox.Yes:
            self.app.clear_saved_cell(self.index)

    def showData(self):
        reply = QtWidgets.QMessageBox.question(
            self,
            "Показать данные",
            "Текущиее таблицы с данными и рассчетом будет перезаписаны, продолжить?",
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
            QtWidgets.QMessageBox.No,
        )

        if reply == QtWidgets.QMessageBox.Yes:
            self.app.reload_tables_from_cell_data(cell=self.index)

    def showContextMenu(self, position):
        menu = QtWidgets.QMenu(self)

        showAction = QtGui.QAction("Показать данные", self)
        showAction.triggered.connect(self.showData)
        menu.addAction(showAction)

        renameAction = QtGui.QAction("Переименовать", self)
        renameAction.triggered.connect(self.openRenameDialog)
        menu.addAction(renameAction)

        rewriteAction = QtGui.QAction("Перезаписать", self)
        rewriteAction.triggered.connect(self.openRewriteDataDialog)
        menu.addAction(rewriteAction)

        menu.addSeparator()

        clearAction = QtGui.QAction("Очистить", self)
        clearAction.triggered.connect(self.openClearDataDialog)
        menu.addAction(clearAction)

        menu.exec(self.mapToGlobal(position))

    def clear(self):
        self.name.setText("")
        self.rns.setText("")
        self.drift.setText("")
        self.rns_error.setText("")
        self.rns.setVisible(False)
        self.drift.setVisible(False)
        self.rns_error.setVisible(False)
        checkbox_blocker = QtCore.QSignalBlocker(self.checkbox)
        self.checkbox.setChecked(False)
        del checkbox_blocker
        self.checkbox.setVisible(False)
        mean_blocker = QtCore.QSignalBlocker(self.mean_excluded_checkbox)
        self.mean_excluded_checkbox.setChecked(False)
        del mean_blocker
        self.mean_excluded_checkbox.setVisible(False)
        self.writeButton.setVisible(True)
        self.setContextMenuPolicy(QtCore.Qt.ContextMenuPolicy.NoContextMenu)
        self.set_dirty(False)

    def set_active(self, value: bool):
        self._is_active = bool(value)
        self._update_number_text()
        self._update_active_background()

    def apply_theme(self, active_color: str) -> None:
        self._active_color = active_color
        self._update_active_background()

    def _update_active_background(self) -> None:
        active_style = f"QGroupBox {{ background-color: {self._active_color}; }}"
        self.setStyleSheet(active_style if self._is_active else "")

    def set_dirty(self, value: bool):
        self._is_dirty = bool(value)
        self._update_number_text()

    def _update_number_text(self):
        text = f"№{self.index}{'*' if self._is_dirty else ''}"
        if self._is_active:
            text = f"<b>{text}</b>"
        self.number.setText(text)
        if self._is_dirty:
            self.number.setToolTip("Есть несохраненные изменения")
        else:
            self.number.setToolTip("")
