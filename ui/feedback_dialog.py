"""«Справка → Сообщить об ошибке или предложении»: a report to the developer (BACKLOG-20261216-4).

The report goes to the feedback sheet (tools/feedback_sheet); without a connection it is kept
and sent with the next start of the program.
"""

from __future__ import annotations

import logging
import os
import platform
import threading
import uuid
from collections.abc import Callable
from pathlib import Path

from PySide6 import QtCore, QtGui, QtWidgets

from application.feedback import Delivery
from application.version import __version__
from domain.feedback import MAX_FILE_BYTES, MAX_FILES, MAX_TITLE, Attachment, FeedbackReport, attachment_problem

logger = logging.getLogger(__name__)

SCREENSHOT_NAME = "окно программы.png"
PREVIEW_WIDTH = 320
FILE_FILTER = "Снимки, таблицы и текст (*.png *.jpg *.jpeg *.xlsx *.csv *.txt)"
NOTE_TEXT = (
    "Отзыв получит разработчик программы. Вместе с ним уйдут версия программы, система "
    "и последние записи журнала. Не прикладывайте данные, которые нельзя передавать."
)
SENT_TEXT = "Спасибо! Отзыв отправлен."
SAVED_TEXT = "Сейчас нет связи с сервером отзывов. Отзыв сохранён и уйдёт сам при следующем запуске программы."


def system_description() -> str:
    return f"{platform.platform()}, Python {platform.python_version()}, Qt {QtCore.qVersion()}"


def png_bytes(pixmap: QtGui.QPixmap) -> bytes:
    """The picture as PNG, made smaller until it fits the limit for one file."""
    while True:
        array = QtCore.QByteArray()
        buffer = QtCore.QBuffer(array)
        buffer.open(QtCore.QIODevice.OpenModeFlag.WriteOnly)
        pixmap.save(buffer, "PNG")
        buffer.close()
        if array.size() <= MAX_FILE_BYTES or pixmap.width() <= 400:
            return bytes(array.data())
        pixmap = pixmap.scaledToWidth(pixmap.width() * 2 // 3, QtCore.Qt.TransformationMode.SmoothTransformation)


class _Relay(QtCore.QObject):
    """Brings the result of the sending thread back to the window's thread."""

    done = QtCore.Signal(object)


class FeedbackDialog(QtWidgets.QDialog):
    def __init__(
        self,
        submit: Callable[[FeedbackReport], Delivery],
        screenshot: QtGui.QPixmap | None = None,
        log_text: str = "",
        parent: QtWidgets.QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Сообщить об ошибке или предложении")
        self._submit = submit
        self._log_text = log_text
        self._screenshot = png_bytes(screenshot) if screenshot is not None and not screenshot.isNull() else None
        self._files: list[Attachment] = []
        self._sending = False
        self._relay = _Relay(self)
        self._relay.done.connect(self._on_done)
        self.delivery: Delivery | None = None

        self.bug_button = QtWidgets.QRadioButton("Ошибка", self)
        self.idea_button = QtWidgets.QRadioButton("Предложение", self)
        self.bug_button.setChecked(True)
        kinds = QtWidgets.QHBoxLayout()
        kinds.addWidget(self.bug_button)
        kinds.addWidget(self.idea_button)
        kinds.addStretch(1)

        self.title_edit = QtWidgets.QLineEdit(self)
        self.title_edit.setMaxLength(MAX_TITLE)
        self.title_edit.setPlaceholderText("Коротко: что случилось или что предлагаете")
        self.title_edit.textChanged.connect(self._update_controls)
        self.description_edit = QtWidgets.QPlainTextEdit(self)
        self.description_edit.setPlaceholderText("Подробно: что делали, что ожидали и что получилось")

        self.screenshot_check = QtWidgets.QCheckBox("Приложить снимок окна программы", self)
        self.preview = QtWidgets.QLabel(self)
        if self._screenshot is not None:
            self.screenshot_check.setChecked(True)
            preview = QtGui.QPixmap()
            preview.loadFromData(self._screenshot, "PNG")
            self.preview.setPixmap(
                preview.scaledToWidth(PREVIEW_WIDTH, QtCore.Qt.TransformationMode.SmoothTransformation)
            )
        else:
            self.screenshot_check.hide()
            self.preview.hide()
        self.screenshot_check.toggled.connect(self._update_controls)

        self.file_list = QtWidgets.QListWidget(self)
        self.file_list.setMaximumHeight(90)
        self.file_list.itemSelectionChanged.connect(self._update_controls)
        self.add_button = QtWidgets.QPushButton("Добавить файл…", self)
        self.add_button.setAutoDefault(False)
        self.add_button.clicked.connect(self.add_files)
        self.remove_button = QtWidgets.QPushButton("Убрать", self)
        self.remove_button.setAutoDefault(False)
        self.remove_button.clicked.connect(self.remove_file)
        file_buttons = QtWidgets.QVBoxLayout()
        file_buttons.addWidget(self.add_button)
        file_buttons.addWidget(self.remove_button)
        file_buttons.addStretch(1)
        files = QtWidgets.QHBoxLayout()
        files.addWidget(self.file_list, 1)
        files.addLayout(file_buttons)

        note = QtWidgets.QLabel(NOTE_TEXT, self)
        note.setWordWrap(True)
        self.status = QtWidgets.QLabel(self)
        self.status.setWordWrap(True)
        self.status.hide()

        buttons = QtWidgets.QDialogButtonBox(self)
        self.send_button = buttons.addButton("Отправить", QtWidgets.QDialogButtonBox.ButtonRole.AcceptRole)
        self.cancel_button = buttons.addButton(QtWidgets.QDialogButtonBox.StandardButton.Cancel)
        self.send_button.clicked.connect(self.send)
        self.cancel_button.clicked.connect(self.reject)

        form = QtWidgets.QFormLayout()
        # On macOS the fields keep their hint width by default: a long title was cut.
        form.setFieldGrowthPolicy(QtWidgets.QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        form.addRow("Тип:", kinds)
        form.addRow("Заголовок:", self.title_edit)
        form.addRow("Описание:", self.description_edit)
        form.addRow("", self.screenshot_check)
        form.addRow("", self.preview)
        form.addRow("Файлы:", files)
        layout = QtWidgets.QVBoxLayout(self)
        layout.addLayout(form)
        layout.addWidget(note)
        layout.addWidget(self.status)
        layout.addWidget(buttons)
        self.resize(560, 640)
        self._update_controls()

    # ----- Files -----
    def _screenshot_attached(self) -> bool:
        return self._screenshot is not None and self.screenshot_check.isChecked()

    def _attached(self) -> int:
        return len(self._files) + int(self._screenshot_attached())

    def add_files(self) -> None:
        names, _ = QtWidgets.QFileDialog.getOpenFileNames(self, "Приложить файлы", "", FILE_FILTER)
        problems = []
        for name in names:
            base = os.path.basename(name)
            try:
                problem = attachment_problem(base, os.path.getsize(name), self._attached())
                data = b"" if problem else Path(name).read_bytes()
            except OSError as error:
                problem = f"Файл {base} не читается: {error.strerror or error}"
            if problem:
                problems.append(problem)
                continue
            self._files.append(Attachment(base, data))
            self.file_list.addItem(base)
        if problems:
            QtWidgets.QMessageBox.warning(self, "Файлы не добавлены", "\n".join(problems))
        self._update_controls()

    def remove_file(self) -> None:
        row = self.file_list.currentRow()
        if 0 <= row < len(self._files):
            del self._files[row]
            self.file_list.takeItem(row)
        self._update_controls()

    # ----- Sending -----
    def report(self) -> FeedbackReport:
        files = [Attachment(SCREENSHOT_NAME, self._screenshot)] if self._screenshot_attached() else []
        return FeedbackReport(
            id=str(uuid.uuid4()),
            kind="bug" if self.bug_button.isChecked() else "idea",
            title=self.title_edit.text(),
            description=self.description_edit.toPlainText(),
            version=__version__,
            system=system_description(),
            log=self._log_text,
            files=tuple(files + self._files),
        )

    def send(self) -> None:
        if self._sending or not self.title_edit.text().strip():
            return
        report = self.report()
        self._set_sending(True)
        threading.Thread(target=self._deliver, args=(report,), name="feedback-send", daemon=True).start()

    def _deliver(self, report: FeedbackReport) -> None:
        try:
            result: object = self._submit(report)
        except Exception as error:  # noqa: BLE001 - shown to the user in the window's thread
            logger.exception("Feedback %s not sent", report.id)
            result = error
        self._relay.done.emit(result)

    def _on_done(self, result: object) -> None:
        self._set_sending(False)
        if isinstance(result, Delivery):
            self.delivery = result
            text = SENT_TEXT if result is Delivery.SENT else SAVED_TEXT
            QtWidgets.QMessageBox.information(self, "Отзыв", text)
            self.accept()
            return
        self.status.setText(f"Отзыв не отправлен: {result}")
        self.status.show()

    def _set_sending(self, sending: bool) -> None:
        self._sending = sending
        self.send_button.setText("Отправка…" if sending else "Отправить")
        if sending:
            self.status.hide()
        self._update_controls()

    def reject(self) -> None:
        if not self._sending:  # the result must come back to an open window
            super().reject()

    def _update_controls(self) -> None:
        idle = not self._sending
        for widget in (
            self.bug_button,
            self.idea_button,
            self.title_edit,
            self.description_edit,
            self.file_list,
        ):
            widget.setEnabled(idle)
        room = len(self._files) < MAX_FILES
        self.screenshot_check.setEnabled(idle and (self.screenshot_check.isChecked() or room))
        self.preview.setEnabled(self._screenshot_attached())
        self.add_button.setEnabled(idle and self._attached() < MAX_FILES)
        self.remove_button.setEnabled(idle and self.file_list.currentRow() >= 0)
        self.send_button.setEnabled(idle and bool(self.title_edit.text().strip()))
        self.cancel_button.setEnabled(idle)
