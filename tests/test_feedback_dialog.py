"""«Справка → Сообщить об ошибке или предложении» (BACKLOG-20261216-4): the report window
and its menu item.
"""

import tempfile
import threading
import time
from collections.abc import Callable
from pathlib import Path
from unittest import mock

from PySide6 import QtGui, QtWidgets

from application.feedback import Delivery
from application.version import __version__
from domain.feedback import FeedbackError, FeedbackReport
from infrastructure.repository_memory import InMemoryCellRepository
from infrastructure.xlsx_io import XlsxCellIO
from tests.qt_case import QtTestCase
from ui.app import RnSApp
from ui.feedback_dialog import SAVED_TEXT, SCREENSHOT_NAME, SENT_TEXT, FeedbackDialog

PICK_FILES = "PySide6.QtWidgets.QFileDialog.getOpenFileNames"


class FakeSubmit:
    """Stands for FeedbackService.submit; with `hold` it answers only after `release`."""

    def __init__(self, result: object = Delivery.SENT, hold: bool = False) -> None:
        self.result = result
        self.reports = []
        self.release = threading.Event()
        if not hold:
            self.release.set()

    def __call__(self, report: FeedbackReport) -> object:
        self.release.wait(10)
        self.reports.append(report)
        if isinstance(self.result, Exception):
            raise self.result
        return self.result


class FeedbackTestCase(QtTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.messages = {}
        for kind in ("information", "warning"):
            patcher = mock.patch.object(QtWidgets.QMessageBox, kind)
            self.messages[kind] = patcher.start()
            self.addCleanup(patcher.stop)

    def wait_until(self, condition: Callable[[], object]) -> None:
        deadline = time.monotonic() + 10
        while not condition():
            assert time.monotonic() < deadline, "no answer in 10 s"
            self.app.processEvents()
            time.sleep(0.01)


class FeedbackDialogTests(FeedbackTestCase):
    def setUp(self) -> None:
        super().setUp()
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)

    def open(self, submit: FakeSubmit, screenshot: bool = True) -> FeedbackDialog:
        pixmap = None
        if screenshot:
            pixmap = QtGui.QPixmap(200, 100)
            pixmap.fill(QtGui.QColor("#3366cc"))
        dialog = self.keep(FeedbackDialog(submit, pixmap, "журнал"))
        dialog.show()
        self.process_events()
        return dialog

    def file(self, name: str, data: bytes = b"data") -> str:
        path = self.directory / name
        path.write_bytes(data)
        return str(path)

    def send(self, dialog: FeedbackDialog, submit: FakeSubmit, title: str = "Падает") -> None:
        dialog.title_edit.setText(title)
        dialog.send_button.click()
        self.wait_until(lambda: submit.reports)

    def files(self, dialog: FeedbackDialog) -> list[str]:
        items = dialog.file_list
        return [items.item(row).text() for row in range(items.count())]

    def test_send_needs_a_title(self) -> None:
        dialog = self.open(FakeSubmit())
        assert not dialog.send_button.isEnabled()
        dialog.title_edit.setText("   ")
        assert not dialog.send_button.isEnabled()
        dialog.title_edit.setText("Падает расчёт")
        assert dialog.send_button.isEnabled()

    def test_sent_report_carries_the_texts_and_the_screenshot(self) -> None:
        submit = FakeSubmit()
        dialog = self.open(submit)
        assert dialog.screenshot_check.isChecked()
        dialog.idea_button.setChecked(True)
        dialog.description_edit.setPlainText("Добавить экспорт в CSV.")
        self.send(dialog, submit, "Экспорт в CSV")
        self.wait_until(lambda: not dialog.isVisible())

        report = submit.reports[0]
        assert (report.kind, report.title) == ("idea", "Экспорт в CSV")
        assert report.description == "Добавить экспорт в CSV."
        assert (report.version, report.log) == (__version__, "журнал")
        assert [file.name for file in report.files] == [SCREENSHOT_NAME]
        assert report.files[0].data.startswith(b"\x89PNG")
        assert dialog.delivery is Delivery.SENT
        assert self.messages["information"].call_args.args[2] == SENT_TEXT

    def test_screenshot_can_be_left_out(self) -> None:
        submit = FakeSubmit()
        dialog = self.open(submit)
        dialog.screenshot_check.setChecked(False)
        self.send(dialog, submit)
        assert submit.reports[0].files == ()
        assert submit.reports[0].kind == "bug"

    def test_no_screenshot_offered_without_one(self) -> None:
        dialog = self.open(FakeSubmit(), screenshot=False)
        assert dialog.screenshot_check.isHidden()
        assert dialog.preview.isHidden()

    def test_kept_report_is_explained(self) -> None:
        submit = FakeSubmit(Delivery.SAVED)
        dialog = self.open(submit)
        self.send(dialog, submit)
        self.wait_until(lambda: not dialog.isVisible())
        assert self.messages["information"].call_args.args[2] == SAVED_TEXT

    def test_refusal_keeps_the_window_and_the_texts(self) -> None:
        submit = FakeSubmit(FeedbackError("Нет заголовка.", offline=False))
        dialog = self.open(submit)
        self.send(dialog, submit)
        self.wait_until(lambda: dialog.status.isVisible())
        assert dialog.status.text() == "Отзыв не отправлен: Нет заголовка."
        assert dialog.isVisible()
        assert dialog.title_edit.text() == "Падает"
        assert dialog.send_button.isEnabled()
        assert dialog.send_button.text() == "Отправить"

    def test_window_waits_for_the_answer(self) -> None:
        submit = FakeSubmit(hold=True)
        dialog = self.open(submit)
        dialog.title_edit.setText("Падает")
        dialog.send_button.click()
        assert dialog.send_button.text() == "Отправка…"
        for widget in (
            dialog.send_button,
            dialog.cancel_button,
            dialog.title_edit,
            dialog.add_button,
        ):
            assert not widget.isEnabled()
        dialog.reject()  # Escape or the close button
        dialog.send()  # a second press
        self.process_events()
        assert dialog.isVisible()

        submit.release.set()
        self.wait_until(lambda: not dialog.isVisible())
        assert len(submit.reports) == 1

    def test_files_are_checked_added_and_removed(self) -> None:
        picked = [
            self.file("снимок.png", b"\x89PNG"),
            self.file("notes.txt"),
            self.file("program.exe"),
            self.file("empty.png", b""),
        ]
        dialog = self.open(FakeSubmit())
        with mock.patch(PICK_FILES, return_value=(picked, "")):
            dialog.add_files()
        assert self.files(dialog) == ["снимок.png", "notes.txt"]
        warning = self.messages["warning"].call_args.args[2]
        assert "program.exe" in warning
        assert "empty.png" in warning

        dialog.file_list.setCurrentRow(0)
        assert dialog.remove_button.isEnabled()
        dialog.remove_file()
        assert self.files(dialog) == ["notes.txt"]

        submit = FakeSubmit()
        dialog._submit = submit
        self.send(dialog, submit)
        report = submit.reports[0]
        assert [file.name for file in report.files] == [SCREENSHOT_NAME, "notes.txt"]
        assert report.files[1].data == b"data"

    def test_at_most_five_files_with_the_screenshot(self) -> None:
        dialog = self.open(FakeSubmit())
        four = [self.file(f"{number}.txt") for number in range(4)]
        with mock.patch(PICK_FILES, return_value=(four, "")):
            dialog.add_files()
        assert not dialog.add_button.isEnabled()

        dialog.screenshot_check.setChecked(False)
        assert dialog.add_button.isEnabled()
        with mock.patch(PICK_FILES, return_value=([self.file("fifth.csv")], "")):
            dialog.add_files()
        assert len(self.files(dialog)) == 5
        assert not dialog.add_button.isEnabled()
        assert not dialog.screenshot_check.isEnabled()  # no room to put it back
        self.messages["warning"].assert_not_called()

    def test_fields_take_the_whole_width_on_every_system(self) -> None:
        dialog = self.open(FakeSubmit())
        form = dialog.findChild(QtWidgets.QFormLayout)
        grow = QtWidgets.QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow
        assert form.fieldGrowthPolicy() == grow
        assert dialog.title_edit.width() == dialog.description_edit.width()

    def test_cancel_closes_without_sending(self) -> None:
        submit = FakeSubmit()
        dialog = self.open(submit)
        dialog.title_edit.setText("Падает")
        dialog.cancel_button.click()
        self.process_events()
        assert not dialog.isVisible()
        assert dialog.result() == QtWidgets.QDialog.DialogCode.Rejected
        assert submit.reports == []


class FeedbackMenuTests(FeedbackTestCase):
    def window(self, feedback: object = None) -> RnSApp:
        window = self.keep(RnSApp(repo=InMemoryCellRepository(), excel_io=XlsxCellIO(), feedback=feedback))
        window.resize(1400, 900)
        window.show()
        self.process_events()
        return window

    def service(self, pending: tuple = ()) -> mock.Mock:
        service = mock.Mock()
        service.outbox.pending.return_value = list(pending)
        service.resend_pending.return_value = len(pending)
        return service

    def test_item_is_off_without_a_receiver(self) -> None:
        window = self.window()
        assert window.feedback_action in window.help_menu.actions()
        assert not window.feedback_action.isEnabled()

    def test_item_opens_the_window_with_a_snapshot_of_the_program(self) -> None:
        service = self.service()
        window = self.window(service)
        assert window.feedback_action.text() == "Сообщить об ошибке или предложении"
        assert window.feedback_action.isEnabled()
        with mock.patch("ui.app.FeedbackDialog") as dialog:
            window.feedback_action.trigger()
        submit, screenshot, log_text, parent = dialog.call_args.args
        assert submit is service.submit
        assert not screenshot.isNull()
        assert isinstance(log_text, str)
        assert parent is window
        dialog.return_value.exec.assert_called_once()

    def test_kept_reports_are_sent_in_the_background(self) -> None:
        service = self.service(pending=({"id": "report-1"},))
        window = self.window(service)
        window.resend_feedback()
        self.wait_until(lambda: service.resend_pending.called)

    def test_nothing_is_sent_when_nothing_is_kept(self) -> None:
        service = self.service()
        window = self.window(service)
        window.resend_feedback()
        self.process_events()
        service.resend_pending.assert_not_called()
