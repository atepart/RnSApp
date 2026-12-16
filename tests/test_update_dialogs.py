"""Texts of the update windows (GitHub #20); nothing is downloaded."""

import unittest
import zipfile
from types import SimpleNamespace
from unittest import mock

import requests
from PySide6 import QtWidgets

from tests.qt_case import QtTestCase
from ui import update_dialogs
from ui.russian import install_russian


def release(tag: str, *, prerelease: bool) -> SimpleNamespace:
    return SimpleNamespace(
        tag=tag,
        published_at="2026-12-01",
        prerelease=prerelease,
        body="",
        asset=SimpleNamespace(download_url="https://example.invalid/a.zip"),
    )


def button_texts(dialog: QtWidgets.QDialog) -> set[str]:
    return {button.text() for button in dialog.findChildren(QtWidgets.QPushButton)}


class UpdateDialogTests(QtTestCase):
    def test_prerelease_and_buttons_are_russian(self) -> None:
        install_russian(self.app)
        beta = release("201b1", prerelease=True)
        releases = [beta, release("113", prerelease=False)]
        picker = self.keep(update_dialogs.ReleasePickerDialog(releases))
        detail = self.keep(update_dialogs.ReleaseDetailDialog(beta))
        rows = [picker.listw.item(row).text() for row in range(2)]
        assert rows[0].endswith("[предварительная версия]")
        assert "предварительная" not in rows[1]
        header = detail.findChild(QtWidgets.QLabel).text()
        assert header.endswith("(предварительная версия)")
        assert button_texts(picker) == {
            "Отмена",
            "Подробнее",
            "Скачать вручную",
            "Обновить автоматически",
        }
        assert button_texts(detail) == {"Выбрать", "Закрыть"}

    def test_download_errors_are_explained_in_russian(self) -> None:
        response = requests.Response()
        response.status_code = 404
        for error, text in (
            (requests.ConnectTimeout("timed out"), "сервер не ответил вовремя."),
            (requests.ReadTimeout("timed out"), "сервер не ответил вовремя."),
            (requests.ConnectionError("refused"), "нет соединения с сервером."),
            (
                requests.HTTPError("404 Client Error", response=response),
                "сервер вернул ошибку 404.",
            ),
            (zipfile.BadZipFile("not a zip"), "скачанный архив повреждён."),
            (OSError("Диск заполнен"), "Диск заполнен"),
        ):
            worker = update_dialogs.DownloadReleaseWorker("https://example.invalid/a.zip")
            messages: list[str] = []
            worker.error.connect(messages.append)
            failing = mock.patch.object(requests, "get", side_effect=error)
            with failing, self.assertLogs("ui.update_dialogs", "ERROR"):
                worker.run()
            assert messages == [text]


if __name__ == "__main__":
    unittest.main()
