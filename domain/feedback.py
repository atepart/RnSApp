"""A report about an error or a suggestion, sent from the program to the developer.

The limits repeat those of the receiving script, tools/feedback_sheet/Code.gs: a report the
script would refuse is caught here, before it is sent.
"""

import base64
import os
from dataclasses import dataclass, field
from typing import Any

KINDS = {"bug": "Ошибка", "idea": "Предложение"}
MAX_TITLE = 200
MAX_TEXT = 20000
MAX_FILES = 5
MAX_FILE_BYTES = 5 * 1024 * 1024
FILE_TYPES = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".txt": "text/plain",
    ".csv": "text/csv",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
}


class FeedbackError(Exception):
    """The report was not delivered. `offline`: no answer from the receiver, worth retrying later."""

    def __init__(self, message: str, *, offline: bool) -> None:
        super().__init__(message)
        self.offline = offline


@dataclass(frozen=True)
class Attachment:
    name: str
    data: bytes

    @property
    def mime_type(self) -> str:
        return FILE_TYPES.get(os.path.splitext(self.name)[1].lower(), "")


@dataclass(frozen=True)
class FeedbackReport:
    id: str
    kind: str
    title: str
    description: str = ""
    version: str = ""
    system: str = ""
    log: str = ""
    files: tuple[Attachment, ...] = field(default=())

    def payload(self) -> dict[str, Any]:
        """The JSON body the receiving script takes."""
        return {
            "id": self.id,
            "type": self.kind,
            "title": self.title.strip()[:MAX_TITLE],
            "description": self.description.strip()[:MAX_TEXT],
            "version": self.version,
            "system": self.system,
            # The end of the log is what led to the problem.
            "log": self.log[-MAX_TEXT:],
            "files": [
                {
                    "name": file.name,
                    "type": file.mime_type,
                    "data": base64.b64encode(file.data).decode("ascii"),
                }
                for file in self.files
            ],
        }


def attachment_problem(name: str, size: int, attached: int) -> str | None:
    """Why a file cannot be added to a report that already has `attached` files; None if it can."""
    if attached >= MAX_FILES:
        return f"Можно приложить не больше {MAX_FILES} файлов."
    if os.path.splitext(name)[1].lower() not in FILE_TYPES:
        return f"Файл {name}: подходят только PNG, JPEG, TXT, CSV и XLSX."
    if size == 0:
        return f"Файл {name} пустой."
    if size > MAX_FILE_BYTES:
        return f"Файл {name} больше {MAX_FILE_BYTES // (1024 * 1024)} МБ."
    return None
