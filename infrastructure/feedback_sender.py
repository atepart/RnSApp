"""Delivery of reports to the feedback sheet: tools/feedback_sheet (Google Apps Script)."""

import json
import logging
import os
import re
from pathlib import Path
from typing import Any

import requests

from domain.feedback import FeedbackError

logger = logging.getLogger(__name__)

# The web app of the feedback sheet. It is public by design: the script limits the reports
# per day, and issues are made from them only by the owner of the sheet.
FEEDBACK_URL = (
    "https://script.google.com/macros/s/"
    "AKfycbxATBbnQp4kagric0OMlR54GlLozYgQrnPR7jpYOk5n1md3kE0bgiuHzGC1694E5mk_7g/exec"
)
# A screenshot and a few files take time to upload over a slow line.
TIMEOUT = (10, 90)
# Connections to Google break off now and then; the sheet drops a repeated report by its id.
ATTEMPTS = 2
OFFLINE_TEXT = "Нет связи с сервером отзывов."


class HttpFeedbackSender:
    def __init__(self, url: str = FEEDBACK_URL, session: requests.Session | None = None) -> None:
        self.url = url
        self.session = session or requests.Session()

    def send(self, payload: dict[str, Any]) -> None:
        for attempt in range(1, ATTEMPTS + 1):
            try:
                # Apps Script answers with a redirect to the result: requests follows it.
                response = self.session.post(self.url, json=payload, timeout=TIMEOUT)
                break
            except requests.RequestException as error:
                logger.warning("Feedback, attempt %d: %s", attempt, error)
                if attempt == ATTEMPTS:
                    raise FeedbackError(OFFLINE_TEXT, offline=True) from error
        if response.status_code != 200:
            raise FeedbackError(f"Сервер отзывов ответил {response.status_code}.", offline=True)
        try:
            answer = response.json()
        except ValueError as error:
            # An HTML page instead of JSON: Google is down or asks to sign in; try later.
            raise FeedbackError("Сервер отзывов прислал непонятный ответ.", offline=True) from error
        if not isinstance(answer, dict) or not answer.get("ok"):
            error_text = answer.get("error") if isinstance(answer, dict) else None
            raise FeedbackError(str(error_text or "Отзыв не принят."), offline=False)
        logger.info("Feedback %s delivered", payload.get("id"))


class FileFeedbackOutbox:
    """Reports that were not sent, one JSON file each, in the program's data folder."""

    def __init__(self, directory: str | os.PathLike) -> None:
        self.directory = Path(directory)

    def _path(self, report_id: str) -> Path:
        if not re.fullmatch(r"[A-Za-z0-9-]{8,64}", report_id):
            raise ValueError(f"Not a report id: {report_id!r}")
        return self.directory / f"{report_id}.json"

    def save(self, payload: dict[str, Any]) -> None:
        path = self._path(str(payload.get("id", "")))
        self.directory.mkdir(parents=True, exist_ok=True)
        part = path.with_suffix(".part")
        part.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        part.replace(path)  # a report is never left half written

    def pending(self) -> list[dict[str, Any]]:
        if not self.directory.is_dir():
            return []
        reports = []
        for path in sorted(self.directory.glob("*.json"), key=lambda item: item.stat().st_mtime):
            try:
                reports.append(json.loads(path.read_text(encoding="utf-8")))
            except (OSError, ValueError):
                logger.exception("Unreadable feedback file %s is left as it is", path)
        return reports

    def remove(self, report_id: str) -> None:
        self._path(report_id).unlink(missing_ok=True)
