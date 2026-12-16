"""Reports from the program: the payload, the sending, the outbox and their coordination
(BACKLOG-20261216-4). The receiving script itself: tests/test_feedback_sheet_script.py.
"""

import base64
import json
import tempfile
import unittest
from pathlib import Path

import requests

from application.feedback import Delivery, FeedbackService
from domain.feedback import MAX_FILE_BYTES, MAX_TEXT, Attachment, FeedbackError, FeedbackReport, attachment_problem
from infrastructure.feedback_sender import FEEDBACK_URL, TIMEOUT, FileFeedbackOutbox, HttpFeedbackSender
from infrastructure.recent_log import RecentLogHandler

REPORT_ID = "2f0e7a4c-7d1b-4c55-9a3e-0c2b9d1f6a11"


def make_report(**changes) -> FeedbackReport:
    values = {
        "id": REPORT_ID,
        "kind": "bug",
        "title": "  Падает расчёт  ",
        "description": "Нажал «Рассчитать».",
        "version": "201",
        "system": "Windows 11",
        "log": "строка журнала",
        "files": (
            Attachment("окно программы.png", b"\x89PNG"),
            Attachment("данные.XLSX", b"PK"),
        ),
    }
    values.update(changes)
    return FeedbackReport(**values)


class PayloadTests(unittest.TestCase):
    def test_payload_has_the_fields_of_the_receiving_script(self) -> None:
        payload = make_report().payload()
        assert payload["id"] == REPORT_ID
        assert payload["type"] == "bug"
        assert payload["title"] == "Падает расчёт"
        assert payload["version"] == "201"
        assert payload["files"] == [
            {
                "name": "окно программы.png",
                "type": "image/png",
                "data": base64.b64encode(b"\x89PNG").decode(),
            },
            {
                "name": "данные.XLSX",
                "type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                "data": base64.b64encode(b"PK").decode(),
            },
        ]
        json.dumps(payload)  # it goes as JSON

    def test_the_end_of_a_long_log_is_kept(self) -> None:
        log = "начало\n" + "x" * MAX_TEXT + "\nTraceback: конец"
        sent = make_report(log=log).payload()["log"]
        assert len(sent) == MAX_TEXT
        assert sent.endswith("Traceback: конец")

    def test_attachment_problems(self) -> None:
        assert attachment_problem("снимок.PNG", 10, 0) is None
        assert attachment_problem("data.csv", MAX_FILE_BYTES, 4) is None
        assert "не больше 5" in attachment_problem("a.png", 10, 5)
        assert "только PNG" in attachment_problem("program.exe", 10, 0)
        assert "только PNG" in attachment_problem("без расширения", 10, 0)
        assert "пустой" in attachment_problem("a.png", 0, 0)
        assert "больше 5 МБ" in attachment_problem("a.png", MAX_FILE_BYTES + 1, 0)


class FakeResponse:
    def __init__(self, status: int = 200, body: object = None, text: str | None = None) -> None:
        self.status_code = status
        self._body = body
        self._text = text

    def json(self) -> object:
        if self._text is not None:
            return json.loads(self._text)
        return self._body


class FakeSession:
    """Gives the replies in turn; the last one again and again."""

    def __init__(self, *replies: object) -> None:
        self.replies = list(replies)
        self.calls: list[tuple[str, dict]] = []

    def post(self, url: str, **kwargs) -> FakeResponse:
        self.calls.append((url, kwargs))
        reply = self.replies.pop(0) if len(self.replies) > 1 else self.replies[0]
        if isinstance(reply, Exception):
            raise reply
        return reply


class SenderTests(unittest.TestCase):
    def send(self, *replies: object) -> FakeSession:
        session = FakeSession(*replies)
        HttpFeedbackSender(session=session).send({"id": REPORT_ID})
        return session

    def failure(self, *replies: object) -> FeedbackError:
        with self.assertRaises(FeedbackError) as caught:
            self.send(*replies)
        return caught.exception

    def test_accepted_report(self) -> None:
        session = self.send(FakeResponse(body={"ok": True, "id": REPORT_ID}))
        assert session.calls == [(FEEDBACK_URL, {"json": {"id": REPORT_ID}, "timeout": TIMEOUT})]

    def test_a_broken_connection_is_tried_once_more(self) -> None:
        broken = requests.exceptions.SSLError("SSL_ERROR_SYSCALL")
        session = self.send(broken, FakeResponse(body={"ok": True, "id": REPORT_ID}))
        assert len(session.calls) == 2

    def test_no_third_attempt(self) -> None:
        session = FakeSession(requests.ConnectionError("down"))
        with self.assertRaises(FeedbackError):
            HttpFeedbackSender(session=session).send({"id": REPORT_ID})
        assert len(session.calls) == 2

    def test_refusal_is_not_repeated(self) -> None:
        session = FakeSession(FakeResponse(body={"ok": False, "error": "Нет заголовка."}))
        with self.assertRaises(FeedbackError):
            HttpFeedbackSender(session=session).send({"id": REPORT_ID})
        assert len(session.calls) == 1

    def test_repeated_report_counts_as_delivered(self) -> None:
        self.send(FakeResponse(body={"ok": True, "id": REPORT_ID, "duplicate": True}))

    def test_refusal_is_final_and_keeps_the_reason(self) -> None:
        error = self.failure(FakeResponse(body={"ok": False, "error": "Нет заголовка."}))
        assert not error.offline
        assert str(error) == "Нет заголовка."

    def test_no_connection_is_worth_a_retry(self) -> None:
        for reply in (
            requests.ConnectionError("down"),
            requests.Timeout("slow"),
            requests.exceptions.SSLError("SSL_ERROR_SYSCALL"),
            FakeResponse(status=500),
            FakeResponse(text="<html>Вход в аккаунт Google</html>"),
        ):
            with self.subTest(reply=reply):
                assert self.failure(reply).offline


class OutboxTests(unittest.TestCase):
    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name) / "feedback_outbox"
        self.outbox = FileFeedbackOutbox(self.directory)

    def test_kept_report_survives_a_restart(self) -> None:
        assert self.outbox.pending() == []  # no folder yet
        payload = make_report().payload()
        self.outbox.save(payload)
        assert FileFeedbackOutbox(self.directory).pending() == [payload]
        assert [path.name for path in self.directory.iterdir()] == [f"{REPORT_ID}.json"]
        self.outbox.remove(REPORT_ID)
        self.outbox.remove(REPORT_ID)  # a second removal is harmless
        assert self.outbox.pending() == []

    def test_unreadable_file_is_skipped(self) -> None:
        self.outbox.save(make_report().payload())
        (self.directory / "00000000-broken.json").write_text("{", encoding="utf-8")
        assert [payload["id"] for payload in self.outbox.pending()] == [REPORT_ID]

    def test_a_strange_id_never_becomes_a_path(self) -> None:
        with self.assertRaises(ValueError):
            self.outbox.save({"id": "../../outside"})
        with self.assertRaises(ValueError):
            self.outbox.remove("../x")


class FakeSender:
    def __init__(self, *replies: Exception | None) -> None:
        self.replies = list(replies)
        self.sent: list[str] = []

    def send(self, payload: dict) -> None:
        reply = self.replies.pop(0) if self.replies else None
        if reply is not None:
            raise reply
        self.sent.append(payload["id"])


class MemoryOutbox:
    def __init__(self, *payloads: dict) -> None:
        self.payloads = {payload["id"]: payload for payload in payloads}

    def save(self, payload: dict) -> None:
        self.payloads[payload["id"]] = payload

    def pending(self) -> list[dict]:
        return list(self.payloads.values())

    def remove(self, report_id: str) -> None:
        self.payloads.pop(report_id, None)


OFFLINE = FeedbackError("Нет связи с сервером отзывов.", offline=True)
REFUSED = FeedbackError("Нет заголовка.", offline=False)


class ServiceTests(unittest.TestCase):
    def test_sent_at_once(self) -> None:
        sender, outbox = FakeSender(), MemoryOutbox()
        assert FeedbackService(sender, outbox).submit(make_report()) is Delivery.SENT
        assert sender.sent == [REPORT_ID]
        assert outbox.pending() == []

    def test_kept_without_a_connection(self) -> None:
        outbox = MemoryOutbox()
        assert FeedbackService(FakeSender(OFFLINE), outbox).submit(make_report()) is Delivery.SAVED
        assert outbox.pending() == [make_report().payload()]

    def test_refusal_reaches_the_user_and_is_not_kept(self) -> None:
        outbox = MemoryOutbox()
        with self.assertRaises(FeedbackError):
            FeedbackService(FakeSender(REFUSED), outbox).submit(make_report())
        assert outbox.pending() == []

    def test_kept_reports_are_sent_until_the_connection_fails(self) -> None:
        first, second, third = ({"id": f"report-{number}"} for number in range(1, 4))
        sender = FakeSender(None, OFFLINE)
        outbox = MemoryOutbox(first, second, third)
        assert FeedbackService(sender, outbox).resend_pending() == 1
        assert sender.sent == ["report-1"]
        assert outbox.pending() == [second, third]

    def test_refused_kept_report_is_dropped(self) -> None:
        sender = FakeSender(REFUSED)
        outbox = MemoryOutbox({"id": "report-1"}, {"id": "report-2"})
        assert FeedbackService(sender, outbox).resend_pending() == 1
        assert sender.sent == ["report-2"]
        assert outbox.pending() == []


class RecentLogTests(unittest.TestCase):
    def test_only_the_last_records_are_kept(self) -> None:
        import logging

        handler = RecentLogHandler(capacity=2)
        logger = logging.getLogger("tests.recent_log")
        logger.addHandler(handler)
        self.addCleanup(logger.removeHandler, handler)
        logger.setLevel(logging.INFO)
        for number in range(3):
            logger.info("запись %d", number)
        lines = handler.text().splitlines()
        assert len(lines) == 2
        assert lines[0].endswith("tests.recent_log: запись 1")
        assert "[INFO]" in lines[1]


if __name__ == "__main__":
    unittest.main()
