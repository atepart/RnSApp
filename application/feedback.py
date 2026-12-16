"""Sending reports from the program: at once, or later if there is no connection."""

import enum
import logging

from domain.feedback import FeedbackError, FeedbackReport
from domain.ports import FeedbackOutbox, FeedbackSender

logger = logging.getLogger(__name__)


class Delivery(enum.Enum):
    SENT = "sent"
    SAVED = "saved"  # no connection: sent with the next start of the program


class FeedbackService:
    def __init__(self, sender: FeedbackSender, outbox: FeedbackOutbox) -> None:
        self.sender = sender
        self.outbox = outbox

    def submit(self, report: FeedbackReport) -> Delivery:
        """Send the report or keep it for later; a refusal of the receiver is raised as FeedbackError."""
        payload = report.payload()
        try:
            self.sender.send(payload)
        except FeedbackError as error:
            if not error.offline:
                raise
            logger.warning("Feedback %s is kept for later: %s", report.id, error)
            self.outbox.save(payload)
            return Delivery.SAVED
        return Delivery.SENT

    def resend_pending(self) -> int:
        """Send the kept reports; stop at the first one without a connection. Returns how many were sent."""
        sent = 0
        for payload in self.outbox.pending():
            report_id = str(payload.get("id", ""))
            try:
                self.sender.send(payload)
            except FeedbackError as error:
                if error.offline:
                    logger.info("Feedback outbox: still no connection (%s)", error)
                    break
                # The receiver will refuse it every time; the user was told when it was written.
                logger.warning("Feedback %s refused and dropped: %s", report_id, error)
            else:
                sent += 1
            self.outbox.remove(report_id)
        return sent
