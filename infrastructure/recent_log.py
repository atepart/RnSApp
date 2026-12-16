"""The last log records of this run, kept in memory to go with a report about an error."""

import collections
import logging

FORMAT = "%(asctime)s [%(levelname)s] %(name)s: %(message)s"


class RecentLogHandler(logging.Handler):
    def __init__(self, capacity: int = 300) -> None:
        super().__init__()
        self.lines: collections.deque[str] = collections.deque(maxlen=capacity)
        self.setFormatter(logging.Formatter(FORMAT, datefmt="%H:%M:%S"))

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self.lines.append(self.format(record))
        except Exception:  # noqa: BLE001 - logging must never break the program
            self.handleError(record)

    def text(self) -> str:
        return "\n".join(self.lines)


# main.py adds it to the root logger; without that it stays empty.
recent_log = RecentLogHandler()
