"""Undo history of the data table (GitHub #20): what the user entered, one step per user
action.
"""

from collections import deque
from collections.abc import Sequence
from dataclasses import dataclass

UNDO_LIMIT = 100


@dataclass(frozen=True)
class InputChange:
    """One input cell before and after an action: a text, or a check mark as bool."""

    row: int
    column: int
    old: str | bool
    new: str | bool


class UndoHistory:
    def __init__(self, limit: int = UNDO_LIMIT) -> None:
        self._steps: deque[tuple[InputChange, ...]] = deque(maxlen=limit)

    def __len__(self) -> int:
        return len(self._steps)

    def push(self, changes: Sequence[InputChange]) -> None:
        if changes:
            self._steps.append(tuple(changes))

    def pop(self) -> tuple[InputChange, ...] | None:
        return self._steps.pop() if self._steps else None

    def clear(self) -> None:
        self._steps.clear()
