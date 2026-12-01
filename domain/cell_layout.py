"""Layout of the recording cells («Запись»): shared by the UI grid and the XLSX "Cells data" sheet."""

from collections.abc import Sequence
from typing import TypeVar

CELLS_PER_ROW = 3
INITIAL_CELL_ROWS = 2

T = TypeVar("T")


def cell_position(number: int, columns: int = CELLS_PER_ROW) -> tuple[int, int]:
    """Zero-based (row, column) of the 1-based cell `number` in a grid `columns` cells wide."""
    if number < 1:
        raise ValueError(f"Cell numbers start at 1, got {number}")
    return divmod(number - 1, columns)


def rows_for_cells(count: int, columns: int = CELLS_PER_ROW) -> int:
    """Whole rows needed so that cells 1..`count` fit; 0 when `count` <= 0."""
    return max(0, -(-count // columns))


def split_into_rows(items: Sequence[T], columns: int = CELLS_PER_ROW) -> list[list[T]]:
    """Consecutive rows of `columns` items; the last row may be shorter."""
    return [list(items[start : start + columns]) for start in range(0, len(items), columns)]
