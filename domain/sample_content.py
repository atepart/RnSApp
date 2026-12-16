"""Input values used to detect changes in a recorded cell (#20).

Skip row numbers and calculated columns, which can change during calculation.
"""

from collections.abc import Iterable
from dataclasses import dataclass

from domain.constants import DataTableColumns
from domain.models import InitialDataItem

TOLERANCE = 1e-6
SIZE_COLUMNS = {
    "diameter": DataTableColumns.DIAMETER,
    "area": DataTableColumns.SAMPLE_AREA,
}


@dataclass(frozen=True)
class SampleContent:
    """One filled row; numbers are floats, unreadable ones stay as typed, empty ones are
    "".
    """

    row: int
    name: str
    selected: bool
    size: float | str
    resistance: float | str

    def matches(self, other: "SampleContent") -> bool:
        return (
            self.row == other.row
            and self.name == other.name
            and self.selected == other.selected
            and _same_number(self.size, other.size)
            and _same_number(self.resistance, other.resistance)
        )


def sample_content(
    row: int,
    name: object,
    selected: bool,
    size: object,
    resistance: object,
) -> SampleContent | None:
    """The row's content, or None if it is empty.

    Only complete measurements can be part of the fit.
    """
    name_text = "" if name is None else str(name).strip()
    size_value, resistance_value = _number(size), _number(resistance)
    if name_text == "" and size_value == "" and resistance_value == "":
        return None
    used = bool(selected) and size_value != "" and resistance_value != ""
    return SampleContent(row, name_text, used, size_value, resistance_value)


def saved_content(
    initial_data: Iterable[InitialDataItem],
    mode: str,
) -> tuple[SampleContent, ...]:
    """Content of a recorded cell; `mode` is its sample size input mode."""
    rows: dict[int, dict[int, object]] = {}
    for item in initial_data:
        rows.setdefault(item["row"], {})[item["col"]] = item["value"]
    size_column = SIZE_COLUMNS.get(mode, DataTableColumns.DIAMETER)
    contents = (
        sample_content(
            row=row,
            name=values.get(DataTableColumns.NAME.index),
            selected=str(values.get(DataTableColumns.SELECT.index)) == "True",
            size=values.get(size_column.index),
            resistance=values.get(DataTableColumns.RESISTANCE.index),
        )
        for row, values in sorted(rows.items())
    )
    return tuple(content for content in contents if content is not None)


def same_content(
    first: Iterable[SampleContent],
    second: Iterable[SampleContent],
) -> bool:
    first, second = tuple(first), tuple(second)
    pairs = zip(first, second)
    return len(first) == len(second) and all(a.matches(b) for a, b in pairs)


def _number(value: object) -> float | str:
    if value is None or str(value).strip() in ("", "None"):
        return ""
    try:
        return DataTableColumns.RESISTANCE.parse(str(value))
    except ValueError:
        return str(value).strip()


def _same_number(first: float | str, second: float | str) -> bool:
    if isinstance(first, float) and isinstance(second, float):
        return abs(first - second) <= TOLERANCE
    return first == second
