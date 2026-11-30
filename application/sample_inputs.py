"""Checking numeric sample cells before a calculation: decimal-comma fixes and invalid-input warnings."""

from collections.abc import Iterable
from dataclasses import dataclass
from enum import Enum

from domain.decimal_input import DecimalInputError, normalize_decimal_text


class SampleField(Enum):
    """Numeric sample column; the value is the Russian noun used in warning messages."""

    DIAMETER = "диаметр"
    AREA = "площадь"
    RESISTANCE = "сопротивление"


@dataclass(frozen=True)
class SampleInput:
    """Raw text of one numeric cell of a sample row."""

    row: int
    sample: str
    field: SampleField
    text: str


@dataclass(frozen=True)
class InputCorrection:
    """Normalized text to write back into the cell at ``row`` / ``field``."""

    row: int
    field: SampleField
    text: str


@dataclass(frozen=True)
class InvalidSampleInput:
    """Samples whose ``field`` text cannot be read as a number, in input order without duplicates."""

    field: SampleField
    samples: tuple[str, ...]


@dataclass(frozen=True)
class SampleInputReport:
    """Result of checking sample inputs: cell corrections and invalid samples grouped per field."""

    corrections: tuple[InputCorrection, ...]
    invalid: tuple[InvalidSampleInput, ...]

    @property
    def is_valid(self) -> bool:
        return not self.invalid


def check_sample_inputs(inputs: Iterable[SampleInput]) -> SampleInputReport:
    """A correction for every input whose normalized text differs from its raw text (only for valid inputs);
    invalid inputs grouped per field. Empty text produces neither."""

    corrections: list[InputCorrection] = []
    invalid_samples: dict[SampleField, dict[str, None]] = {}  # dict keys keep first-seen order and drop repeats
    for item in inputs:
        try:
            normalized = normalize_decimal_text(item.text)
        except DecimalInputError:
            invalid_samples.setdefault(item.field, {})[item.sample] = None
            continue
        if normalized and normalized != item.text:
            corrections.append(InputCorrection(row=item.row, field=item.field, text=normalized))
    invalid = tuple(
        InvalidSampleInput(field=field, samples=tuple(samples)) for field, samples in invalid_samples.items()
    )
    return SampleInputReport(corrections=tuple(corrections), invalid=invalid)


def describe_invalid_inputs(report: SampleInputReport) -> str:
    """One warning line per invalid field, joined with newlines; "" when the report is valid."""

    return "\n".join(_describe(entry) for entry in report.invalid)


def _describe(entry: InvalidSampleInput) -> str:
    if len(entry.samples) == 1:
        return f"Проверьте {entry.field.value} образца {entry.samples[0]}"
    return f"Проверьте {entry.field.value} образцов {', '.join(entry.samples)}"
