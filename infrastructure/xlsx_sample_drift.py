"""Per-sample drift columns appended to the data block of an exported cell sheet (issue #18).

Уход = D_ACAD − √(4·(RnS/Rn)/π). Ошибка ухода = уход − суммарный уход.
"""

from dataclasses import dataclass

from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

SAMPLE_DRIFT_HEADERS: tuple[str, ...] = ("Уход (мкм)", "Ошибка ухода (мкм)")
_NUMBER_FORMAT = "0.000"
_CENTER = Alignment(horizontal="center", vertical="center")


@dataclass(frozen=True)
class SampleDriftRefs:
    """Excel references one row's drift formulas are built from, e.g. "D5", "I5", "$N$2", "$C5"."""

    diameter: str
    rns_over_rn: str
    total_drift: str
    selected: str | None = None


def sample_drift_formulas(refs: SampleDriftRefs, sample_drift: str) -> tuple[str, str]:
    """Formulas of «Уход» and «Ошибка ухода (мкм)» for one row; ``sample_drift``
    references its own «Уход» cell.
    """
    cores = (
        f"{refs.diameter}-SQRT(4*{refs.rns_over_rn}/PI())",
        f"{sample_drift}-{refs.total_drift}",
    )
    return tuple(_guarded(core, refs.selected) for core in cores)


def write_sample_drift_header(ws: Worksheet, first_column: int) -> None:
    for offset, title in enumerate(SAMPLE_DRIFT_HEADERS):
        cell = ws.cell(row=1, column=first_column + offset, value=title)
        cell.font = Font(bold=True)
        cell.border = Border(bottom=Side(style="medium"))
        cell.alignment = _CENTER


def write_sample_drift_row(ws: Worksheet, row: int, first_column: int, refs: SampleDriftRefs) -> None:
    formulas = sample_drift_formulas(
        refs,
        sample_drift=f"{get_column_letter(first_column)}{row}",
    )
    for offset, formula in enumerate(formulas):
        cell = ws.cell(row=row, column=first_column + offset, value=formula)
        cell.number_format = _NUMBER_FORMAT
        cell.alignment = _CENTER


def _guarded(core: str, selected: str | None) -> str:
    formula = f'IFERROR({core},"")'
    return f'=IF({selected},{formula},"")' if selected else f"={formula}"
