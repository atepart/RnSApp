"""Bridge between the data table and the sample input check of the application layer."""

from collections.abc import Iterable

from application.sample_inputs import InputCorrection, SampleField, SampleInput
from domain.constants import DataTableColumns
from ui.widgets.tables.data_table import DataTable

_FIELD_COLUMNS: dict[SampleField, DataTableColumns] = {
    SampleField.DIAMETER: DataTableColumns.DIAMETER,
    SampleField.AREA: DataTableColumns.SAMPLE_AREA,
    SampleField.RESISTANCE: DataTableColumns.RESISTANCE,
}


def _size_field(table: DataTable) -> SampleField:
    mode = getattr(table, "sample_size_input_mode", "diameter")
    return SampleField.AREA if mode == "area" else SampleField.DIAMETER


def _cell_text(table: DataTable, row: int, column: DataTableColumns) -> str:
    item = table.item(row, column.index)
    return item.text() if item is not None else ""


def read_sample_inputs(table: DataTable) -> list[SampleInput]:
    """Typed size (diameter or area, by input mode) and Rn of every selected row."""
    fields = (_size_field(table), SampleField.RESISTANCE)
    inputs: list[SampleInput] = []
    for row in range(table.rowCount()):
        checkbox = table.get_row_checkbox(row)
        if not (checkbox and checkbox.isChecked()):
            continue
        sample = _cell_text(table, row, DataTableColumns.NUMBER).strip() or str(row + 1)
        inputs.extend(
            SampleInput(row=row, sample=sample, field=field, text=_cell_text(table, row, _FIELD_COLUMNS[field]))
            for field in fields
        )
    return inputs


def apply_input_corrections(table: DataTable, corrections: Iterable[InputCorrection]) -> None:
    """Write normalized numbers back so the user sees exactly what is calculated."""
    with table.silently():
        for correction in corrections:
            item = table.item(correction.row, _FIELD_COLUMNS[correction.field].index)
            if item is not None:
                item.setText(correction.text)
