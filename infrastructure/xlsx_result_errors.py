"""Error formulas of the results table on an exported cell sheet (issue #20).

Ошибка ухода = √(Σ(уход − суммарный уход)² / n), n — число выбранных образцов;
ошибка, % = ошибка / |величина| · 100.
"""

from domain.constants import ParamTableColumns

# Percent columns exist only in the file, each right after its error: ParamTableColumns
# also drives the on-screen table.
ERROR_PERCENT_HEADERS: dict[ParamTableColumns, str] = {
    ParamTableColumns.DRIFT_ERROR: "Ошибка ухода (%)",
    ParamTableColumns.RNS_ERROR: "Ошибка RnS (%)",
}


def drift_error_formula(deviations: str) -> str:
    """Root mean square of deviations in an Excel range such as L2:L81.

    COUNT and SUMSQ skip the empty strings of unselected rows.
    """
    count = f"COUNT({deviations})"
    return f'=IF({count}=0,"",SQRT(SUMSQ({deviations})/{count}))'


def error_percent_formula(error: str, base: str) -> str:
    """Use the absolute base because total drift is usually negative."""
    return f'=IFERROR({error}/ABS({base})*100,"")'
