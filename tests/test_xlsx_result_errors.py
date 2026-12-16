"""Error columns, chart and loading of exported cell sheets (issue #20, section 3)."""

import math
import statistics
import tempfile
import unittest
from collections.abc import Callable
from pathlib import Path

import openpyxl
from openpyxl.formula import Tokenizer
from openpyxl.worksheet.worksheet import Worksheet

from domain.constants import DataTableColumns, ParamTableColumns
from domain.models import InitialDataItem, InitialDataItemList
from infrastructure.repository_memory import InMemoryCellRepository
from infrastructure.xlsx_io import XlsxCellIO
from infrastructure.xlsx_result_errors import drift_error_formula, error_percent_formula

# Issue #20, picture 14: (selected, diameter, resistance); the last two rows are empty.
ISSUE_SAMPLES: tuple[tuple[bool, float | str, float | str], ...] = (
    (False, 7.98, ""),
    (True, 11.28, 15.64),
    (True, 13.82, 11.10),
    (True, 16.93, 7.44),
    (True, 19.55, 5.68),
    (False, 21.82, 6.0),
    (True, 7.98, 33.38),
    (True, 11.28, 16.97),
    (True, 13.82, 11.49),
    (True, 16.93, 7.78),
    (True, 19.55, 5.94),
    (True, 21.82, 4.88),
    (False, "", ""),
    (False, "", ""),
)
# Inputs read back from the results table; all differ, so a mixed-up column cannot go
# unnoticed.
PARAMETERS = {
    "rn_consistent": 0.125,
    "allowed_error": 3.75,
    "planned_drift": 0.45,
    "s_custom1": 1.1,
    "s_custom2": 2.2,
    "s_custom3": 3.3,
    "mean_excluded": True,
    "sample_size_input_mode": "area",
}
RESULT_HEADERS = {
    "N": "Наклон",
    "O": "Пересечение",
    "P": "Суммарный Уход",
    "Q": "RnS",
    "R": "Ошибка ухода",
    "S": "Ошибка ухода (%)",
    "T": "Ошибка RnS",
    "U": "Ошибка RnS (%)",
    "V": "Последовательное R",
    "W": "Допустимое отклонение (%)",
    "X": "Заложенный уход (μm)",
    "Y": "Заданная площадь S1 (μm²)",
    "Z": "Заданная площадь S2 (μm²)",
    "AA": "Заданная площадь S3 (μm²)",
    "AB": "S-1 (μm²)",
    "AC": "S-2 (μm²)",
    "AD": "S-3 (μm²)",
    "AE": "Не учитывать",
    "AF": "Режим ввода размера",
}
# Header row up to release 113: per-sample percents in M, results from O.
RELEASE_113_HEADERS = (
    *(
        "№",
        "Имя",
        "✓",
        "Диаметр ACAD (μm)",
        "Площадь ACAD (μm²)",
        "Rn (Ω)",
        "RnS",
        "Ошибка RnS",
        "RnS/Rn",
        "1/√Rₙ",
    ),
    *("Уход (мкм)", "Ошибка ухода (мкм)", "Ошибка ухода (%)", None),
    *(
        "Наклон",
        "Пересечение",
        "Суммарный Уход",
        "RnS",
        "Ошибка ухода",
        "Ошибка RnS",
        "Последовательное R",
    ),
    *("Допустимое отклонение (%)", "Заложенный уход (μm)"),
    *(
        "Заданная площадь S1 (μm²)",
        "Заданная площадь S2 (μm²)",
        "Заданная площадь S3 (μm²)",
    ),
    *("S-1 (μm²)", "S-2 (μm²)", "S-3 (μm²)", "Не учитывать", "Режим ввода размера"),
)

CellValue = str | float | bool | None
EXCEL_ERRORS = (ValueError, ZeroDivisionError)


def is_number(value: CellValue) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def to_number(value: CellValue) -> float:
    if isinstance(value, str):
        raise ValueError("#VALUE!")
    return float(value or 0)


def is_equal(left: CellValue, right: CellValue) -> bool:
    if left is None or right is None:  # a blank cell equals 0, "" and FALSE
        return not left and not right
    kinds = (str, bool)
    same_type = all(isinstance(left, t) == isinstance(right, t) for t in kinds)
    return same_type and left == right


class Operand:
    """A value or a range; operators go element by element, as inside SUMPRODUCT."""

    def __init__(self, *values: CellValue) -> None:
        self.values = values

    def _with(
        self,
        other: "Operand",
        operation: Callable[[CellValue, CellValue], CellValue],
    ) -> "Operand":
        size = max(len(self.values), len(other.values))

        def expand(values: tuple[CellValue, ...]) -> tuple[CellValue, ...]:
            return values * (size // len(values))

        left, right = expand(self.values), expand(other.values)
        return Operand(*map(operation, left, right))

    def __add__(self, other: "Operand") -> "Operand":
        return self._with(other, lambda a, b: to_number(a) + to_number(b))

    def __sub__(self, other: "Operand") -> "Operand":
        return self._with(other, lambda a, b: to_number(a) - to_number(b))

    def __mul__(self, other: "Operand") -> "Operand":
        return self._with(other, lambda a, b: to_number(a) * to_number(b))

    def __truediv__(self, other: "Operand") -> "Operand":
        return self._with(other, lambda a, b: to_number(a) / to_number(b))

    def __pow__(self, other: "Operand") -> "Operand":
        return self._with(other, lambda a, b: to_number(a) ** to_number(b))

    def __neg__(self) -> "Operand":
        return Operand(0) - self

    def __eq__(self, other: "Operand") -> "Operand":
        return self._with(other, is_equal)

    def __ne__(self, other: "Operand") -> "Operand":
        return self._with(other, lambda a, b: not is_equal(a, b))

    def __lt__(self, other: "Operand") -> "Operand":
        return self._with(other, lambda a, b: to_number(a) < to_number(b))


Argument = Callable[[], Operand]


def numbers(argument: Argument) -> list[float]:
    return [value for value in argument().values if is_number(value)]


def iferror(argument: Argument, fallback: Argument) -> Operand:
    try:
        return argument()
    except EXCEL_ERRORS:
        return fallback()


def fit(known_y: Argument, known_x: Argument) -> statistics.LinearRegression:
    pairs = [
        (x, y)
        for x, y in zip(
            known_x().values,
            known_y().values,
        )
        if is_number(x) and is_number(y)
    ]
    return statistics.linear_regression(*zip(*pairs))


# Arguments come as callables, so that IF and IFERROR evaluate only what Excel would.
EXCEL_FUNCTIONS = {
    "ABS": lambda x: Operand(abs(to_number(x().values[0]))),
    "COUNT": lambda x: Operand(len(numbers(x))),
    "IF": lambda condition, yes, no: yes() if condition().values[0] else no(),
    "IFERROR": iferror,
    "INTERCEPT": lambda y, x: Operand(fit(y, x).intercept),
    "ISBLANK": lambda x: Operand(x().values[0] is None),
    "ISNUMBER": lambda x: Operand(*map(is_number, x().values)),
    "OR": lambda *args: Operand(any(arg().values[0] for arg in args)),
    "PI": lambda: Operand(math.pi),
    "SLOPE": lambda y, x: Operand(fit(y, x).slope),
    "SQRT": lambda x: Operand(math.sqrt(to_number(x().values[0]))),
    "SUMPRODUCT": lambda x: Operand(sum(map(to_number, x().values))),
    "SUMSQ": lambda x: Operand(sum(value**2 for value in numbers(x))),
}
PYTHON_OPERATORS = {"^": "**", "=": "==", "<>": "!="}


class CalculatedSheet:
    """Evaluate the formulas used by these tests without an Excel installation.

    Arithmetic on text, "" included, is #VALUE! as in Excel; a blank cell counts as 0.
    """

    def __init__(self, sheet: Worksheet) -> None:
        self.sheet = sheet
        self._known: dict[str, CellValue] = {}

    def __getitem__(self, address: str) -> CellValue:
        if address not in self._known:
            value = self.sheet[address].value
            is_formula = isinstance(value, str) and value.startswith("=")
            self._known[address] = self._evaluate(value) if is_formula else value
        return self._known[address]

    def _range(self, reference: str) -> Operand:
        cells = self.sheet[reference.replace("$", "")]
        rows = cells if isinstance(cells, tuple) else ((cells,),)
        return Operand(*(self[cell.coordinate] for row in rows for cell in row))

    def _evaluate(self, formula: str) -> CellValue:
        source = ""
        for token in Tokenizer(formula).items:
            if token.type == "OPERAND":
                operand = {
                    "RANGE": "cells({!r})",
                    "LOGICAL": "Operand({!r} == 'TRUE')",
                    "TEXT": "Operand({})",
                }
                source += operand.get(token.subtype, "Operand({})").format(token.value)
            elif token.type == "FUNC" and token.subtype == "OPEN":
                source += f"{token.value}lambda: "
            elif token.type == "SEP":
                source += ", lambda: "
            else:
                source += PYTHON_OPERATORS.get(token.value, token.value)
        source = source.replace("(lambda: )", "()")  # PI()
        return eval(
            source,
            {"cells": self._range, "Operand": Operand, **EXCEL_FUNCTIONS},
        ).values[0]


def issue_repo(
    samples: tuple[tuple[bool, float | str, float | str], ...] = ISSUE_SAMPLES,
) -> InMemoryCellRepository:
    initial_data = InitialDataItemList()
    for row, (selected, diameter, resistance) in enumerate(samples):
        for column, value in (
            (DataTableColumns.NUMBER, row + 1),
            (DataTableColumns.SELECT, "True" if selected else ""),
            (DataTableColumns.DIAMETER, diameter),
            (DataTableColumns.RESISTANCE, resistance),
        ):
            initial_data.append(InitialDataItem(value=value, row=row, col=column.index))
    repo = InMemoryCellRepository()
    fitted = dict.fromkeys(
        ("slope", "intercept", "drift", "rns", "drift_error", "rns_error"),
        0.0,
    )
    lists = {"diameter_list": [], "rn_sqrt_list": []}
    repo.update_or_create_item(
        cell=1,
        name="RQC-04-11",
        initial_data=initial_data,
        **lists,
        **fitted,
        **{
            **PARAMETERS,
            "rn_consistent": 0.0,
        },
    )
    return repo


def exported_sheet(repo: InMemoryCellRepository) -> Worksheet:
    with tempfile.TemporaryDirectory() as directory:
        path = Path(directory) / "cell.xlsx"
        XlsxCellIO().save(str(path), [], repo)
        return openpyxl.load_workbook(path).worksheets[1]


class ResultErrorFormulaTests(unittest.TestCase):
    @staticmethod
    def value(formula: str, *column_l: CellValue) -> CellValue:
        sheet = openpyxl.Workbook().active
        for row, value in enumerate(column_l, start=1):
            sheet.cell(row=row, column=12, value=value)
        sheet["A1"] = formula
        return CalculatedSheet(sheet)["A1"]

    def test_drift_error_is_the_rms_of_deviations_not_their_spread(self) -> None:
        # √((0.3² + 0.4²) / 2) = √0.125; around the mean −0.05 it would be 0.35.
        formula = drift_error_formula("L1:L4")
        assert formula == '=IF(COUNT(L1:L4)=0,"",SQRT(SUMSQ(L1:L4)/COUNT(L1:L4)))'
        assert abs(self.value(formula, 0.3, "", -0.4, None) - 0.3535533906) < 1e-9

    def test_drift_error_is_empty_without_samples(self) -> None:
        assert self.value(drift_error_formula("L1:L4"), "", None, "", None) == ""

    def test_percent_is_positive_and_guarded(self) -> None:
        formula = error_percent_formula("$L$1", "$L$2")
        assert formula == '=IFERROR($L$1/ABS($L$2)*100,"")'
        assert abs(self.value(formula, 0.25, -0.8) - 31.25) < 1e-12
        assert abs(self.value(formula, 0.25, 0.8) - 31.25) < 1e-12
        for error, base in (("", -0.8), (0.25, ""), (0.25, 0), ("", "")):
            with self.subTest(error=error, base=base):
                assert self.value(formula, error, base) == ""


class ResultErrorExportTests(unittest.TestCase):
    def test_results_table_order(self) -> None:
        sheet = exported_sheet(issue_repo())
        assert sheet["L1"].value == "Ошибка ухода (мкм)"
        assert all(cell.value is None for cell in sheet["M"])
        headers = {c.column_letter: c.value for c in sheet[1] if c.column > 13}
        assert headers == RESULT_HEADERS
        assert sheet["R1"].value == ParamTableColumns.DRIFT_ERROR.name
        # The on-screen table is built from the enum and must not get the export-only
        # columns.
        assert not {
            RESULT_HEADERS["S"],
            RESULT_HEADERS["U"],
        } & set(ParamTableColumns.get_all_names())
        assert [sheet[f"{letter}2"].number_format for letter in "RSTU"] == [
            "0.000",
            "0.00",
            "0.000",
            "0.00",
        ]
        for letter in "SU":
            assert sheet[f"{letter}1"].font.bold
            width = sheet.column_dimensions[letter].width
            assert width >= len(RESULT_HEADERS[letter]) + 2

    def test_values_match_excel_on_the_issue_data(self) -> None:
        values = CalculatedSheet(exported_sheet(issue_repo()))
        # Shown by Excel in pictures 12 and 14 of the issue
        for address, shown in {"N2": 0.0203, "O2": 0.0170}.items():
            assert round(values[address], 4) == shown
        for address, shown in {
            "P2": -0.836,
            "Q2": 1909.692,
            "T2": 66.189,
            "K3": -1.189,
            "L3": -0.352,
        }.items():
            assert round(values[address], 3) == shown
        assert values["L2"] is None
        assert values["L7"] is None

        # The definition: deviations of D − √(4·RnS/(π·Rn)) from the fitted total drift
        used = [(d, rn) for selected, d, rn in ISSUE_SAMPLES if selected]
        drifts = [d - math.sqrt(4 * values["Q2"] / rn / math.pi) for d, rn in used]
        squares = [(drift - values["P2"]) ** 2 for drift in drifts]
        drift_error = math.sqrt(sum(squares) / len(squares))
        assert abs(values["R2"] - drift_error) < 1e-12
        assert round(values["R2"], 3) == 0.243
        assert round(values["S2"], 2) == 29.06
        assert round(values["U2"], 2) == 3.47

    def test_unticking_a_sample_in_excel_keeps_the_drift_error(self) -> None:
        samples = list(ISSUE_SAMPLES)
        samples[10] = (False, *samples[10][1:])
        sheet = exported_sheet(issue_repo())
        sheet["C12"] = False
        values = CalculatedSheet(sheet)
        assert values["L12"] == ""
        expected = CalculatedSheet(exported_sheet(issue_repo(tuple(samples))))
        assert abs(values["R2"] - expected["R2"]) < 1e-12

    def test_errors_are_empty_without_selected_samples(self) -> None:
        samples = tuple((False, d, rn) for _, d, rn in ISSUE_SAMPLES)
        values = CalculatedSheet(exported_sheet(issue_repo(samples)))
        assert [values[f"{letter}2"] for letter in "RSTU"] == [""] * 4

    def test_chart_has_no_legend_and_covers_n_to_t(self) -> None:
        chart = exported_sheet(issue_repo())._charts[0]
        assert chart.legend is None
        start, end = chart.anchor._from, chart.anchor.to
        assert (start.col, start.colOff) == (13, 0)  # left edge of N
        assert (end.col, end.colOff) == (20, 0)  # left edge of U
        assert (start.row, end.row) == (3, 22)
        assert chart.title is not None
        assert chart.x_axis.title is not None
        assert chart.y_axis.title is not None
        assert chart.series[0].trendline.dispEq


class ResultLayoutLoadingTests(unittest.TestCase):
    def check_loaded(self, path: Path) -> None:
        loaded, errors = XlsxCellIO().load(str(path))
        assert errors == []
        assert len(loaded) == 1
        assert {key: loaded[0][key] for key in PARAMETERS} == PARAMETERS
        used = [d for selected, d, _ in ISSUE_SAMPLES if selected]
        assert loaded[0]["diameter_list"] == used

    def test_new_layout_round_trip(self) -> None:
        repo = issue_repo()
        repo.get(cell=1).rn_consistent = PARAMETERS["rn_consistent"]
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "new.xlsx"
            XlsxCellIO().save(str(path), [], repo)
            self.check_loaded(path)

    def test_release_113_layout_still_loads(self) -> None:
        workbook = openpyxl.Workbook()
        workbook.active.title = "Cells data"
        sheet = workbook.create_sheet("Cell №1 RQC-04-11")
        sheet.append(RELEASE_113_HEADERS)
        for number, (selected, diameter, resistance) in enumerate(
            ISSUE_SAMPLES,
            start=1,
        ):
            sheet.append(
                [
                    number,
                    None,
                    selected or None,
                    diameter or None,
                    None,
                    resistance or None,
                ]
            )
            if selected:
                sheet.cell(
                    row=number + 1,
                    column=13,
                    value=f'=IF($C{number + 1},IFERROR(L{number + 1}/$Q$2*100,""),"")',
                )
        keys = ("rn_consistent", "allowed_error", "planned_drift")
        parameters = (PARAMETERS[key] for key in keys)
        areas = (PARAMETERS[key] for key in ("s_custom1", "s_custom2", "s_custom3"))
        fit = (0.02, 0.017, -0.836, 1909.692, 0, 66.189)
        results = (*fit, *parameters, *areas, 1, 2, 3, True, "area")
        for column, value in enumerate(results, start=15):
            sheet.cell(row=2, column=column, value=value)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "release-113.xlsx"
            workbook.save(path)
            self.check_loaded(path)


if __name__ == "__main__":
    unittest.main()
