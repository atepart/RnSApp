import unittest

from application.sample_inputs import (
    InputCorrection,
    InvalidSampleInput,
    SampleField,
    SampleInput,
    SampleInputReport,
    check_sample_inputs,
    describe_invalid_inputs,
)

DIAMETER = SampleField.DIAMETER
AREA = SampleField.AREA
RESISTANCE = SampleField.RESISTANCE


def sample_input(row: int, field: SampleField, text: str, sample: str | None = None) -> SampleInput:
    return SampleInput(row=row, sample=str(row + 1) if sample is None else sample, field=field, text=text)


class CheckSampleInputsTests(unittest.TestCase):
    def test_corrections_only_for_changed_valid_texts(self) -> None:
        report = check_sample_inputs(
            [
                sample_input(0, DIAMETER, "1,5"),
                sample_input(0, RESISTANCE, "10.5"),
                sample_input(1, DIAMETER, "2"),
                sample_input(1, RESISTANCE, " 8,25 "),
                sample_input(2, AREA, " 3.5"),
            ]
        )
        assert report.corrections == (
            InputCorrection(row=0, field=DIAMETER, text="1.5"),
            InputCorrection(row=1, field=RESISTANCE, text="8.25"),
            InputCorrection(row=2, field=AREA, text="3.5"),
        )
        assert report.invalid == ()
        assert report.is_valid

    def test_already_valid_texts_give_empty_report(self) -> None:
        report = check_sample_inputs([sample_input(0, DIAMETER, "1.5"), sample_input(0, RESISTANCE, "12")])
        assert report == SampleInputReport(corrections=(), invalid=())
        assert report.is_valid

    def test_empty_and_whitespace_texts_are_ignored(self) -> None:
        report = check_sample_inputs(
            [sample_input(0, DIAMETER, ""), sample_input(1, AREA, "   "), sample_input(2, RESISTANCE, "\t")]
        )
        assert report == SampleInputReport(corrections=(), invalid=())

    def test_no_inputs_give_valid_report(self) -> None:
        assert check_sample_inputs([]) == SampleInputReport(corrections=(), invalid=())
        assert check_sample_inputs(iter(())).is_valid

    def test_invalid_inputs_are_grouped_per_field_in_first_appearance_order(self) -> None:
        report = check_sample_inputs(
            [
                sample_input(0, RESISTANCE, "1.2.3"),
                sample_input(0, DIAMETER, "1,2,3"),
                sample_input(1, DIAMETER, "abc"),
                sample_input(2, RESISTANCE, "nan"),
                sample_input(3, DIAMETER, "4,5"),
                sample_input(4, DIAMETER, "1.234,5"),
            ]
        )
        assert report.invalid == (
            InvalidSampleInput(field=RESISTANCE, samples=("1", "3")),
            InvalidSampleInput(field=DIAMETER, samples=("1", "2", "5")),
        )
        assert not report.is_valid

    def test_invalid_inputs_get_no_correction_while_valid_ones_still_do(self) -> None:
        report = check_sample_inputs([sample_input(0, DIAMETER, "1,5"), sample_input(1, DIAMETER, "1,5,")])
        assert report.corrections == (InputCorrection(row=0, field=DIAMETER, text="1.5"),)
        assert report.invalid == (InvalidSampleInput(field=DIAMETER, samples=("2",)),)

    def test_duplicate_sample_numbers_are_collapsed(self) -> None:
        report = check_sample_inputs(
            [
                sample_input(0, DIAMETER, "x", sample="7"),
                sample_input(5, DIAMETER, "y", sample="3"),
                sample_input(9, DIAMETER, "z", sample="7"),
            ]
        )
        assert report.invalid == (InvalidSampleInput(field=DIAMETER, samples=("7", "3")),)

    def test_sample_text_is_used_not_row_index(self) -> None:
        report = check_sample_inputs([sample_input(0, AREA, "inf", sample="13")])
        assert report.invalid == (InvalidSampleInput(field=AREA, samples=("13",)),)


class DescribeInvalidInputsTests(unittest.TestCase):
    def test_valid_report_gives_empty_text(self) -> None:
        assert describe_invalid_inputs(SampleInputReport(corrections=(), invalid=())) == ""
        corrected = check_sample_inputs([sample_input(0, DIAMETER, "1,5")])
        assert describe_invalid_inputs(corrected) == ""

    def test_single_sample_uses_singular(self) -> None:
        report = check_sample_inputs([sample_input(12, RESISTANCE, "1,2,3")])
        assert describe_invalid_inputs(report) == "Проверьте сопротивление образца 13"

    def test_several_samples_use_plural(self) -> None:
        report = check_sample_inputs([sample_input(row, DIAMETER, "1.2.3") for row in range(5)])
        assert describe_invalid_inputs(report) == "Проверьте диаметр образцов 1, 2, 3, 4, 5"

    def test_area_field_noun(self) -> None:
        report = check_sample_inputs([sample_input(1, AREA, "abc")])
        assert describe_invalid_inputs(report) == "Проверьте площадь образца 2"

    def test_two_fields_give_one_line_each(self) -> None:
        report = check_sample_inputs(
            [
                sample_input(0, DIAMETER, "1,2,3"),
                sample_input(1, DIAMETER, "1.2.3"),
                sample_input(12, RESISTANCE, "abc"),
                sample_input(13, RESISTANCE, "14,5"),
            ]
        )
        assert describe_invalid_inputs(report) == "Проверьте диаметр образцов 1, 2\nПроверьте сопротивление образца 13"


if __name__ == "__main__":
    unittest.main()
