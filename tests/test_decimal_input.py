import unittest

from domain.decimal_input import DecimalInputError, normalize_decimal_text, parse_decimal


class NormalizeDecimalTextTests(unittest.TestCase):
    def test_dot_decimal_and_integer_are_kept(self) -> None:
        for text in ("1.5", "12", "0", "-3", "+2.25"):
            with self.subTest(text=text):
                assert normalize_decimal_text(text) == text

    def test_single_comma_becomes_dot(self) -> None:
        assert normalize_decimal_text("1,5") == "1.5"
        assert normalize_decimal_text("-1,5") == "-1.5"
        assert normalize_decimal_text("0,001") == "0.001"

    def test_surrounding_whitespace_is_stripped(self) -> None:
        assert normalize_decimal_text("  1.5\t") == "1.5"
        assert normalize_decimal_text(" 2,5 \n") == "2.5"

    def test_empty_none_and_whitespace_give_empty_text(self) -> None:
        for text in (None, "", " ", "\t\n "):
            with self.subTest(text=text):
                assert normalize_decimal_text(text) == ""

    def test_leading_and_trailing_separator_are_kept_as_typed(self) -> None:
        assert normalize_decimal_text(",5") == ".5"
        assert normalize_decimal_text("5,") == "5."
        assert normalize_decimal_text(".5") == ".5"
        assert normalize_decimal_text("5.") == "5."

    def test_exponent_is_not_reformatted(self) -> None:
        assert normalize_decimal_text("1e-3") == "1e-3"
        assert normalize_decimal_text("1.5E3") == "1.5E3"
        assert normalize_decimal_text("1,5e-3") == "1.5e-3"

    def test_more_than_one_separator_is_rejected(self) -> None:
        for text in ("1,2,3", "1.234,5", "1,234.5", "1.2.3", "1..5", ",,"):
            with self.subTest(text=text), self.assertRaises(DecimalInputError):
                normalize_decimal_text(text)

    def test_text_that_is_not_a_finite_number_is_rejected(self) -> None:
        for text in ("abc", "1,5abc", "nan", "NaN", "inf", "-inf", "Infinity", "1 234", "1,5 0", ",", ".", "-", "1e"):
            with self.subTest(text=text), self.assertRaises(DecimalInputError):
                normalize_decimal_text(text)

    def test_error_is_a_value_error(self) -> None:
        assert issubclass(DecimalInputError, ValueError)


class ParseDecimalTests(unittest.TestCase):
    def test_values(self) -> None:
        assert parse_decimal("1.5") == 1.5
        assert parse_decimal("1,5") == 1.5
        assert parse_decimal(" -1,5 ") == -1.5
        assert parse_decimal("12") == 12.0
        assert parse_decimal(",5") == 0.5
        assert parse_decimal("5,") == 5.0
        assert parse_decimal("1,5e-3") == 1.5e-3
        assert parse_decimal("0") == 0.0

    def test_empty_text_gives_none(self) -> None:
        for text in (None, "", "   "):
            with self.subTest(text=text):
                assert parse_decimal(text) is None

    def test_invalid_text_raises(self) -> None:
        for text in ("1,2,3", "1.234,5", "abc", "nan", "inf"):
            with self.subTest(text=text), self.assertRaises(DecimalInputError):
                parse_decimal(text)


if __name__ == "__main__":
    unittest.main()
