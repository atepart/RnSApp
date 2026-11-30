import unittest

from domain.constants import DataTableColumns, ParamTableColumns


class TableColumnParseTests(unittest.TestCase):
    def test_decimal_columns_accept_comma_and_dot(self) -> None:
        assert DataTableColumns.RESISTANCE.parse("1,5") == 1.5
        assert DataTableColumns.DIAMETER.parse(" 2.25 ") == 2.25
        assert ParamTableColumns.DRIFT.parse("0,45") == 0.45

    def test_non_decimal_columns_keep_their_type(self) -> None:
        assert DataTableColumns.NUMBER.parse("3") == 3
        assert DataTableColumns.NAME.parse("1,5") == "1,5"

    def test_unreadable_text_raises_value_error(self) -> None:
        for text in ("", "1,2,3", "1.2,3", "abc", "nan"):
            with self.subTest(text=text), self.assertRaises(ValueError):
                DataTableColumns.RESISTANCE.parse(text)
        with self.assertRaises(ValueError):
            DataTableColumns.NUMBER.parse("x")


if __name__ == "__main__":
    unittest.main()
