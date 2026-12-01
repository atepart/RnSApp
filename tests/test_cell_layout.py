import unittest

from domain.cell_layout import CELLS_PER_ROW, INITIAL_CELL_ROWS, cell_position, rows_for_cells, split_into_rows


class CellLayoutTests(unittest.TestCase):
    def test_grid_starts_with_two_rows_of_three_cells(self) -> None:
        assert CELLS_PER_ROW == 3
        assert INITIAL_CELL_ROWS == 2
        assert [cell_position(number) for number in range(1, 7)] == [
            (0, 0),
            (0, 1),
            (0, 2),
            (1, 0),
            (1, 1),
            (1, 2),
        ]

    def test_position_after_last_cell_starts_next_row(self) -> None:
        assert cell_position(7) == (2, 0)
        assert cell_position(10) == (3, 0)
        assert cell_position(17) == (5, 1)

    def test_position_supports_other_widths(self) -> None:
        assert cell_position(4, columns=4) == (0, 3)
        assert cell_position(5, columns=4) == (1, 0)
        assert cell_position(16, columns=4) == (3, 3)

    def test_cell_numbers_start_at_one(self) -> None:
        for number in (0, -1):
            with self.subTest(number=number), self.assertRaises(ValueError):
                cell_position(number)

    def test_rows_for_cells_counts_whole_rows(self) -> None:
        expected = {-3: 0, 0: 0, 1: 1, 3: 1, 4: 2, 6: 2, 7: 3, 9: 3, 17: 6}
        for count, rows in expected.items():
            with self.subTest(count=count):
                assert rows_for_cells(count) == rows
        assert rows_for_cells(16, columns=4) == 4
        assert rows_for_cells(17, columns=4) == 5

    def test_split_into_rows_keeps_order_and_short_last_row(self) -> None:
        assert split_into_rows([1, 2, 3, 4, 5, 6, 7]) == [[1, 2, 3], [4, 5, 6], [7]]
        assert split_into_rows((1, 2, 3, 4, 5), columns=4) == [[1, 2, 3, 4], [5]]
        assert split_into_rows([]) == []


if __name__ == "__main__":
    unittest.main()
