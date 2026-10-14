import unittest

import numpy as np

from domain.errors import ListsNotSameLength
from domain.utils import linear_fit


class LinearFitTests(unittest.TestCase):
    def test_noisy_data_matches_ordinary_least_squares(self) -> None:
        x = np.array([1.0, 2.0, 4.0, 8.0])
        y = np.array([1.0, 2.0, 4.0, 12.0])
        design = np.column_stack((x, np.ones_like(x)))
        expected = np.linalg.lstsq(design, y, rcond=None)[0]
        np.testing.assert_allclose(linear_fit(x, y), expected, rtol=0, atol=1e-12)
        assert abs(linear_fit(x, y)[0] - 1.591304347826087) < 1e-12

    def test_exact_line_and_horizontal_line(self) -> None:
        np.testing.assert_allclose(linear_fit([1, 2, 4], [3, 5, 9]), (2, 1), atol=1e-12)
        np.testing.assert_allclose(linear_fit([1, 2, 4], [3, 3, 3]), (0, 3), atol=1e-12)

    def test_two_points(self) -> None:
        assert linear_fit([1, 3], [4, 8]) == (2.0, 2.0)

    def test_rejects_empty_single_and_identical_diameters(self) -> None:
        for x, y in (([], []), ([1], [2]), ([1, 1], [2, 3])):
            with self.subTest(x=x), self.assertRaises(ValueError):
                linear_fit(x, y)

    def test_rejects_mismatched_lengths_and_dimensions(self) -> None:
        with self.assertRaises(ListsNotSameLength):
            linear_fit([1, 2], [3])
        with self.assertRaises(ValueError):
            linear_fit([[1, 2]], [[3, 4]])

    def test_rejects_nonfinite_values(self) -> None:
        for x, y in (([1, np.nan], [2, 3]), ([1, 2], [np.inf, 3])):
            with self.subTest(x=x, y=y), self.assertRaises(ValueError):
                linear_fit(x, y)


if __name__ == "__main__":
    unittest.main()
