"""Names offered for new, renamed and imported cells (GitHub #20)."""

import unittest

from domain.cell_names import rename_suggestion, suggested_name, unique_name


class SuggestedNameTests(unittest.TestCase):
    def test_nearest_filled_cell_before_is_used(self) -> None:
        # The screenshot of the issue: cells 1, 2 and 5 are filled, cell 4 is written.
        names = {1: "RQC-04-11_w6", 2: "RQC-04-12", 5: "RQC-04-11-wo6"}
        assert suggested_name(4, names) == "RQC-04-"
        assert suggested_name(6, names) == "RQC-04-11-w"
        assert suggested_name(2, names) == "RQC-04-11_"

    def test_nothing_before_gives_an_empty_field(self) -> None:
        assert suggested_name(1, {}) == ""
        assert suggested_name(1, {2: "RQC-04-12"}) == ""
        assert suggested_name(3, {3: "RQC-04-12"}) == ""

    def test_order_of_the_mapping_does_not_matter(self) -> None:
        assert suggested_name(9, {7: "B-07", 2: "A-02", 8: "C-08"}) == "C-"

    def test_short_name_of_the_nearest_cell_gives_an_empty_field(self) -> None:
        assert suggested_name(3, {1: "RQC-04-11", 2: "12"}) == ""
        assert suggested_name(3, {1: "RQC-04-11", 2: "7"}) == ""

    def test_cell_without_a_name_is_skipped(self) -> None:
        assert suggested_name(3, {1: "RQC-04-11", 2: ""}) == "RQC-04-"

    def test_cyrillic_and_spaces_are_kept(self) -> None:
        assert suggested_name(2, {1: "Серия 5 01"}) == "Серия 5 "


class RenameSuggestionTests(unittest.TestCase):
    def test_last_two_characters_are_removed(self) -> None:
        assert rename_suggestion("RQC-04-12") == "RQC-04-"
        assert rename_suggestion("A12") == "A"

    def test_short_name_stays_whole(self) -> None:
        assert rename_suggestion("12") == "12"
        assert rename_suggestion("7") == "7"
        assert rename_suggestion("") == ""


class UniqueNameTests(unittest.TestCase):
    def test_free_name_is_unchanged(self) -> None:
        assert unique_name("RQC-04-12", {"RQC-04-11"}) == "RQC-04-12"
        assert unique_name("RQC-04-12", []) == "RQC-04-12"

    def test_taken_name_gets_the_first_free_number(self) -> None:
        assert unique_name("A", ["A"]) == "A (2)"
        assert unique_name("A", ["A", "A (2)", "A (3)"]) == "A (4)"
        assert unique_name("A", ["A", "A (3)"]) == "A (2)"


if __name__ == "__main__":
    unittest.main()
