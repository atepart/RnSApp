"""Names offered for the recording cells (GitHub #20).

Cells of one series differ in the last two characters («RQC-04-11», «RQC-04-12»), so
the name offered for the next cell is the previous one without them.
"""

from collections.abc import Collection, Mapping

SUFFIX_LENGTH = 2


def suggested_name(cell: int, names: Mapping[int, str]) -> str:
    """Start of the name for the empty cell №`cell`.

    It comes from the nearest filled cell before it; `names` maps the numbers of the
    filled cells to their names. "" if there is no such cell or its name is too short
    to have a common part: repeating that name whole would only be refused as taken.
    """
    before = [number for number, name in names.items() if number < cell and name]
    return names[max(before)][:-SUFFIX_LENGTH] if before else ""


def rename_suggestion(current: str) -> str:
    """The `current` name without its last two characters.

    A name of one or two characters stays whole: an empty field would not even show
    which cell is being renamed.
    """
    return current[:-SUFFIX_LENGTH] or current


def unique_name(name: str, taken: Collection[str]) -> str:
    """`name`, or «name (2)», «name (3)» … if other cells already use it."""
    if name not in taken:
        return name
    number = 2
    while f"{name} ({number})" in taken:
        number += 1
    return f"{name} ({number})"
