"""Reading decimal numbers typed by a user with either '.' or ',' as the separator."""

import math

_DOT = "."
_COMMA = ","


class DecimalInputError(ValueError):
    """Text cannot be read as a decimal number."""


def normalize_decimal_text(text: str | None) -> str:
    """Canonical text of a decimal typed by a user.

    None / whitespace-only -> "".
    Strips surrounding whitespace. Exactly one comma and no dot -> comma replaced by dot.
    More than one '.'/',' in total, or a result that float() rejects or that is not finite -> DecimalInputError.
    Otherwise returns the stripped text unchanged (numbers are not reformatted: "1e-3", "5.", ".5" stay as typed).
    """

    stripped = (text or "").strip()
    if not stripped:
        return ""
    if stripped.count(_DOT) + stripped.count(_COMMA) > 1:
        raise DecimalInputError(f"Too many decimal separators in {text!r}")
    normalized = stripped.replace(_COMMA, _DOT)
    if not _is_finite_number(normalized):
        raise DecimalInputError(f"Not a finite number: {text!r}")
    return normalized


def parse_decimal(text: str | None) -> float | None:
    """None for empty text, else float(normalize_decimal_text(text)); raises DecimalInputError."""

    normalized = normalize_decimal_text(text)
    return float(normalized) if normalized else None


def _is_finite_number(text: str) -> bool:
    try:
        return math.isfinite(float(text))
    except ValueError:
        return False
