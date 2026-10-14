import numpy as np

from .errors import ListsNotSameLength


def linear_fit(
    x: list[float] | np.ndarray,
    y: list[float] | np.ndarray,
) -> tuple[float, float]:
    """Fit ``y = slope*x + intercept`` with equal influence for every point."""

    x_values = np.asarray(x, dtype=float)
    y_values = np.asarray(y, dtype=float)
    if x_values.ndim != 1 or y_values.ndim != 1:
        raise ValueError("Fit inputs must be one-dimensional")
    if len(x_values) != len(y_values):
        raise ListsNotSameLength
    if not (np.isfinite(x_values).all() and np.isfinite(y_values).all()):
        raise ValueError("Fit inputs must be finite")
    if len(x_values) < 2 or np.unique(x_values).size < 2:
        raise ValueError("At least two points with distinct x values are required")

    x_mean = np.mean(x_values)
    y_mean = np.mean(y_values)
    centered_x = x_values - x_mean
    denominator = np.sum(centered_x**2)
    if denominator == 0:
        raise ValueError("Cannot fit data with zero x variance")

    slope = np.sum(centered_x * (y_values - y_mean)) / denominator
    intercept = y_mean - slope * x_mean
    return float(slope), float(intercept)


def linear(x: float, b: float, a: float):
    return x * b + a


def drop_nans(arr1: list, arr2: list):
    """Return two float arrays with rows where both inputs are truthy; never fail unpacking.

    If no valid pairs, returns two empty arrays with shape (0,).
    """
    if len(arr1) != len(arr2):
        raise ListsNotSameLength
    pairs = np.array([arr1, arr2], dtype=object).T
    kept = [pair for pair in pairs if all(pair)]
    if not kept:
        return np.array([], dtype=float), np.array([], dtype=float)
    kept_arr = np.array(kept, dtype=float).T
    return kept_arr[0], kept_arr[1]


def calculate_drift(slope: float, intercept: float):
    return -intercept / slope


def calculate_drift_per_sample(diameter: float, resistance: float, rns: float, rn_persistent: float):
    return diameter - np.sqrt((4 * rns / (resistance + rn_persistent)) / np.pi)


def calculate_rns(slope: float):
    return np.pi * 0.25 / (slope**2)


def calculate_rns_per_sample(resistance: float, diameter: float, drift: float, rn_persistent: float):
    return (resistance + rn_persistent) * 0.25 * np.pi * (diameter - drift) ** 2


def calculate_rn_sqrt(resistance: float, rn_consistent: float):
    return 1 / np.sqrt(resistance + rn_consistent)


def calculate_square(diameter: float, drift: float):
    return (diameter - drift) ** 2 * np.pi / 4


def calculate_diameter_from_area(area: float):
    return np.sqrt(4 * area / np.pi)


def calculate_area_from_diameter(diameter: float):
    return diameter**2 * np.pi / 4


def calculate_rns_over_rn(rns: float, resistance: float):
    return rns / resistance


def calculate_rns_error_per_sample(rns_i: float, rns: float):
    return np.abs(rns_i - rns)


def calculate_allowed_rns_error(rns_error: float, allowed_error: float):
    return rns_error * (1 + allowed_error)


def calculate_rns_error_diff(rns_error_per_sample: float, rns_error: float, allowed_error: float):
    return rns_error_per_sample - calculate_allowed_rns_error(rns_error=rns_error, allowed_error=allowed_error)


def calculate_real_area(area_nominal: float, drift: float) -> float:
    """Calculate real circular area for a nominal area with given drift.

    A_real = pi * (sqrt(4*A_nom/pi) - drift)^2 / 4
    """
    d0 = np.sqrt(4 * area_nominal / np.pi)
    return np.pi * (d0 - drift) ** 2 / 4


def calculate_real_custom_area(area_nominal: float | None, planned_drift: float, drift: float) -> float:
    """Calculate real area for custom S* with planned drift d and actual drift l.

    D* = sqrt(4/π * S*); S_real = π/4 * (D* - l + d)^2
    """
    with np.errstate(all="ignore"):
        if area_nominal in (None, "", 0):
            return 0.0
        try:
            d_star = float(np.sqrt(4 * float(area_nominal) / np.pi))
            return float(np.pi * (d_star - float(drift) + float(planned_drift)) ** 2 / 4)
        except Exception:
            return 0.0
