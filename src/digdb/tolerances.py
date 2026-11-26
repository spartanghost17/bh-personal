"""Display the signed bounds returned by the template's FindSpec VBA function."""

from __future__ import annotations


def format_tolerance_bounds(lower: float, upper: float) -> str:
    """Match Calc_Final_Tolerance's one-decimal symmetric/asymmetric display."""
    low, high = float(lower), float(upper)
    if abs(low) == abs(high):
        return f"±{low:.1f}"
    return f"{low:.1f} / +{high:.1f}"
