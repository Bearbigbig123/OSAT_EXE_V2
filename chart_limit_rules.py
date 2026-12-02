"""Shared one-sided control-limit validation and display defaults."""

from __future__ import annotations

from typing import Any, Mapping

import pandas as pd


PARTICLE_SMALLER_MIN_DENOMINATOR = 2.0


def is_particle_smaller_chart(chart_name: Any, characteristic: Any) -> bool:
    """Return whether the Particle/PAR Smaller denominator floor applies."""
    chart_text = str(chart_name or "").lower()
    is_particle_chart = any(token in chart_text for token in ("par", "particle"))
    return str(characteristic or "").strip().lower() == "smaller" and is_particle_chart


def particle_smaller_denominator(value: Any, chart_name: Any, characteristic: Any) -> Any:
    """Apply the shared minimum denominator for Particle/PAR Smaller charts."""
    try:
        denominator = float(value)
    except (TypeError, ValueError):
        return value
    if is_particle_smaller_chart(chart_name, characteristic):
        return max(denominator, PARTICLE_SMALLER_MIN_DENOMINATOR)
    return denominator


def suppress_particle_smaller_single_high_shift(
    values: Any, chart_name: Any, characteristic: Any,
) -> bool:
    """Suppress a PAR/Particle Smaller shift caused by one isolated high level."""
    if not is_particle_smaller_chart(chart_name, characteristic):
        return False
    numeric = pd.to_numeric(pd.Series(values), errors="coerce").dropna()
    counts = numeric.value_counts()
    if len(counts) != 2:
        return False
    high_value = numeric.max()
    return int(counts.get(high_value, 0)) == 1


def normalized_characteristic(value: Any) -> str:
    name = str(value or "Nominal").strip().title()
    return "Smaller" if name == "Sigma" else name


def required_control_limits(characteristic: Any) -> tuple[str, ...]:
    """Return limit values required for calculation; Target is optional."""
    name = normalized_characteristic(characteristic)
    if name == "Bigger":
        return ("LCL",)
    if name == "Smaller":
        return ("UCL",)
    return ("UCL", "LCL")


def missing_required_control_limits(chart_info: Mapping[str, Any]) -> list[str]:
    return [
        field for field in required_control_limits(chart_info.get("Characteristics"))
        if pd.isna(pd.to_numeric(pd.Series([chart_info.get(field)]), errors="coerce").iloc[0])
    ]


def chart_limits_for_plot(chart_info: Any, values: Any) -> Any:
    """Fill only the non-applicable side used to frame one-sided plots.

    Smaller charts use zero as their display LCL. Bigger charts leave a
    missing UCL hidden so the plot scale follows the observed data.
    """
    result = chart_info.copy()
    characteristic = normalized_characteristic(result.get("Characteristics"))
    if characteristic == "Smaller" and pd.isna(result.get("LCL")):
        result["LCL"] = 0.0

    return result
