"""Shared one-sided control-limit validation and display defaults."""

from __future__ import annotations

from typing import Any, Mapping

import pandas as pd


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
