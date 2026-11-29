"""Shared one-sided control-limit validation and display defaults."""

from __future__ import annotations

from typing import Any, Mapping

import numpy as np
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

    Smaller charts use zero as their display LCL. Bigger charts derive a
    display-only UCL above the observed data. These values must not be used as
    supplied control limits in alarm calculations.
    """
    result = chart_info.copy()
    characteristic = normalized_characteristic(result.get("Characteristics"))
    numeric_values = pd.to_numeric(pd.Series(values), errors="coerce").dropna().to_numpy(dtype=float)

    if characteristic == "Smaller" and pd.isna(result.get("LCL")):
        result["LCL"] = 0.0
    elif characteristic == "Bigger" and pd.isna(result.get("UCL")) and len(numeric_values):
        data_min = float(np.min(numeric_values))
        data_max = float(np.max(numeric_values))
        lcl = pd.to_numeric(pd.Series([result.get("LCL")]), errors="coerce").iloc[0]
        distances = [data_max - data_min]
        if pd.notna(lcl):
            distances.append(data_max - float(lcl))
        resolution = pd.to_numeric(pd.Series([result.get("Resolution")]), errors="coerce").iloc[0]
        if pd.notna(resolution) and float(resolution) > 0:
            distances.append(float(resolution) * 10.0)
        distance = max([value for value in distances if np.isfinite(value)] or [1.0])
        if distance <= 0:
            distance = max(abs(data_max) * 0.1, 1.0)
        result["UCL"] = data_max + distance * 0.1

    return result
