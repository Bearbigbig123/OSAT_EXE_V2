import tempfile
import unittest
import json
from pathlib import Path

import numpy as np
import pandas as pd

from chart_limit_rules import (
    chart_limits_for_plot,
    missing_required_control_limits,
    required_control_limits,
)
from CL_limit_class import CLTightenCalculator
from oob_module_NGK_nostatic import plot_spc_by_tool_group


class OneSidedControlLimitTests(unittest.TestCase):
    def test_target_is_optional_and_only_applicable_side_is_required(self):
        self.assertEqual(required_control_limits("Nominal"), ("UCL", "LCL"))
        self.assertEqual(required_control_limits("Bigger"), ("LCL",))
        self.assertEqual(required_control_limits("Smaller"), ("UCL",))

        self.assertEqual(missing_required_control_limits({
            "Characteristics": "Bigger", "LCL": 90, "UCL": np.nan, "Target": np.nan,
        }), [])
        self.assertEqual(missing_required_control_limits({
            "Characteristics": "Smaller", "UCL": 110, "LCL": np.nan, "Target": np.nan,
        }), [])
        self.assertEqual(missing_required_control_limits({
            "Characteristics": "Nominal", "UCL": 110, "LCL": np.nan, "Target": np.nan,
        }), ["LCL"])

    def test_smaller_plot_uses_zero_lcl_without_changing_source(self):
        source = {"Characteristics": "Smaller", "UCL": 110, "LCL": np.nan, "Target": np.nan}
        plotted = chart_limits_for_plot(source, [98, 100, 102])
        self.assertEqual(plotted["LCL"], 0.0)
        self.assertTrue(pd.isna(plotted["Target"]))
        self.assertTrue(pd.isna(source["LCL"]))

    def test_bigger_plot_keeps_missing_ucl_hidden(self):
        source = {
            "Characteristics": "Bigger", "LCL": 80, "UCL": np.nan,
            "Target": np.nan, "Resolution": 0.1,
        }
        plotted = chart_limits_for_plot(source, [90, 95, 100])
        self.assertTrue(pd.isna(plotted["UCL"]))
        self.assertTrue(pd.isna(source["UCL"]))

    def test_control_limit_loader_accepts_one_sided_rows_without_target(self):
        rows = pd.DataFrame([
            {"Characteristics": "Bigger", "UCL": np.nan, "LCL": 90},
            {"Characteristics": "Smaller", "UCL": 110, "LCL": np.nan},
        ])
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "All_Chart_Information.xlsx"
            rows.to_excel(path, sheet_name="Chart", index=False)
            loaded = CLTightenCalculator().load_chart_information(path)
        self.assertEqual(len(loaded), 2)
        self.assertIn("Target", loaded.columns)
        self.assertTrue(loaded["Target"].isna().all())

    def test_bigger_plot_renders_without_target_or_ucl(self):
        frame = pd.DataFrame({
            "point_time": pd.date_range("2026-11-01", periods=10, freq="D"),
            "point_val": [95, 96, 97, 98, 99, 100, 101, 102, 103, 104],
            "Matching": ["Tool01"] * 5 + ["Tool02"] * 5,
        })
        chart = {
            "group_name": "G", "chart_name": "C", "Characteristics": "Bigger",
            "UCL": np.nan, "LCL": 90, "Target": np.nan, "Resolution": 0.1,
            "by_tool_median_shift_all_tools_json": "[]",
        }
        canvas = plot_spc_by_tool_group(
            frame, chart, pd.Timestamp("2026-11-06"), pd.Timestamp("2026-11-10")
        )
        labels = {text.get_text() for text in canvas.figure.axes[0].texts}
        self.assertNotIn("UCL", labels)
        self.assertIn("LCL", labels)
        self.assertNotIn("Target", labels)

    def test_grouping_plot_collapses_more_than_ten_tools_into_others(self):
        rows = []
        details = []
        for tool_index in range(12):
            tool = f"Tool{tool_index:02d}"
            for point_index in range(5):
                rows.append({
                    "point_time": pd.Timestamp("2026-11-01") + pd.Timedelta(days=point_index),
                    "point_val": 100 + tool_index * 0.1 + point_index * 0.01,
                    "Matching": tool,
                })
            details.append({
                "tool": tool, "eligible": True, "highlight": tool == "Tool11",
                "triggered_rules": ["P50_shift"] if tool == "Tool11" else [],
                "p50_k": 3.2 if tool == "Tool11" else 0.2,
                "k": 3.2 if tool == "Tool11" else 0.2,
            })
        chart = {
            "group_name": "G", "chart_name": "C", "Characteristics": "Nominal",
            "UCL": 105, "LCL": 95, "Target": 100,
            "by_tool_median_shift_all_tools_json": json.dumps(details),
        }
        canvas = plot_spc_by_tool_group(pd.DataFrame(rows), chart)
        legend_labels = [text.get_text() for text in canvas.figure.axes[0].get_legend().get_texts()]
        self.assertEqual(len(legend_labels), 11)
        self.assertTrue(legend_labels[0].startswith("Tool11 (P50 K=3.20)"))
        self.assertEqual(legend_labels[-1], "Others (2 tools)")
        dotted_boundaries = [
            line for line in canvas.figure.axes[0].lines if line.get_linestyle() == ":"
        ]
        self.assertEqual(len(dotted_boundaries), 0)
        plotted_lines = [
            line for line in canvas.figure.axes[0].lines
            if len(line.get_xdata()) == 5
        ]
        self.assertEqual(list(plotted_lines[0].get_xdata()), list(range(0, 5)))
        self.assertEqual(list(plotted_lines[1].get_xdata()), list(range(5, 10)))


if __name__ == "__main__":
    unittest.main()
