import os
import re
import pandas as pd
import numpy as np
from PyQt6 import QtWidgets, QtCore, QtGui
import pickle

# Translation System
from translations import get_translator, tr
from analysis_selection import filter_chart_info_for_analysis, warn_if_no_analysis_selection
from by_tool_oob_analysis import (
    build_by_tool_plot_styles,
    evenly_sample_plot_rows,
    others_display_point_cap,
)
from chart_limit_rules import particle_smaller_denominator


TOOL_OUTLIER_SIGMA = 2.5
TOOL_MATCHING_MIN_POINTS = 5


def tool_matching_sigma_denominator(sigma, chart_name, characteristic):
    """Apply the minimum denominator for Smaller particle/PAR charts."""
    return particle_smaller_denominator(sigma, chart_name, characteristic)


def normalize_matching_groups(df, group_column="matching_group"):
    """Trim Tool identifiers and exclude rows that have no attributable Tool."""
    normalized = df.copy()
    if group_column not in normalized.columns:
        return normalized.iloc[0:0].copy()
    groups = normalized[group_column].astype("string").str.strip()
    missing_tokens = {"", "nan", "none", "null", "<na>", "unknown"}
    valid = groups.notna() & ~groups.str.lower().isin(missing_tokens)
    normalized = normalized.loc[valid].copy()
    normalized[group_column] = groups.loc[valid].astype(str)
    return normalized


def remove_tool_outliers(df, group_column="matching_group", value_column="point_val",
                         sigma_limit=TOOL_OUTLIER_SIGMA):
    """Remove one-pass mean +/- sigma_limit * sample-SD outliers per Tool."""
    if df.empty or group_column not in df.columns or value_column not in df.columns:
        return df.copy(), df.iloc[0:0].copy()

    cleaned = df.copy()
    cleaned[value_column] = pd.to_numeric(cleaned[value_column], errors="coerce")
    group_values = cleaned.groupby(group_column, dropna=False)[value_column]
    group_mean = group_values.transform("mean")
    group_sigma = group_values.transform("std")
    valid_sigma = group_sigma.notna() & (group_sigma > 0)
    distance = (cleaned[value_column] - group_mean).abs()
    outlier_mask = valid_sigma & (distance > sigma_limit * group_sigma)
    return cleaned.loc[~outlier_mask].copy(), cleaned.loc[outlier_mask].copy()


def filter_plot_eligible_tools(df, group_column="matching_group",
                               value_column="point_val",
                               min_points=TOOL_MATCHING_MIN_POINTS):
    """Keep only Tool groups with enough usable points to be compared."""
    if df.empty or group_column not in df.columns or value_column not in df.columns:
        return df.iloc[0:0].copy()
    group_count = df.groupby(group_column, dropna=False)[value_column].transform("count")
    return df.loc[group_count >= min_points].copy()


def format_matching_value(value, index_value=False, detailed=False):
    """Format Tool Matching values compactly without changing stored precision."""
    if value in ("Insufficient Data", "No Comparison", "", None, "-"):
        return str(value)
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    if not np.isfinite(number):
        return "∞" if number > 0 else ("-∞" if number < 0 else "NaN")
    if index_value:
        decimal_places = 6 if detailed else 3
        return f"{number:.{decimal_places}f}"
    significant_digits = 6 if detailed else 5
    return f"{number:.{significant_digits}g}"


def matching_value_tooltip(value):
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    return f"Full precision: {number:.10g}" if np.isfinite(number) else str(number)


def matching_alarm_result(mean_index, sigma_index, k_value, sigma, sigma_reference, settings):
    """Return the Tool Matching alarm state and type using current settings."""
    if mean_index == "Insufficient Data" or sigma_index == "Insufficient Data" or k_value == "No Comparison":
        return False, ""
    try:
        mean_threshold = settings.get("mean_index_threshold", 1.0) if settings.get("mean_index_enabled", False) else 1.0
        sigma_threshold = (
            settings.get("sigma_index_threshold", 2.0)
            if settings.get("sigma_index_enabled", False)
            else float(k_value)
        )
        mean_alarm = float(mean_index) >= float(mean_threshold)
        zero_sigma_match = float(sigma) == 0.0 and float(sigma_reference) == 0.0
        sigma_alarm = False if zero_sigma_match else float(sigma_index) >= float(sigma_threshold)
    except (TypeError, ValueError):
        return False, ""
    if mean_alarm and sigma_alarm:
        return True, "Mean, Sigma"
    if mean_alarm:
        return True, "Mean"
    if sigma_alarm:
        return True, "Sigma"
    return False, ""


def build_alarm_ppt_sections(all_results, mean_threshold=1.0):
    """Group and sort export rows for the severity-sectioned alarm deck."""
    columns = [
        "Need_matching", "AbnormalType", "GroupName", "ChartName", "matching_group",
        "mean_matching_index", "sigma_matching_index", "K", "mean", "sigma",
        "mean_median", "sigma_median", "samplesize", "characteristic",
    ]
    records = []
    for values in all_results or []:
        record = dict(zip(columns, values))
        if not record.get("Need_matching"):
            continue
        try:
            record["_mean"] = float(record["mean_matching_index"])
            record["_sigma"] = float(record["sigma_matching_index"])
        except (TypeError, ValueError):
            continue
        alarm_type = str(record.get("AbnormalType", ""))
        if "Mean" in alarm_type and "Sigma" in alarm_type:
            record["_category"] = "Mean & Sigma Mismatching"
        elif alarm_type == "Mean":
            record["_category"] = "Only Mean Mismatching"
        elif alarm_type == "Sigma":
            record["_category"] = "Only Sigma Mismatching"
        else:
            continue
        records.append(record)

    try:
        mean_threshold_value = float(mean_threshold)
    except (TypeError, ValueError):
        mean_threshold_value = 1.0
    mean_bands = [
        ("Mean Index >= 5 sigma", lambda value: value >= 5),
        ("3 sigma <= Mean Index < 5 sigma", lambda value: 3 <= value < 5),
        ("2 sigma <= Mean Index < 3 sigma", lambda value: 2 <= value < 3),
        ("1 sigma <= Mean Index < 2 sigma", lambda value: mean_threshold_value <= value < 2),
    ]
    sigma_bands = [
        ("Sigma Index >= Alarm Threshold", lambda value: True),
    ]
    sections = []
    for category in ("Mean & Sigma Mismatching", "Only Mean Mismatching", "Only Sigma Mismatching"):
        category_rows = [record for record in records if record["_category"] == category]
        bands = sigma_bands if category == "Only Sigma Mismatching" else mean_bands
        value_key = "_sigma" if category == "Only Sigma Mismatching" else "_mean"
        for band_label, predicate in bands:
            band_rows = [record for record in category_rows if predicate(record[value_key])]
            if not band_rows:
                continue
            if category == "Mean & Sigma Mismatching":
                band_rows.sort(key=lambda record: (-record["_sigma"], -record["_mean"], str(record["GroupName"]), str(record["ChartName"]), str(record["matching_group"])))
            elif category == "Only Mean Mismatching":
                band_rows.sort(key=lambda record: (-record["_mean"], str(record["GroupName"]), str(record["ChartName"]), str(record["matching_group"])))
            else:
                band_rows.sort(key=lambda record: (-record["_sigma"], str(record["GroupName"]), str(record["ChartName"]), str(record["matching_group"])))
            sections.append({"category": category, "band": band_label, "records": band_rows})
    return sections


def build_alarm_ppt_grade_summary(sections):
    """Aggregate unique alarm Tools and Charts into management-level severity grades."""
    records = [record for section in sections for record in section.get("records", [])]
    lower_band_label = next(
        (
            section["band"]
            for section in sections
            if "Mean Index < 2 sigma" in str(section.get("band", ""))
        ),
        "1 sigma <= Mean Index < 2 sigma",
    )
    grade_specs = [
        ("mean_ge_5", "Mean Index >= 5 sigma", lambda record: record.get("_category") != "Only Sigma Mismatching" and record.get("_mean", 0) >= 5),
        ("mean_3_5", "3 sigma <= Mean Index < 5 sigma", lambda record: record.get("_category") != "Only Sigma Mismatching" and 3 <= record.get("_mean", 0) < 5),
        ("mean_2_3", "2 sigma <= Mean Index < 3 sigma", lambda record: record.get("_category") != "Only Sigma Mismatching" and 2 <= record.get("_mean", 0) < 3),
        ("mean_threshold_2", lower_band_label, lambda record: record.get("_category") != "Only Sigma Mismatching" and record.get("_mean", 0) < 2),
        ("sigma_alarm", "Sigma Index >= Alarm Threshold", lambda record: record.get("_category") == "Only Sigma Mismatching"),
        ("all_alarms", "All Alarm Types / Total", lambda record: True),
    ]
    summary = []
    for key, label, predicate in grade_specs:
        grade_records = [record for record in records if predicate(record)]
        tool_keys = {
            (str(record.get("GroupName")), str(record.get("ChartName")), str(record.get("matching_group")))
            for record in grade_records
        }
        chart_keys = {
            (str(record.get("GroupName")), str(record.get("ChartName")))
            for record in grade_records
        }
        summary.append({
            "key": key,
            "label": label,
            "tool_count": len(tool_keys),
            "chart_count": len(chart_keys),
            "type_counts": [
                {
                    "label": label,
                    "tool_count": len({
                        (str(record.get("GroupName")), str(record.get("ChartName")), str(record.get("matching_group")))
                        for record in grade_records if record.get("_category") == category
                    }),
                    "chart_count": len({
                        (str(record.get("GroupName")), str(record.get("ChartName")))
                        for record in grade_records if record.get("_category") == category
                    }),
                }
                for label, category in (
                    ("Mean + Sigma", "Mean & Sigma Mismatching"),
                    ("Only Mean", "Only Mean Mismatching"),
                    ("Only Sigma", "Only Sigma Mismatching"),
                )
            ],
        })
    return summary


def select_matching_detail_tools(records, focus_group, abnormal_type, settings, max_tools=10):
    """Select/order tools for a detail plot without changing analysis results."""
    focus = str(focus_group)
    prepared = []
    for record in records:
        item = dict(record)
        item["group"] = str(item.get("group", ""))
        item["is_alarm"] = matching_alarm_result(
            item.get("mean_index"), item.get("sigma_index"), item.get("K"),
            item.get("sigma"), item.get("sigma_median"), settings,
        )[0]
        prepared.append(item)

    available = [item for item in prepared if item["group"]]
    focus_item = next((item for item in available if item["group"] == focus), None)
    reference_pool = [item for item in available if item["group"] != focus and not item["is_alarm"]]
    if not reference_pool:
        reference_pool = [item for item in available if item["group"] != focus]

    def numeric(item, key):
        try:
            value = float(item.get(key))
            return value if np.isfinite(value) else float("inf")
        except (TypeError, ValueError):
            return float("inf")

    alarm_text = str(abnormal_type or "").lower()
    if "mean" in alarm_text and "sigma" in alarm_text:
        def reference_key(item):
            mean_threshold = float(settings.get("mean_index_threshold", 1.0)) if settings.get("mean_index_enabled", False) else 1.0
            sigma_threshold = (float(settings.get("sigma_index_threshold", 2.0))
                               if settings.get("sigma_index_enabled", False) else numeric(item, "K"))
            sigma_threshold = sigma_threshold if np.isfinite(sigma_threshold) and sigma_threshold > 0 else 2.0
            return (max(numeric(item, "mean_index") / mean_threshold,
                        numeric(item, "sigma_index") / sigma_threshold),
                    -numeric(item, "count"), item["group"])
    elif "sigma" in alarm_text:
        reference_key = lambda item: (numeric(item, "sigma_index"), -numeric(item, "count"), item["group"])
    else:
        reference_key = lambda item: (numeric(item, "mean_index"), -numeric(item, "count"), item["group"])

    reference_item = min(reference_pool, key=reference_key) if reference_pool else None
    reserved = {focus}
    if reference_item:
        reserved.add(reference_item["group"])
    volume_items = sorted(
        (item for item in available if item["group"] not in reserved),
        key=lambda item: (-numeric(item, "count"), item["group"]),
    )[:max(0, max_tools - len(reserved))]
    ordered = [item["group"] for item in volume_items]
    if reference_item:
        ordered.append(reference_item["group"])
    if focus_item:
        ordered.append(focus)
    return ordered, (reference_item["group"] if reference_item else None)


def matching_axis_layout(tool_count):
    """Keep Tool labels readable through at least 20 groups."""
    if tool_count <= 10:
        return {"rotation": 45, "fontsize": 8, "figure_width": 7.0, "legend_columns": 1}
    if tool_count <= 20:
        return {
            "rotation": 45,
            "fontsize": 7,
            "figure_width": max(8.0, 5.0 + 0.35 * tool_count),
            "legend_columns": 2,
        }
    return {
        "rotation": 45,
        "fontsize": 6.5,
        "figure_width": min(14.0, 6.0 + 0.3 * tool_count),
        "legend_columns": 3,
    }

# Check if openpyxl package is installed
try:
    import openpyxl
except ImportError:
    openpyxl = None

class FormulaExplanationDialog(QtWidgets.QDialog):
    """公式說明對話框"""
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(tr("formula_explanation"))
        self.setMinimumSize(900, 600)
        self.init_ui()
    
    def init_ui(self):
        layout = QtWidgets.QVBoxLayout(self)
        
        # 標題
        title_label = QtWidgets.QLabel("<h2 style='text-align:center; color:#344CB7;'>📖 Formula Explanation / 公式說明</h2>")
        title_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(title_label)
        
        # 滾動區域
        scroll = QtWidgets.QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        
        content_widget = QtWidgets.QWidget()
        content_layout = QtWidgets.QHBoxLayout(content_widget)
        content_layout.setContentsMargins(10, 10, 10, 10)
        content_layout.setSpacing(15)
        
        # ===== 左側：英文版 =====
        left_widget = QtWidgets.QWidget()
        left_layout = QtWidgets.QVBoxLayout(left_widget)
        left_layout.setSpacing(15)
        
        notice_label_en = QtWidgets.QLabel()
        notice_label_en.setWordWrap(True)
        notice_label_en.setTextFormat(QtCore.Qt.TextFormat.RichText)
        notice_label_en.setFont(QtGui.QFont("Arial", 10))
        notice_html_en = """
<div style='background-color:#f5f5f5; padding:12px; border-radius:6px; font-size:13px; margin-bottom:15px; font-family:Arial;'>
  <strong style='font-size:15px;'>⚠ Notice</strong>
  <p style='margin:8px 0;'>Table only shows items requiring attention (abnormal detection criteria):</p>
  <ul style='margin:8px 0 8px 20px; padding-left:0; line-height:1.8;'>
    <li><span style='color:#d9534f;'><strong>mean_matching_index ≥ 1</strong></span>: Mean not matched</li>
    <li><span style='color:#d9534f;'><strong>sigma_matching_index ≥ K</strong></span>: Sigma not matched</li>
    <li><span style='color:#8a6d3b;'><strong>Insufficient Data</strong></span>: Sample size less than 5</li>
  </ul>
</div>
        """
        notice_label_en.setText(notice_html_en)
        left_layout.addWidget(notice_label_en)
        
        formula_label_en = QtWidgets.QLabel()
        formula_label_en.setWordWrap(True)
        formula_label_en.setTextFormat(QtCore.Qt.TextFormat.RichText)
        formula_label_en.setFont(QtGui.QFont("Arial", 10))
        formula_html_en = """
<div style="background-color:#e8f4f8; padding:15px; border-radius:6px; font-size:13px; line-height:1.6; font-family:Arial; border: 2px solid #344CB7;">
  <strong style='font-size:15px;'>📘 Calculation Formula</strong>
  <table style="font-size:12px; margin-top:12px; font-family:Arial; width:100%;">
    <tr>
      <td style="vertical-align:top; padding:8px; padding-right:12px; width:35%;"><strong>Mean Matching Index:</strong></td>
      <td style="padding:8px;">
        <u>Two-group comparison:</u><br>
        <code style='background:#fff; padding:2px 6px; border-radius:3px;'>|μ₁ − μ₂| / min(σ₁, σ₂)</code><br><br>
        <u>Multi-group comparison:</u><br>
        <code style='background:#fff; padding:2px 6px; border-radius:3px;'>|μ − median(μ)| / median(σ)</code>
      </td>
    </tr>
    <tr>
      <td style="vertical-align:top; padding:8px; padding-right:12px;"><strong>Sigma Matching Index:</strong></td>
      <td style="padding:8px;">
        <u>Two-group comparison:</u><br>
        <code style='background:#fff; padding:2px 6px; border-radius:3px;'>σ / min(σ₁, σ₂)</code><br><br>
        <u>Multi-group comparison:</u><br>
        <code style='background:#fff; padding:2px 6px; border-radius:3px;'>σ / median(σ)</code>
      </td>
    </tr>
    <tr>
      <td style="vertical-align:top; padding:8px; padding-right:12px;"><strong>K Value:</strong></td>
      <td style="padding:8px;">
        <code style='background:#fff; padding:6px 10px; border-radius:3px; display:block; line-height:1.8;'>
          n = Sample size<br>
          n ≤ 4: No comparison<br>
          5 ≤ n ≤ 10: K = 1.73<br>
          11 ≤ n ≤ 120: K = 1.414<br>
          n > 120: K = 1.15
        </code>
      </td>
    </tr>
  </table>
  <div style="margin-top:15px; padding:12px; background:#fff; border-radius:4px; font-size:12px; color:#344CB7;">
    <strong>【Calculation Description for Filter Mode】</strong><br>
    <ul style="margin:8px 0 8px 20px; padding-left:0; line-height:1.8;">
      <li><strong>Mean/Std/Sample Size:</strong> For each matching_group, take data within "one month before the specified date", fill to specified number if insufficient (default 5, adjustable via UI), then calculate mean/std/count.</li>
      <li><strong>Median(sigma):</strong> For each matching_group, take data within "six months before the specified date", fill to specified number if insufficient (default 5), calculate std for each group, then take median.</li>
      <li><strong>Chart Display:</strong> Based on data "within one month (filled to specified number)".</li>
      <li><strong>Multiple Data Points:</strong> If multiple data points exist for the same group at the same time, all are included in calculation.</li>
    </ul>
    <span style="color:#8a6d3b; font-style:italic;">• All Data mode directly uses all data for group calculation without filling</span>
  </div>
</div>
        """
        formula_label_en.setText(formula_html_en)
        left_layout.addWidget(formula_label_en)
        left_layout.addStretch()
        
        # ===== 右側：中文版 =====
        right_widget = QtWidgets.QWidget()
        right_layout = QtWidgets.QVBoxLayout(right_widget)
        right_layout.setSpacing(15)
        
        notice_label_zh = QtWidgets.QLabel()
        notice_label_zh.setWordWrap(True)
        notice_label_zh.setTextFormat(QtCore.Qt.TextFormat.RichText)
        notice_label_zh.setFont(QtGui.QFont("Microsoft JhengHei", 10))
        notice_html_zh = """
<div style='background-color:#f5f5f5; padding:12px; border-radius:6px; font-size:13px; margin-bottom:15px; font-family:Microsoft JhengHei;'>
  <strong style='font-size:15px;'>⚠ 注意</strong>
  <p style='margin:8px 0;'>表格僅顯示需要關注的項目（異常檢測標準）：</p>
  <ul style='margin:8px 0 8px 20px; padding-left:0; line-height:1.8;'>
    <li><span style='color:#d9534f;'><strong>mean_matching_index ≥ 1</strong></span>：平均值不匹配</li>
    <li><span style='color:#d9534f;'><strong>sigma_matching_index ≥ K</strong></span>：標準差不匹配</li>
    <li><span style='color:#8a6d3b;'><strong>資料不足</strong></span>：樣本數少於5個</li>
  </ul>
</div>
        """
        notice_label_zh.setText(notice_html_zh)
        right_layout.addWidget(notice_label_zh)
        
        formula_label_zh = QtWidgets.QLabel()
        formula_label_zh.setWordWrap(True)
        formula_label_zh.setTextFormat(QtCore.Qt.TextFormat.RichText)
        formula_label_zh.setFont(QtGui.QFont("Microsoft JhengHei", 10))
        formula_html_zh = """
<div style="background-color:#e8f4f8; padding:15px; border-radius:6px; font-size:13px; line-height:1.6; font-family:Microsoft JhengHei; border: 2px solid #344CB7;">
  <strong style='font-size:15px;'>📘 計算公式</strong>
  <table style="font-size:12px; margin-top:12px; font-family:Microsoft JhengHei; width:100%;">
    <tr>
      <td style="vertical-align:top; padding:8px; padding-right:12px; width:35%;"><strong>平均值匹配指數：</strong></td>
      <td style="padding:8px;">
        <u>兩組比較：</u><br>
        <code style='background:#fff; padding:2px 6px; border-radius:3px;'>|μ₁ − μ₂| / min(σ₁, σ₂)</code><br><br>
        <u>多組比較：</u><br>
        <code style='background:#fff; padding:2px 6px; border-radius:3px;'>|μ − median(μ)| / median(σ)</code>
      </td>
    </tr>
    <tr>
      <td style="vertical-align:top; padding:8px; padding-right:12px;"><strong>標準差匹配指數：</strong></td>
      <td style="padding:8px;">
        <u>兩組比較：</u><br>
        <code style='background:#fff; padding:2px 6px; border-radius:3px;'>σ / min(σ₁, σ₂)</code><br><br>
        <u>多組比較：</u><br>
        <code style='background:#fff; padding:2px 6px; border-radius:3px;'>σ / median(σ)</code>
      </td>
    </tr>
    <tr>
      <td style="vertical-align:top; padding:8px; padding-right:12px;"><strong>K 值：</strong></td>
      <td style="padding:8px;">
        <code style='background:#fff; padding:6px 10px; border-radius:3px; display:block; line-height:1.8;'>
          n = 樣本數<br>
          n ≤ 4：不進行比較<br>
          5 ≤ n ≤ 10：K = 1.73<br>
          11 ≤ n ≤ 120：K = 1.414<br>
          n > 120：K = 1.15
        </code>
      </td>
    </tr>
  </table>
  <div style="margin-top:15px; padding:12px; background:#fff; border-radius:4px; font-size:12px; color:#344CB7;">
    <strong>【篩選模式計算說明】</strong><br>
    <ul style="margin:8px 0 8px 20px; padding-left:0; line-height:1.8;">
      <li><strong>平均值/標準差/樣本數：</strong>對每個 matching_group，取「指定日期前一個月內」的資料，不足時補滿至指定筆數（預設5筆，可由UI調整），再計算 mean/std/count。</li>
      <li><strong>Median(sigma)：</strong>對每個 matching_group，取「指定日期前六個月內」的資料，不足時補滿至指定筆數（預設5筆），對每組計算 std 後取中位數。</li>
      <li><strong>圖表顯示：</strong>基於「一個月內（補滿至指定筆數）」的資料。</li>
      <li><strong>多筆資料：</strong>若同一組同一時間有多筆資料，皆納入計算。</li>
    </ul>
    <span style="color:#8a6d3b; font-style:italic;">• 全算模式直接使用所有資料進行分組計算，不進行補滿</span>
  </div>
</div>
        """
        formula_label_zh.setText(formula_html_zh)
        right_layout.addWidget(formula_label_zh)
        right_layout.addStretch()
        
        # 加入左右兩側到內容佈局
        content_layout.addWidget(left_widget)
        content_layout.addWidget(right_widget)
        
        scroll.setWidget(content_widget)
        layout.addWidget(scroll)
        
        # 關閉按鈕
        button_layout = QtWidgets.QHBoxLayout()
        button_layout.addStretch()
        close_btn = QtWidgets.QPushButton(tr("close"))
        close_btn.setStyleSheet("""
            QPushButton {
                background-color: #344CB7;
                color: white;
                border-radius: 8px;
                padding: 8px 20px;
                font-weight: bold;
            }
            QPushButton:hover { background-color: #577BC1; }
            QPushButton:pressed { background-color: #000957; }
        """)
        close_btn.clicked.connect(self.accept)
        button_layout.addWidget(close_btn)
        layout.addLayout(button_layout)


class ToolMatchingSettingsDialog(QtWidgets.QDialog):
    """Tool Matching 設定對話框"""
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(tr("settings"))
        self.setMinimumWidth(500)
        self.init_ui()
    
    def init_ui(self):
        layout = QtWidgets.QVBoxLayout(self)
        
        # 分組：閾值設定
        threshold_group = QtWidgets.QGroupBox(tr("threshold_settings"))
        threshold_layout = QtWidgets.QVBoxLayout(threshold_group)
        
        mean_layout = QtWidgets.QHBoxLayout()
        self.mean_index_checkbox = QtWidgets.QCheckBox()
        self.mean_threshold_label = QtWidgets.QLabel(tr("mean_index_threshold"))
        self.mean_index_threshold_spin = QtWidgets.QDoubleSpinBox()
        self.mean_index_threshold_spin.setRange(0, 10)
        self.mean_index_threshold_spin.setValue(1.0)
        self.mean_index_threshold_spin.setSingleStep(0.1)
        self.mean_index_threshold_spin.setEnabled(False)
        mean_layout.addWidget(self.mean_index_checkbox)
        mean_layout.addWidget(self.mean_threshold_label)
        mean_layout.addWidget(self.mean_index_threshold_spin)
        mean_layout.addStretch()
        self.mean_index_checkbox.stateChanged.connect(
            lambda: self.mean_index_threshold_spin.setEnabled(self.mean_index_checkbox.isChecked())
        )
        threshold_layout.addLayout(mean_layout)
        
        sigma_layout = QtWidgets.QHBoxLayout()
        self.sigma_index_checkbox = QtWidgets.QCheckBox()
        self.sigma_threshold_label = QtWidgets.QLabel(tr("sigma_index_threshold"))
        self.sigma_index_threshold_spin = QtWidgets.QDoubleSpinBox()
        self.sigma_index_threshold_spin.setRange(0, 10)
        self.sigma_index_threshold_spin.setValue(2.0)
        self.sigma_index_threshold_spin.setSingleStep(0.1)
        self.sigma_index_threshold_spin.setEnabled(False)
        sigma_layout.addWidget(self.sigma_index_checkbox)
        sigma_layout.addWidget(self.sigma_threshold_label)
        sigma_layout.addWidget(self.sigma_index_threshold_spin)
        sigma_layout.addStretch()
        self.sigma_index_checkbox.stateChanged.connect(
            lambda: self.sigma_index_threshold_spin.setEnabled(self.sigma_index_checkbox.isChecked())
        )
        threshold_layout.addLayout(sigma_layout)
        
        layout.addWidget(threshold_group)
        
        # 分組：數據處理設定
        data_group = QtWidgets.QGroupBox(tr("data_processing_settings"))
        data_layout = QtWidgets.QVBoxLayout(data_group)
        
        fillnum_layout = QtWidgets.QHBoxLayout()
        self.fillnum_checkbox = QtWidgets.QCheckBox()
        self.fillnum_label = QtWidgets.QLabel(tr("fill_sample_size"))
        self.fillnum_spin = QtWidgets.QSpinBox()
        self.fillnum_spin.setMinimum(1)
        self.fillnum_spin.setMaximum(100)
        self.fillnum_spin.setValue(5)
        self.fillnum_spin.setEnabled(False)
        fillnum_layout.addWidget(self.fillnum_checkbox)
        fillnum_layout.addWidget(self.fillnum_label)
        fillnum_layout.addWidget(self.fillnum_spin)
        fillnum_layout.addStretch()
        self.fillnum_checkbox.stateChanged.connect(
            lambda: self.fillnum_spin.setEnabled(self.fillnum_checkbox.isChecked())
        )
        data_layout.addLayout(fillnum_layout)
        
        filter_layout = QtWidgets.QHBoxLayout()
        self.filter_mode_label = QtWidgets.QLabel(tr("data_filter_mode"))
        self.filter_mode_combo = QtWidgets.QComboBox()
        self.filter_mode_combo.addItems([
            tr("all_data"),
            tr("specified_date"),
            tr("latest_entry")
        ])
        self.filter_mode_combo.setFixedWidth(260)
        filter_layout.addWidget(self.filter_mode_label)
        filter_layout.addWidget(self.filter_mode_combo)
        filter_layout.addStretch()
        data_layout.addLayout(filter_layout)
        
        date_layout = QtWidgets.QHBoxLayout()
        self.base_date_label = QtWidgets.QLabel(tr("specified_base_date"))
        self.date_edit = QtWidgets.QDateEdit(QtCore.QDate.currentDate())
        self.date_edit.setDisplayFormat("yyyy-MM-dd")
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setEnabled(False)
        date_layout.addWidget(self.base_date_label)
        date_layout.addWidget(self.date_edit)
        date_layout.addStretch()
        self.filter_mode_combo.currentIndexChanged.connect(
            lambda idx: self.date_edit.setEnabled(idx == 1)
        )
        data_layout.addLayout(date_layout)
        
        layout.addWidget(data_group)

        excel_scope_layout = QtWidgets.QHBoxLayout()
        self.excel_scope_label = QtWidgets.QLabel(tr('tm_excel_scope'))
        self.excel_abnormal_radio = QtWidgets.QRadioButton(tr('tm_excel_abnormal_only'))
        self.excel_all_radio = QtWidgets.QRadioButton(tr('tm_excel_all'))
        self.excel_scope_group = QtWidgets.QButtonGroup(self)
        self.excel_scope_group.addButton(self.excel_abnormal_radio)
        self.excel_scope_group.addButton(self.excel_all_radio)
        self.excel_abnormal_radio.setChecked(True)
        excel_scope_layout.addWidget(self.excel_scope_label)
        excel_scope_layout.addWidget(self.excel_abnormal_radio)
        excel_scope_layout.addWidget(self.excel_all_radio)
        excel_scope_layout.addStretch()
        layout.addLayout(excel_scope_layout)
        
        # 按鈕
        button_layout = QtWidgets.QHBoxLayout()
        button_layout.addStretch()
        
        cancel_btn = QtWidgets.QPushButton(tr("cancel"))
        cancel_btn.clicked.connect(self.reject)
        button_layout.addWidget(cancel_btn)
        
        save_btn = QtWidgets.QPushButton(tr("save"))
        save_btn.setStyleSheet("""
            QPushButton { background-color: #344CB7; color: white; border-radius: 8px; padding: 8px 20px; font-weight: bold; }
            QPushButton:hover { background-color: #577BC1; }
            QPushButton:pressed { background-color: #000957; }
        """)
        save_btn.clicked.connect(self.accept)
        button_layout.addWidget(save_btn)
        
        layout.addLayout(button_layout)
    
    def get_settings(self):
        return {
            'mean_index_enabled': self.mean_index_checkbox.isChecked(),
            'mean_index_threshold': self.mean_index_threshold_spin.value(),
            'sigma_index_enabled': self.sigma_index_checkbox.isChecked(),
            'sigma_index_threshold': self.sigma_index_threshold_spin.value(),
            'fillnum_enabled': self.fillnum_checkbox.isChecked(),
            'fillnum_value': self.fillnum_spin.value(),
            'filter_mode': self.filter_mode_combo.currentIndex(),
            'excel_abnormal_only': self.excel_abnormal_radio.isChecked(),
            'base_date': self.date_edit.date()
        }
    
    def set_settings(self, settings):
        self.excel_abnormal_radio.setChecked(settings.get('excel_abnormal_only', True))
        self.excel_all_radio.setChecked(not settings.get('excel_abnormal_only', True))
        self.mean_index_checkbox.setChecked(settings.get('mean_index_enabled', False))
        self.mean_index_threshold_spin.setValue(settings.get('mean_index_threshold', 1.0))
        self.sigma_index_checkbox.setChecked(settings.get('sigma_index_enabled', False))
        self.sigma_index_threshold_spin.setValue(settings.get('sigma_index_threshold', 2.0))
        self.fillnum_checkbox.setChecked(settings.get('fillnum_enabled', False))
        self.fillnum_spin.setValue(settings.get('fillnum_value', 5))
        self.filter_mode_combo.setCurrentIndex(settings.get('filter_mode', 0))
        self.date_edit.setDate(settings.get('base_date', QtCore.QDate.currentDate()))


class ToolMatchingWidget(QtWidgets.QWidget):
    """
    Tool Matching Analysis Tool (Auto-OOB Style):
    - Auto read All_Chart_Information.xlsx
    - Auto load matching CSVs from raw_charts/
    - Auto apply Characteristics from master sheet
    - Perform mean/sigma matching checks based on characteristic
    - Display non-matching results and export to Excel
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent_app = parent
        self.info_path = getattr(parent, "filepath", self._get_resource_path('input/All_Chart_Information.xlsx'))
        self.raw_data_dir = getattr(parent, "raw_data_directory", self._get_resource_path('input/raw_charts/'))
        self.translator = get_translator()
        self.translator.register_observer(self)
        self.settings_store = QtCore.QSettings("OSAT", "SupplierSPC")
        
        font = QtGui.QFont("Microsoft JhengHei")
        font.setPointSize(10)
        self.setFont(font)
        
        self.tool_matching_settings = {
            'mean_index_enabled': False,
            'mean_index_threshold': 1.0,
            'sigma_index_enabled': False,
            'sigma_index_threshold': 2.0,
            'fillnum_enabled': False,
            'fillnum_value': 5,
            'filter_mode': 0,
            'excel_abnormal_only': True,
            'base_date': QtCore.QDate.currentDate()
        }
        self._load_saved_settings()
        
        self.current_export_data = None
        self.outlier_counts = {}
        self.init_ui()

    def update_paths(self, excel_path, raw_data_dir):
        self.info_path = excel_path
        self.raw_data_dir = raw_data_dir
        self.status_label.setText(
            tr("data_source_updated", "資料來源已更新：{file}").format(file=os.path.basename(excel_path))
        )

    def _load_saved_settings(self):
        bool_keys = ["mean_index_enabled", "sigma_index_enabled", "fillnum_enabled", "excel_abnormal_only"]
        for key in bool_keys:
            self.tool_matching_settings[key] = self.settings_store.value(
                f"tool_matching/{key}", self.tool_matching_settings[key], type=bool
            )
        for key in ["mean_index_threshold", "sigma_index_threshold"]:
            self.tool_matching_settings[key] = self.settings_store.value(
                f"tool_matching/{key}", self.tool_matching_settings[key], type=float
            )
        for key in ["fillnum_value", "filter_mode"]:
            self.tool_matching_settings[key] = self.settings_store.value(
                f"tool_matching/{key}", self.tool_matching_settings[key], type=int
            )
        saved_date = self.settings_store.value("tool_matching/base_date")
        if saved_date:
            parsed = QtCore.QDate.fromString(str(saved_date), QtCore.Qt.DateFormat.ISODate)
            if parsed.isValid():
                self.tool_matching_settings["base_date"] = parsed

    def _save_settings(self):
        for key, value in self.tool_matching_settings.items():
            if isinstance(value, QtCore.QDate):
                value = value.toString(QtCore.Qt.DateFormat.ISODate)
            self.settings_store.setValue(f"tool_matching/{key}", value)

    def _get_resource_path(self, relative_path):
        import sys, os
        if getattr(sys, 'frozen', False):
            base_path = os.path.dirname(sys.executable)
        else:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)

    def _find_matching_file(self, directory, group_name, chart_name):
        import os, re
        pattern = re.compile(rf"{re.escape(str(group_name))}_{re.escape(str(chart_name))}(?:_\d+_\d+)?\.csv$")
        if not os.path.exists(directory):
            return None
        for filename in os.listdir(directory):
            if pattern.match(filename):
                return os.path.join(directory, filename)
        return None

    def refresh_ui_texts(self):
        self.setWindowTitle(tr("tool_matching_title"))
        self.title_label.setText(f"<h2 style='color:#34495E;'>{tr('tool_matching_title')}</h2>")
        self.settings_button.setText(f"⚙️ {tr('settings')}")
        self.formula_btn.setText(f"📊 {tr('formula_explanation')}")
        self.run_btn.setText(f"▶ {tr('run_analysis')}")
        self.export_btn.setText(tr('export_to_excel'))
        self.export_ppt_btn.setText("Export Alarm PPT")
        if self.status_label.text() in ["Ready", "準備就緒"]:
            self.status_label.setText(tr("ready"))
        
        self.result_table.setHorizontalHeaderLabels([
            tr("view_details", "View Details"), tr("abnormal_type", "Abnormal Type"), tr("group_name"), tr("chart_name"), tr("matching_group"),
            tr("mean_index"), tr("sigma_index"), tr("k_value"),
            tr("mean"), tr("sigma"), tr("mean_median"), 
            tr("sigma_median"), tr("sample_size"), tr("characteristic", "Characteristic")
        ])
    
    def init_ui(self):
        self.setWindowTitle(tr("tool_matching_title"))
        self.resize(1200, 800)
        self.main_layout = QtWidgets.QVBoxLayout(self)
        self.setLayout(self.main_layout)

        # --- Top Control Area ---
        top_layout_widget = QtWidgets.QWidget()
        top_layout = QtWidgets.QVBoxLayout(top_layout_widget)

        self.title_label = QtWidgets.QLabel(f"<h2 style='color:#34495E;'>{tr('tool_matching_title')}</h2>")
        title_font = QtGui.QFont("Microsoft JhengHei")
        title_font.setPointSize(16)
        self.title_label.setFont(title_font)
        top_layout.addWidget(self.title_label)

        button_layout = QtWidgets.QHBoxLayout()
        button_layout.setSpacing(10)
        
        btn_font = QtGui.QFont("Microsoft JhengHei")
        btn_font.setBold(True)
        btn_font.setPointSize(11)

        self.settings_button = QtWidgets.QPushButton(f"⚙️ {tr('settings')}")
        self.settings_button.setMinimumHeight(45)
        self.settings_button.setMinimumWidth(120)
        self.settings_button.setFont(btn_font)
        self.settings_button.setStyleSheet("""
            QPushButton { background-color: #f8f9fa; color: #333; border: 2px solid #dee2e6; border-radius: 8px; padding: 8px 15px; font-weight: bold; }
            QPushButton:hover { background-color: #e9ecef; border-color: #adb5bd; }
            QPushButton:pressed { background-color: #dee2e6; }
        """)
        self.settings_button.clicked.connect(self.open_tool_matching_settings)
        button_layout.addWidget(self.settings_button)
        
        self.formula_btn = QtWidgets.QPushButton(f"📊 {tr('formula_explanation')}")
        self.formula_btn.setMinimumHeight(45)
        self.formula_btn.setMinimumWidth(120)
        self.formula_btn.setFont(btn_font)
        self.formula_btn.setStyleSheet(self.settings_button.styleSheet())
        self.formula_btn.clicked.connect(self.open_formula_explanation)
        button_layout.addWidget(self.formula_btn)
        
        self.run_btn = QtWidgets.QPushButton(f"▶ {tr('run_analysis')}")
        self.run_btn.setMinimumHeight(45)
        self.run_btn.setFont(btn_font)
        self.run_btn.setStyleSheet("""
            QPushButton { background-color: #344CB7; color: white; border: none; border-radius: 8px; padding: 10px 20px; font-weight: bold; }
            QPushButton:hover { background-color: #577BC1; }
            QPushButton:pressed { background-color: #000957; }
            QPushButton:disabled { background-color: #cccccc; color: #666666; }
        """)
        self.run_btn.clicked.connect(self.run_analysis)
        button_layout.addWidget(self.run_btn)

        self.export_btn = QtWidgets.QPushButton(tr('export_to_excel'))
        self.export_btn.setMinimumHeight(45)
        self.export_btn.setFont(btn_font)
        self.export_btn.setStyleSheet("""
            QPushButton { background-color: #217346; color: white; border: none; border-radius: 8px; padding: 10px 20px; font-weight: bold; }
            QPushButton:hover { background-color: #2e9e5e; }
            QPushButton:pressed { background-color: #145c30; }
            QPushButton:disabled { background-color: #cccccc; color: #666666; }
        """)
        self.export_btn.setEnabled(False)
        self.export_btn.clicked.connect(self.export_data)
        button_layout.addWidget(self.export_btn)

        self.export_ppt_btn = QtWidgets.QPushButton("Export Alarm PPT")
        self.export_ppt_btn.setMinimumHeight(45)
        self.export_ppt_btn.setFont(btn_font)
        self.export_ppt_btn.setStyleSheet("""
            QPushButton { background-color: #C2410C; color: white; border: none; border-radius: 8px; padding: 10px 20px; font-weight: bold; }
            QPushButton:hover { background-color: #EA580C; }
            QPushButton:pressed { background-color: #9A3412; }
            QPushButton:disabled { background-color: #cccccc; color: #666666; }
        """)
        self.export_ppt_btn.setEnabled(False)
        self.export_ppt_btn.clicked.connect(self.export_alarm_ppt)
        button_layout.addWidget(self.export_ppt_btn)

        button_layout.addStretch()
        top_layout.addLayout(button_layout)

        self.progress_bar = QtWidgets.QProgressBar()
        self.progress_bar.setFixedHeight(20)
        self.progress_bar.setVisible(False)
        top_layout.addWidget(self.progress_bar)

        self.status_label = QtWidgets.QLabel(tr("ready"))
        self.status_label.setFont(QtGui.QFont("Microsoft JhengHei", 10))
        top_layout.addWidget(self.status_label)

        self.main_layout.addWidget(top_layout_widget)

        # --- 結果表格 ---
        result_toolbar = QtWidgets.QHBoxLayout()
        self.result_search_input = QtWidgets.QLineEdit()
        self.result_search_input.setPlaceholderText(tr("search_results", "搜尋 Group、Chart 或異常類型"))
        self.result_search_input.setClearButtonEnabled(True)
        self.result_search_input.textChanged.connect(self.filter_result_table)
        result_toolbar.addWidget(self.result_search_input, 1)
        self.result_count_label = QtWidgets.QLabel(tr("no_results", "尚無結果"))
        result_toolbar.addWidget(self.result_count_label)
        self.main_layout.addLayout(result_toolbar)
        self.result_table = QtWidgets.QTableWidget()
        self.result_table.setColumnCount(14) 
        self.result_table.setHorizontalHeaderLabels([
            tr("view_details", "View Details"), tr("abnormal_type", "Abnormal Type"), tr("group_name"), tr("chart_name"), tr("matching_group"),
            tr("mean_index"), tr("sigma_index"), tr("k_value"),
            tr("mean"), tr("sigma"), tr("mean_median"), 
            tr("sigma_median"), tr("sample_size"), tr("characteristic", "Characteristic")
        ])
        self.result_table.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        self.result_table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectionBehavior.SelectRows)
        self.result_table.setAlternatingRowColors(True)
        self.result_table.horizontalHeader().setStretchLastSection(True)
        self.result_table.setStyleSheet("""
            QTableWidget { gridline-color: #d0d0d0; }
            QHeaderView::section { background-color: #344CB7; color: white; padding: 4px; font-weight: bold; }
            QTableWidget::item { background: transparent; }
            QTableWidget::item:selected { background: #e6f0fa !important; color: #222 !important; }
        """)
        self.main_layout.addWidget(self.result_table, 1)

    def filter_result_table(self):
        query = self.result_search_input.text().strip().lower()
        visible_count = 0
        for row in range(self.result_table.rowCount()):
            row_text = " ".join(
                self.result_table.item(row, column).text()
                for column in range(self.result_table.columnCount())
                if self.result_table.item(row, column) is not None
            ).lower()
            visible = not query or query in row_text
            self.result_table.setRowHidden(row, not visible)
            visible_count += int(visible)
        self.result_count_label.setText(
            tr("visible_result_count", "顯示 {visible} / {total} 筆").format(
                visible=visible_count, total=self.result_table.rowCount()
            )
        )

    def open_tool_matching_settings(self):
        dialog = ToolMatchingSettingsDialog(self)
        dialog.set_settings(self.tool_matching_settings)
        if dialog.exec() == QtWidgets.QDialog.DialogCode.Accepted:
            self.tool_matching_settings = dialog.get_settings()
            self._save_settings()
    
    def open_formula_explanation(self):
        dialog = FormulaExplanationDialog(self)
        dialog.exec()

    def get_k_value(self, n):
        if n <= 4:
            return "No Comparison"
        elif 5 <= n <= 10:
            return 1.73
        elif 11 <= n <= 120:
            return 1.414
        else:
            return 1.15

    def calculate_mean_index(self, mean1, mean2, min_sigma, characteristic):
        if min_sigma <= 0:
            means_equal = round(float(mean1), 8) == round(float(mean2), 8)
            if means_equal:
                return 0.0
            if characteristic == 'Bigger':
                return float('inf') if mean1 < mean2 else 0.0
            if characteristic in ['Smaller', 'Sigma']:
                return float('inf') if mean1 > mean2 else 0.0
            return float('inf')
        if characteristic == 'Bigger':
            return (mean2 - mean1) / min_sigma
        elif characteristic in ['Smaller', 'Sigma']:
            return (mean1 - mean2) / min_sigma
        else:
            return abs(mean1 - mean2) / min_sigma

    def run_analysis(self):
        info_path = self.info_path
        raw_dir = self.raw_data_dir

        if not os.path.exists(info_path) or not os.path.exists(raw_dir):
            self.status_label.setText("找不到輸入檔案：請確保 input/All_Chart_Information.xlsx 與 input/raw_charts/ 存在。")
            QtWidgets.QMessageBox.critical(self, "Error", "無法找到所需的輸入檔案。")
            return

        try:
            all_charts_info = pd.read_excel(info_path, sheet_name='Chart', engine='openpyxl')
        except Exception as e:
            self.status_label.setText(f"讀取 Excel 失敗: {e}")
            return

        all_charts_info = filter_chart_info_for_analysis(self, all_charts_info)
        if all_charts_info.empty:
            warn_if_no_analysis_selection(self)
            return

        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.status_label.setText("Starting file processing...")
        QtWidgets.QApplication.processEvents()

        filter_mode = self.tool_matching_settings.get('filter_mode', 0)
        base_date = self.tool_matching_settings.get('base_date', QtCore.QDate.currentDate()).toPyDate() if filter_mode == 1 else None
        fill_num = self.tool_matching_settings.get('fillnum_value', 5)

        results = []
        self.chart_figures = {}
        self.chart_plot_data = {}
        self.outlier_counts = {}
        total_charts = len(all_charts_info)

        for i, row in all_charts_info.iterrows():
            gname = str(row.get('GroupName', 'Unknown'))
            cname = str(row.get('ChartName', 'Unknown'))
            
            # 🔥 從 All_Chart_Information.xlsx 讀取屬性，預設為 Nominal
            characteristic = str(row.get('Characteristics', 'Nominal'))

            self.progress_bar.setValue(int(((i + 1) / total_charts) * 100))
            self.status_label.setText(f"Processing {i+1}/{total_charts}: {gname}_{cname}")
            QtWidgets.QApplication.processEvents()

            filepath = self._find_matching_file(raw_dir, gname, cname)
            if not filepath or not os.path.exists(filepath):
                continue

            try:
                subdf = pd.read_csv(filepath)
            except Exception:
                continue

            if subdf.empty or 'point_val' not in subdf.columns or 'point_time' not in subdf.columns:
                continue

            # 🔥 自動處理舊版的 ByTool 與新版的 Matching 欄位
            if 'Matching' in subdf.columns:
                subdf['matching_group'] = subdf['Matching']
            elif 'ByTool' in subdf.columns:
                subdf['matching_group'] = subdf['ByTool']
            else:
                subdf['matching_group'] = 'Unknown'
            subdf = normalize_matching_groups(subdf)

            subdf['characteristic'] = characteristic
            subdf['GroupName'] = gname
            subdf['ChartName'] = cname
            subdf["point_time"] = pd.to_datetime(subdf["point_time"], errors='coerce')
            subdf["point_val"] = pd.to_numeric(subdf["point_val"], errors='coerce')
            subdf = subdf.dropna(subset=['point_time', 'point_val'])

            # Tool Matching uses a one-pass, per-Tool 2.5-sigma cleanup. Removed
            # points do not enter date filtering, statistics, or chart rendering.
            subdf, outliers = remove_tool_outliers(subdf)
            self.outlier_counts[(gname, cname)] = len(outliers)

            if subdf.empty:
                continue

            if filter_mode == 0:
                group_stats = subdf.groupby("matching_group")["point_val"].agg(['mean', 'std', 'count']).reset_index()
                n_groups = len(group_stats)
                if n_groups == 2:
                    self._analyze_two_groups(group_stats, gname, cname, characteristic, results)
                else:
                    self._analyze_multiple_groups(subdf, group_stats, gname, cname, characteristic, results)
                self._create_boxplot_single(subdf, gname, cname, results)

            elif filter_mode == 1 or filter_mode == 2:
                if filter_mode == 1:
                    mean_end = pd.Timestamp(base_date)
                    sigma_end = pd.Timestamp(base_date)
                else:
                    latest_time = subdf["point_time"].max()
                    mean_end = latest_time
                    sigma_end = latest_time

                mean_start = mean_end - pd.DateOffset(months=1)
                sigma_start = sigma_end - pd.DateOffset(months=6)

                mean_df = subdf[(subdf["point_time"] > mean_start) & (subdf["point_time"] <= mean_end)].copy()
                sigma_df = subdf[(subdf["point_time"] > sigma_start) & (subdf["point_time"] <= sigma_end)].copy()
                min_time = subdf["point_time"].min()

                # 補齊 mean_df
                for mg in subdf["matching_group"].unique():
                    mg_mean = mean_df[mean_df["matching_group"] == mg]
                    if len(mg_mean) < fill_num:
                        all_mg = subdf[subdf["matching_group"] == mg].sort_values("point_time")
                        cur_start = mean_start
                        while len(mg_mean) < fill_num and cur_start > min_time:
                            cur_start = cur_start - pd.Timedelta(days=7)
                            mg_mean = all_mg[(all_mg["point_time"] > cur_start) & (all_mg["point_time"] <= mean_end)]
                        mean_df = pd.concat([mean_df, mg_mean]).drop_duplicates()

                # 補齊 sigma_df
                for mg in subdf["matching_group"].unique():
                    mg_sigma = sigma_df[sigma_df["matching_group"] == mg]
                    if len(mg_sigma) < fill_num:
                        all_mg = subdf[subdf["matching_group"] == mg].sort_values("point_time")
                        cur_start = sigma_start
                        while len(mg_sigma) < fill_num and cur_start > min_time:
                            cur_start = cur_start - pd.Timedelta(days=14)
                            mg_sigma = all_mg[(all_mg["point_time"] > cur_start) & (all_mg["point_time"] <= sigma_end)]
                        sigma_df = pd.concat([sigma_df, mg_sigma]).drop_duplicates()

                mean_stats = mean_df.groupby("matching_group")["point_val"].agg(['mean', 'count']).reset_index()
                sigma_stats = sigma_df.groupby("matching_group")["point_val"].agg(['std']).reset_index()
                group_stats = pd.merge(mean_stats, sigma_stats, on="matching_group", how="outer")
                group_stats = group_stats.fillna({"mean": 0, "std": 0, "count": 0})

                n_groups = len(group_stats)
                if n_groups == 2:
                    self._analyze_two_groups(group_stats, gname, cname, characteristic, results)
                else:
                    self._analyze_multiple_groups_time(mean_df, sigma_df, group_stats, gname, cname, characteristic, results)
                
                self._create_boxplot_single(mean_df if not mean_df.empty else subdf, gname, cname, results)

        self.progress_bar.setVisible(False)
        self.analysis_results = results
        self._display_results(results)

    def _analyze_two_groups(self, group_stats, gname, cname, characteristic, results):
        row1 = group_stats.iloc[0]
        row2 = group_stats.iloc[1]

        group1 = row1["matching_group"]
        group2 = row2["matching_group"]
        mean1, std1, n1 = row1["mean"], row1["std"], row1["count"]
        mean2, std2, n2 = row2["mean"], row2["std"], row2["count"]

        min_sigma = tool_matching_sigma_denominator(
            min(std1, std2), cname, characteristic,
        )

        if n1 < 5 or n2 < 5:
            results.append([gname, cname, group1, 'group_all', 'Insufficient Data', 'Insufficient Data', self.get_k_value(n1), mean1, std1, mean2, min_sigma, n1, characteristic])
            results.append([gname, cname, group2, 'group_all', 'Insufficient Data', 'Insufficient Data', self.get_k_value(n2), mean2, std2, mean1, min_sigma, n2, characteristic])
            return

        k1, k2 = self.get_k_value(n1), self.get_k_value(n2)

        if min_sigma > 0:
            mean_index_1 = self.calculate_mean_index(mean1, mean2, min_sigma, characteristic)
            sigma_index_1 = std1 / min_sigma
        else:
            mean_index_1 = self.calculate_mean_index(mean1, mean2, min_sigma, characteristic)
            sigma_index_1 = 0.0 if std1 == 0 else float('inf')

        results.append([gname, cname, group1, 'group_all', 
            'Insufficient Data' if k1=="No Comparison" else mean_index_1,
            'Insufficient Data' if k1=="No Comparison" else sigma_index_1,
            k1, mean1, std1, mean2, min_sigma, n1, characteristic])

        if min_sigma > 0:
            mean_index_2 = self.calculate_mean_index(mean2, mean1, min_sigma, characteristic)
            sigma_index_2 = std2 / min_sigma
        else:
            mean_index_2 = self.calculate_mean_index(mean2, mean1, min_sigma, characteristic)
            sigma_index_2 = 0.0 if std2 == 0 else float('inf')

        results.append([gname, cname, group2, 'group_all', 
            'Insufficient Data' if k2=="No Comparison" else mean_index_2,
            'Insufficient Data' if k2=="No Comparison" else sigma_index_2,
            k2, mean2, std2, mean1, min_sigma, n2, characteristic])

    def _analyze_multiple_groups(self, subdf, group_stats, gname, cname, characteristic, results):
        valid_stats = group_stats[group_stats['count'] >= 5]
        
        if valid_stats.shape[0] == 2:
            self._analyze_two_groups(valid_stats, gname, cname, characteristic, results)
            for i, row in group_stats[group_stats['count'] < 5].iterrows():
                results.append([gname, cname, row["matching_group"], "group_all", 'Insufficient Data', 'Insufficient Data', self.get_k_value(row["count"]), row["mean"], row["std"], '-', '-', row["count"], characteristic])
            return
        
        if valid_stats.shape[0] <= 1:
            for i, row in group_stats.iterrows():
                results.append([gname, cname, row["matching_group"], "group_all", 'Insufficient Data', 'Insufficient Data', self.get_k_value(row["count"]), row["mean"], row["std"], '-', '-', row["count"], characteristic])
            return

        mean_median = valid_stats['mean'].median() if not valid_stats.empty else 0
        median_sigma = valid_stats['std'].median() if not valid_stats.empty else 0
        median_sigma = tool_matching_sigma_denominator(
            median_sigma, cname, characteristic,
        )

        for i, row in group_stats.iterrows():
            group, mean, std, n = row["matching_group"], row["mean"], row["std"], row["count"]
            if n < 5:
                results.append([gname, cname, group, "group_all", 'Insufficient Data', 'Insufficient Data', self.get_k_value(n), mean, std, mean_median, median_sigma, n, characteristic])
                continue

            if median_sigma > 0:
                mean_index = self.calculate_mean_index(mean, mean_median, median_sigma, characteristic)
                sigma_index = std / median_sigma
            else:
                mean_index = self.calculate_mean_index(mean, mean_median, median_sigma, characteristic)
                sigma_index = 0.0 if std == 0 else float('inf')

            K = self.get_k_value(n)
            results.append([gname, cname, group, "group_all", 
                'Insufficient Data' if K=="No Comparison" else mean_index,
                'Insufficient Data' if K=="No Comparison" else sigma_index,
                K, mean, std, mean_median, median_sigma, n, characteristic])

    def _analyze_multiple_groups_time(self, mean_df, sigma_df, group_stats, gname, cname, characteristic, results):
        valid_mean_df = mean_df.groupby("matching_group").filter(lambda x: len(x) >= 5)
        sigma_by_group = sigma_df.groupby("matching_group")["point_val"].std()
        valid_groups = group_stats[group_stats['count'] >= 5]['matching_group']
        valid_sigma = sigma_by_group[valid_groups] if not valid_groups.empty else pd.Series(dtype=float)
        
        if len(valid_groups) == 2:
            valid_stats = group_stats[group_stats['count'] >= 5]
            self._analyze_two_groups(valid_stats, gname, cname, characteristic, results)
            for i, row in group_stats[group_stats['count'] < 5].iterrows():
                results.append([gname, cname, row["matching_group"], "group_all", 'Insufficient Data', 'Insufficient Data', self.get_k_value(row["count"]), row["mean"], row["std"], '-', '-', row["count"], characteristic])
            return
        
        if len(valid_groups) <= 1:
            for i, row in group_stats.iterrows():
                results.append([gname, cname, row["matching_group"], "group_all", 'Insufficient Data', 'Insufficient Data', self.get_k_value(row["count"]), row["mean"], row["std"], '-', '-', row["count"], characteristic])
            return
            
        mean_median = valid_mean_df["point_val"].median() if not valid_mean_df.empty else 0
        median_sigma = valid_sigma.median() if not valid_sigma.empty else 0
        median_sigma = tool_matching_sigma_denominator(
            median_sigma, cname, characteristic,
        )
        
        for i, row in group_stats.iterrows():
            group, mean, std, n = row["matching_group"], row["mean"], row["std"], row["count"]
            if n < 5:
                results.append([gname, cname, group, "group_all", 'Insufficient Data', 'Insufficient Data', self.get_k_value(n), mean, std, mean_median, median_sigma, n, characteristic])
                continue
                
            if median_sigma > 0:
                mean_index = self.calculate_mean_index(mean, mean_median, median_sigma, characteristic)
                sigma_index = std / median_sigma
            else:
                mean_index = self.calculate_mean_index(mean, mean_median, median_sigma, characteristic)
                sigma_index = 0.0 if std == 0 else float('inf')
                    
            K = self.get_k_value(n)
            results.append([gname, cname, group, "group_all", 
                'Insufficient Data' if K=="No Comparison" else mean_index,
                'Insufficient Data' if K=="No Comparison" else sigma_index,
                K, mean, std, mean_median, median_sigma, n, characteristic])

    def _create_boxplot_single(self, subdf, gname, cname, results, focus_group=None,
                               abnormal_type="", fast_export=False):
        try:
            import matplotlib.pyplot as plt
            import numpy as np
        except ImportError:
            return

        subdf = normalize_matching_groups(subdf)
        subdf = filter_plot_eligible_tools(subdf)
        if focus_group is None:
            if not hasattr(self, "chart_plot_data"):
                self.chart_plot_data = {}
            self.chart_plot_data[(gname, cname)] = subdf.copy()
        unique_groups = sorted(subdf["matching_group"].unique(), key=lambda x: str(x))

        if subdf.empty or not any(len(grp["point_val"]) > 0 for _, grp in subdf.groupby("matching_group")):
            if focus_group is None:
                self.chart_figures[(gname, cname)] = {'scatter': None, 'box': None}
            return {'scatter': None, 'box': None}

        box_data = [subdf[subdf["matching_group"] == mg]["point_val"].values for mg in unique_groups]
        group_stats = subdf.groupby("matching_group")["point_val"].agg(['mean', 'std', 'count'])
        alarm_groups = {
            str(row[2])
            for row in results
            if len(row) >= 13 and str(row[0]) == str(gname) and str(row[1]) == str(cname)
            and matching_alarm_result(row[4], row[5], row[6], row[8], row[10], self.tool_matching_settings)[0]
        }
        reference_group = None
        other_groups = []
        if focus_group is not None:
            eligible_groups = {str(mg) for mg in unique_groups}
            chart_records = [
                {"group": row[2], "mean_index": row[4], "sigma_index": row[5],
                 "K": row[6], "sigma": row[8], "sigma_median": row[10], "count": row[11]}
                for row in results
                if len(row) >= 13 and str(row[0]) == str(gname) and str(row[1]) == str(cname)
                and str(row[2]) in eligible_groups
            ]
            selected, reference_group = select_matching_detail_tools(
                chart_records, focus_group, abnormal_type, self.tool_matching_settings,
            )
            other_groups = [mg for mg in unique_groups if str(mg) not in set(selected)]
            unique_groups = selected
        labels = [str(mg) for mg in unique_groups]
        display_labels = (["Others"] if other_groups else []) + labels
        styles = build_by_tool_plot_styles(labels)
        focus_is_alarm = bool(str(abnormal_type or "").strip())
        focus_color = "#DC2626" if focus_is_alarm else "#16A34A"
        focus_fill = "#FEE2E2" if focus_is_alarm else "#DCFCE7"
        focus_legend = "Alarm" if focus_is_alarm else "Selected"
        if reference_group in styles:
            styles[reference_group] = {**styles[reference_group], "color": "#2563EB"}
        if str(focus_group) in styles:
            styles[str(focus_group)] = {**styles[str(focus_group)], "color": focus_color}
        axis_layout = matching_axis_layout(len(display_labels))
        figure_size = (axis_layout["figure_width"], 4.8)

        # 1. SPC 風格圖表
        scatter_fig, scatter_ax = plt.subplots(figsize=figure_size)
        x_position = 0
        group_positions = []
        group_ranges = {}
        if other_groups:
            others_cap = others_display_point_cap(subdf, unique_groups, "matching_group")
            sampled_other_data = {
                mg: evenly_sample_plot_rows(
                    subdf[subdf["matching_group"] == mg], others_cap,
                )
                for mg in other_groups
            }
            other_width = max(len(group_data) for group_data in sampled_other_data.values())
            other_x_values = []
            other_y_values = []
            for mg in other_groups:
                group_data = sampled_other_data[mg].sort_values("point_time")
                x_vals = np.arange(x_position, x_position + len(group_data))
                other_x_values.append(x_vals)
                other_y_values.append(group_data["point_val"].values)
            # All Others share one style and one compact x-band. Combining
            # them preserves the picture but avoids one render layer per Tool.
            if other_x_values:
                scatter_ax.scatter(
                    np.concatenate(other_x_values), np.concatenate(other_y_values),
                    color="#9CA3AF", marker='o', alpha=0.18, s=24, zorder=1,
                )
            group_positions.append(x_position + other_width / 2 - 0.5)
            scatter_ax.axvline(x=x_position + other_width - 0.5, color='gray', alpha=0.3, zorder=1)
            x_position += other_width
        for i, mg in enumerate(unique_groups):
            group_data = subdf[subdf["matching_group"] == mg].sort_values("point_time")
            if not group_data.empty:
                range_start = x_position - 0.5
                x_vals = np.arange(x_position, x_position + len(group_data))
                y_vals = group_data["point_val"].values
                style = styles[str(mg)]
                is_featured = str(mg) in alarm_groups or str(mg) == str(focus_group)
                alpha = 0.95 if is_featured else 0.45
                scatter_ax.scatter(
                    x_vals, y_vals, color=style["color"], marker=style["marker"],
                    alpha=alpha, s=42, label=f'{mg}', zorder=3,
                )
                scatter_ax.plot(
                    x_vals, y_vals, color=style["color"],
                    alpha=0.8 if is_featured else 0.3, linewidth=1, zorder=2,
                )
                group_positions.append(x_position + len(group_data) / 2 - 0.5)
                group_ranges[str(mg)] = (range_start, x_position + len(group_data) - 0.5)
                if i < len(unique_groups) - 1:
                    scatter_ax.axvline(x=x_position + len(group_data) - 0.5, color='gray', linestyle='-', alpha=0.3, zorder=1)
                x_position += len(group_data)

        # Detail view: make the compared roles obvious without consuming chart
        # width with a long per-Tool legend.
        if focus_group is not None:
            if str(reference_group) in group_ranges:
                scatter_ax.axvspan(*group_ranges[str(reference_group)], color="#DBEAFE", alpha=0.75, zorder=0)
            if str(focus_group) in group_ranges:
                scatter_ax.axvspan(*group_ranges[str(focus_group)], color=focus_fill, alpha=0.78, zorder=0)

        detail_note = ""
        if focus_group is not None:
            detail_note = (
                f"\n{len(unique_groups)} shown (volume + reference + alarm)"
                f"  |  {len(other_groups)} in Others"
            )
        scatter_ax.set_title(f"SPC Chart: {gname} - {cname}{detail_note}", fontsize=10)
        scatter_ax.set_ylabel("Point Value")
        scatter_ax.grid(True, linestyle='--', alpha=0.3, zorder=0)

        if unique_groups:
            scatter_ax.set_xticks(group_positions)
            scatter_ax.set_xticklabels(
                display_labels,
                rotation=axis_layout["rotation"],
                ha='right',
                fontsize=axis_layout["fontsize"],
            )
            scatter_ax.tick_params(axis='x', which='minor', bottom=True, top=False)

        handles, legend_names = scatter_ax.get_legend_handles_labels()
        if other_groups:
            from matplotlib.lines import Line2D
            handles.insert(0, Line2D([0], [0], marker='o', linestyle='None', color='#9CA3AF'))
            legend_names.insert(0, 'Others')
        if focus_group is not None:
            from matplotlib.patches import Patch
            status_handles = [
                Patch(facecolor=focus_fill, edgecolor=focus_color, label=f"{focus_legend}: {focus_group}"),
            ]
            if reference_group is not None:
                status_handles.append(Patch(
                    facecolor="#DBEAFE", edgecolor="#2563EB",
                    label=f"Median reference: {reference_group}",
                ))
            if other_groups:
                status_handles.append(Patch(facecolor="#E5E7EB", edgecolor="#9CA3AF", label="Others"))
            scatter_ax.legend(handles=status_handles, loc="upper left", fontsize=8, framealpha=0.95)
        else:
            scatter_ax.legend(
                handles, legend_names,
                loc='upper left', bbox_to_anchor=(1.01, 1),
                fontsize=7 if len(unique_groups) > 10 else 'small',
                ncol=axis_layout["legend_columns"],
            )
        if fast_export:
            scatter_fig.subplots_adjust(left=0.10, right=0.98, bottom=0.22, top=0.84)
        else:
            scatter_fig.tight_layout()

        # 2. 盒鬚圖
        box_fig, box_ax = plt.subplots(figsize=figure_size)
        if other_groups:
            others_data = subdf[subdf["matching_group"].isin(other_groups)]["point_val"].values
            box_data = [others_data] + [subdf[subdf["matching_group"] == mg]["point_val"].values for mg in unique_groups]
        else:
            box_data = [subdf[subdf["matching_group"] == mg]["point_val"].values for mg in unique_groups]
        if box_data:
            bp = box_ax.boxplot(box_data, tick_labels=display_labels, patch_artist=True, widths=0.6)
            plot_groups = ([None] if other_groups else []) + list(unique_groups)
            if focus_group is not None:
                for position, mg in enumerate(plot_groups, start=1):
                    if str(mg) == str(reference_group):
                        box_ax.axvspan(position - 0.5, position + 0.5, color="#DBEAFE", alpha=0.75, zorder=0)
                    if str(mg) == str(focus_group):
                        box_ax.axvspan(position - 0.5, position + 0.5, color=focus_fill, alpha=0.78, zorder=0)
            for i, (patch, mg) in enumerate(zip(bp['boxes'], plot_groups)):
                style = {"color": "#9CA3AF", "marker": "o"} if mg is None else styles[str(mg)]
                is_featured = str(mg) in alarm_groups or str(mg) == str(focus_group)
                alpha = 0.95 if is_featured else 0.45
                patch.set_facecolor(style["color"])
                patch.set_edgecolor(style["color"])
                patch.set_alpha(alpha)
                for artist_name in ('whiskers', 'caps'):
                    for artist in bp[artist_name][2 * i:2 * i + 2]:
                        artist.set_color(style["color"])
                        artist.set_alpha(alpha)
                bp['medians'][i].set_color(style["color"])
                bp['medians'][i].set_alpha(alpha)
                if i < len(bp['fliers']):
                    bp['fliers'][i].set_marker(style["marker"])
                    bp['fliers'][i].set_markeredgecolor(style["color"])
                    bp['fliers'][i].set_alpha(alpha)
            legend_labels = ([f"Others: n={len(box_data[0])}"] if other_groups else []) + [
                f"{label}: μ={format_matching_value(group_stats.loc[mg, 'mean'])}, "
                f"σ={format_matching_value(group_stats.loc[mg, 'std'])}, n={int(group_stats.loc[mg, 'count'])}"
                for label, mg in zip(labels, unique_groups)
            ]
            if focus_group is not None:
                from matplotlib.patches import Patch
                status_handles = [
                    Patch(facecolor=focus_fill, edgecolor=focus_color, label=f"{focus_legend}: {focus_group}"),
                ]
                if reference_group is not None:
                    status_handles.append(Patch(
                        facecolor="#DBEAFE", edgecolor="#2563EB",
                        label=f"Median reference: {reference_group}",
                    ))
                if other_groups:
                    status_handles.append(Patch(facecolor="#E5E7EB", edgecolor="#9CA3AF", label="Others"))
                box_ax.legend(handles=status_handles, loc="upper left", fontsize=8, framealpha=0.95)
            else:
                box_ax.legend(
                    [bp["boxes"][i] for i in range(len(display_labels))], legend_labels,
                    loc='upper left', bbox_to_anchor=(1.01, 1),
                    fontsize=6.5 if len(unique_groups) > 10 else 'small',
                    ncol=axis_layout["legend_columns"],
                )

        box_ax.set_title(f"Boxplot: {gname} - {cname}{detail_note}", fontsize=10)
        box_ax.set_ylabel("Point Value")
        box_ax.grid(True, linestyle='--', alpha=0.6)
        box_ax.set_xticklabels(
            display_labels,
            rotation=axis_layout["rotation"],
            ha='right',
            fontsize=axis_layout["fontsize"],
        )
        if fast_export:
            box_fig.subplots_adjust(left=0.10, right=0.98, bottom=0.22, top=0.84)
        else:
            box_fig.tight_layout()

        figures = {'scatter': scatter_fig, 'box': box_fig}
        if focus_group is None:
            self.chart_figures[(gname, cname)] = figures
        plt.close(scatter_fig)
        plt.close(box_fig)
        return figures

    def _display_results(self, results):
            self.report_data = {}
            all_table_rows = []
            abnormal_ui_rows = []

            for row in results:
                gname, cname = row[0], row[1]
                key = f"{gname}_{cname}"
                
                if key not in self.report_data:
                    self.report_data[key] = {"GroupName": gname, "ChartName": cname, "groups": {}}
                
                group1, group2 = row[2], row[3]
                mean_index, sigma_index = row[4], row[5]
                k_value, mean, sigma, mean_median, sigma_median, n, characteristic = row[6:13] if len(row) >= 13 else [""] * 6 + [row[6] if len(row) > 6 else ""]
                
                stats_dict = {
                    "mean_matching_index": mean_index, "sigma_matching_index": sigma_index, "K": k_value,
                    "mean": mean, "sigma": sigma, "mean_median": mean_median, "sigma_median": sigma_median,
                    "samplesize": n, "characteristic": characteristic
                }
                if group2 == "group_all":
                    self.report_data[key]["groups"][group1] = stats_dict
                else:
                    if group1 not in self.report_data[key]["groups"]: self.report_data[key]["groups"][group1] = {}
                    self.report_data[key]["groups"][group1][group2] = stats_dict

            for key, data in self.report_data.items():
                gname, cname = data["GroupName"], data["ChartName"]
                for group_id, stats in data["groups"].items():
                    m_idx, s_idx, k_val = stats.get("mean_matching_index", ""), stats.get("sigma_matching_index", ""), stats.get("K", "")
                    
                    is_abnormal = False
                    abnormal_type = ""
                    is_data_insufficient = m_idx == 'Insufficient Data' or s_idx == 'Insufficient Data' or k_val == 'No Comparison'
                    
                    if not is_data_insufficient:
                        try:
                            mean_threshold = self.tool_matching_settings.get('mean_index_threshold', 1.0) if self.tool_matching_settings.get('mean_index_enabled', False) else 1.0
                            sigma_threshold = self.tool_matching_settings.get('sigma_index_threshold', 2.0) if self.tool_matching_settings.get('sigma_index_enabled', False) else (float(k_val) if k_val not in [None, '', 'No Comparison'] else 2.0)
                            mean_abn = float(m_idx) >= mean_threshold
                            zero_sigma_match = (
                                float(stats.get("sigma", np.nan)) == 0.0
                                and float(stats.get("sigma_median", np.nan)) == 0.0
                            )
                            sigma_abn = False if zero_sigma_match else float(s_idx) >= sigma_threshold
                            if mean_abn or sigma_abn:
                                is_abnormal = True
                                if mean_abn and sigma_abn: abnormal_type = "Mean, Sigma"
                                elif mean_abn: abnormal_type = "Mean"
                                elif sigma_abn: abnormal_type = "Sigma"
                        except (ValueError, TypeError):
                            pass
                    
                    n_val = stats.get("samplesize", "")
                    try: n_val = int(float(n_val)) if n_val not in ['', None] else n_val
                    except: pass
                    
                    row_data = [
                        gname, cname, group_id, m_idx, s_idx, k_val,
                        stats.get("mean", ""), stats.get("sigma", ""), stats.get("mean_median", ""), 
                        stats.get("sigma_median", ""), n_val, stats.get("characteristic", "")
                    ]
                    
                    all_table_rows.append([is_abnormal, abnormal_type] + row_data)
                    
                    if is_abnormal:
                        abnormal_ui_rows.append({"key": (gname, cname), "group_id": group_id, "data": [abnormal_type] + row_data})

            self.result_table.setRowCount(len(abnormal_ui_rows))
            for i, item_info in enumerate(abnormal_ui_rows):
                view_button = QtWidgets.QPushButton()
                try: view_button.setIcon(self.style().standardIcon(QtWidgets.QStyle.StandardPixmap.SP_FileDialogContentsView))
                except: view_button.setIcon(self.style().standardIcon(QtWidgets.QStyle.StandardPixmap.SP_DesktopIcon))
                view_button.setToolTip(tr("view_details", "View Details"))
                view_button.setFixedSize(36, 36)
                view_button.setIconSize(QtCore.QSize(22, 22))
                view_button.setStyleSheet("QPushButton { border: none; background: transparent; } QPushButton:hover { background: #e0e7ef; }")
                
                cell_widget = QtWidgets.QWidget()
                layout = QtWidgets.QHBoxLayout(cell_widget)
                layout.setContentsMargins(0, 0, 0, 0)
                layout.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
                layout.addWidget(view_button)
                view_button.clicked.connect(lambda checked, key=item_info["key"], gid=item_info["group_id"]: self._show_details_dialog(key, gid))
                self.result_table.setCellWidget(i, 0, cell_widget)

                for j, val in enumerate(item_info["data"]):
                    raw_val = val
                    if j in [4, 5, 6]:
                        val = format_matching_value(val, index_value=True)
                    elif j in [7, 8, 9, 10]:
                        val = format_matching_value(val)
                    item = QtWidgets.QTableWidgetItem(str(val))
                    if j in [4, 5, 6, 7, 8, 9, 10]:
                        item.setToolTip(matching_value_tooltip(raw_val))
                    item.setTextAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
                    
                    is_abn = False
                    try:
                        zero_sigma_match = (
                            float(item_info["data"][8]) == 0.0
                            and float(item_info["data"][10]) == 0.0
                        )
                        if (j == 4 and float(item_info["data"][4]) >= 1) or (
                            j == 5 and not zero_sigma_match
                            and float(item_info["data"][5]) >= float(item_info["data"][6])
                        ):
                            is_abn = True
                    except: pass
                    if is_abn: item.setForeground(QtGui.QColor("#D32F2F"))
                    self.result_table.setItem(i, j + 1, item)

            self.result_table.resizeColumnsToContents()
            self.result_table.horizontalHeader().setStretchLastSection(True)
            self.filter_result_table()

            self.current_export_data = all_table_rows
            if all_table_rows:
                self.export_btn.setEnabled(True)
                self.export_ppt_btn.setEnabled(bool(abnormal_ui_rows))
                if len(abnormal_ui_rows) > 0:
                    self.status_label.setText(f"Analysis completed. Found {len(abnormal_ui_rows)} items requiring attention. Click Export to save results.")
                else:
                    self.status_label.setText(f"Analysis completed. All matching groups are Normal. Click Export to save results.")
            else:
                self.export_ppt_btn.setEnabled(False)
                self.status_label.setText("Analysis completed, but no data available.")

    def export_data(self):
        if not self.current_export_data:
            QtWidgets.QMessageBox.warning(self, tr('export_failed'), "No analysis data to export. Please run analysis first.")
            return

        self._pending_excel_data = [
            row for row in self.current_export_data
            if not self.tool_matching_settings.get("excel_abnormal_only", True) or bool(row[0])
        ]
        if not self._pending_excel_data:
            QtWidgets.QMessageBox.information(self, tr('export_to_excel'), tr('tm_excel_no_alarms'))
            return
        total = len(self._pending_excel_data)

        self.export_dialog = QtWidgets.QProgressDialog(tr('exporting_charts'), tr('cancel'), 0, total, self)
        self.export_dialog.setWindowTitle(tr('export_progress'))
        self.export_dialog.setWindowModality(QtCore.Qt.WindowModality.WindowModal)
        self.export_dialog.setMinimumWidth(420)
        self.export_dialog.setAutoReset(False)
        self.export_dialog.setAutoClose(False)
        self.export_dialog.setMinimumDuration(0)
        self.export_dialog.setValue(0)
        self.export_dialog.show()
        QtWidgets.QApplication.processEvents()

        QtCore.QTimer.singleShot(100, self._process_export)

    def export_alarm_ppt(self):
        mean_threshold = (
            self.tool_matching_settings.get("mean_index_threshold", 1.0)
            if self.tool_matching_settings.get("mean_index_enabled", False)
            else 1.0
        )
        sections = build_alarm_ppt_sections(self.current_export_data, mean_threshold=mean_threshold)
        alarm_count = sum(len(section["records"]) for section in sections)
        if not alarm_count:
            QtWidgets.QMessageBox.information(self, "No Alarms", "No Tool Matching alarms are available for PowerPoint export.")
            return

        self.ppt_export_dialog = QtWidgets.QProgressDialog(
            "Preparing alarm report...", tr('cancel'), 0, alarm_count, self,
        )
        self.ppt_export_dialog.setWindowTitle("Export Alarm PowerPoint")
        self.ppt_export_dialog.setWindowModality(QtCore.Qt.WindowModality.WindowModal)
        self.ppt_export_dialog.setMinimumWidth(460)
        self.ppt_export_dialog.setAutoReset(False)
        self.ppt_export_dialog.setAutoClose(False)
        self.ppt_export_dialog.setMinimumDuration(0)
        self.ppt_export_dialog.show()
        QtWidgets.QApplication.processEvents()

        try:
            output_path = self._export_alarm_ppt(
                sections,
                progress_callback=lambda current, label: self._update_ppt_progress(current, label),
            )
        except ImportError as exc:
            import sys
            self.ppt_export_dialog.close()
            QtWidgets.QMessageBox.critical(
                self, "Missing Package",
                "PowerPoint export could not import a required module.\n\n"
                f"Actual error: {exc}\n"
                f"Python: {sys.executable}\n\n"
                f"Install into this exact interpreter with:\n{sys.executable} -m pip install python-pptx",
            )
            return
        except Exception as exc:
            self.ppt_export_dialog.close()
            QtWidgets.QMessageBox.critical(self, "PowerPoint Export Failed", str(exc))
            return

        was_cancelled = self.ppt_export_dialog.wasCanceled()
        self.ppt_export_dialog.close()
        if was_cancelled or not output_path:
            QtWidgets.QMessageBox.information(self, "Export Cancelled", "PowerPoint export was cancelled.")
            return
        QtWidgets.QMessageBox.information(self, "Export Successful", f"Alarm report saved to:\n{output_path}")
        self.status_label.setText(f"PowerPoint exported: {os.path.basename(output_path)}")

    def _update_ppt_progress(self, current, label):
        if self.ppt_export_dialog.wasCanceled():
            return False
        self.ppt_export_dialog.setValue(current)
        self.ppt_export_dialog.setLabelText(label)
        QtWidgets.QApplication.processEvents()
        return not self.ppt_export_dialog.wasCanceled()

    def _export_alarm_ppt(self, sections, progress_callback=None):
        import shutil
        import tempfile
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
        from pptx.util import Inches, Pt

        presentation = Presentation()
        presentation.slide_width = Inches(13.333)
        presentation.slide_height = Inches(7.5)
        blank_layout = presentation.slide_layouts[6]

        sidebar_navy = RGBColor(20, 40, 61)
        sidebar_active = RGBColor(48, 69, 91)
        content_navy = RGBColor(35, 54, 76)
        alert_red = RGBColor(183, 73, 73)
        accent_red = RGBColor(191, 80, 80)
        background_gray = RGBColor(247, 249, 252)
        line_gray = RGBColor(213, 220, 229)
        muted = RGBColor(106, 124, 143)
        sidebar_muted = RGBColor(129, 152, 175)
        white = RGBColor(255, 255, 255)
        sidebar_width = 2.25
        content_left = 2.72
        content_width = 9.9

        ordered_records = [record for section in sections for record in section["records"]]
        alarm_count = len({
            (str(record["GroupName"]), str(record["ChartName"]), str(record["matching_group"]))
            for record in ordered_records
        })
        affected_chart_count = len({
            (str(record["GroupName"]), str(record["ChartName"]))
            for record in ordered_records
        })
        report_slide_count = 1 + len(sections) + len(ordered_records)
        grade_summary = build_alarm_ppt_grade_summary(sections)

        def add_rect(slide, left, top, width, height, fill, border=None):
            shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height),
            )
            shape.fill.solid()
            shape.fill.fore_color.rgb = fill
            shape.line.color.rgb = border or fill
            return shape

        def add_text(slide, text_value, left, top, width, height, font_size=12, bold=False,
                     color=content_navy, align=PP_ALIGN.LEFT, fill=None, border=None,
                     margin=0.06, valign=MSO_ANCHOR.MIDDLE):
            if fill is None and border is None:
                shape = slide.shapes.add_textbox(
                    Inches(left), Inches(top), Inches(width), Inches(height),
                )
            else:
                shape = add_rect(slide, left, top, width, height, fill or white, border)
            frame = shape.text_frame
            frame.clear()
            frame.margin_left = frame.margin_right = Inches(margin)
            frame.margin_top = frame.margin_bottom = Inches(0.02)
            frame.vertical_anchor = valign
            paragraph = frame.paragraphs[0]
            paragraph.text = str(text_value)
            paragraph.alignment = align
            run = paragraph.runs[0]
            run.font.name = "Segoe UI"
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.color.rgb = color
            return shape

        def active_key(category):
            return {
                "Mean & Sigma Mismatching": "mean_sigma",
                "Only Mean Mismatching": "mean",
                "Only Sigma Mismatching": "sigma",
            }.get(category, "overview")

        def add_sidebar_item(slide, key, label, top, active):
            if key == active:
                add_rect(slide, 0.12, top, 2.02, 0.52, sidebar_active)
                add_rect(slide, 0.12, top, 0.06, 0.52, accent_red)
                color, bold = white, True
            else:
                color, bold = RGBColor(193, 205, 217), False
            add_text(slide, label, 0.34, top + 0.06, 1.72, 0.4, 10.5, bold, color)

        def add_chrome(slide, active="overview", eyebrow="TOOL MATCHING / PERFORMANCE REVIEW"):
            background = slide.background.fill
            background.solid()
            background.fore_color.rgb = background_gray
            add_rect(slide, 0, 0, sidebar_width, 7.5, sidebar_navy)
            add_text(slide, "TOOL MATCHING", 0.25, 0.28, 1.82, 0.3, 12, True, white)
            add_text(slide, "PERFORMANCE REVIEW", 0.25, 0.58, 1.82, 0.24, 7, False, sidebar_muted)
            add_rect(slide, 0.25, 0.94, 1.75, 0.015, RGBColor(64, 83, 104))
            add_text(slide, "OVERVIEW", 0.25, 1.22, 1.7, 0.24, 7, False, sidebar_muted)
            add_sidebar_item(slide, "overview", "Summary", 1.5, active)
            add_text(slide, "ALARM TYPE", 0.25, 2.28, 1.7, 0.24, 7, False, sidebar_muted)
            add_sidebar_item(slide, "mean_sigma", "Mean + Sigma", 2.56, active)
            add_sidebar_item(slide, "mean", "Only Mean", 3.14, active)
            add_sidebar_item(slide, "sigma", "Only Sigma", 3.72, active)
            add_text(slide, "QUALITY ENGINEERING", 0.25, 7.05, 1.82, 0.2, 7, False, sidebar_muted)
            add_rect(slide, content_left, 0.62, content_width, 0.06, accent_red)
            add_text(slide, eyebrow, content_left + 0.06, 0.83, content_width - 0.12, 0.28, 8, False, muted)
            add_text(slide, "TOOL MATCHING REVIEW", 10.65, 7.05, 2.0, 0.2, 8, False, sidebar_muted, PP_ALIGN.RIGHT)

        def add_placeholder(slide, title, left, top, width, height):
            shape = add_rect(slide, left, top, width, height, white, RGBColor(160, 170, 181))
            shape.line.dash_style = 2
            add_text(slide, title, left + 0.12, top + 0.08, width - 0.24, 0.25, 9, True, content_navy)
            return shape

        def display_band(label):
            text = str(label)
            if "Mean Index >= 5" in text:
                return ">= 5 sigma"
            if "3 sigma <=" in text:
                return "3 - 5 sigma"
            if "2 sigma <=" in text:
                return "2 - 3 sigma"
            if "Mean Index < 2" in text:
                return "1 - 2 sigma"
            return "ALARM"

        def add_grade_card(slide, grade, left, top, width=3.15):
            add_rect(slide, left, top, width, 1.3, white, line_gray)
            add_rect(slide, left, top, 0.06, 1.3, alert_red if grade["tool_count"] else line_gray)
            add_text(slide, grade["label"], left + 0.14, top + 0.05, width - 0.24, 0.24, 7.5, True, content_navy)
            add_text(slide, f"TOTAL: {grade['tool_count']} TOOLS / {grade['chart_count']} CHARTS",
                     left + 0.14, top + 0.3, width - 0.24, 0.22, 8, True, alert_red)
            add_text(slide, "ALARM TYPE", left + 0.14, top + 0.55, 1.42, 0.18, 6.5, True, muted)
            add_text(slide, "TOOLS", left + 1.72, top + 0.55, 0.6, 0.18, 6.5, True, muted, PP_ALIGN.RIGHT)
            add_text(slide, "CHARTS", left + 2.36, top + 0.55, 0.64, 0.18, 6.5, True, muted, PP_ALIGN.RIGHT)
            for index, counts in enumerate(grade["type_counts"]):
                row_top = top + 0.75 + index * 0.17
                add_text(slide, counts["label"], left + 0.14, row_top, 1.5, 0.18, 7, True, content_navy)
                add_text(slide, counts["tool_count"], left + 1.72, row_top, 0.6, 0.18, 7, True, content_navy, PP_ALIGN.RIGHT)
                add_text(slide, counts["chart_count"], left + 2.36, row_top, 0.64, 0.18, 7, True, content_navy, PP_ALIGN.RIGHT)

        def add_overview_slide():
            slide = presentation.slides.add_slide(blank_layout)
            add_chrome(slide, "overview", "TOOL MATCHING / OVERVIEW")
            add_text(slide, "Tool Matching Alarm Count Summary", content_left, 1.22, content_width, 0.55, 25, True, content_navy)
            add_text(slide, "Severity and alarm-type counts. Chart counts may overlap across alarm types.", content_left, 1.72, content_width, 0.28, 9, False, muted)

            add_rect(slide, content_left, 2.12, 4.78, 1.12, white, line_gray)
            add_text(slide, "TOTAL ALARM CASES", content_left + 0.2, 2.25, 2.8, 0.24, 8, True, muted)
            add_text(slide, alarm_count, content_left + 0.2, 2.48, 2.3, 0.58, 32, True, alert_red)
            add_rect(slide, 7.84, 2.12, 4.78, 1.12, white, line_gray)
            add_text(slide, "AFFECTED CHARTS", 8.04, 2.25, 2.8, 0.24, 8, True, muted)
            add_text(slide, affected_chart_count, 8.04, 2.48, 2.3, 0.58, 32, True, content_navy)

            add_text(slide, "SEVERITY DISTRIBUTION", content_left, 3.5, 3.0, 0.25, 8, True, muted)
            for index, grade in enumerate(grade_summary):
                add_grade_card(slide, grade, content_left + (index % 3) * 3.37, 3.82 + (index // 3) * 1.46)
            add_text(slide, f"TOTAL REPORT SLIDES: {report_slide_count}", content_left, 6.72, content_width, 0.24, 8, True, muted, PP_ALIGN.RIGHT)

        def add_section_slide(section):
            slide = presentation.slides.add_slide(blank_layout)
            active = active_key(section["category"])
            add_chrome(slide, active, f"TOOL MATCHING / {section['category'].upper()}")
            is_sigma = section["category"] == "Only Sigma Mismatching"
            add_text(slide, "Sigma Index" if is_sigma else "Mean Index", content_left, 1.42, 5.5, 0.58, 29, True, content_navy)
            add_text(slide, display_band(section["band"]), content_left - 0.14, 2.05, content_width, 1.35, 54, True, alert_red)
            add_text(slide, section["band"], content_left, 3.34, content_width, 0.3, 9, False, muted)
            add_rect(slide, content_left, 3.9, content_width, 0.018, line_gray)
            tool_count = len({
                (str(record["GroupName"]), str(record["ChartName"]), str(record["matching_group"]))
                for record in section["records"]
            })
            chart_count = len({
                (str(record["GroupName"]), str(record["ChartName"]))
                for record in section["records"]
            })
            add_text(slide, "Worse Tools", content_left, 4.3, 2.8, 0.3, 11, False, muted)
            add_text(slide, tool_count, content_left, 4.65, 2.8, 0.55, 27, True, content_navy)
            add_rect(slide, 6.38, 4.18, 0.018, 1.05, line_gray)
            add_text(slide, "Affected Charts", 6.82, 4.3, 2.8, 0.3, 11, False, muted)
            add_text(slide, chart_count, 6.82, 4.65, 2.8, 0.55, 27, True, content_navy)

        def add_metric(slide, label, value, left, width, alarm=False):
            add_text(slide, label.upper(), left, 1.72, width, 0.22, 6.5, True, muted, PP_ALIGN.CENTER, background_gray, line_gray)
            add_text(
                slide, format_matching_value(value, index_value="Index" in label, detailed=True),
                left, 1.94, width, 0.38, 10.5, True,
                alert_red if alarm else content_navy, PP_ALIGN.CENTER, white, line_gray,
            )

        def add_detail_slide(section, record, exported, temp_dir):
            slide = presentation.slides.add_slide(blank_layout)
            add_chrome(slide, active_key(section["category"]), f"TOOL MATCHING / {section['category'].upper()}")
            alarm_label = {
                "Mean, Sigma": "MEAN + SIGMA MISMATCH",
                "Mean": "MEAN MISMATCH", "Sigma": "SIGMA MISMATCH",
            }.get(str(record["AbnormalType"]), "TOOL MATCHING ALARM")
            add_text(slide, f"ALARM TOOL: {record['matching_group']}", content_left, 1.15, 2.3, 0.34, 9, True, white, PP_ALIGN.CENTER, alert_red, alert_red)
            add_text(slide, f"{record['matching_group']}  |  {alarm_label}", 5.2, 1.12, 7.42, 0.4, 17, True, content_navy, PP_ALIGN.RIGHT)
            context = (
                f"Group: {record['GroupName']}   |   Chart: {record['ChartName']}"
                f"   |   Severity: {section['band']}"
            )
            add_text(slide, context, content_left, 1.48, content_width, 0.22, 7.5, False, muted, PP_ALIGN.RIGHT)
            metrics = [
                ("Mean Index", record["mean_matching_index"], "Mean" in str(record["AbnormalType"])),
                ("Sigma Index", record["sigma_matching_index"], "Sigma" in str(record["AbnormalType"])),
                ("K", record["K"], False), ("Mean", record["mean"], False),
                ("Sigma", record["sigma"], False), ("Sample Size", record["samplesize"], False),
            ]
            metric_width = content_width / len(metrics)
            for index, (label, value, alarm) in enumerate(metrics):
                add_metric(slide, label, value, content_left + index * metric_width, metric_width, alarm)

            chart_key = (str(record["GroupName"]), str(record["ChartName"]))
            figures = None
            if hasattr(self, "chart_plot_data") and chart_key in self.chart_plot_data:
                figures = self._create_boxplot_single(
                    self.chart_plot_data[chart_key], chart_key[0], chart_key[1],
                    getattr(self, "analysis_results", []), str(record["matching_group"]),
                    str(record["AbnormalType"]),
                )
            chart_specs = [("scatter", "SPC Trend", 2.55), ("box", "Tool Distribution", 4.72)]
            for chart_name, fallback_title, top in chart_specs:
                figure = figures.get(chart_name) if figures else None
                if figure is None:
                    add_placeholder(slide, f"{fallback_title} - Chart unavailable", content_left, top, 4.85, 1.88)
                else:
                    image_path = os.path.join(temp_dir, f"{exported}_{chart_name}.png")
                    figure.savefig(image_path, format="png", bbox_inches="tight", dpi=120, facecolor="white")
                    slide.shapes.add_picture(image_path, Inches(content_left), Inches(top), Inches(4.85), Inches(1.88))

            add_placeholder(slide, "Root Cause", 7.82, 2.55, 4.8, 0.9)
            add_placeholder(slide, "Corrective / Preventive Action", 7.82, 3.58, 4.8, 0.98)
            fields = [("Owner", 7.82, 1.45), ("Due Date", 9.4, 1.45), ("Status", 10.98, 1.64)]
            for label, left, width in fields:
                add_placeholder(slide, label, left, 4.69, width, 0.6)
            add_placeholder(slide, "Supplier Evidence / Insert Image Here", 7.82, 5.42, 4.8, 1.2)
            add_text(slide, f"Characteristic: {record['characteristic']}", 7.82, 6.72, 4.8, 0.2, 8, False, muted, PP_ALIGN.RIGHT)

        temp_dir = tempfile.mkdtemp(prefix="tool_matching_ppt_")
        exported = 0
        try:
            add_overview_slide()
            for section in sections:
                add_section_slide(section)
                for record in section["records"]:
                    if progress_callback and not progress_callback(
                        exported, f"{record['GroupName']} / {record['ChartName']} / {record['matching_group']}",
                    ):
                        return None
                    add_detail_slide(section, record, exported, temp_dir)
                    exported += 1
            output_path = self._get_resource_path("Tool_Matching_Alarm_Report.pptx")
            presentation.save(output_path)
            if progress_callback:
                progress_callback(exported, "PowerPoint report completed")
            return output_path
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

    def _process_export(self):
        cancelled = [False]

        def on_cancel():
            cancelled[0] = True
        self.export_dialog.canceled.connect(on_cancel)

        def progress_callback(current, label_text=None):
            if cancelled[0]:
                return False
            self.export_dialog.setValue(current)
            if label_text:
                self.export_dialog.setLabelText(label_text)
            QtWidgets.QApplication.processEvents()
            return not cancelled[0]

        try:
            output_path = self._export_to_excel(self._pending_excel_data, progress_callback=progress_callback)
        except Exception as e:
            self.export_dialog.canceled.disconnect(on_cancel)
            self.export_dialog.close()
            QtWidgets.QMessageBox.critical(self, tr('export_failed'), f"{tr('export_failed_msg')}\n{e}")
            return

        # 記錄取消狀態後立即 disconnect，避免 close() 觸發 canceled 訊號污染結果
        was_cancelled = cancelled[0]
        self.export_dialog.canceled.disconnect(on_cancel)
        self.export_dialog.close()

        if was_cancelled:
            QtWidgets.QMessageBox.information(self, tr('export_cancelled'), tr('export_cancelled_msg'))
            return

        if output_path:
            QtWidgets.QMessageBox.information(self, tr('export_successful'), f"{tr('export_successful_msg')}\n{output_path}")
            self.status_label.setText(f"{tr('export_successful_msg')} {os.path.basename(output_path)}")
        else:
            QtWidgets.QMessageBox.warning(self, tr('export_failed'), tr('export_failed_msg'))

    def _show_details_dialog(self, chart_key, group_id):
        try:
            from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
        except ImportError:
            QtWidgets.QMessageBox.warning(self, "Missing Package", "Matplotlib is required to display charts.")
            return

        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle(f"Detailed Information: {chart_key[0]} - {chart_key[1]} | Group: {group_id}")
        dialog.setMinimumSize(1400, 450)

        main_layout = QtWidgets.QVBoxLayout(dialog)
        main_layout.setSpacing(10)

        try:
            stats = self.report_data[f"{chart_key[0]}_{chart_key[1]}"]["groups"][group_id]
        except KeyError:
            QtWidgets.QMessageBox.critical(self, "Error", "Cannot find detailed data for this item.")
            return

        info_group = QtWidgets.QGroupBox("Analysis Data")
        info_v_layout = QtWidgets.QVBoxLayout(info_group)

        m_idx, s_idx, k_val = stats.get("mean_matching_index", ""), stats.get("sigma_matching_index", ""), stats.get("K", "")
        abnormal_type = ""
        if m_idx != 'Insufficient Data' and s_idx != 'Insufficient Data' and k_val != 'No Comparison':
            try:
                m_th = self.tool_matching_settings.get('mean_index_threshold', 1.0) if self.tool_matching_settings.get('mean_index_enabled', False) else 1.0
                s_th = self.tool_matching_settings.get('sigma_index_threshold', 2.0) if self.tool_matching_settings.get('sigma_index_enabled', False) else float(k_val) if k_val not in [None, ''] else 2.0
                m_abn = float(m_idx) >= m_th
                zero_sigma_match = (
                    float(stats.get("sigma", np.nan)) == 0.0
                    and float(stats.get("sigma_median", np.nan)) == 0.0
                )
                s_abn = False if zero_sigma_match else float(s_idx) >= s_th
                if m_abn and s_abn: abnormal_type = "Mean, Sigma"
                elif m_abn: abnormal_type = "Mean"
                elif s_abn: abnormal_type = "Sigma"
            except: pass

        gname, cname = chart_key
        n_val = stats.get("samplesize", "")
        try: n_val = int(float(n_val)) if n_val not in ['', None] else n_val
        except: pass
        
        row_values = [
            abnormal_type, gname, cname, group_id, m_idx, s_idx, k_val,
            stats.get("mean", ""), stats.get("sigma", ""), stats.get("mean_median", ""), 
            stats.get("sigma_median", ""), n_val, stats.get("characteristic", "")
        ]

        info_table = QtWidgets.QTableWidget()
        info_table.setColumnCount(13)
        info_table.setHorizontalHeaderLabels([
            "Abnormal Type", "Group Name", "Chart Name", "Matching Group", "Mean Index", "Sigma Index",
            "K", "Mean", "Sigma", "Mean Median", "Sigma Median", "Sample Size", "Characteristic"
        ])
        info_table.setRowCount(1)
        info_table.verticalHeader().setVisible(False)
        info_table.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)

        for j, value in enumerate(row_values):
            raw_value = value
            if j in [4, 5, 6]:
                value = format_matching_value(value, index_value=True, detailed=True)
            elif j in [7, 8, 9, 10]:
                value = format_matching_value(value, detailed=True)
            item = QtWidgets.QTableWidgetItem(str(value))
            if j in [4, 5, 6, 7, 8, 9, 10]:
                item.setToolTip(matching_value_tooltip(raw_value))
            item.setTextAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            # 紅色標記：mean_index(j=4) 或 sigma_index(j=5) 異常時
            try:
                if j == 4 and float(row_values[4]) >= m_th:
                    item.setForeground(QtGui.QColor("#D32F2F"))
                elif j == 5 and float(row_values[5]) >= s_th:
                    item.setForeground(QtGui.QColor("#D32F2F"))
            except (ValueError, TypeError):
                pass
            info_table.setItem(0, j, item)

        info_table.resizeColumnsToContents()
        info_table.setFixedHeight(info_table.horizontalHeader().height() + info_table.rowHeight(0) + 5)
        info_v_layout.addWidget(info_table)
        main_layout.addWidget(info_group)

        charts_container_widget = QtWidgets.QWidget()
        charts_layout = QtWidgets.QHBoxLayout(charts_container_widget)

        if hasattr(self, 'chart_plot_data') and chart_key in self.chart_plot_data:
            figures = self._create_boxplot_single(
                self.chart_plot_data[chart_key], chart_key[0], chart_key[1],
                getattr(self, 'analysis_results', []), group_id, abnormal_type,
            )
            if figures['scatter'] and figures['box']:
                scatter_fig_copy = pickle.loads(pickle.dumps(figures['scatter']))
                box_fig_copy = pickle.loads(pickle.dumps(figures['box']))
                scatter_canvas = FigureCanvas(scatter_fig_copy)
                box_canvas = FigureCanvas(box_fig_copy)
                scatter_canvas.setSizePolicy(QtWidgets.QSizePolicy.Policy.Expanding, QtWidgets.QSizePolicy.Policy.Expanding)
                box_canvas.setSizePolicy(QtWidgets.QSizePolicy.Policy.Expanding, QtWidgets.QSizePolicy.Policy.Expanding)
                charts_layout.addWidget(scatter_canvas)
                charts_layout.addWidget(box_canvas)
            else:
                charts_layout.addWidget(QtWidgets.QLabel("Charts for this item were not generated due to insufficient data."))
        else:
            charts_layout.addWidget(QtWidgets.QLabel("Cannot find corresponding charts."))
        
        main_layout.addWidget(charts_container_widget)
        main_layout.setStretchFactor(info_group, 0)
        main_layout.setStretchFactor(charts_container_widget, 1)

        button_box = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.StandardButton.Close)
        button_box.rejected.connect(dialog.reject)
        main_layout.addWidget(button_box)

        dialog.exec()

    def _export_to_excel(self, all_results, progress_callback=None):
            try:
                import io
                import matplotlib.cm as cm
                import tempfile
                import shutil
            except ImportError as e:
                print(f"[WARNING] Missing packages required for Excel export: {e}")
                return None

            columns = [
                "Need_matching", "AbnormalType", "GroupName", "ChartName", "matching_group", "mean_matching_index", 
                "sigma_matching_index", "K", "mean", "sigma", "mean_median", "sigma_median", "samplesize", "characteristic"
            ]
            df = pd.DataFrame(all_results, columns=columns)

            output_path = self._get_resource_path('Tool_Matching_Results.xlsx')

            temp_dir = tempfile.mkdtemp()
            
            df.insert(0, "SPC_Chart", "")
            df.insert(1, "BoxPlot", "")

            writer = pd.ExcelWriter(output_path, engine='xlsxwriter')
            df.to_excel(writer, sheet_name='Tool Matching Results', index=False)
            workbook = writer.book
            worksheet = writer.sheets['Tool Matching Results']

            header_format = workbook.add_format({
                'bold': True, 'font_color': '#FFFFFF', 'bg_color': '#344CB7',
                'align': 'center', 'valign': 'vcenter', 'border': 1,
            })
            abnormal_format = workbook.add_format({'bg_color': '#FFCCCC'})
            for col_idx, header in enumerate(df.columns):
                worksheet.write(0, col_idx, header, header_format)
            worksheet.set_column(0, 1, 70)
            worksheet.freeze_panes(1, 2)
            worksheet.autofilter(0, 0, len(df), len(df.columns) - 1)
            # Keep each image strictly inside its own cell. XlsxWriter uses the
            # PNG DPI when calculating its Excel size, so scaling from pixel
            # dimensions alone can make an 80-DPI chart spill into later rows.
            # A spilled image isn't fully hidden when its data row is filtered.
            img_display_width, img_display_height = 440, 240

            def save_figure_for_excel(figure, image_path):
                """Render once at a fixed canvas size and return Excel scales.

                ``bbox_inches='tight'`` performs an extra full draw and also
                forces the PNG to be reopened to discover its cropped size.
                The figures already call ``tight_layout()``, so retaining the
                fixed canvas is both faster and visually identical to the UI.
                """
                export_dpi = 50
                width_inches, height_inches = figure.get_size_inches()
                figure.savefig(
                    image_path,
                    format='png',
                    dpi=export_dpi,
                    facecolor='white',
                    edgecolor='none',
                    transparent=False,
                )
                logical_width = max(float(width_inches) * 96.0, 1.0)
                logical_height = max(float(height_inches) * 96.0, 1.0)
                return (
                    img_display_width / logical_width,
                    img_display_height / logical_height,
                )

            has_chart_figures = hasattr(self, 'chart_figures') and self.chart_figures
            has_chart_plot_data = hasattr(self, 'chart_plot_data') and self.chart_plot_data
            
            # 🚀 加速優化 2：圖片快取字典，避免重複存檔 (Savefig) 拖慢速度
            generated_img_cache = {}

            total_rows = len(df)
            for row_idx, row in enumerate(df.iterrows(), start=2):
                _, row_data = row
                if progress_callback is not None:
                    label = f"{row_data.get('GroupName', '')} - {row_data.get('ChartName', '')}"
                    if not progress_callback(row_idx - 1, label):
                        try:
                            writer.close()
                        except Exception:
                            pass
                        return None
                if row_data["Need_matching"]:
                    worksheet.set_row(row_idx - 1, 190, abnormal_format)
                else:
                    worksheet.set_row(row_idx - 1, 190)

                try:
                    group_name, chart_name = str(row_data["GroupName"]), str(row_data["ChartName"])
                    chart_key = (group_name, chart_name)
                    
                    # Use the UI detail plot for every Excel Tool row so alarm
                    # and normal rows share identical Tool selection/order,
                    # focus/reference shading, and Others grouping.
                    is_alarm_row = bool(row_data["Need_matching"])
                    focus_group = str(row_data["matching_group"])
                    abnormal_type = str(row_data["AbnormalType"]) if is_alarm_row else ""
                    image_cache_key = (chart_key, focus_group, abnormal_type)

                    # Check the cache before rebuilding the focused Matplotlib
                    # figures. Duplicate result rows should pay this cost once.
                    if not has_chart_plot_data or chart_key not in self.chart_plot_data:
                        image_cache_key = (chart_key, None, 'overview')

                    if image_cache_key not in generated_img_cache:
                        chart_data = None
                        if has_chart_plot_data and chart_key in self.chart_plot_data:
                            chart_data = self._create_boxplot_single(
                                self.chart_plot_data[chart_key], group_name, chart_name,
                                getattr(self, 'analysis_results', []), focus_group, abnormal_type,
                                fast_export=True,
                            )
                        elif has_chart_figures and chart_key in self.chart_figures:
                            chart_data = self.chart_figures[chart_key]

                        if chart_data:
                            safe_suffix = re.sub(
                                r'[^A-Za-z0-9_.-]+', '_',
                                f"{group_name}_{chart_name}_{focus_group or 'overview'}_{abnormal_type or 'normal'}",
                            )
                            temp_scatter = os.path.join(temp_dir, f"spc_{safe_suffix}.png")
                            temp_box = os.path.join(temp_dir, f"box_{safe_suffix}.png")
                            
                            scatter_scale = (
                                save_figure_for_excel(chart_data['scatter'], temp_scatter)
                                if chart_data.get('scatter') else None
                            )
                            box_scale = (
                                save_figure_for_excel(chart_data['box'], temp_box)
                                if chart_data.get('box') else None
                            )
                            generated_img_cache[image_cache_key] = (
                                temp_scatter, temp_box, scatter_scale, box_scale,
                            )
                        else:
                            generated_img_cache[image_cache_key] = None

                    cached_images = generated_img_cache.get(image_cache_key)
                    if cached_images:
                        spc_path, box_path, scatter_scale, box_scale = cached_images

                        try:
                            if scatter_scale and os.path.exists(spc_path):
                                x_scale, y_scale = scatter_scale
                                worksheet.insert_image(row_idx - 1, 0, spc_path, {
                                    'x_scale': x_scale,
                                    'y_scale': y_scale,
                                    'x_offset': 2, 'y_offset': 2,
                                    # Position 4 hides cell-contained images with filtered rows.
                                    'object_position': 4,
                                })
                        except Exception:
                            worksheet.write(row_idx - 1, 0, "Error")
                        
                        try:
                            if box_scale and os.path.exists(box_path):
                                x_scale, y_scale = box_scale
                                worksheet.insert_image(row_idx - 1, 1, box_path, {
                                    'x_scale': x_scale,
                                    'y_scale': y_scale,
                                    'x_offset': 2, 'y_offset': 2,
                                    'object_position': 4,
                                })
                        except Exception:
                            worksheet.write(row_idx - 1, 1, "Error")
                    else:
                        worksheet.write(row_idx - 1, 0, "No Data")
                        worksheet.write(row_idx - 1, 1, "No Data")
                except Exception: pass

            for col_idx, column_name in enumerate(df.columns[2:], start=2):
                values = df[column_name].dropna().astype(str)
                max_len = max([len(str(column_name)), *(len(value) for value in values)] or [0])
                worksheet.set_column(col_idx, col_idx, max_len + 4)

            try:
                writer.close()
            except Exception as save_e:
                print(f"[ERROR] 儲存 Excel 失敗: {save_e}")
            finally:
                shutil.rmtree(temp_dir, ignore_errors=True)

            return output_path
