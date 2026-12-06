import sys
import os
os.environ["QT_API"] = "PyQt6" # 確認使用 PyQt6
import re
import json
from dataclasses import dataclass, field
from typing import Optional
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from datetime import datetime, timedelta
import traceback
# CL Tighten Calculator
from CL_limit_class import CLTightenCalculator
# Translation System
from translations import TranslationManager, get_translator, tr
from analysis_selection import filter_chart_info_for_analysis, get_selected_analysis_rows, warn_if_no_analysis_selection
from chart_limit_rules import (
    PARTICLE_SMALLER_MIN_DENOMINATOR,
    chart_limits_for_plot,
    is_particle_smaller_chart,
    suppress_particle_smaller_single_high_shift,
)
from by_tool_oob_analysis import (
    build_by_tool_plot_styles,
    by_tool_plot_alpha,
    by_tool_rule_formula,
    characteristic_profile,
    default_by_tool_percentile_profile,
    evaluate_by_tool_new_rules,
    filter_by_tool_plot_data,
    format_by_tool_shift_label,
    has_eligible_by_tool_shift,
    normalize_by_tool_percentile_profile,
    others_display_point_cap,
    percentile_at,
    sample_grouped_others_for_plot,
    select_grouping_featured_tools,
)
# Excel 和圖片處理
from openpyxl import Workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.utils.dataframe import dataframe_to_rows
import xlsxwriter  # 如果你有用 xlsxwriter 存檔可以留著
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas # 習慣上會將 FigureCanvasQTAgg 命名為 FigureCanvas
from matplotlib.backends.backend_qtagg import NavigationToolbar2QT as NavigationToolbar
from matplotlib.figure import Figure
import mplcursors  # 新增 mplcursors 用於互動功能
# PyQt 和圖片顯示
from PyQt6 import QtWidgets, QtGui, QtCore
from PyQt6.QtCore import QDateTime
from PyQt6.QtWidgets import QMessageBox, QLabel, QVBoxLayout, QScrollArea, QGridLayout, QPushButton, QDateTimeEdit, QDateEdit, QHBoxLayout
from PIL import Image
from PIL.ImageQt import ImageQt
plt.rcParams['font.sans-serif'] = [
    'Malgun Gothic',          # Windows 韓文
    'AppleGothic',           # Mac 韓文
    'NanumGothic',           # 常見開源韓文
    'Microsoft JhengHei',    # 微軟正黑體
    'SimHei', 
    'Arial Unicode MS', 
    'Noto Sans CJK TC'
]
plt.rcParams['axes.unicode_minus'] = False  # 正確顯示負號

# 定義全域繪圖樣式
PLOT_STYLE = {
    'title': 9,
    'label': 8,
    'tick': 7,
    'legend': 7
}

DEBUG_OOB_CALC = False

BASELINE_MIN_POINTS = 200
BASELINE_MONTH_WINDOWS = (1, 3, 6)


def oob_calc_print(*args, **kwargs):
    if DEBUG_OOB_CALC:
        print(*args, **kwargs)


def select_baseline_window(raw_df, baseline_end_date,
                           min_points=BASELINE_MIN_POINTS,
                           month_windows=BASELINE_MONTH_WINDOWS):
    """Select the shortest baseline window that contains enough data.

    The one- and three-month windows require ``min_points`` rows. The final
    six-month window is always used as the fallback, even when it contains
    fewer rows, so charts with sparse data can still be analysed.
    """
    baseline_end_date = pd.to_datetime(baseline_end_date)

    for index, months in enumerate(month_windows):
        baseline_start_date = baseline_end_date - pd.DateOffset(months=months)
        baseline_data = raw_df[
            (raw_df['point_time'] >= baseline_start_date) &
            (raw_df['point_time'] <= baseline_end_date)
        ].copy()

        is_fallback = index == len(month_windows) - 1
        if len(baseline_data) >= min_points or is_fallback:
            return baseline_start_date, baseline_data, months

    raise ValueError("month_windows must contain at least one baseline window")


def filter_analysis_display_window(raw_df, baseline_start_date, weekly_end_date):
    """Limit charts to the selected baseline and the current weekly window."""
    baseline_start_date = pd.to_datetime(baseline_start_date)
    weekly_end_date = pd.to_datetime(weekly_end_date)
    return raw_df[
        (raw_df['point_time'] >= baseline_start_date) &
        (raw_df['point_time'] <= weekly_end_date)
    ].copy()


def get_violation_filter_labels():
    """Return anomaly-filter labels in the active UI language."""
    return [
        tr("all_anomalies", "所有異常"),
        tr("filter_ooc", "OOC"),
        tr("filter_we_rule", "WE 規則"),
        tr("filter_oob_rule", "OOB 規則"),
    ]


def configure_external_right_legend(fig, ax, item_count, legend_fontsize, handles=None, labels=None):
    import math

    max_rows_per_column = 8
    ncol = max(1, math.ceil(max(item_count, 1) / max_rows_per_column))
    right_margin = max(0.50, 0.78 - 0.10 * (ncol - 1))

    legend_kwargs = {}
    if handles is not None and labels is not None:
        legend_kwargs.update(handles=handles, labels=labels)
    ax.legend(
        loc='upper left',
        bbox_to_anchor=(1.06, 1.0),
        borderaxespad=0.0,
        fontsize=max(6, legend_fontsize - 1),
        ncol=ncol,
        columnspacing=0.9,
        handletextpad=0.4,
        frameon=False,
        **legend_kwargs,
    )
    fig.subplots_adjust(left=0.06, right=right_margin, top=0.82, bottom=0.28)

# Toggle Switch 自定義類
class ToggleSwitch(QtWidgets.QWidget):
    """滑動開關 Widget"""
    stateChanged = QtCore.pyqtSignal(bool)
    
    def __init__(self, parent=None, label_text=""):
        super().__init__(parent)
        self._checked = False
        self.label_text = label_text
        
        # 創建主佈局
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)
        
        # 添加開關
        self.toggle = self._ToggleSwitchControl(self)
        self.toggle.clicked.connect(self._on_toggle_clicked)
        layout.addWidget(self.toggle)
        
        # 添加標籤
        self.label = QLabel(label_text)
        self.label.setFont(get_app_font(9))
        layout.addWidget(self.label)
        layout.addStretch()
        
    def _on_toggle_clicked(self):
        self._checked = not self._checked
        self.toggle.setChecked(self._checked)
        self.stateChanged.emit(self._checked)
    
    def isChecked(self):
        return self._checked
    
    def setChecked(self, checked):
        if self._checked != checked:
            self._checked = checked
            self.toggle.setChecked(checked)
            self.stateChanged.emit(checked)
    
    def setText(self, text):
        self.label_text = text
        self.label.setText(text)
    
    def text(self):
        return self.label_text
    
    class _ToggleSwitchControl(QtWidgets.QPushButton):
        def __init__(self, parent=None):
            super().__init__(parent)
            self.setCheckable(True)
            self.setChecked(False)
            self.setFixedSize(50, 24)
            self.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
            self._update_style()
        
        def setChecked(self, checked):
            super().setChecked(checked)
            self._update_style()
        
        def _update_style(self):
            if self.isChecked():
                # 開啟狀態 - 藍色
                self.setStyleSheet("""
                    QPushButton {
                        background-color: #344CB7;
                        border: none;
                        border-radius: 12px;
                    }
                    QPushButton:hover {
                        background-color: #577BC1;
                    }
                """)
            else:
                # 關閉狀態 - 灰色
                self.setStyleSheet("""
                    QPushButton {
                        background-color: #ccc;
                        border: none;
                        border-radius: 12px;
                    }
                    QPushButton:hover {
                        background-color: #bbb;
                    }
                """)
        
        def paintEvent(self, event):
            super().paintEvent(event)
            painter = QtGui.QPainter(self)
            painter.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)
            
            # 繪製白色圓形滑塊
            painter.setBrush(QtGui.QBrush(QtGui.QColor(255, 255, 255)))
            painter.setPen(QtCore.Qt.PenStyle.NoPen)
            
            if self.isChecked():
                # 開啟 - 圓形在右側
                painter.drawEllipse(28, 2, 20, 20)
            else:
                # 關閉 - 圓形在左側
                painter.drawEllipse(2, 2, 20, 20)

# OOB 設定對話框
class OOBSettingsDialog(QtWidgets.QDialog):
    """圖表處理設定對話框"""
    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent_widget = parent
        from translations import tr
        
        self.setWindowTitle(tr("chart_processing_settings"))
        self.setMinimumWidth(1180)
        self.setMinimumHeight(720)
        
        main_layout = QtWidgets.QVBoxLayout(self)
        main_layout.setSpacing(15)
        main_layout.setContentsMargins(20, 20, 20, 20)
        
        top_settings_layout = QtWidgets.QHBoxLayout()
        top_settings_layout.setSpacing(14)
        
        # === 圖表顯示設定 ===
        self.display_group = QtWidgets.QGroupBox(tr("display_settings"))
        display_layout = QtWidgets.QVBoxLayout(self.display_group)
        display_layout.setSpacing(10)
        
        self.display_gui_checkbox = ToggleSwitch(label_text=tr("show_charts_gui"))
        self.display_gui_checkbox.setChecked(True)
        display_layout.addWidget(self.display_gui_checkbox)

        self.interactive_charts_checkbox = ToggleSwitch(label_text=tr("use_interactive_charts"))
        self.interactive_charts_checkbox.setChecked(True)
        display_layout.addWidget(self.interactive_charts_checkbox)
        
        self.use_batch_id_labels_checkbox = ToggleSwitch(label_text=tr("use_batch_id_labels"))
        self.use_batch_id_labels_checkbox.setChecked(False)
        display_layout.addWidget(self.use_batch_id_labels_checkbox)
        display_layout.addStretch()
        
        self.tool_analysis_group = QtWidgets.QGroupBox(tr("tool_analysis_settings", "Tool / Matching Analysis"))
        tool_layout = QtWidgets.QVBoxLayout(self.tool_analysis_group)
        tool_layout.setSpacing(10)
        
        self.show_by_tool_checkbox = ToggleSwitch(label_text=tr("show_by_tool_charts"))
        self.show_by_tool_checkbox.setChecked(False)
        tool_layout.addWidget(self.show_by_tool_checkbox)

        self.run_by_tool_median_shift_checkbox = ToggleSwitch(label_text=tr("run_by_tool_median_shift", "Run Tool P05/P50/P95 Shift"))
        self.run_by_tool_median_shift_checkbox.setChecked(False)
        tool_layout.addWidget(self.run_by_tool_median_shift_checkbox)

        self.by_tool_use_peer_baseline_checkbox = ToggleSwitch(
            label_text=tr("by_tool_use_peer_baseline", "Consider the By Tool market (other Tools)")
        )
        self.by_tool_use_peer_baseline_checkbox.setChecked(True)
        tool_layout.addWidget(self.by_tool_use_peer_baseline_checkbox)
        self.by_tool_peer_hint = QLabel(tr(
            "by_tool_peer_baseline_hint",
            "On: confirm the alarm against other Tools. Off: compare only with this Tool's baseline."
        ))
        self.by_tool_peer_hint.setWordWrap(True)
        self.by_tool_peer_hint.setStyleSheet("color: #64748b; font-size: 11px; margin-left: 60px;")
        tool_layout.addWidget(self.by_tool_peer_hint)

        k_threshold_layout = QHBoxLayout()
        k_threshold_layout.setSpacing(10)
        self.by_tool_median_shift_k_label = QLabel(tr("by_tool_alarm_k", "Alarm sensitivity (K >)"))
        self.by_tool_median_shift_k_spin = QtWidgets.QDoubleSpinBox()
        self.by_tool_median_shift_k_spin.setRange(0.01, 100.0)
        self.by_tool_median_shift_k_spin.setDecimals(2)
        self.by_tool_median_shift_k_spin.setSingleStep(0.1)
        self.by_tool_median_shift_k_spin.setValue(2.0)
        self.by_tool_median_shift_k_spin.setFixedWidth(100)
        self.by_tool_median_shift_k_spin.setEnabled(False)
        self.by_tool_peer_bypass_k_label = QLabel(tr("by_tool_peer_bypass_k", "Market bypass threshold (K >)"))
        self.by_tool_peer_bypass_k_spin = QtWidgets.QDoubleSpinBox()
        self.by_tool_peer_bypass_k_spin.setRange(0.01, 100.0)
        self.by_tool_peer_bypass_k_spin.setDecimals(2)
        self.by_tool_peer_bypass_k_spin.setSingleStep(0.1)
        self.by_tool_peer_bypass_k_spin.setValue(5.0)
        self.by_tool_peer_bypass_k_spin.setFixedWidth(100)
        self.by_tool_peer_bypass_k_spin.setEnabled(False)
        self.run_by_tool_median_shift_checkbox.stateChanged.connect(self._refresh_by_tool_control_states)
        self.by_tool_use_peer_baseline_checkbox.stateChanged.connect(self._refresh_by_tool_control_states)
        self.by_tool_median_shift_k_spin.valueChanged.connect(self._sync_k_threshold_constraints)
        self.by_tool_median_shift_k_spin.valueChanged.connect(self._refresh_percentile_formula_previews)
        self.by_tool_peer_bypass_k_spin.valueChanged.connect(self._refresh_percentile_formula_previews)
        self._sync_k_threshold_constraints()
        k_threshold_layout.addWidget(self.by_tool_median_shift_k_label)
        k_threshold_layout.addWidget(self.by_tool_median_shift_k_spin)
        k_threshold_layout.addSpacing(20)
        k_threshold_layout.addWidget(self.by_tool_peer_bypass_k_label)
        k_threshold_layout.addWidget(self.by_tool_peer_bypass_k_spin)
        k_threshold_layout.addStretch()
        tool_layout.addLayout(k_threshold_layout)

        tool_layout.addStretch()
        
        top_settings_layout.addWidget(self.display_group, 1)
        top_settings_layout.addWidget(self.tool_analysis_group, 1)
        main_layout.addLayout(top_settings_layout)
        
        # === 時間範圍設定 ===
        self.time_range_group = QtWidgets.QGroupBox(tr("custom_time_range"))
        time_range_layout = QtWidgets.QVBoxLayout(self.time_range_group)
        time_range_layout.setSpacing(10)
        
        # 啟用/停用自定義時間範圍
        self.custom_time_range_checkbox = QtWidgets.QCheckBox(tr("enable_custom_time_range"))
        self.custom_time_range_checkbox.setChecked(False)
        self.custom_time_range_checkbox.toggled.connect(self._toggle_time_range_controls)
        time_range_layout.addWidget(self.custom_time_range_checkbox)
        
        # 時間選擇器
        datetime_layout = QHBoxLayout()
        datetime_layout.setSpacing(10)
        
        # Start time
        self.start_time_label = QLabel(tr("start_time"))
        self.start_time_label.setMaximumWidth(80)
        self.start_datetime_edit = QDateEdit()
        self.start_datetime_edit.setDisplayFormat("yyyy-MM-dd")
        self.start_datetime_edit.setDate(QtCore.QDate.currentDate().addDays(-30))
        self.start_datetime_edit.setEnabled(False)
        self.start_datetime_edit.setMaximumHeight(32)
        self.start_datetime_edit.setCalendarPopup(True)
        self.start_datetime_edit.setFixedWidth(130)
        self.start_datetime_edit.setDateRange(
            QtCore.QDate(2020, 1, 1),
            QtCore.QDate.currentDate()
        )
        
        # End time
        self.end_time_label = QLabel(tr("end_time"))
        self.end_time_label.setMaximumWidth(80)
        self.end_datetime_edit = QDateEdit()
        self.end_datetime_edit.setDisplayFormat("yyyy-MM-dd")
        self.end_datetime_edit.setDate(QtCore.QDate.currentDate())
        self.end_datetime_edit.setEnabled(False)
        self.end_datetime_edit.setMaximumHeight(32)
        self.end_datetime_edit.setCalendarPopup(True)
        self.end_datetime_edit.setFixedWidth(130)
        self.end_datetime_edit.setDateRange(
            QtCore.QDate(2020, 1, 1),
            QtCore.QDate.currentDate().addYears(1)
        )
        
        datetime_layout.addWidget(self.start_time_label)
        datetime_layout.addWidget(self.start_datetime_edit)
        datetime_layout.addWidget(self.end_time_label)
        datetime_layout.addWidget(self.end_datetime_edit)
        datetime_layout.addStretch()
        
        time_range_layout.addLayout(datetime_layout)
        
        # 快速時間選擇按鈕
        quick_select_layout = QHBoxLayout()
        quick_select_layout.setSpacing(5)
        self.quick_select_label = QLabel(tr("quick_select"))
        self.quick_select_label.setMaximumWidth(85)
        quick_select_layout.addWidget(self.quick_select_label)
        
        self.last_7_days_btn = QtWidgets.QPushButton(tr("last_7_days"))
        self.last_30_days_btn = QtWidgets.QPushButton(tr("last_30_days"))
        self.last_90_days_btn = QtWidgets.QPushButton(tr("last_90_days"))
        self.this_month_btn = QtWidgets.QPushButton(tr("this_month"))
        self.last_month_btn = QtWidgets.QPushButton(tr("last_month"))
        
        for btn in [self.last_7_days_btn, self.last_30_days_btn, self.last_90_days_btn,
                   self.this_month_btn, self.last_month_btn]:
            btn.setMaximumWidth(90)
            btn.setMaximumHeight(28)
            btn.setEnabled(False)
            btn.setStyleSheet("""
                QPushButton {
                    background-color: #f0f0f0;
                    color: #666666;
                    border: 1px solid #cccccc;
                    border-radius: 6px;
                    padding: 5px 10px;
                    font-size: 12px;
                    font-weight: normal;
                }
                QPushButton:enabled {
                    background-color: #e8f4f8;
                    color: #344CB7;
                    border-color: #344CB7;
                    font-weight: bold;
                }
                QPushButton:enabled:hover {
                    background-color: #577BC1;
                    color: white;
                }
                QPushButton:enabled:pressed {
                    background-color: #000957;
                }
            """)
        
        quick_select_layout.addWidget(self.last_7_days_btn)
        quick_select_layout.addWidget(self.last_30_days_btn)
        quick_select_layout.addWidget(self.last_90_days_btn)
        quick_select_layout.addWidget(self.this_month_btn)
        quick_select_layout.addWidget(self.last_month_btn)
        quick_select_layout.addStretch()
        
        time_range_layout.addLayout(quick_select_layout)
        
        # 連接快速選擇按鈕
        self.last_7_days_btn.clicked.connect(lambda: self._set_quick_time_range(7))
        self.last_30_days_btn.clicked.connect(lambda: self._set_quick_time_range(30))
        self.last_90_days_btn.clicked.connect(lambda: self._set_quick_time_range(90))
        self.this_month_btn.clicked.connect(self._set_this_month_range)
        self.last_month_btn.clicked.connect(self._set_last_month_range)
        
        main_layout.addWidget(self.time_range_group)

        self.percentile_settings_group = self._build_percentile_settings_group()
        self.percentile_settings_group.setVisible(False)
        self.by_tool_advanced_button = QtWidgets.QPushButton(tr("by_tool_advanced_show", "Show advanced By Tool settings"))
        self.by_tool_advanced_button.setCheckable(True)
        self.by_tool_advanced_button.setChecked(False)
        self.by_tool_advanced_button.setStyleSheet("text-align: left; padding: 7px 10px;")
        self.by_tool_advanced_button.toggled.connect(self._toggle_by_tool_advanced_settings)
        main_layout.addWidget(self.by_tool_advanced_button)
        main_layout.addWidget(self.percentile_settings_group)
        self._refresh_by_tool_control_states()
        
        # 按鈕
        button_layout = QHBoxLayout()
        button_layout.addStretch()
        
        self.cancel_btn = QtWidgets.QPushButton(tr("cancel"))
        self.cancel_btn.setMinimumWidth(100)
        self.cancel_btn.clicked.connect(self.reject)
        button_layout.addWidget(self.cancel_btn)
        
        self.ok_btn = QtWidgets.QPushButton(tr("save"))
        self.ok_btn.setMinimumWidth(100)
        self.ok_btn.setDefault(True)
        self.ok_btn.clicked.connect(self.accept)
        button_layout.addWidget(self.ok_btn)
        
        main_layout.addLayout(button_layout)

    def _build_percentile_settings_group(self):
        from translations import tr
        group = QtWidgets.QGroupBox(tr("by_tool_advanced_group", "Advanced By Tool rules"))
        layout = QtWidgets.QVBoxLayout(group)
        self.percentile_settings_hint = QtWidgets.QLabel(tr(
            "by_tool_advanced_hint",
            "Usually no changes are needed. These rules control the weekly value, Tool baseline, and market range."
        ))
        self.percentile_settings_hint.setWordWrap(True)
        self.percentile_settings_hint.setStyleSheet("color: #64748b; font-size: 11px;")
        layout.addWidget(self.percentile_settings_hint)

        self.percentile_tabs = QtWidgets.QTabWidget()
        self.percentile_controls = {}
        self.percentile_tables = {}
        headers = [
            tr("by_tool_col_rule", "Rule"), tr("by_tool_col_weekly", "Weekly value"),
            tr("by_tool_col_k_base", "K baseline"), tr("by_tool_col_own_gate", "Tool range"),
            tr("by_tool_col_own_low", "Tool low"), tr("by_tool_col_own_high", "Tool high"),
            tr("by_tool_col_peer_low", "Market low"), tr("by_tool_col_peer_high", "Market high"),
            tr("by_tool_col_formula", "Actual rule"),
        ]
        defaults = default_by_tool_percentile_profile()["characteristics"]
        for characteristic in ("Nominal", "Bigger", "Smaller"):
            table = QtWidgets.QTableWidget(3, len(headers))
            table.setHorizontalHeaderLabels(headers)
            table.verticalHeader().setVisible(False)
            table.setAlternatingRowColors(True)
            table.setSelectionMode(QtWidgets.QAbstractItemView.SelectionMode.NoSelection)
            table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
            table.horizontalHeader().setSectionResizeMode(8, QtWidgets.QHeaderView.ResizeMode.Stretch)
            table.setMinimumHeight(175)
            self.percentile_controls[characteristic] = {}
            self.percentile_tables[characteristic] = table
            for row_index, slot in enumerate(("P95", "P50", "P05")):
                rule_item = QtWidgets.QTableWidgetItem(tr(f"by_tool_rule_{slot.lower()}", f"{slot} rule"))
                rule_item.setFlags(rule_item.flags() & ~QtCore.Qt.ItemFlag.ItemIsEditable)
                table.setItem(row_index, 0, rule_item)
                rule_controls = {}
                default_rule = defaults[characteristic][slot]
                for column_index, key in enumerate(("weekly", "k_base", "own_low", "own_high", "peer_low", "peer_high"), start=1):
                    if column_index == 3:
                        column_index = 4
                    elif column_index >= 4:
                        column_index += 1
                    spin = QtWidgets.QSpinBox()
                    spin.setRange(0, 100)
                    spin.setPrefix("P")
                    value = default_rule.get(key)
                    spin.setValue(int(value or 0))
                    spin.setEnabled(value is not None)
                    spin.valueChanged.connect(self._refresh_percentile_formula_previews)
                    table.setCellWidget(row_index, column_index, spin)
                    rule_controls[key] = spin
                gate = QtWidgets.QCheckBox(tr("by_tool_gate_on", "Use"))
                gate.setChecked(default_rule["own_enabled"])
                gate.toggled.connect(self._refresh_percentile_formula_previews)
                table.setCellWidget(row_index, 3, gate)
                rule_controls["own_enabled"] = gate
                rule_controls["rule_item"] = rule_item
                formula = QtWidgets.QLabel()
                formula.setWordWrap(True)
                formula.setStyleSheet("color: #334155; font-size: 10px;")
                table.setCellWidget(row_index, 8, formula)
                rule_controls["formula"] = formula
                self.percentile_controls[characteristic][slot] = rule_controls
            self.percentile_tabs.addTab(table, tr(f"by_tool_characteristic_{characteristic.lower()}", characteristic))
        layout.addWidget(self.percentile_tabs)

        reset_row = QtWidgets.QHBoxLayout()
        reset_row.addStretch()
        self.reset_percentile_profile_btn = QtWidgets.QPushButton(tr("by_tool_reset_defaults", "Restore defaults"))
        self.reset_percentile_profile_btn.clicked.connect(self._reset_by_tool_rule_settings)
        reset_row.addWidget(self.reset_percentile_profile_btn)
        layout.addLayout(reset_row)
        self._refresh_percentile_formula_previews()
        return group

    def _profile_rule_from_controls(self, characteristic, slot):
        controls = self.percentile_controls[characteristic][slot]
        default_rule = default_by_tool_percentile_profile()["characteristics"][characteristic][slot]
        rule = {"own_enabled": controls["own_enabled"].isChecked()}
        for key in ("weekly", "k_base", "own_low", "own_high", "peer_low", "peer_high"):
            rule[key] = controls[key].value() if default_rule[key] is not None else None
        return rule

    def _get_percentile_profile(self):
        profile = default_by_tool_percentile_profile()
        for characteristic in ("Nominal", "Bigger", "Smaller"):
            for slot in ("P95", "P50", "P05"):
                profile["characteristics"][characteristic][slot] = self._profile_rule_from_controls(characteristic, slot)
        return normalize_by_tool_percentile_profile(profile)

    def _set_percentile_profile(self, profile):
        normalized = normalize_by_tool_percentile_profile(profile)
        for characteristic in ("Nominal", "Bigger", "Smaller"):
            for slot in ("P95", "P50", "P05"):
                controls = self.percentile_controls[characteristic][slot]
                rule = normalized["characteristics"][characteristic][slot]
                controls["own_enabled"].setChecked(rule["own_enabled"])
                for key in ("weekly", "k_base", "own_low", "own_high", "peer_low", "peer_high"):
                    if rule[key] is not None:
                        controls[key].setValue(int(rule[key]))
        self._refresh_percentile_formula_previews()

    def _refresh_percentile_formula_previews(self, *_args):
        if not hasattr(self, "percentile_controls"):
            return
        for characteristic in ("Nominal", "Bigger", "Smaller"):
            for slot in ("P95", "P50", "P05"):
                controls = self.percentile_controls[characteristic][slot]
                rule = self._profile_rule_from_controls(characteristic, slot)
                formula = by_tool_rule_formula(
                    slot, rule, characteristic,
                    self.by_tool_median_shift_k_spin.value(),
                    self.by_tool_peer_bypass_k_spin.value(),
                    self.by_tool_use_peer_baseline_checkbox.isChecked(),
                )
                controls["formula"].setText(formula)

    def _sync_k_threshold_constraints(self, *_args):
        alarm_threshold = self.by_tool_median_shift_k_spin.value()
        self.by_tool_peer_bypass_k_spin.setMinimum(alarm_threshold)

    def _refresh_by_tool_control_states(self, *_args):
        enabled = self.run_by_tool_median_shift_checkbox.isChecked()
        use_market = enabled and self.by_tool_use_peer_baseline_checkbox.isChecked()
        self.by_tool_use_peer_baseline_checkbox.setEnabled(enabled)
        self.by_tool_peer_hint.setEnabled(enabled)
        self.by_tool_median_shift_k_spin.setEnabled(enabled)
        self.by_tool_median_shift_k_label.setEnabled(enabled)
        self.by_tool_peer_bypass_k_spin.setEnabled(use_market)
        self.by_tool_peer_bypass_k_label.setEnabled(use_market)
        if hasattr(self, "by_tool_advanced_button"):
            self.by_tool_advanced_button.setEnabled(enabled)
        if hasattr(self, "percentile_settings_group"):
            self.percentile_settings_group.setEnabled(enabled)
        if hasattr(self, "percentile_controls"):
            defaults = default_by_tool_percentile_profile()["characteristics"]
            for characteristic in ("Nominal", "Bigger", "Smaller"):
                for slot in ("P95", "P50", "P05"):
                    controls = self.percentile_controls[characteristic][slot]
                    for key in ("peer_low", "peer_high"):
                        controls[key].setEnabled(use_market and defaults[characteristic][slot][key] is not None)
        self._refresh_percentile_formula_previews()

    def _toggle_by_tool_advanced_settings(self, checked):
        from translations import tr
        self.percentile_settings_group.setVisible(checked)
        key = "by_tool_advanced_hide" if checked else "by_tool_advanced_show"
        fallback = "Hide advanced By Tool settings" if checked else "Show advanced By Tool settings"
        self.by_tool_advanced_button.setText(tr(key, fallback))

    def _refresh_advanced_profile_texts(self):
        from translations import tr
        self.percentile_settings_group.setTitle(tr("by_tool_advanced_group", "Advanced By Tool rules"))
        self.percentile_settings_hint.setText(tr(
            "by_tool_advanced_hint",
            "Usually no changes are needed. These rules control the weekly value, Tool baseline, and market range."
        ))
        headers = [
            tr("by_tool_col_rule", "Rule"), tr("by_tool_col_weekly", "Weekly value"),
            tr("by_tool_col_k_base", "K baseline"), tr("by_tool_col_own_gate", "Tool range"),
            tr("by_tool_col_own_low", "Tool low"), tr("by_tool_col_own_high", "Tool high"),
            tr("by_tool_col_peer_low", "Market low"), tr("by_tool_col_peer_high", "Market high"),
            tr("by_tool_col_formula", "Actual rule"),
        ]
        for tab_index, characteristic in enumerate(("Nominal", "Bigger", "Smaller")):
            table = self.percentile_tables[characteristic]
            table.setHorizontalHeaderLabels(headers)
            self.percentile_tabs.setTabText(
                tab_index, tr(f"by_tool_characteristic_{characteristic.lower()}", characteristic)
            )
            for slot in ("P95", "P50", "P05"):
                controls = self.percentile_controls[characteristic][slot]
                controls["rule_item"].setText(tr(f"by_tool_rule_{slot.lower()}", f"{slot} rule"))
                controls["own_enabled"].setText(tr("by_tool_gate_on", "Use"))
        self.reset_percentile_profile_btn.setText(tr("by_tool_reset_defaults", "Restore defaults"))

    def _reset_by_tool_rule_settings(self):
        self.by_tool_median_shift_k_spin.setValue(2.0)
        self.by_tool_peer_bypass_k_spin.setValue(5.0)
        self.by_tool_use_peer_baseline_checkbox.setChecked(True)
        self._set_percentile_profile(default_by_tool_percentile_profile())
    
    def _toggle_time_range_controls(self, checked):
        """ 啟用/停用時間範圍控制 """
        self.start_datetime_edit.setEnabled(checked)
        self.end_datetime_edit.setEnabled(checked)
        self.last_7_days_btn.setEnabled(checked)
        self.last_30_days_btn.setEnabled(checked)
        self.last_90_days_btn.setEnabled(checked)
        self.this_month_btn.setEnabled(checked)
        self.last_month_btn.setEnabled(checked)
    
    def _set_quick_time_range(self, days):
        """ 設定快速時間範圍 """
        end_date = QtCore.QDate.currentDate()
        start_date = end_date.addDays(-days)
        self.start_datetime_edit.setDate(start_date)
        self.end_datetime_edit.setDate(end_date)
    
    def _set_this_month_range(self):
        """ 設定本月範圍 """
        now = QtCore.QDate.currentDate()
        start_of_month = QtCore.QDate(now.year(), now.month(), 1)
        self.start_datetime_edit.setDate(start_of_month)
        self.end_datetime_edit.setDate(now)
    
    def _set_last_month_range(self):
        """ 設定上月範圍 """
        now = QtCore.QDate.currentDate()
        first_day_this_month = QtCore.QDate(now.year(), now.month(), 1)
        last_day_last_month = first_day_this_month.addDays(-1)
        first_day_last_month = QtCore.QDate(last_day_last_month.year(),
                                             last_day_last_month.month(), 1)
        self.start_datetime_edit.setDate(first_day_last_month)
        self.end_datetime_edit.setDate(last_day_last_month)
    
    def get_settings(self):
        """ 獲取所有設定 """
        return {
            'show_charts_gui': self.display_gui_checkbox.isChecked(),
            'show_by_tool_charts': self.show_by_tool_checkbox.isChecked(),
            'run_by_tool_median_shift': self.run_by_tool_median_shift_checkbox.isChecked(),
            'by_tool_use_peer_baseline': self.by_tool_use_peer_baseline_checkbox.isChecked(),
            'by_tool_median_shift_k_threshold': self.by_tool_median_shift_k_spin.value(),
            'by_tool_peer_gate_bypass_k_threshold': self.by_tool_peer_bypass_k_spin.value(),
            'by_tool_percentile_profile': self._get_percentile_profile(),
            'use_interactive_charts': self.interactive_charts_checkbox.isChecked(),
            'use_batch_id_labels': self.use_batch_id_labels_checkbox.isChecked(),
            'custom_time_range_enabled': self.custom_time_range_checkbox.isChecked(),
            'start_time': self.start_datetime_edit.date(),
            'end_time': self.end_datetime_edit.date()
        }
    
    def set_settings(self, settings):
        """ 設定所有選項 """
        if 'show_charts_gui' in settings:
            self.display_gui_checkbox.setChecked(settings['show_charts_gui'])
        if 'show_by_tool_charts' in settings:
            self.show_by_tool_checkbox.setChecked(settings['show_by_tool_charts'])
        if 'run_by_tool_median_shift' in settings:
            self.run_by_tool_median_shift_checkbox.setChecked(settings['run_by_tool_median_shift'])
        self.by_tool_use_peer_baseline_checkbox.setChecked(
            bool(settings.get('by_tool_use_peer_baseline', True))
        )
        if 'by_tool_median_shift_k_threshold' in settings:
            self.by_tool_median_shift_k_spin.setValue(float(
                settings.get('by_tool_median_shift_k_threshold', 2.0)
            ))
        self.by_tool_peer_bypass_k_spin.setValue(float(
            settings.get('by_tool_peer_gate_bypass_k_threshold', 5.0)
        ))
        self._sync_k_threshold_constraints()
        self._set_percentile_profile(settings.get(
            'by_tool_percentile_profile', default_by_tool_percentile_profile()
        ))
        self._refresh_by_tool_control_states()
        if 'use_interactive_charts' in settings:
            self.interactive_charts_checkbox.setChecked(settings['use_interactive_charts'])
        if 'use_batch_id_labels' in settings:
            self.use_batch_id_labels_checkbox.setChecked(settings['use_batch_id_labels'])
        if 'custom_time_range_enabled' in settings:
            self.custom_time_range_checkbox.setChecked(settings['custom_time_range_enabled'])
        if 'start_time' in settings:
            # 支持 QDate 和 QDateTime 兼容
            start_val = settings['start_time']
            if isinstance(start_val, QtCore.QDateTime):
                self.start_datetime_edit.setDate(start_val.date())
            else:
                self.start_datetime_edit.setDate(start_val)
        if 'end_time' in settings:
            # 支持 QDate 和 QDateTime 兼容
            end_val = settings['end_time']
            if isinstance(end_val, QtCore.QDateTime):
                self.end_datetime_edit.setDate(end_val.date())
            else:
                self.end_datetime_edit.setDate(end_val)
    
    def refresh_ui_texts(self):
        """ 更新 UI 文字 """
        from translations import tr
        self.setWindowTitle(tr("chart_processing_settings"))
        self.display_group.setTitle(tr("display_settings"))
        self.tool_analysis_group.setTitle(tr("tool_analysis_settings", "Tool / Matching Analysis"))
        self.time_range_group.setTitle(tr("custom_time_range"))
        self.display_gui_checkbox.setText(tr("show_charts_gui"))
        self.show_by_tool_checkbox.setText(tr("show_by_tool_charts"))
        self.run_by_tool_median_shift_checkbox.setText(tr("run_by_tool_median_shift", "Run Tool P05/P50/P95 Shift"))
        self.by_tool_use_peer_baseline_checkbox.setText(tr(
            "by_tool_use_peer_baseline", "Consider the By Tool market (other Tools)"
        ))
        self.by_tool_peer_hint.setText(tr(
            "by_tool_peer_baseline_hint",
            "On: confirm the alarm against other Tools. Off: compare only with this Tool's baseline."
        ))
        self.by_tool_median_shift_k_label.setText(tr("by_tool_alarm_k", "Alarm sensitivity (K >)"))
        self.by_tool_peer_bypass_k_label.setText(tr("by_tool_peer_bypass_k", "Market bypass threshold (K >)"))
        self._toggle_by_tool_advanced_settings(self.by_tool_advanced_button.isChecked())
        self._refresh_advanced_profile_texts()
        self.interactive_charts_checkbox.setText(tr("use_interactive_charts"))
        self.use_batch_id_labels_checkbox.setText(tr("use_batch_id_labels"))
        self.custom_time_range_checkbox.setText(tr("enable_custom_time_range"))
        self.start_time_label.setText(tr("start_time"))
        self.end_time_label.setText(tr("end_time"))
        self.quick_select_label.setText(tr("quick_select"))
        self.last_7_days_btn.setText(tr("last_7_days"))
        self.last_30_days_btn.setText(tr("last_30_days"))
        self.last_90_days_btn.setText(tr("last_90_days"))
        self.this_month_btn.setText(tr("this_month"))
        self.last_month_btn.setText(tr("last_month"))
        self.cancel_btn.setText(tr("cancel"))
        self.ok_btn.setText(tr("save"))

# 統一的字體設置函數 - 支持中文（微軟正黑體）和韓文
def get_app_font(size=9, weight=QtGui.QFont.Weight.Normal):
    """
    返回統一的應用程序字體
    字體優先級：Segoe UI (英文) -> Malgun Gothic (韓文) -> Microsoft JhengHei (繁體中文)
    """
    font = QtGui.QFont()
    # 設置字體家族列表，加入韓文支援
    font.setFamilies(["Segoe UI", "Malgun Gothic", "Microsoft JhengHei", "sans-serif"])
    font.setPointSize(size)
    font.setWeight(weight)
    return font

def load_execution_time(raw_data_file):
    # 檢查檔案是否存在
    if not os.path.exists(raw_data_file):
        print(f" - load_execution_time: 檔案不存在: {raw_data_file}. 返回 None.")
        return None

    try:
        # 讀取 Excel 的 'Time' sheet
        # 加上 try/except 處理讀取 Sheet 可能發生的錯誤
        try:
            df = pd.read_excel(raw_data_file, sheet_name='Time', engine='openpyxl')
        except Exception as e:
            print(f" - load_execution_time: 無法讀取 'Time' Sheet 或檔案格式錯誤: {e}. 返回 None.")
            return None
      
        # === 修改點：檢查 DataFrame 是否為空 ===
        if df.empty:
            print(" - load_execution_time: 'Time' Sheet 是空的. 返回 None.")
            return None
        # ====================================

        # 確保有 'execTime' 這個欄位
        if 'execTime' not in df.columns:
            print(" - load_execution_time: 'Time' Sheet 中找不到 'execTime' 欄位. 返回 None.")
            return None

        # 嘗試從第一列取得 'execTime' 的值
        # 由於上面已經檢查 df.empty，這裡 df.iloc[0] 應該不會再報錯 SINGLE POSITIONAL INDEXER IS OUT OF BOUND
        execution_time_str = df.iloc[0]['execTime']

        # === 修改點：檢查讀取到的值是否為空或無效 ===
        if pd.isna(execution_time_str):
             print(" - load_execution_time: 'execTime' 儲存格是空的或無效. 返回 None.")
             return None
        # ========================================

        # 嘗試將字串轉換為時間格式
        # 加上 try/except 處理轉換失敗的錯誤
        try:
            execution_time = pd.to_datetime(execution_time_str, format='%Y-%m-%d %H:%M:%S')
            print(f" - load_execution_time: 成功讀取執行時間: {execution_time}")
            return execution_time
        except ValueError as e:
            print(f" - load_execution_time: 無法將 '{execution_time_str}' 轉換為日期時間: {e}. 返回 None.")
            return None # 轉換失敗也返回 None

    except Exception as e:
        # 捕捉讀取或處理過程中的其他未知錯誤
        print(f" - load_execution_time: 讀取執行時間時發生未知錯誤: {e}. 返回 None.")
        return None

def load_chart_information(raw_data_file):
    import pandas as pd
    print("載入圖表信息...")
    all_charts_info = pd.read_excel(raw_data_file, sheet_name='Chart', engine='openpyxl')
    
    # 必須欄位（不含 CHART_CREATE_TIME）
    required_columns = ['GroupName', 'ChartName', 'Material_no', 'ChartID', 'Characteristics']
    for col in required_columns:
        if col not in all_charts_info.columns:
            raise KeyError(f"欄位 '{col}' 不存在於圖表信息中")
    
    # 標準化 Characteristics 欄位（不分大小寫）
    for optional_limit in ('USL', 'LSL', 'UCL', 'LCL', 'Target'):
        if optional_limit not in all_charts_info.columns:
            all_charts_info[optional_limit] = np.nan

    if 'Characteristics' in all_charts_info.columns:
        all_charts_info['Characteristics'] = all_charts_info['Characteristics'].apply(normalize_characteristic)
        print(f"  已標準化 {len(all_charts_info)} 筆圖表的 Characteristics 欄位")
    
    return all_charts_info

def normalize_characteristic(value):
    """
    統一 Characteristics 欄位格式（不分大小寫）
    
    支援的值:
    - Nominal (預設)
    - Bigger
    - Smaller
    - Sigma
    
    Args:
        value: 原始 Characteristics 值
    
    Returns:
        str: 標準化後的 Characteristics 值
    """
    import pandas as pd
    
    if pd.isna(value):
        print("  [Warning] Characteristics 為空，使用預設值 'Nominal'")
        return 'Nominal'  # 預設值
    
    value_str = str(value).strip()
    
    # 不分大小寫對應表
    mapping = {
        'nominal': 'Nominal',
        'bigger': 'Bigger',
        'smaller': 'Smaller',
        'sigma': 'Sigma'
    }
    
    normalized = mapping.get(value_str.lower(), None)
    
    if normalized is None:
        print(f"  [Warning] 無效的 Characteristics 值: '{value_str}'，使用預設值 'Nominal'")
        return 'Nominal'
    
    # 如果原始值與標準值不同，輸出提示
    if value_str != normalized:
        print(f"  [Info] Characteristics 標準化: '{value_str}' → '{normalized}'")
    
    return normalized

def preprocess_raw_df(raw_df):
    import numpy as np
    import pandas as pd
    raw_df.replace([np.inf, -np.inf, 'na', 'NA', 'NaN', 'nan'], np.nan, inplace=True)
    required_columns = ['GroupName', 'ChartName', 'point_val', 'Batch_ID', 'point_time', 'Matching']
    missing_columns = [col for col in required_columns if col not in raw_df.columns]
    if missing_columns:
        raise ValueError(f"原始數據缺少的欄位: {missing_columns}")
    column_types = {
        'GroupName': 'str',
        'ChartName': 'str',
        'point_val': 'float',
        'Batch_ID': 'str',
        'point_time': 'str',
        'Matching': 'str'
    }
    return raw_df.astype(column_types)

def format_datetime(dt):
    import pandas as pd
    try:
        return pd.to_datetime(dt, format='%Y/%m/%d %H:%M', errors='coerce')
    except Exception as e:
        print(f"日期格式化錯誤: {e}")
        return pd.NaT

def format_and_clean_data(raw_df, chart_info):
    import pandas as pd
    # 性能優化：使用向量化操作代替 apply
    raw_df['point_time'] = pd.to_datetime(
        raw_df['point_time'], 
        format='%Y/%m/%d %H:%M', 
        errors='coerce'
    )
    
    # CHART_CREATE_TIME 為可選欄位
    if 'CHART_CREATE_TIME' in chart_info and pd.notna(chart_info['CHART_CREATE_TIME']):
        create_time = pd.to_datetime(chart_info['CHART_CREATE_TIME'], format="%m/%d/%Y %I:%M:%S %p", errors='coerce')
        if pd.notna(create_time):
            raw_df = raw_df[raw_df['point_time'] >= create_time]
    
    raw_df.dropna(subset=['point_val', 'point_time'], inplace=True)
    return raw_df
def update_chart_limits(raw_df, chart_info):
    import numpy as np
    # 排序並重設索引
    raw_df.sort_values(by='point_time', inplace=True)
    raw_df.reset_index(drop=True, inplace=True)
    
    # 確保必要的欄位存在，並初始化為 NaN
    required_columns = ['usl_val', 'lsl_val', 'ucl_val', 'lcl_val', 'target_val']
    for col in required_columns:
        if col not in raw_df.columns:
            raw_df[col] = np.nan  # 初始化欄位為 NaN
    
    # 使用向量化的方式更新欄位中的 NaN 值
    raw_df[required_columns] = raw_df[required_columns].fillna({
        'usl_val': chart_info['USL'],
        'lsl_val': chart_info['LSL'],
        'ucl_val': chart_info['UCL'],
        'lcl_val': chart_info['LCL'],
        'target_val': chart_info['Target']
    })
    
    # 四捨五入到 8 位小數
    # raw_df = raw_df.round(8)
    
    return raw_df, chart_info

def exclude_oos_data(raw_df):
    import pandas as pd
    usl = raw_df['usl_val'].iat[0]
    lsl = raw_df['lsl_val'].iat[0]
    
    if pd.notna(usl) and pd.notna(lsl):
        return raw_df[(raw_df['point_val'] <= usl) & (raw_df['point_val'] >= lsl)]
    elif pd.isna(usl):
        return raw_df[raw_df['point_val'] >= lsl]
    elif pd.isna(lsl):
        return raw_df[raw_df['point_val'] <= usl]
    return raw_df  # 如果都沒有符合條件，則直接回傳原始資料

# 優化後的 preprocess_data 函數
def preprocess_data(chart_info, raw_df):
    try:
        raw_df = format_and_clean_data(raw_df, chart_info)  # 確保這個函數已經是最佳化的
        
        if raw_df.empty:
            return False, None, None
        
        raw_df, chart_info = update_chart_limits(raw_df, chart_info)  # 確保這個函數已經是最佳化的
        # Keep OOS observations in OOB analysis. They are counted explicitly in
        # the selected weekly window instead of being discarded here.
        
        # 保留必要欄位，如果有 Batch_ID 或 ByTool 則保留
        columns_to_keep = ['point_val', 'point_time']
        if 'Batch_ID' in raw_df.columns:
            columns_to_keep.append('Batch_ID')
        # ⚠️ 確保 Matching 欄位不會在預處理時遺失
        if 'Matching' in raw_df.columns:
            columns_to_keep.append('Matching')
        raw_df = raw_df[columns_to_keep]
        
        
        chart_info = chart_info.rename({
            'Material_no': 'material_no', 
            'GroupName': 'group_name',
            'ChartName': 'chart_name'
        })
        
        return True, raw_df, chart_info
    except ValueError as ve:
        print(f'跳過圖表處理，因爲缺少欄位: {ve}')
        return False, None, None
    except Exception as e:
        print(f'預處理過程中出錯: {e}')
        return False, None, None

# 優化後的 find_matching_file 函數
def find_matching_file(directory, group_name, chart_name):
    group_name = str(group_name)
    chart_name = str(chart_name)
    
    # 預編譯正則表達式
    pattern = re.compile(rf"{re.escape(group_name)}_{re.escape(chart_name)}(?:_\d+_\d+)?\.csv$")
    
    # 使用列表推導式來提高效率
    matching_files = [
        os.path.join(directory, filename)
        for filename in os.listdir(directory)
        if pattern.match(filename)
    ]
    
    return matching_files[0] if matching_files else None


def build_raw_file_index(directory):
    try:
        filenames = [name for name in os.listdir(directory) if name.lower().endswith('.csv')]
    except Exception as e:
        print(f"[Warning] Failed to build raw CSV index: {e}")
        return {'exact': {}, 'filenames': [], 'directory': directory}

    return {
        'exact': {os.path.splitext(name)[0]: os.path.join(directory, name) for name in filenames},
        'filenames': filenames,
        'directory': directory
    }


def find_matching_file_from_index(file_index, group_name, chart_name):
    group_name = str(group_name)
    chart_name = str(chart_name)
    base_name = f"{group_name}_{chart_name}"

    exact_path = file_index.get('exact', {}).get(base_name)
    if exact_path:
        return exact_path

    pattern = re.compile(rf"{re.escape(group_name)}_{re.escape(chart_name)}(?:_\d+_\d+)?\.csv$")
    directory = file_index.get('directory', '')
    for filename in file_index.get('filenames', []):
        if pattern.match(filename):
            return os.path.join(directory, filename)

    return None


def make_output_image_path(prefix, group_name, chart_name):
    output_path = resource_path('output')
    os.makedirs(output_path, exist_ok=True)
    safe_group_name = "" if str(group_name) == "Default" else str(group_name)
    base_name = f"{prefix}_{safe_group_name}_{chart_name}.png"
    safe_name = re.sub(r'[\\/*?:"<>|]', '_', base_name)
    return os.path.join(output_path, safe_name)


def save_canvas_figure(canvas, image_path, dpi=100):
    os.makedirs(os.path.dirname(image_path), exist_ok=True)
    canvas.figure.savefig(image_path, dpi=dpi, bbox_inches='tight')
    return image_path


def save_canvas_figure_for_excel(canvas, image_path, figure_size=(10, 4.5), dpi=140):
    """Save a wider export copy without changing the on-screen canvas size."""
    os.makedirs(os.path.dirname(image_path), exist_ok=True)
    figure = canvas.figure
    original_size = tuple(figure.get_size_inches())
    try:
        figure.set_size_inches(*figure_size, forward=False)
        figure.savefig(image_path, dpi=dpi, bbox_inches='tight')
    finally:
        figure.set_size_inches(*original_size, forward=False)
        canvas.draw_idle()
    return image_path

# 優化後的 get_percentiles 函數
def get_percentiles(values):
    import numpy as np
    values = np.array(values)  # 確保數值是 NumPy 陣列，這樣計算會更快
    return {
        'P05': np.percentile(values, 5),
        'P50': np.percentile(values, 50),
        'P75': np.percentile(values, 75),
        'P25': np.percentile(values, 25),
        'P95': np.percentile(values, 95),
        'P99.865': np.percentile(values, 99.865),
        'P0.135': np.percentile(values, 0.135)
    }

# 優化後的 rolling_calculation 函數
def rolling_calculation(data_values, days_to_roll):
    # 確保數據是 NumPy 陣列，這樣切片會更高效
    data_values = np.array(data_values)
    
    # 滾動數據，取最後 'days_to_roll' 個元素
    return data_values[-days_to_roll:] if len(data_values) >= days_to_roll else data_values

def record_high_low_calculator(current_week_data, historical_data):
    print = oob_calc_print
    """
    判斷當週數據是否創下歷史新高或新低
    
    Args:
        current_week_data: 當週數據的 point_val 值 (array-like)
        historical_data: 歷史數據的 point_val 值 (array-like)  
    
    Returns:
        dict: 包含 record_high, record_low, highlight_status 的字典
    """
    try:
        # 快速檢查：如果任一數據集為空，直接返回
        if len(current_week_data) == 0 or len(historical_data) == 0:
            return {
                'record_high': False,
                'record_low': False,
                'record_high_count': 0,
                'record_low_count': 0,
                'record_high_low_count': 0,
                'record_high_low_risk': 'NONE',
                'record_high_low_display': 'None (High=0, Low=0, Total=0)',
                'highlight_status': 'NO_HIGHLIGHT'
            }
        
        # 性能優化：使用numpy操作，避免Python循環
        current_week_data = np.asarray(current_week_data)
        historical_data = np.asarray(historical_data)
        
        # 修正浮點數精度問題：統一 round 到合理精度（8 位小數）
        current_week_data = np.round(current_week_data, 8)
        historical_data = np.round(historical_data, 8)
        
        # DEBUG: 輸出數據詳細信息
        print(f"  DEBUG: 當週數據點數={len(current_week_data)}, 基線數據點數={len(historical_data)}")
        print(f"  DEBUG: 當週數據前5個值={current_week_data[:5] if len(current_week_data) >= 5 else current_week_data}")
        print(f"  DEBUG: 基線數據前5個值={historical_data[:5] if len(historical_data) >= 5 else historical_data}")
        print(f"  DEBUG: 基線數據後5個值={historical_data[-5:] if len(historical_data) >= 5 else historical_data}")
        
        # 計算當週最高值和最低值 - 使用numpy的快速操作
        current_max = np.max(current_week_data)
        current_min = np.min(current_week_data)
        
        # 計算歷史最高值和最低值 - 使用numpy的快速操作
        historical_max = np.max(historical_data)
        historical_min = np.min(historical_data)
        
        # DEBUG: 輸出詳細比較信息
        print(f"  DEBUG: 當週最高值={current_max:.8f}, 歷史最高值={historical_max:.8f}")
        print(f"  DEBUG: 當週最低值={current_min:.8f}, 歷史最低值={historical_min:.8f}")
        print(f"  DEBUG: 最高值差異={current_max - historical_max:.8f}")
        print(f"  DEBUG: 最低值差異={current_min - historical_min:.8f}")
        
        # 檢查當週數據是否包含歷史極值（使用 np.isclose 處理浮點數比較）
        current_has_hist_max = np.any(np.isclose(current_week_data, historical_max, rtol=1e-9, atol=1e-9))
        current_has_hist_min = np.any(np.isclose(current_week_data, historical_min, rtol=1e-9, atol=1e-9))
        print(f"  DEBUG: 當週數據是否包含歷史最高值={current_has_hist_max}")
        print(f"  DEBUG: 當週數據是否包含歷史最低值={current_has_hist_min}")
        
        # 判斷是否創下新高或新低 - 使用容差避免浮點數誤差
        # 設定極小的 epsilon (1e-9)，只有真正超過才算創新紀錄
        epsilon = 1e-9
        record_high = current_max > (historical_max + epsilon)
        record_low = current_min < (historical_min - epsilon)
        record_high_count = int(np.sum(current_week_data > (historical_max + epsilon)))
        record_low_count = int(np.sum(current_week_data < (historical_min - epsilon)))
        record_high_low_count = record_high_count + record_low_count

        if record_high_low_count >= 3:
            record_high_low_risk = 'MEDIUM'
            record_high_low_display = f"Medium Risk (High={record_high_count}, Low={record_low_count}, Total={record_high_low_count})"
        elif record_high_low_count > 0:
            record_high_low_risk = 'LOW'
            record_high_low_display = f"Low Risk (High={record_high_count}, Low={record_low_count}, Total={record_high_low_count})"
        else:
            record_high_low_risk = 'NONE'
            record_high_low_display = "None (High=0, Low=0, Total=0)"
        
        # 如果創下新高或新低，則需要高亮顯示
        highlight_status = 'HIGHLIGHT' if record_high_low_count > 0 else 'NO_HIGHLIGHT'
        
        print(f"  record_high_low_calculator: 當週最高={current_max:.4f}, 歷史最高={historical_max:.4f}, 創新高={record_high}")
        print(f"  record_high_low_calculator: 當週最低={current_min:.4f}, 歷史最低={historical_min:.4f}, 創新低={record_low}")
        print(f"  record_high_low_calculator: 高亮狀態={highlight_status}")
        
        print(f"  record_high_low_calculator: Record High Count={record_high_count}, Record Low Count={record_low_count}, Total={record_high_low_count}")
        print(f"  record_high_low_calculator: Risk={record_high_low_risk}, Display={record_high_low_display}")
        return {
            'record_high': record_high,
            'record_low': record_low,
            'record_high_count': record_high_count,
            'record_low_count': record_low_count,
            'record_high_low_count': record_high_low_count,
            'record_high_low_risk': record_high_low_risk,
            'record_high_low_display': record_high_low_display,
            'highlight_status': highlight_status
        }
        
    except Exception as e:
        print(f"  record_high_low_calculator: 計算過程中發生錯誤: {e}")
        return {
            'record_high': False,
            'record_low': False,
            'record_high_count': 0,
            'record_low_count': 0,
            'record_high_low_count': 0,
            'record_high_low_risk': 'NONE',
            'record_high_low_display': 'None (High=0, Low=0, Total=0)',
            'highlight_status': 'NO_HIGHLIGHT'
        }
def _legacy_review_kshift_results(results, resolution, characteristic, data_percentiles, base_percentiles,
                          k_threshold=1.67):
    # 設定 highlight 的初始值
    highlight_conditions = {key: 'NO_HIGHLIGHT' for key in ['P95_shift', 'P50_shift', 'P05_shift']}

    # 檢查各個百分位數的 k 值是否需要高亮 (簡化版: 絕對差值 > resolution OR K絕對值 > 2)
    for percentile in ['P95', 'P50', 'P05']:
        k_value = results.get(f'{percentile}_k', np.nan) # 使用 .get 安全獲取 K 值 (絕對值)

        # 獲取當前和基線的百分位數，並計算絕對差值 (K 值計算的分子)
        data_p = data_percentiles.get(percentile, np.nan)
        base_p = base_percentiles.get(percentile, np.nan)
        abs_diff = np.nan # 預設絕對差值為 NaN

        if not pd.isna(data_p) and not pd.isna(base_p):
            abs_diff = abs(data_p - base_p)

        # --- 修改點開始：簡化高亮條件 ---

        # 判斷 resolution 是否有效（可選填）
        has_valid_resolution = not pd.isna(resolution) and resolution is not None and resolution > 0
        
        # 判斷絕對差值是否顯著
        if has_valid_resolution:
            # 有填寫 resolution: 使用 resolution 作為閾值
            is_significant_diff = not pd.isna(abs_diff) and abs_diff >= resolution
        else:
            # 沒填寫 resolution: 只要有差異就算顯著
            is_significant_diff = not pd.isna(abs_diff)

        # 判斷 K 絕對值是否超過呼叫端指定門檻 (整張圖預設 1.67)
        is_significant_k = not pd.isna(k_value) and abs(k_value) > float(k_threshold)

        # 新增判斷 k_value 是否為無限值
        is_infinite_k = not pd.isna(k_value) and np.isinf(abs(k_value))

        # 設定初始高亮: 絕對差值 > resolution 且 (K絕對值 > 1.67 或 K絕對值為無限)
        if is_significant_diff and (is_significant_k or is_infinite_k):  # 使用 AND 和 OR 結合邏輯
            highlight_conditions[f'{percentile}_shift'] = 'HIGHLIGHT'   

        # --- 修改點結束 ---


    # 根據 characteristic 來更新 highlight (這部分邏輯不變，用於取消高亮)
    # 確保訪問 results 和 percentiles 時使用 .get() 和檢查 None/NaN
    if characteristic == 'Bigger':
        # 檢查 data_percentiles 和 base_percentiles 的鍵是否存在且值非空
        if data_percentiles.get('P95') is not None and base_percentiles.get('P05') is not None and data_percentiles['P95'] >= base_percentiles['P05']:
            highlight_conditions['P95_shift'] = 'NO_HIGHLIGHT'
        if data_percentiles.get('P50') is not None and base_percentiles.get('P25') is not None and data_percentiles['P50'] >= base_percentiles['P25']:
            highlight_conditions['P50_shift'] = 'NO_HIGHLIGHT'
        # 檢查 results 的鍵是否存在且值非空
        if results.get('P95_k_ori') is not None and results['P95_k_ori'] >= 0:
            highlight_conditions['P95_shift'] = 'NO_HIGHLIGHT'
        if results.get('P50_k_ori') is not None and results['P50_k_ori'] >= 0:
            highlight_conditions['P50_shift'] = 'NO_HIGHLIGHT'
        if results.get('P05_k_ori') is not None and results['P05_k_ori'] >= 0:
            highlight_conditions['P05_shift'] = 'NO_HIGHLIGHT'

    elif characteristic in ['Smaller', 'Sigma']:  # Sigma 使用與 Smaller 相同的邏輯
        if data_percentiles.get('P05') is not None and base_percentiles.get('P95') is not None and data_percentiles['P05'] <= base_percentiles['P95']:
            highlight_conditions['P05_shift'] = 'NO_HIGHLIGHT'
        if data_percentiles.get('P50') is not None and base_percentiles.get('P75') is not None and data_percentiles['P50'] <= base_percentiles['P75']:
            highlight_conditions['P50_shift'] = 'NO_HIGHLIGHT'
        if results.get('P95_k_ori') is not None and results['P95_k_ori'] <= 0:
            highlight_conditions['P95_shift'] = 'NO_HIGHLIGHT'
        if results.get('P50_k_ori') is not None and results['P50_k_ori'] <= 0:
            highlight_conditions['P50_shift'] = 'NO_HIGHLIGHT'
        if results.get('P05_k_ori') is not None and results['P05_k_ori'] <= 0:
            highlight_conditions['P05_shift'] = 'NO_HIGHLIGHT'

    elif characteristic == 'Nominal':
        if data_percentiles.get('P95') is not None and base_percentiles.get('P95') is not None and data_percentiles['P95'] <= base_percentiles['P95']:
            highlight_conditions['P95_shift'] = 'NO_HIGHLIGHT'
        if data_percentiles.get('P05') is not None and base_percentiles.get('P05') is not None and data_percentiles['P05'] >= base_percentiles['P05']:
            highlight_conditions['P05_shift'] = 'NO_HIGHLIGHT'
        # 檢查 P25, P50, P75 的鍵是否存在且值非空
        if (base_percentiles.get('P25') is not None and
            data_percentiles.get('P50') is not None and
            base_percentiles.get('P75') is not None and
            base_percentiles['P25'] <= data_percentiles['P50'] <= base_percentiles['P75']):
            highlight_conditions['P50_shift'] = 'NO_HIGHLIGHT'
        if results.get('P95_k_ori') is not None and results['P95_k_ori'] <= 0:
            highlight_conditions['P95_shift'] = 'NO_HIGHLIGHT'
        if results.get('P05_k_ori') is not None and results['P05_k_ori'] >= 0:
            highlight_conditions['P05_shift'] = 'NO_HIGHLIGHT'

    return highlight_conditions


def review_kshift_results(results, resolution, characteristic, data_percentiles, base_percentiles,
                          k_threshold=1.67, rule_profile=None):
    """Apply K, resolution, direction, and configurable Tool Baseline percentile gates."""
    slots = ('P95', 'P50', 'P05')
    highlight_conditions = {f'{slot}_shift': 'NO_HIGHLIGHT' for slot in slots}
    active_profile = rule_profile or characteristic_profile(None, characteristic)
    characteristic_name = str(characteristic or 'Nominal').title()
    if characteristic_name == 'Sigma':
        characteristic_name = 'Smaller'

    def value_at(percentiles, q):
        if q is None:
            return np.nan
        for key in (f'Q{int(q)}', f'P{int(q):02d}', f'P{int(q)}'):
            value = percentiles.get(key, np.nan)
            if not pd.isna(value):
                return float(value)
        return np.nan

    has_resolution = resolution is not None and not pd.isna(resolution) and resolution > 0
    for slot in slots:
        rule = active_profile[slot]
        weekly_value = value_at(data_percentiles, rule['weekly'])
        k_base_value = value_at(base_percentiles, rule['k_base'])
        k_value = results.get(f'{slot}_k', np.nan)
        signed_k = results.get(f'{slot}_k_ori', np.nan)
        abs_diff = abs(weekly_value - k_base_value) if pd.notna(weekly_value) and pd.notna(k_base_value) else np.nan
        significant_diff = pd.notna(abs_diff) and (abs_diff >= resolution if has_resolution else True)
        significant_k = pd.notna(k_value) and (abs(k_value) > float(k_threshold) or np.isinf(abs(k_value)))
        if not (significant_diff and significant_k):
            continue

        if characteristic_name == 'Bigger' and (pd.isna(signed_k) or signed_k >= 0):
            continue
        if characteristic_name == 'Smaller' and (pd.isna(signed_k) or signed_k <= 0):
            continue
        if rule.get('own_enabled', True):
            low = value_at(base_percentiles, rule.get('own_low'))
            high = value_at(base_percentiles, rule.get('own_high'))
            if characteristic_name == 'Bigger':
                gate_passed = pd.notna(low) and weekly_value < low
            elif characteristic_name == 'Smaller':
                gate_passed = pd.notna(high) and weekly_value > high
            elif slot in ('P95', 'P05'):
                gate_passed = pd.notna(low) and pd.notna(high) and not (low <= weekly_value <= high)
            elif slot == 'P50':
                gate_passed = pd.notna(low) and pd.notna(high) and not (low <= weekly_value <= high)
            elif slot == 'P95':
                gate_passed = pd.notna(high) and weekly_value > high
            else:
                gate_passed = pd.notna(low) and weekly_value < low
            if not gate_passed:
                continue
        highlight_conditions[f'{slot}_shift'] = 'HIGHLIGHT'
    return highlight_conditions


def safe_division(numerator, denominator, epsilon=1e-9):
    """
    執行安全除法，避免除以零或極小值。
    如果分母接近零，返回 np.nan。
    """
    if abs(denominator) < epsilon:
        # print(f"  kshift: 警告：嘗試除以零或極小值 ({denominator})") # 可以在需要時打開這行
        return np.nan # 或者返回 float('inf'), 根據您希望在結果中如何表示這種情況
    return np.round(numerator, 8) / denominator


def kshift_sigma_ratio_calculator(base, data, characteristic, resolution, ucl, lcl,
                                  k_threshold=1.67, rule_profile=None, chart_name=None):
    print = oob_calc_print
    """
    計算 K-shift 和 Sigma 比例相關指標，並判斷高亮狀態。
    處理週數據點數為 1 時的滾動計算和數據填充。
    加入安全除法避免標準差為零導致的問題。
    """
    results = {
        'P95_k': np.nan,
        'P50_k': np.nan,
        'P05_k': np.nan,
        # 確保所有 results 的鍵都有初始值，包括 review_kshift_results 返回的
        'P95_k_ori': np.nan,
        'P50_k_ori': np.nan,
        'P05_k_ori': np.nan,
        'P95_shift': 'NO_HIGHLIGHT',
        'P50_shift': 'NO_HIGHLIGHT',
        'P05_shift': 'NO_HIGHLIGHT'
    }

    print("--- 進入 kshift_sigma_ratio_calculator 函數 ---")
    # 這裡 base 和 data 應該是字典，包含 'values' 和 'percentiles' (如果已計算)
    # 根據您之前的調試，analyze_chart 傳入的 base 和 data 是包含 'values', 'cnt', 'mean', 'sigma' 的字典
    # 但 kshift_sigma_ratio_calculator 內部使用了 base['values'] 和 data['values']
    # 這裡假設 base 和 data 是包含 'values' 鍵的字典
    if 'values' not in base or 'values' not in data:
         print("  kshift: 錯誤：輸入數據字典缺少 'values' 鍵。")
         return pd.Series(results)

    data_values = data['values']
    base_values = base['values']
    if chart_name is None:
        chart_name = base.get('chart_name', data.get('chart_name'))
    active_profile = rule_profile or characteristic_profile(None, characteristic)

    def add_requested_percentiles(stats, values, fields):
        for rule in active_profile.values():
            for field_name in fields:
                q = rule.get(field_name)
                if q is not None:
                    stats[f'Q{int(q)}'] = percentile_at(values, q)
        return stats

    def configured_value(stats, q):
        return stats.get(f'Q{int(q)}', np.nan)

    data_cnt = len(data_values)
    base_cnt = len(base_values) # 也獲取基線數據長度

    print(f"  kshift: 接收到的 data_values shape: {data_values.shape}, base_values shape: {base_values.shape}")
    print(f"  kshift: data_cnt: {data_cnt}, base_cnt: {base_cnt}")

    # 如果週數據少於 1 個點，直接返回預設結果
    if data_cnt < 1:
        print("  kshift: data_cnt < 1, 返回預設結果。")
        return pd.Series(results)

    # 計算基線百分位數。請確保 get_percentiles 能處理 base_cnt = 3 的情況
    try:
        base_percentiles = get_percentiles(base_values)
        add_requested_percentiles(
            base_percentiles, base_values,
            ('k_base', 'own_low', 'own_high', 'peer_low', 'peer_high')
        )
        print(f"  kshift: 計算出的 base_percentiles (部分): P05={base_percentiles.get('P05')}, P50={base_percentiles.get('P50')}, P95={base_percentiles.get('P95')}")
        # 檢查計算分母所需的關鍵百分位數是否存在且不是 NaN
        if np.isnan(base_percentiles.get('P99.865', np.nan)) or np.isnan(base_percentiles.get('P0.135', np.nan)) or np.isnan(base_percentiles.get('P50', np.nan)):
             print("  kshift: 警告：基線百分位數計算結果無效 (包含 NaN)，可能基線數據不足。無法計算 K 值。")
             return pd.Series(results) # 無法計算分母，返回預設結果

    except Exception as e:
         print(f"  kshift: 計算基線百分位數時發生錯誤: {e}")
         traceback.print_exc()
         return pd.Series(results)


    rolled_data = None # 預設沒有滾動數據
    data_percentiles = None # 預設沒有當前週數據的百分位數

    if data_cnt == 1:
        print("  kshift: 處理 data_cnt == 1 分支 (週數據只有 1 點)")
        days_to_roll = 1
        rolled_data_values = np.copy(data_values) # 從單點週數據開始

        # 修正無限迴圈：在 base_values 變空時跳出迴圈
        # 並且確保合併後的數據長度達到 5
        while len(rolled_data_values) < 5:
            print(f"  kshift: While 迴圈開始, days_to_roll: {days_to_roll}, rolled_data_values len: {len(rolled_data_values)}")

            # 如果 base_values 已經是空的，無法再滾動，跳出
            if len(base_values) == 0:
                print("  kshift: base_values 已經是空的，無法再滾動。跳出迴圈。")
                break

            # 呼叫 rolling_calculation 前
            print(f"  kshift: 呼叫 rolling_calculation 前, base_values shape: {base_values.shape}, days_to_roll: {days_to_roll}")
            try:
                rolled_base_values = rolling_calculation(base_values, days_to_roll)
                print(f"  kshift: rolling_calculation 返回 shape: {rolled_base_values.shape}")

                # 合併數據
                print(f"  kshift: 合併 rolled_data_values ({rolled_data_values.shape}) 與 rolled_base_values ({rolled_base_values.shape})")
                rolled_data_values = np.concatenate((rolled_data_values, rolled_base_values))
                print(f"  kshift: 合併後 rolled_data_values shape: {rolled_data_values.shape}")

                # 縮短 base_values，用於下一次迴圈
                base_values = base_values[:-days_to_roll]
                print(f"  kshift: 縮短後 base_values shape: {base_values.shape}")

            except Exception as e:
                 print(f"  kshift: rolling_calculation 或合併數據時發生錯誤: {e}")
                 traceback.print_exc()
                 # 如果發生錯誤，可能無法繼續，返回預設結果
                 return pd.Series(results)


            days_to_roll += 1
            # 保持安全跳出機制，防止意外情況
            if days_to_roll > base_cnt + 10: # 如果 rolling 天數遠超過原始基線數據，可能出錯
                print("  kshift: 警告：rolling 迴圈 days_to_roll 過大，可能邏輯有誤或數據問題。強制跳出。")
                break


        print(f"  kshift: While 迴圈結束。最終 rolled_data_values shape: {rolled_data_values.shape}")

        # 迴圈結束後，檢查是否湊滿了至少 5 個點用於滾動計算
        if len(rolled_data_values) < 5:
             print(f"  kshift: 警告：無法湊滿至少 5 個點用於滾動計算 (實際湊到 {len(rolled_data_values)} 點)。滾動結果將使用現有數據，計算可能不穩定。")
             # 您可以根據需求決定如果點數不足 5 時是否返回預設結果
             return pd.Series(results) # 如果少於 5 點則視為無法計算並返回預設值


        # 計算百分位數 (使用原始單點數據和滾動/填充後的數據)
        try:
            data_percentiles = get_percentiles(data_values) # 這是用原始單點週數據算的
            add_requested_percentiles(data_percentiles, data_values, ('weekly',))
            print(f"  kshift: 原始週數據 percentiles (data_cnt=1): {data_percentiles}")

            rolled_data_percentiles = get_percentiles(rolled_data_values) # 這是用滾動後的數據算的
            add_requested_percentiles(rolled_data_percentiles, rolled_data_values, ('weekly',))
            print(f"  kshift: 滾動數據 percentiles (shape={rolled_data_values.shape}): {rolled_data_percentiles}")

            rolled_data = {'values': rolled_data_values, 'percentiles': rolled_data_percentiles}

            # 檢查計算K值所需的當前和滾動數據百分位數是否存在且非NaN
            for p in ['P95', 'P50', 'P05']:
                if np.isnan(data_percentiles.get(p, np.nan)):
                     print(f"  kshift: 警告：原始週數據 {p} 百分位數為 NaN。無法計算 K 值。")
                     return pd.Series(results)
                if np.isnan(rolled_data_percentiles.get(p, np.nan)):
                     print(f"  kshift: 警告：滾動數據 {p} 百分位數為 NaN。影響滾動 K 值計算。") # 這裡只是警告，可能可以繼續

        except Exception as e:
            print(f"  kshift: 計算百分位數時發生錯誤 (data_cnt=1 分支): {e}")
            traceback.print_exc()
            return pd.Series(results)


    elif data_cnt >= 2:
        print(f"  kshift: 處理 data_cnt >= 2 分支, data_cnt: {data_cnt}")
        try:
             data_percentiles = get_percentiles(data_values)
             add_requested_percentiles(data_percentiles, data_values, ('weekly',))
             print(f"  kshift: 當前週數據 percentiles (data_cnt>1): {data_percentiles}")
             # 檢查計算K值所需的當前百分位數是否存在且非NaN
             for p in ['P95', 'P50', 'P05']:
                 if np.isnan(data_percentiles.get(p, np.nan)):
                      print(f"  kshift: 警告：當前週數據 {p} 百分位數為 NaN。無法計算 K 值。")
                      return pd.Series(results)

        except Exception as e:
            print(f"  kshift: 計算百分位數時發生錯誤 (data_cnt>=2 分支): {e}")
            traceback.print_exc()
            return pd.Series(results)


        rolled_data = None # data_cnt >= 2 時，沒有滾動數據的概念用於 highlight 判斷


    else: # 這個分支理論上不會走到，因為開頭已經處理 data_cnt < 1
        print(f"  kshift: Warning: 未預期的 data_cnt 情況: {data_cnt}")
        return pd.Series(results)

    # --- 計算分母 ---
    try:
        # 檢查 UCL/LCL 是否有效
        ucl_valid = not pd.isna(ucl) and ucl is not None
        lcl_valid = not pd.isna(lcl) and lcl is not None
        
        # 計算百分位數基礎分母值
        p95k_percentile = safe_division(base_percentiles.get('P99.865', np.nan) - base_percentiles.get('P50', np.nan), 3)
        p50k_percentile = safe_division(base_percentiles.get('P99.865', np.nan) - base_percentiles.get('P0.135', np.nan), 6)
        p05k_percentile = safe_division(base_percentiles.get('P50', np.nan) - base_percentiles.get('P0.135', np.nan), 3)
        
        # P95 分母計算：需要 UCL
        characteristic_name = str(characteristic or 'Nominal').strip().title()
        if characteristic_name == 'Sigma':
            characteristic_name = 'Smaller'

        denominator_floor = (
            PARTICLE_SMALLER_MIN_DENOMINATOR
            if is_particle_smaller_chart(chart_name, characteristic)
            else None
        )

        def denominator_max(*values):
            candidates = list(values)
            if denominator_floor is not None:
                candidates.append(denominator_floor)
            return np.round(np.max(candidates), 8)

        # For one-sided characteristics, use the side the customer can provide
        # as the common limit-derived scale for all three K denominators.
        one_sided_limit_scale = np.nan
        if characteristic_name == 'Bigger' and lcl_valid:
            one_sided_limit_scale = safe_division(
                base_percentiles.get('P50', np.nan) - lcl, 6
            )
        elif characteristic_name == 'Smaller' and ucl_valid:
            one_sided_limit_scale = safe_division(
                ucl - base_percentiles.get('P50', np.nan), 6
            )

        if not np.isnan(one_sided_limit_scale):
            p95k_deno = denominator_max(p95k_percentile, one_sided_limit_scale)
            p50k_deno = denominator_max(p50k_percentile, one_sided_limit_scale)
            p05k_deno = denominator_max(p05k_percentile, one_sided_limit_scale)
            print(
                f"  kshift: {characteristic_name} one-sided limit scale="
                f"{one_sided_limit_scale}; P95={p95k_deno}, "
                f"P50={p50k_deno}, P05={p05k_deno}"
            )
        elif ucl_valid:
            p95k_ucl = safe_division(ucl - base_percentiles.get('P50', np.nan), 6)
            p95k_deno = denominator_max(p95k_percentile, p95k_ucl)
            print(f"  kshift: P95 分母使用 max(百分位數={p95k_percentile}, UCL計算={p95k_ucl}) = {p95k_deno}")
        else:
            p95k_deno = denominator_max(p95k_percentile)
            print(f"  kshift: UCL 無效，P95 分母直接使用百分位數 = {p95k_deno}")
        
        # P50 分母計算：需要 UCL 和 LCL
        if not np.isnan(one_sided_limit_scale):
            pass
        elif ucl_valid and lcl_valid:
            p50k_ucl_lcl = safe_division(ucl - lcl, 12)
            p50k_deno = denominator_max(p50k_percentile, p50k_ucl_lcl)
            print(f"  kshift: P50 分母使用 max(百分位數={p50k_percentile}, UCL-LCL計算={p50k_ucl_lcl}) = {p50k_deno}")
        else:
            p50k_deno = denominator_max(p50k_percentile)
            print(f"  kshift: UCL/LCL 無效，P50 分母直接使用百分位數 = {p50k_deno}")
        
        # P05 分母計算：需要 LCL
        if not np.isnan(one_sided_limit_scale):
            pass
        elif lcl_valid:
            p05k_lcl = safe_division(base_percentiles.get('P50', np.nan) - lcl, 6)
            p05k_deno = denominator_max(p05k_percentile, p05k_lcl)
            print(f"  kshift: P05 分母使用 max(百分位數={p05k_percentile}, LCL計算={p05k_lcl}) = {p05k_deno}")
        else:
            p05k_deno = denominator_max(p05k_percentile)
            print(f"  kshift: LCL 無效，P05 分母直接使用百分位數 = {p05k_deno}")

        # YC edit：分母為 0 時的處理邏輯
        if p95k_deno == 0:
            if p05k_deno == 0:
                p95k_deno = p50k_deno
            elif p50k_deno == 0:
                p95k_deno = p05k_deno
            else:
                p95k_deno = min(p50k_deno, p05k_deno)
        if p05k_deno == 0:
            if p95k_deno == 0:
                p05k_deno = p50k_deno
            elif p50k_deno == 0:
                p05k_deno = p95k_deno
            else:
                p05k_deno = min(p50k_deno, p95k_deno)
        if p50k_deno == 0:
            if p95k_deno == 0:
                p50k_deno = p05k_deno
            elif p05k_deno == 0:
                p50k_deno = p95k_deno
            else:
                p50k_deno = min(p05k_deno, p95k_deno)

        denominators = {
            'p95k_deno': p95k_deno,
            'p50k_deno': p50k_deno,
            'p05k_deno': p05k_deno
        }
        print(f"  kshift: 計算出的分母: {denominators}")

        # 檢查分母是否有效 (非 NaN, 非 Inf)
        if np.isnan(p95k_deno) or np.isnan(p50k_deno) or np.isnan(p05k_deno) or np.isinf(p95k_deno) or np.isinf(p50k_deno) or np.isinf(p05k_deno):
            print("  kshift: 警告：計算出的分母無效 (包含 NaN 或 Inf)。無法計算 K 值。")
            return pd.Series(results)

    except Exception as e:
        print(f"  kshift: 計算分母時發生錯誤: {e}")
        traceback.print_exc()
        return pd.Series(results)


    # --- 計算 K 值 ---
    try:
        denominators_by_slot = {'P95': p95k_deno, 'P50': p50k_deno, 'P05': p05k_deno}
        for slot, denominator in denominators_by_slot.items():
            rule = active_profile[slot]
            weekly_value = configured_value(data_percentiles, rule['weekly'])
            base_value = configured_value(base_percentiles, rule['k_base'])
            signed_difference = np.round(weekly_value - base_value, 8)
            results[f'{slot}_k_ori'] = safe_division(signed_difference, denominator)
            results[f'{slot}_k'] = safe_division(abs(signed_difference), denominator)

        print(f"  kshift: 計算出的 K 值結果: {results}")

    except Exception as e:
        print(f"  kshift: 計算 K 值時發生錯誤: {e}")
        traceback.print_exc()
        return pd.Series(results)


    # --- 判斷當前高亮條件 ---
    try:
        # 確保傳給 review_kshift_results 的 percentiles 字典是完整的
        current_highlight_conditions = review_kshift_results(
            results, resolution, characteristic, data_percentiles, base_percentiles,
            k_threshold=k_threshold, rule_profile=active_profile
        )
        print(f"  kshift: current_highlight_conditions: {current_highlight_conditions}")
    except Exception as e:
        print(f"  kshift: 判斷當前高亮條件時發生錯誤: {e}")
        traceback.print_exc()
        # 如果判斷高亮失敗，相關結果可能不準確，但可以返回計算出的 K 值
        current_highlight_conditions = {key: 'ERROR' for key in ['P95_shift', 'P50_shift', 'P05_shift']} # 用 ERROR 標記


    # --- 計算滾動結果高亮條件 (如果存在滾動數據) ---
    rolling_highlight_conditions = {key: 'NO_HIGHLIGHT' for key in ['P95_shift', 'P50_shift', 'P05_shift']}

    if rolled_data is not None:
        print(f"  kshift: 處理 rolled_data != None 分支，rolled_data shape: {rolled_data['values'].shape}")
        print(f"  kshift: 滾動後 base_percentiles: {base_percentiles}")
        try:
            # 計算滾動結果 (K 值) - 使用安全除法
            rolling_results = {}
            for slot, denominator in denominators_by_slot.items():
                rule = active_profile[slot]
                weekly_value = configured_value(rolled_data['percentiles'], rule['weekly'])
                base_value = configured_value(base_percentiles, rule['k_base'])
                signed_difference = np.round(weekly_value - base_value, 8)
                rolling_results[f'{slot}_k_ori'] = safe_division(signed_difference, denominator)
                rolling_results[f'{slot}_k'] = safe_division(abs(signed_difference), denominator)
            print(f"  kshift: 計算出的 rolling_results: {rolling_results}")

            # 判斷滾動結果高亮條件
            # 確保傳給 review_kshift_results 的 percentiles 字典是完整的
            rolling_highlight_conditions = review_kshift_results(
                rolling_results, resolution, characteristic,
                rolled_data['percentiles'], base_percentiles,
                k_threshold=k_threshold, rule_profile=active_profile
            )
            print(f"  kshift: rolling_highlight_conditions: {rolling_highlight_conditions}")

        except Exception as e:
            print(f"  kshift: 判斷滾動高亮條件時發生錯誤: {e}")
            traceback.print_exc()
            # 如果判斷滾動高亮失敗，用 ERROR 標記
            rolling_highlight_conditions = {key: 'ERROR' for key in ['P95_shift', 'P50_shift', 'P05_shift']}


    # --- 最終的高亮條件 ---
    # 結合當前和滾動的高亮結果
    # 檢查 current_highlight_conditions 和 rolling_highlight_conditions 中的值是否是預期的 'HIGHLIGHT'/'NO_HIGHLIGHT'/'ERROR'
    results['P95_shift'] = 'HIGHLIGHT' if current_highlight_conditions.get('P95_shift') == 'HIGHLIGHT' and (rolled_data is None or rolling_highlight_conditions.get('P95_shift') == 'HIGHLIGHT') else 'NO_HIGHLIGHT'
    results['P50_shift'] = 'HIGHLIGHT' if current_highlight_conditions.get('P50_shift') == 'HIGHLIGHT' and (rolled_data is None or rolling_highlight_conditions.get('P50_shift') == 'HIGHLIGHT') else 'NO_HIGHLIGHT'
    results['P05_shift'] = 'HIGHLIGHT' if current_highlight_conditions.get('P05_shift') == 'HIGHLIGHT' and (rolled_data is None or rolling_highlight_conditions.get('P05_shift') == 'HIGHLIGHT') else 'NO_HIGHLIGHT'

    if suppress_particle_smaller_single_high_shift(
        data_values, chart_name, characteristic,
    ):
        results['P95_shift'] = 'NO_HIGHLIGHT'
        results['P50_shift'] = 'NO_HIGHLIGHT'
        results['P05_shift'] = 'NO_HIGHLIGHT'

    print(f"  kshift: 最終 shift 結果: P95={results['P95_shift']}, P50={results['P50_shift']}, P05={results['P05_shift']}")
    print("--- 退出 kshift_sigma_ratio_calculator 函數 ---")

    return pd.Series(results)

# 數據類型判斷
def determine_data_type(data_values):
    """
    判斷數據是離散型還是連續型
    
    判斷標準：
    1. (unique數值種類/總樣本數N < 1/3 且 unique數值種類 < 5) OR
    2. (總樣本數N >= 30 且 unique數值種類 <= 10)
    滿足以上任一條件即認定為離散型
    
    Parameters:
    - data_values: 數據值的 numpy array 或 pandas Series
    
    Returns:
    - 'discrete' 或 'continuous'
    """
    import numpy as np
    
    # 移除 NaN 值
    clean_values = data_values.dropna() if hasattr(data_values, 'dropna') else data_values[~np.isnan(data_values)]
    
    if len(clean_values) == 0:
        return 'continuous'  # 預設為連續型
    
    unique_values = np.unique(clean_values)
    unique_count = len(unique_values)
    total_count = len(clean_values)
    unique_ratio = unique_count / total_count
    
    print(f"  數據類型判斷: 唯一值數量={unique_count}, 總數量={total_count}, 比例={unique_ratio:.3f}")
    
    # 判斷邏輯：
    # 條件1: unique數值種類/總樣本數N < 1/3 且 unique數值種類 < 5
    condition1 = (unique_ratio <= 1/3) and (unique_count <= 5)
    
    # 條件2: 總樣本數N >= 30 且 unique數值種類 <= 10
    condition2 = (total_count >= 30) and (unique_count <= 10)
    
    if condition1 or condition2:
        print(f"    判定為離散型 - 條件1滿足: {condition1}, 條件2滿足: {condition2}")
        return 'discrete'
    else:
        print(f"    判定為連續型 - 條件1滿足: {condition1}, 條件2滿足: {condition2}")
        return 'continuous'

# OOC計算
def ooc_calculator(data, ucl, lcl):
    data_cnt = len(data)
    ooc_cnt = ((data['point_val'] > ucl) | (data['point_val'] < lcl)).sum()
    ooc_ratio = ooc_cnt / data_cnt if data_cnt != 0 else 0
    return data_cnt, ooc_cnt, ooc_ratio


def oos_calculator(data, usl, lsl, characteristic='Nominal'):
    """Count weekly points outside the applicable specification limit(s)."""
    values = pd.to_numeric(data['point_val'], errors='coerce').dropna()
    characteristic = str(characteristic or 'Nominal').strip().lower()
    usl = pd.to_numeric(pd.Series([usl]), errors='coerce').iloc[0]
    lsl = pd.to_numeric(pd.Series([lsl]), errors='coerce').iloc[0]
    valid_usl = pd.notna(usl)
    valid_lsl = pd.notna(lsl)

    if characteristic == 'bigger':
        oos_mask = values < lsl if valid_lsl else pd.Series(False, index=values.index)
    elif characteristic == 'smaller':
        oos_mask = values > usl if valid_usl else pd.Series(False, index=values.index)
    else:
        oos_mask = pd.Series(False, index=values.index)
        if valid_usl:
            oos_mask |= values > usl
        if valid_lsl:
            oos_mask |= values < lsl

    oos_cnt = int(oos_mask.sum())
    data_cnt = len(values)
    oos_ratio = oos_cnt / data_cnt if data_cnt else 0
    return data_cnt, oos_cnt, oos_ratio

# OOC結果檢查
def review_ooc_results(ooc_cnt, ooc_ratio, threshold=0.05):
    return 'HIGHLIGHT' if ooc_ratio > threshold and ooc_cnt > 1 else 'NO_HIGHLIGHT'


def review_3o7d_results(ooc_cnt):
    return 'HIGHLIGHT' if ooc_cnt >= 3 else 'NO_HIGHLIGHT'

# 計算Sticking Rate
def sticking_rate_calculator(baseline_data, weekly_data):
    def get_mode(data):
        return data.mode()[0]

    def get_percentage(data, value):
        return (data == value).sum() / len(data)

    # 如果週資料少於10筆，與基線資料進行合併
    if len(weekly_data) < 10:
        rolling_window_size = 20 if len(baseline_data) > 1000 else 10
        weekly_data = pd.concat([baseline_data.tail(rolling_window_size), weekly_data])

    threshold = 0.7
    baseline_mode = get_mode(baseline_data)
    weekly_mode = get_mode(weekly_data)

    baseline_mode_percentage_in_baseline = get_percentage(baseline_data, baseline_mode)
    baseline_mode_percentage_in_weekly = get_percentage(weekly_data, baseline_mode)
    weekly_mode_percentage_in_baseline = get_percentage(baseline_data, weekly_mode)
    weekly_mode_percentage_in_weekly = get_percentage(weekly_data, weekly_mode)

    baseline_mode_diff = abs(baseline_mode_percentage_in_baseline - baseline_mode_percentage_in_weekly)
    weekly_mode_diff = abs(weekly_mode_percentage_in_baseline - weekly_mode_percentage_in_weekly)

    highlight_needed = (baseline_mode_diff >= threshold) or (weekly_mode_diff >= threshold)
    highlight_status = 'HIGHLIGHT' if highlight_needed else 'NO_HIGHLIGHT'

    return {
        'baseline_mode': baseline_mode,
        'weekly_mode': weekly_mode,
        'baseline_mode_percentage_in_baseline': baseline_mode_percentage_in_baseline,
        'baseline_mode_percentage_in_weekly': baseline_mode_percentage_in_weekly,   
        'weekly_mode_percentage_in_baseline': weekly_mode_percentage_in_baseline,
        'weekly_mode_percentage_in_weekly': weekly_mode_percentage_in_weekly,
        'highlight_status': highlight_status
    }

# 趨勢檢查
def trending(raw_df, weekly_start_date, weekly_end_date, baseline_start_date, baseline_end_date):
    # 時間欄位轉換
    raw_df['point_time'] = pd.to_datetime(raw_df['point_time'])
    weekly_end_date = pd.to_datetime(weekly_end_date)
    baseline_start_date = pd.to_datetime(baseline_start_date)
    baseline_end_date = pd.to_datetime(baseline_end_date)

    # [優化] 預過濾 49 天窗口（7週 × 7天）一次性獲取所有需要的數據
    window_start = weekly_end_date - timedelta(days=48)  # 包含最後一天，所以是48
    weekly_window_df = raw_df[
        (raw_df['point_time'] >= window_start) &
        (raw_df['point_time'] <= weekly_end_date)
    ].copy()
    
    if weekly_window_df.empty:
        return 'NO_HIGHLIGHT'
    
    # [優化] 使用 floor division 計算每個數據點屬於哪一週（相對於 weekly_end_date）
    # week_id = 0 表示最近一週，week_id = 6 表示第7週（最早）
    days_from_end = (weekly_end_date - weekly_window_df['point_time']).dt.days
    weekly_window_df['week_id'] = (days_from_end // 7).clip(upper=6)
    
    # [優化] 一次性分組計算所有週的統計數據
    weekly_grouped = weekly_window_df.groupby('week_id')['point_val'].agg(['median', 'count'])
    
    # [重要] 使用 reindex 確保所有 7 週都存在，即使沒有數據（填充 NaN 和 0）
    weekly_grouped = weekly_grouped.reindex(range(7))  # 預設就是補 NaN
    weekly_grouped['count'] = weekly_grouped['count'].fillna(0)
    
    # 提取列表（保持原始順序：week_id 0 = 最新週）
    weekly_medians = weekly_grouped['median'].tolist()
    weekly_counts = weekly_grouped['count'].fillna(0).astype(int).tolist()

    # 檢查最近幾週的資料點數條件
    def check_weeks_condition(weeks_counts):
        if len(weeks_counts) >= 4 and sum(x >= 10 for x in weeks_counts[:4]) >= 3 and weeks_counts[0] >= 10:
            return 4
        elif len(weeks_counts) >= 5 and sum(x >= 6 for x in weeks_counts[:5]) >= 4 and weeks_counts[0] >= 6:
            return 5
        elif len(weeks_counts) >= 6 and sum(x >= 3 for x in weeks_counts[:6]) >= 5 and weeks_counts[0] >= 3:
            return 6
        elif len(weeks_counts) >= 7 and sum(x >= 1 for x in weeks_counts[:7]) >= 6 and weeks_counts[0] >= 1:
            return 7
        return 0

    num_weeks_to_check = check_weeks_condition(weekly_counts)

    if num_weeks_to_check == 0:
        return 'NO_HIGHLIGHT'

    # 趨勢檢查函式
    def is_trending_up(medians):
        return all(earlier > later for earlier, later in zip(medians, medians[1:]))

    def is_trending_down(medians):
        return all(earlier < later for earlier, later in zip(medians, medians[1:]))

    # 基準區間百分位
    baseline_df = raw_df[
        (raw_df['point_time'] >= baseline_start_date) &
        (raw_df['point_time'] <= baseline_end_date)
    ]
    baseline_values = baseline_df['point_val']

    if baseline_values.empty:
        return 'NO_HIGHLIGHT'

    p95 = np.percentile(baseline_values, 95)
    p05 = np.percentile(baseline_values, 5)

    # 檢查是否上升或下降
    check_medians = [m for m in weekly_medians[:num_weeks_to_check] if not np.isnan(m)]

    if len(check_medians) < 2:
        return 'NO_HIGHLIGHT'  # 資料不夠比趨勢

    if is_trending_up(check_medians) and check_medians[0] > p95:
        return 'HIGHLIGHT'
    elif is_trending_down(check_medians) and check_medians[0] < p05:
        return 'HIGHLIGHT'
    return 'NO_HIGHLIGHT'

# 離散型 OOB 處理函數
def discrete_oob_calculator(base_data, weekly_data, chart_info, raw_df=None, 
                            weekly_start_date=None, weekly_end_date=None, 
                            baseline_start_date=None, baseline_end_date=None):
    print = oob_calc_print
    """
    離散型數據的 OOB 計算方法
    包含修改後的 k-shift、新增的 category_LT_Shift 和 trending
    
    Parameters:
    - base_data: 基線數據字典 (包含 'values', 'cnt', 'mean', 'sigma')
    - weekly_data: 週數據字典 (包含 'values', 'cnt', 'mean', 'sigma')
    - chart_info: 圖表信息
    - raw_df: 原始數據 DataFrame (用於 trending 計算)
    - weekly_start_date: 週開始日期
    - weekly_end_date: 週結束日期
    - baseline_start_date: 基線開始日期
    - baseline_end_date: 基線結束日期

    
    Returns:
    - dict: 包含 OOB 結果的字典
    """
    import numpy as np
    
    print(f"  離散型 OOB 計算: 基線數據點數={base_data['cnt']}, 週數據點數={weekly_data['cnt']}")
    
    results = {
        'HL_P95_shift': 'NO_HIGHLIGHT',
        'HL_P50_shift': 'NO_HIGHLIGHT', 
        'HL_P05_shift': 'NO_HIGHLIGHT',
        'HL_sticking_shift': 'NO_HIGHLIGHT',
        'HL_trending': 'NO_HIGHLIGHT',
        'HL_high_OOC': 'NO_HIGHLIGHT',
        'HL_3O7D': 'NO_HIGHLIGHT',
        'HL_category_LT_shift': 'NO_HIGHLIGHT',  # 新增的離散型專用項目
        'discrete_method': True
    }
    
    try:
        # 1. 使用與連續型相同的 sticking_rate_calculator
        print("  離散型 OOB: 計算 sticking rate...")
        sticking_rate_results = sticking_rate_calculator(
            pd.Series(base_data['values']), 
            pd.Series(weekly_data['values'])
        )
        results['HL_sticking_shift'] = sticking_rate_results.get('highlight_status', 'NO_HIGHLIGHT')
        
        # 2. Trending 計算
        print("  離散型 OOB: 計算 trending...")
        if (raw_df is not None and weekly_start_date is not None and 
            weekly_end_date is not None and baseline_start_date is not None and 
            baseline_end_date is not None):
            trending_result = discrete_trending_calculator(
                raw_df, weekly_start_date, weekly_end_date, 
                baseline_start_date, baseline_end_date
            )
            results['HL_trending'] = trending_result
        else:
            results['HL_trending'] = 'NO_HIGHLIGHT'  # 缺少必要參數時不高亮
        
        # 3. 使用與連續型相同的 high_OOC 檢查
        print("  離散型 OOB: 計算 OOC...")
        weekly_df = pd.DataFrame({'point_val': weekly_data['values']})
        ooc_results = ooc_calculator(weekly_df, chart_info.get('UCL'), chart_info.get('LCL'))
        ooc_highlight = review_ooc_results(ooc_results[1], ooc_results[2])
        results['HL_high_OOC'] = ooc_highlight
        results['HL_3O7D'] = review_3o7d_results(ooc_results[1])
        
        # 4. 修改後的 k-shift 計算（加入 capping rule）
        print("  離散型 OOB: 計算修改後的 K-shift...")
        kshift_results = discrete_kshift_calculator(
            base_data, weekly_data, 
            chart_info.get('Characteristics'), 
            chart_info.get('Resolution'), 
            chart_info.get('UCL'), 
            chart_info.get('LCL'),
            chart_name=chart_info.get('chart_name', chart_info.get('ChartName')),
        )
        results['HL_P95_shift'] = kshift_results.get('P95_shift', 'NO_HIGHLIGHT')
        results['HL_P50_shift'] = kshift_results.get('P50_shift', 'NO_HIGHLIGHT')
        results['HL_P05_shift'] = kshift_results.get('P05_shift', 'NO_HIGHLIGHT')
        
        # 5. 新增的 category_LT_Shift 計算
        print("  離散型 OOB: 計算 category_LT_Shift...")
        category_lt_results = category_lt_shift_calculator(base_data, weekly_data)
        results['HL_category_LT_shift'] = category_lt_results.get('highlight_status', 'NO_HIGHLIGHT')
        
        print(f"  離散型 OOB 計算完成: {results}")
        
    except Exception as e:
        print(f"  離散型 OOB 計算錯誤: {e}")
        import traceback
        traceback.print_exc()
    
    return results

# Legacy discrete trending implementation kept for reference; the optimized definition below overrides it.
def discrete_trending_calculator(raw_df, weekly_start_date, weekly_end_date, baseline_start_date, baseline_end_date):
    print = oob_calc_print
    """
    離散型數據的 trending 計算（移植自原 trending 函數）
    """
    from datetime import timedelta
    import numpy as np
    import pandas as pd
    
    # 時間欄位轉換
    raw_df['point_time'] = pd.to_datetime(raw_df['point_time'])
    weekly_end_date = pd.to_datetime(weekly_end_date)
    baseline_start_date = pd.to_datetime(baseline_start_date)
    baseline_end_date = pd.to_datetime(baseline_end_date)

    # 每週資料的摘要
    weekly_summary = []
    current_end = weekly_end_date
    week_count = 0

    while week_count < 7:
        current_start = current_end - timedelta(days=6)
        week_data = raw_df[
            (raw_df['point_time'] >= current_start) &
            (raw_df['point_time'] <= current_end)
        ]['point_val']

        weekly_summary.append({
            'week_start': current_start,
            'week_end': current_end,
            'median': week_data.median() if not week_data.empty else np.nan,
            'count': len(week_data)
        })

        current_end = current_start - timedelta(days=1)
        week_count += 1

    weekly_data = pd.DataFrame(weekly_summary)

    if weekly_data.empty:
        return 'NO_HIGHLIGHT'

    weekly_medians = weekly_data['median'].tolist()
    weekly_counts = weekly_data['count'].tolist()

    # 檢查最近幾週的資料點數條件
    def check_weeks_condition(weeks_counts):
        if len(weeks_counts) >= 4 and sum(x >= 10 for x in weeks_counts[:4]) >= 3 and weeks_counts[0] >= 10:
            return 4
        elif len(weeks_counts) >= 5 and sum(x >= 6 for x in weeks_counts[:5]) >= 4 and weeks_counts[0] >= 6:
            return 5
        elif len(weeks_counts) >= 6 and sum(x >= 3 for x in weeks_counts[:6]) >= 5 and weeks_counts[0] >= 3:
            return 6
        elif len(weeks_counts) >= 7 and sum(x >= 1 for x in weeks_counts[:7]) >= 6 and weeks_counts[0] >= 1:
            return 7
        return 0

    num_weeks_to_check = check_weeks_condition(weekly_counts)

    if num_weeks_to_check == 0:
        return 'NO_HIGHLIGHT'

    # 趨勢檢查函式
    def is_trending_up(medians):
        return all(earlier > later for earlier, later in zip(medians, medians[1:]))

    def is_trending_down(medians):
        return all(earlier < later for earlier, later in zip(medians, medians[1:]))

    # 基準區間百分位
    baseline_df = raw_df[
        (raw_df['point_time'] >= baseline_start_date) &
        (raw_df['point_time'] <= baseline_end_date)
    ]
    baseline_values = baseline_df['point_val']

    if baseline_values.empty:
        return 'NO_HIGHLIGHT'

    p95 = np.percentile(baseline_values, 95)
    p05 = np.percentile(baseline_values, 5)

    # 檢查是否上升或下降
    check_medians = [m for m in weekly_medians[:num_weeks_to_check] if not np.isnan(m)]

    if len(check_medians) < 2:
        return 'NO_HIGHLIGHT'  # 資料不夠比趨勢

    if is_trending_up(check_medians) and check_medians[0] > p95:
        return 'HIGHLIGHT'
    elif is_trending_down(check_medians) and check_medians[0] < p05:
        return 'HIGHLIGHT'
    return 'NO_HIGHLIGHT'

# 修改後的 K-shift 函數（加入 capping rule）
# Optimized discrete trending override. Later definitions replace earlier ones at import time.
def discrete_trending_calculator(raw_df, weekly_start_date, weekly_end_date, baseline_start_date, baseline_end_date):
    print = oob_calc_print
    import numpy as np
    import pandas as pd

    if raw_df is None or raw_df.empty:
        return 'NO_HIGHLIGHT'

    point_time = pd.to_datetime(raw_df['point_time'])
    point_val = raw_df['point_val']
    weekly_end_date = pd.to_datetime(weekly_end_date)
    baseline_start_date = pd.to_datetime(baseline_start_date)
    baseline_end_date = pd.to_datetime(baseline_end_date)

    days_from_end = (weekly_end_date - point_time).dt.days
    weekly_mask = days_from_end.between(0, 48)
    if not weekly_mask.any():
        return 'NO_HIGHLIGHT'

    weekly_grouped = (
        pd.DataFrame({
            'week_id': (days_from_end[weekly_mask] // 7).clip(lower=0, upper=6).to_numpy(),
            'point_val': point_val[weekly_mask].to_numpy()
        })
        .groupby('week_id')['point_val']
        .agg(['median', 'count'])
        .reindex(range(7))
    )

    weekly_medians = weekly_grouped['median'].tolist()
    weekly_counts = weekly_grouped['count'].fillna(0).astype(int).tolist()

    def check_weeks_condition(weeks_counts):
        if len(weeks_counts) >= 4 and sum(x >= 10 for x in weeks_counts[:4]) >= 3 and weeks_counts[0] >= 10:
            return 4
        if len(weeks_counts) >= 5 and sum(x >= 6 for x in weeks_counts[:5]) >= 4 and weeks_counts[0] >= 6:
            return 5
        if len(weeks_counts) >= 6 and sum(x >= 3 for x in weeks_counts[:6]) >= 5 and weeks_counts[0] >= 3:
            return 6
        if len(weeks_counts) >= 7 and sum(x >= 1 for x in weeks_counts[:7]) >= 6 and weeks_counts[0] >= 1:
            return 7
        return 0

    num_weeks_to_check = check_weeks_condition(weekly_counts)
    if num_weeks_to_check == 0:
        return 'NO_HIGHLIGHT'

    def is_trending_up(medians):
        return all(earlier > later for earlier, later in zip(medians, medians[1:]))

    def is_trending_down(medians):
        return all(earlier < later for earlier, later in zip(medians, medians[1:]))

    baseline_mask = (point_time >= baseline_start_date) & (point_time <= baseline_end_date)
    baseline_values = point_val[baseline_mask]
    if baseline_values.empty:
        return 'NO_HIGHLIGHT'

    p95 = np.percentile(baseline_values, 95)
    p05 = np.percentile(baseline_values, 5)
    check_medians = [m for m in weekly_medians[:num_weeks_to_check] if not np.isnan(m)]

    if len(check_medians) < 2:
        return 'NO_HIGHLIGHT'

    if is_trending_up(check_medians) and check_medians[0] > p95:
        return 'HIGHLIGHT'
    if is_trending_down(check_medians) and check_medians[0] < p05:
        return 'HIGHLIGHT'
    return 'NO_HIGHLIGHT'


def discrete_kshift_calculator(base_data, weekly_data, characteristic, resolution, ucl, lcl,
                               chart_name=None):
    print = oob_calc_print
    """
    離散型數據的 K-shift 計算，加入 capping rule
    
    Capping rule: 如果當周點數<=10 且 當周P95/P50/P05沒有超過 baseline的P05和P95範圍外，就不HL
    """
    import numpy as np
    
    print("  discrete_kshift: 開始計算離散型 K-shift")
    
    # 先使用原本的 kshift_sigma_ratio_calculator 獲取結果
    kshift_results = kshift_sigma_ratio_calculator(
        base_data, weekly_data, characteristic, resolution, ucl, lcl,
        chart_name=chart_name,
    )
    
    weekly_cnt = weekly_data['cnt']
    print(f"  discrete_kshift: 當周點數 = {weekly_cnt}")
    
    # 應用 capping rule
    if weekly_cnt <= 10:
        print("  discrete_kshift: 當周點數 <= 10，檢查 capping rule")
        
        try:
            # 計算當周和基線的百分位數
            weekly_percentiles = get_percentiles(weekly_data['values'])
            base_percentiles = get_percentiles(base_data['values'])
            
            weekly_p95 = weekly_percentiles.get('P95')
            weekly_p50 = weekly_percentiles.get('P50') 
            weekly_p05 = weekly_percentiles.get('P05')
            base_p95 = base_percentiles.get('P95')
            base_p05 = base_percentiles.get('P05')
            
            print(f"  discrete_kshift: 當周百分位數 - P95:{weekly_p95}, P50:{weekly_p50}, P05:{weekly_p05}")
            print(f"  discrete_kshift: 基線範圍 - P05:{base_p05}, P95:{base_p95}")
            
            # 檢查當周百分位數是否都在基線 P05-P95 範圍內
            if (not pd.isna(weekly_p95) and not pd.isna(base_p05) and not pd.isna(base_p95) and
                not pd.isna(weekly_p50) and not pd.isna(weekly_p05)):
                
                p95_in_range = base_p05 <= weekly_p95 <= base_p95
                p50_in_range = base_p05 <= weekly_p50 <= base_p95  
                p05_in_range = base_p05 <= weekly_p05 <= base_p95
                
                print(f"  discrete_kshift: 範圍檢查 - P95 in range:{p95_in_range}, P50 in range:{p50_in_range}, P05 in range:{p05_in_range}")
                
                if p95_in_range and p50_in_range and p05_in_range:
                    print("  discrete_kshift: Capping rule 觸發 - 所有百分位數都在基線範圍內，設為 NO_HIGHLIGHT")
                    kshift_results['P95_shift'] = 'NO_HIGHLIGHT'
                    kshift_results['P50_shift'] = 'NO_HIGHLIGHT' 
                    kshift_results['P05_shift'] = 'NO_HIGHLIGHT'
                else:
                    print("  discrete_kshift: 有百分位數超出基線範圍，維持原始 K-shift 結果")
            else:
                print("  discrete_kshift: 百分位數計算有 NaN 值，維持原始 K-shift 結果")
                
        except Exception as e:
            print(f"  discrete_kshift: Capping rule 檢查時發生錯誤: {e}")
            # 發生錯誤時維持原始結果
    else:
        print("  discrete_kshift: 當周點數 > 10，不適用 capping rule")
    
    print(f"  discrete_kshift: 最終結果 - P95:{kshift_results.get('P95_shift')}, P50:{kshift_results.get('P50_shift')}, P05:{kshift_results.get('P05_shift')}")
    
    return kshift_results

# 新的 category_LT_Shift 函數
def category_lt_shift_calculator(base_data, weekly_data, threshold=0.7):
    print = oob_calc_print
    """
    計算 category_LT_Shift
    
    邏輯：
    1. 當周<20則rolling to 20筆
    2. 拿當周data範圍去對應baseline同樣data範圍
    3. 檢查data所佔比例是否超過70%
    
    Parameters:
    - base_data: 基線數據字典
    - weekly_data: 週數據字典  
    - threshold: 佔比差異閾值，預設0.7 (70%)
    
    Returns:
    - dict: 包含highlight_status的結果字典
    """
    import numpy as np
    import pandas as pd
    
    print("  category_LT_shift: 開始計算")
    
    result = {
        'highlight_status': 'NO_HIGHLIGHT',
        'weekly_range': None,
        'baseline_ratio_in_range': None,
        'weekly_ratio_in_range': None, 
        'ratio_diff': None
    }
    
    try:
        weekly_values = weekly_data['values'].copy()
        base_values = base_data['values'].copy()
        
        print(f"  category_LT_shift: 原始當周點數 = {len(weekly_values)}")
        
        # 1. 如果當周 < 20 則 rolling to 20筆
        if len(weekly_values) < 20:
            print(f"  category_LT_shift: 當周點數 < 20，rolling 到 20 筆")
            
            # 需要從基線數據中補充
            needed_points = 20 - len(weekly_values)
            if len(base_values) >= needed_points:
                # 取基線最後的點來補充
                additional_points = base_values[-needed_points:]
                weekly_values = np.concatenate([additional_points, weekly_values])
                print(f"  category_LT_shift: 補充後當周點數 = {len(weekly_values)}")
            else:
                print(f"  category_LT_shift: 基線數據不足以補充到20筆，使用現有數據")
                weekly_values = np.concatenate([base_values, weekly_values])
        
        # 2. 計算當周數據範圍
        weekly_min = np.min(weekly_values)
        weekly_max = np.max(weekly_values)
        result['weekly_range'] = (weekly_min, weekly_max)
        
        print(f"  category_LT_shift: 當周數據範圍 = [{weekly_min:.3f}, {weekly_max:.3f}]")
        
        # 3. 計算基線數據在此範圍內的比例
        baseline_in_range = base_values[(base_values >= weekly_min) & (base_values <= weekly_max)]
        baseline_ratio = len(baseline_in_range) / len(base_values) if len(base_values) > 0 else 0
        result['baseline_ratio_in_range'] = baseline_ratio
        
        # 4. 計算當周數據在此範圍內的比例（應該是100%，因為就是用當周數據定義的範圍）
        weekly_ratio = 1
        result['weekly_ratio_in_range'] = weekly_ratio
        
        # 5. 計算比例差異
        ratio_diff = abs(weekly_ratio - baseline_ratio)
        result['ratio_diff'] = ratio_diff
        
        print(f"  category_LT_shift: 基線在範圍內比例 = {baseline_ratio:.3f}")
        print(f"  category_LT_shift: 當周在範圍內比例 = {weekly_ratio:.3f}")
        print(f"  category_LT_shift: 比例差異 = {ratio_diff:.3f}")
        
        # 6. 判斷是否需要高亮
        if ratio_diff > threshold:
            result['highlight_status'] = 'HIGHLIGHT'
            print(f"  category_LT_shift: 比例差異 {ratio_diff:.3f} > {threshold}，需要 HIGHLIGHT")
        else:
            result['highlight_status'] = 'NO_HIGHLIGHT' 
            print(f"  category_LT_shift: 比例差異 {ratio_diff:.3f} <= {threshold}，NO_HIGHLIGHT")
            
    except Exception as e:
        print(f"  category_LT_shift: 計算時發生錯誤: {e}")
        import traceback
        traceback.print_exc()
        result['highlight_status'] = 'NO_HIGHLIGHT'
    
    return result


def default_by_tool_median_shift_result(reason='N/A'):
    return {
        'HL_by_tool_shift': 'NO_HIGHLIGHT',
        'by_tool_median_shift_display': reason,
        'by_tool_median_shift_max_tool': 'N/A',
        'by_tool_median_shift_max_diff': np.nan,
        'by_tool_median_shift_max_k': np.nan,
        'by_tool_median_shift_tool_count': 0,
        'by_tool_median_shift_top_tools': 'N/A',
        'by_tool_median_shift_top_count': 0,
        'by_tool_eligible_count': 0,
        'by_tool_shift_diagnostics': reason,
        'by_tool_median_shift_all_tools_json': '[]',
    }


def _build_by_tool_median_shift_cache_key(chart_info, baseline_data, eligible_tools, min_points, fallback_deno):
    chart_id = str(chart_info.get('ChartID', chart_info.get('chart_ID', 'N/A')))
    group_name = str(chart_info.get('group_name', chart_info.get('GroupName', 'N/A')))
    chart_name = str(chart_info.get('chart_name', chart_info.get('ChartName', 'N/A')))
    fallback_key = None if pd.isna(fallback_deno) else round(float(fallback_deno), 12)
    row_count = int(len(baseline_data))

    if 'point_time' in baseline_data.columns and not baseline_data.empty:
        point_times = baseline_data['point_time']
        if pd.api.types.is_datetime64_any_dtype(point_times):
            baseline_start = point_times.min()
            baseline_end = point_times.max()
        else:
            baseline_start = None
            baseline_end = None
    else:
        baseline_start = None
        baseline_end = None

    return (
        chart_id,
        group_name,
        chart_name,
        baseline_start.isoformat() if pd.notna(baseline_start) else None,
        baseline_end.isoformat() if pd.notna(baseline_end) else None,
        row_count,
        tuple(sorted(str(tool) for tool in eligible_tools)),
        int(min_points),
        fallback_key,
    )


def by_tool_median_shift_calculator(raw_df, baseline_data, weekly_data, chart_info, min_points=None):
    """Evaluate only the current production By-Tool OOB rule.

    ``HL_by_tool_shift`` is the v2 result. Weekly 1-4 borrows the latest Tool
    Baseline points until it reaches 5; at least 10 Baseline points must remain
    after borrowing. The Whole Baseline exemption is then applied.
    ``min_points`` is retained only for call compatibility; the approved
    rolling and remaining-Baseline limits are fixed.
    """
    result = default_by_tool_median_shift_result('N/A')
    try:
        if chart_info is None:
            chart_info = {}
        if weekly_data is None or weekly_data.empty:
            return default_by_tool_median_shift_result('No weekly data')
        if baseline_data is None or baseline_data.empty:
            return default_by_tool_median_shift_result('No baseline data')
        if 'Matching' not in weekly_data.columns or 'Matching' not in baseline_data.columns:
            return default_by_tool_median_shift_result('No Matching column')
        detail = evaluate_by_tool_new_rules(
            baseline_data, weekly_data, chart_info, kshift_sigma_ratio_calculator
        )
        if detail.empty:
            return default_by_tool_median_shift_result('No valid By Tool data')

        percentile_order = ('P95', 'P50', 'P05')
        tool_records = []
        for _, row in detail.iterrows():
            k_values = {p: pd.to_numeric(row.get(f'{p} K'), errors='coerce') for p in percentile_order}
            diffs = {
                p: abs(float(row.get(f'Weekly {p}', np.nan)) - float(row.get(f'Baseline {p}', np.nan)))
                for p in percentile_order
            }
            valid_k = [(p, float(k)) for p, k in k_values.items() if pd.notna(k) and np.isfinite(k)]
            peak_percentile, peak_k = max(valid_k, key=lambda item: item[1]) if valid_k else ('P50', np.nan)
            peak_diff = diffs.get(peak_percentile, np.nan)
            triggered_rules = [f'{p}_shift' for p in percentile_order if row.get(f'{p} HL') == 'HIGHLIGHT']
            tool_records.append({
                'tool': str(row['Tool']),
                'weekly_median': round(float(row.get('Weekly P50', np.nan)), 8),
                'baseline_median': round(float(row.get('Baseline P50', np.nan)), 8),
                'weekly_count': int(row['Weekly Count']),
                'baseline_count': int(row['Baseline Count']),
                'rolling_used': bool(row.get('Rolling Used', False)),
                'rolling_points_borrowed': int(row.get('Rolling Points Borrowed', 0)),
                'calculation_weekly_count': int(row.get('Calculation Weekly Count', row['Weekly Count'])),
                'calculation_baseline_count': int(row.get('Calculation Baseline Count', row['Baseline Count'])),
                'eligible': bool(row['Eligible']),
                'highlight': row['Highlight'] == 'HIGHLIGHT',
                'triggered_rules': triggered_rules,
                'rule_formulas': row.get('Rule Formulas', {}),
                'exemption_reasons': row.get('Exemption Reasons', ''),
                'k_gt_5_kept_rules': [v for v in str(row.get('K > 5 Kept Rules', '')).split(', ') if v],
                'alarm_k_threshold': row.get('K Alarm Threshold', 2.0),
                'peer_gate_bypass_k_threshold': row.get('K Peer Bypass Threshold', 5.0),
                'whole_baseline_count': int(row.get('Whole Baseline Count', 0)),
                'whole_baseline_p95': row.get('Whole Baseline P95'),
                'whole_baseline_p05': row.get('Whole Baseline P05'),
                'diff': round(float(peak_diff), 8) if pd.notna(peak_diff) else None,
                'k': round(float(peak_k), 4) if pd.notna(peak_k) else None,
                'max_percentile': peak_percentile,
                'p95_diff': round(float(diffs['P95']), 8) if pd.notna(diffs['P95']) else None,
                'p50_diff': round(float(diffs['P50']), 8) if pd.notna(diffs['P50']) else None,
                'p05_diff': round(float(diffs['P05']), 8) if pd.notna(diffs['P05']) else None,
                'p95_k': round(float(k_values['P95']), 4) if pd.notna(k_values['P95']) else None,
                'p50_k': round(float(k_values['P50']), 4) if pd.notna(k_values['P50']) else None,
                'p05_k': round(float(k_values['P05']), 4) if pd.notna(k_values['P05']) else None,
                'p95_shift': row.get('P95 HL'),
                'p50_shift': row.get('P50 HL'),
                'p05_shift': row.get('P05 HL'),
                'p95_no_alarm_reason': row.get('P95 No Alarm Reason', ''),
                'p50_no_alarm_reason': row.get('P50 No Alarm Reason', ''),
                'p05_no_alarm_reason': row.get('P05 No Alarm Reason', ''),
            })

        tool_records.sort(key=lambda item: (
            -(item['k'] if item['k'] is not None else -np.inf),
            -item['weekly_count'], -item['baseline_count'], item['tool']
        ))
        valid_records = [item for item in tool_records if item['k'] is not None]
        max_record = valid_records[0] if valid_records else tool_records[0]
        max_tool = max_record['tool']
        max_diff = max_record['diff'] if max_record['diff'] is not None else np.nan
        max_k = max_record['k'] if max_record['k'] is not None else np.nan

        shifted_records = [item for item in tool_records if item['highlight']]
        def triggered_rule_text(item):
            parts = []
            formulas = item.get('rule_formulas', {})
            for rule_id in item['triggered_rules']:
                slot = rule_id.removesuffix('_shift')
                formula = formulas.get(slot) if isinstance(formulas, dict) else None
                parts.append(f"{rule_id}[{formula}]" if formula else rule_id)
            return '+'.join(parts)

        top_tools = ', '.join(
            f"{item['tool']}({triggered_rule_text(item)}, K={item['k']:.2f}, Diff={item['diff']:.6g})"
            for item in shifted_records
        ) if shifted_records else 'N/A'
        all_tools_json = json.dumps(tool_records, ensure_ascii=False)

        display_top = '/'.join(item['tool'] for item in shifted_records) if shifted_records else 'N/A'
        display = f"Top={display_top}, Shifted={len(shifted_records)}, Eligible={sum(item['eligible'] for item in tool_records)}"
        highlight = 'HIGHLIGHT' if shifted_records else 'NO_HIGHLIGHT'
        diagnostic_lines = []
        for item in tool_records:
            rule_statuses = []
            for percentile in percentile_order:
                if item.get(f'{percentile.lower()}_shift') == 'HIGHLIGHT':
                    status = 'ALARM'
                else:
                    status = item.get(f'{percentile.lower()}_no_alarm_reason') or 'NO ALARM'
                rule_statuses.append(f"{percentile}: {status}")
            diagnostic_lines.append(f"{item['tool']} | " + '; '.join(rule_statuses))
        diagnostics = '\n'.join(diagnostic_lines) if diagnostic_lines else 'N/A'
        result.update({
            'HL_by_tool_shift': highlight,
            'by_tool_median_shift_display': display,
            'by_tool_median_shift_max_tool': max_tool,
            'by_tool_median_shift_max_diff': max_diff,
            'by_tool_median_shift_max_k': max_k,
            'by_tool_median_shift_tool_count': int(len(tool_records)),
            'by_tool_median_shift_top_tools': top_tools,
            'by_tool_median_shift_top_count': int(len(shifted_records)),
            'by_tool_eligible_count': int(sum(item['eligible'] for item in tool_records)),
            'by_tool_shift_diagnostics': diagnostics,
            'by_tool_median_shift_all_tools_json': all_tools_json,
        })
        return result
    except Exception as e:
        print(f"  by_tool_median_shift_calculator error: {e}")
        traceback.print_exc()
        return default_by_tool_median_shift_result('Error')


def process_single_chart(chart_info, raw_df, initial_baseline_start_date, baseline_end_date, weekly_start_date, weekly_end_date):
    print = oob_calc_print
    print("--- 進入外部 process_single_chart 函數 ---")
    print(f"  接收到的 raw_df shape: {raw_df.shape}")
    print(f"  週數據範圍: {weekly_start_date} 至 {weekly_end_date}")
    print(f"  可用基線數據範圍: {initial_baseline_start_date} 至 {baseline_end_date}")

    if raw_df is None or raw_df.empty:
        print("  raw_df 是空的或 None, 返回 None")
        return None

    try:
        print("  正在篩選週數據...")
        weekly_data = raw_df[(raw_df['point_time'] >= weekly_start_date) & (raw_df['point_time'] <= weekly_end_date)].copy() # Use copy()
        print(f"  篩選後 weekly_data shape: {weekly_data.shape}")

        if weekly_data.empty:
             print(f'未找到週數據, GroupName: {chart_info.get("group_name", "N/A")}, ChartName: {chart_info.get("chart_name", "N/A")}, 返回 None')
             return None

        # 依序嘗試 1、3、6 個月；1/3 個月滿 200 筆即採用，否則以 6 個月為 fallback。
        actual_baseline_start_date, baseline_data, baseline_months = select_baseline_window(
            raw_df, baseline_end_date
        )
        print(
            f"  使用 {baseline_months} 個月 baseline：{len(baseline_data)} 點，"
            f"範圍 {actual_baseline_start_date} 至 {baseline_end_date}"
        )

        baseline_insufficient = False


        # === 修改：基線為空時仍然繼續處理 ===
        baseline_empty = baseline_data.empty
        if baseline_empty:
             print(f'基線數據為空，但仍繼續處理 WE Rule 和圖表生成, GroupName: {chart_info.get("group_name", "N/A")}, ChartName: {chart_info.get("chart_name", "N/A")}')
             baseline_insufficient = True

        # --- 基線數據範圍選擇邏輯結束 ---


        # 計算統計數據（週數據與基線數據）
        def calculate_statistics(data):
             # 新增檢查，避免對只有一個點的數據計算標準差產生 NaN (ddof=1 時)
             if data.shape[0] <= 1:
                  sigma = 0.0 if data.shape[0] == 1 else 0.0 # 單點或零點標準差視為 0
             else:
                  sigma = data['point_val'].std() # ddof=1 是 pandas 預設，計算樣本標準差

             # 如果 sigma 是 NaN (例如，所有值都相同，但數據點多於 1 且少於某個閾值，或計算出問題)
             if np.isnan(sigma):
                 print(f"  calculate_statistics 警告: 計算 sigma 得到 NaN. Data shape: {data.shape}")
                 sigma = 0.0 # 將無效的標準差視為 0

             return {
                 'values': data['point_val'].values,
                 'cnt': data.shape[0],
                 'mean': data['point_val'].mean(),
                 'sigma': sigma # 使用處理過的 sigma
                 }

        print("  正在計算週數據統計...")
        weekly_data_dict = calculate_statistics(weekly_data)
        print(f"  週數據統計結果 (部分): cnt={weekly_data_dict['cnt']}, mean={weekly_data_dict['mean']}, sigma={weekly_data_dict['sigma']}")


        # IMPORTANT: 這裡的 baseline_data_dict 現在是使用 *實際確定* 的基線範圍數據計算的
        print("  正在計算基線數據統計...")
        baseline_data_dict = calculate_statistics(baseline_data) if not baseline_empty else None
        if baseline_data_dict is not None:
            print(f"  基線數據統計結果 (部分): cnt={baseline_data_dict['cnt']}, mean={baseline_data_dict['mean']}, sigma={baseline_data_dict['sigma']}")
        else:
            print("  基線數據為空，跳過基線統計輸出")

        # 確保基線統計數據的標準差不會導致後續計算問題
        if baseline_data_dict and 'sigma' in baseline_data_dict and (baseline_data_dict['sigma'] == 0 or np.isnan(baseline_data_dict['sigma'])):
             print("  警告: 基線標準差為零或無效，可能影響 K 值計算和需要標準差的其他指標。")
             # 您可以選擇在這裡返回 None，或讓後續函數自行處理 NaN/inf

        print("  正在呼叫 kshift_sigma_ratio_calculator...")
        # 傳入使用實際基線範圍計算出的 baseline_data_dict
        # kshift_sigma_ratio_calculator 需要處理 sigma=0 或其他分母為 0 的情況 (已在 safe_division 中處理)
        if not baseline_insufficient and not baseline_empty:
            kshift_results = kshift_sigma_ratio_calculator(
                baseline_data_dict,
                weekly_data_dict,
                chart_info.get('Characteristics'),
                chart_info.get('Resolution'),
                chart_info.get('UCL'),
                chart_info.get('LCL'),
                chart_name=chart_info.get('chart_name', chart_info.get('ChartName')),
            )
        else:
            kshift_results = {'P95_shift': 'NO_HIGHLIGHT', 'P50_shift': 'NO_HIGHLIGHT', 'P05_shift': 'NO_HIGHLIGHT'}

        print(f"  kshift_sigma_ratio_calculator 返回: {kshift_results}")

        print("  正在呼叫 ooc_calculator...")
        # ooc_calculator 使用週數據計算 OOC 點數
        ooc_results = ooc_calculator(weekly_data, chart_info.get('UCL'), chart_info.get('LCL')) # 使用 .get 防止 key 錯誤
        oos_results = oos_calculator(
            weekly_data, chart_info.get('USL'), chart_info.get('LSL'),
            chart_info.get('Characteristics', 'Nominal')
        )
        print(f"  ooc_calculator 返回: {ooc_results}")

        print("  正在呼叫 review_ooc_results...")
        ooc_highlight = review_ooc_results(ooc_results[1], ooc_results[2]) # 注意 ooc_results[1] 是 ooc_cnt, ooc_results[2] 是 ooc_points
        three_o7d_highlight = review_3o7d_results(ooc_results[1])
        print(f"  review_ooc_results 返回: {ooc_highlight}")
        print(f"  review_3o7d_results 返回: {three_o7d_highlight}")

        print("  正在呼叫 sticking_rate_calculator...")
        # sticking_rate_calculator 需要週數據和基線數據的 Series
        # IMPORTANT: 這裡傳入的 baseline_data['point_val'] 是使用 *實際確定* 的基線範圍數據
        sticking_rate_results = sticking_rate_calculator(baseline_data['point_val'], weekly_data['point_val']) if not baseline_insufficient and not baseline_empty else {'highlight_status': 'NO_HIGHLIGHT'}
        print(f"  sticking_rate_calculator 返回: {sticking_rate_results}")

        print("  正在呼叫 trending...")
        # trending 也需要使用實際確定後的基線範圍
        trending_results = trending(raw_df, weekly_start_date, weekly_end_date, actual_baseline_start_date, baseline_end_date) if not baseline_insufficient and not baseline_empty else 'NO_HIGHLIGHT'
        print(f"  trending 返回: {trending_results}")

        print("  正在呼叫 record_high_low_calculator...")
        # DEBUG: 輸出時間範圍信息
        print(f"  DEBUG: 基線時間範圍 - 從 {actual_baseline_start_date} 到 {baseline_end_date}")
        print(f"  DEBUG: 當週時間範圍 - 從 {weekly_start_date} 到 {weekly_end_date}")
        print(f"  DEBUG: 基線結束與當週開始間隔 = {weekly_start_date - baseline_end_date}")
        # 計算當週數據是否創下歷史新高或新低
        record_results = record_high_low_calculator(weekly_data['point_val'].values, baseline_data['point_val'].values) if not baseline_insufficient and not baseline_empty else {
            'highlight_status': 'NO_HIGHLIGHT',
            'record_high': False,
            'record_low': False,
            'record_high_count': 0,
            'record_low_count': 0,
            'record_high_low_count': 0,
            'record_high_low_risk': 'NONE',
            'record_high_low_display': 'None (High=0, Low=0, Total=0)'
        }
        print(f"  record_high_low_calculator 返回: {record_results}")

        # 判斷是否需要 highlight (任何一個子指標需要高亮，則總體高亮)
        if chart_info.get('run_by_tool_median_shift', False):
            by_tool_median_results = by_tool_median_shift_calculator(
                raw_df, baseline_data, weekly_data, chart_info
            ) if not baseline_insufficient and not baseline_empty else default_by_tool_median_shift_result('No valid baseline')
        else:
            by_tool_median_results = default_by_tool_median_shift_result('Disabled')
        print(f"  by_tool_median_shift_calculator result: {by_tool_median_results}")

        highlight_status = 'HIGHLIGHT' if (
             kshift_results.get('P95_shift') == 'HIGHLIGHT' or
             kshift_results.get('P50_shift') == 'HIGHLIGHT' or
             kshift_results.get('P05_shift') == 'HIGHLIGHT' or
             sticking_rate_results.get('highlight_status') == 'HIGHLIGHT' or
             trending_results == 'HIGHLIGHT' or
             ooc_highlight == 'HIGHLIGHT' or # 應該也要考慮 ooc_highlight
             three_o7d_highlight == 'HIGHLIGHT' or
             by_tool_median_results.get(
                 'HL_by_tool_shift',
                 by_tool_median_results.get('HL_by_tool_median_shift')
             ) == 'HIGHLIGHT' or
             record_results.get('highlight_status') == 'HIGHLIGHT' # 新增 record high/low 判斷
        ) else 'NO_HIGHLIGHT'
        print(f"  計算出的 highlight_status: {highlight_status}")


        # 組織結果
        # 注意使用 .get(key, default_value) 來安全存取字典鍵，防止 KeyError
        result = {
            'data_cnt': ooc_results[0], # 週數據點數
            'ooc_cnt': ooc_results[1], # 週數據 OOC 點數
            'oos_cnt': oos_results[1], # 週數據 OOS 點數
            'WE_Rule': '', # 這個欄位在 GUI 類的 build_result 中填充
            'OOB_Rule': '' if not baseline_empty else 'N/A - No Baseline', # 基線為空時標記
            'HL_P95_shift': kshift_results.get('P95_shift', 'N/A'), # 使用 get 並提供預設值，避免 key 錯誤
            'HL_P50_shift': kshift_results.get('P50_shift', 'N/A'),
            'HL_P05_shift': kshift_results.get('P05_shift', 'N/A'),
            'HL_sticking_shift': sticking_rate_results.get('highlight_status', 'N/A'),
            'HL_trending': trending_results, # trending_results 本身就是 HIGHLIGHT/NO_HIGHLIGHT
            'HL_high_OOC': ooc_highlight, # ooc_highlight 本身就是 HIGHLIGHT/NO_HIGHLIGHT
            'HL_OOS': 'HIGHLIGHT' if oos_results[1] > 0 else 'NO_HIGHLIGHT',
            'HL_3O7D': three_o7d_highlight,
            'HL_by_tool_shift': by_tool_median_results.get(
                'HL_by_tool_shift',
                by_tool_median_results.get('HL_by_tool_median_shift', 'NO_HIGHLIGHT')
            ),
            'HL_record_high_low': record_results.get('highlight_status', 'N/A'), # 新增 record high/low 欄位
            'record_high': record_results.get('record_high', False), # 是否創新高
            'record_low': record_results.get('record_low', False), # 是否創新低
            'Material_no': chart_info.get('material_no', 'N/A'),
            'record_high_count': record_results.get('record_high_count', 0),
            'record_low_count': record_results.get('record_low_count', 0),
            'record_high_low_count': record_results.get('record_high_low_count', 0),
            'record_high_low_risk': record_results.get('record_high_low_risk', 'NONE'),
            'record_high_low_display': record_results.get('record_high_low_display', 'None (High=0, Low=0, Total=0)'),
            'by_tool_median_shift_display': by_tool_median_results.get('by_tool_median_shift_display', 'N/A'),
            'by_tool_median_shift_max_tool': by_tool_median_results.get('by_tool_median_shift_max_tool', 'N/A'),
            'by_tool_median_shift_max_diff': by_tool_median_results.get('by_tool_median_shift_max_diff', np.nan),
            'by_tool_median_shift_max_k': by_tool_median_results.get('by_tool_median_shift_max_k', np.nan),
            'by_tool_median_shift_tool_count': by_tool_median_results.get('by_tool_median_shift_tool_count', 0),
            'by_tool_median_shift_top_tools': by_tool_median_results.get('by_tool_median_shift_top_tools', 'N/A'),
            'by_tool_median_shift_top_count': by_tool_median_results.get('by_tool_median_shift_top_count', 0),
            'by_tool_eligible_count': by_tool_median_results.get('by_tool_eligible_count', 0),
            'by_tool_shift_diagnostics': by_tool_median_results.get('by_tool_shift_diagnostics', 'N/A'),
            'by_tool_median_shift_all_tools_json': by_tool_median_results.get('by_tool_median_shift_all_tools_json', '[]'),
            'group_name': chart_info.get('group_name', 'N/A'),
            'chart_name': chart_info.get('chart_name', 'N/A'),
            'chart_ID': chart_info.get('ChartID', 'N/A'),
            'Characteristics': chart_info.get('Characteristics', 'N/A'),
            'USL': chart_info.get('USL', 'N/A'),
            'LSL': chart_info.get('LSL', 'N/A'),
            'UCL': chart_info.get('UCL', 'N/A'),
            'LCL': chart_info.get('LCL', 'N/A'),
            'Target': chart_info.get('Target', 'N/A'),
            'Resolution': chart_info.get('Resolution', 'N/A'),
            'baseline_insufficient': baseline_insufficient,  # 新增標記，供後續使用
            'baseline_empty': baseline_empty,  # 新增標記，記錄基線是否為空
            'baseline_months': baseline_months,
            'baseline_data_count': len(baseline_data),
            'baseline_start_date': actual_baseline_start_date,
            'baseline_end_date': baseline_end_date
        }
        print("--- 外部 process_single_chart 函數成功退出 ---")
        return result

    except Exception as e:
        # 在外部函數中捕獲異常並印出 traceback
        print(f'處理圖表時出錯 (外部函數) {chart_info.get("group_name", "N/A")} - {chart_info.get("chart_name", "N/A")}: {e}')
        traceback.print_exc()
        return None

def calculate_sigma(UCL, LCL, mean):
    """
    計算 sigma_upper 和 sigma_lower
    如果 UCL/LCL/mean 任一為 None 或 NaN，返回 (NaN, NaN)
    """
    import pandas as pd
    import numpy as np
    
    # 檢查參數有效性
    if pd.isna(UCL) or UCL is None or pd.isna(LCL) or LCL is None or pd.isna(mean) or mean is None:
        print("  [Warning] calculate_sigma: UCL/LCL/Target 有缺失，返回 NaN")
        return np.nan, np.nan
    
    try:
        sigma_upper = (UCL - mean) / 3
        sigma_lower = (mean - LCL) / 3
        return sigma_upper, sigma_lower
    except (TypeError, ValueError) as e:
        print(f"  [Warning] calculate_sigma: 計算失敗 - {e}")
        return np.nan, np.nan

def check_rules(raw_df, chart_info):
    import pandas as pd
    import numpy as np
    
    mean = chart_info.get('Target')
    UCL = chart_info.get('UCL')
    LCL = chart_info.get('LCL')
    characteristics = chart_info['Characteristics']
    
    # 計算 sigma（可能返回 NaN）
    sigma_upper, sigma_lower = calculate_sigma(UCL, LCL, mean)
    
    # 檢查 sigma 是否有效
    sigma_valid = not pd.isna(sigma_upper) and not pd.isna(sigma_lower) and not pd.isna(mean)
    
    if sigma_valid:
        UWL = mean + 2 * sigma_upper
        LWL = mean - 2 * sigma_lower
    else:
        UWL = np.nan
        LWL = np.nan
        print("  [Warning] check_rules: Sigma 無效，WE2-WE10 將設為 False")

    rules = {
        "WE2": False,
        "WE3": False,
        "WE4": False,
        "WE6": False,
        "WE7": False,
        "WE8": False,
        "WE9": False,
        "WE10": False,
        "CU1": False,
        "CU2": False
    }

    # WE1/WE5: 只需要 UCL/LCL，不依賴 sigma
    if not pd.isna(UCL) and UCL is not None:
        rules["WE1"] = raw_df['point_val'].iloc[-1] > UCL
    
    if not pd.isna(LCL) and LCL is not None:
        rules["WE5"] = raw_df['point_val'].iloc[-1] < LCL
    
    # CU1/CU2: 趨勢規則，不依賴 sigma
    if chart_info.get('CU1', 'N') == 'Y' and len(raw_df) >= 7:
        tail_7 = raw_df['point_val'].tail(7)
        diffs = tail_7.diff().dropna()
        rules["CU1"] = (diffs > 0).all()
    
    if chart_info.get('CU2', 'N') == 'Y' and len(raw_df) >= 7:
        tail_7 = raw_df['point_val'].tail(7)
        diffs = tail_7.diff().dropna()
        rules["CU2"] = (diffs < 0).all()

    # WE2-WE10 需要 sigma 有效才能判斷
    if not sigma_valid:
        return rules  # Sigma 無效，直接返回（WE2-WE10 保持 False，但 WE1/WE5/CU1/CU2 已判斷）
    
    if chart_info.get('WE2', 'N') == 'Y' and len(raw_df) >= 3:
        rules["WE2"] = (raw_df['point_val'].tail(3) > UWL).sum() >= 2 if characteristics not in ['Bigger', 'Smaller', 'Sigma'] else False
    if chart_info.get('WE3', 'N') == 'Y' and len(raw_df) >= 5:
        threshold = mean + sigma_upper  # 修正：使用標準的 1σ 線
        rules["WE3"] = (raw_df['point_val'].tail(5) > threshold).sum() >= 4
    if chart_info.get('WE4', 'N') == 'Y' and len(raw_df) >= 8:
        rules["WE4"] = (raw_df['point_val'].tail(8) > mean).all()
    if chart_info.get('WE6', 'N') == 'Y' and len(raw_df) >= 3:
        rules["WE6"] = (raw_df['point_val'].tail(3) < LWL).sum() >= 2 if characteristics not in ['Bigger', 'Smaller', 'Sigma'] else False
    if chart_info.get('WE7', 'N') == 'Y' and len(raw_df) >= 5:
        threshold = mean - sigma_lower  # 修正：使用標準的 1σ 線
        rules["WE7"] = (raw_df['point_val'].tail(5) < threshold).sum() >= 4
    if chart_info.get('WE8', 'N') == 'Y' and len(raw_df) >= 8:
        rules["WE8"] = (raw_df['point_val'].tail(8) < mean).all()
    if chart_info.get('WE9', 'N') == 'Y' and len(raw_df) >= 15:
        # 取得最後 15 筆資料
        tail_points = raw_df['point_val'].tail(15)
        
        # 如果所有資料點報定值（唯一值數量為 1），則直接返回 False
        if tail_points.nunique() == 1:  # 檢查唯一值數量是否為 1
            rules["WE9"] = False
        else:
            # 修正：使用 >= 和 <= 包含邊界值
            condition_result = (tail_points >= (mean - sigma_lower)) & \
                            (tail_points <= (mean + sigma_upper))
            rules["WE9"] = condition_result.all()
    if chart_info.get('WE10', 'N') == 'Y' and len(raw_df) >= 8:                   
        rules["WE10"] = ((raw_df['point_val'].tail(8) < (mean - sigma_lower) ) | 
                        (raw_df['point_val'].tail(8) > (mean + sigma_upper) )).all() if characteristics not in ['Bigger', 'Smaller', 'Sigma'] else False
    
    return rules
def calculate_cpk(raw_df, chart_info):
    mean = raw_df['point_val'].mean()
    std = raw_df['point_val'].std()
    characteristic = chart_info['Characteristics']
    usl = chart_info.get('USL', None)
    lsl = chart_info.get('LSL', None)

    cpk = None

    if std > 0:
        if characteristic == 'Nominal':
            if usl is not None and lsl is not None:
                cpu = (usl - mean) / (3 * std)
                cpl = (mean - lsl) / (3 * std)
                cpk = min(cpu, cpl)
        elif characteristic in ['Smaller', 'Sigma']:  # Sigma 使用與 Smaller 相同的邏輯
            if usl is not None:
                cpk = (usl - mean) / (3 * std)
        elif characteristic == 'Bigger':
            if lsl is not None:
                cpk = (mean - lsl) / (3 * std)

    if cpk is not None:
        cpk = round(cpk, 3)  # 統一四捨五入到小數第三位

    return {'Cpk': cpk}
def plot_spc_chart(raw_df, chart_info, weekly_start_date, weekly_end_date, debug=False):
    chart_info = chart_limits_for_plot(chart_info, raw_df.get('point_val', []))
    import os
    import numpy as np
    import matplotlib.pyplot as plt
    import pandas as pd

    plt.figure(figsize=(10, 3))

    group_name = chart_info['group_name']
    display_group_name = "" if group_name == "Default" else f"Group: [{group_name}]"
    title = (f"{display_group_name}[{chart_info['chart_name']}][{chart_info['Characteristics']}]\n"
             f"UCL: [{chart_info['UCL']}] | Target: [{chart_info['Target']}] | LCL: [{chart_info['LCL']}]")
    plt.title(title, loc='left', fontsize=12)

    # === 先排序 + reset_index，確保 index = 0..N-1 ===
    raw_df = raw_df.copy()
    raw_df['point_time'] = pd.to_datetime(raw_df['point_time'])
    raw_df = raw_df.sort_values('point_time').reset_index(drop=True)

    # === 移除點數限制，使用全部數據 ===
    print(f"  plot_spc_chart: 使用全部數據點數 {len(raw_df)}")

    points_num = len(raw_df)
    x_values = np.arange(points_num)

    # === 控制線 ===
    add_pyplot_control_lines(points_num, chart_info)

    # === 畫數據線 ===
    plt.plot(x_values, raw_df['point_val'], color='#5863F8', marker='o', linestyle='-')
    display_ooc_mask = get_ooc_mask(raw_df['point_val'].values, chart_info.get('UCL'), chart_info.get('LCL'))
    display_ooc_indices = np.flatnonzero(display_ooc_mask)
    if len(display_ooc_indices) > 0:
        plt.plot(display_ooc_indices, raw_df['point_val'].iloc[display_ooc_indices], 'ro', markersize=6, linestyle='None')

    # === 找當週的 index ===
    ws = pd.to_datetime(weekly_start_date)
    we = pd.to_datetime(weekly_end_date)

    start_index = raw_df[raw_df['point_time'] >= ws].index.min()
    end_index   = raw_df[raw_df['point_time'] <= we].index.max()

    if debug:
        print(f"[DEBUG] weekly_start_date={ws}, weekly_end_date={we}")
        print(f"[DEBUG] start_index={start_index}, time={raw_df.loc[start_index,'point_time']}")
        print(f"[DEBUG] end_index={end_index}, time={raw_df.loc[end_index,'point_time']}")

    # === 檢查 rule，標紅點 ===
    violated_rules = {rule: False for rule in chart_info.get('rule_list', [])}

    for i in range(start_index, end_index + 1):
        data_subset = raw_df.iloc[:i+1].tail(15)
        if not data_subset.empty:
            rules = check_rules(data_subset.copy(), chart_info)
            for rule, violated in rules.items():
                if violated:
                    violated_rules[rule] = True
                    plt.plot(i, raw_df['point_val'].iloc[i], 'ro', markersize=10)

    # === X 軸 ===
    interval = max(1, len(raw_df) // 30)
    plt.xticks(x_values[::interval], raw_df['point_time'].dt.strftime("%Y-%m-%d")[::interval], rotation=90)

    # === 區間上色 ===
    plt.axvspan(start_index, end_index, color='#E83F6F', alpha=0.1, label='Weekly Data')
    if start_index > 0:
        plt.axvspan(0, start_index - 1, color='#3772FF', alpha=0.1, label='Baseline Data')

    plt.xlim([x_values[0] - 1, None])
    plt.legend()

    # === 美化 ===
    ax = plt.gca()
    ax.spines['right'].set_visible(False)
    ax.spines['top'].set_visible(False)

    plt.tight_layout()

    output_path = 'output'
    os.makedirs(output_path, exist_ok=True)
    safe_group_name = "" if group_name == "Default" else group_name
    image_path = f"{output_path}/SPC_{safe_group_name}_{chart_info['chart_name']}.png"

    plt.savefig(image_path, bbox_inches='tight')
    plt.close()

    return image_path, violated_rules


def get_unified_title(chart_info):
    """
    統一標題生成邏輯
    標題範例：[Default][Thickness][Nominal]
    這樣四張圖的第一行標題會完全一樣
    """
    group_name = chart_info.get('group_name', '')
    display_group = f"[{group_name}]" if group_name and group_name != "Default" else ""
    return f"{display_group}[{chart_info['chart_name']}][{chart_info['Characteristics']}]"


def add_right_cl_labels(ax, chart_info, x_pos=None, ha='left'):
    """
    在圖表右側添加 UCL/Target/LCL 標籤
    """
    if x_pos is None:
        x_pos = 1
    labels = [
        (chart_info['UCL'], 'UCL', '#E83F6F'),
        (chart_info['Target'], 'Target', '#087E8B'),
        (chart_info['LCL'], 'LCL', '#E83F6F')
    ]
    for y_val, text, color in labels:
        if pd.notna(y_val):
            ax.text(x_pos, y_val, text, va='center', ha=ha,
                    fontsize=7, color=color, fontweight='bold',
                    transform=ax.get_yaxis_transform())


def add_pyplot_control_lines(points_num, chart_info):
    for key, color in (("UCL", "#E83F6F"), ("Target", "#087E8B"), ("LCL", "#E83F6F")):
        value = chart_info.get(key)
        if pd.notna(value):
            plt.hlines(value, -0.8, points_num + 2, colors=color, linestyles='--', linewidth=1)
            plt.text(
                x=points_num + 2, y=value, s=key, va='center', ha='left',
                fontsize=10, color=color,
            )


def add_corner_cl_labels(ax, chart_info, x_pos=0.985, y_start=0.98, y_step=0.08):
    labels = [
        ('UCL', '#E83F6F'),
        ('Target', '#087E8B'),
        ('LCL', '#E83F6F')
    ]
    for idx, (text, color) in enumerate(labels):
        ax.text(
            x_pos,
            y_start - idx * y_step,
            text,
            va='top',
            ha='right',
            fontsize=7,
            color=color,
            fontweight='bold',
            transform=ax.transAxes
        )


def compute_violated_rules(raw_df, chart_info, weekly_start_date, weekly_end_date):
    df = raw_df.copy()
    df['point_time'] = pd.to_datetime(df['point_time'])
    df = df.sort_values('point_time').reset_index(drop=True)

    violated_rules = {rule: False for rule in chart_info.get('rule_list', [])}
    if df.empty:
        return violated_rules

    ws = pd.to_datetime(weekly_start_date)
    we = pd.to_datetime(weekly_end_date)
    weekly_indices = df[(df['point_time'] >= ws) & (df['point_time'] <= we)].index
    if len(weekly_indices) == 0:
        return violated_rules

    for i in range(int(weekly_indices.min()), int(weekly_indices.max()) + 1):
        data_subset = df.iloc[:i + 1].tail(15)
        if data_subset.empty:
            continue
        rules = check_rules(data_subset.copy(), chart_info)
        for rule, violated in rules.items():
            if violated:
                violated_rules[rule] = True

    return violated_rules


def get_ooc_mask(values, ucl, lcl):
    values = np.asarray(values, dtype=float)
    mask = np.zeros(len(values), dtype=bool)
    if pd.notna(ucl):
        mask |= values > float(ucl)
    if pd.notna(lcl):
        mask |= values < float(lcl)
    return mask


def build_point_metadata(df_source, weekly_start_date=None, weekly_end_date=None, violation_info=None,
                         record_info=None, oob_info="N/A", weekly_positions=None, ooc_indices=None):
    metadata = []
    ws = pd.to_datetime(weekly_start_date) if weekly_start_date is not None else None
    we = pd.to_datetime(weekly_end_date) if weekly_end_date is not None else None
    violation_info = violation_info or {}
    record_info = record_info or {}
    weekly_positions = set([] if weekly_positions is None else list(weekly_positions))
    ooc_indices = set([] if ooc_indices is None else list(ooc_indices))
    has_chart_oob = bool(oob_info and oob_info not in ["N/A", "Normal", "None"])

    for idx in range(len(df_source)):
        row = df_source.iloc[idx]
        if weekly_positions:
            is_weekly = idx in weekly_positions
        elif ws is not None and we is not None and 'point_time' in row:
            point_time = pd.to_datetime(row['point_time'])
            is_weekly = ws <= point_time <= we
        else:
            is_weekly = False

        violated_rules = violation_info.get(idx, [])
        record_types = record_info.get(idx, [])
        metadata.append({
            'is_weekly': is_weekly,
            'has_we_violation': bool(violated_rules),
            'has_oob_violation': bool(is_weekly and has_chart_oob),
            'is_ooc_point': idx in ooc_indices,
            'violated_rules': violated_rules,
            'record_types': record_types
        })

    return metadata


def setup_unified_tooltip(ax, canvas, line_artists, df_source, tool_color_map=None, oob_info="N/A", point_metadata=None):
    import mplcursors
    cursor = mplcursors.cursor(line_artists, hover=mplcursors.HoverMode.Transient)
    active_bars = {}
    point_metadata = point_metadata or [{} for _ in range(len(df_source))]

    @cursor.connect("add")
    def _on_add(sel):
        canvas.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        idx = int(round(sel.target[0]))
        
        if 0 <= idx < len(df_source):
            row = df_source.iloc[idx]
            meta = point_metadata[idx] if idx < len(point_metadata) else {}
            point_color = sel.artist.get_color()
            v_bar = ax.axvline(x=sel.target[0], color=point_color, alpha=0.3, linewidth=10, zorder=1)
            active_bars[id(sel)] = v_bar
            
            time_str = pd.to_datetime(row['point_time']).strftime("%Y-%m-%d %H:%M")
            tooltip_text = (f"Tool: {row.get('Matching', 'N/A')}\n"
                            f"Batch: {row.get('Batch_ID', 'N/A')}\n"
                            f"Time: {time_str}\n"
                            f"Value: {row['point_val']:.3f}")
            
            # === 修改點：統一顯示所有觸發的規則 (WE + CU) ===
            violated_rules = meta.get('violated_rules')
            all_triggered = ", ".join(violated_rules) if violated_rules else row.get('violated_rules', "")
            if all_triggered and all_triggered != "N/A":
                # 這裡會顯示如 "WE1, CU1" 或 "WE4"
                tooltip_text += f"\n\n[Triggered Rules]\n{all_triggered}"

            record_types = meta.get('record_types', [])
            if record_types:
                tooltip_text += "\n\n[Record High/Low]\n" + "\n".join(record_types)

            if meta.get('is_ooc_point'):
                tooltip_text += "\n\n[OOC]\nOut of Control"
            
            # 顯示 OOB 資訊 (如 P95 Shift)
            if meta.get('has_oob_violation') and oob_info and oob_info not in ["N/A", "Normal", "None"]:
                oob_items = [item.strip() for item in str(oob_info).split(',') if item.strip()]
                if oob_items:
                    oob_lines = [", ".join(oob_items[i:i+3]) for i in range(0, len(oob_items), 3)]
                    tooltip_text += "\n\n[OOB Violation]\n" + "\n".join(oob_lines)
            
            sel.annotation.set_text(tooltip_text)
            
            # 如果有任何違規，邊框變紅色，否則用點的顏色
            has_violation = (
                meta.get('has_we_violation', False)
                or meta.get('has_oob_violation', False)
                or meta.get('is_ooc_point', False)
            )
            sel.annotation.get_bbox_patch().set(
                facecolor='white', 
                alpha=0.95, 
                edgecolor="#FF0000" if has_violation else point_color,
                linewidth=2 if has_violation else 1
            )
            canvas.draw_idle()

    @cursor.connect("remove")
    def _on_remove(sel):
        canvas.setCursor(QtCore.Qt.CursorShape.ArrowCursor)
        if id(sel) in active_bars:
            active_bars[id(sel)].remove()
            del active_bars[id(sel)]
            canvas.draw_idle()


def add_spc_background_zones(ax, df, weekly_start_date, weekly_end_date):
    """強效對齊版：確保所有圖表底色 100% 一致"""
    try:
        ws = pd.to_datetime(weekly_start_date)
        we = pd.to_datetime(weekly_end_date)
        
        # 找出當週數據在 Index 中的範圍
        weekly_mask = (df['point_time'] >= ws) & (df['point_time'] <= we)
        
        if weekly_mask.any():
            start_idx = df.index[weekly_mask].min()
            end_idx = df.index[weekly_mask].max()
            
            # 使用 zorder=-1 將底色強制壓在數據線、格線、控制線之下
            # 使用 +/- 0.5 確保完美填滿離散點位間的間隙
            ax.axvspan(start_idx - 0.5, end_idx + 0.5, color='#E83F6F', alpha=0.15, zorder=-1, label='Weekly') # Weekly
            if start_idx > 0:
                ax.axvspan(-0.5, start_idx - 0.5, color='#3772FF', alpha=0.15, zorder=-1, label='Baseline') # Baseline
    except:
        pass


def plot_spc_chart_interactive(raw_df, chart_info, weekly_start_date, weekly_end_date, record_results=None, debug=False, use_batch_id_labels=False, oob_info="N/A"):
    chart_info = chart_limits_for_plot(chart_info, raw_df.get('point_val', []))
    """
    建立互動式 SPC 圖表，返回 FigureCanvas 而不是儲存圖片
    支援滑鼠懸停 tooltip 顯示時間、數值、WE rule 資訊、Record High/Low 資訊
    支援 Batch_ID 作為 X 軸標籤
    
    Args:
        record_results: record_high_low_calculator 的返回結果，包含 record_high, record_low, highlight_status
    """
    import numpy as np
    import pandas as pd
    from matplotlib.figure import Figure
    
    # 創建 Figure 物件
    fig = Figure(figsize=(13, 2.5))
    ax = fig.add_subplot(111)

    # 強制固定 Y 軸與 X 軸刻度字體為 7 號，不允許自動縮放
    ax.tick_params(axis='both', which='major', labelsize=7)

    # 統一標題格式
    unified_title = get_unified_title(chart_info)
    ax.set_title(f"{unified_title}\nTotal Trend Analysis", loc='left', fontsize=PLOT_STYLE['title'])

    # === 先排序 + reset_index，確保 index = 0..N-1 ===
    raw_df = raw_df.copy()
    raw_df['point_time'] = pd.to_datetime(raw_df['point_time'])
    raw_df = raw_df.sort_values('point_time').reset_index(drop=True)

    # === 移除點數限制，使用全部數據 ===
    print(f"  plot_spc_chart_interactive: 使用全部數據點數 {len(raw_df)}")

    points_num = len(raw_df)
    x_values = np.arange(points_num)

    # === 控制線 ===
    ax.hlines(chart_info['UCL'], -0.8, points_num + 2, colors='#E83F6F', linestyles='--', linewidth=1)
    ax.hlines(chart_info['Target'], -0.8, points_num + 2, colors='#087E8B', linestyles='--', linewidth=1)
    ax.hlines(chart_info['LCL'], -0.8, points_num + 2, colors='#E83F6F', linestyles='--', linewidth=1)

    # 使用統一的右側標籤函數
    add_right_cl_labels(ax, chart_info)

    # 添加底色區域
    add_spc_background_zones(ax, raw_df, weekly_start_date, weekly_end_date)

    # === 畫數據線 ===
    line, = ax.plot(x_values, raw_df['point_val'], color='#5863F8', marker='o', linestyle='-', markersize=4)
    display_ooc_mask = get_ooc_mask(raw_df['point_val'].values, chart_info.get('UCL'), chart_info.get('LCL'))
    display_ooc_indices = np.flatnonzero(display_ooc_mask)
    if len(display_ooc_indices) > 0:
        ax.plot(display_ooc_indices, raw_df['point_val'].iloc[display_ooc_indices], 'ro', markersize=5, linestyle='None', zorder=5)

    # === 找當週的 index ===
    ws = pd.to_datetime(weekly_start_date)
    we = pd.to_datetime(weekly_end_date)

    start_index = raw_df[raw_df['point_time'] >= ws].index.min()
    end_index   = raw_df[raw_df['point_time'] <= we].index.max()

    if debug:
        print(f"[DEBUG] weekly_start_date={ws}, weekly_end_date={we}")
        print(f"[DEBUG] start_index={start_index}, time={raw_df.loc[start_index,'point_time']}")
        print(f"[DEBUG] end_index={end_index}, time={raw_df.loc[end_index,'point_time']}")

    # === 檢查 rule，標紅點並收集資訊 ===
    violated_rules = {rule: False for rule in chart_info.get('rule_list', [])}
    violation_info = {}  # 存儲每個點的違規資訊
    record_high_low_info = {}  # 存儲 record high/low 的點
    
    # 如果有 record_results，檢查哪些點創了 record high/low
    if record_results and (record_results.get('record_high', False) or record_results.get('record_low', False)):
        ws = pd.to_datetime(weekly_start_date)
        we = pd.to_datetime(weekly_end_date)
        weekly_mask = (raw_df['point_time'] >= ws) & (raw_df['point_time'] <= we)
        weekly_indices = raw_df[weekly_mask].index
        
        if len(weekly_indices) > 0:
            # 獲取歷史數據（weekly 之前的所有數據）
            historical_mask = raw_df['point_time'] < ws
            historical_data = raw_df[historical_mask]['point_val'].values
            
            if len(historical_data) > 0:
                historical_max = np.max(historical_data)
                historical_min = np.min(historical_data)
                
                # 只標記第一個創記錄的點
                record_high_marked = False
                record_low_marked = False
                
                # 檢查每個 weekly 點是否創新高/新低
                for idx in weekly_indices:
                    val = raw_df.loc[idx, 'point_val']
                    record_types = []
                    
                    if record_results.get('record_high', False) and val > historical_max:
                        record_types.append('Record High')
                        record_high_marked = True  # 標記已找到第一個創新高的點
                    
                    if record_results.get('record_low', False) and val < historical_min:
                        record_types.append('Record Low')
                        record_low_marked = True  # 標記已找到第一個創新低的點
                    
                    if record_types:
                        record_high_low_info[idx] = record_types

    for i in range(start_index, end_index + 1):
        data_subset = raw_df.iloc[:i+1].tail(15)
        if not data_subset.empty:
            rules = check_rules(data_subset.copy(), chart_info)
            violated_rule_names = []
            for rule, violated in rules.items():
                if violated:
                    violated_rules[rule] = True
                    violated_rule_names.append(rule)
            
            if violated_rule_names:
                ax.plot(i, raw_df['point_val'].iloc[i], 'ro', markersize=4)
                violation_info[i] = violated_rule_names
    
    # === 標記 Record High/Low 點（用紫紅色三角形） ===
    # *** 功能已關閉 - 不在圖表上顯示 record high/low 標記 ***
    # for idx, record_types in record_high_low_info.items():
    #     if 'Record High' in record_types:
    #         ax.plot(idx, raw_df['point_val'].iloc[idx], marker='^', color='#FF1493', markersize=6, zorder=5)  # 上三角
    #     if 'Record Low' in record_types:
    #         ax.plot(idx, raw_df['point_val'].iloc[idx], marker='v', color='#FF1493', markersize=6, zorder=5)  # 下三角

    # === X 軸 ===
    interval = max(1, len(raw_df) // 30)
    record_high_legend_added = False
    record_low_legend_added = False
    for idx, record_types in record_high_low_info.items():
        if 'Record High' in record_types:
            ax.plot(idx, raw_df['point_val'].iloc[idx], marker='^', color='#FF1493',
                    markersize=8, linestyle='None', zorder=6,
                    label='Record High' if not record_high_legend_added else '_nolegend_')
            record_high_legend_added = True
        if 'Record Low' in record_types:
            ax.plot(idx, raw_df['point_val'].iloc[idx], marker='v', color='#8B1E6D',
                    markersize=8, linestyle='None', zorder=6,
                    label='Record Low' if not record_low_legend_added else '_nolegend_')
            record_low_legend_added = True

    ax.set_xticks(x_values[::interval])
    
    # 根據設定使用 Batch_ID 或日期作為 X 軸標籤
    if use_batch_id_labels and 'Batch_ID' in raw_df.columns:
        # 使用 Batch_ID 作為 X 軸標籤
        ax.set_xticklabels(
            raw_df['Batch_ID'].astype(str)[::interval],
            rotation=90,
            fontsize=7
        )
    else:
        # 使用日期作為 X 軸標籤
        ax.set_xticklabels(
            raw_df['point_time'].dt.strftime("%Y-%m-%d")[::interval],
            rotation=90,
            fontsize=7  # 原預設10 → 7
        )

    # === Y 軸 ===
    ax.tick_params(axis='y', labelsize=7)  # 原預設10 → 7

    ax.set_xlim([x_values[0] - 1, None])
    
    # 添加 violated_rules 欄位供tooltip 使用
    raw_df['violated_rules'] = raw_df.index.map(lambda i: ", ".join(violation_info.get(i, [])))
    point_metadata = build_point_metadata(
        raw_df,
        weekly_start_date=weekly_start_date,
        weekly_end_date=weekly_end_date,
        violation_info=violation_info,
        record_info=record_high_low_info,
        oob_info=oob_info,
        ooc_indices=display_ooc_indices
    )

    # === 美化 ===
    ax.spines['right'].set_visible(False)
    ax.spines['top'].set_visible(False)

    # 刪掉 fig.tight_layout()
    # 統一改用：
    fig.subplots_adjust(left=0.06, right=0.96, top=0.82, bottom=0.28)

    # === 創建 FigureCanvas ===
    canvas = FigureCanvas(fig)
    
    # 添加 Legend
    ax.legend(loc='upper left', fontsize=PLOT_STYLE['legend'])
    
    # === 套用統一 Tooltip ===
    setup_unified_tooltip(ax, canvas, line, raw_df, oob_info=oob_info, point_metadata=point_metadata)

    # 統一邊距標準
    fig.subplots_adjust(left=0.08, right=0.92, top=0.82, bottom=0.25)
    
    # 儲存繪圖參數供 Zoom 功能使用
    canvas._plot_args = (
        raw_df.copy(), chart_info.copy(), weekly_start_date, weekly_end_date,
        record_results, False, use_batch_id_labels, oob_info
    )
    canvas._plot_kind = 'spc'

    return canvas, violated_rules
    
    def on_remove(sel):
        # 1. 恢復預設箭頭游標
        canvas.setCursor(QtCore.Qt.CursorShape.ArrowCursor)
        
        # 2. 移除垂直柱
        sel_id = id(sel)
        if sel_id in active_bars:
            vertical_bar = active_bars[sel_id]
            if hasattr(vertical_bar, 'remove'):
                vertical_bar.remove()
            del active_bars[sel_id]
            canvas.draw_idle()
    
    cursor.connect("add", on_add)
    cursor.connect("remove", on_remove)

    # 統一邊距標準
    fig.subplots_adjust(left=0.08, right=0.92, top=0.82, bottom=0.25)
    
    # 儲存繪圖參數供 Zoom 功能使用
    canvas._plot_args = (raw_df.copy(), chart_info.copy(), weekly_start_date, weekly_end_date, use_batch_id_labels)
    canvas._plot_kind = 'spc'

    return canvas, violated_rules


    

def plot_spc_by_tool_color(
    raw_df,
    chart_info,
    weekly_start_date,
    weekly_end_date,
    oob_info="N/A",
    figure_size=(13, 2.5)
):
    chart_info = chart_limits_for_plot(chart_info, raw_df.get('point_val', []))
    import pandas as pd
    from matplotlib.figure import Figure

    fig = Figure(figsize=figure_size)
    ax = fig.add_subplot(111)
    
    # 統一刻度字體大小
    ax.tick_params(axis='both', which='major', labelsize=PLOT_STYLE['tick'])

    df = filter_by_tool_plot_data(
        raw_df,
        chart_info.get('by_tool_median_shift_all_tools_json', '[]'),
    )
    df['point_time'] = pd.to_datetime(df['point_time'])
    df = df.sort_values('point_time').reset_index(drop=True)
    if df.empty:
        ax.text(0.5, 0.5, 'No eligible By Tool Shift data', ha='center', va='center', transform=ax.transAxes)
        ax.axis('off')
        canvas = FigureCanvas(fig)
        canvas._plot_args = (raw_df.copy(), chart_info.copy(), weekly_start_date, weekly_end_date, oob_info)
        canvas._plot_kind = 'spc_by_tool'
        return canvas
    display_ooc_mask = get_ooc_mask(df['point_val'].values, chart_info.get('UCL'), chart_info.get('LCL'))
    display_ooc_indices = np.flatnonzero(display_ooc_mask)
    point_metadata = build_point_metadata(
        df,
        weekly_start_date=weekly_start_date,
        weekly_end_date=weekly_end_date,
        oob_info=oob_info,
        ooc_indices=display_ooc_indices
    )

    all_tools_json = chart_info.get('by_tool_median_shift_all_tools_json', '[]')
    shift_comparison_active = has_eligible_by_tool_shift(all_tools_json)
    try:
        parsed_tool_info = json.loads(all_tools_json) if all_tools_json else []
        tool_shift_info = {
            str(item.get('tool', '')): item
            for item in parsed_tool_info
            if isinstance(item, dict) and item.get('tool') is not None
        }
    except Exception:
        tool_shift_info = {}

    unique_tools = sorted(df['Matching'].unique(), key=lambda value: str(value))
    tool_styles = build_by_tool_plot_styles(unique_tools)
    tool_color_map = {tool: tool_styles[str(tool)]['color'] for tool in unique_tools}

    add_spc_background_zones(ax, df, weekly_start_date, weekly_end_date)
    ax.plot(df.index, df['point_val'], color="#696969", alpha=0.3, zorder=1)

    artists = []
    for tool in unique_tools:
        subset = df[df['Matching'] == tool]
        tool_info = tool_shift_info.get(str(tool))
        alpha = by_tool_plot_alpha(tool_info, shift_comparison_active)
        ln, = ax.plot(
            subset.index, subset['point_val'], marker=tool_styles[str(tool)]['marker'], linestyle='',
            color=tool_color_map[tool], label=tool, markersize=5, alpha=alpha, zorder=3
        )
        artists.append(ln)
    if len(display_ooc_indices) > 0:
        ax.plot(display_ooc_indices, df['point_val'].iloc[display_ooc_indices], 'ro', markersize=5, linestyle='None', zorder=4)

    # X 軸時間間距對齊
    interval = max(1, len(df) // 30)
    ax.set_xticks(df.index[::interval])
    ax.set_xticklabels(df['point_time'].dt.strftime("%m/%d %H:%M")[::interval], 
                       rotation=90, fontsize=PLOT_STYLE['tick'])
    
    # 統一標題字體大小
    unified_title = get_unified_title(chart_info)
    ax.set_title(f"{unified_title}\nBy Tool Comparison", loc='left', fontsize=PLOT_STYLE['title'])
    
    configure_external_right_legend(fig, ax, len(unique_tools), PLOT_STYLE['legend'])
    ax.hlines([chart_info['UCL'], chart_info['Target'], chart_info['LCL']], 
              -0.5, len(df), colors=['#E83F6F', '#087E8B', '#E83F6F'], linestyles='--', alpha=0.5)
    add_right_cl_labels(ax, chart_info, x_pos=1.015, ha='right')
    
    ax.spines['right'].set_visible(False)
    ax.spines['top'].set_visible(False)
    
    canvas = FigureCanvas(fig)
    setup_unified_tooltip(ax, canvas, artists, df, tool_color_map, oob_info=oob_info, point_metadata=point_metadata)
    
    # 強制對齊邊距參數
    
    canvas._plot_args = (raw_df.copy(), chart_info.copy(), weekly_start_date, weekly_end_date, oob_info)
    canvas._plot_kind = 'spc_by_tool'
    return canvas


def plot_spc_by_tool_group(
    raw_df,
    chart_info,
    weekly_start_date=None,
    weekly_end_date=None,
    oob_info="N/A",
    figure_size=(13, 2.5)
):
    chart_info = chart_limits_for_plot(chart_info, raw_df.get('point_val', []))
    import pandas as pd
    from matplotlib.figure import Figure

    fig = Figure(figsize=figure_size)
    ax = fig.add_subplot(111)
    
    # 統一刻度字體大小
    ax.tick_params(axis='both', which='major', labelsize=PLOT_STYLE['tick'])

    df = filter_by_tool_plot_data(
        raw_df,
        chart_info.get('by_tool_median_shift_all_tools_json', '[]'),
    )
    df['point_time'] = pd.to_datetime(df['point_time'])
    df['Matching'] = df['Matching'].astype(str)
    df = df.sort_values(['Matching', 'point_time']).reset_index(drop=True)
    if df.empty:
        ax.text(0.5, 0.5, 'No eligible By Tool Shift data', ha='center', va='center', transform=ax.transAxes)
        ax.axis('off')
        canvas = FigureCanvas(fig)
        canvas._plot_args = (raw_df.copy(), chart_info.copy(), weekly_start_date, weekly_end_date, oob_info)
        canvas._plot_kind = 'spc_by_tool_group'
        return canvas
    tool_shift_info = {}
    all_tools_json = chart_info.get('by_tool_median_shift_all_tools_json', '[]')
    shift_comparison_active = has_eligible_by_tool_shift(all_tools_json)
    try:
        parsed_tool_info = json.loads(all_tools_json) if all_tools_json else []
        for item in parsed_tool_info:
            tool_name = str(item.get('tool', ''))
            if tool_name:
                tool_shift_info[tool_name] = item
    except Exception:
        tool_shift_info = {}

    featured_tools, other_tools, alarm_tools = select_grouping_featured_tools(
        df, tool_shift_info, max_colored=10,
    )
    others_cap = others_display_point_cap(df, featured_tools, "Matching")
    sampled_others = sample_grouped_others_for_plot(
        df, other_tools, others_cap, "Matching",
    )
    featured_frame = df[df["Matching"].isin(featured_tools)].copy()
    df = pd.concat([sampled_others, featured_frame], ignore_index=True)
    sampled_other_set = set(sampled_others["Matching"].astype(str))
    displayed_other_tools = [tool for tool in other_tools if tool in sampled_other_set]
    # Treat every non-featured Tool as one visual Others block.  Reordering
    # before assigning x positions prevents gray Tools from being scattered
    # between featured/alarm Tools merely because of their names.
    unique_tools = displayed_other_tools + list(featured_tools)
    display_order = {tool: index for index, tool in enumerate(unique_tools)}
    df['_tool_display_order'] = df['Matching'].map(display_order)
    df = df.sort_values(['_tool_display_order', 'point_time']).drop(columns=['_tool_display_order']).reset_index(drop=True)
    display_ooc_mask = get_ooc_mask(df['point_val'].values, chart_info.get('UCL'), chart_info.get('LCL'))
    display_ooc_indices = np.flatnonzero(display_ooc_mask)
    point_metadata = build_point_metadata(
        df,
        weekly_start_date=weekly_start_date,
        weekly_end_date=weekly_end_date,
        oob_info=oob_info,
        ooc_indices=display_ooc_indices
    )
    featured_set = set(featured_tools)
    other_set = set(other_tools)
    tool_styles = build_by_tool_plot_styles(featured_tools)
    tool_color_map = {
        tool: tool_styles[str(tool)]['color'] if str(tool) in featured_set else '#9CA3AF'
        for tool in unique_tools
    }
    weekly_start = pd.to_datetime(weekly_start_date) if weekly_start_date is not None else None
    weekly_end = pd.to_datetime(weekly_end_date) if weekly_end_date is not None else None
    has_period_separator = False

    artists = []
    featured_handles = {}
    for tool in unique_tools:
        subset = df[df['Matching'] == tool]
        tool_info = tool_shift_info.get(str(tool), {})
        is_shift_tool = tool_info.get('highlight', False)
        if isinstance(is_shift_tool, str):
            is_shift_tool = is_shift_tool.strip().lower() in {'true', '1', 'yes', 'highlight'}
        else:
            is_shift_tool = bool(is_shift_tool)
        show_shift_marker = is_shift_tool
        is_featured = str(tool) in featured_set
        is_other = str(tool) in other_set

        # Keep normal tools visually quiet.  Only tools that triggered the
        # by-tool shift rule receive a light-yellow group background.
        if is_shift_tool and not subset.empty:
            ax.axvspan(
                subset.index.min() - 0.5,
                subset.index.max() + 0.5,
                color='#FFF4CC',
                alpha=0.75,
                zorder=0,
            )
        # Show K details only when the maximum K actually exceeds the shift
        # threshold.  Labels for normal tools remain just the tool name.
        if show_shift_marker:
            tool_label = format_by_tool_shift_label(str(tool), tool_info)
        elif is_featured:
            tool_label = str(tool)
        else:
            tool_label = '_nolegend_'
        alpha = by_tool_plot_alpha(tool_info, shift_comparison_active) if is_featured else 0.22
        marker = tool_styles[str(tool)]['marker'] if is_featured else 'o'
        ln, = ax.plot(
            subset.index, subset['point_val'], marker=marker,
            markersize=5 if is_featured else 3.5,
            linewidth=1.5 if is_featured else 0.8,
            color=tool_color_map[tool], label=tool_label, alpha=alpha,
            zorder=3 if is_featured else 1.5,
        )
        artists.append(ln)
        if is_featured:
            featured_handles[str(tool)] = ln
        if weekly_start is not None and is_featured:
            weekly_mask = subset['point_time'] >= weekly_start
            if weekly_end is not None:
                weekly_mask &= subset['point_time'] <= weekly_end
            has_baseline = (subset['point_time'] < weekly_start).any()
            if has_baseline and weekly_mask.any():
                boundary_x = subset.index[weekly_mask].min() - 0.5
                ax.axvline(
                    x=boundary_x,
                    color='#344CB7',
                    linestyle='--',
                    linewidth=1.4,
                    alpha=0.85,
                    zorder=2,
                )
                has_period_separator = True
    others_handle = None
    if other_set:
        others_handle, = ax.plot(
            [], [], color='#9CA3AF', marker='o', markersize=4,
            linewidth=1, alpha=0.55, label=f'Others ({len(other_set)} tools)',
        )

    if len(display_ooc_indices) > 0:
        ax.plot(display_ooc_indices, df['point_val'].iloc[display_ooc_indices], 'ro', markersize=5, linestyle='None', zorder=4)

    # 中間也要有時間，間距同步 (每 30 點一組標籤)
    interval = max(1, len(df) // 30)
    ax.set_xticks(df.index[::interval])
    ax.set_xticklabels(df['point_time'].dt.strftime("%m/%d %H:%M")[::interval], 
                       rotation=90, fontsize=PLOT_STYLE['tick'])
    
    # 統一標題字體大小使用 PLOT_STYLE['title']
    unified_title = get_unified_title(chart_info)
    ax.set_title(f"{unified_title}\nMachine Grouping Analysis", loc='left', fontsize=PLOT_STYLE['title'])
    
    separator_handle = None
    if has_period_separator:
        separator_handle, = ax.plot([], [], color='#344CB7', linestyle='--', linewidth=1.4, label='BSL / Weekly')
    legend_order = alarm_tools + [tool for tool in featured_tools if tool not in set(alarm_tools)]
    legend_handles = [featured_handles[tool] for tool in legend_order if tool in featured_handles]
    legend_labels = [handle.get_label() for handle in legend_handles]
    if others_handle is not None:
        legend_handles.append(others_handle)
        legend_labels.append(others_handle.get_label())
    if separator_handle is not None:
        legend_handles.append(separator_handle)
        legend_labels.append(separator_handle.get_label())
    configure_external_right_legend(
        fig, ax, len(legend_handles), PLOT_STYLE['legend'],
        handles=legend_handles, labels=legend_labels,
    )
    ax.hlines([chart_info['UCL'], chart_info['Target'], chart_info['LCL']], 
              -0.5, len(df), colors=['#E83F6F', '#087E8B', '#E83F6F'], linestyles='--', alpha=0.5)
    add_right_cl_labels(ax, chart_info, x_pos=1.04, ha='right')

    ax.spines['right'].set_visible(False)
    ax.spines['top'].set_visible(False)

    canvas = FigureCanvas(fig)
    setup_unified_tooltip(ax, canvas, artists, df, tool_color_map, oob_info=oob_info, point_metadata=point_metadata)
    
    # 強制對齊邊距參數
    
    canvas._plot_args = (raw_df.copy(), chart_info.copy(), weekly_start_date, weekly_end_date, oob_info)
    canvas._plot_kind = 'spc_by_tool_group'
    return canvas


def plot_weekly_spc_chart(raw_df, chart_info, weekly_start_date, weekly_end_date, debug=False):
    chart_info = chart_limits_for_plot(chart_info, raw_df.get('point_val', []))
    import os
    import numpy as np
    import matplotlib.pyplot as plt
    import pandas as pd

    # work on a local copy，確保 point_time 是 datetime，並依時間排序、重設 index（得到連續的 global index）
    df = raw_df.copy()
    df['point_time'] = pd.to_datetime(df['point_time'])
    df = df.sort_values('point_time').reset_index(drop=True)

    ws = pd.to_datetime(weekly_start_date)
    we = pd.to_datetime(weekly_end_date)

    # 取當週資料（index 保留為 global index）
    df_weekly = df[(df['point_time'] >= ws) & (df['point_time'] <= we)].copy()

    if df_weekly.empty:
        # 若當週沒有資料，仍畫一張空圖以避免例外
        plt.figure(figsize=(10, 3))
        plt.title("No weekly data", loc='left')
        plt.tight_layout()
        output_path = 'output'
        os.makedirs(output_path, exist_ok=True)
        image_path = f'{output_path}/Weekly_SPC_empty.png'
        plt.savefig(image_path, bbox_inches='tight')
        plt.close()
        return image_path

    # 移除點數限制，使用全部週數據
    print(f"  plot_weekly_spc_chart: 使用週數據點數 {len(df_weekly)}")

    points_num = len(df_weekly)
    x_values = np.arange(points_num)

    plt.figure(figsize=(10, 3))

    group_name = chart_info.get('group_name', '')
    display_group_name = "" if group_name == "Default" else f"Group: [{group_name}]"
    title = (f"{display_group_name}[{chart_info['chart_name']}][{chart_info['Characteristics']}]\n"
             f"UCL: [{chart_info['UCL']}] | Target: [{chart_info['Target']}] | LCL: [{chart_info['LCL']}]")
    plt.title(title, loc='left', fontsize=12)

    # 繪製控制線（使用 weekly 範圍作為長度參考）
    add_pyplot_control_lines(points_num, chart_info)

    # 畫 weekly 的折線（x 軸使用 0..N-1）
    plt.plot(x_values, df_weekly['point_val'].values, color='#5863F8', marker='o', linestyle='-')
    display_ooc_mask = get_ooc_mask(df_weekly['point_val'].values, chart_info.get('UCL'), chart_info.get('LCL'))
    display_ooc_indices = np.flatnonzero(display_ooc_mask)
    if len(display_ooc_indices) > 0:
        plt.plot(display_ooc_indices, df_weekly['point_val'].iloc[display_ooc_indices], 'ro', markersize=6, linestyle='None')

    # Mark every weekly point beyond the historical range. Up/down triangles keep
    # record events visible even when the same point is also OOC or a WE violation.
    historical_values = df.loc[df['point_time'] < ws, 'point_val'].dropna()
    if not historical_values.empty:
        weekly_values = df_weekly['point_val'].to_numpy()
        record_high_positions = np.flatnonzero(weekly_values > historical_values.max())
        record_low_positions = np.flatnonzero(weekly_values < historical_values.min())
        if len(record_high_positions) > 0:
            plt.plot(record_high_positions, weekly_values[record_high_positions], marker='^',
                     color='#FF1493', markersize=9, linestyle='None', zorder=7,
                     label='Record High')
        if len(record_low_positions) > 0:
            plt.plot(record_low_positions, weekly_values[record_low_positions], marker='v',
                     color='#8B1E6D', markersize=9, linestyle='None', zorder=7,
                     label='Record Low')

    # 檢查每一個 weekly 點：用 global index (df_weekly.index) 去取 global 的前 idx+1 筆資料來檢查 rules
    violated_points = []  # 收集觸發的點 (pos_in_weekly, global_index, time, value, rules)
    for pos_in_weekly, (global_idx, row) in enumerate(df_weekly.iterrows()):
        # full_data_subset = 全部原始資料從頭到這個 global index 的最後 15 筆
        full_data_subset = df.iloc[:global_idx + 1].tail(15)
        if full_data_subset.empty:
            continue
        rules = check_rules(full_data_subset.copy(), chart_info)
        if any(rules.values()):
            # 在 weekly plot 的位置畫紅點（x = pos_in_weekly）
            plt.plot(pos_in_weekly, row['point_val'], 'ro', markersize=10)
            violated_points.append((pos_in_weekly, global_idx, row['point_time'], row['point_val'], rules))
            if debug:
                print(f'[VIOL] weekly_pos={pos_in_weekly} global_idx={global_idx} time={row["point_time"]} '
                      f'value={row["point_val"]} rules={ {k:v for k,v in rules.items() if v} }')

    # X axis labels
    interval = max(1, points_num // 30)
    plt.xticks(x_values[::interval], df_weekly['point_time'].dt.strftime("%Y-%m-%d")[::interval], rotation=90)

    plt.axvspan(0, points_num - 1, color='#E83F6F', alpha=0.1, label='Weekly Data')
    plt.xlim([x_values[0] - 1, None])
    plt.legend()

    ax = plt.gca()
    ax.spines['right'].set_visible(False)
    ax.spines['top'].set_visible(False)

    plt.tight_layout()

    output_path = 'output'
    os.makedirs(output_path, exist_ok=True)
    safe_group_name = "" if group_name == "Default" else group_name
    image_path = f'{output_path}/Weekly_SPC_{safe_group_name}_{chart_info["chart_name"]}.png'
    plt.savefig(image_path, bbox_inches='tight')
    plt.close()

    # 回傳圖片路徑（如需，也可以回傳 violated_points 供 debug 使用）
    return image_path


def plot_weekly_spc_chart_interactive(raw_df, chart_info, weekly_start_date, weekly_end_date, record_results=None, debug=False, use_batch_id_labels=False, oob_info="N/A"):
    chart_info = chart_limits_for_plot(chart_info, raw_df.get('point_val', []))
    """
    建立互動式 Weekly SPC 圖表，返回 FigureCanvas 而不是儲存圖片
    支援滑鼠懸停 tooltip 顯示時間、數值、WE rule 資訊
    支援 Batch_ID 作為 X 軸標籤
    支援標記 record high/low 點
    """
    import numpy as np
    import pandas as pd
    from matplotlib.figure import Figure

    # 創建 Figure 物件
    fig = Figure(figsize=(13, 2.5))
    ax = fig.add_subplot(111)

    # 強制固定 Y 軸與 X 軸刻度字體為 7 號，不允許自動縮放
    ax.tick_params(axis='both', which='major', labelsize=7)

    # work on a local copy，確保 point_time 是 datetime，並依時間排序、重設 index（得到連續的 global index）
    df = raw_df.copy()
    df['point_time'] = pd.to_datetime(df['point_time'])
    df = df.sort_values('point_time').reset_index(drop=True)

    ws = pd.to_datetime(weekly_start_date)
    we = pd.to_datetime(weekly_end_date)

    # 取當週資料（index 保留為 global index）
    df_weekly = df[(df['point_time'] >= ws) & (df['point_time'] <= we)].copy()

    if df_weekly.empty:
        # 若當週沒有資料，仍畫一張空圖以避免例外
        ax.set_title("No weekly data", loc='left')
        fig.tight_layout()
        canvas = FigureCanvas(fig)
        return canvas

    # 移除點數限制，使用全部週數據
    print(f"  plot_weekly_spc_chart_interactive: 使用週數據點數 {len(df_weekly)}")

    points_num = len(df_weekly)
    x_values = np.arange(points_num)

    # 統一標題
    unified_title = get_unified_title(chart_info)
    ax.set_title(f"{unified_title}\nWeekly Trend Analysis", loc='left', fontsize=PLOT_STYLE['title'])

    # 繪製控制線（使用 weekly 範圍作為長度參考）
    ax.hlines(chart_info['UCL'], -0.8, points_num + 2, colors='#E83F6F', linestyles='--', linewidth=1,)
    ax.hlines(chart_info['Target'], -0.8, points_num + 2, colors='#087E8B', linestyles='--', linewidth=1)
    ax.hlines(chart_info['LCL'], -0.8, points_num + 2, colors='#E83F6F', linestyles='--', linewidth=1)
    add_right_cl_labels(ax, chart_info)

    # 週圖固定上紅色底色
    ax.axvspan(0, points_num - 1, color='#E83F6F', alpha=0.08, label='Weekly')

    # 畫 weekly 的折線（x 軸使用 0..N-1）
    line, = ax.plot(x_values, df_weekly['point_val'].values, color='#5863F8', marker='o', linestyle='-', markersize=4)
    display_ooc_mask = get_ooc_mask(df_weekly['point_val'].values, chart_info.get('UCL'), chart_info.get('LCL'))
    display_ooc_indices = np.flatnonzero(display_ooc_mask)
    if len(display_ooc_indices) > 0:
        ax.plot(display_ooc_indices, df_weekly['point_val'].iloc[display_ooc_indices], 'ro', markersize=5, linestyle='None', zorder=5)

    # 檢查每一個 weekly 點：用 global index (df_weekly.index    ) 去取 global 的前 idx+1 筆資料來檢查 rules
    violated_info = {}  # 存儲每個 weekly 位置的違規資訊 {weekly_pos: [rule_names]}
    record_high_low_info_weekly = {}  # 存儲每個 weekly 位置的 record high/low 資訊
    
    for pos_in_weekly, (global_idx, row) in enumerate(df_weekly.iterrows()):
        # full_data_subset = 全部原始資料從頭到這個 global index 的最後 15 筆
        full_data_subset = df.iloc[:global_idx + 1].tail(15)
        if full_data_subset.empty:
            continue
        rules = check_rules(full_data_subset.copy(), chart_info)
        violated_rule_names = []
        for rule, violated in rules.items():
            if violated:
                violated_rule_names.append(rule)
        
        if violated_rule_names:
            # 在 weekly plot 的位置畫紅點（x = pos_in_weekly）
            ax.plot(pos_in_weekly, row['point_val'], 'ro', markersize=4)
            violated_info[pos_in_weekly] = {
                'rules': violated_rule_names,
                'global_idx': global_idx,
                'time': row['point_time'],
                'value': row['point_val']
            }
            if debug:
                print(f'[VIOL] weekly_pos={pos_in_weekly} global_idx={global_idx} time={row["point_time"]} '
                      f'value={row["point_val"]} rules={ {k:v for k,v in rules.items() if v} }')
    
    # === 標記 Record High/Low 點（用粉紅色三角形）===
    if record_results and (record_results.get('record_high', False) or record_results.get('record_low', False)):
        # 獲取歷史數據（weekly 之前的所有數據）
        historical_mask = df['point_time'] < ws
        historical_data = df[historical_mask]['point_val'].values
        
        if len(historical_data) > 0:
            historical_max = np.max(historical_data)
            historical_min = np.min(historical_data)
            
            # 只標記第一個創記錄的點
            record_high_marked = False
            record_low_marked = False
            
            # 檢查每個 weekly 點是否創新高/新低
            for pos_in_weekly, (global_idx, row) in enumerate(df_weekly.iterrows()):
                val = row['point_val']
                record_types = []
                
                if record_results.get('record_high', False) and val > historical_max:
                    record_types.append('Record High')
                    record_high_marked = True  # 標記已找到第一個創新高的點
                
                if record_results.get('record_low', False) and val < historical_min:
                    record_types.append('Record Low')
                    record_low_marked = True  # 標記已找到第一個創新低的點
                
                if record_types:
                    record_high_low_info_weekly[pos_in_weekly] = record_types
                    # 繪製三角形標記
                    # *** 功能已關閉 - 不在週圖表上顯示 record high/low 標記 ***
                    # if 'Record High' in record_types:
                    #     ax.plot(pos_in_weekly, val, marker='^', color='#FF1493', markersize=6, zorder=5)
                    # if 'Record Low' in record_types:
                    #     ax.plot(pos_in_weekly, val, marker='v', color='#FF1493', markersize=6, zorder=5)

    record_high_legend_added = False
    record_low_legend_added = False
    for pos_in_weekly, record_types in record_high_low_info_weekly.items():
        val = df_weekly.iloc[pos_in_weekly]['point_val']
        if 'Record High' in record_types:
            ax.plot(pos_in_weekly, val, marker='^', color='#FF1493',
                    markersize=8, linestyle='None', zorder=6,
                    label='Record High' if not record_high_legend_added else '_nolegend_')
            record_high_legend_added = True
        if 'Record Low' in record_types:
            ax.plot(pos_in_weekly, val, marker='v', color='#8B1E6D',
                    markersize=8, linestyle='None', zorder=6,
                    label='Record Low' if not record_low_legend_added else '_nolegend_')
            record_low_legend_added = True

    # X axis labels
    interval = max(1, points_num // 30)
    ax.set_xticks(x_values[::interval])
    
    # 根據設定使用 Batch_ID 或日期作為 X 軸標籤
    if use_batch_id_labels and 'Batch_ID' in df_weekly.columns:
        # 使用 Batch_ID 作為 X 軸標籤
        ax.set_xticklabels(df_weekly['Batch_ID'].astype(str)[::interval], rotation=90, fontsize=PLOT_STYLE['tick'])
    else:
        # 使用日期作為 X 軸標籤
        ax.set_xticklabels(df_weekly['point_time'].dt.strftime("%Y-%m-%d")[::interval], rotation=90, fontsize=PLOT_STYLE['tick'])
    ax.tick_params(axis='y', labelsize=PLOT_STYLE['tick'])  # Y 軸字體縮小
    ax.axvspan(0, points_num - 1, color='#E83F6F', alpha=0.1)
    ax.set_xlim([x_values[0] - 1, None])
    
    # 添加 violated_rules 欄位供tooltip 使用
    df_weekly['violated_rules'] = df_weekly.index.map(lambda i: ", ".join(violated_info.get(i, {}).get('rules', [])) if i in violated_info else "")

    ax.spines['right'].set_visible(False)
    ax.spines['top'].set_visible(False)

    # === 創建 FigureCanvas ===
    canvas = FigureCanvas(fig)
    
    # 添加 Legend
    ax.legend(loc='upper left', fontsize=PLOT_STYLE['legend'])
    
    # === 套用統一 Tooltip ===
    # 需要重新映射 index 以供 tooltip 正確讀取
    df_weekly_reset = df_weekly.reset_index(drop=True)
    df_weekly_reset['violated_rules'] = [", ".join(violated_info.get(i, {}).get('rules', [])) if i in violated_info else "" for i in range(len(df_weekly_reset))]
    point_metadata = build_point_metadata(
        df_weekly_reset,
        violation_info={k: v.get('rules', []) for k, v in violated_info.items()},
        record_info=record_high_low_info_weekly,
        oob_info=oob_info,
        weekly_positions=range(len(df_weekly_reset)),
        ooc_indices=display_ooc_indices
    )
    setup_unified_tooltip(ax, canvas, line, df_weekly_reset, oob_info=oob_info, point_metadata=point_metadata)

    # 統一邊距標準
    fig.subplots_adjust(left=0.08, right=0.92, top=0.82, bottom=0.25)
    
    # 儲存繪圖參數供 Zoom 功能使用
    canvas._plot_args = (
        raw_df.copy(), chart_info.copy(), weekly_start_date, weekly_end_date,
        record_results, False, use_batch_id_labels, oob_info
    )
    canvas._plot_kind = 'weekly'

    return canvas


def save_results_to_excel(
    results_df,
    output_path='result_with_images.xlsx',
    left_image_width=500,
    right_image_width=650,
    target_image_height=240
):
    results_df['group_name'] = results_df['group_name'].replace("Default", "")  # 替換 Default 為空白

    workbook = xlsxwriter.Workbook(output_path)
    worksheet = workbook.add_worksheet()
    worksheet.freeze_panes(1, 0)
    worksheet.set_zoom(85)

    cell_format = workbook.add_format({'align': 'center', 'valign': 'vcenter', 'font_name': 'Arial', 'font_size': 10})
    header_format = workbook.add_format({
        'align': 'center', 'valign': 'vcenter', 'font_name': 'Arial',
        'font_size': 12, 'bold': True, 'bg_color': '#E8EEFF',
        'font_color': '#000957', 'border': 1
    })
    risk_medium_format = workbook.add_format({'align': 'center', 'valign': 'vcenter', 'font_name': 'Arial', 'font_size': 10, 'font_color': '#f59e0b', 'bold': True})
    risk_low_format = workbook.add_format({'align': 'center', 'valign': 'vcenter', 'font_name': 'Arial', 'font_size': 10, 'font_color': '#10b981', 'bold': True})
    risk_none_format = workbook.add_format({'align': 'center', 'valign': 'vcenter', 'font_name': 'Arial', 'font_size': 10, 'font_color': '#64748B'})
    diagnostic_format = workbook.add_format({
        'align': 'left', 'valign': 'top', 'font_name': 'Arial', 'font_size': 9,
        'text_wrap': True,
    })

    col_widths = {}

    image_cols = ['chart_path', 'weekly_chart_path', 'by_tool_color_path', 'by_tool_group_path']
    data_columns = [col for col in results_df.columns if col not in image_cols]
    image_headers = [
        'Total SPC',
        'Weekly SPC',
        'By Tool Comparison',
        'Matching Group Analysis',
    ]
    for col_idx, header in enumerate(image_headers):
        worksheet.write(0, col_idx, header, header_format)
    worksheet.set_row(0, 26)

    for col_idx, header in enumerate(data_columns):
        display_header = (
            'By Tool P95/P50/P05 No Alarm Reasons'
            if header == 'by_tool_shift_diagnostics' else header
        )
        worksheet.write(0, col_idx + 4, display_header, header_format)
        col_widths[col_idx + 4] = max(len(display_header), col_widths.get(col_idx + 4, 0))

    target_widths = [
        left_image_width,
        left_image_width,
        right_image_width,
        right_image_width,
    ]
    max_display_widths = [0, 0, 0, 0]

    for row_idx, row in enumerate(results_df.itertuples(index=False), start=1):
        img_path = row.chart_path
        weekly_spc_chart_path = row.weekly_chart_path
        by_tool_color_path = getattr(row, 'by_tool_color_path', 'N/A')
        by_tool_group_path = getattr(row, 'by_tool_group_path', 'N/A')

        def load_image_metrics(path):
            if not path or not os.path.exists(str(path)):
                return 0, 0, 96.0, 96.0
            with Image.open(path) as image:
                width, height = image.size
                dpi = image.info.get('dpi', (96.0, 96.0))
                if not isinstance(dpi, (tuple, list)) or len(dpi) < 2:
                    dpi = (96.0, 96.0)
                dpi_x = float(dpi[0]) if dpi[0] else 96.0
                dpi_y = float(dpi[1]) if dpi[1] else 96.0
                return width, height, dpi_x, dpi_y

        total_w, total_h, total_dpi_x, total_dpi_y = load_image_metrics(img_path)
        weekly_w, weekly_h, weekly_dpi_x, weekly_dpi_y = load_image_metrics(weekly_spc_chart_path)
        color_w, color_h, color_dpi_x, color_dpi_y = load_image_metrics(by_tool_color_path)
        group_w, group_h, group_dpi_x, group_dpi_y = load_image_metrics(by_tool_group_path)

        def fit_image_scale(width, height, target_width):
            if width <= 0 or height <= 0:
                return 1.0
            return min(target_width / width, target_image_height / height)

        total_scale = fit_image_scale(total_w, total_h, target_widths[0])
        weekly_scale = fit_image_scale(weekly_w, weekly_h, target_widths[1])
        color_scale = fit_image_scale(color_w, color_h, target_widths[2])
        group_scale = fit_image_scale(group_w, group_h, target_widths[3])

        scaled_widths = [
            total_w * total_scale,
            weekly_w * weekly_scale,
            color_w * color_scale,
            group_w * group_scale
        ]
        scaled_heights = [
            total_h * total_scale,
            weekly_h * weekly_scale,
            color_h * color_scale,
            group_h * group_scale
        ]
        dpi_x_values = [total_dpi_x, weekly_dpi_x, color_dpi_x, group_dpi_x]
        dpi_y_values = [total_dpi_y, weekly_dpi_y, color_dpi_y, group_dpi_y]
        displayed_widths = [
            width * (96.0 / dpi)
            for width, dpi in zip(scaled_widths, dpi_x_values)
        ]
        displayed_heights = [
            height * (96.0 / dpi)
            for height, dpi in zip(scaled_heights, dpi_y_values)
        ]
        for image_index, displayed_width in enumerate(displayed_widths):
            max_display_widths[image_index] = max(
                max_display_widths[image_index], displayed_width
            )
        row_max_height = max([h for h in displayed_heights if h > 0] or [0])
        row_box_height = row_max_height + 12

        def image_options(scale, displayed_height):
            return {
                'x_scale': scale,
                'y_scale': scale,
                'x_offset': 6,
                'y_offset': max(6, int((row_box_height - displayed_height) / 2)),
                'object_position': 1
            }

        options_total = image_options(total_scale, displayed_heights[0])
        options_weekly = image_options(weekly_scale, displayed_heights[1])
        options_color = image_options(color_scale, displayed_heights[2])
        options_group = image_options(group_scale, displayed_heights[3])

        # XlsxWriter row height uses points, while image dimensions use pixels.
        worksheet.set_row(row_idx, max(60, row_box_height * 0.75))

        if img_path and os.path.exists(str(img_path)):
            worksheet.insert_image(row_idx, 0, img_path, options_total)
        if weekly_spc_chart_path and os.path.exists(str(weekly_spc_chart_path)):
            worksheet.insert_image(row_idx, 1, weekly_spc_chart_path, options_weekly)
        if by_tool_color_path and os.path.exists(str(by_tool_color_path)):
            worksheet.insert_image(row_idx, 2, by_tool_color_path, options_color)
        if by_tool_group_path and os.path.exists(str(by_tool_group_path)):
            worksheet.insert_image(row_idx, 3, by_tool_group_path, options_group)

        for col_idx, header in enumerate(data_columns):
            value = getattr(row, header)
            cell_to_use = cell_format
            if header in ['record_high_low_risk', 'record_high_low_display']:
                risk_value = str(getattr(row, 'record_high_low_risk', 'NONE')).upper()
                if risk_value == 'MEDIUM':
                    cell_to_use = risk_medium_format
                elif risk_value == 'LOW':
                    cell_to_use = risk_low_format
                else:
                    cell_to_use = risk_none_format
            elif header == 'by_tool_shift_diagnostics':
                cell_to_use = diagnostic_format
            worksheet.write(row_idx, col_idx + 4, value, cell_to_use)
            if header == 'by_tool_shift_diagnostics':
                value_width = min(75, max((len(line) for line in str(value).splitlines()), default=0))
            else:
                value_width = len(str(value))
            col_widths[col_idx + 4] = max(col_widths.get(col_idx + 4, 0), value_width)

    for image_col_idx, displayed_width in enumerate(max_display_widths):
        worksheet.set_column(
            image_col_idx,
            image_col_idx,
            max(12, (displayed_width + 12) / 7)
        )

    for col_idx, width in col_widths.items():
        worksheet.set_column(col_idx, col_idx, width + 5)

    workbook.close()


# 🔧 封裝路徑處理函式
def resource_path(relative_path):
    if getattr(sys, 'frozen', False):  # 如果是打包環境
        base_path = os.path.dirname(sys.executable)
    else:  # 開發環境
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


# 常數定義
HEADERS = ["Chart Info.", "Total Chart", "Weekly Chart", "By Tool (Color)", "By Tool (Group)"]
OOB_KEYS = ['HL_P95_shift', 'HL_P50_shift', 'HL_P05_shift', 'HL_sticking_shift', 'HL_trending', 'HL_high_OOC', 'HL_OOS', 'HL_3O7D', 'HL_by_tool_shift', 'HL_record_high_low', 'HL_category_LT_shift']
OOB_SUMMARY_KEYS = [key for key in OOB_KEYS if key != 'HL_record_high_low']


class TriangleButton(QtWidgets.QPushButton):
    """三角形形狀的摺疊按鈕"""
    def __init__(self, direction='left', parent=None):
        super().__init__(parent)
        self.direction = direction  # 'left' 或 'right'
        self.setFixedSize(20, 40)
        self.is_hovered = False
        
    def paintEvent(self, event):
        painter = QtGui.QPainter(self)
        painter.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)
        
        # 獲取按鈕的實際寬高
        width = self.width()
        height = self.height()
        
        # 設定顏色
        if self.isDown():
            color = QtGui.QColor('#000957')
            border_color = QtGui.QColor('#FFEB00')
        elif self.is_hovered:
            color = QtGui.QColor('#577BC1')
            border_color = QtGui.QColor('#7B9FD3')
        else:
            color = QtGui.QColor('#344CB7')
            border_color = QtGui.QColor('#577BC1')
        
        # 計算三角形座標(留一些邊距)
        margin = 3
        
        # 繪製三角形
        path = QtGui.QPainterPath()
        if self.direction == 'left':
            # 向左的三角形 ◀
            path.moveTo(width - margin, margin)           # 右上
            path.lineTo(width - margin, height - margin)  # 右下
            path.lineTo(margin, height / 2)               # 左中
            path.closeSubpath()
        else:
            # 向右的三角形 ▶
            path.moveTo(margin, margin)                   # 左上
            path.lineTo(margin, height - margin)          # 左下
            path.lineTo(width - margin, height / 2)       # 右中
            path.closeSubpath()
        
        # 繪製陰影效果
        if self.is_hovered:
            painter.setPen(QtCore.Qt.PenStyle.NoPen)
            painter.setBrush(QtGui.QColor(87, 123, 193, 80))
            shadow_path = QtGui.QPainterPath(path)
            painter.drawPath(shadow_path.translated(2, 2))
        
        # 繪製填充
        painter.setBrush(color)
        painter.setPen(QtGui.QPen(border_color, 2))
        painter.drawPath(path)
        
    def enterEvent(self, event):
        self.is_hovered = True
        self.update()
        super().enterEvent(event)
        
    def leaveEvent(self, event):
        self.is_hovered = False
        self.update()
        super().leaveEvent(event)


class SPCApp(QtWidgets.QMainWindow): # 將 QTabWidget 改為 QMainWindow
    def __init__(self):
        super().__init__()

        self.user_settings = QtCore.QSettings("OSAT", "SupplierSPC")
        default_excel_path = resource_path('input/All_Chart_Information.xlsx')
        default_raw_path = resource_path('input/raw_charts/')
        saved_excel_path = self.user_settings.value("workspace/excel_path", default_excel_path, type=str)
        saved_raw_path = self.user_settings.value("workspace/raw_data_directory", default_raw_path, type=str)
        if getattr(sys, 'frozen', False):
            # 打包版優先使用 EXE 同層的外部 input；不存在才沿用使用者上次選擇。
            self.filepath = (
                default_excel_path if os.path.isfile(default_excel_path)
                else saved_excel_path if os.path.isfile(saved_excel_path)
                else default_excel_path
            )
            self.raw_data_directory = (
                default_raw_path if os.path.isdir(default_raw_path)
                else saved_raw_path if os.path.isdir(saved_raw_path)
                else default_raw_path
            )
        else:
            self.filepath = saved_excel_path if os.path.isfile(saved_excel_path) else default_excel_path
            self.raw_data_directory = saved_raw_path if os.path.isdir(saved_raw_path) else default_raw_path
        self.image_path = resource_path('image.png')
        self.results = []
        self.selected_analysis_chart_rows = None

        # 翻譯系統
        self.translator = get_translator()
        saved_language = self.user_settings.value("ui/language", self.translator.current_lang, type=str)
        if saved_language in ("ZH_TW", "EN", "KO"):
            self.translator.current_lang = saved_language
        self.translator.register_observer(self)

        # 性能優化：添加快取
        self.csv_cache = {}  # CSV 文件快取
        self.chart_types_cache = {}  # 數據類型快取
        self.by_tool_median_shift_cache = {}
        
        self.filter_type_combo = None
        self.filter_value_combo = None
        self.header_container = None
        # 新增用於兩個圓餅圖和一個長條圖的 Canvas 屬性
        self.status_pie_canvas = None
        self.processed_violation_pie_canvas = None
        self.anomaly_bar_canvas = None
        # Summary Tab 中圖表相關的屬性
        self.charts_main_layout = None
        self.charts_horizontal_layout = None

        # Summary Tab 中 TableWidget 屬性
        self.violation_table_label = None
        self.violation_table = None

        # QMainWindow 需要一個中央小部件
        self.central_widget = QtWidgets.QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_horizontal_layout = QtWidgets.QHBoxLayout(self.central_widget) # 主要的水平佈局

        self.init_ui()
        saved_geometry = self.user_settings.value("ui/window_geometry")
        if saved_geometry:
            self.restoreGeometry(saved_geometry)
    
    def open_oob_settings(self):
        """打開 OOB 設定對話框"""
        dialog = OOBSettingsDialog(self)
        # 載入當前設定
        dialog.set_settings(self.oob_settings)
        
        # 顯示對話框並等待用戶操作
        if dialog.exec() == QtWidgets.QDialog.DialogCode.Accepted:
            # 用戶點擊保存，獲取新設定
            self.oob_settings = dialog.get_settings()
            self._save_oob_user_settings()
            print(f"OOB 設定已更新: {self.oob_settings}")
        else:
            print("OOB 設定更改已取消")

    def _load_oob_user_settings(self):
        bool_keys = [
            "show_charts_gui", "show_by_tool_charts", "run_by_tool_median_shift",
            "by_tool_use_peer_baseline",
            "use_interactive_charts", "use_batch_id_labels", "custom_time_range_enabled",
            "show_by_tool_color", "show_by_tool_group",
        ]
        for key in bool_keys:
            self.oob_settings[key] = self.user_settings.value(
                f"oob/{key}", self.oob_settings[key], type=bool
            )
        self.oob_settings["by_tool_median_shift_k_threshold"] = self.user_settings.value(
            "oob/by_tool_median_shift_k_threshold",
            self.oob_settings["by_tool_median_shift_k_threshold"],
            type=float
        )
        self.oob_settings["by_tool_peer_gate_bypass_k_threshold"] = self.user_settings.value(
            "oob/by_tool_peer_gate_bypass_k_threshold",
            self.oob_settings["by_tool_peer_gate_bypass_k_threshold"],
            type=float
        )
        saved_percentile_profile = self.user_settings.value("oob/by_tool_percentile_profile_v2")
        self.oob_settings["by_tool_percentile_profile"] = normalize_by_tool_percentile_profile(
            saved_percentile_profile
            if saved_percentile_profile
            else self.oob_settings.get("by_tool_percentile_profile")
        )
        for key in ("start_time", "end_time"):
            saved_value = self.user_settings.value(f"oob/{key}")
            if saved_value:
                parsed = QtCore.QDateTime.fromString(str(saved_value), QtCore.Qt.DateFormat.ISODate)
                if parsed.isValid():
                    self.oob_settings[key] = parsed

    def _save_oob_user_settings(self):
        for key, value in self.oob_settings.items():
            if key == "by_tool_percentile_profile":
                self.user_settings.setValue(
                    "oob/by_tool_percentile_profile_v2",
                    json.dumps(normalize_by_tool_percentile_profile(value), ensure_ascii=False),
                )
                continue
            if isinstance(value, QtCore.QDateTime):
                value = value.toString(QtCore.Qt.DateFormat.ISODate)
            self.user_settings.setValue(f"oob/{key}", value)
    
    def toggle_custom_time_range(self, checked):
        """切換自定義時間範圍的啟用/停用狀態"""
        self.start_datetime_edit.setEnabled(checked)
        self.end_datetime_edit.setEnabled(checked)
        
        # 同時啟用/停用快速選擇按鈕
        for btn in [self.last_7_days_btn, self.last_30_days_btn, self.last_90_days_btn, 
                   self.this_month_btn, self.last_month_btn]:
            btn.setEnabled(checked)
        
        if checked:
            print(" - 已啟用自定義時間範圍")
        else:
            print(" - 已停用自定義時間範圍")

    def set_quick_time_range(self, days):
        """設定快速時間範圍（最近N天）"""
        from datetime import datetime, timedelta
        
        end_time = QtCore.QDateTime.currentDateTime()
        start_time = end_time.addDays(-days)
        
        self.start_datetime_edit.setDateTime(start_time)
        self.end_datetime_edit.setDateTime(end_time)
        
        print(f" - 已設定為最近{days}天的時間範圍")

    def set_this_month_range(self):
        """設定本月時間範圍"""
        from datetime import datetime
        
        now = datetime.now()
        # 本月第一天
        start_of_month = datetime(now.year, now.month, 1)
        # 現在時間
        end_time = now
        
        self.start_datetime_edit.setDateTime(QtCore.QDateTime(start_of_month))
        self.end_datetime_edit.setDateTime(QtCore.QDateTime(end_time))
        
        print(" - 已設定為本月時間範圍")

    def set_last_month_range(self):
        """設定上月時間範圍"""
        from datetime import datetime, timedelta
        from calendar import monthrange
        
        now = datetime.now()
        
        # 上個月的第一天
        if now.month == 1:
            last_month = 12
            last_year = now.year - 1
        else:
            last_month = now.month - 1
            last_year = now.year
            
        start_of_last_month = datetime(last_year, last_month, 1)
        
        # 上個月的最後一天
        days_in_last_month = monthrange(last_year, last_month)[1]
        end_of_last_month = datetime(last_year, last_month, days_in_last_month, 23, 59, 59)
        
        self.start_datetime_edit.setDateTime(QtCore.QDateTime(start_of_last_month))
        self.end_datetime_edit.setDateTime(QtCore.QDateTime(end_of_last_month))
        
        print(" - 已設定為上月時間範圍")

    def init_ui(self):
        self.setWindowTitle(tr("app_title"))
        screen = QtWidgets.QApplication.primaryScreen()
        available_geometry = screen.availableGeometry()  # 使用 availableGeometry() 避開工作列
        w = int(available_geometry.width() * 0.88)
        h = int(available_geometry.height() * 0.72)
        x = available_geometry.x() + max((available_geometry.width() - w) // 2, 0)
        y = available_geometry.y() + max((available_geometry.height() - h) // 2, 0)
        self.setGeometry(x, y, w, h)
        self.setStyleSheet("""
            * {
                color: #000957;
                font-weight: bold;
            }
            /* TabWidget related styles (for oob_system_tabs) */
            QTabWidget::pane {
                border: 1px solid #c4c4c3;
                top: -1px;
                background: #f4f6f9;
            }

            QTabWidget::tab-bar {
                left: 5px;
            }

            QTabBar::tab {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                                            stop: 0 #E1E1E1, stop: 0.4 #DDDDDD,
                                            stop: 0.5 #D8D8D8, stop: 1.0 #D3D3D3);
                border: 1px solid #c4ccff;
                border-bottom-color: #c2c7cb;
                border-top-left-radius: 4px;
                border-top-right-radius: 4px;
                min-width: 8ex;
                padding: 8px;
                font-weight: bold;
                color: #000957;
            }

            QTabBar::tab:selected, QTabBar::tab:hover {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                                            stop: 0 #fafafa, stop: 0.4 #f4f4f4,
                                            stop: 0.5 #e7e7e7, stop: 1.0 #fafafa);
            }

            QTabBar::tab:selected {
                border-color: #c2c7cb;
                border-bottom-color: #f4f6f9;
            }

            QTabBar::tab:!selected {
                margin-top: 2px;
            }

            QWidget {
                font-family: 'Segoe UI', 'Microsoft JhengHei', sans-serif;
                background-color: #f4f6f9;
                color: #000957;
            }
            QLabel {
                font-size: 14px;
                color: #000957;
                background-color: transparent;
            }
            QProgressBar {
                border-radius: 12px;
                height: 25px;
                background: #e0e0e0;
                text-align: center;
                color: #000957;
                margin: 5px;
            }
            QProgressBar::chunk {
                background: linear-gradient(45deg, #344CB7, #577BC1);
                border-radius: 12px;
            }
            QPushButton {
                background-color: #344CB7;
                color: white;
                border-radius: 12px;
                padding: 12px 25px;
                font-size: 16px;
                border: none;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #577BC1;
            }
            QComboBox {
                background-color: white;
                border: 1px solid #344CB7;
                border-radius: 8px;
                padding: 8px;
                color: #000957;
                font-weight: bold;
            }
            QComboBox QAbstractItemView {
                background-color: white;
                selection-background-color: #FFEB00;
                selection-color: #000957;
            }
            QDateTimeEdit {
                background-color: white;
                border: 2px solid #344CB7;
                border-radius: 8px;
                padding: 8px;
                color: #000957;
                font-weight: bold;
                font-size: 14px;
            }
            QDateTimeEdit:focus {
                border-color: #577BC1;
            }
            QDateTimeEdit::drop-down {
                subcontrol-origin: padding;
                subcontrol-position: top right;
                width: 20px;
                border-left-width: 1px;
                border-left-color: #344CB7;
                border-left-style: solid;
                border-top-right-radius: 8px;
                border-bottom-right-radius: 8px;
                background-color: #344CB7;
            }
            QDateTimeEdit::down-arrow {
                image: none;
                border: none;
                width: 0px;
                height: 0px;
                border-left: 6px solid transparent;
                border-right: 6px solid transparent;
                border-top: 8px solid white;
            }
            QCalendarWidget QToolButton {
                background-color: #344CB7;
                color: white;
                border: none;
                border-radius: 4px;
                padding: 5px;
            }
            QCalendarWidget QToolButton:hover {
                background-color: #577BC1;
            }
            QCalendarWidget QMenu {
                background-color: white;
                border: 1px solid #344CB7;
            }
            QScrollArea {
                border: none;
            }
            QVBoxLayout {
                spacing: 10px;
            }
            /* Styles for the left menu buttons */
            QPushButton.menu_button { /* Added a class for menu buttons */
                background-color: #344CB7;
                color: white;
                border-radius: 8px; /* Slightly smaller radius for menu buttons */
                padding: 10px 15px;
                font-size: 14px;
                text-align: left; /* Align text to left */
                border: none;
                font-weight: bold;
            }
            QPushButton.menu_button:hover {
                background-color: #577BC1;
            }
            QPushButton.menu_button:checked { /* Style for selected button */
                background-color: #000957; /* Darker blue when selected */
                border-left: 5px solid #FFEB00; /* Yellow accent on left */
                padding-left: 10px; /* Adjust padding due to border */
            }
        """)

        # --- 左側選單區域 ---
        self.left_menu_widget = QtWidgets.QWidget()
        self.left_menu_widget.setFixedWidth(230) # 設定選單寬度
        self.left_menu_widget.setStyleSheet("background-color: #344CB7;") # 選單背景色
        self.left_menu_layout = QtWidgets.QVBoxLayout(self.left_menu_widget)
        self.left_menu_layout.setAlignment(QtCore.Qt.AlignmentFlag.AlignTop) # 按鈕靠頂部對齊
        self.left_menu_layout.setContentsMargins(10, 20, 10, 10)
        self.left_menu_layout.setSpacing(15) # 選單項目間距

        # 語言切換按鈕（在最上方）
        self.lang_button = QtWidgets.QPushButton(tr("lang_button"))
        self.lang_button.setFixedHeight(32)
        self.lang_button.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self.lang_button.setStyleSheet("""
            QPushButton {
                background-color: rgba(255, 255, 255, 0.2);  /* 半透明白色 */
                color: white;
                border-radius: 16px;
                padding: 0 12px;
                font-size: 13px;
                font-weight: 600;
                border: 1.5px solid rgba(255, 255, 255, 0.5);
            }
            QPushButton:hover {
                background-color: rgba(255, 255, 255, 0.3);
                border-color: white;
            }
            QPushButton:pressed {
                background-color: rgba(255, 255, 255, 0.15);
            }
        """)
        self.lang_button.clicked.connect(self.toggle_language)
        self.left_menu_layout.addWidget(self.lang_button, alignment=QtCore.Qt.AlignmentFlag.AlignCenter)

        # 分隔線優化 (使用半透明白色，融合感更好)
        separator = QtWidgets.QFrame()
        separator.setFrameShape(QtWidgets.QFrame.Shape.HLine)
        # 使用 RGBA 透明度，而不是純白，這樣看起來更精緻
        separator.setStyleSheet("background-color: rgba(255, 255, 255, 0.3); max-height: 1px;")
        self.left_menu_layout.addWidget(separator)

        # 選單按鈕
        self.home_button = self._create_menu_button(tr("home"))
        self.split_data_button = self._create_menu_button(f"1. {tr('split_data')}")
        self.data_check_button = self._create_menu_button(f"2. {tr('data_health_monitor')}")
        self.oob_system_button = self._create_menu_button(f"3. {tr('oob_spc_system')}")
        self.cpk_calculation_button = self._create_menu_button(tr('cpk_calculator'))
        # --- 新增 Tool Matching 按鈕 ---
        self.tool_matching_button = self._create_menu_button(tr('tool_matching'))
        # --- 新增 CL Tighten Calculator 按鈕 ---
        self.cl_tighten_button = self._create_menu_button(tr('cl_tighten'))
        self.left_menu_layout.addWidget(self.home_button)
        self.core_section_label = self._create_menu_section_label(tr("core_workflow", "核心流程"))
        self.left_menu_layout.addWidget(self.core_section_label)
        self.left_menu_layout.addWidget(self.split_data_button)
        self.left_menu_layout.addWidget(self.data_check_button)
        self.left_menu_layout.addWidget(self.oob_system_button)
        self.tools_section_label = self._create_menu_section_label(tr("analysis_tools", "分析工具"))
        self.left_menu_layout.addWidget(self.tools_section_label)
        self.left_menu_layout.addWidget(self.cpk_calculation_button)
        self.left_menu_layout.addWidget(self.tool_matching_button)
        self.left_menu_layout.addWidget(self.cl_tighten_button)
        self.left_menu_layout.addStretch()
        # 將左側選單添加到主水平佈局
        self.main_horizontal_layout.addWidget(self.left_menu_widget)
        
        # --- 摺疊/展開按鈕 (使用三角形按鈕) ---
        self.toggle_menu_button = TriangleButton(direction='left')
        self.toggle_menu_button.clicked.connect(self.toggle_left_menu)
        self.main_horizontal_layout.addWidget(self.toggle_menu_button)

        # --- 右側內容區域：資料來源狀態列 + QStackedWidget ---
        self.right_content_widget = QtWidgets.QWidget()
        self.right_content_layout = QtWidgets.QVBoxLayout(self.right_content_widget)
        self.right_content_layout.setContentsMargins(0, 0, 0, 0)
        self.right_content_layout.setSpacing(0)
        self.workspace_header = self._create_workspace_header()
        self.right_content_layout.addWidget(self.workspace_header)
        self.content_stacked_widget = QtWidgets.QStackedWidget()
        self.right_content_layout.addWidget(self.content_stacked_widget, 1)
        self.main_horizontal_layout.addWidget(self.right_content_widget, 1)

        # 1. 首頁內容
        self.home_page = self._create_home_page()
        self.content_stacked_widget.addWidget(self.home_page)

        # 2. 拆分資料頁面內容
        self.split_data_page = self._create_split_data_page()
        self.content_stacked_widget.addWidget(self.split_data_page)

        # 3. OOB System 頁面內容 (包含 Chart Processing 和 Summary Dashboard)
        self.oob_system_tabs = QtWidgets.QTabWidget()

        # 4. Tool Matching 頁面內容
        self.tool_matching_page = self._create_tool_matching_page()
        self.content_stacked_widget.addWidget(self.tool_matching_page)
        
        # 5. CL Tighten Calculator 頁面內容
        self.cl_tighten_page = self._create_cl_tighten_page()
        self.content_stacked_widget.addWidget(self.cl_tighten_page)
        
        self.oob_system_tabs.setObjectName("OOBSystemTabs") # 給予一個名稱以便於樣式控制
        # [NEW] 6. Data Health Check 頁面
        self.data_check_page = self._create_data_check_page()
        self.content_stacked_widget.addWidget(self.data_check_page)

        # --- 建立第一個分頁 (圖表處理與顯示) ---
        self.processing_tab_widget = QtWidgets.QWidget()
        processing_layout = QtWidgets.QVBoxLayout(self.processing_tab_widget)
        processing_layout.setSpacing(15)
        processing_layout.setContentsMargins(20, 20, 20, 20)

        # 儲存設定（預設值）
        self.oob_settings = {
            'show_charts_gui': True,
            'show_by_tool_charts': False,
            'run_by_tool_median_shift': False,
            'by_tool_use_peer_baseline': True,
            'by_tool_median_shift_k_threshold': 2,
            'by_tool_peer_gate_bypass_k_threshold': 5,
            'by_tool_percentile_profile': default_by_tool_percentile_profile(),
            'use_interactive_charts': True,
            'use_batch_id_labels': False,
            'custom_time_range_enabled': False,
            'start_time': QtCore.QDateTime.currentDateTime().addDays(-30),
            'end_time': QtCore.QDateTime.currentDateTime(),
            # 額外的顯示選項（可在 OOB 設定中新增切換）
            'show_by_tool_color': True,
            'show_by_tool_group': True
        }
        self._load_oob_user_settings()
        
        # 按鈕區域 - 水平佈局
        button_layout = QHBoxLayout()
        button_layout.setSpacing(10)
        
        # 設定按鈕
        self.settings_button = QtWidgets.QPushButton(f"⚙️ {tr('settings')}")
        self.settings_button.setMinimumHeight(45)
        self.settings_button.setMinimumWidth(120)
        self.settings_button.setFont(get_app_font(11))
        self.settings_button.setStyleSheet("""
            QPushButton {
                background-color: #f8f9fa;
                color: #333;
                border: 2px solid #dee2e6;
                border-radius: 8px;
                padding: 8px 15px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #e9ecef;
                border-color: #adb5bd;
            }
            QPushButton:pressed {
                background-color: #dee2e6;
            }
        """)
        self.settings_button.clicked.connect(self.open_oob_settings)
        self.settings_button.setToolTip(tr("oob_settings_hint", "設定圖表顯示、日期範圍與 By Tool 分析選項"))
        button_layout.addWidget(self.settings_button)
        
        # 啟動按鈕
        self.start_button = QtWidgets.QPushButton(f"▶ {tr('start_process')}")
        self.start_button.setStyleSheet("""
            QPushButton {
                background-color: #344CB7;
                color: white;
                border: none;
                border-radius: 8px;
                padding: 10px 20px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #577BC1;
            }
            QPushButton:pressed {
                background-color: #000957;
            }
            QPushButton:disabled {
                background-color: #cccccc;
                color: #666666;
            }
        """)
        self.start_button.clicked.connect(self.process_charts)
        self.start_button.setToolTip(tr("start_oob_hint", "使用目前資料來源執行 OOB / SPC 分析"))
        self.start_button.setShortcut(QtGui.QKeySequence("Ctrl+Return"))
        button_layout.addWidget(self.start_button)

        self.cancel_process_button = QtWidgets.QPushButton(tr("cancel", "取消"))
        self.cancel_process_button.setEnabled(False)
        self.cancel_process_button.clicked.connect(self.request_oob_cancel)
        button_layout.addWidget(self.cancel_process_button)

        self.open_results_button = QtWidgets.QPushButton(tr("open_results", "開啟結果"))
        self.open_results_button.setEnabled(os.path.isfile(resource_path("result_with_images.xlsx")))
        self.open_results_button.setToolTip(tr("open_results_hint", "開啟最近一次產生的 Excel 結果"))
        self.open_results_button.clicked.connect(self.open_oob_results)
        button_layout.addWidget(self.open_results_button)

        self.export_oob_ppt_button = QtWidgets.QPushButton("Export OOB Alarm PPT")
        self.export_oob_ppt_button.setEnabled(False)
        self.export_oob_ppt_button.hide()
        self.export_oob_ppt_button.clicked.connect(self.export_oob_alarm_ppt)
        button_layout.addWidget(self.export_oob_ppt_button)
        
        # Compact progress bar alongside the action buttons.
        self.progress_bar = ModernProgressBar()
        self.progress_bar.setFixedHeight(35)
        self.progress_bar.setFixedWidth(300)
        self.progress_bar.hide()  # 初始隱藏，啟動時再顯示
        button_layout.addWidget(self.progress_bar)
        button_layout.addStretch()
        processing_layout.addLayout(button_layout)
        
        # 圖表顯示區域
        self.image_container = QtWidgets.QScrollArea(self)
        self.image_container.setWidgetResizable(True)
        self.image_container.setMinimumHeight(400)
        processing_layout.addWidget(self.image_container, 1)

        self.image_grid_widget = QtWidgets.QWidget()
        self.image_grid_layout = QtWidgets.QGridLayout(self.image_grid_widget)
        self.image_grid_layout.setSpacing(5)       # 將整體間距從 20 縮減到 5
        self.image_grid_layout.setHorizontalSpacing(10) # 專門控制左右間距
        self.image_container.setWidget(self.image_grid_widget)
        self._add_oob_empty_state()
        
        # 將 Chart Processing Tab 添加到 oob_system_tabs
        self.oob_system_tabs.addTab(self.processing_tab_widget, tr("chart_processing"))


        # --- 建立第二個分頁 (Summary Dashboard) ---
        # 正確建立 summary dashboard 與其屬性
        self.setup_summary_dashboard_tab()
        self.oob_system_tabs.addTab(self.summary_tab_widget, tr("summary_dashboard_tab"))

        # 將 OOB System 整個 QTabWidget 添加到 content_stacked_widget
        self.content_stacked_widget.addWidget(self.oob_system_tabs)

        # --- 新增 Cpk Calculator 頁面內容到 stacked widget ---
        self.cpk_calculation_page = self._create_cpk_calculation_page()
        self.content_stacked_widget.addWidget(self.cpk_calculation_page)


        # 連接選單按鈕到 QStackedWidget 的頁面切換（只切換頁面，不手動 setChecked）
        self.home_button.clicked.connect(lambda: (self.content_stacked_widget.setCurrentWidget(self.home_page), self.toggle_menu_button.hide()))
        self.split_data_button.clicked.connect(lambda: (self.content_stacked_widget.setCurrentWidget(self.split_data_page), self.toggle_menu_button.hide()))
        self.oob_system_button.clicked.connect(lambda: (self.content_stacked_widget.setCurrentWidget(self.oob_system_tabs), self.toggle_menu_button.show()))
        self.cpk_calculation_button.clicked.connect(lambda: (self.content_stacked_widget.setCurrentWidget(self.cpk_calculation_page), self.toggle_menu_button.hide()))
        self.tool_matching_button.clicked.connect(lambda: (self.content_stacked_widget.setCurrentWidget(self.tool_matching_page), self.toggle_menu_button.hide()))
        self.cl_tighten_button.clicked.connect(lambda: (self.content_stacked_widget.setCurrentWidget(self.cl_tighten_page), self.toggle_menu_button.hide()))
        self.data_check_button.clicked.connect(lambda: (self.content_stacked_widget.setCurrentWidget(self.data_check_page), self.toggle_menu_button.hide()))
        # === QButtonGroup 互斥設定與預設選中 ===
        self.menu_button_group = QtWidgets.QButtonGroup(self)
        self.menu_button_group.addButton(self.home_button)
        self.menu_button_group.addButton(self.split_data_button)
        self.menu_button_group.addButton(self.oob_system_button)
        self.menu_button_group.addButton(self.cpk_calculation_button)
        self.menu_button_group.addButton(self.tool_matching_button)
        self.menu_button_group.addButton(self.cl_tighten_button)
        self.menu_button_group.setExclusive(True)
        self.home_button.setChecked(True)
        self.menu_button_group.addButton(self.data_check_button)
        
        # 預設隱藏摺疊按鈕（因為首頁不需要）
        self.toggle_menu_button.hide()
        self._refresh_workspace_status()
        QtGui.QShortcut(QtGui.QKeySequence("Ctrl+1"), self, activated=lambda: self._navigate_to("split"))
        QtGui.QShortcut(QtGui.QKeySequence("Ctrl+2"), self, activated=lambda: self._navigate_to("health"))
        QtGui.QShortcut(QtGui.QKeySequence("Ctrl+3"), self, activated=lambda: self._navigate_to("oob"))

    def _create_menu_section_label(self, text):
        label = QtWidgets.QLabel(text)
        label.setStyleSheet(
            "color: rgba(255,255,255,0.72); background: transparent; "
            "font-size: 11px; font-weight: 700; padding: 8px 10px 0 10px;"
        )
        return label

    def _create_workspace_header(self):
        header = QtWidgets.QFrame()
        header.setObjectName("WorkspaceHeader")
        header.setStyleSheet("""
            QFrame#WorkspaceHeader {
                background: #FFFFFF;
                border-bottom: 1px solid #E2E8F0;
            }
            QLabel#WorkspaceTitle {
                color: #0F172A; font-size: 13px; font-weight: 700;
                background-color: transparent;
            }
            QLabel#WorkspaceDetails {
                color: #64748B; font-size: 12px; font-weight: 400;
                background-color: transparent;
            }
            QPushButton {
                background: #FFFFFF; color: #344CB7; border: 1px solid #C7D2FE;
                border-radius: 6px; padding: 6px 12px; font-size: 12px;
            }
            QPushButton:hover { background: #EEF2FF; }
        """)
        layout = QtWidgets.QHBoxLayout(header)
        layout.setContentsMargins(18, 10, 18, 10)
        info_layout = QtWidgets.QVBoxLayout()
        info_layout.setSpacing(2)
        self.workspace_title_label = QtWidgets.QLabel(tr("current_data_source", "目前資料來源"))
        self.workspace_title_label.setObjectName("WorkspaceTitle")
        self.workspace_details_label = QtWidgets.QLabel()
        self.workspace_details_label.setObjectName("WorkspaceDetails")
        self.workspace_details_label.setTextInteractionFlags(QtCore.Qt.TextInteractionFlag.TextSelectableByMouse)
        info_layout.addWidget(self.workspace_title_label)
        info_layout.addWidget(self.workspace_details_label)
        layout.addLayout(info_layout, 1)
        self.change_workspace_button = QtWidgets.QPushButton(tr("change_data_source", "更換資料"))
        self.change_workspace_button.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self.change_workspace_button.clicked.connect(self.choose_workspace_sources)
        layout.addWidget(self.change_workspace_button)
        return header

    def _refresh_workspace_status(self):
        excel_name = os.path.basename(self.filepath) if self.filepath else "-"
        raw_name = os.path.basename(os.path.normpath(self.raw_data_directory)) if self.raw_data_directory else "-"
        try:
            csv_count = sum(1 for name in os.listdir(self.raw_data_directory) if name.lower().endswith(".csv"))
        except OSError:
            csv_count = 0
        self.workspace_details_label.setText(
            tr("workspace_details", "Excel：{excel}　Raw Data：{raw}　CSV：{count} 個").format(
                excel=excel_name, raw=raw_name, count=csv_count
            )
        )
        self.workspace_details_label.setToolTip(
            f"{tr('excel_file', 'Excel')}: {self.filepath}\n"
            f"{tr('raw_data_folder', 'Raw Data')}: {self.raw_data_directory}"
        )
        self._refresh_home_status()

    def choose_workspace_sources(self):
        excel_path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            tr("select_chart_information", "選擇 Chart Information Excel"),
            os.path.dirname(self.filepath) if self.filepath else resource_path("input"),
            "Excel Files (*.xlsx *.xls)"
        )
        if not excel_path:
            return
        raw_dir = QtWidgets.QFileDialog.getExistingDirectory(
            self,
            tr("select_raw_data_folder", "選擇 Raw Data 資料夾"),
            self.raw_data_directory or resource_path("input")
        )
        if not raw_dir:
            return
        self.apply_workspace_paths(excel_path, raw_dir)

    def apply_workspace_paths(self, excel_path, raw_dir):
        self.filepath = os.path.normpath(excel_path)
        self.raw_data_directory = os.path.normpath(raw_dir)
        self.user_settings.setValue("workspace/excel_path", self.filepath)
        self.user_settings.setValue("workspace/raw_data_directory", self.raw_data_directory)
        if hasattr(self, "data_check_page"):
            self.data_check_page.update_paths(self.filepath, self.raw_data_directory)
        if hasattr(self, "cl_tighten_page"):
            self.cl_tighten_page.filepath = self.filepath
            self.cl_tighten_page.raw_data_directory = self.raw_data_directory
        if hasattr(self, "tool_matching_page") and hasattr(self.tool_matching_page, "update_paths"):
            self.tool_matching_page.update_paths(self.filepath, self.raw_data_directory)
        if hasattr(self, "cpk_calculation_page") and hasattr(self.cpk_calculation_page, "update_paths"):
            self.cpk_calculation_page.update_paths(self.filepath, self.raw_data_directory)
        self.csv_cache.clear()
        self.results = []
        if hasattr(self, "image_grid_layout"):
            self.clear_image_grid()
            self._add_oob_empty_state()
        self._refresh_workspace_status()

    def _navigate_to(self, page_name):
        pages = {
            "home": ("home_page", "home_button"),
            "split": ("split_data_page", "split_data_button"),
            "health": ("data_check_page", "data_check_button"),
            "oob": ("oob_system_tabs", "oob_system_button"),
            "cpk": ("cpk_calculation_page", "cpk_calculation_button"),
            "matching": ("tool_matching_page", "tool_matching_button"),
            "cl": ("cl_tighten_page", "cl_tighten_button"),
        }
        page_attr, button_attr = pages[page_name]
        page = getattr(self, page_attr, None)
        button = getattr(self, button_attr, None)
        if page is not None:
            self.content_stacked_widget.setCurrentWidget(page)
        if button is not None:
            button.setChecked(True)

    def _refresh_home_status(self):
        if not hasattr(self, "home_source_value"):
            return
        excel_ok = os.path.isfile(self.filepath)
        raw_ok = os.path.isdir(self.raw_data_directory)
        try:
            csv_count = sum(1 for name in os.listdir(self.raw_data_directory) if name.lower().endswith(".csv"))
        except OSError:
            csv_count = 0
        self.home_source_value.setText(os.path.basename(self.filepath) if excel_ok else tr("file_not_found", "找不到檔案"))
        self.home_raw_value.setText(tr("csv_file_count", "{count} 個 CSV").format(count=csv_count))
        ready = excel_ok and raw_ok and csv_count > 0
        self.home_ready_value.setText(tr("ready_for_analysis", "可以開始分析") if ready else tr("data_setup_required", "需要設定資料"))
        self.home_ready_value.setStyleSheet(f"color: {'#059669' if ready else '#DC2626'}; font-weight: 700;")
        self.home_last_run_value.setText(
            self.user_settings.value("history/last_oob_run", tr("never_run", "尚未執行"), type=str)
        )

    def _refresh_home_texts(self):
        if not hasattr(self, "home_title_label"):
            return
        self.home_eyebrow_label.setText(tr("guided_workflow", "引導式工作流程"))
        self.home_title_label.setText(tr("home_welcome", "歡迎使用 Supplier SPC"))
        self.home_subtitle_label.setText(
            tr("home_subtitle", "依照三個步驟完成資料準備、健檢與 OOB 分析，或直接使用下方分析工具。")
        )
        self.home_workflow_label.setText(tr("core_workflow", "核心流程"))
        self.home_tools_label.setText(tr("analysis_tools", "分析工具"))
        for label, text in zip(self.home_status_title_labels, [
            tr("chart_information", "Chart Information"),
            tr("raw_data", "Raw Data"),
            tr("analysis_readiness", "分析狀態"),
            tr("last_analysis", "上次分析"),
        ]):
            label.setText(text)
        step_texts = {
            "split": (
                tr("split_data", "資料拆分"),
                tr("home_split_desc", "匯入原始 CSV、預覽格式並產生標準 raw charts。"),
                tr("start", "開始"),
            ),
            "health": (
                tr("data_health_monitor", "資料健檢"),
                tr("home_health_desc", "先確認 Excel 設定、CSV 欄位與資料完整性。"),
                tr("start_check", "開始檢查"),
            ),
            "oob": (
                tr("oob_spc_system", "OOB / SPC 分析"),
                tr("home_oob_desc", "產生管制圖、異常規則結果與摘要儀表板。"),
                tr("start_analysis", "開始分析"),
            ),
        }
        for page, values in step_texts.items():
            title_label, body_label, action_button = self.home_step_cards[page]
            title_label.setText(values[0])
            body_label.setText(values[1])
            action_button.setText(values[2])
        self.home_tool_buttons["cpk"].setText(tr("cpk_calculator", "Cpk Calculator"))
        self.home_tool_buttons["matching"].setText(tr("tool_matching", "Tool Matching"))
        self.home_tool_buttons["cl"].setText(tr("cl_tighten", "CL Tighten"))

    def closeEvent(self, event):
        self.user_settings.setValue("ui/window_geometry", self.saveGeometry())
        self.user_settings.setValue("ui/language", self.translator.current_lang)
        self.user_settings.sync()
        super().closeEvent(event)
    def _create_tool_matching_page(self):
        """
        建立 Tool Matching 頁面 (Widget)。
        """
        from tool_matching_widget import ToolMatchingWidget
        widget = ToolMatchingWidget(self)
        return widget

    # --- 新增輔助方法用於建立選單按鈕 ---
    def _create_menu_button(self, text):
        button = QtWidgets.QPushButton(text)
        button.setCheckable(True) # Make button checkable for selection feedback
        button.setFont(get_app_font(14, QtGui.QFont.Weight.Bold))
        button.setStyleSheet("QPushButton.menu_button { background-color: #344CB7; color: white; border-radius: 8px; padding: 10px 15px; font-size: 14px; text-align: left; border: none; font-weight: bold; }"
                             "QPushButton.menu_button:hover { background-color: #577BC1; }"
                             "QPushButton.menu_button:checked { background-color: #000957; border-left: 5px solid #FFEB00; padding-left: 10px; }")
        # Apply the class for styling
        button.setProperty("class", "menu_button")
        return button

    def toggle_left_menu(self):
        """摺疊/展開左側選單"""
        if self.left_menu_widget.isVisible():
            # 隱藏左側選單
            self.left_menu_widget.hide()
            self.toggle_menu_button.direction = 'right'
            self.toggle_menu_button.update()
        else:
            # 顯示左側選單
            self.left_menu_widget.show()
            self.toggle_menu_button.direction = 'left'
            self.toggle_menu_button.update()
    
    def toggle_language(self):
        """切換語言"""
        new_lang = self.translator.toggle_language()
        self.user_settings.setValue("ui/language", new_lang)
        print(f"Language switched to: {new_lang}")
        # 更新語言按鈕文字
        self.lang_button.setText(tr("lang_button"))
    
    def refresh_ui_texts(self):
        """刷新所有UI文字（當語言切換時被調用）"""
        # 更新視窗標題
        self.setWindowTitle(tr("app_title"))
        
        # 更新左側選單按鈕
        self.home_button.setText(tr("home"))
        self.split_data_button.setText(f"1. {tr('split_data')}")
        self.data_check_button.setText(f"2. {tr('data_health_monitor')}")
        self.oob_system_button.setText(f"3. {tr('oob_spc_system')}")
        self.cpk_calculation_button.setText(tr('cpk_calculator'))
        self.tool_matching_button.setText(tr('tool_matching'))
        self.cl_tighten_button.setText(tr('cl_tighten'))
        if hasattr(self, "core_section_label"):
            self.core_section_label.setText(tr("core_workflow", "核心流程"))
            self.tools_section_label.setText(tr("analysis_tools", "分析工具"))
            self.workspace_title_label.setText(tr("current_data_source", "目前資料來源"))
            self.change_workspace_button.setText(tr("change_data_source", "更換資料"))
            self._refresh_workspace_status()
            self._refresh_home_texts()
        
        # 更新按鈕文字
        if hasattr(self, 'settings_button'):
            self.settings_button.setText(f"⚙️ {tr('settings')}")
        
        if hasattr(self, 'start_button'):
            self.start_button.setText(f"▶ {tr('start_process')}")
            self.open_results_button.setText(tr("open_results", "開啟結果"))
            self.cancel_process_button.setText(tr("cancel", "取消"))
        
        # 更新 OOB System 標籤頁標題
        if hasattr(self, 'oob_system_tabs'):
            self.oob_system_tabs.setTabText(0, tr("chart_processing"))
            self.oob_system_tabs.setTabText(1, tr("summary_dashboard_tab"))
        
        # 更新 Summary Dashboard 標籤
        if hasattr(self, 'summary_title_label'):
            self.summary_title_label.setText(f"<b>{tr('summary_dashboard')}</b><br><span style='font-size:12px; color:#64748B; font-weight:400;'>OOB / SPC health overview</span>")
            self.violation_table_label.setText(f"<b>{tr('charts_with_anomalies_details')}</b>")
            self.violation_search_input.setPlaceholderText(
                tr("search_group_chart", "搜尋 Group 或 Chart")
            )
            if hasattr(self, 'violation_type_combo'):
                selected_filter = self.violation_type_combo.currentIndex()
                self.violation_type_combo.blockSignals(True)
                self.violation_type_combo.clear()
                self.violation_type_combo.addItems(get_violation_filter_labels())
                self.violation_type_combo.setCurrentIndex(max(0, selected_filter))
                self.violation_type_combo.blockSignals(False)
                self.filter_violation_table()
            # 更新表頭
            headers = [tr('group_name'), tr('chart_name'), tr('ooc_count'), tr('oos_count', 'OOS Count'), tr('we_rules'), tr('oob_rules')]
            self.violation_table.setHorizontalHeaderLabels(headers)
            
            # 更新統計數字標籤的前綴文字（保留數字部分）
            if hasattr(self, 'total_charts_label_summary'):
                # 提取當前數字（如果存在）
                current_text = self.total_charts_label_summary.text()
                # 檢查是否包含數字
                if ':' in current_text:
                    number_part = current_text.split(':', 1)[1].strip() if ':' in current_text else current_text.split(' ')[-1]
                    self.total_charts_label_summary.setText(f"{tr('total_charts')} {number_part}")
                elif ' ' in current_text and current_text.split(' ')[-1].replace('N/A', '').replace(',', '').isdigit():
                    number_part = current_text.split(' ')[-1]
                    self.total_charts_label_summary.setText(f"{tr('total_charts')} {number_part}")
                else:
                    self.total_charts_label_summary.setText(f"{tr('total_charts')} N/A")
            
            if hasattr(self, 'processed_charts_label_summary'):
                current_text = self.processed_charts_label_summary.text()
                if ':' in current_text:
                    number_part = current_text.split(':', 1)[1].strip() if ':' in current_text else current_text.split(' ')[-1]
                    self.processed_charts_label_summary.setText(f"{tr('processed_successfully')} {number_part}")
                elif ' ' in current_text and current_text.split(' ')[-1].replace('N/A', '').replace(',', '').isdigit():
                    number_part = current_text.split(' ')[-1]
                    self.processed_charts_label_summary.setText(f"{tr('processed_successfully')} {number_part}")
                else:
                    self.processed_charts_label_summary.setText(f"{tr('processed_successfully')} N/A")
            
            if hasattr(self, 'skipped_charts_label_summary'):
                current_text = self.skipped_charts_label_summary.text()
                if ':' in current_text:
                    number_part = current_text.split(':', 1)[1].strip() if ':' in current_text else current_text.split(' ')[-1]
                    self.skipped_charts_label_summary.setText(f"{tr('no_data_charts')} {number_part}")
                elif ' ' in current_text and current_text.split(' ')[-1].replace('N/A', '').replace(',', '').isdigit():
                    number_part = current_text.split(' ')[-1]
                    self.skipped_charts_label_summary.setText(f"{tr('no_data_charts')} {number_part}")
                else:
                    self.skipped_charts_label_summary.setText(f"{tr('no_data_charts')} N/A")
            
            if hasattr(self, 'ooc_charts_label_summary'):
                current_text = self.ooc_charts_label_summary.text()
                if ':' in current_text:
                    number_part = current_text.split(':', 1)[1].strip() if ':' in current_text else current_text.split(' ')[-1]
                    self.ooc_charts_label_summary.setText(f"{tr('charts_with_ooc')} {number_part}")
                elif ' ' in current_text and current_text.split(' ')[-1].replace('N/A', '').replace(',', '').isdigit():
                    number_part = current_text.split(' ')[-1]
                    self.ooc_charts_label_summary.setText(f"{tr('charts_with_ooc')} {number_part}")
                else:
                    self.ooc_charts_label_summary.setText(f"{tr('charts_with_ooc')} N/A")

            if hasattr(self, 'oos_charts_label_summary'):
                current_text = self.oos_charts_label_summary.text()
                number_part = current_text.split()[-1] if current_text.split() else 'N/A'
                if not number_part.replace(',', '').isdigit():
                    number_part = 'N/A'
                self.oos_charts_label_summary.setText(
                    f"{tr('charts_with_oos', '含 OOS 圖表：')} {number_part}"
                )

            if hasattr(self, 'record_risk_charts_label_summary'):
                current_text = self.record_risk_charts_label_summary.text()
                number_part = current_text.split()[-1] if current_text.split() else 'N/A'
                if not number_part.replace(',', '').isdigit():
                    number_part = 'N/A'
                self.record_risk_charts_label_summary.setText(
                    f"{tr('charts_with_record_risk', 'Record High/Low Medium+：')} {number_part}"
                )
            
            if hasattr(self, 'we_count_charts_label_summary'):
                current_text = self.we_count_charts_label_summary.text()
                if ':' in current_text:
                    number_part = current_text.split(':', 1)[1].strip() if ':' in current_text else current_text.split(' ')[-1]
                    self.we_count_charts_label_summary.setText(f"{tr('charts_with_we_rule')} {number_part}")
                elif ' ' in current_text and current_text.split(' ')[-1].replace('N/A', '').replace(',', '').isdigit():
                    number_part = current_text.split(' ')[-1]
                    self.we_count_charts_label_summary.setText(f"{tr('charts_with_we_rule')} {number_part}")
                else:
                    self.we_count_charts_label_summary.setText(f"{tr('charts_with_we_rule')} N/A")
            
            if hasattr(self, 'oob_charts_label_summary'):
                current_text = self.oob_charts_label_summary.text()
                if ':' in current_text:
                    number_part = current_text.split(':', 1)[1].strip() if ':' in current_text else current_text.split(' ')[-1]
                    self.oob_charts_label_summary.setText(f"{tr('charts_with_oob')} {number_part}")
                elif ' ' in current_text and current_text.split(' ')[-1].replace('N/A', '').replace(',', '').isdigit():
                    number_part = current_text.split(' ')[-1]
                    self.oob_charts_label_summary.setText(f"{tr('charts_with_oob')} {number_part}")
                else:
                    self.oob_charts_label_summary.setText(f"{tr('charts_with_oob')} N/A")
            
            # 重新繪製圖表以使用新語言
            self.refresh_summary_charts()
        
        # 更新子 Widget
        if hasattr(self, 'split_data_page') and hasattr(self.split_data_page, 'refresh_ui_texts'):
            self.split_data_page.refresh_ui_texts()
        
        if hasattr(self, 'cl_tighten_page') and hasattr(self.cl_tighten_page, 'refresh_ui_texts'):
            self.cl_tighten_page.refresh_ui_texts()
        
        if hasattr(self, 'tool_matching_page') and hasattr(self.tool_matching_page, 'refresh_ui_texts'):
            self.tool_matching_page.refresh_ui_texts()
        
        if hasattr(self, 'data_check_page') and hasattr(self.data_check_page, 'refresh_ui_texts'):
            self.data_check_page.refresh_ui_texts()
        
        print(f"UI texts refreshed to {self.translator.current_lang}")


    # --- 新增首頁和拆分資料頁面的佔位符方法 ---
    def _create_home_page(self):
        widget = QtWidgets.QWidget()
        widget.setObjectName("HomePage")
        widget.setStyleSheet("""
            QWidget#HomePage { background: #F4F6F9; }
            QFrame#HomeStatusCard, QFrame#HomeStepCard {
                background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 10px;
            }
            QLabel#HomeEyebrow { color: #344CB7; font-size: 12px; font-weight: 700; }
            QLabel#HomeTitle { color: #0F172A; font-size: 28px; font-weight: 800; }
            QLabel#HomeSubtitle { color: #64748B; font-size: 14px; font-weight: 400; }
            QLabel#HomeCardTitle { color: #0F172A; font-size: 16px; font-weight: 700; }
            QLabel#HomeCardBody { color: #64748B; font-size: 12px; font-weight: 400; }
        """)
        layout = QtWidgets.QVBoxLayout(widget)
        layout.setContentsMargins(36, 30, 36, 30)
        layout.setSpacing(20)

        self.home_eyebrow_label = QtWidgets.QLabel(tr("guided_workflow", "GUIDED WORKFLOW"))
        self.home_eyebrow_label.setObjectName("HomeEyebrow")
        self.home_title_label = QtWidgets.QLabel(tr("home_welcome", "歡迎使用 Supplier SPC"))
        self.home_title_label.setObjectName("HomeTitle")
        self.home_subtitle_label = QtWidgets.QLabel(
            tr("home_subtitle", "依照三個步驟完成資料準備、健檢與 OOB 分析，或直接使用下方分析工具。")
        )
        self.home_subtitle_label.setObjectName("HomeSubtitle")
        self.home_subtitle_label.setWordWrap(True)
        layout.addWidget(self.home_eyebrow_label)
        layout.addWidget(self.home_title_label)
        layout.addWidget(self.home_subtitle_label)

        status_card = QtWidgets.QFrame()
        status_card.setObjectName("HomeStatusCard")
        status_layout = QtWidgets.QGridLayout(status_card)
        status_layout.setContentsMargins(20, 16, 20, 16)
        status_layout.setHorizontalSpacing(28)
        status_fields = [
            (tr("chart_information", "Chart Information"), "home_source_value"),
            (tr("raw_data", "Raw Data"), "home_raw_value"),
            (tr("analysis_readiness", "分析狀態"), "home_ready_value"),
            (tr("last_analysis", "上次分析"), "home_last_run_value"),
        ]
        self.home_status_title_labels = []
        for column, (title, attr_name) in enumerate(status_fields):
            title_label = QtWidgets.QLabel(title)
            title_label.setObjectName("HomeCardBody")
            self.home_status_title_labels.append(title_label)
            value_label = QtWidgets.QLabel("-")
            value_label.setObjectName("HomeCardTitle")
            setattr(self, attr_name, value_label)
            status_layout.addWidget(title_label, 0, column)
            status_layout.addWidget(value_label, 1, column)
        change_button = QtWidgets.QPushButton(tr("change_data_source", "更換資料"))
        change_button.clicked.connect(self.choose_workspace_sources)
        status_layout.addWidget(change_button, 0, 4, 2, 1)
        layout.addWidget(status_card)

        self.home_workflow_label = QtWidgets.QLabel(tr("core_workflow", "核心流程"))
        self.home_workflow_label.setObjectName("HomeCardTitle")
        layout.addWidget(self.home_workflow_label)
        self.home_step_cards = {}
        workflow_layout = QtWidgets.QHBoxLayout()
        workflow_layout.setSpacing(14)
        workflow_layout.addWidget(self._make_home_step_card(
            "1", tr("split_data", "資料拆分"),
            tr("home_split_desc", "匯入原始 CSV、預覽格式並產生標準 raw charts。"),
            tr("start", "開始"), "split"
        ))
        workflow_layout.addWidget(self._make_home_step_card(
            "2", tr("data_health_monitor", "資料健檢"),
            tr("home_health_desc", "先確認 Excel 設定、CSV 欄位與資料完整性。"),
            tr("start_check", "開始檢查"), "health"
        ))
        workflow_layout.addWidget(self._make_home_step_card(
            "3", tr("oob_spc_system", "OOB / SPC 分析"),
            tr("home_oob_desc", "產生管制圖、異常規則結果與摘要儀表板。"),
            tr("start_analysis", "開始分析"), "oob"
        ))
        layout.addLayout(workflow_layout)

        self.home_tools_label = QtWidgets.QLabel(tr("analysis_tools", "分析工具"))
        self.home_tools_label.setObjectName("HomeCardTitle")
        layout.addWidget(self.home_tools_label)
        tool_layout = QtWidgets.QHBoxLayout()
        tool_layout.setSpacing(10)
        self.home_tool_buttons = {}
        for title, page_name in [
            (tr("cpk_calculator", "Cpk Calculator"), "cpk"),
            (tr("tool_matching", "Tool Matching"), "matching"),
            (tr("cl_tighten", "CL Tighten"), "cl"),
        ]:
            button = QtWidgets.QPushButton(title)
            button.setMinimumHeight(44)
            button.clicked.connect(lambda checked=False, page=page_name: self._navigate_to(page))
            tool_layout.addWidget(button)
            self.home_tool_buttons[page_name] = button
        tool_layout.addStretch()
        layout.addLayout(tool_layout)
        layout.addStretch()
        return widget

    def _make_home_step_card(self, number, title, description, action_text, page_name):
        card = QtWidgets.QFrame()
        card.setObjectName("HomeStepCard")
        card.setMinimumHeight(170)
        card_layout = QtWidgets.QVBoxLayout(card)
        card_layout.setContentsMargins(18, 16, 18, 16)
        number_label = QtWidgets.QLabel(number)
        number_label.setFixedSize(30, 30)
        number_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        number_label.setStyleSheet(
            "background:#EEF2FF; color:#344CB7; border-radius:15px; font-size:13px; font-weight:800;"
        )
        title_label = QtWidgets.QLabel(title)
        title_label.setObjectName("HomeCardTitle")
        body_label = QtWidgets.QLabel(description)
        body_label.setObjectName("HomeCardBody")
        body_label.setWordWrap(True)
        action_button = QtWidgets.QPushButton(action_text)
        action_button.setMinimumHeight(38)
        action_button.clicked.connect(lambda checked=False, page=page_name: self._navigate_to(page))
        card_layout.addWidget(number_label)
        card_layout.addWidget(title_label)
        card_layout.addWidget(body_label, 1)
        card_layout.addWidget(action_button)
        if hasattr(self, "home_step_cards"):
            self.home_step_cards[page_name] = (title_label, body_label, action_button)
        return card
    def _create_split_data_page(self):
        """
        這個方法現在會創建並返回你的 SplitDataWidget 實例。
        """
        widget = SplitDataPreviewWidget(self)
        scroll = QtWidgets.QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QtWidgets.QFrame.Shape.NoFrame)
        scroll.setWidget(widget)
        return scroll
    
    def _create_cpk_calculation_page(self):
        from spc_cpk_dashboard import SPCCpkDashboard
        widget = SPCCpkDashboard(self)
        return widget
    
    def _create_cl_tighten_page(self):
        """創建 CL Tighten Calculator 頁面"""
        widget = CLTightenWidget(self)
        return widget
    
    def setup_summary_dashboard_tab(self):
        from translations import tr
        
        self.summary_tab_widget = QtWidgets.QWidget()
        self.summary_tab_widget.setObjectName("SummaryTabWidget")
        self.summary_tab_widget.setStyleSheet("""
            QWidget#SummaryTabWidget { background-color: #f5f7fb; }
            QFrame#SummaryMetricCard, QFrame#SummaryChartCard {
                background-color: #ffffff;
                border: 1px solid #e5e9f2;
                border-radius: 8px;
            }
            QLabel#SummaryMetricLabel {
                color: #182033;
                font-weight: 700;
                padding: 12px 14px;
            }
            QLabel#SummaryChartTitle {
                color: #182033;
                font-weight: 700;
                padding: 8px 10px 0 10px;
            }
            QTableWidget {
                background-color: #ffffff;
                alternate-background-color: #f8fafc;
                border: 1px solid #e5e9f2;
                border-radius: 8px;
                gridline-color: #eef2f7;
                selection-background-color: #dbeafe;
                selection-color: #111827;
            }
            QHeaderView::section {
                background-color: #344CB7;
                color: #ffffff;
                padding: 8px;
                border: none;
                font-weight: 700;
            }
        """)
        summary_layout = QtWidgets.QVBoxLayout(self.summary_tab_widget)

        # === Summary Dashboard UI 元素 ===
        self.summary_title_label = QtWidgets.QLabel(f"<b>{tr('summary_dashboard')}</b><br><span style='font-size:12px; color:#64748B; font-weight:400;'>OOB / SPC health overview</span>")
        self.summary_title_label.setFont(get_app_font(18, QtGui.QFont.Weight.Bold))
        self.summary_title_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeft)
        summary_layout.addWidget(self.summary_title_label)

        # 統計數字 Label 的網格佈局
        summary_stats_layout = QtWidgets.QGridLayout()
        summary_stats_layout.setObjectName("SummaryStatsGrid")

        # Label 定義保持不變
        self.total_charts_label_summary = QtWidgets.QLabel(f"{tr('total_charts')} N/A")
        self.processed_charts_label_summary = QtWidgets.QLabel(f"{tr('processed_successfully')} N/A")
        self.skipped_charts_label_summary = QtWidgets.QLabel(f"{tr('no_data_charts')} N/A")
        self.ooc_charts_label_summary = QtWidgets.QLabel(f"{tr('charts_with_ooc')} N/A")
        self.oos_charts_label_summary = QtWidgets.QLabel(f"{tr('charts_with_oos', '含 OOS 圖表：')} N/A")
        self.record_risk_charts_label_summary = QtWidgets.QLabel(
            f"{tr('charts_with_record_risk', 'Record High/Low Medium+：')} N/A"
        )
        self.we_count_charts_label_summary = QtWidgets.QLabel(f"{tr('charts_with_we_rule')} N/A")
        self.oob_charts_label_summary = QtWidgets.QLabel(f"{tr('charts_with_oob')} N/A")

        # Fifteen grid columns keep three status cards and five anomaly cards equal-width.
        summary_stats_layout.addWidget(self.create_summary_metric_card(self.total_charts_label_summary, "#344CB7"), 0, 0, 1, 5)
        summary_stats_layout.addWidget(self.create_summary_metric_card(self.processed_charts_label_summary, "#10b981"), 0, 5, 1, 5)
        summary_stats_layout.addWidget(self.create_summary_metric_card(self.skipped_charts_label_summary, "#94a3b8"), 0, 10, 1, 5)

        summary_stats_layout.addWidget(self.create_summary_metric_card(self.ooc_charts_label_summary, "#ef4444"), 1, 0, 1, 3)
        summary_stats_layout.addWidget(self.create_summary_metric_card(self.oos_charts_label_summary, "#f97316"), 1, 3, 1, 3)
        summary_stats_layout.addWidget(self.create_summary_metric_card(self.we_count_charts_label_summary, "#f59e0b"), 1, 6, 1, 3)
        summary_stats_layout.addWidget(self.create_summary_metric_card(self.oob_charts_label_summary, "#8b5cf6"), 1, 9, 1, 3)
        summary_stats_layout.addWidget(self.create_summary_metric_card(self.record_risk_charts_label_summary, "#db2777"), 1, 12, 1, 3)

        summary_stats_layout.setSpacing(15)

        summary_layout.addLayout(summary_stats_layout)

        # --- 圖表顯示區域 ---
        self.charts_main_layout = QtWidgets.QVBoxLayout()
        self.charts_horizontal_layout = QtWidgets.QHBoxLayout()
        self.charts_horizontal_layout.setSpacing(16)
        self.charts_main_layout.addLayout(self.charts_horizontal_layout)
        summary_layout.addLayout(self.charts_main_layout)

        # --- 違規圖表詳細列表區域 (保持不變) ---
        self.violation_table_label = QtWidgets.QLabel(f"<b>{tr('charts_with_anomalies_details')}</b>")
        self.violation_table_label.setFont(get_app_font(12, QtGui.QFont.Weight.Bold))
        self.violation_table_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeft)
        summary_layout.addWidget(self.violation_table_label)

        violation_toolbar = QtWidgets.QHBoxLayout()
        self.violation_search_input = QtWidgets.QLineEdit()
        self.violation_search_input.setPlaceholderText(tr("search_group_chart", "搜尋 Group 或 Chart"))
        self.violation_search_input.setClearButtonEnabled(True)
        self.violation_search_input.textChanged.connect(self.filter_violation_table)
        self.violation_type_combo = QtWidgets.QComboBox()
        self.violation_type_combo.addItems(get_violation_filter_labels())
        self.violation_type_combo.currentIndexChanged.connect(self.filter_violation_table)
        violation_toolbar.addWidget(self.violation_search_input, 1)
        violation_toolbar.addWidget(self.violation_type_combo)
        summary_layout.addLayout(violation_toolbar)

        self.violation_table = QtWidgets.QTableWidget()
        self.violation_table.setColumnCount(6)
        headers = [tr('group_name'), tr('chart_name'), tr('ooc_count'), tr('oos_count', 'OOS Count'), tr('we_rules'), tr('oob_rules')]
        self.violation_table.setHorizontalHeaderLabels(headers)
        self.violation_table.horizontalHeader().setStretchLastSection(True)
        self.violation_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
        self.violation_table.horizontalHeader().setSectionResizeMode(0, QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
        self.violation_table.horizontalHeader().setSectionResizeMode(1, QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
        self.violation_table.verticalHeader().setVisible(False)
        self.violation_table.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        self.violation_table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectionBehavior.SelectRows)
        self.violation_table.setSelectionMode(QtWidgets.QAbstractItemView.SelectionMode.SingleSelection)
        self.violation_table.setAlternatingRowColors(True)
        self.violation_table.setShowGrid(False)
        self.violation_table.verticalHeader().setDefaultSectionSize(36)
        self.violation_table.setWordWrap(True)
        self.violation_table.setMinimumHeight(260)
        self.violation_table.setToolTip(tr("open_chart_hint", "雙擊資料列可跳到對應的分析圖表"))
        self.violation_table.cellDoubleClicked.connect(self.open_violation_chart)
        summary_layout.addWidget(self.violation_table, 1)

        summary_layout.setContentsMargins(20, 20, 20, 20)
        summary_layout.setSpacing(20)
        summary_layout.setStretch(2, 0)
        summary_layout.setStretch(4, 1)
        
        # 注意: setup_summary_dashboard_tab 不再呼叫 self.addTab，
        # 因為它會被 oob_system_tabs 呼叫
    # --- 繪製圖表的輔助方法 ---

    def filter_violation_table(self):
        if not hasattr(self, "violation_table"):
            return
        query = self.violation_search_input.text().strip().lower()
        filter_index = self.violation_type_combo.currentIndex()
        for row in range(self.violation_table.rowCount()):
            group_item = self.violation_table.item(row, 0)
            chart_item = self.violation_table.item(row, 1)
            combined = " ".join([
                group_item.text() if group_item else "",
                chart_item.text() if chart_item else "",
            ]).lower()
            matches_text = not query or query in combined
            matches_type = True
            if filter_index == 1:
                value = self.violation_table.item(row, 2)
                matches_type = value is not None and value.text() not in ("", "0", "N/A")
            elif filter_index == 2:
                value = self.violation_table.item(row, 4)
                matches_type = value is not None and value.text() not in ("", "0", "N/A", "None")
            elif filter_index == 3:
                value = self.violation_table.item(row, 5)
                matches_type = value is not None and value.text() not in ("", "0", "N/A", "None")
            self.violation_table.setRowHidden(row, not (matches_text and matches_type))

    def open_violation_chart(self, row, _column):
        group_item = self.violation_table.item(row, 0)
        chart_item = self.violation_table.item(row, 1)
        if group_item is None or chart_item is None:
            return
        group_name = group_item.text()
        chart_name = chart_item.text()
        result_index = next((
            index for index, result in enumerate(self.results)
            if str(result.get("group_name", "")) == group_name
            and str(result.get("chart_name", "")) == chart_name
        ), None)
        if result_index is None:
            return
        self.oob_system_tabs.setCurrentIndex(0)
        grid_item = self.image_grid_layout.itemAtPosition(result_index, 0)
        if grid_item and grid_item.layout() and grid_item.layout().count():
            anchor = grid_item.layout().itemAt(0).widget()
            if anchor is not None:
                self.image_container.ensureWidgetVisible(anchor, 20, 20)

    def create_summary_metric_card(self, label, accent_color):
        card = QtWidgets.QFrame()
        card.setObjectName("SummaryMetricCard")
        card.setMinimumHeight(72)

        layout = QtWidgets.QHBoxLayout(card)
        layout.setContentsMargins(0, 0, 10, 0)
        layout.setSpacing(10)

        accent = QtWidgets.QFrame()
        accent.setFixedWidth(5)
        accent.setStyleSheet(f"background-color: {accent_color}; border-radius: 2px;")

        label.setObjectName("SummaryMetricLabel")
        label.setFont(get_app_font(11, QtGui.QFont.Weight.Bold))
        label.setAlignment(QtCore.Qt.AlignmentFlag.AlignVCenter | QtCore.Qt.AlignmentFlag.AlignLeft)

        layout.addWidget(accent)
        layout.addWidget(label, 1)
        return card

    def add_summary_chart_card(self, title, canvas, subtitle=None):
        card = QtWidgets.QFrame()
        card.setObjectName("SummaryChartCard")
        card.setMinimumSize(300, 250)
        card.setMaximumHeight(320)

        layout = QtWidgets.QVBoxLayout(card)
        layout.setContentsMargins(10, 8, 10, 10)
        layout.setSpacing(4)

        title_label = QtWidgets.QLabel(title)
        title_label.setObjectName("SummaryChartTitle")
        title_label.setFont(get_app_font(11, QtGui.QFont.Weight.Bold))
        layout.addWidget(title_label)

        layout.addWidget(canvas, 1)

        self.charts_horizontal_layout.addWidget(card, 1)

    def create_status_pie_chart(self, processed, skipped):
        from translations import tr
        
        fig = Figure(figsize=(4, 3.2))
        ax = fig.add_subplot(111)

        labels = [tr('processed'), tr('no_data')]
        sizes = [processed, skipped]
        colors = ['#344CB7', '#cbd5e1']
        total = max(processed + skipped, 0)
        if total == 0:
            labels = ['N/A']
            sizes = [1]
            colors = ['#cbd5e1']

        wedgeprops = {'width': 0.36, 'edgecolor': 'white', 'linewidth': 2}

        wedges, texts, autotexts = ax.pie(
            sizes, labels=labels, colors=colors, autopct='%1.0f%%',
            shadow=False, startangle=140, wedgeprops=wedgeprops,
            pctdistance=0.78, labeldistance=1.08,
            textprops={'fontsize': 9, 'color': '#334155'}
        )
        for i, autotext in enumerate(autotexts):
            autotext.set_fontsize(10)
            autotext.set_fontweight('bold')
            autotext.set_color('#ffffff' if i == 0 else '#182033')
        processed_rate = 0 if total == 0 else round((processed / total) * 100)
        ax.text(0, 0.06, f"{processed_rate}%", ha='center', va='center',
                fontsize=18, fontweight='bold', color='#182033')
        ax.text(0, -0.13, f"{processed}/{total} {tr('processed')}", ha='center', va='center',
                fontsize=8, color='#64748B')
        ax.axis('equal')

        fig.subplots_adjust(left=0.08, right=0.92, top=0.92, bottom=0.1)

        fig.patch.set_alpha(0)

        canvas = FigureCanvas(fig)
        return canvas
    def create_processed_violation_pie_chart(self, processed_count, violating_count):
        from translations import tr
        
        fig = Figure(figsize=(4, 3.2))
        ax = fig.add_subplot(111)

        non_violating_count = processed_count - violating_count

        labels = [tr('violating'), tr('normal')]
        sizes = [violating_count, non_violating_count]
        colors = ['#ef4444', '#10b981']

        if processed_count == 0 or (processed_count > 0 and violating_count == 0):
             labels = [tr('all_normal')]
             sizes = [processed_count if processed_count > 0 else 1]
             colors = ['#10b981']
             if processed_count == 0:
                  labels = ['N/A']
                  sizes = [1]
                  colors = ['#cbd5e1']


        wedgeprops = {'width': 0.36, 'edgecolor': 'white', 'linewidth': 2}

        wedges, texts, autotexts = ax.pie(
            sizes, labels=labels, colors=colors, autopct='%1.0f%%',
            shadow=False, startangle=140, wedgeprops=wedgeprops,
            pctdistance=0.78, labeldistance=1.08,
            textprops={'fontsize': 9, 'color': '#334155'}
        )
        for i, autotext in enumerate(autotexts):
            autotext.set_fontsize(10)
            autotext.set_fontweight('bold')
            autotext.set_color('#ffffff' if colors[min(i, len(colors) - 1)] != '#cbd5e1' else '#182033')
        rate = 0 if processed_count == 0 else round((violating_count / processed_count) * 100)
        ax.text(0, 0.06, f"{rate}%", ha='center', va='center',
                fontsize=18, fontweight='bold', color='#182033')
        ax.text(0, -0.13, f"{violating_count}/{processed_count} {tr('violating')}", ha='center', va='center',
                fontsize=8, color='#64748B')
        ax.axis('equal')

        fig.subplots_adjust(left=0.08, right=0.92, top=0.92, bottom=0.1)

        fig.patch.set_alpha(0)

        canvas = FigureCanvas(fig)
        return canvas
    def create_anomaly_bar_chart(self, ooc_count, we_count, oob_count):
        from translations import tr
        
        fig = Figure(figsize=(4.8, 3.2))
        ax = fig.add_subplot(111)

        categories = [tr('ooc'), tr('we_rule'), tr('oob')]
        counts = [ooc_count, we_count, oob_count]
        colors = ['#ef4444', '#f59e0b', '#8b5cf6']

        bars = ax.bar(categories, counts, color=colors, width=0.58)

        for bar in bars:
            yval = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2.0, yval, int(yval),
                    va='bottom', ha='center', fontsize=9,
                    color='#182033', fontweight='bold')

        ax.set_ylim(0, max(counts) * 1.2 or 1)
        ax.grid(False)
        ax.yaxis.set_visible(False)
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        ax.spines['left'].set_visible(False)
        ax.spines['bottom'].set_visible(False)
        ax.tick_params(axis='x', labelsize=9, colors='#334155', length=0)

        fig.tight_layout()
        fig.patch.set_alpha(0)

        canvas = FigureCanvas(fig)
        return canvas
    # --- 清理 Summary Tab 圖表和表格的方法 ---
    def clear_summary_charts(self):
        print("Clearing summary charts and table...")
        # 清理 charts_horizontal_layout 中的所有項目
        if self.charts_horizontal_layout is not None:
             while self.charts_horizontal_layout.count():
                 item = self.charts_horizontal_layout.takeAt(0)
                 if item.widget():
                     item.widget().deleteLater()
                 elif item.spacerItem():
                      self.charts_horizontal_layout.removeItem(item.spacerItem())

        # 將 Canvas 屬性設為 None，雖然 deleteLater() 已經標記刪除，但好習慣是解除引用
        self.status_pie_canvas = None
        self.processed_violation_pie_canvas = None # <--- 清理第二個圓餅圖 Canvas
        self.anomaly_bar_canvas = None


        # 清理表格內容
        if self.violation_table:
             self.violation_table.setRowCount(0) # 將行數設為 0 清空表格
        print("Summary charts and table cleared.")
    
    def refresh_summary_charts(self):
        """重新繪製 Summary Dashboard 的圖表以使用新語言"""
        from translations import tr
        
        # 如果沒有結果數據，則不需要重新繪製
        if not hasattr(self, 'results') or not self.results:
            return
        
        # 提取當前的統計數據
        try:
            # 從標籤文字中提取數字
            total_text = self.total_charts_label_summary.text()
            processed_text = self.processed_charts_label_summary.text()
            skipped_text = self.skipped_charts_label_summary.text()
            ooc_text = self.ooc_charts_label_summary.text()
            we_text = self.we_count_charts_label_summary.text()
            oob_text = self.oob_charts_label_summary.text()
            
            # 提取數字部分
            def extract_number(text):
                parts = text.split()
                if parts:
                    last_part = parts[-1]
                    if last_part.isdigit():
                        return int(last_part)
                    elif last_part.replace(',', '').isdigit():
                        return int(last_part.replace(',', ''))
                return 0
            
            total = extract_number(total_text)
            processed = extract_number(processed_text)
            skipped = extract_number(skipped_text)
            ooc_count = extract_number(ooc_text)
            we_count = extract_number(we_text)
            oob_count = extract_number(oob_text)
            
            # 清理舊圖表
            self.clear_summary_charts()
            
            # 重新繪製圖表
            if total > 0:
                self.status_pie_canvas = self.create_status_pie_chart(processed, skipped)
                self.add_summary_chart_card(
                    tr('overall_processing_status'),
                    self.status_pie_canvas
                )
            
            if processed > 0:
                # 計算違規圖表數量
                violating_count = 0
                for result in self.results:
                    has_ooc = result.get('ooc_cnt', 0) > 0
                    has_we = result.get('WE_Rule', '') and result.get('WE_Rule', '') != 'N/A'
                    has_oob = result.get('OOB_Rule', '') and result.get('OOB_Rule', '') != 'N/A'
                    has_record_risk = str(result.get('record_high_low_risk', 'NONE')).upper() in {
                        'MEDIUM', 'HIGH', 'CRITICAL'
                    }
                    if has_ooc or has_we or has_oob or has_record_risk:
                        violating_count += 1
                
                self.processed_violation_pie_canvas = self.create_processed_violation_pie_chart(processed, violating_count)
                self.add_summary_chart_card(
                    tr('violation_rate'),
                    self.processed_violation_pie_canvas
                )
            
            if ooc_count > 0 or we_count > 0 or oob_count > 0:
                self.anomaly_bar_canvas = self.create_anomaly_bar_chart(ooc_count, we_count, oob_count)
                self.add_summary_chart_card(tr('charts_with_anomalies'), self.anomaly_bar_canvas)
            
            print("Summary charts refreshed with new language.")
        except Exception as e:
            print(f"Error refreshing summary charts: {e}")

    def update_summary_dashboard(self, total, processed, skipped):
        from translations import tr
        
        print("\nUpdating Summary Dashboard...")
        ooc_count = 0
        oos_count = 0
        record_risk_count = 0
        we_count = 0
        oob_count = 0

        violating_charts = []

        for result in self.results: # self.results 已經是成功處理的圖表結果列表
            has_ooc = result.get('ooc_cnt', 0) > 0
            has_oos = result.get('oos_cnt', 0) > 0
            has_record_risk = str(result.get('record_high_low_risk', 'NONE')).upper() in {
                'MEDIUM', 'HIGH', 'CRITICAL'
            }
            has_we = result.get('WE_Rule', '') and result.get('WE_Rule', '') != 'N/A'
            has_oob = result.get('OOB_Rule', '') and result.get('OOB_Rule', '') != 'N/A'

            if has_ooc:
                 ooc_count += 1
            if has_oos:
                 oos_count += 1
            if has_record_risk:
                 record_risk_count += 1
            if has_we:
                 we_count += 1
            if has_oob:
                 oob_count += 1

            if has_ooc or has_we or has_oob or has_record_risk:
                violating_charts.append(result)


        print(f"DEBUG: Calculated OOC chart count: {ooc_count}")
        print(f"DEBUG: Calculated OOS chart count: {oos_count}")
        print(f"DEBUG: Calculated Record High/Low Medium+ chart count: {record_risk_count}")
        print(f"DEBUG: Calculated WE_Rule chart count: {we_count}")
        print(f"DEBUG: Calculated OOB chart count: {oob_count}")
        print(f"DEBUG: Number of violating charts: {len(violating_charts)}")


        # 更新統計數字 Label 文本
        self.total_charts_label_summary.setText(f"{tr('total_charts')} {total}")
        self.processed_charts_label_summary.setText(f"{tr('processed_successfully')} {processed}")
        self.skipped_charts_label_summary.setText(f"{tr('no_data_charts')} {skipped}")
        self.ooc_charts_label_summary.setText(f"{tr('charts_with_ooc')} {ooc_count}")
        self.oos_charts_label_summary.setText(f"{tr('charts_with_oos', '含 OOS 圖表：')} {oos_count}")
        self.record_risk_charts_label_summary.setText(
            f"{tr('charts_with_record_risk', 'Record High/Low Medium+：')} {record_risk_count}"
        )
        self.we_count_charts_label_summary.setText(f"{tr('charts_with_we_rule')} {we_count}")
        self.oob_charts_label_summary.setText(f"{tr('charts_with_oob')} {oob_count}")


        # --- 清理舊圖表並添加新圖表 ---
        self.clear_summary_charts() # 清理 Summary Tab 中的舊圖表和表格

        if total > 0:
             self.status_pie_canvas = self.create_status_pie_chart(processed, skipped)
             self.add_summary_chart_card(
                 tr('overall_processing_status'),
                 self.status_pie_canvas
             )


        # 添加成功處理圖表違規比例甜甜圈圖 (中間圖)
        # 這個圖只需要在有成功處理的圖表時顯示
        if processed > 0:
             # violating_charts 列表已經是從 self.results (已處理圖表) 中篩選的
             violating_count_in_processed = len(violating_charts)
             self.processed_violation_pie_canvas = self.create_processed_violation_pie_chart(processed, violating_count_in_processed)
             self.add_summary_chart_card(
                 tr('violation_rate'),
                 self.processed_violation_pie_canvas
             )

        if ooc_count > 0 or we_count > 0 or oob_count > 0:
             self.anomaly_bar_canvas = self.create_anomaly_bar_chart(ooc_count, we_count, oob_count)
             self.add_summary_chart_card(tr('charts_with_anomalies'), self.anomaly_bar_canvas)

        self.violation_table.setSortingEnabled(False)
        self.violation_table.setRowCount(len(violating_charts))


        for row_index, result in enumerate(violating_charts):
            # === 修改點：強制轉換為字符串並處理數字型名稱 ===
            group_name_raw = result.get('group_name', 'N/A')
            chart_name_raw = result.get('chart_name', 'N/A')
            
            # 確保轉換為字符串，即使原始值是數字、浮點數或其他類型
            if group_name_raw is None or group_name_raw == '':
                group_name = 'N/A'
            elif str(group_name_raw) == 'Default':
                group_name = ''  # 將 Default 顯示為空白
            else:
                group_name = str(group_name_raw)  # 強制轉換為字符串
                
            if chart_name_raw is None or chart_name_raw == '':
                chart_name = 'N/A'
            else:
                chart_name = str(chart_name_raw)  # 強制轉換為字符串
            
            print(f"DEBUG: 表格第 {row_index} 行 - 原始值: group_name={group_name_raw} (類型:{type(group_name_raw)}), chart_name={chart_name_raw} (類型:{type(chart_name_raw)})")
            print(f"DEBUG: 表格第 {row_index} 行 - 轉換後: group_name='{group_name}', chart_name='{chart_name}'")

            ooc_cnt = result.get('ooc_cnt', 0)
            oos_cnt = result.get('oos_cnt', 0)
            we_rules = result.get('WE_Rule', 'N/A')
            oob_rules = result.get('OOB_Rule', 'N/A')

            # 在表格中插入新的一行
            self.violation_table.insertRow(row_index)

            # 創建 QTableWidgetItem 並設定 alignment
            item_group_name = QtWidgets.QTableWidgetItem(group_name)
            item_chart_name = QtWidgets.QTableWidgetItem(chart_name)
            item_ooc_cnt = QtWidgets.QTableWidgetItem(str(ooc_cnt))
            item_oos_cnt = QtWidgets.QTableWidgetItem(str(oos_cnt))
            item_we_rules = QtWidgets.QTableWidgetItem(str(we_rules) if we_rules is not None else 'N/A')
            item_oob_rules = QtWidgets.QTableWidgetItem(str(oob_rules) if oob_rules is not None else 'N/A')

            # 將所有欄位內容都置中顯示
            for item in [item_group_name, item_chart_name, item_ooc_cnt, item_oos_cnt, item_we_rules, item_oob_rules]:
                item.setTextAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)

            # 將項目設定到正確的欄位
            self.violation_table.setItem(row_index, 0, item_group_name)
            self.violation_table.setItem(row_index, 1, item_chart_name)
            self.violation_table.setItem(row_index, 2, item_ooc_cnt)
            self.violation_table.setItem(row_index, 3, item_oos_cnt)
            self.violation_table.setItem(row_index, 4, item_we_rules)
            self.violation_table.setItem(row_index, 5, item_oob_rules)

            if has_ooc:
                row_color = QtGui.QColor("#fff1f2")
            elif has_oob:
                row_color = QtGui.QColor("#f5f3ff")
            elif has_we:
                row_color = QtGui.QColor("#fffbeb")
            else:
                row_color = QtGui.QColor("#ffffff")

            for item in [item_group_name, item_chart_name, item_ooc_cnt, item_oos_cnt, item_we_rules, item_oob_rules]:
                item.setBackground(QtGui.QBrush(row_color))

        self.violation_table.resizeColumnsToContents()
        self.violation_table.horizontalHeader().setSectionResizeMode(4, QtWidgets.QHeaderView.ResizeMode.Stretch)
        self.violation_table.horizontalHeader().setSectionResizeMode(5, QtWidgets.QHeaderView.ResizeMode.Stretch)
        self.violation_table.setSortingEnabled(True)
        self.filter_violation_table()

        print("Summary Dashboard updated.")

    # --- UI部件 (需要確保這些方法在類別定義內) ---
    def create_start_button(self):
        button = QtWidgets.QPushButton("Start Processing", self)
        button.setFont(get_app_font(14))
        button.clicked.connect(self.process_charts)
        return button

    def open_oob_results(self):
        result_path = resource_path("result_with_images.xlsx")
        if not os.path.isfile(result_path):
            QtWidgets.QMessageBox.warning(
                self, tr("warning", "Warning"), tr("no_results_to_open", "目前沒有可開啟的結果，請先執行分析。")
            )
            return
        try:
            os.startfile(result_path)
        except OSError as exc:
            QtWidgets.QMessageBox.critical(self, tr("error", "Error"), str(exc))

    def request_oob_cancel(self):
        self._cancel_requested = True
        self.cancel_process_button.setEnabled(False)
        self.progress_bar.setFormat(tr("cancelling", "正在停止，請稍候..."))

    def create_progress_bar(self):
        progress_bar = QtWidgets.QProgressBar(self)
        progress_bar.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        return progress_bar

    def create_image_label(self, image_path: str, max_width=450, max_height=350, keep_original_size=False):
        try:
            image = Image.open(image_path)
            qt_image = ImageQt(image)
            pixmap = QtGui.QPixmap.fromImage(qt_image)
        except Exception as e:
            print(f"Error loading image {image_path}: {e}")
            label = QtWidgets.QLabel("Image Not Found", self)
            label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            label.setStyleSheet("color: red;")
            return label

        label = QtWidgets.QLabel(self)
        label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)

        if keep_original_size:
            label.setPixmap(pixmap)
            label.setMaximumSize(pixmap.width(), pixmap.height())
            label.setMinimumSize(pixmap.width(), pixmap.height())
        else:
            scaled_pixmap = pixmap.scaled(
                max_width,
                max_height,
                QtCore.Qt.AspectRatioMode.KeepAspectRatio,
                QtCore.Qt.TransformationMode.SmoothTransformation
            )
            label.setPixmap(scaled_pixmap)
            label.setMaximumSize(max_width, max_height)

        return label

    def get_cached_csv(self, filepath):
        """使用快取讀取 CSV 檔案，提升性能"""
        try:
            if filepath not in self.csv_cache:
                print(f"  - 讀取並快取 CSV: {os.path.basename(filepath)}")
                df = pd.read_csv(filepath)
                self.csv_cache[filepath] = df
            else:
                print(f"  - 使用快取的 CSV: {os.path.basename(filepath)}")
            
            # 返回副本避免修改快取的資料
            return self.csv_cache[filepath].copy()
        except Exception as e:
            print(f"[Error] 讀取檔案 {filepath} 失敗: {str(e)}")
            return None

    def pump_ui_status(self, message=None, value=None, force=False):
        if not hasattr(self, 'progress_bar') or self.progress_bar is None:
            return

        if value is not None:
            self.progress_bar.setValue(value)
        if message:
            self.progress_bar.setFormat(message)

        now_ms = QtCore.QDateTime.currentMSecsSinceEpoch()
        last_ms = getattr(self, '_last_ui_pump_ms', 0)
        if force or (now_ms - last_ms) >= 400:
            self._last_ui_pump_ms = now_ms
            QtWidgets.QApplication.processEvents()

    def process_charts(self):
        self._cancel_requested = False
        self.export_oob_ppt_button.setEnabled(False)
        self.export_oob_ppt_button.hide()
        self.start_button.setEnabled(False)
        self.start_button.setText(tr("processing", "處理中..."))
        self.cancel_process_button.setEnabled(True)
        self.results = []
        self.by_tool_median_shift_cache = {}
        total_charts_count = 0
        skipped_charts_count = 0
        processed_charts_count = 0

        try:
            self.validate_files_and_directories()
            self.progress_bar.show()  # 顯示進度條
            self.progress_bar.setValue(0)
            self.progress_bar.setFormat("0%")
            self.pump_ui_status("0% - Preparing...", 0, force=True)
            self.clear_image_grid()

            all_charts_info = load_chart_information(self.filepath)
            all_charts_info = filter_chart_info_for_analysis(self, all_charts_info)
            if all_charts_info.empty:
                warn_if_no_analysis_selection(self)
                return
            total_charts_count = len(all_charts_info)
            self.progress_bar.setMaximum(100)
            self.pump_ui_status("0% - Building raw file index...", force=True)

            # Build once to avoid scanning the raw data folder for every chart.
            print("=== Building raw CSV file index ===")
            self.raw_file_index = build_raw_file_index(self.raw_data_directory)
            self.chart_types_cache = {}
            self.by_tool_median_shift_cache = {}
            
            # 清空 CSV 快取（如果之前有的話）
            self.csv_cache.clear()
            print("=== 預處理完成，開始處理圖表 ===")

            # if self.display_gui_checkbox.isChecked():
            #     self.add_column_headers()

            execution_time = load_execution_time(self.filepath)
            
            # 從設定中獲取自定義時間範圍
            custom_weekly_start = None
            custom_weekly_end = None
            if self.oob_settings.get('custom_time_range_enabled', False):
                # 將 QDate 或 QDateTime 轉換為 pandas datetime
                qt_start = self.oob_settings['start_time']
                qt_end = self.oob_settings['end_time']
                
                # 支持 QDate 和 QDateTime 兼容
                if isinstance(qt_start, QtCore.QDateTime):
                    custom_weekly_start = pd.to_datetime(f"{qt_start.date().year()}-{qt_start.date().month():02d}-{qt_start.date().day():02d} 00:00:00")
                else:  # QDate
                    custom_weekly_start = pd.to_datetime(f"{qt_start.year()}-{qt_start.month():02d}-{qt_start.day():02d} 00:00:00")
                
                if isinstance(qt_end, QtCore.QDateTime):
                    custom_weekly_end = pd.to_datetime(f"{qt_end.date().year()}-{qt_end.date().month():02d}-{qt_end.date().day():02d} 23:59:59")
                else:  # QDate
                    custom_weekly_end = pd.to_datetime(f"{qt_end.year()}-{qt_end.month():02d}-{qt_end.day():02d} 23:59:59")
                
                print(f" - 自定義時間範圍: {custom_weekly_start} to {custom_weekly_end}")

            for i, (_, chart_info) in enumerate(all_charts_info.iterrows()):
                if self._cancel_requested:
                    break
                group_name = str(chart_info['GroupName'])
                chart_name = str(chart_info['ChartName'])
                chart_key = f"{group_name}_{chart_name}"
                current_percent = min(85, int((i / max(total_charts_count, 1)) * 85))
                chart_label = f"{group_name}/{chart_name}"
                self.pump_ui_status(f"{current_percent}% - Loading CSV {chart_label}", current_percent, force=True)
                print(f"\n正在處理圖表: GroupName={group_name}, ChartName={chart_name}")

                try:
                    filepath = find_matching_file_from_index(self.raw_file_index, group_name, chart_name)
                    
                    if filepath and os.path.exists(filepath):
                        # 性能優化：使用快取讀取 CSV
                        raw_df = self.get_cached_csv(filepath)
                        
                        if raw_df is not None:
                            print(f" - 原始資料 shape: {raw_df.shape}")

                            # 性能優化：使用預處理的數據類型
                            if chart_key not in self.chart_types_cache and 'point_val' in raw_df.columns:
                                self.chart_types_cache[chart_key] = determine_data_type(raw_df['point_val'].dropna())
                            data_type = self.chart_types_cache.get(chart_key, 'continuous')
                            chart_info = chart_info.copy()  # 避免修改原始數據
                            chart_info['data_type'] = data_type
                            print(f" - 使用快取的數據類型: {data_type}")

                            if 'point_time' in raw_df.columns:
                                raw_df['point_time'] = pd.to_datetime(raw_df['point_time'], errors='coerce')
                                raw_df.dropna(subset=['point_time'], inplace=True)

                            self.pump_ui_status(f"{current_percent}% - Preprocessing {chart_label}", force=False)
                            is_successful, processed_df, updated_chart_info = preprocess_data(chart_info, raw_df)

                            if not is_successful or processed_df is None or processed_df.empty:
                                print(f"[Info] 圖表 {group_name}/{chart_name} 預處理失敗或資料為空，跳過。")
                                skipped_charts_count += 1
                            else:
                                print(f" - 預處理後資料 shape: {processed_df.shape}")
                                print(f" - 準備分析圖表: {group_name}/{chart_name}")

                                show_charts_gui = self.oob_settings.get('show_charts_gui', True)
                                self.pump_ui_status(f"{current_percent}% - Analyzing OOB {chart_label}", force=True)

                                # 從設定中檢查是否使用互動式圖表和 Batch_ID 標籤
                                use_interactive = self.oob_settings.get('use_interactive_charts', True)
                                use_batch_id = self.oob_settings.get('use_batch_id_labels', False)
                                result = self.analyze_chart(
                                    execution_time, processed_df, updated_chart_info,
                                    use_interactive, use_batch_id,
                                    custom_weekly_start, custom_weekly_end,
                                    render_charts=show_charts_gui
                                )

                                if result:
                                    self.results.append(result)
                                    processed_charts_count += 1

                                    if show_charts_gui:
                                        # 檢查是否有互動圖表或靜態圖表
                                        has_interactive = 'spc_canvas' in result and 'weekly_canvas' in result
                                        has_static = 'chart_path' in result and 'weekly_chart_path' in result
                                        
                                        if has_interactive or has_static:
                                            self.pump_ui_status(f"{current_percent}% - Rendering UI chart {chart_label}", force=True)
                                            self.display_image(result, len(self.results) - 1)
                                            self.pump_ui_status(f"{current_percent}% - Rendered UI chart {chart_label}", force=False)
                                            chart_type = "互動式" if has_interactive else "靜態"
                                            print(f" - 顯示{chart_type}圖表完成: {group_name}/{chart_name}")
                                        else:
                                            print(f"[Warning] 圖表 {group_name}/{chart_name} 缺少圖表資料，無法顯示。")
                                    else:
                                        print(f" - GUI 顯示已禁用，跳過顯示圖表: {group_name}/{chart_name}")
                                else:
                                    print(f"[Info] 圖表 {group_name}/{chart_name} 分析返回 None，跳過結果記錄。")
                                    skipped_charts_count += 1
                        else:
                            print(f"[Error] 無法讀取檔案: {filepath}")
                            skipped_charts_count += 1
                    else:
                        print(f"[Info] 圖表 {group_name}/{chart_name} 對應檔案 {filepath} 不存在，跳過處理。")
                        skipped_charts_count += 1

                except FileNotFoundError:
                    print(f"[Warning] 檔案未找到，跳過圖表: {group_name}/{chart_name}")
                    skipped_charts_count += 1
                except Exception as e:
                    print(f"[Error] 處理圖表 {group_name}/{chart_name} 時發生錯誤: {str(e)}")
                    traceback.print_exc()
                    skipped_charts_count += 1

                percent = min(85, int(((i + 1) / max(total_charts_count, 1)) * 85))
                self.progress_bar.setValue(max(self.progress_bar.value(), percent))
                self.pump_ui_status(
                    f"{percent}% - {processed_charts_count}/{total_charts_count} {tr('processed')}",
                    force=(i == total_charts_count - 1)
                )

            if self._cancel_requested:
                self.update_summary_dashboard(total_charts_count, processed_charts_count, skipped_charts_count)
                self.progress_bar.setFormat(tr("analysis_cancelled", "分析已取消"))
                QtWidgets.QMessageBox.information(
                    self, tr("analysis_cancelled", "分析已取消"),
                    tr("partial_results_not_saved", "已停止後續處理；本次未儲存部分結果。")
                )
                return

            self.progress_bar.setValue(max(self.progress_bar.value(), 85))
            self.progress_bar.setFormat("85% - Saving results...")
            self.pump_ui_status("85% - Updating summary dashboard...", self.progress_bar.value(), force=True)

            self.update_summary_dashboard(total_charts_count, processed_charts_count, skipped_charts_count)

            if self.results:
                self.pump_ui_status("85% - Saving results...", 85, force=True)
                self.save_results()
                run_time = QtCore.QDateTime.currentDateTime().toString("yyyy-MM-dd HH:mm")
                self.user_settings.setValue("history/last_oob_run", run_time)
                self._refresh_home_status()
                self.open_results_button.setEnabled(True)
                self.export_oob_ppt_button.setEnabled(True)
                self.export_oob_ppt_button.show()
                QtWidgets.QMessageBox.information(
                    self, tr("processing_complete_title", "Processing Complete"),
                    tr("results_saved", "Results were saved to result_with_images.xlsx.")
                )
            else:
                QtWidgets.QMessageBox.information(
                    self, tr("processing_complete_title", "Processing Complete"),
                    tr("no_charts_processed", "No charts were processed successfully.")
                )

            self.progress_bar.setValue(100)
            self.progress_bar.setFormat(f"100% - {tr('complete')}!")
            self.pump_ui_status(f"100% - {tr('complete')}!", 100, force=True)
            QtCore.QTimer.singleShot(3000, self.progress_bar.hide)

            # 清理快取（可選）
            print(f"處理完成，清理快取。CSV 快取大小: {len(self.csv_cache)}")
            # 如果記憶體有限，可以清空快取
            # self.csv_cache.clear()

        except FileNotFoundError as e:
            self.show_error("File Error", str(e))
        except NotADirectoryError as e:
            self.show_error("Directory Error", str(e))
        except Exception as e:
            self.show_error("Processing Error", str(e))
            traceback.print_exc()
        finally:
            self.cancel_process_button.setEnabled(False)
            self.start_button.setEnabled(True)
            self.start_button.setText(f"▶ {tr('start_process')}")

    def _add_oob_empty_state(self):
        self.oob_empty_state = QtWidgets.QLabel(
            "<div style='text-align:center;'>"
            f"<h2>{tr('no_analysis_results', '尚未產生分析結果')}</h2>"
            f"<p style='color:#64748B;font-weight:400;'>{tr('oob_empty_hint', '確認上方資料來源與設定後，按「開始分析」產生管制圖與摘要。')}</p>"
            "</div>"
        )
        self.oob_empty_state.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.oob_empty_state.setWordWrap(True)
        self.oob_empty_state.setMinimumHeight(300)
        self.image_grid_layout.addWidget(self.oob_empty_state, 0, 0)

    # --- 新增清理 Grid Layout 的方法 (針對第一個分頁) ---
    def clear_image_grid(self):
        print("Clearing image grid...")
        if self.header_container and self.processing_tab_widget.layout() and self.processing_tab_widget.layout().indexOf(self.header_container) != -1:
             while self.header_container.count():
                 item = self.header_container.takeAt(0)
                 if item.widget():
                     item.widget().deleteLater()
             if self.processing_tab_widget.layout():
                  self.processing_tab_widget.layout().removeItem(self.header_container)
             self.header_container = None

        if self.image_grid_layout:
            while self.image_grid_layout.count():
                item = self.image_grid_layout.takeAt(0)
                if item.widget():
                    item.widget().deleteLater()
                elif item.layout():
                     self.clear_layout(item.layout())
        print("Image grid cleared.")

    def clear_layout(self, layout):
        if layout is not None:
            while layout.count():
                item = layout.takeAt(0)
                if item.widget():
                    item.widget().deleteLater()
                elif item.layout():
                    self.clear_layout(item.layout())

    def validate_files_and_directories(self):
        if not os.path.isdir(self.raw_data_directory):
            print(f"Creating directory: {self.raw_data_directory}")
            os.makedirs(self.raw_data_directory, exist_ok=True)

        if not os.path.exists(self.filepath):
            print(f"[Error] 缺少必要的 All_Chart_Information.xlsx 檔案於 {self.filepath}，請先準備好檔案再執行。")
            raise FileNotFoundError(f"{self.filepath} does not exist. Please provide the required Excel file.")

        print("Files and directories validated.")

    def add_column_headers(self):
        if self.header_container and self.processing_tab_widget.layout() and self.processing_tab_widget.layout().indexOf(self.header_container) != -1:
            return

        self.header_container = QtWidgets.QHBoxLayout()
        for header in HEADERS:
            label = QtWidgets.QLabel(f"<b>{header}</b>", self)
            label.setFont(get_app_font(12))
            label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            self.header_container.addWidget(label)

        if self.processing_tab_widget.layout():
             self.processing_tab_widget.layout().insertLayout(4, self.header_container)
        else:
             print("[Warning] Processing tab layout is not initialized when trying to add headers.")

    def update_filter_values(self, filter_type):
        self.filter_value_combo.clear()
        if filter_type == "FabPhase":
            self.filter_value_combo.addItems(["T14P5", "T14P6", "T12P4"])
        elif filter_type == "Production Line":
            self.filter_value_combo.addItems(["7", "11", "5", "8", "6", "9", "4", "10"])

    def preprocess_chart_types(self, all_charts_info):
        """
        性能優化：一次性預處理所有圖表的數據類型，避免重複計算
        """
        print("正在預處理圖表數據類型...")
        chart_types = {}
        processed_files = set()
        total_charts = len(all_charts_info)
        
        for i, (_, chart_info) in enumerate(all_charts_info.iterrows()):
            group_name = str(chart_info.get('GroupName', 'Unknown'))
            chart_name = str(chart_info.get('ChartName', 'Unknown'))
            chart_key = f"{group_name}_{chart_name}"
            
            # 更新預處理進度
            progress = int((i / total_charts) * 20)  # 預處理占總進度的20%
            self.progress_bar.setValue(progress)
            self.progress_bar.setFormat(f"{tr('preprocessing_chart_types')} {i+1}/{total_charts}")
            QtWidgets.QApplication.processEvents()
            
            # 找到對應的 CSV 文件
            filepath = find_matching_file(self.raw_data_directory, group_name, chart_name)
            
            if filepath and os.path.exists(filepath) and filepath not in processed_files:
                try:
                    # 快速讀取部分數據來判斷類型（只需要 point_val 欄位）
                    raw_df = pd.read_csv(filepath, usecols=['point_val'] if 'point_val' in pd.read_csv(filepath, nrows=1).columns else None, nrows=1000)
                    
                    if 'point_val' in raw_df.columns:
                        data_type = determine_data_type(raw_df['point_val'].dropna())
                        chart_types[chart_key] = data_type
                        processed_files.add(filepath)
                        print(f"  預處理完成: {chart_key} -> {data_type}")
                    else:
                        chart_types[chart_key] = 'continuous'  # 預設值
                        
                except Exception as e:
                    print(f"  預處理錯誤 {chart_key}: {e}")
                    chart_types[chart_key] = 'continuous'  # 預設值
            else:
                chart_types[chart_key] = 'continuous'  # 預設值
        
        # 預處理完成，進度條顯示20%
        self.progress_bar.setValue(20)
        self.progress_bar.setFormat(tr('preprocessing_complete_starting_charts'))
        QtWidgets.QApplication.processEvents()
        
        self.chart_types_cache = chart_types
        print(f"數據類型預處理完成，共處理 {len(chart_types)} 個圖表")
        return chart_types

    def get_cached_csv(self, filepath):
        """
        性能優化：使用快取讀取 CSV 文件，避免重複讀取
        """
        if filepath not in self.csv_cache:
            try:
                self.csv_cache[filepath] = pd.read_csv(filepath)
                print(f"  CSV 文件已快取: {os.path.basename(filepath)}")
            except Exception as e:
                print(f"  CSV 讀取錯誤 {filepath}: {e}")
                return None
        
        return self.csv_cache[filepath].copy() if self.csv_cache[filepath] is not None else None


    def analyze_chart(self, execution_time, raw_df, chart_info, use_interactive_charts=False, use_batch_id_labels=False, custom_weekly_start=None, custom_weekly_end=None, render_charts=True):
        # 補齊 rule_list，確保每個 chart 都有正確的 WE 規則清單以及 CU1/CU2 趨勢規則
        if 'rule_list' not in chart_info or not chart_info['rule_list']:
            rule_list = []
            for rule in ['WE1','WE2','WE3','WE4','WE5','WE6','WE7','WE8','WE9','WE10','CU1','CU2']:
                if chart_info.get(rule, 'N') == 'Y':
                    rule_list.append(rule)
        chart_info['rule_list'] = rule_list
        group_name = str(chart_info.get('group_name', chart_info.get('GroupName', 'Unknown')))
        chart_name = str(chart_info.get('chart_name', chart_info.get('ChartName', 'Unknown')))
        self.pump_ui_status(f"Analyzing OOB {group_name}/{chart_name}", force=False)
        print(f" - analyze_chart 開始處理 {group_name}/{chart_name}")
        print(f" - analyze_chart: 接收到的 raw_df shape: {raw_df.shape}")

        if 'point_time' not in raw_df.columns or not pd.api.types.is_datetime64_any_dtype(raw_df['point_time']):
                print(f" - analyze_chart: 'point_time' column missing or not datetime type for {group_name}/{chart_name}. Skipping analysis.")
                return None

        latest_raw_data_time = raw_df['point_time'].max()

        # 優先使用自定義週期時間範圍
        if custom_weekly_start is not None and custom_weekly_end is not None:
            print(f" - analyze_chart: 使用自定義週期時間範圍: {custom_weekly_start} to {custom_weekly_end}")
            weekly_start_date = custom_weekly_start
            weekly_end_date = custom_weekly_end
        else:
            # 如果沒有自定義時間範圍，使用原本的邏輯
            if execution_time is None or pd.isna(execution_time):
                print(" - analyze_chart: execution_time is None or NaT, using latest data time as weekly end date.")
                weekly_end_date = latest_raw_data_time
            else:
                print(f" - analyze_chart: execution_time is provided ({execution_time}), using it as weekly end date.")
                weekly_end_date = execution_time

            if pd.isna(weekly_end_date):
                print(f" - analyze_chart: Unable to determine weekly end date (latest_raw_data_time is also invalid). Skipping analysis.")
                return None

            weekly_start_date = weekly_end_date - pd.Timedelta(days=6)

        # baseline 以當週開始前一秒為結束點，最多往前取六個月。
        baseline_end_date = weekly_start_date - pd.Timedelta(seconds=1)
        initial_baseline_start_date = baseline_end_date - pd.DateOffset(months=6)

        print(f" - analyze_chart: 計算出的時間範圍")
        print(f"   Weekly 週期: {weekly_start_date} to {weekly_end_date}")
        print(f"   Maximum Baseline 基線: {initial_baseline_start_date} to {baseline_end_date}")
        print("   Baseline 選擇規則: 1 個月 >= 200 點，否則 3 個月 >= 200 點，最後使用 6 個月")

        try:
            # === 提前進行數據類型判斷 ===
            if raw_df is None or raw_df.empty or 'point_val' not in raw_df.columns:
                print(" - analyze_chart: raw_df 無效或為空，預設為連續型")
                data_type = 'continuous'
            else:
                # 使用全部 point_val（移除 NaN）來判斷是否為離散
                data_type = determine_data_type(raw_df['point_val'].dropna())
                print(f" - analyze_chart: 數據類型判斷結果: {data_type}")
            
            chart_info['data_type'] = data_type
            chart_info['by_tool_median_shift_k_threshold'] = self.oob_settings.get(
                'by_tool_median_shift_k_threshold',
                2
            )
            chart_info['by_tool_percentile_profile'] = normalize_by_tool_percentile_profile(
                self.oob_settings.get('by_tool_percentile_profile')
            )
            chart_info['by_tool_peer_gate_bypass_k_threshold'] = self.oob_settings.get(
                'by_tool_peer_gate_bypass_k_threshold',
                5
            )
            chart_info['by_tool_use_peer_baseline'] = self.oob_settings.get(
                'by_tool_use_peer_baseline',
                True
            )
            chart_info['run_by_tool_median_shift'] = self.oob_settings.get(
                'run_by_tool_median_shift',
                False
            )
            chart_info['_by_tool_median_shift_cache'] = self.by_tool_median_shift_cache

            # === 根據數據類型分流處理 ===
            if data_type == 'discrete':
                print(f" - analyze_chart: 執行離散型專用流程 for {group_name}/{chart_name}")
                result = self._process_discrete_chart(raw_df, chart_info, weekly_start_date, weekly_end_date, 
                                                    initial_baseline_start_date, baseline_end_date)
            else:
                print(f" - analyze_chart: 執行連續型流程 for {group_name}/{chart_name}")
                result = process_single_chart(chart_info.copy(), raw_df, initial_baseline_start_date, 
                                            baseline_end_date, weekly_start_date, weekly_end_date)
                if result:
                    result['data_type'] = 'continuous'

            if result is None:
                print(f" - analyze_chart: 處理返回 None for {group_name}/{chart_name}")
                return None

            # === 共同的後處理步驟 ===
            print(f" - analyze_chart: 準備生成圖表 for {group_name}/{chart_name}")
            
            # 提取 record_results 供繪圖使用
            record_results = {
                'record_high': result.get('record_high', False),
                'record_low': result.get('record_low', False),
                'record_high_count': result.get('record_high_count', 0),
                'record_low_count': result.get('record_low_count', 0),
                'record_high_low_count': result.get('record_high_low_count', 0),
                'record_high_low_risk': result.get('record_high_low_risk', 'NONE'),
                'record_high_low_display': result.get('record_high_low_display', 'None (High=0, Low=0, Total=0)')
            }

            oob_true_keys = [k for k in OOB_SUMMARY_KEYS if result.get(k) == 'HIGHLIGHT']
            oob_summary = ', '.join(oob_true_keys) if oob_true_keys else 'N/A'

            # 圖表與 OOB 計算使用相同 baseline；Weekly 圖會再篩選成當週資料。
            chart_raw_df = filter_analysis_display_window(
                raw_df,
                result.get('baseline_start_date', initial_baseline_start_date),
                weekly_end_date
            )
            print(
                f" - analyze_chart: 圖表時間範圍 "
                f"{chart_raw_df['point_time'].min()} to {chart_raw_df['point_time'].max()} "
                f"({len(chart_raw_df)} 點)"
            )
            
            image_path = 'N/A'
            weekly_image_path = 'N/A'
            violated_rules = None

            if use_interactive_charts and render_charts:
                # 生成互動式 SPC 圖表（返回 FigureCanvas）
                spc_canvas, violated_rules = plot_spc_chart_interactive(chart_raw_df, chart_info, weekly_start_date, weekly_end_date, record_results=record_results, use_batch_id_labels=use_batch_id_labels, oob_info=oob_summary)
                print(f" - analyze_chart: plot_spc_chart_interactive 完成")

                # 生成互動式週圖表（返回 FigureCanvas）
                weekly_canvas = plot_weekly_spc_chart_interactive(chart_raw_df, chart_info, weekly_start_date, weekly_end_date, record_results=record_results, use_batch_id_labels=use_batch_id_labels, oob_info=oob_summary)
                print(f" - analyze_chart: plot_weekly_spc_chart_interactive 完成")
                
                # 儲存 canvas 供 UI 使用
                result['spc_canvas'] = spc_canvas
                result['weekly_canvas'] = weekly_canvas
            elif render_charts:
                # 生成靜態 SPC 圖表
                image_path, violated_rules = plot_spc_chart(chart_raw_df, chart_info, weekly_start_date, weekly_end_date)
                print(f" - analyze_chart: plot_spc_chart 完成，image_path: {image_path}")

                # 生成靜態週圖表
                weekly_image_path = plot_weekly_spc_chart(chart_raw_df, chart_info, weekly_start_date, weekly_end_date)
                print(f" - analyze_chart: plot_weekly_spc_chart 完成，weekly_image_path: {weekly_image_path}")
            else:
                violated_rules = compute_violated_rules(chart_raw_df, chart_info, weekly_start_date, weekly_end_date)
                print(" - analyze_chart: skipped chart rendering; computed violated rules only")

            # Cpk 計算
            weekly_data = raw_df[(raw_df['point_time'] >= weekly_start_date) & 
                               (raw_df['point_time'] <= weekly_end_date)].copy()
            cpk_result = calculate_cpk(weekly_data, chart_info)
            result['Cpk'] = cpk_result.get('Cpk', np.nan) if cpk_result else np.nan

            # 更新結果
            result['violated_rules'] = violated_rules if violated_rules is not None else {}
            self.build_result(result, image_path, weekly_image_path)
            for key in [
                'by_tool_median_shift_display',
                'by_tool_median_shift_max_tool',
                'by_tool_median_shift_max_diff',
                'by_tool_median_shift_max_k',
                'by_tool_median_shift_tool_count',
                'by_tool_median_shift_top_tools',
                'by_tool_median_shift_top_count',
                'by_tool_eligible_count',
                'by_tool_shift_diagnostics',
                'by_tool_median_shift_all_tools_json',
            ]:
                chart_info[key] = result.get(key)

            # 儲存原始處理後的資料，供 UI 在需要時繪製額外圖表
            try:
                # 確保 'Matching' 一定存在於儲存的 raw_df 中
                if 'Matching' not in chart_raw_df.columns:
                    try:
                        print("[DEBUG analyze_chart] 'Matching' 欄位在 processed data 中缺失，將自動填入 'Unknown'")
                        temp_df = chart_raw_df.copy()
                        temp_df['Matching'] = 'Unknown'
                        result['raw_df'] = temp_df
                    except Exception:
                        print("[Warning analyze_chart] 無法複製 processed raw_df，直接使用引用")
                        chart_raw_df['Matching'] = 'Unknown'
                        result['raw_df'] = chart_raw_df
                else:
                    result['raw_df'] = chart_raw_df.copy()

                result['weekly_start_date'] = weekly_start_date
                result['weekly_end_date'] = weekly_end_date
                result['chart_info'] = chart_info.copy()
            except Exception:
                # 如果複製失敗，仍保留原始 reference（保險起見）
                if 'ByTool' not in chart_raw_df.columns:
                    chart_raw_df['ByTool'] = 'Unknown'
                result['raw_df'] = chart_raw_df
                result['weekly_start_date'] = weekly_start_date
                result['weekly_end_date'] = weekly_end_date
                result['chart_info'] = chart_info

            print(f" - analyze_chart 處理完成並返回結果 for {group_name}/{chart_name}")
            self.pump_ui_status(f"Analyzed OOB {group_name}/{chart_name}", force=False)
            return result

        except Exception as e:
                print(f"[Error] analyze_chart 處理圖表 {group_name}/{chart_name} 時發生錯誤: {str(e)}")
                traceback.print_exc()
                return None

    def _process_discrete_chart(self, raw_df, chart_info, weekly_start_date, weekly_end_date, 
                              initial_baseline_start_date, baseline_end_date):
        """
        離散型數據的專用處理流程，包含 record high low 判斷
        """
        group_name = chart_info.get('group_name', 'Unknown')
        chart_name = chart_info.get('chart_name', 'Unknown')
        
        print(f" - _process_discrete_chart: 開始離散型專用處理 {group_name}/{chart_name}")
        
        try:
            # === 基線範圍選擇邏輯 ===
            actual_baseline_start_date, baseline_data, baseline_months = select_baseline_window(
                raw_df, baseline_end_date
            )
            print(
                f" - _process_discrete_chart: 使用 {baseline_months} 個月 baseline，"
                f"共 {len(baseline_data)} 點"
            )
            baseline_insufficient = False

            weekly_data = raw_df[(raw_df['point_time'] >= weekly_start_date) & 
                               (raw_df['point_time'] <= weekly_end_date)].copy()

            baseline_empty = baseline_data.empty
            if baseline_empty:
                print(f" - _process_discrete_chart: 基線數據為空，但仍繼續處理 WE Rule 和圖表生成")
                baseline_insufficient = True
                
            if weekly_data.empty:
                print(f" - _process_discrete_chart: 週數據為空，跳過處理")
                return None

            # === 計算統計數據 ===
            def calculate_statistics(data):
                if data.shape[0] <= 1:
                    sigma = 0.0
                else:
                    sigma = data['point_val'].std()
                if np.isnan(sigma):
                    sigma = 0.0
                return {
                    'values': data['point_val'].values,
                    'cnt': data.shape[0],
                    'mean': data['point_val'].mean(),
                    'sigma': sigma
                }

            base_data_dict = calculate_statistics(baseline_data) if not baseline_empty else None
            weekly_data_dict = calculate_statistics(weekly_data)

            if not baseline_empty:
                print(f" - _process_discrete_chart: 基線統計 - cnt={base_data_dict['cnt']}, mean={base_data_dict['mean']}")
            else:
                print(f" - _process_discrete_chart: 基線數據為空，跳過基線統計輸出")
            print(f" - _process_discrete_chart: 週統計 - cnt={weekly_data_dict['cnt']}, mean={weekly_data_dict['mean']}")

            # === 初始化結果字典 ===
            result = {
                'data_cnt': weekly_data_dict['cnt'],
                'ooc_cnt': 0,
                'oos_cnt': 0,
                'WE_Rule': '',
                'OOB_Rule': '',
                'Material_no': chart_info.get('material_no', 'N/A'),
                'group_name': chart_info.get('group_name', 'N/A'),
                'chart_name': chart_info.get('chart_name', 'N/A'),
                'chart_ID': chart_info.get('ChartID', 'N/A'),
                'Characteristics': chart_info.get('Characteristics', 'N/A'),
                'USL': chart_info.get('USL', 'N/A'),
                'LSL': chart_info.get('LSL', 'N/A'),
                'UCL': chart_info.get('UCL', 'N/A'),
                'LCL': chart_info.get('LCL', 'N/A'),
                'Target': chart_info.get('Target', 'N/A'),
                'Resolution': chart_info.get('Resolution', 'N/A'),
                'baseline_insufficient': baseline_insufficient,
                'baseline_empty': baseline_empty,  # 新增標記
                'baseline_months': baseline_months,
                'baseline_data_count': len(baseline_data),
                'baseline_start_date': actual_baseline_start_date,
                'baseline_end_date': baseline_end_date,
                'data_type': 'discrete'
            }

            weekly_df = pd.DataFrame({'point_val': weekly_data['point_val']})
            oos_results = oos_calculator(
                weekly_df, chart_info.get('USL'), chart_info.get('LSL'),
                chart_info.get('Characteristics', 'Nominal')
            )
            result['oos_cnt'] = oos_results[1]

            if not baseline_insufficient and not baseline_empty:
                # === OOC 計算 ===
                print(" - _process_discrete_chart: 計算 OOC...")
                ooc_results = ooc_calculator(weekly_df, chart_info.get('UCL'), chart_info.get('LCL'))
                ooc_highlight = review_ooc_results(ooc_results[1], ooc_results[2])
                three_o7d_highlight = review_3o7d_results(ooc_results[1])
                result['ooc_cnt'] = ooc_results[1]
                
                # === 離散型 OOB 計算 ===
                print(" - _process_discrete_chart: 計算離散型 OOB...")
                discrete_oob_result = discrete_oob_calculator(
                    base_data_dict, weekly_data_dict, chart_info,
                    raw_df, weekly_start_date, weekly_end_date,
                    actual_baseline_start_date, baseline_end_date
                )
                
                # === Record High Low 計算 ===
                print(" - _process_discrete_chart: 計算 record high low...")
                # DEBUG: 輸出時間範圍信息
                print(f" - DEBUG: 基線時間範圍 - 從 {actual_baseline_start_date} 到 {baseline_end_date}")
                print(f" - DEBUG: 當週時間範圍 - 從 {weekly_start_date} 到 {weekly_end_date}")
                print(f" - DEBUG: 基線結束與當週開始間隔 = {weekly_start_date - baseline_end_date}")
                record_results = record_high_low_calculator(
                    weekly_data['point_val'].values, 
                    baseline_data['point_val'].values
                )
                if chart_info.get('run_by_tool_median_shift', False):
                    by_tool_median_results = by_tool_median_shift_calculator(
                        raw_df, baseline_data, weekly_data, chart_info
                    )
                else:
                    by_tool_median_results = default_by_tool_median_shift_result('Disabled')
                
                # === 更新結果 ===
                result.update({
                    'HL_P95_shift': discrete_oob_result.get('HL_P95_shift', 'NO_HIGHLIGHT'),
                    'HL_P50_shift': discrete_oob_result.get('HL_P50_shift', 'NO_HIGHLIGHT'),
                    'HL_P05_shift': discrete_oob_result.get('HL_P05_shift', 'NO_HIGHLIGHT'),
                    'HL_sticking_shift': discrete_oob_result.get('HL_sticking_shift', 'NO_HIGHLIGHT'),
                    'HL_trending': discrete_oob_result.get('HL_trending', 'NO_HIGHLIGHT'),
                    'HL_high_OOC': ooc_highlight,
                    'HL_OOS': 'HIGHLIGHT' if oos_results[1] > 0 else 'NO_HIGHLIGHT',
                    'HL_3O7D': three_o7d_highlight,
                    'HL_by_tool_shift': by_tool_median_results.get(
                        'HL_by_tool_shift',
                        by_tool_median_results.get('HL_by_tool_median_shift', 'NO_HIGHLIGHT')
                    ),
                    'HL_category_LT_shift': discrete_oob_result.get('HL_category_LT_shift', 'NO_HIGHLIGHT'),
                    'HL_record_high_low': record_results.get('highlight_status', 'NO_HIGHLIGHT'),
                    'record_high': record_results.get('record_high', False),
                    'record_low': record_results.get('record_low', False),
                    'record_high_count': record_results.get('record_high_count', 0),
                    'record_low_count': record_results.get('record_low_count', 0),
                    'record_high_low_count': record_results.get('record_high_low_count', 0),
                    'record_high_low_risk': record_results.get('record_high_low_risk', 'NONE'),
                    'record_high_low_display': record_results.get('record_high_low_display', 'None (High=0, Low=0, Total=0)'),
                    'by_tool_median_shift_display': by_tool_median_results.get('by_tool_median_shift_display', 'N/A'),
                    'by_tool_median_shift_max_tool': by_tool_median_results.get('by_tool_median_shift_max_tool', 'N/A'),
                    'by_tool_median_shift_max_diff': by_tool_median_results.get('by_tool_median_shift_max_diff', np.nan),
                    'by_tool_median_shift_max_k': by_tool_median_results.get('by_tool_median_shift_max_k', np.nan),
                    'by_tool_median_shift_tool_count': by_tool_median_results.get('by_tool_median_shift_tool_count', 0),
                    'by_tool_median_shift_top_tools': by_tool_median_results.get('by_tool_median_shift_top_tools', 'N/A'),
                    'by_tool_median_shift_top_count': by_tool_median_results.get('by_tool_median_shift_top_count', 0),
                    'by_tool_eligible_count': by_tool_median_results.get('by_tool_eligible_count', 0),
                    'by_tool_shift_diagnostics': by_tool_median_results.get('by_tool_shift_diagnostics', 'N/A'),
                    'by_tool_median_shift_all_tools_json': by_tool_median_results.get('by_tool_median_shift_all_tools_json', '[]')
                })
                
                print(f" - _process_discrete_chart: 離散型 OOB 計算完成")
                
            else:
                # 基線不足時設置所有 OOB 為 NO_HIGHLIGHT
                result.update({
                    'HL_P95_shift': 'NO_HIGHLIGHT',
                    'HL_P50_shift': 'NO_HIGHLIGHT',
                    'HL_P05_shift': 'NO_HIGHLIGHT',
                    'HL_sticking_shift': 'NO_HIGHLIGHT',
                    'HL_trending': 'NO_HIGHLIGHT',
                    'HL_high_OOC': 'NO_HIGHLIGHT',
                    'HL_OOS': 'HIGHLIGHT' if result.get('oos_cnt', 0) > 0 else 'NO_HIGHLIGHT',
                    'HL_3O7D': 'NO_HIGHLIGHT',
                    'HL_by_tool_shift': 'NO_HIGHLIGHT',
                    'HL_category_LT_shift': 'NO_HIGHLIGHT',
                    'HL_record_high_low': 'NO_HIGHLIGHT',
                    'record_high': False,
                    'record_low': False,
                    'record_high_count': 0,
                    'record_low_count': 0,
                    'record_high_low_count': 0,
                    'record_high_low_risk': 'NONE',
                    'record_high_low_display': 'None (High=0, Low=0, Total=0)',
                    'by_tool_median_shift_display': 'No valid baseline',
                    'by_tool_median_shift_max_tool': 'N/A',
                    'by_tool_median_shift_max_diff': np.nan,
                    'by_tool_median_shift_max_k': np.nan,
                    'by_tool_median_shift_tool_count': 0,
                    'by_tool_median_shift_top_tools': 'N/A',
                    'by_tool_median_shift_top_count': 0,
                    'by_tool_eligible_count': 0,
                    'by_tool_shift_diagnostics': 'No valid baseline',
                    'by_tool_median_shift_all_tools_json': '[]'
                })
                print(f" - _process_discrete_chart: 基線數據不足，所有 OOB 設為 NO_HIGHLIGHT")

            print(f" - _process_discrete_chart: 離散型處理完成 {group_name}/{chart_name}")
            return result

        except Exception as e:
            print(f" - _process_discrete_chart: 處理錯誤 {group_name}/{chart_name}: {e}")
            traceback.print_exc()
            return None

    def build_result(self, result, image_path, weekly_image_path):
        violated_rules = result.get('violated_rules', {})
        we_true_keys = [k for k, v in violated_rules.items() if v]
        result['WE_Rule'] = ', '.join(we_true_keys) if we_true_keys else 'N/A'
        # 只要當週有任何點違規就亮 HL
        result['HL_WE'] = 'HIGHLIGHT' if we_true_keys else 'NO_HIGHLIGHT'

        oob_true_keys = [k for k in OOB_SUMMARY_KEYS if result.get(k) == 'HIGHLIGHT']
        result['OOB_Rule'] = ', '.join(oob_true_keys) if oob_true_keys else 'N/A'

        for key in OOB_KEYS:
            if key not in ['HL_record_high_low', 'HL_by_tool_shift']:
                result.pop(key, None)
        result.pop('violated_rules', None) # 移除原始的 violated_rules 字典

        result['chart_path'] = image_path
        result['weekly_chart_path'] = weekly_image_path

        # --- 修改點：更強健的 group_name/chart_name 處理 ---
        # 確保 group_name 和 chart_name 都是字符串格式
        raw_group_name = result.get('group_name') or result.get('GroupName')
        raw_chart_name = result.get('chart_name') or result.get('ChartName')
        
        # 處理 group_name
        if raw_group_name is None or raw_group_name == '':
            result['group_name'] = 'N/A'
        else:
            result['group_name'] = str(raw_group_name)  # 強制轉換為字符串
        
        # 處理 chart_name
        if raw_chart_name is None or raw_chart_name == '':
            result['chart_name'] = 'N/A'
        else:
            result['chart_name'] = str(raw_chart_name)  # 強制轉換為字符串

        print(f"DEBUG: build_result - 原始 group_name: {raw_group_name} (類型:{type(raw_group_name)})")
        print(f"DEBUG: build_result - 原始 chart_name: {raw_chart_name} (類型:{type(raw_chart_name)})")
        print(f"DEBUG: build_result - 處理後 group_name: '{result['group_name']}'")
        print(f"DEBUG: build_result - 處理後 chart_name: '{result['chart_name']}'")

        # 確保 Cpk 在 result 中，即使是 N/A 或 NaT
        if 'Cpk' not in result:
            result['Cpk'] = np.nan

        print(f" - build_result 完成更新 result for {result.get('group_name', 'Unknown')}/{result.get('chart_name', 'Unknown')}")

    def export_oob_alarm_ppt(self):
        from oob_alarm_report import alarm_items, export_oob_alarm_ppt
        results = list(self.results)
        if not any(alarm_items(result) for result in results):
            QtWidgets.QMessageBox.information(self, "OOB Alarm PPT", "目前沒有可匯出的異常結果，請先執行 OOB 分析。")
            return
        path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self, "Export OOB Alarm PPT", resource_path("OOB_Alarm_Report.pptx"), "PowerPoint (*.pptx)",
        )
        if not path:
            return
        if not path.lower().endswith('.pptx'):
            path += '.pptx'
        dialog = QtWidgets.QProgressDialog("Preparing OOB alarm report...", tr('cancel'), 0, len(results), self)
        dialog.setWindowModality(QtCore.Qt.WindowModality.WindowModal)
        dialog.setMinimumDuration(0)
        dialog.setAutoClose(False)
        dialog.setAutoReset(False)
        dialog.show()
        self.export_oob_ppt_button.setEnabled(False)
        self.start_button.setEnabled(False)

        def progress(current, total):
            dialog.setMaximum(total)
            dialog.setValue(current)
            QtWidgets.QApplication.processEvents()
            return not dialog.wasCanceled()

        try:
            output = export_oob_alarm_ppt(
                results, path, ensure_images=self.ensure_oob_report_images,
                progress=progress, rule_checker=check_rules,
            )
            if output:
                QtWidgets.QMessageBox.information(self, "OOB Alarm PPT", f"簡報已匯出：\n{output}")
        except Exception as exc:
            QtWidgets.QMessageBox.critical(self, "OOB Alarm PPT", f"匯出失敗：\n{exc}")
        finally:
            dialog.close()
            self.export_oob_ppt_button.setEnabled(True)
            self.start_button.setEnabled(True)

    def ensure_oob_report_images(self, result):
        """Reuse the saved four charts and generate missing By Tool exports on demand."""
        self.ensure_result_chart_images(result)
        for key, prefix, plotter in (
            ('by_tool_color_path', 'ByTool_Color', plot_spc_by_tool_color),
            ('by_tool_group_path', 'ByTool_Group', plot_spc_by_tool_group),
        ):
            path = result.get(key)
            if path and os.path.isfile(str(path)):
                continue
            if result.get('raw_df') is None or result.get('chart_info') is None:
                continue
            path = make_output_image_path(prefix, result.get('group_name', 'NA'), result.get('chart_name', 'NA'))
            canvas = plotter(
                result['raw_df'], result['chart_info'],
                result.get('weekly_start_date'), result.get('weekly_end_date'),
                oob_info=result.get('OOB_Rule', 'N/A'), figure_size=(8, 3.6),
            )
            try:
                canvas.figure.savefig(path, dpi=160, bbox_inches='tight')
                result[key] = path
            finally:
                canvas.deleteLater()

    def ensure_result_chart_images(self, result):
        raw_df = result.get('raw_df')
        chart_info = result.get('chart_info')
        ws = result.get('weekly_start_date')
        we = result.get('weekly_end_date')
        if raw_df is None or chart_info is None or ws is None or we is None:
            return

        group_name = result.get('group_name', chart_info.get('group_name', 'NA'))
        chart_name = result.get('chart_name', chart_info.get('chart_name', 'NA'))

        chart_path = result.get('chart_path')
        spc_canvas = result.get('spc_canvas')
        if spc_canvas is not None:
            chart_path = make_output_image_path('SPC', group_name, chart_name)
            save_canvas_figure_for_excel(spc_canvas, chart_path, figure_size=(10, 4.5))
        elif not chart_path or chart_path == 'N/A' or not os.path.exists(str(chart_path)):
            chart_path, _ = plot_spc_chart(raw_df, chart_info, ws, we)
        result['chart_path'] = chart_path

        weekly_chart_path = result.get('weekly_chart_path')
        weekly_canvas = result.get('weekly_canvas')
        if weekly_canvas is not None:
            weekly_chart_path = make_output_image_path('Weekly_SPC', group_name, chart_name)
            save_canvas_figure_for_excel(weekly_canvas, weekly_chart_path, figure_size=(10, 4.5))
        elif not weekly_chart_path or weekly_chart_path == 'N/A' or not os.path.exists(str(weekly_chart_path)):
            weekly_chart_path = plot_weekly_spc_chart(raw_df, chart_info, ws, we)
        result['weekly_chart_path'] = weekly_chart_path

    def save_results(self):
        # 產生 By Tool 圖表圖片供 Excel 使用
        by_tool_dir = os.path.join(resource_path('output'), 'by_tool_images')
        os.makedirs(by_tool_dir, exist_ok=True)
        total_results = max(len(self.results), 1)
        for idx, result in enumerate(self.results):
            result.setdefault('by_tool_color_path', 'N/A')
            result.setdefault('by_tool_group_path', 'N/A')
            raw_df = result.get('raw_df')
            chart_info = result.get('chart_info')
            ws = result.get('weekly_start_date')
            we = result.get('weekly_end_date')
            oob_info = result.get('OOB_Rule', 'N/A')
            if raw_df is None or chart_info is None:
                continue
            try:
                self.pump_ui_status(f"85% - Preparing export charts {idx + 1}/{total_results}", force=(idx == 0))
                self.ensure_result_chart_images(result)

                base_name = f"{result.get('group_name', 'NA')}_{result.get('chart_name', 'NA')}"
                safe_name = re.sub(r'[\\/*?:"<>|]', '_', base_name)
                color_path = os.path.join(by_tool_dir, f"{safe_name}_bytool_color.png")
                group_path = os.path.join(by_tool_dir, f"{safe_name}_bytool_group.png")

                # Excel uses a taller export-only canvas. The GUI keeps its compact
                # wide canvas, while the workbook gets a readable chart aspect ratio.
                self.pump_ui_status(f"85% - Generating by-tool color chart {idx + 1}/{total_results}", force=False)
                color_canvas = plot_spc_by_tool_color(
                    raw_df, chart_info, ws, we,
                    oob_info=oob_info,
                    figure_size=(11, 4.2)
                )
                color_canvas.figure.savefig(color_path, dpi=140, bbox_inches='tight')
                result['by_tool_color_path'] = color_path

                self.pump_ui_status(f"85% - Generating by-tool group chart {idx + 1}/{total_results}", force=False)
                group_canvas = plot_spc_by_tool_group(
                    raw_df, chart_info, ws, we,
                    oob_info=oob_info,
                    figure_size=(11, 4.2)
                )
                group_canvas.figure.savefig(group_path, dpi=140, bbox_inches='tight')
                result['by_tool_group_path'] = group_path
            except Exception as e:
                print(f"[Warning] Failed to save By Tool charts: {e}")
            finally:
                if hasattr(self, 'progress_bar'):
                    percent = min(95, 85 + int(((idx + 1) / total_results) * 10))
                    self.progress_bar.setValue(max(self.progress_bar.value(), percent))
                    self.pump_ui_status(
                        f"{percent}% - Saving by-tool charts {idx + 1}/{total_results}",
                        force=(idx == total_results - 1)
                    )

        results_df = pd.DataFrame(self.results)

        # 確保所有預期的列都存在，包括新增的數據類型欄位
        expected_cols = ['data_cnt', 'ooc_cnt', 'oos_cnt', 'WE_Rule', 'OOB_Rule', 'data_type', 'Material_no',
                         'group_name', 'chart_name', 'chart_ID', 'Characteristics',
                         'USL', 'LSL', 'UCL', 'LCL', 'Target', 'Cpk', 'Resolution',
                         'HL_by_tool_shift', 'by_tool_median_shift_display',
                         'by_tool_median_shift_max_tool',
                         'by_tool_median_shift_max_diff', 'by_tool_median_shift_max_k',
                         'by_tool_median_shift_tool_count', 'by_tool_median_shift_top_tools',
                         'by_tool_median_shift_top_count', 'by_tool_eligible_count',
                         'by_tool_shift_diagnostics',
                         'by_tool_median_shift_all_tools_json',
                         'HL_record_high_low', 'record_high', 'record_low',
                         'record_high_count', 'record_low_count', 'record_high_low_count',
                         'record_high_low_risk', 'record_high_low_display',
                 'chart_path', 'weekly_chart_path', 'by_tool_color_path', 'by_tool_group_path']
        for col in expected_cols:
            if col not in results_df.columns:
                results_df[col] = np.nan

        cols_to_order = [col for col in expected_cols if col in results_df.columns]
        results_df = results_df[cols_to_order]

        results_df = results_df.replace([np.nan, np.inf, -np.inf], 'N/A')

        try:
             if hasattr(self, 'progress_bar'):
                 self.progress_bar.setValue(max(self.progress_bar.value(), 96))
                 self.pump_ui_status("96% - Writing Excel...", self.progress_bar.value(), force=True)
             save_results_to_excel(
                 results_df,
                 output_path=resource_path('result_with_images.xlsx')
             )
             if hasattr(self, 'progress_bar'):
                 self.progress_bar.setValue(max(self.progress_bar.value(), 98))
                 self.pump_ui_status("98% - Excel saved", self.progress_bar.value(), force=True)
             print("Results saved to Excel.")
        except Exception as e:
             print(f"Error saving results to Excel: {e}")
             self.show_error("Save Error", f"Failed to save results to Excel: {e}")

    def display_image(self, result, index):
        group_name = result.get('group_name', 'Unknown')
        chart_name = result.get('chart_name', 'Unknown')
        self.pump_ui_status(f"Rendering UI chart {group_name}/{chart_name}", force=False)
        # 檢查是否有互動式圖表 canvas
        spc_canvas = result.get('spc_canvas')
        weekly_canvas = result.get('weekly_canvas')
        raw_df = result.get('raw_df')
        chart_info = result.get('chart_info')
        current_oob_summary = result.get('OOB_Rule', 'N/A')
        show_by_tool = self.oob_settings.get('show_by_tool_charts', False)
        ws = result.get('weekly_start_date')
        we = result.get('weekly_end_date')

        # 1. Total Chart
        if spc_canvas:
            spc_chart_layout = self.create_canvas_layout(spc_canvas, min_width=500, min_height=180)
        else:
            spc_image_path = result.get('chart_path')
            if not spc_image_path or not os.path.exists(spc_image_path):
                print(f"[Warning] SPC chart image path invalid: {spc_image_path}")
                spc_chart_layout = QtWidgets.QVBoxLayout()
                spc_chart_layout.addWidget(QtWidgets.QLabel("SPC Chart Not Available"))
            else:
                spc_chart_layout = self.create_image_layout(spc_image_path)

        # 2. Weekly Chart
        if weekly_canvas:
            weekly_chart_layout = self.create_canvas_layout(weekly_canvas, min_width=500, min_height=180)
        else:
            weekly_image_path = result.get('weekly_chart_path')
            if not weekly_image_path or not os.path.exists(weekly_image_path):
                print(f"[Warning] Weekly chart image path invalid: {weekly_image_path}")
                weekly_chart_layout = QtWidgets.QVBoxLayout()
                weekly_chart_layout.addWidget(QtWidgets.QLabel("Weekly Chart Not Available"))
            else:
                weekly_chart_layout = self.create_image_layout(weekly_image_path)

        # 3. By Tool (Color)
        tool_color_layout = QtWidgets.QVBoxLayout()
        if show_by_tool and raw_df is not None and chart_info is not None:
            tool_color_canvas = result.get('by_tool_color_canvas')
            if tool_color_canvas is not None:
                tool_color_layout = self.create_canvas_layout(tool_color_canvas, min_width=500, min_height=180)
            else:
                tool_color_layout = self.create_by_tool_placeholder_layout(result, index, "By Tool (Color)")

        # 4. By Tool (Group)
        tool_group_layout = QtWidgets.QVBoxLayout()
        if show_by_tool and raw_df is not None and chart_info is not None:
            tool_group_canvas = result.get('by_tool_group_canvas')
            if tool_group_canvas is not None:
                tool_group_layout = self.create_canvas_layout(tool_group_canvas, min_width=500, min_height=180)
            else:
                tool_group_layout = self.create_by_tool_placeholder_layout(result, index, "By Tool (Group)")

        # 5. Info
        info_layout = QtWidgets.QVBoxLayout()
        info_layout.addWidget(self.create_info_label(result))

        # 設定 Layout 欄位伸展權重（核心關鍵）
        self.image_grid_layout.setColumnStretch(0, 2)  # 文字資訊稍微寬一點，避免換行太嚴重
        self.image_grid_layout.setColumnStretch(1, 5)  # 四張圖權重統一
        self.image_grid_layout.setColumnStretch(2, 5)
        if show_by_tool:
            self.image_grid_layout.setColumnStretch(3, 5)
            self.image_grid_layout.setColumnStretch(4, 5)
        else:
            self.image_grid_layout.setColumnStretch(3, 0)
            self.image_grid_layout.setColumnStretch(4, 0)

        # 更新 Grid：總共 5 欄 (重新排列順序：Chart Info. 移到最左邊)
        self.image_grid_layout.addLayout(info_layout, index, 0)           # Column 0: Chart Info.
        self.image_grid_layout.addLayout(spc_chart_layout, index, 1)       # Column 1: Total Chart
        self.image_grid_layout.addLayout(weekly_chart_layout, index, 2)    # Column 2: Weekly Chart
        self.image_grid_layout.addLayout(tool_color_layout, index, 3)      # Column 3: By Tool (Color)
        self.image_grid_layout.addLayout(tool_group_layout, index, 4)      # Column 4: By Tool (Group)
        self.pump_ui_status(f"Rendered UI chart {group_name}/{chart_name}", force=False)

    def create_by_tool_placeholder_layout(self, result, index, title):
        layout = QtWidgets.QVBoxLayout()
        layout.setContentsMargins(0, 0, 0, 0)

        label = QtWidgets.QLabel(f"{title}\nNot loaded")
        label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        label.setMinimumSize(500, 140)
        label.setStyleSheet("""
            QLabel {
                color: #666666;
                background-color: #f7f7f7;
                border: 1px dashed #bbbbbb;
                border-radius: 4px;
                padding: 12px;
            }
        """)

        button = QtWidgets.QPushButton("Load By Tool Charts")
        button.setMinimumWidth(220)
        button.setMaximumWidth(260)
        button.clicked.connect(lambda: self.load_by_tool_charts(result, index))

        layout.addWidget(label)
        layout.addWidget(button, alignment=QtCore.Qt.AlignmentFlag.AlignCenter)
        return layout

    def load_by_tool_charts(self, result, index):
        try:
            QtWidgets.QApplication.setOverrideCursor(QtCore.Qt.CursorShape.WaitCursor)
            self._ensure_by_tool_canvases(result)
        except Exception as e:
            import traceback
            print(f"[Warning] Failed to generate By Tool charts: {e}")
            print(traceback.format_exc())
            self._replace_grid_layout(index, 3, self._create_by_tool_error_layout(str(e)))
            self._replace_grid_layout(index, 4, self._create_by_tool_error_layout(str(e)))
            return
        finally:
            QtWidgets.QApplication.restoreOverrideCursor()

        color_canvas = result.get('by_tool_color_canvas')
        group_canvas = result.get('by_tool_group_canvas')
        if color_canvas is not None:
            self._replace_grid_layout(index, 3, self.create_canvas_layout(color_canvas, min_width=500, min_height=180))
        if group_canvas is not None:
            self._replace_grid_layout(index, 4, self.create_canvas_layout(group_canvas, min_width=500, min_height=180))

    def _ensure_by_tool_canvases(self, result):
        raw_df = result.get('raw_df')
        chart_info = result.get('chart_info')
        if raw_df is None or chart_info is None:
            raise ValueError("Missing raw data or chart info")

        ws = result.get('weekly_start_date')
        we = result.get('weekly_end_date')
        oob_info = result.get('OOB_Rule', 'N/A')

        if result.get('by_tool_color_canvas') is None:
            result['by_tool_color_canvas'] = plot_spc_by_tool_color(raw_df, chart_info, ws, we, oob_info=oob_info)
        if result.get('by_tool_group_canvas') is None:
            result['by_tool_group_canvas'] = plot_spc_by_tool_group(raw_df, chart_info, ws, we, oob_info=oob_info)

    def _replace_grid_layout(self, row, column, new_layout):
        old_item = self.image_grid_layout.itemAtPosition(row, column)
        if old_item is not None:
            old_widget = old_item.widget()
            old_layout = old_item.layout()
            if old_widget is not None:
                self.image_grid_layout.removeWidget(old_widget)
                old_widget.deleteLater()
            elif old_layout is not None:
                self.image_grid_layout.removeItem(old_item)
                self.clear_layout(old_layout)

        self.image_grid_layout.addLayout(new_layout, row, column)
        self.image_grid_layout.invalidate()
        QtWidgets.QApplication.processEvents()

    def _create_by_tool_error_layout(self, message):
        layout = QtWidgets.QVBoxLayout()
        label = QtWidgets.QLabel(f"By Tool chart failed\n{message}")
        label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        label.setWordWrap(True)
        label.setMinimumSize(500, 140)
        label.setStyleSheet("color: #b00020; background-color: #fff5f5; border: 1px solid #e0a0a0; padding: 12px;")
        layout.addWidget(label)
        return layout

    def create_image_layout(self, image_path):
        layout = QtWidgets.QVBoxLayout()
        layout.setContentsMargins(30, 0, 0, 0)

        image_label = self.create_image_label(image_path, max_width=450, max_height=550)
        view_button = self.create_view_button(image_path)

        layout.addWidget(image_label)
        layout.addWidget(view_button, alignment=QtCore.Qt.AlignmentFlag.AlignCenter)
        return layout
    def create_canvas_layout(self, canvas, min_width=800, min_height=200):
        """
        創建 canvas 佈局 + Zoom 按鈕
        不使用 ScrollArea，避免出現捲軸
        """
        layout = QtWidgets.QVBoxLayout()
        layout.setContentsMargins(0, 0, 0, 0)

        # Canvas widget
        canvas_widget = self.create_canvas_widget(canvas, min_width=min_width, min_height=min_height)

        # 直接把 canvas 放入 layout，不用 ScrollArea
        layout.addWidget(canvas_widget)

        # Zoom 按鈕
        zoom_button = QtWidgets.QPushButton("🔍 Zoom +")
        zoom_button.setMaximumWidth(120)
        zoom_button.setStyleSheet("font-size: 12px;")  # 這裡改字體大小
        zoom_button.clicked.connect(lambda: self.show_full_canvas(canvas))
        layout.addWidget(zoom_button, alignment=QtCore.Qt.AlignmentFlag.AlignCenter)


        return layout


    def create_canvas_widget(self, canvas, min_width=
    800, min_height=200):
        """
        將 FigureCanvas 包裝成 Qt Widget，可自動縮放
        """
        # 讓 canvas 可隨 layout 撐開
        canvas.setSizePolicy(
            QtWidgets.QSizePolicy.Policy.Expanding,
            QtWidgets.QSizePolicy.Policy.Expanding
        )
        canvas.updateGeometry()

        # container 放 canvas
        container = QtWidgets.QWidget(self)
        layout = QtWidgets.QVBoxLayout(container)
        layout.addWidget(canvas)
        layout.setContentsMargins(0, 0, 0, 0)

        # 設保底最小尺寸，避免太小
        container.setMinimumSize(min_width, min_height)
        return container

   
    def show_full_canvas(self, canvas):
        """
        在新視窗中顯示完整的互動圖表
        """
        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle("Interactive Chart")
        dialog.resize(1400, 600)

        layout = QtWidgets.QVBoxLayout(dialog)
        
        new_canvas = None
        # 檢查是否有儲存繪圖參數
        if hasattr(canvas, '_plot_args') and canvas._plot_args:
            args = canvas._plot_args
            kind = canvas._plot_kind
            
            # 💡 核心：呼叫原本的繪圖函式，傳入一樣的 data，產生全新的 Figure 物件
            if kind == 'spc':
                new_canvas, _ = plot_spc_chart_interactive(*args)
            elif kind == 'weekly':
                new_canvas = plot_weekly_spc_chart_interactive(*args)
            elif kind == 'spc_by_tool':
                new_canvas = plot_spc_by_tool_color(*args)
            elif kind == 'spc_by_tool_group':
                new_canvas = plot_spc_by_tool_group(*args)
                
        if new_canvas:
            layout.addWidget(new_canvas)
            # 💡 確保新產生的 canvas 也有設定放大後的尺寸策略
            new_canvas.setSizePolicy(
                QtWidgets.QSizePolicy.Policy.Expanding,
                QtWidgets.QSizePolicy.Policy.Expanding
            )
            new_canvas.setMinimumSize(1300, 500)
        
        close_button = QtWidgets.QPushButton("Close")
        close_button.clicked.connect(dialog.accept)  # 使用 accept 確保正確關閉
        layout.addWidget(close_button, alignment=QtCore.Qt.AlignmentFlag.AlignCenter)
        dialog.exec()

    def create_info_label(self, result):
        table_style = """
            <style>
                .info-container {
                    margin-left: 10px; /* 從 45px 調小，因為現在靠左了 */
                    margin-top: 5px;
                }
                table {
                    border-collapse: collapse;
                    width: 450px;
                }
                td, th {
                    padding: 2.5px;
                    text-align: left;
                    border: 1px solid #ddd;
                }
                th {
                    background-color: #344CB7;
                    color: white;
                    font-weight: bold;
                }
                tr:nth-child(even) {
                    background-color: #f4f4f4;
                }
                tr:hover {
                    background-color: #e0e0e0;
                }
                td {
                    color: #000957;
                }
                .title {
                    font-size: 16px;
                    font-weight: bold;
                    margin-bottom: 6px;
                    color: #344CB7;
                }
            </style>
        """

        info_text = f"""
            <html>
                {table_style}
                <div class="info-container">
                    <div class="title"> </div>
                    <table>
                        <thead>
                            <tr>
                                <th>Property</th>
                                <th>Value</th>
                            </tr>
                        </thead>
                        <tbody>
                            {''.join(self.create_table_row(key, result) for key in [
                                'data_cnt', 'ooc_cnt', 'oos_cnt', 'WE_Rule', 'OOB_Rule', 'Material_no',
                                'group_name', 'chart_name', 'Cpk', 'by_tool_median_shift_summary',
                                'record_high_low_summary'
                            ])}
                        </tbody>
                    </table>
                </div>
            </html>
        """

        label = QtWidgets.QLabel(info_text, self)
        label.setFont(get_app_font(10))
        label.setTextFormat(QtCore.Qt.TextFormat.RichText)
        label.setWordWrap(True)
        label.setAlignment(QtCore.Qt.AlignmentFlag.AlignTop)

        return label

    def _format_record_high_low_risk(self, risk_value):
            risk = str(risk_value or 'NONE').upper()
            if risk == 'MEDIUM':
                return '<span style="color:#f59e0b; font-weight:bold;">Medium Risk</span>'
            if risk == 'LOW':
                return '<span style="color:#10b981; font-weight:bold;">Low Risk</span>'
            return '<span style="color:#64748B;">None</span>'

    def _format_record_high_low_summary(self, result):
            risk_html = self._format_record_high_low_risk(result.get('record_high_low_risk', 'NONE'))
            high_count = result.get('record_high_count', 0)
            low_count = result.get('record_low_count', 0)
            total_count = result.get('record_high_low_count', 0)
            return f"{risk_html}<br>High={high_count}, Low={low_count}, Total={total_count}"

    def _format_by_tool_median_shift_summary(self, result):
            return str(result.get('by_tool_median_shift_display', 'N/A') or 'N/A')

    def create_table_row(self, key, result):
            value = result.get(key, 'N/A')
            display_name_map = {
                'data_cnt': 'Data Count',
                'ooc_cnt': 'OOC Count',
                'oos_cnt': 'OOS Count',
                'WE_Rule': 'WE Rule',
                'OOB_Rule': 'OOB Rule',
                'group_name': 'Group Name',
                'chart_name': 'Chart Name',
                'by_tool_median_shift_summary': 'By Tool P05/P50/P95 Shift',
                'record_high_low_summary': 'Record High/Low',
            }

            if key == 'group_name' and value == 'Default':
                value = ''

            display_key = display_name_map.get(key, key.replace('_', ' ').title())

            if key in ['WE_Rule', 'OOB_Rule']:
                 value = value.replace(', ', '<br>')
            elif key == 'by_tool_median_shift_summary':
                 value = self._format_by_tool_median_shift_summary(result)
            elif key == 'record_high_low_summary':
                 value = self._format_record_high_low_summary(result)
            elif key == 'record_high_low_risk':
                 value = self._format_record_high_low_risk(value)

            return f"<tr><td>{display_key}:</td><td>{value}</td></tr>"

    def create_view_button(self, image_path):
        button = QtWidgets.QPushButton("Zoom +", self)
        button.setFont(get_app_font(7))
        button.setFixedWidth(85)
        button.setStyleSheet("""
            QPushButton {
                padding: 4px 8px;
                background-color: #344CB7;
                color: white;
                border-radius: 6px;
            }
            QPushButton:hover {
                background-color: #577BC1;
            }
        """)
        button.clicked.connect(lambda checked, path=image_path: self.show_full_image(path))
        return button

    def show_full_image(self, image_path):
        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle("View Details")
        dialog.setGeometry(100, 100, 1400, 600)

        layout = QtWidgets.QVBoxLayout(dialog)

        if not os.path.exists(image_path):
             error_label = QtWidgets.QLabel("Image file not found.", dialog)
             error_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
             error_label.setStyleSheet("color: red;")
             layout.addWidget(error_label)
        else:
             scroll_area = QtWidgets.QScrollArea(dialog)
             scroll_area.setWidgetResizable(True)

             image_label = self.create_image_label(image_path, keep_original_size=True)

             scroll_area.setWidget(image_label)

             layout.addWidget(scroll_area)

        dialog.setLayout(layout)
        dialog.exec()

    def show_error(self, title, message, warning=False):
        if warning:
            QtWidgets.QMessageBox.warning(self, title, message)
        else:
            QtWidgets.QMessageBox.critical(self, title, message)
    
    def _create_data_check_page(self):
        """建立 Data Health Check 頁面"""
        from data_health_check import DataHealthCheckWidget
        widget = DataHealthCheckWidget(self)
        
        # 傳入目前的 Excel 和 raw data 路徑
        widget.update_paths(self.filepath, self.raw_data_directory)
        
        return widget

class SplitDataWidget(QtWidgets.QWidget):
    """
    A PyQt interface for selecting input/output paths and processing CSV files.
    This Widget will be added to the main window's QStackedWidget.
    Uses modern UI design.
    """
    
    COMMON_ENCODINGS = ["utf-8-sig", "utf-8", "big5", "cp950", "latin1", "cp1252"]

    def __init__(self, parent=None):
        super().__init__(parent)
        self.init_ui()
        self.apply_styles() # Apply style sheet
        TranslationManager().register_observer(self)
    
    def refresh_ui_texts(self):
        """刷新UI文字（當語言切換時）"""
        from translations import tr
        
        # 更新描述標籤
        self.description_label.setText(
            f"<h2 style='color:#34495E;'>{tr('split_data_title')}</h2>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_description')}</p>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_type2_desc')}</p>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_type3_desc')}</p>"
        )
        
        # 更新 GroupBox 標題
        self.input_group_box.setTitle(tr('select_input_files'))
        self.mode_group_box.setTitle(tr('select_processing_mode'))
        
        # 更新輸入框提示
        self.input_path_entry.setPlaceholderText(tr('select_csv_files'))
        
        # 更新按鈕
        self.input_button.setText(tr('browse'))
        self.mode_label.setText(tr('select_file_type'))
        
        # 更新下拉選單
        current_index = self.processing_mode_combo.currentIndex()
        self.processing_mode_combo.clear()
        self.processing_mode_combo.addItems([tr('type3_horizontal'), tr('type2_vertical')])
        self.processing_mode_combo.setCurrentIndex(current_index)
        
        # 更新範例按鈕
        self.download_example_button.setText(tr('type3_example'))
        self.download_type2_example_button.setText(tr('type2_example'))
        
        # 更新處理按鈕
        self.process_button.setText(tr('start_processing'))
        
        # 更新進度條
        self.progress_bar.setFormat(tr('processing_progress'))
        
        # 更新狀態標籤
        if self.status_label.text() in ("Ready.", "準備就緒。", "준비 완료."):
            self.status_label.setText(tr('ready'))

    def init_ui(self):
        """Initialize user interface elements."""
        from translations import tr
        
        # Main layout uses grid layout for more control
        main_layout = QtWidgets.QGridLayout(self)
        main_layout.setContentsMargins(30, 30, 30, 30) # Add margins
        main_layout.setSpacing(15) # Add spacing between components

        # --- Description text (Using concise title and guidance) ---
        self.description_label = QtWidgets.QLabel(
            f"<h2 style='color:#34495E;'>{tr('split_data_title')}</h2>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_description')}</p>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_type2_desc')}</p>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_type3_desc')}</p>"
        )
        self.description_label.setWordWrap(True)
        self.description_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeft | QtCore.Qt.AlignmentFlag.AlignTop)
        main_layout.addWidget(self.description_label, 0, 0, 1, 2) # Row 0, Col 0, Span 1 row, 2 columns

        # ...existing code...

        # --- Input file selection block ---
        # Use QFormLayout to organize labels and input/button pairs within QGroupBox
        self.input_group_box = QtWidgets.QGroupBox(tr('select_input_files'))
        input_layout = QtWidgets.QFormLayout(self.input_group_box)
        input_layout.setContentsMargins(15, 20, 15, 15) # 調整 GroupBox 內部邊距
        input_layout.setHorizontalSpacing(10)

        self.input_path_entry = QtWidgets.QLineEdit()
        self.input_path_entry.setPlaceholderText(tr('select_csv_files'))
        self.input_path_entry.setReadOnly(True) # Set as read-only, can only be selected through button
        
        self.input_button = QtWidgets.QPushButton(tr('browse'))
        # *** PyQt6 兼容性修正 START ***
        # input_button.setIcon(self.style().standardIcon(QtWidgets.QStyle.StandardPixmap.SP_DialogOpenButton))
        # *** PyQt6 兼容性修正 END ***
        self.input_button.clicked.connect(self.select_input_files)

        input_row_layout = QtWidgets.QHBoxLayout()
        input_row_layout.addWidget(self.input_path_entry)
        input_row_layout.addWidget(self.input_button)
        input_layout.addRow(input_row_layout)
        main_layout.addWidget(self.input_group_box, 1, 0, 1, 2) # Row 1, Col 0, Span 1 row, 2 columns

        # --- Processing mode selection block ---
        self.mode_group_box = QtWidgets.QGroupBox(tr('select_processing_mode'))
        mode_layout = QtWidgets.QHBoxLayout(self.mode_group_box)
        mode_layout.setContentsMargins(15, 20, 15, 15)

        self.mode_label = QtWidgets.QLabel(tr('select_file_type'))
        self.processing_mode_combo = QtWidgets.QComboBox()
        self.processing_mode_combo.addItems([tr('type3_horizontal'), tr('type2_vertical')])
        self.processing_mode_combo.setFixedWidth(250)  # 設定較窄寬度
        self.processing_mode_combo.currentIndexChanged.connect(self._update_processing_mode)
        self._current_processing_mode = "Type3_Horizontal" # 預設內部模式

        mode_layout.addWidget(self.mode_label)
        mode_layout.addWidget(self.processing_mode_combo)


        # --- Download example buttons (Vertical arrangement, pushed to the right) ---
        mode_layout.addStretch(1)
        example_buttons_layout = QtWidgets.QVBoxLayout()
        self.download_example_button = QtWidgets.QPushButton(tr('type3_example'))
        self.download_example_button.setFixedSize(150, 36)
        self.download_example_button.clicked.connect(self.download_type3_example)
        example_buttons_layout.addWidget(self.download_example_button)

        self.download_type2_example_button = QtWidgets.QPushButton(tr('type2_example'))
        self.download_type2_example_button.setFixedSize(150, 36)
        self.download_type2_example_button.clicked.connect(self.download_type2_example)
        example_buttons_layout.addWidget(self.download_type2_example_button)

        mode_layout.addLayout(example_buttons_layout)

        main_layout.addWidget(self.mode_group_box, 2, 0, 1, 2) # Row 2, Col 0, Span 1 row, 2 columns

        # --- Process button ---
        self.process_button = QtWidgets.QPushButton(tr('start_processing'))
        self.process_button.setFixedSize(200, 50) # 更大的按鈕
        self.process_button.clicked.connect(self.run_processing)
        self.process_button.setObjectName("processButton") # 設定物件名稱，用於QSS

        # 將按鈕放在佈局中央
        button_layout = QtWidgets.QHBoxLayout()
        button_layout.addStretch(1)
        button_layout.addWidget(self.process_button)
        button_layout.addStretch(1)
        main_layout.addLayout(button_layout, 3, 0, 1, 2) # Row 3, Col 0, Span 1 row, 2 columns

        # --- Progress bar and status message ---
        self.progress_bar = QtWidgets.QProgressBar()
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFormat(tr('processing_progress'))
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False) # Hidden by default

        self.status_label = QtWidgets.QLabel(tr('ready'))
        self.status_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.status_label.setStyleSheet("color: #607D8B; font-style: italic;")

        main_layout.addWidget(self.progress_bar, 4, 0, 1, 2) # Row 4
        main_layout.addWidget(self.status_label, 5, 0, 1, 2) # Row 5
        main_layout.setRowStretch(6, 1) # 將所有內容推到頂部

    def download_type2_example(self):
        import csv
        from PyQt6 import QtWidgets
        columns = ["GroupName", "ChartName", "point_time", "Batch_ID", "point_val", "Matching"]
        data = [
            ["Group1", "A", "2025/3/10 00:45", 123, 56.5, "Tool1"],
            ["Group1", "A", "2025/3/11 00:45", 123, 56.6, "Tool1"],
            ["Group1", "A", "2025/3/12 00:45", 123, 56.5, "Tool1"],
            ["Group1", "A", "2025/3/10 00:45", 124, 56.2, "Tool2"],
            ["Group1", "A", "2025/3/11 00:45", 124, 56.3, "Tool2"],
            ["Group1", "A", "2025/3/12 00:45", 124, 56.1, "Tool2"],
            ["Group1", "B", "2025/3/10 00:45", 123, 84,   "Tool1"],
            ["Group1", "B", "2025/3/11 00:45", 123, 84.2, "Tool1"],
            ["Group1", "B", "2025/3/12 00:45", 123, 83.8, "Tool1"],
            ["Group1", "B", "2025/3/10 00:45", 124, 83.5, "Tool2"],
            ["Group1", "B", "2025/3/11 00:45", 124, 83.7, "Tool2"],
            ["Group1", "B", "2025/3/12 00:45", 124, 83.9, "Tool2"],
        ]
        save_path, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Save type2 example file", "type2_example.csv", "CSV Files (*.csv)")
        if save_path:
            with open(save_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(columns)
                writer.writerows(data)
            QtWidgets.QMessageBox.information(self, "Complete", f"Saved to {save_path}")
    def download_type3_example(self):
        import csv
        # 範例資料：每列為一個 Chart，Matching 欄為固定資訊欄（表示工具組別）
        data = [
            ["2025/3/10 00:45", 123, "Tool1", "", 56.5,  84,   123.3, 140,   0.0065, 16820, 16811, -0.11, -0.07, -0.06, 9044],
            ["2025/3/11 00:45", 123, "Tool1", "", 56.6,  84.2, 124,   140,   0.0065, 16748, 16813, -0.11, -0.06, -0.03, 9065],
            ["2025/3/12 00:45", 123, "Tool1", "", 56.5,  83.8, 123,   139.7, 0.0065, 16822, 16822, -0.1,  -0.05, -0.13, 9030],
            ["2025/3/10 00:45", 124, "Tool2", "", 56.2,  83.5, 122.8, 139.5, 0.0064, 16800, 16805, -0.10, -0.06, -0.07, 9010],
            ["2025/3/11 00:45", 124, "Tool2", "", 56.3,  83.7, 123.1, 139.8, 0.0065, 16790, 16800, -0.09, -0.05, -0.05, 9020],
            ["2025/3/12 00:45", 124, "Tool2", "", 56.1,  83.9, 123.5, 140.1, 0.0066, 16810, 16815, -0.10, -0.06, -0.08, 9025],
        ]
        columns1 = ["point_time", "Batch_ID", "Matching", "GroupName", "Group1", "Group1", "Group1", "Group1", "Group1", "Group1", "Group1", "Group1", "Group1", "Group1", "Group1"]
        columns2 = ["",           "",          "",          "ChartName", "A",      "B",      "C",      "D",      "E",      "F",      "G",      "H",      "I",      "J",      "K"]

        save_path, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Save type3 example file", "type3_example.csv", "CSV Files (*.csv)")
        if save_path:
            with open(save_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=",")
                writer.writerow(columns1)
                writer.writerow(columns2)
                for row in data:
                    writer.writerow(row)
            QtWidgets.QMessageBox.information(self, "Complete", f"Saved to {save_path}")


    def apply_styles(self):
        """應用 QSS 樣式表。"""
        self.setStyleSheet("""
            QWidget {
                font-family: "Segoe UI", "Microsoft JhengHei", sans-serif;
                font-size: 14px;
                color: #333;
            }
            QLabel {
                color: #333;
            }
            QGroupBox {
                font-size: 15px;
                font-weight: bold;
                color: #2C3E50;
                margin-top: 10px;
                border: 1px solid #D1D1D1;
                border-radius: 8px;
                padding-top: 20px;
                padding-bottom: 10px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                padding: 0 5px;
                left: 10px;
                margin-left: 5px;
                color: #2C3E50;
            }
            QLineEdit {
                border: 1px solid #BDC3C7;
                border-radius: 5px;
                padding: 8px;
                background-color: #ECF0F1;
                selection-background-color: #3498DB;
            }
            QPushButton {
                background-color: #344CB7;
                color: white;
                border: none;
                border-radius: 8px;
                padding: 10px 20px;
                font-weight: bold;
                min-width: 80px;
            }
            QPushButton:hover {
                background-color: #2980B9;
            }
            QPushButton:pressed {
                background-color: #1F618D;
            }
            #processButton {
                background-color: #344CB7;
                font-size: 16px;
                padding: 12px 25px;
                border-radius: 8px;
            }
            #processButton:hover {
                background-color: #2980B9;
                color: #fff;
            }
            #processButton:pressed {
                background-color: #1F618D;
            }
            QComboBox {
                border: 1px solid #BDC3C7;
                border-radius: 5px;
                padding: 8px;
                background-color: #ECF0F1;
                selection-background-color: #3498DB;
            }


            QProgressBar {
                border: 1px solid #BDC3C7;
                border-radius: 5px;
                text-align: center;
                background-color: #ECF0F1;
            }
            QProgressBar::chunk {
                background-color: #344CB7;
                border-radius: 5px;
            }
        """)

    def _update_processing_mode(self, index):
        """根據下拉選單的索引更新內部處理模式（避免語言翻譯影響判斷）。"""
        if index == 0:
            self._current_processing_mode = "Type3_Horizontal"
        elif index == 1:
            self._current_processing_mode = "Type2_Vertical"

    def select_input_files(self):
        """開啟檔案對話框，選擇多個輸入 CSV 檔案。"""
        file_paths, _ = QtWidgets.QFileDialog.getOpenFileNames(
            self, "Select Input CSV Files (Multiple Selection)", "", "CSV Files (*.csv);;All Files (*.*)"
        )
        if file_paths:
            self.input_path_entry.setText(";".join(file_paths))
            self.status_label.setText(f"Selected {len(file_paths)} files.")

    def sanitize_filename(self, name):
        """輔助函數：清理字串，使其適用於檔案名稱。"""
        invalid_chars = '<>:"/\\|?*\''
        for char in invalid_chars:
            name = name.replace(char, '')
        return name.strip() 

    def _read_csv_with_encoding_fallback(self, filepath, header_val=None):
        """
        嘗試用多種編碼讀取 CSV 檔案，直到成功為止。
        """
        for enc in self.COMMON_ENCODINGS:
            try:
                df = pd.read_csv(filepath, header=header_val, encoding=enc)
                print(f"檔案 '{os.path.basename(filepath)}' 已成功使用 '{enc}' 編碼讀取。")
                return df
            except (UnicodeDecodeError, pd.errors.ParserError) as e:
                print(f"嘗試使用 '{enc}' 編碼讀取 '{os.path.basename(filepath)}' 失敗: {e}")
                continue
            except Exception as e:
                print(f"讀取檔案 '{os.path.basename(filepath)}' 時發生意外錯誤: {e}")
                raise 

        raise ValueError(f"無法使用任何嘗試的編碼讀取檔案 '{os.path.basename(filepath)}'。")

    def _process_type3_horizontal_csv(self, input_path, final_output_folder):
        """處理 Type3 (水平展開) 的 CSV 檔案。"""
        try:
            self.status_label.setText(f"Processing: Type3 file {os.path.basename(input_path)}...")
            print(f"\n--- Processing Type3 (Horizontal Layout) file: {os.path.basename(input_path)} ---")
            df = self._read_csv_with_encoding_fallback(input_path, header_val=None)

            new_columns = []
            for col1, col2 in zip(df.iloc[0], df.iloc[1]):
                if pd.isna(col2):
                    new_columns.append(str(col1))
                elif pd.isna(col1):
                    new_columns.append(str(col2))
                else:
                    new_columns.append(f"{col1}_{col2}")

            df = df.iloc[2:].copy()
            df.columns = new_columns

            chartname_col_name = None
            for col in df.columns:
                if 'GroupName' in col and 'ChartName' in col:
                    chartname_col_name = col
                    break
            
            if chartname_col_name is None:
                QtWidgets.QMessageBox.critical(self, "Error", f"File {os.path.basename(input_path)}: Cannot find 'GroupName' and 'ChartName' combined field. This file will be skipped.")
                return False 
            
            chartname_idx = df.columns.get_loc(chartname_col_name)

            universal_info_columns = df.columns[:chartname_idx + 1].tolist()
            chart_columns = df.columns[(chartname_idx + 1):]

            for chart_col in chart_columns:
                temp_df = df[universal_info_columns].copy()
                temp_df['point_val'] = df[chart_col]
                
                if '_' in chart_col:
                    groupname, chartname = chart_col.split('_', 1)
                else:
                    groupname = ''
                    chartname = chart_col

                temp_df['GroupName'] = groupname
                temp_df['ChartName'] = chartname

                if 'point_time' in temp_df.columns:
                    try:
                        temp_df['point_time'] = pd.to_datetime(temp_df['point_time'], errors='coerce') 
                        temp_df['point_time'] = temp_df['point_time'].dt.strftime('%Y/%#m/%#d %H:%M') 
                    except Exception as time_e:
                        print(f"Warning: Error occurred while processing 'point_time' field in file {os.path.basename(input_path)}: {time_e}")
                        print("This field will be output in original format or contain NaT values.")
                        
                final_columns_order = ['GroupName', 'ChartName', 'point_time', 'point_val']
                for col in universal_info_columns:
                    if col not in final_columns_order and col != chartname_col_name:
                        final_columns_order.append(col)
                
                existing_final_columns_order = [col for col in final_columns_order if col in temp_df.columns]
                temp_df = temp_df[existing_final_columns_order]

                safe_groupname = self.sanitize_filename(groupname)
                safe_chartname = self.sanitize_filename(chartname)
                
                output_file = os.path.join(final_output_folder, f"{safe_groupname}_{safe_chartname}.csv")
                
                if not temp_df.empty: 
                    temp_df.to_csv(output_file, index=False, encoding='utf-8-sig')
                    print(f"已輸出：{os.path.basename(output_file)}")
            return True 

        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Error", f"Error occurred while processing file {os.path.basename(input_path)}: {e}")
            return False 

    def _process_type2_vertical_csv(self, input_path, final_output_folder):
        """處理 Type2 (垂直堆疊 / long format) 的 CSV 檔案。"""
        try:
            self.status_label.setText(f"Processing: Type2 file {os.path.basename(input_path)}...")
            print(f"\n--- Processing Type2 (Vertical Layout) file: {os.path.basename(input_path)} ---")
            df = self._read_csv_with_encoding_fallback(input_path, header_val='infer') 
            
            required_cols = ['GroupName', 'ChartName', 'point_time', 'point_val']
            if not all(col in df.columns for col in required_cols):
                missing_cols = [col for col in required_cols if col not in df.columns]
                QtWidgets.QMessageBox.critical(self, "Error", 
                                     f"Type2 (Vertical Layout) file {os.path.basename(input_path)} is missing required fields: {', '.join(missing_cols)}.\n"
                                     "Please ensure the file contains 'GroupName', 'ChartName', 'point_time', 'point_val' fields.")
                return False

            if 'point_time' in df.columns:
                try:
                    df['point_time'] = pd.to_datetime(df['point_time'], errors='coerce') 
                    df['point_time'] = df['point_time'].dt.strftime('%Y/%#m/%#d %H:%M')
                except Exception as time_e:
                    print(f"Warning: Error occurred while processing 'point_time' field in file {os.path.basename(input_path)}: {time_e}")
                    print("This field will be output in original format or contain NaT values.")

            unique_combinations = df[['GroupName', 'ChartName']].drop_duplicates()

            processed_any_sub_file = False
            for i, (index, row) in enumerate(unique_combinations.iterrows()):
                groupname = row['GroupName']
                chartname = row['ChartName']

                temp_df = df[(df['GroupName'] == groupname) & (df['ChartName'] == chartname)].copy()

                other_cols = [col for col in temp_df.columns if col not in ['GroupName', 'ChartName', 'point_time', 'point_val']]
                final_cols_order = ['GroupName', 'ChartName', 'point_time', 'point_val'] + other_cols
                
                existing_final_cols = [col for col in final_cols_order if col in temp_df.columns]
                temp_df = temp_df[existing_final_cols]

                safe_groupname = self.sanitize_filename(str(groupname)) 
                safe_chartname = self.sanitize_filename(str(chartname)) 

                output_file = os.path.join(final_output_folder, f"{safe_groupname}_{safe_chartname}.csv")
                
                if not temp_df.empty: 
                    temp_df.to_csv(output_file, index=False, encoding='utf-8-sig')
                    print(f"已輸出：{os.path.basename(output_file)}")
                    processed_any_sub_file = True
                
                # Update progress bar (for multiple sub-files within a single Type2 file)
                progress = int((i + 1) / len(unique_combinations) * 100)
                self.progress_bar.setValue(progress)
                self.status_label.setText(f"Processing: {os.path.basename(input_path)} - {i+1}/{len(unique_combinations)} sub-charts")
                QtWidgets.QApplication.processEvents() # Force UI update

            if not processed_any_sub_file:
                QtWidgets.QMessageBox.warning(self, "Warning", f"File {os.path.basename(input_path)} did not generate any split files. Please check its content.")
                return False

            return True 

        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Error", f"Error occurred while processing file {os.path.basename(input_path)}: {e}")
            return False 

    def run_processing(self):
        """
        執行 CSV 處理邏輯，處理多個 CSV 檔案。
        """
        input_paths_str = self.input_path_entry.text()
        input_paths = [path.strip() for path in input_paths_str.split(';') if path.strip()]
        
        # 從內部模式變數獲取，而不是直接從下拉選單獲取顯示文本
        processing_mode = self._current_processing_mode 

        if not input_paths:
            QtWidgets.QMessageBox.warning(self, "Warning", "Please select at least one input file!")
            return

        final_output_folder = resource_path('input/raw_charts')
        
        try:
            os.makedirs(final_output_folder, exist_ok=True)
            self.status_label.setText(f"Created output folder: {os.path.basename(final_output_folder)}")
            print(f"Created output folder: {final_output_folder}")
        except OSError as e:
            QtWidgets.QMessageBox.critical(self, "Error", f"Unable to create 'raw_charts' folder: {final_output_folder}\nError message: {e}")
            return
        
        # Show progress bar
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.status_label.setText("Starting file processing...")
        QtWidgets.QApplication.processEvents() # Force UI update

        processed_count = 0
        failed_files = []

        total_files = len(input_paths)
        for i, input_path in enumerate(input_paths):
            success = False
            self.status_label.setText(f"Processing file {i+1}/{total_files}: {os.path.basename(input_path)}")
            # Update overall progress bar (evenly distribute progress for each file)
            overall_progress = int((i / total_files) * 100) 
            self.progress_bar.setValue(overall_progress)
            QtWidgets.QApplication.processEvents() # Force UI update

            try: 
                if processing_mode == "Type3_Horizontal":
                    success = self._process_type3_horizontal_csv(input_path, final_output_folder)
                elif processing_mode == "Type2_Vertical":
                    # Type2 內部會自己更新進度條，這裡只需確保它的起始值正確
                    success = self._process_type2_vertical_csv(input_path, final_output_folder)
            except ValueError as ve: 
                QtWidgets.QMessageBox.critical(self, "Error", f"Failed to read file {os.path.basename(input_path)}: {ve}\nPlease ensure the file is in valid CSV format.")
                failed_files.append(os.path.basename(input_path))
                continue
            except Exception as e: 
                QtWidgets.QMessageBox.critical(self, "Error", f"Unexpected error occurred while processing file {os.path.basename(input_path)}: {e}")
                failed_files.append(os.path.basename(input_path))
                continue
            
            if success:
                processed_count += 1
            else:
                failed_files.append(os.path.basename(input_path))
        
        # Processing complete, set progress bar to 100%
        self.progress_bar.setValue(100)
        self.progress_bar.setVisible(False) # Hide progress bar after completion

        if processed_count > 0:
            if not failed_files:
                QtWidgets.QMessageBox.information(self, "Complete", f"Successfully processed all {processed_count} files!")
                self.status_label.setText("All files processing completed.")
            else:
                QtWidgets.QMessageBox.warning(self, "Partially Complete", f"Processed {processed_count} files. The following files failed to process:\n{', '.join(failed_files)}")
                self.status_label.setText("Some files failed to process, please check the message.")
        else:
            QtWidgets.QMessageBox.critical(self, "Error", "No files were successfully processed.")
            self.status_label.setText("Processing failed: No files were successfully processed.")

class SplitDataPreviewWidget(SplitDataWidget):
    COMMON_ENCODINGS = ["utf-8-sig", "utf-8", "big5", "cp950", "latin1", "cp1252"]
    PREVIEW_ROW_LIMIT = 100

    @dataclass
    class ValidationIssue:
        severity: str
        row_number: Optional[int]
        column_name: str
        message: str
        suggestion: str
        preview_row: Optional[int] = None
        preview_col: Optional[int] = None

    @dataclass
    class SplitPlanSummary:
        output_file_count: int = 0
        chart_column_count: int = 0

    @dataclass
    class PreviewResult:
        file_path: str
        encoding: str
        mode: str
        raw_preview_df: pd.DataFrame
        normalized_preview_df: pd.DataFrame
        export_frames: list
        issues: list
        summary: "SplitDataPreviewWidget.SplitPlanSummary"
        data_row_count: int
        column_count: int
        blocking_error_count: int
        warning_count: int
        row_issue_positions: set
        cell_issue_positions: set
        header_issue_positions: set

        @property
        def is_ready(self):
            return self.blocking_error_count == 0

    def __init__(self, parent=None):
        QtWidgets.QWidget.__init__(self, parent)
        self.preview_results = []
        self.preview_results_by_path = {}
        self._current_processing_mode = "Type3_Horizontal"
        self._validated_mode = None
        self.init_ui()
        self.apply_styles()
        TranslationManager().register_observer(self)

    def init_ui(self):
        main_layout = QtWidgets.QGridLayout(self)
        main_layout.setContentsMargins(30, 30, 30, 30)
        main_layout.setSpacing(15)

        self.description_label = QtWidgets.QLabel(
            f"<h2 style='color:#34495E;'>{tr('split_data_title')}</h2>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_description')}</p>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_type2_desc')}</p>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_type3_desc')}</p>"
        )
        self.description_label.setWordWrap(True)
        self.description_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeft | QtCore.Qt.AlignmentFlag.AlignTop)
        main_layout.addWidget(self.description_label, 0, 0, 1, 2)

        self.input_group_box = QtWidgets.QGroupBox(tr('select_input_files'))
        input_layout = QtWidgets.QFormLayout(self.input_group_box)
        input_layout.setContentsMargins(15, 20, 15, 15)
        input_layout.setHorizontalSpacing(10)
        self.input_path_entry = QtWidgets.QLineEdit()
        self.input_path_entry.setPlaceholderText(tr('select_csv_files'))
        self.input_path_entry.setReadOnly(True)
        self.input_button = QtWidgets.QPushButton(tr('browse'))
        self.input_button.clicked.connect(self.select_input_files)
        input_row_layout = QtWidgets.QHBoxLayout()
        input_row_layout.addWidget(self.input_path_entry)
        input_row_layout.addWidget(self.input_button)
        input_layout.addRow(input_row_layout)
        main_layout.addWidget(self.input_group_box, 1, 0, 1, 2)

        self.mode_group_box = QtWidgets.QGroupBox(tr('select_processing_mode'))
        mode_layout = QtWidgets.QHBoxLayout(self.mode_group_box)
        mode_layout.setContentsMargins(15, 20, 15, 15)
        self.mode_label = QtWidgets.QLabel(tr('select_file_type'))
        self.processing_mode_combo = QtWidgets.QComboBox()
        self.processing_mode_combo.addItems([tr('type3_horizontal'), tr('type2_vertical')])
        self.processing_mode_combo.setFixedWidth(250)
        self.processing_mode_combo.currentIndexChanged.connect(self._update_processing_mode)
        mode_layout.addWidget(self.mode_label)
        mode_layout.addWidget(self.processing_mode_combo)
        mode_layout.addStretch(1)
        example_buttons_layout = QtWidgets.QVBoxLayout()
        self.download_example_button = QtWidgets.QPushButton(tr('type3_example'))
        self.download_example_button.setFixedSize(150, 36)
        self.download_example_button.clicked.connect(self.download_type3_example)
        example_buttons_layout.addWidget(self.download_example_button)
        self.download_type2_example_button = QtWidgets.QPushButton(tr('type2_example'))
        self.download_type2_example_button.setFixedSize(150, 36)
        self.download_type2_example_button.clicked.connect(self.download_type2_example)
        example_buttons_layout.addWidget(self.download_type2_example_button)
        mode_layout.addLayout(example_buttons_layout)
        main_layout.addWidget(self.mode_group_box, 2, 0, 1, 2)

        button_layout = QtWidgets.QHBoxLayout()
        button_layout.addStretch(1)
        button_layout.addStretch(1)
        main_layout.addLayout(button_layout, 3, 0, 1, 2)

        self.preview_group_box = QtWidgets.QGroupBox(tr("preview_validate_title", "3. Data Preview"))
        preview_layout = QtWidgets.QVBoxLayout(self.preview_group_box)
        preview_layout.setContentsMargins(15, 20, 15, 15)
        preview_layout.setSpacing(12)
        preview_top_layout = QtWidgets.QHBoxLayout()
        self.preview_file_combo = QtWidgets.QComboBox()
        self.preview_file_combo.setMinimumWidth(280)
        self.preview_file_combo.currentIndexChanged.connect(self._on_preview_file_changed)
        preview_top_layout.addWidget(self.preview_file_combo)
        preview_top_layout.addStretch(1)
        self.preview_result_label = QtWidgets.QLabel(tr("preview_data", "Preview Data"))
        preview_top_layout.addWidget(self.preview_result_label)
        preview_layout.addLayout(preview_top_layout)

        self.file_summary_card = QtWidgets.QFrame()
        self.file_summary_card.setObjectName("summaryCard")
        summary_layout = QtWidgets.QGridLayout(self.file_summary_card)
        summary_layout.setContentsMargins(15, 12, 15, 12)
        summary_layout.setHorizontalSpacing(18)
        summary_layout.setVerticalSpacing(8)
        self.file_summary_title = QtWidgets.QLabel(tr("file_summary", "File Summary"))
        self.file_summary_title.setObjectName("summaryTitle")
        summary_layout.addWidget(self.file_summary_title, 0, 0, 1, 4)
        self.summary_labels = {}
        self.summary_key_labels = {}
        summary_fields = [
            ("file", tr("file_name", "File")),
            ("encoding", tr("detected_encoding", "Encoding")),
            ("mode", tr("mode", "Mode")),
            ("rows", tr("data_rows", "Rows")),
            ("columns", tr("columns_count", "Columns")),
            ("outputs", tr("split_outputs", "Split Outputs")),
            ("charts", tr("chart_columns", "Chart Columns")),
            ("ready", tr("ready_to_process", "Ready to Process")),
        ]
        for idx, (key, label_text) in enumerate(summary_fields):
            row = 1 + idx // 4
            col = idx % 4
            item_frame = QtWidgets.QFrame()
            item_frame.setObjectName("summaryItem")
            item_layout = QtWidgets.QVBoxLayout(item_frame)
            item_layout.setContentsMargins(12, 10, 12, 10)
            item_layout.setSpacing(4)

            label = QtWidgets.QLabel(label_text)
            label.setObjectName("summaryKey")
            value = QtWidgets.QLabel("-")
            value.setObjectName("summaryValue")
            value.setWordWrap(True)
            if key == "ready":
                value.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
                value.setWordWrap(False)
                value.setSizePolicy(QtWidgets.QSizePolicy.Policy.Maximum, QtWidgets.QSizePolicy.Policy.Fixed)
            item_layout.addWidget(label)
            if key == "ready":
                item_layout.addWidget(value, 0, QtCore.Qt.AlignmentFlag.AlignLeft)
            else:
                item_layout.addWidget(value)
            summary_layout.addWidget(item_frame, row, col)
            self.summary_labels[key] = value
            self.summary_key_labels[key] = label
        preview_layout.addWidget(self.file_summary_card)

        self.preview_table = QtWidgets.QTableWidget()
        self.preview_table.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        self.preview_table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectionBehavior.SelectItems)
        self.preview_table.setAlternatingRowColors(True)
        self.preview_table.verticalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
        self.preview_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
        self.preview_table.horizontalHeader().setStretchLastSection(True)
        preview_layout.addWidget(self.preview_table)

        self.validation_group_box = QtWidgets.QGroupBox(tr("validation_summary", "Validation Summary"))
        validation_layout = QtWidgets.QVBoxLayout(self.validation_group_box)
        validation_layout.setContentsMargins(15, 20, 15, 15)
        validation_layout.setSpacing(12)
        stats_layout = QtWidgets.QHBoxLayout()
        self.validation_stats = {}
        self.validation_stat_titles = {}
        for key, title, color in [
            ("files", tr("preview_files", "Files"), "#344CB7"),
            ("blocking", tr("blocking_errors", "Blocking Errors"), "#DC2626"),
            ("warnings", tr("warnings", "Warnings"), "#D97706"),
            ("ready", tr("ready_to_process", "Ready to Process"), "#059669"),
        ]:
            card = QtWidgets.QFrame()
            card.setObjectName("validationCard")
            card_layout = QtWidgets.QVBoxLayout(card)
            card_layout.setContentsMargins(15, 12, 15, 12)
            title_label = QtWidgets.QLabel(title)
            title_label.setObjectName("summaryTitle")
            value_label = QtWidgets.QLabel("0")
            value_label.setStyleSheet(f"font-size: 22px; font-weight: 700; color: {color};")
            card_layout.addWidget(title_label)
            card_layout.addWidget(value_label)
            stats_layout.addWidget(card)
            self.validation_stats[key] = value_label
            self.validation_stat_titles[key] = title_label
        validation_layout.addLayout(stats_layout)
        self.validation_status_label = QtWidgets.QLabel(tr("rows_with_issues", "Rows with Issues"))
        self.validation_status_label.setWordWrap(True)
        validation_layout.addWidget(self.validation_status_label)
        self.validation_table = QtWidgets.QTableWidget()
        self.validation_table.setColumnCount(4)
        self.validation_table.setHorizontalHeaderLabels([
            tr("row_label", "Row"),
            tr("column_label", "Column"),
            tr("issue_description", "Issue"),
            tr("suggested_action", "Suggested Action"),
        ])
        self.validation_table.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        self.validation_table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectionBehavior.SelectRows)
        self.validation_table.setAlternatingRowColors(True)
        self.validation_table.verticalHeader().setVisible(False)
        self.validation_table.horizontalHeader().setSectionResizeMode(0, QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
        self.validation_table.horizontalHeader().setSectionResizeMode(1, QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
        self.validation_table.horizontalHeader().setSectionResizeMode(2, QtWidgets.QHeaderView.ResizeMode.Stretch)
        self.validation_table.horizontalHeader().setSectionResizeMode(3, QtWidgets.QHeaderView.ResizeMode.Stretch)
        self.validation_table.cellDoubleClicked.connect(self._jump_to_validation_issue)
        self.validation_table.setToolTip(
            tr("validation_jump_hint", "雙擊問題列可定位到預覽資料中的問題位置")
        )
        validation_layout.addWidget(self.validation_table)
        self.preview_tabs = QtWidgets.QTabWidget()
        self.preview_group_box.setTitle("")
        self.validation_group_box.setTitle("")
        self.preview_tabs.addTab(self.preview_group_box, tr("preview_data", "資料預覽"))
        self.preview_tabs.addTab(self.validation_group_box, tr("validation_summary", "驗證摘要"))
        self.preview_tabs.setMinimumHeight(430)
        main_layout.addWidget(self.preview_tabs, 4, 0, 1, 2)

        bottom_action_layout = QtWidgets.QHBoxLayout()
        bottom_action_layout.addStretch(1)
        self.process_button = QtWidgets.QPushButton(tr('start_processing'))
        self.process_button.setFixedSize(220, 52)
        self.process_button.clicked.connect(self.run_processing)
        self.process_button.setObjectName("processButton")
        self.process_button.setEnabled(False)
        bottom_action_layout.addWidget(self.process_button)
        self.open_output_button = QtWidgets.QPushButton(tr("open_output_folder", "開啟輸出資料夾"))
        self.open_output_button.setFixedHeight(52)
        self.open_output_button.setEnabled(os.path.isdir(self._get_split_output_folder()))
        self.open_output_button.clicked.connect(self._open_split_output_folder)
        bottom_action_layout.addWidget(self.open_output_button)
        bottom_action_layout.addStretch(1)
        main_layout.addLayout(bottom_action_layout, 5, 0, 1, 2)

        self.progress_bar = QtWidgets.QProgressBar()
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFormat(tr('processing_progress'))
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False)
        self.status_label = QtWidgets.QLabel(tr('ready'))
        self.status_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.status_label.setStyleSheet("color: #607D8B; font-style: italic;")
        main_layout.addWidget(self.progress_bar, 6, 0, 1, 2)
        main_layout.addWidget(self.status_label, 7, 0, 1, 2)
        main_layout.setRowStretch(8, 1)
        self._refresh_validation_summary()

    def refresh_ui_texts(self):
        self.description_label.setText(
            f"<h2 style='color:#34495E;'>{tr('split_data_title')}</h2>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_description')}</p>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_type2_desc')}</p>"
            f"<p style='color:#5D6D7E;'>{tr('split_data_type3_desc')}</p>"
        )
        self.input_group_box.setTitle(tr('select_input_files'))
        self.mode_group_box.setTitle(tr('select_processing_mode'))
        self.preview_group_box.setTitle("")
        self.validation_group_box.setTitle("")
        self.preview_tabs.setTabText(0, tr("preview_data", "資料預覽"))
        self.preview_tabs.setTabText(1, tr("validation_summary", "驗證摘要"))
        self.input_path_entry.setPlaceholderText(tr('select_csv_files'))
        self.input_button.setText(tr('browse'))
        self.mode_label.setText(tr('select_file_type'))
        current_mode_index = self.processing_mode_combo.currentIndex()
        self.processing_mode_combo.blockSignals(True)
        self.processing_mode_combo.clear()
        self.processing_mode_combo.addItems([tr('type3_horizontal'), tr('type2_vertical')])
        self.processing_mode_combo.setCurrentIndex(max(current_mode_index, 0))
        self.processing_mode_combo.blockSignals(False)
        self.download_example_button.setText(tr('type3_example'))
        self.download_type2_example_button.setText(tr('type2_example'))
        self.process_button.setText(tr('start_processing'))
        self.preview_result_label.setText(tr("preview_data", "Preview Data"))
        self.file_summary_title.setText(tr("file_summary", "File Summary"))
        summary_field_texts = {
            "file": tr("file_name", "File"),
            "encoding": tr("detected_encoding", "Encoding"),
            "mode": tr("mode", "Mode"),
            "rows": tr("data_rows", "Rows"),
            "columns": tr("columns_count", "Columns"),
            "outputs": tr("split_outputs", "Split Outputs"),
            "charts": tr("chart_columns", "Chart Columns"),
            "ready": tr("ready_to_process", "Ready to Process"),
        }
        for key, text in summary_field_texts.items():
            if key in self.summary_key_labels:
                self.summary_key_labels[key].setText(text)
        validation_stat_texts = {
            "files": tr("preview_files", "Files"),
            "blocking": tr("blocking_errors", "Blocking Errors"),
            "warnings": tr("warnings", "Warnings"),
            "ready": tr("ready_to_process", "Ready to Process"),
        }
        for key, text in validation_stat_texts.items():
            if key in self.validation_stat_titles:
                self.validation_stat_titles[key].setText(text)
        self.validation_table.setHorizontalHeaderLabels([
            tr("row_label", "Row"),
            tr("column_label", "Column"),
            tr("issue_description", "Issue"),
            tr("suggested_action", "Suggested Action"),
        ])
        self.progress_bar.setFormat(tr('processing_progress'))
        self._refresh_validation_summary()
        current_index = self.preview_file_combo.currentIndex()
        if 0 <= current_index < len(self.preview_results):
            self._display_preview_result(self.preview_results[current_index])

    def apply_styles(self):
        self.setStyleSheet("""
            QWidget {
                font-family: "Segoe UI", "Microsoft JhengHei", sans-serif;
                font-size: 14px;
                color: #333;
            }
            QLabel {
                color: #333;
                background-color: transparent;
            }
            QGroupBox {
                font-size: 15px;
                font-weight: bold;
                color: #2C3E50;
                margin-top: 10px;
                border: 1px solid #D1D1D1;
                border-radius: 8px;
                padding-top: 20px;
                padding-bottom: 10px;
                background-color: #F8FAFC;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                padding: 0 5px;
                left: 10px;
                margin-left: 5px;
                color: #2C3E50;
            }
            QLineEdit, QComboBox {
                border: 1px solid #BDC3C7;
                border-radius: 5px;
                padding: 8px;
                background-color: #ECF0F1;
                selection-background-color: #3498DB;
            }
            QPushButton {
                background-color: #344CB7;
                color: white;
                border: none;
                border-radius: 8px;
                padding: 10px 20px;
                font-weight: bold;
                min-width: 80px;
            }
            QPushButton:hover {
                background-color: #2980B9;
            }
            QPushButton:pressed {
                background-color: #1F618D;
            }
            #previewButton {
                background-color: #0F766E;
            }
            #previewButton:hover {
                background-color: #0D9488;
            }
            #previewButton:pressed {
                background-color: #115E59;
            }
            #summaryCard, #validationCard {
                background-color: #FFFFFF;
                border: 1px solid #DCE6F2;
                border-radius: 10px;
            }
            #summaryItem {
                background-color: #F8FAFC;
                border: 1px solid #E2E8F0;
                border-radius: 8px;
            }
            #summaryCard QLabel, #validationCard QLabel {
                background-color: transparent;
            }
            #summaryTitle {
                color: #34495E;
                font-weight: bold;
            }
            #summaryKey {
                color: #64748B;
                font-size: 12px;
                font-weight: 600;
            }
            #summaryValue {
                color: #1E293B;
                font-size: 18px;
                font-weight: 700;
            }
            #summaryValueOk {
                color: #047857;
                background-color: #DCFCE7;
                border: none;
                border-radius: 999px;
                padding: 4px 12px;
                font-size: 13px;
                font-weight: 700;
            }
            #summaryValueBlocked {
                color: #B91C1C;
                background-color: #FEE2E2;
                border: none;
                border-radius: 999px;
                padding: 4px 12px;
                font-size: 13px;
                font-weight: 700;
            }
            QProgressBar {
                border: 1px solid #BDC3C7;
                border-radius: 5px;
                text-align: center;
                background-color: #ECF0F1;
            }
            QProgressBar::chunk {
                background-color: #344CB7;
                border-radius: 5px;
            }
            QTableWidget {
                background-color: #FFFFFF;
                border: 1px solid #DCE6F2;
                border-radius: 8px;
                gridline-color: #E5E7EB;
            }
            QHeaderView::section {
                background-color: #F8FAFC;
                border: none;
                border-bottom: 1px solid #DCE6F2;
                padding: 8px;
                font-weight: bold;
            }
        """)

    def _update_processing_mode(self, index):
        self._current_processing_mode = "Type3_Horizontal" if index == 0 else "Type2_Vertical"
        self._reset_preview_state()
        if self.input_path_entry.text().strip():
            self.preview_and_validate_files()
        else:
            self.status_label.setText(tr('ready'))

    def select_input_files(self):
        file_paths, _ = QtWidgets.QFileDialog.getOpenFileNames(
            self, tr("select_input_csv_files", "Select Input CSV Files"), "", "CSV Files (*.csv);;All Files (*.*)"
        )
        if file_paths:
            self.input_path_entry.setText(";".join(file_paths))
            self._reset_preview_state()
            self.status_label.setText(tr("auto_previewing", "Auto previewing imported data..."))
            self.preview_and_validate_files()

    def _reset_preview_state(self):
        self.preview_results = []
        self.preview_results_by_path = {}
        self._validated_mode = None
        self.preview_file_combo.blockSignals(True)
        self.preview_file_combo.clear()
        self.preview_file_combo.blockSignals(False)
        self.preview_table.clear()
        self.preview_table.setRowCount(0)
        self.preview_table.setColumnCount(0)
        self.validation_table.setRowCount(0)
        for label in self.summary_labels.values():
            label.setText("-")
        self._refresh_validation_summary()
        self._refresh_action_state()
        self.preview_tabs.setCurrentIndex(
            1 if any(not result.is_ready or result.warning_count for result in self.preview_results) else 0
        )

    def _refresh_action_state(self):
        ready = bool(self.preview_results) and self._validated_mode == self._current_processing_mode and all(result.is_ready for result in self.preview_results)
        self.process_button.setEnabled(ready)

    def _refresh_validation_summary(self):
        total_files = len(self.preview_results)
        total_blocking = sum(result.blocking_error_count for result in self.preview_results)
        total_warnings = sum(result.warning_count for result in self.preview_results)
        ready_files = sum(1 for result in self.preview_results if result.is_ready)
        if hasattr(self, "validation_stats"):
            self.validation_stats["files"].setText(str(total_files))
            self.validation_stats["blocking"].setText(str(total_blocking))
            self.validation_stats["warnings"].setText(str(total_warnings))
            self.validation_stats["ready"].setText(f"{ready_files}/{total_files}" if total_files else "0")
        if hasattr(self, "validation_status_label"):
            if not self.preview_results:
                self.validation_status_label.setText(tr("rows_with_issues", "Rows with Issues"))
            elif total_blocking > 0:
                self.validation_status_label.setText(tr("cannot_process_until_fixed", "Cannot process until errors are fixed."))
            else:
                self.validation_status_label.setText(tr("ready_to_process", "Ready to Process"))

    def _read_csv_with_encoding_fallback(self, filepath, header_val=None):
        for enc in self.COMMON_ENCODINGS:
            try:
                return pd.read_csv(filepath, header=header_val, encoding=enc), enc
            except (UnicodeDecodeError, pd.errors.ParserError):
                continue
        raise ValueError(f"Unable to decode file '{os.path.basename(filepath)}' using supported encodings.")

    def _build_issue(self, severity, row_number, column_name, message, suggestion, preview_row=None, preview_col=None):
        return self.ValidationIssue(severity, row_number, column_name, message, suggestion, preview_row, preview_col)

    def _format_datetime_series(self, series):
        parsed = pd.to_datetime(series, errors='coerce')
        formatted = pd.Series("", index=series.index, dtype=object)
        valid_mask = parsed.notna()
        if valid_mask.any():
            formatted.loc[valid_mask] = parsed.loc[valid_mask].dt.strftime('%Y/%m/%d %H:%M')
        return parsed, formatted

    def _build_type2_preview(self, input_path):
        df, encoding = self._read_csv_with_encoding_fallback(input_path, header_val='infer')
        raw_preview_df = df.head(self.PREVIEW_ROW_LIMIT).copy()
        normalized_df = df.copy()
        issues = []
        export_frames = []
        row_positions = set()
        cell_positions = set()
        header_positions = set()
        required_cols = ['GroupName', 'ChartName', 'point_time', 'point_val']
        missing_cols = [col for col in required_cols if col not in normalized_df.columns]
        for missing in missing_cols:
            issues.append(self._build_issue("error", 1, missing, f"Missing required column: {missing}", "Add the missing column before processing."))
        if not missing_cols:
            invalid_group = normalized_df['GroupName'].isna() | normalized_df['GroupName'].astype(str).str.strip().eq("") | normalized_df['GroupName'].astype(str).str.strip().str.lower().eq("nan")
            invalid_chart = normalized_df['ChartName'].isna() | normalized_df['ChartName'].astype(str).str.strip().eq("") | normalized_df['ChartName'].astype(str).str.strip().str.lower().eq("nan")
            for idx in normalized_df.index[invalid_group]:
                col_idx = normalized_df.columns.get_loc('GroupName')
                issues.append(self._build_issue("error", int(idx) + 2, "GroupName", "GroupName cannot be empty.", "Fill in GroupName for this row.", int(idx), col_idx))
                row_positions.add(int(idx))
                cell_positions.add((int(idx), col_idx))
            for idx in normalized_df.index[invalid_chart]:
                col_idx = normalized_df.columns.get_loc('ChartName')
                issues.append(self._build_issue("error", int(idx) + 2, "ChartName", "ChartName cannot be empty.", "Fill in ChartName for this row.", int(idx), col_idx))
                row_positions.add(int(idx))
                cell_positions.add((int(idx), col_idx))
            parsed_time, formatted_time = self._format_datetime_series(normalized_df['point_time'])
            invalid_time = normalized_df['point_time'].notna() & parsed_time.isna()
            for idx in normalized_df.index[invalid_time]:
                col_idx = normalized_df.columns.get_loc('point_time')
                issues.append(self._build_issue("error", int(idx) + 2, "point_time", "point_time cannot be parsed.", "Use a valid datetime like 2025/03/10 00:45.", int(idx), col_idx))
                row_positions.add(int(idx))
                cell_positions.add((int(idx), col_idx))
            normalized_df['point_time'] = formatted_time
            numeric_vals = pd.to_numeric(normalized_df['point_val'], errors='coerce')
            invalid_value = normalized_df['point_val'].notna() & numeric_vals.isna()
            for idx in normalized_df.index[invalid_value]:
                col_idx = normalized_df.columns.get_loc('point_val')
                issues.append(self._build_issue("error", int(idx) + 2, "point_val", "point_val must be numeric.", "Replace with a numeric value.", int(idx), col_idx))
                row_positions.add(int(idx))
                cell_positions.add((int(idx), col_idx))
            normalized_df['point_val'] = numeric_vals
            unique_combinations = normalized_df[['GroupName', 'ChartName']].drop_duplicates()
            for _, row in unique_combinations.iterrows():
                groupname = row['GroupName']
                chartname = row['ChartName']
                if pd.isna(groupname) or pd.isna(chartname):
                    continue
                temp_df = normalized_df[(normalized_df['GroupName'] == groupname) & (normalized_df['ChartName'] == chartname)].copy()
                other_cols = [col for col in temp_df.columns if col not in ['GroupName', 'ChartName', 'point_time', 'point_val']]
                final_cols_order = ['GroupName', 'ChartName', 'point_time', 'point_val'] + other_cols
                temp_df = temp_df[[col for col in final_cols_order if col in temp_df.columns]]
                export_frames.append((f"{self.sanitize_filename(str(groupname))}_{self.sanitize_filename(str(chartname))}.csv", temp_df))
        return self.PreviewResult(
            input_path, encoding, self._current_processing_mode, raw_preview_df, normalized_df.head(self.PREVIEW_ROW_LIMIT).copy(),
            export_frames, issues, self.SplitPlanSummary(len(export_frames), len(export_frames)), len(normalized_df), len(normalized_df.columns),
            sum(1 for issue in issues if issue.severity == "error"), sum(1 for issue in issues if issue.severity == "warning"),
            row_positions, cell_positions, header_positions
        )

    def _build_type3_preview(self, input_path):
        df, encoding = self._read_csv_with_encoding_fallback(input_path, header_val=None)
        raw_preview_df = df.head(self.PREVIEW_ROW_LIMIT + 2).copy()
        issues = []
        export_frames = []
        row_positions = set()
        cell_positions = set()
        header_positions = set()
        normalized_df = pd.DataFrame()
        summary = self.SplitPlanSummary()
        if len(df) < 3:
            issues.append(self._build_issue("error", None, "-", "Type3 file must contain two header rows and at least one data row.", "Ensure the CSV keeps the original two-line header structure."))
        else:
            new_columns = []
            for col_idx, (col1, col2) in enumerate(zip(df.iloc[0], df.iloc[1])):
                first = "" if pd.isna(col1) else str(col1).strip()
                second = "" if pd.isna(col2) else str(col2).strip()
                if second and first:
                    new_columns.append(f"{first}_{second}")
                elif second:
                    new_columns.append(second)
                elif first:
                    new_columns.append(first)
                else:
                    new_columns.append(f"Unnamed_{col_idx}")
                    issues.append(self._build_issue("warning", 1, f"Column {col_idx + 1}", "Header is blank; a temporary column name was generated.", "Fill the header if this column is required.", 0, col_idx))
                    header_positions.add(col_idx)
                    cell_positions.add((0, col_idx))
            normalized_df = df.iloc[2:].copy().reset_index(drop=True)
            normalized_df.columns = new_columns
            chartname_col_name = next((col for col in normalized_df.columns if 'GroupName' in col and 'ChartName' in col), None)
            if chartname_col_name is None:
                issues.append(self._build_issue("error", 2, "Header", "Cannot find the GroupName/ChartName boundary column.", "Keep the Type3 two-row header with GroupName and ChartName markers.", 1, None))
            else:
                chartname_idx = normalized_df.columns.get_loc(chartname_col_name)
                universal_info_columns = normalized_df.columns[:chartname_idx + 1].tolist()
                chart_columns = normalized_df.columns[(chartname_idx + 1):].tolist()
                summary.chart_column_count = len(chart_columns)
                if not chart_columns:
                    issues.append(self._build_issue("error", 2, "Header", "No chart columns were detected after the GroupName/ChartName boundary.", "Add at least one chart data column.", 1, chartname_idx))
                else:
                    if 'point_time' in normalized_df.columns:
                        parsed_time, formatted_time = self._format_datetime_series(normalized_df['point_time'])
                        invalid_time = normalized_df['point_time'].notna() & parsed_time.isna()
                        for idx in normalized_df.index[invalid_time]:
                            col_idx = normalized_df.columns.get_loc('point_time')
                            issues.append(self._build_issue("error", int(idx) + 4, "point_time", "point_time cannot be parsed.", "Use a valid datetime like 2025/03/10 00:45.", int(idx) + 2, col_idx))
                            row_positions.add(int(idx) + 2)
                            cell_positions.add((int(idx) + 2, col_idx))
                        normalized_df['point_time'] = formatted_time
                    for chart_col in chart_columns:
                        temp_df = normalized_df[universal_info_columns].copy()
                        numeric_vals = pd.to_numeric(normalized_df[chart_col], errors='coerce')
                        invalid_value = normalized_df[chart_col].notna() & numeric_vals.isna()
                        for idx in normalized_df.index[invalid_value]:
                            col_idx = normalized_df.columns.get_loc(chart_col)
                            issues.append(self._build_issue("error", int(idx) + 4, chart_col, "Chart value must be numeric.", "Replace with a numeric value.", int(idx) + 2, col_idx))
                            row_positions.add(int(idx) + 2)
                            cell_positions.add((int(idx) + 2, col_idx))
                        temp_df['point_val'] = numeric_vals
                        if '_' in chart_col:
                            groupname, chartname = chart_col.split('_', 1)
                        else:
                            groupname = ''
                            chartname = chart_col
                            issues.append(self._build_issue("warning", 2, chart_col, "Chart column name does not include group and chart separated by underscore.", "Use GroupName_ChartName if possible.", 1, normalized_df.columns.get_loc(chart_col)))
                            header_positions.add(normalized_df.columns.get_loc(chart_col))
                        temp_df['GroupName'] = groupname
                        temp_df['ChartName'] = chartname
                        final_columns_order = ['GroupName', 'ChartName', 'point_time', 'point_val']
                        for col in universal_info_columns:
                            if col not in final_columns_order and col != chartname_col_name:
                                final_columns_order.append(col)
                        temp_df = temp_df[[col for col in final_columns_order if col in temp_df.columns]]
                        export_frames.append((f"{self.sanitize_filename(groupname)}_{self.sanitize_filename(chartname)}.csv", temp_df))
                    summary.output_file_count = len(export_frames)
        return self.PreviewResult(
            input_path, encoding, self._current_processing_mode, raw_preview_df,
            normalized_df.head(self.PREVIEW_ROW_LIMIT).copy() if not normalized_df.empty else normalized_df,
            export_frames, issues, summary, max(len(df) - 2, 0), len(df.columns),
            sum(1 for issue in issues if issue.severity == "error"), sum(1 for issue in issues if issue.severity == "warning"),
            row_positions, cell_positions, header_positions
        )

    def _build_preview_for_file(self, input_path):
        if self._current_processing_mode == "Type2_Vertical":
            return self._build_type2_preview(input_path)
        return self._build_type3_preview(input_path)

    def preview_and_validate_files(self):
        input_paths = [path.strip() for path in self.input_path_entry.text().split(';') if path.strip()]
        if not input_paths:
            QtWidgets.QMessageBox.warning(self, tr("warning", "Warning"), tr("please_select_input_file", "Please select at least one input file!"))
            return
        self._reset_preview_state()
        self.progress_bar.setVisible(True)
        self.progress_bar.setMaximum(len(input_paths))
        self.progress_bar.setValue(0)
        failed_files = []
        for idx, input_path in enumerate(input_paths, start=1):
            try:
                result = self._build_preview_for_file(input_path)
                self.preview_results.append(result)
                self.preview_results_by_path[input_path] = result
            except Exception as e:
                failed_files.append(f"{os.path.basename(input_path)}: {e}")
            self.progress_bar.setValue(idx)
            self.status_label.setText(
                tr("previewing_file", "Previewing {file} ({current}/{total})").format(
                    file=os.path.basename(input_path), current=idx, total=len(input_paths)
                )
            )
            QtWidgets.QApplication.processEvents()
        self.progress_bar.setVisible(False)
        self._validated_mode = self._current_processing_mode if self.preview_results else None
        self.preview_file_combo.blockSignals(True)
        self.preview_file_combo.clear()
        for result in self.preview_results:
            status_text = tr("preview_status_ok", "OK") if result.is_ready else tr("preview_status_error", "Error")
            self.preview_file_combo.addItem(f"[{status_text}] {os.path.basename(result.file_path)}", result.file_path)
        self.preview_file_combo.blockSignals(False)
        if self.preview_results:
            self.preview_file_combo.setCurrentIndex(0)
            self._display_preview_result(self.preview_results[0])
        self._refresh_validation_summary()
        self._refresh_action_state()
        self.preview_tabs.setCurrentIndex(
            1 if any(not result.is_ready or result.warning_count for result in self.preview_results) else 0
        )
        if failed_files:
            QtWidgets.QMessageBox.warning(
                self,
                tr("warning", "Warning"),
                tr("preview_failed_message", "Some files could not be previewed:\n{files}").format(files="\n".join(failed_files))
            )
        self.status_label.setText(tr("ready_to_process", "Ready to Process") if self.process_button.isEnabled() else tr("cannot_process_until_fixed", "Cannot process until errors are fixed."))

    def _on_preview_file_changed(self, index):
        if 0 <= index < len(self.preview_results):
            self._display_preview_result(self.preview_results[index])

    def _display_preview_result(self, result):
        for key in ["file", "encoding", "mode", "rows", "columns", "outputs", "charts"]:
            self.summary_labels[key].setObjectName("summaryValue")
            self.summary_labels[key].style().unpolish(self.summary_labels[key])
            self.summary_labels[key].style().polish(self.summary_labels[key])
        self.summary_labels["file"].setText(os.path.basename(result.file_path))
        self.summary_labels["encoding"].setText(result.encoding)
        if result.mode == "Type3_Horizontal":
            mode_text = tr("type3_horizontal", "Type3_Horizontal (Horizontal Layout)")
        elif result.mode == "Type2_Vertical":
            mode_text = tr("type2_vertical", "Type2_Vertical (Vertical Layout)")
        else:
            mode_text = result.mode
        self.summary_labels["mode"].setText(mode_text)
        self.summary_labels["rows"].setText(str(result.data_row_count))
        self.summary_labels["columns"].setText(str(result.column_count))
        self.summary_labels["outputs"].setText(str(result.summary.output_file_count))
        self.summary_labels["charts"].setText(str(result.summary.chart_column_count))
        ready_label = self.summary_labels["ready"]
        ready_label.setText(tr("yes", "Yes") if result.is_ready else tr("no", "No"))
        ready_label.setObjectName("summaryValueOk" if result.is_ready else "summaryValueBlocked")
        ready_label.style().unpolish(ready_label)
        ready_label.style().polish(ready_label)
        ready_label.update()
        self._populate_preview_table(result)
        self._populate_validation_table(result)

    def _populate_preview_table(self, result):
        df = result.raw_preview_df.fillna("").astype(str)
        self.preview_table.clear()
        self.preview_table.setRowCount(len(df))
        self.preview_table.setColumnCount(len(df.columns))
        self.preview_table.setHorizontalHeaderLabels([str(col) for col in df.columns])
        for row_idx in range(len(df)):
            for col_idx in range(len(df.columns)):
                item = QtWidgets.QTableWidgetItem(df.iat[row_idx, col_idx])
                if row_idx in result.row_issue_positions:
                    item.setBackground(QtGui.QColor("#FEF2F2"))
                if (row_idx, col_idx) in result.cell_issue_positions:
                    item.setBackground(QtGui.QColor("#FCA5A5"))
                self.preview_table.setItem(row_idx, col_idx, item)
        for col_idx in range(len(df.columns)):
            header_item = QtWidgets.QTableWidgetItem(str(df.columns[col_idx]))
            if col_idx in result.header_issue_positions:
                header_item.setBackground(QtGui.QColor("#FDE68A"))
            self.preview_table.setHorizontalHeaderItem(col_idx, header_item)

    def _populate_validation_table(self, result):
        self.validation_table.setRowCount(len(result.issues))
        for row_idx, issue in enumerate(result.issues):
            values = [
                "-" if issue.row_number is None else str(issue.row_number),
                issue.column_name,
                f"{'Error' if issue.severity == 'error' else 'Warning'}: {issue.message}",
                issue.suggestion,
            ]
            for col_idx, value in enumerate(values):
                item = QtWidgets.QTableWidgetItem(value)
                item.setBackground(QtGui.QColor("#FEF2F2") if issue.severity == "error" else QtGui.QColor("#FFFBEB"))
                self.validation_table.setItem(row_idx, col_idx, item)

    def _jump_to_validation_issue(self, row, _column):
        if not (0 <= row < self.validation_table.rowCount()):
            return
        combo_index = self.preview_file_combo.currentIndex()
        if not (0 <= combo_index < len(self.preview_results)):
            return
        issue = self.preview_results[combo_index].issues[row]
        if issue.preview_row is None:
            return
        preview_col = issue.preview_col if issue.preview_col is not None else 0
        item = self.preview_table.item(issue.preview_row, preview_col)
        if item is not None:
            self.preview_tabs.setCurrentIndex(0)
            self.preview_table.setCurrentItem(item)
            self.preview_table.scrollToItem(item, QtWidgets.QAbstractItemView.ScrollHint.PositionAtCenter)
            self.preview_table.setFocus()

    def _open_split_output_folder(self):
        output_folder = self._get_split_output_folder()
        try:
            os.startfile(output_folder)
        except OSError as exc:
            QtWidgets.QMessageBox.critical(self, tr("error", "Error"), str(exc))

    def _get_split_output_folder(self):
        main_window = self.window()
        return getattr(main_window, "raw_data_directory", resource_path('input/raw_charts'))

    def run_processing(self):
        if not self.preview_results or self._validated_mode != self._current_processing_mode:
            QtWidgets.QMessageBox.warning(self, tr("warning", "Warning"), tr("reupload_to_preview", "Please re-upload files to generate preview data first."))
            return
        if any(not result.is_ready for result in self.preview_results):
            QtWidgets.QMessageBox.warning(self, tr("warning", "Warning"), tr("cannot_process_until_fixed", "Cannot process until errors are fixed."))
            return
        final_output_folder = self._get_split_output_folder()
        try:
            os.makedirs(final_output_folder, exist_ok=True)
        except OSError as e:
            QtWidgets.QMessageBox.critical(self, "Error", f"Unable to create 'raw_charts' folder: {final_output_folder}\nError message: {e}")
            return
        total_exports = sum(len(result.export_frames) for result in self.preview_results)
        self.progress_bar.setVisible(True)
        self.progress_bar.setMaximum(max(total_exports, 1))
        self.progress_bar.setValue(0)
        processed_count = 0
        failed_files = []
        export_index = 0
        for result in self.preview_results:
            try:
                for filename, export_df in result.export_frames:
                    export_df.to_csv(os.path.join(final_output_folder, filename), index=False, encoding='utf-8-sig')
                    export_index += 1
                    self.progress_bar.setValue(export_index)
                    self.status_label.setText(
                        tr("processing_file", "Processing {file} ({current}/{total})").format(
                            file=filename, current=export_index, total=total_exports
                        )
                    )
                    QtWidgets.QApplication.processEvents()
                processed_count += 1
            except Exception as e:
                failed_files.append(f"{os.path.basename(result.file_path)}: {e}")
        self.progress_bar.setVisible(False)
        if processed_count > 0 and not failed_files:
            self.open_output_button.setEnabled(True)
            QtWidgets.QMessageBox.information(self, tr("complete", "Complete"), tr("all_files_processed", "Successfully processed all {count} files!").format(count=processed_count))
            self.status_label.setText(tr("all_files_processing_completed", "All files processing completed."))
        elif processed_count > 0:
            QtWidgets.QMessageBox.warning(
                self,
                tr("partial_complete", "Partially Complete"),
                tr("some_files_failed_message", "Processed {count} files. The following files failed to process:\n{files}").format(
                    count=processed_count, files="\n".join(failed_files)
                )
            )
            self.status_label.setText(tr("some_files_failed_status", "Some files failed to process, please check the message."))
        else:
            QtWidgets.QMessageBox.critical(self, tr("error", "Error"), tr("no_files_processed", "No files were successfully processed."))
            self.status_label.setText(tr("processing_failed_none", "Processing failed: No files were successfully processed."))

# ============================================================================
# Modern Progress Bar
# ============================================================================

class ModernProgressBar(QtWidgets.QWidget):
    """
    自定義的現代化進度條
    風格：Style 2 - 動態運算 (Active Stripe)
    顏色：#344CB7 (Royal Blue)
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumHeight(35)
        self.setFixedWidth(300)
        
        self._value = 0
        self._maximum = 100
        self._text = ""
        
        self._animation_offset = 0
        self._timer = QtCore.QTimer(self)
        self._timer.timeout.connect(self._animate)
        self._timer.start(30)
        
        self.bar_color = QtGui.QColor("#344CB7")
        self.track_color = QtGui.QColor("#DBE4F3")
        self.text_color = QtGui.QColor("#FFFFFF")
        self.stripe_color = QtGui.QColor(255, 255, 255, 40)

    def _animate(self):
        self._animation_offset += 1
        if self._animation_offset >= 40: 
            self._animation_offset = 0
        self.update()

    def setValue(self, value):
        self._value = max(0, min(value, self._maximum))
        self.update()

    def value(self):
        return self._value
    
    def setMaximum(self, value):
        self._maximum = value
        self.update()
        
    def maximum(self):
        return self._maximum

    def setFormat(self, text):
        self._text = text
        self.setToolTip(text)
        self.update()

    def paintEvent(self, event):
        painter = QtGui.QPainter(self)
        painter.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)

        rect = self.rect()
        
        # 1. 繪製軌道 (背景)
        painter.setBrush(self.track_color)
        painter.setPen(QtCore.Qt.PenStyle.NoPen)
        painter.drawRoundedRect(rect, 8, 8)

        # 計算進度條寬度
        if self._maximum > 0:
            progress_ratio = self._value / self._maximum
        else:
            progress_ratio = 0
            
        bar_width = rect.width() * progress_ratio
        
        # 2. 繪製進度條 (使用 Clip Path 處理圓角)
        path = QtGui.QPainterPath()
        path.addRoundedRect(QtCore.QRectF(rect), 8, 8)
        painter.setClipPath(path)

        if bar_width > 0:
            # 進度條底色
            bar_rect = QtCore.QRectF(0, 0, bar_width, rect.height())
            painter.setBrush(self.bar_color)
            painter.drawRect(bar_rect)

            # 動態斜紋
            painter.setBrush(self.stripe_color)
            stripe_width = 20
            gap = 20
            total_step = stripe_width + gap
            
            start_x = -total_step + self._animation_offset
            end_x = int(bar_width) + total_step
            h = rect.height()
            
            for x in range(int(start_x), end_x, total_step):
                points = [
                    QtCore.QPointF(x, 0),
                    QtCore.QPointF(x + stripe_width, 0),
                    QtCore.QPointF(x + stripe_width - h, h),
                    QtCore.QPointF(x - h, h)
                ]
                painter.drawPolygon(QtGui.QPolygonF(points))

        # 3. 繪製文字 (置中，自動變色)
        painter.setClipping(False) # 先取消裁切
        
        if self._text:
            font = painter.font()
            font.setBold(True)
            font.setPointSize(12) # 字體加大到 12
            font.setFamily("Segoe UI")
            painter.setFont(font)
            display_text = QtGui.QFontMetrics(font).elidedText(
                self._text, QtCore.Qt.TextElideMode.ElideRight, max(0, rect.width() - 16),
            )
            
            text_rect = QtCore.QRectF(rect)
            
            # 第一層：畫在背景上的文字 (使用深藍色)
            painter.setPen(self.bar_color)
            painter.drawText(text_rect, QtCore.Qt.AlignmentFlag.AlignCenter, display_text)
            
            # 第二層：畫在進度條上的文字 (使用白色)
            # 設定裁切區域為進度條部分
            if bar_width > 0:
                # 重新設定 Clip Path 為進度條區域與圓角矩形的交集
                progress_rect_path = QtGui.QPainterPath()
                progress_rect_path.addRect(0, 0, bar_width, rect.height())
                final_clip = path.intersected(progress_rect_path)
                
                painter.setClipPath(final_clip)
                
                painter.setPen(self.text_color)
                painter.drawText(text_rect, QtCore.Qt.AlignmentFlag.AlignCenter, display_text)

# ============================================================================
# CL Tighten Calculator Widget
# ============================================================================

class CLTightenWidget(QtWidgets.QWidget):
    """CL Tighten Calculator 頁面"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent_app = parent
        self.filepath = resource_path('input/All_Chart_Information.xlsx')
        self.raw_data_directory = resource_path('input/raw_charts/')
        self.calculator = None
        self.results_data = {}
        
        self.init_ui()
    
    def refresh_ui_texts(self):
        """刷新UI文字（當語言切換時）"""
        # 更新按鈕文字
        self.start_button.setText(tr("start_cl_calculation"))
        self.export_button.setText(f"📁 {tr('export_results')}")
        
        # 更新 Range 標籤
        if hasattr(self, 'range_label'):
            self.range_label.setText(tr("calculation_range"))
        
        # 更新GroupBox標題
        if hasattr(self, 'chart_list_panel'):
            self.chart_list_panel.setTitle(tr("chart_list"))
        if hasattr(self, 'chart_detail_panel'):
            self.chart_detail_panel.setTitle(tr("chart_details"))
        
        # 更新搜尋框 placeholder
        if hasattr(self, 'search_input'):
            self.search_input.setPlaceholderText(tr("search_placeholder"))
        
        # 更新統計標籤
        if hasattr(self, 'stats_label'):
            current_text = self.stats_label.text()
            if current_text in ["No data loaded", "未載入資料", "데이터가 로드되지 않음", "N/A"]:
                self.stats_label.setText(tr("no_data_loaded"))
        
        # 更新預設標籤
        if hasattr(self, 'default_label'):
            self.default_label.setText(tr("select_chart_prompt"))
        
        # 更新圖例文字
        if hasattr(self, 'legend_widgets'):
            for text_label, text_key, color in self.legend_widgets:
                text_label.setText(tr(text_key))
                text_label.setStyleSheet(f"color: {color}; background-color: transparent;")
        
        print("CLTightenWidget UI texts refreshed")
        
    def init_ui(self):
        """初始化 UI - 頂部對齊優化版"""
        main_layout = QtWidgets.QVBoxLayout(self)
        main_layout.setContentsMargins(15, 15, 15, 15)
        main_layout.setSpacing(10)

        # === 1. 頂部工具列容器 (使用控制高度的 Widget 代替 GroupBox) ===
        top_toolbar = QtWidgets.QWidget()
        top_toolbar.setObjectName("TopToolbar")
        # 這裡統一樣式，讓工具列看起來像一個整體
        top_toolbar.setStyleSheet("""
            #TopToolbar {
                background-color: #FFFFFF;
                border: 1px solid #E5E7EB;
                border-radius: 8px;
            }
            QLabel { color: #64748B; font-weight: bold; font-size: 13px; }
        """)
        
        # 工具列內部佈局
        toolbar_layout = QtWidgets.QHBoxLayout(top_toolbar)
        toolbar_layout.setContentsMargins(10, 8, 10, 8) # 統一邊距
        toolbar_layout.setSpacing(10) # 減少整體間距
        toolbar_layout.setAlignment(QtCore.Qt.AlignmentFlag.AlignVCenter) # 垂直置中對齊

        # --- 時間選擇區 (直接放 Label 和 Edit，不加 GroupBox) ---
        self.range_label = QtWidgets.QLabel(tr("calculation_range"))
        self.range_label.setFixedHeight(32) # 統一高度
        self.range_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignVCenter) # 垂直置中
        self.range_label.setSizePolicy(QtWidgets.QSizePolicy.Policy.Fixed, QtWidgets.QSizePolicy.Policy.Fixed) # 確保只佔用文字所需的最小寬度
        self.range_label.setStyleSheet("background-color: transparent;") # 移除背景色
        toolbar_layout.addWidget(self.range_label)
        toolbar_layout.addSpacing(3) # Range 標籤後添加小間距
        
        self.start_date_edit = QDateTimeEdit()
        self.start_date_edit.setCalendarPopup(True)
        self.start_date_edit.setDisplayFormat("yyyy-MM-dd")
        self.start_date_edit.setDateTime(QDateTime.currentDateTime().addYears(-2))
        self.start_date_edit.setFixedWidth(120)
        self.start_date_edit.setFixedHeight(32) # 統一高度

        self.end_date_edit = QDateTimeEdit()
        self.end_date_edit.setCalendarPopup(True)
        self.end_date_edit.setDisplayFormat("yyyy-MM-dd")
        self.end_date_edit.setDateTime(QDateTime.currentDateTime())
        self.end_date_edit.setFixedWidth(120)
        self.end_date_edit.setFixedHeight(32) # 統一高度

        toolbar_layout.addWidget(self.start_date_edit)
        toolbar_layout.addSpacing(3) # 減少日期選擇器之間的間距
        separator_label = QtWidgets.QLabel("~")
        separator_label.setFixedHeight(32) # 統一高度
        separator_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignVCenter) # 垂直置中
        separator_label.setStyleSheet("background-color: transparent;") # 移除背景色
        toolbar_layout.addWidget(separator_label)
        toolbar_layout.addSpacing(3) # 減少日期選擇器之間的間距
        toolbar_layout.addWidget(self.end_date_edit)

        # --- 分隔線 (垂直小線條，增加質感) ---
        v_line = QtWidgets.QFrame()
        v_line.setFrameShape(QtWidgets.QFrame.Shape.VLine)
        v_line.setFrameShadow(QtWidgets.QFrame.Shadow.Plain)
        v_line.setStyleSheet("color: #E5E7EB; max-height: 20px;")
        toolbar_layout.addWidget(v_line)

        # --- 按鈕區 ---
        self.start_button = QtWidgets.QPushButton(tr("start_cl_calculation"))
        self.start_button.setFixedHeight(32)
        self.start_button.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        # 覆蓋全局樣式，讓按鈕在這一排看起來更精緻
        btn_style = "QPushButton { padding: 0 15px; font-size: 13px; border-radius: 4px; }"
        self.start_button.setStyleSheet(self.start_button.styleSheet() + btn_style)

        self.export_button = QtWidgets.QPushButton(f"📁 {tr('export_results')}")
        self.export_button.setFixedHeight(32)
        self.export_button.setEnabled(False)
        self.export_button.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self.export_button.setStyleSheet(self.export_button.styleSheet() + btn_style)

        toolbar_layout.addWidget(self.start_button)
        toolbar_layout.addWidget(self.export_button)
        
        # 連接按鈕事件
        self.start_button.clicked.connect(self.start_calculation)
        self.export_button.clicked.connect(self.export_results)

        # --- 進度條區 (靠左顯示) ---
        self.progress_bar = ModernProgressBar()
        self.progress_bar.setFixedHeight(32) # 與按鈕和時間選擇器統一高度
        self.progress_bar.setVisible(False)
        toolbar_layout.addWidget(self.progress_bar) # 進度條也靠左

        # === 在所有元件之後加入彈簧，把所有內容推到左邊 ===
        toolbar_layout.addStretch(1)

        main_layout.addWidget(top_toolbar)

        # === 2. 下方主要內容區域 (維持你原本的 QHBoxLayout) ===
        content_layout = QtWidgets.QHBoxLayout()
        
        left_panel = self.create_chart_list_panel()
        left_panel.setFixedWidth(300)
        
        right_panel = self.create_chart_detail_panel() # 記得照前一封信改成 QScrollArea
        
        content_layout.addWidget(left_panel)
        content_layout.addWidget(right_panel, 1)
        main_layout.addLayout(content_layout, 1)
    def create_chart_list_panel(self):
            """創建左側圖表清單面板"""
            self.chart_list_panel = QtWidgets.QGroupBox(tr("chart_list"))
            self.chart_list_panel.setFont(get_app_font(12, QtGui.QFont.Weight.Bold))
            self.chart_list_panel.setStyleSheet("""
                QGroupBox {
                    background-color: #FFFFFF;
                    color: #1A1F2C;
                    border: 1px solid #e5e7eb;
                    border-radius: 8px;
                    margin-top: 12px;
                    padding: 15px;
                    font-weight: bold;
                }
                QGroupBox::title {
                    subcontrol-origin: margin;
                    left: 12px;
                    padding: 0 8px;
                    color: #1A1F2C;
                }
            """)
            layout = QtWidgets.QVBoxLayout(self.chart_list_panel)
            
            # 搜尋框 - 整合放大鏡和輸入框
            search_container = QtWidgets.QWidget()
            search_container.setStyleSheet("""
                QWidget {
                    background-color: white;
                    border: 1px solid #E5E7EB;
                    border-radius: 6px;
                }
            """)
            search_layout = QtWidgets.QHBoxLayout(search_container)
            search_layout.setContentsMargins(10, 6, 10, 6)
            search_layout.setSpacing(8)
            
            search_label = QtWidgets.QLabel("🔍")
            search_label.setStyleSheet("border: none; background: transparent;")
            
            self.search_input = QtWidgets.QLineEdit()
            self.search_input.setPlaceholderText(tr("search_placeholder"))
            self.search_input.setStyleSheet("""
                QLineEdit {
                    border: none;
                    background: transparent;
                    padding: 0px;
                }
            """)
            self.search_input.textChanged.connect(self.filter_charts)
            
            search_layout.addWidget(search_label)
            search_layout.addWidget(self.search_input)
            layout.addWidget(search_container)
            
            # 統計信息
            self.stats_label = QtWidgets.QLabel(tr("no_data_loaded"))
            self.stats_label.setFont(get_app_font(9))
            self.stats_label.setStyleSheet("""
                background-color: #F4F6F9;
                color: #1A1F2C;
                padding: 10px;
                border-radius: 6px;
                border: 1px solid #e5e7eb;
            """)
            layout.addWidget(self.stats_label)
            
            # 圖表清單
            self.chart_list = QtWidgets.QListWidget()
            self.chart_list.itemClicked.connect(self.on_chart_selected)
            layout.addWidget(self.chart_list)
            
            # 狀態圖例
            legend_layout = QtWidgets.QVBoxLayout()
            
            self.legend_items_data = [
                ("⚠️", "need_tighten", "#f59e0b"),
                ("✅", "no_tighten_needed", "#10b981"),
                ("📁❌", "no_data_file", "#64748B"),
                ("🧮❌", "calc_error", "#ef4444"),
                ("📖❌", "read_error", "#ef4444")
            ]
            
            self.legend_widgets = []
            for icon, text_key, color in self.legend_items_data:
                item_layout = QtWidgets.QHBoxLayout()
                icon_label = QtWidgets.QLabel(icon)
                icon_label.setStyleSheet("background-color: transparent;")
                text_label = QtWidgets.QLabel(tr(text_key))
                text_label.setStyleSheet(f"color: {color}; background-color: transparent;")
                item_layout.addWidget(icon_label)
                item_layout.addWidget(text_label)
                item_layout.addStretch()
                legend_layout.addLayout(item_layout)
                self.legend_widgets.append((text_label, text_key, color))
                self.legend_widgets.append((text_label, text_key, color))
                
            layout.addLayout(legend_layout)
            return self.chart_list_panel
            
    def create_chart_detail_panel(self):
            """創建右側圖表詳細資訊面板"""
            self.chart_detail_panel = QtWidgets.QGroupBox(tr("chart_details"))
            self.chart_detail_panel.setFont(get_app_font(12, QtGui.QFont.Weight.Bold))
            self.chart_detail_panel.setStyleSheet("""
                QGroupBox {
                    background-color: #FFFFFF;
                    color: #1A1F2C;
                    border: 1px solid #e5e7eb;
                    border-radius: 8px;
                    margin-top: 12px;
                    padding: 15px;
                    font-weight: bold;
                }
                QGroupBox::title {
                    subcontrol-origin: margin;
                    left: 12px;
                    padding: 0 8px;
                    color: #1A1F2C;
                }
            """)
            layout = QtWidgets.QVBoxLayout(self.chart_detail_panel)
            
            # === 添加外層 ScrollArea 來容納所有內容 ===
            main_scroll_area = QtWidgets.QScrollArea()
            main_scroll_area.setWidgetResizable(True)
            main_scroll_area.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            main_scroll_area.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAsNeeded)
            main_scroll_area.setStyleSheet("""
                QScrollArea {
                    background-color: white;
                    border: none;
                }
                QScrollBar:vertical {
                    border: none;
                    background: #F1F5F9;
                    width: 10px;
                    border-radius: 5px;
                }
                QScrollBar::handle:vertical {
                    background: #CBD5E1;
                    border-radius: 5px;
                    min-height: 20px;
                }
                QScrollBar::handle:vertical:hover {
                    background: #94A3B8;
                }
            """)
            
            # 創建容器 widget 放置所有內容
            content_container = QtWidgets.QWidget()
            content_layout = QtWidgets.QVBoxLayout(content_container)
            content_layout.setContentsMargins(0, 0, 0, 0)
            content_layout.setSpacing(10)
            
            # 圖表顯示區域（可自動擴展高度以適應原始圖片大小）
            self.chart_display_area = QtWidgets.QWidget()
            self.chart_display_area.setMinimumHeight(300)
            self.chart_display_area.setStyleSheet("background-color: white;")
            chart_display_layout = QtWidgets.QVBoxLayout(self.chart_display_area)
            chart_display_layout.setContentsMargins(0, 0, 0, 0)
            
            # 預設顯示
            self.default_label = QtWidgets.QLabel(tr("select_chart_prompt"))
            self.default_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            self.default_label.setStyleSheet("color: #64748B; font-size: 14px;")
            chart_display_layout.addWidget(self.default_label)
            
            content_layout.addWidget(self.chart_display_area)
            
            # 詳細資訊區域
            self.info_widget = QtWidgets.QWidget()
            self.info_layout = QtWidgets.QVBoxLayout(self.info_widget)
            self.info_layout.setContentsMargins(0, 0, 0, 0)
            self.info_layout.setSpacing(6)
            
            content_layout.addWidget(self.info_widget)
            content_layout.addStretch()
            
            # 將容器設置為 ScrollArea 的 widget
            main_scroll_area.setWidget(content_container)
            
            # 將 ScrollArea 添加到主 layout
            layout.addWidget(main_scroll_area)
            
            return self.chart_detail_panel
            
    def start_calculation(self):
        """開始CL計算"""
        try:
            # 檢查必要檔案
            if not os.path.exists(self.filepath):
                QtWidgets.QMessageBox.warning(self, "Warning", 
                    f"Chart information file not found: {self.filepath}")
                return
                
            if not os.path.exists(self.raw_data_directory):
                QtWidgets.QMessageBox.warning(self, "Warning", 
                    f"Raw data directory not found: {self.raw_data_directory}")
                return
            if warn_if_no_analysis_selection(self):
                return
            
            # 取得日期範圍
            start_date = self.start_date_edit.dateTime().toPyDateTime()
            end_date = self.end_date_edit.dateTime().toPyDateTime()
            
            # 驗證日期範圍
            if start_date >= end_date:
                QtWidgets.QMessageBox.warning(self, "警告", 
                    "起始日期必須早於結束日期！")
                return
            
            # 創建計算器實例，傳入自訂日期範圍
            self.calculator = CLTightenCalculator(
                chart_info_path=self.filepath,
                raw_data_dir=self.raw_data_directory,
                start_date=start_date,
                end_date=end_date,
                selected_excel_rows=get_selected_analysis_rows(self)
            )
            
            # 顯示並重置進度條
            self.progress_bar.setVisible(True)
            self.progress_bar.setValue(0)
            self.progress_bar.setFormat("Preparing...")
            QtWidgets.QApplication.processEvents()
            
            def progress_callback(current, total):
                self.progress_bar.setMaximum(total)
                self.progress_bar.setValue(current)
                # 顯示格式：目前/總數
                self.progress_bar.setFormat(f"{current} / {total}")
                QtWidgets.QApplication.processEvents()

            # 執行計算
            results_df = self.calculator.run_calculation(
                'CL_Calculation_Results.xlsx',
                progress_callback=progress_callback
            )
            
            # 完成後隱藏進度條或設為 100%
            self.progress_bar.setValue(self.progress_bar.maximum())
            self.progress_bar.setFormat("Done!")
            
            # 2秒後隱藏進度條
            QtCore.QTimer.singleShot(2000, lambda: self.progress_bar.setVisible(False))
            # self.progress_bar.setVisible(False) # 選擇性：完成後是否隱藏
            
            if results_df is not None and not results_df.empty:
                self.results_df = results_df  # 保存結果 DataFrame 以供匯出使用
                self.load_results(results_df)
                self.export_button.setEnabled(True)
            else:
                raise Exception("No results generated")
                
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Error", f"Calculation failed: {str(e)}")
            
    def load_results(self, results_df):
        """載入計算結果"""
        self.results_data = {}
        self.chart_list.clear()
        
        # 創建排序後的項目清單
        chart_items = []
        
        for _, row in results_df.iterrows():
            chart_key = f"{row.get('GroupName', 'N/A')}_{row.get('ChartName', 'N/A')}"
            self.results_data[chart_key] = row.to_dict()
            
            # 根據狀態設定圖示、顏色和排序優先級
            status = row.get('Status', 'Unknown')
            
            # 使用 Excel 中的 TightenNeeded 欄位（基於容差百分比計算）
            tighten_needed_raw = row.get('TightenNeeded', False)
            # 調試：顯示原始值和類型
            if chart_key == f"{row.get('GroupName', 'N/A')}_{row.get('ChartName', 'N/A')}" and status == 'Success':
                print(f"Chart: {chart_key}, TightenNeeded原始值: {tighten_needed_raw}, 類型: {type(tighten_needed_raw)}")
            
            # 處理各種可能的數據類型
            if pd.isna(tighten_needed_raw):
                tighten_needed = False
            elif isinstance(tighten_needed_raw, bool):
                # 已經是布林值，直接使用
                tighten_needed = tighten_needed_raw
            elif isinstance(tighten_needed_raw, str):
                # 字符串轉布林值
                tighten_needed = tighten_needed_raw.lower() in ['true', '1', 'yes', 'y']
            elif isinstance(tighten_needed_raw, (int, float)):
                # 數字轉布林值
                tighten_needed = bool(tighten_needed_raw)
            else:
                # 其他類型轉布林值
                tighten_needed = bool(tighten_needed_raw)
            
            # 調試：顯示轉換後的值
            if chart_key == f"{row.get('GroupName', 'N/A')}_{row.get('ChartName', 'N/A')}" and status == 'Success':
                print(f"  → 轉換後: {tighten_needed}")
            
            # 設定圖示、顏色、標籤和排序優先級
            if status == 'Success':
                if tighten_needed:
                    icon = "⚠️"
                    color = "#f59e0b"
                    status_label = "Need Tighten"
                    sort_priority = 1
                else:
                    icon = "✅"
                    color = "#10b981"
                    status_label = "No Tighten Needed"
                    sort_priority = 2
            elif status == 'No Raw Data':
                icon = "📁❌"
                color = "#64748B"
                status_label = "No Data File"
                sort_priority = 3
            elif status == 'Calculation Error':
                icon = "🧮❌"
                color = "#ef4444"
                status_label = "Calc Error"
                sort_priority = 4
            elif status == 'File Read Error':
                icon = "📖❌"
                color = "#ef4444"
                status_label = "Read Error"
                sort_priority = 5
            else:
                icon = "❓"
                color = "#ef4444"
                status_label = status
                sort_priority = 6
            
            chart_items.append({
                'chart_key': chart_key,
                'icon': icon,
                'color': color,
                'status_label': status_label,
                'sort_priority': sort_priority,
                'group_name': row.get('GroupName', 'N/A'),
                'chart_name': row.get('ChartName', 'N/A')
            })
        
        # 按排序優先級排序：先排 Tighten Needed，再排 No Tighten，最後排各種錯誤
        chart_items.sort(key=lambda x: (x['sort_priority'], x['group_name'], x['chart_name']))
        
        # 添加到清單
        for item_data in chart_items:
            item = QtWidgets.QListWidgetItem()
            
            # 創建更詳細的顯示文字
            display_text = f"{item_data['icon']} {item_data['chart_key']} ({item_data['status_label']})"
            item.setText(display_text)
            item.setData(QtCore.Qt.ItemDataRole.UserRole, item_data['chart_key'])
            
            # 設定顏色
            item.setForeground(QtGui.QColor(item_data['color']))
            
            self.chart_list.addItem(item)
            
        # 更新統計信息
        self.update_stats_display(chart_items)
        
    def update_stats_display(self, chart_items):
        """更新統計信息顯示"""
        if not chart_items:
            self.stats_label.setText("No data loaded")
            return
            
        # 統計各類別數量
        stats = {}
        for item in chart_items:
            status = item['status_label']
            stats[status] = stats.get(status, 0) + 1
            
        total = len(chart_items)
        
        # 構建統計文字
        stats_text = f"Total: {total}\n"
        
        # 按優先級排序顯示
        priority_order = ["Need Tighten", "No Tighten Needed", "No Data File", "Calc Error", "Read Error"]
        for status in priority_order:
            if status in stats:
                count = stats[status]
                percentage = (count / total * 100) if total > 0 else 0
                stats_text += f"• {status}: {count} ({percentage:.1f}%)\n"
        
        # 顯示其他未分類的
        for status, count in stats.items():
            if status not in priority_order:
                percentage = (count / total * 100) if total > 0 else 0
                stats_text += f"• {status}: {count} ({percentage:.1f}%)\n"
                
        self.stats_label.setText(stats_text.strip())
            
    def on_chart_selected(self, item):
        """當選擇圖表時"""
        chart_key = item.data(QtCore.Qt.ItemDataRole.UserRole)
        if chart_key not in self.results_data:
            return
            
        result = self.results_data[chart_key]
        
        # 顯示圖表圖片
        plot_file = result.get('PlotFile')
        if plot_file and isinstance(plot_file, str) and os.path.exists(plot_file):
            self.display_chart_image(plot_file)
        else:
            self.show_no_image()
            
        # 顯示詳細資訊
        self.display_chart_info(result)
        
    def display_chart_image(self, image_path):
        """顯示圖表圖片 (支援 SVG 和 PNG)"""
        try:
            from PyQt6.QtSvgWidgets import QSvgWidget
            import os
            
            # 清空現有內容
            for i in reversed(range(self.chart_display_area.layout().count())):
                child = self.chart_display_area.layout().itemAt(i)
                if child and child.widget():
                    child.widget().deleteLater()
            
            # 檢查檔案格式
            if image_path.lower().endswith('.svg'):
                # 使用 SVG widget 顯示向量圖（原始尺寸的 1.2 倍）
                svg_widget = QSvgWidget(image_path)
                # 獲取 SVG 原始尺寸並縮放 1.2 倍
                original_size = svg_widget.sizeHint()
                scaled_width = int(original_size.width() * 1.2)
                scaled_height = int(original_size.height() * 1.2)
                svg_widget.setFixedSize(scaled_width, scaled_height)
                
                # 創建容器來置中 SVG widget
                container = QtWidgets.QWidget()
                container.setStyleSheet("background-color: transparent;")
                container_layout = QtWidgets.QHBoxLayout(container)
                container_layout.addStretch()
                container_layout.addWidget(svg_widget)
                container_layout.addStretch()
                container_layout.setContentsMargins(0, 0, 0, 0)
                
                self.chart_display_area.layout().addWidget(container)
            else:
                # PNG 格式使用 QPixmap（高解析度自適應縮放）
                pixmap = QtGui.QPixmap(image_path)
                
                # 🔥 關鍵：獲取設備像素比率 (Device Pixel Ratio)
                device_pixel_ratio = self.devicePixelRatio()
                print(f"    [Debug] Device Pixel Ratio: {device_pixel_ratio}")
                
                # 獲取chart_display_area的邏輯寬度
                logical_width = self.chart_display_area.width() - 20  # 留10px邊距
                if logical_width <= 0:
                    logical_width = 800  # 預設寬度
                
                # 🎯 UI顯示縮放因子（調整圖片在UI中的顯示大小）
                ui_scale_factor = 0.9
                logical_width = int(logical_width * ui_scale_factor)
                
                # 計算物理寬度（考慮高分屏縮放）
                physical_width = int(logical_width * device_pixel_ratio)
                print(f"    [Debug] Logical width: {logical_width}px (0.95x), Physical width: {physical_width}px")
                
                # 如果原始圖片寬度小於等於物理寬度，使用原始大小
                if pixmap.width() <= physical_width:
                    # 設定高DPI支援
                    pixmap.setDevicePixelRatio(device_pixel_ratio)
                    scaled_pixmap = pixmap
                    print(f"    [Debug] 使用原始圖片 ({pixmap.width()}x{pixmap.height()}px)")
                else:
                    # 縮放到物理像素大小，然後設定正確的DPR
                    scaled_pixmap = pixmap.scaled(physical_width, int(pixmap.height() * physical_width / pixmap.width()), 
                                                QtCore.Qt.AspectRatioMode.KeepAspectRatio,
                                                QtCore.Qt.TransformationMode.SmoothTransformation)
                    # 設定設備像素比率，讓Qt知道這是高分辨率圖片
                    scaled_pixmap.setDevicePixelRatio(device_pixel_ratio)
                    print(f"    [Debug] 縮放後圖片: {scaled_pixmap.width()}x{scaled_pixmap.height()}px, DPR: {device_pixel_ratio}")
                
                image_label = QtWidgets.QLabel()
                image_label.setPixmap(scaled_pixmap)
                image_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
                # 確保Label也支持高DPI
                image_label.setAttribute(QtCore.Qt.WidgetAttribute.WA_TranslucentBackground, False)
                self.chart_display_area.layout().addWidget(image_label)
            
        except Exception as e:
            self.show_no_image(f"Error loading image: {str(e)}")
            
    def show_no_image(self, message="No chart image available"):
        """顯示無圖片訊息"""
        # 清空現有內容
        for i in reversed(range(self.chart_display_area.layout().count())):
            child = self.chart_display_area.layout().itemAt(i)
            if child and child.widget():
                child.widget().deleteLater()
        
        # 添加無圖片訊息
        label = QtWidgets.QLabel(message)
        label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        label.setStyleSheet("color: #64748B; font-size: 14px;")
        self.chart_display_area.layout().addWidget(label)
        
    def _format_tighten_needed(self, result):
        """格式化 TightenNeeded 顯示值 - 使用 Excel 欄位值"""
        # 使用 Excel 中的 TightenNeeded 欄位（基於容差百分比計算）
        tighten_needed = result.get('TightenNeeded', False)
        
        # 處理各種可能的數據類型
        if pd.isna(tighten_needed):
            tighten_needed = False
        elif isinstance(tighten_needed, bool):
            pass  # 已經是布林值
        elif isinstance(tighten_needed, str):
            tighten_needed = tighten_needed.lower() in ['true', '1', 'yes', 'y']
        elif isinstance(tighten_needed, (int, float)):
            tighten_needed = bool(tighten_needed)
        else:
            tighten_needed = bool(tighten_needed)
        
        return "🟡 Yes" if tighten_needed else "🟢 No"
        
    def display_chart_info(self, result):
        """顯示圖表詳細資訊 - 卡片式設計"""
        # 清除舊資訊
        for i in reversed(range(self.info_layout.count())):
            child = self.info_layout.itemAt(i)
            if child:
                widget = child.widget()
                if widget:
                    widget.deleteLater()
                else:
                    self.clear_layout(child.layout())
        
        # === 標題卡片 - 圖表名稱與狀態 ===
        header_card = self.create_header_card(result)
        self.info_layout.addWidget(header_card)
        
        # === 關鍵指標卡片 ===
        metrics_card = self.create_metrics_card(result)
        self.info_layout.addWidget(metrics_card)
        
        # === 管制線比較卡片 ===
        cl_comparison_card = self.create_cl_comparison_card(result)
        self.info_layout.addWidget(cl_comparison_card)
        
        self.info_layout.addStretch()
    
    def create_header_card(self, result):
        """創建標題卡片 - 緊湊版"""
        card = QtWidgets.QWidget()
        card.setStyleSheet("""
            QWidget {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #344CB7, stop:1 #577BC1);
                border-radius: 6px;
                padding: 8px 10px;
            }
        """)
        
        layout = QtWidgets.QHBoxLayout(card)
        layout.setSpacing(8)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # 圖表名稱
        chart_name = f"{result.get('GroupName', 'N/A')} @ {result.get('ChartName', 'N/A')}"
        name_label = QtWidgets.QLabel(chart_name)
        name_label.setFont(get_app_font(9, QtGui.QFont.Weight.Bold))
        name_label.setStyleSheet("color: #FFFFFF; background: transparent;")
        name_label.setWordWrap(True)
        
        # Tighten 狀態標籤
        tighten_value = self._format_tighten_needed(result)
        
        if "Yes" in tighten_value:
            status_badge = QtWidgets.QLabel("⚠️ TIGHTEN")
            status_badge.setStyleSheet("""
                background-color: #f59e0b;
                color: #FFFFFF;
                padding: 6px 16px;
                border-radius: 4px;
                font-weight: bold;
                font-size: 11px;
            """)
        else:
            status_badge = QtWidgets.QLabel("✅ OK")
            status_badge.setStyleSheet("""
                background-color: #10b981;
                color: #FFFFFF;
                padding: 6px 16px;
                border-radius: 4px;
                font-weight: bold;
                font-size: 11px;
            """)
        
        layout.addWidget(name_label, 1)
        layout.addWidget(status_badge)
        
        return card
    
    def create_metrics_card(self, result):
        """創建關鍵指標卡片 - 緊湊版"""
        card = QtWidgets.QWidget()
        card.setStyleSheet("""
            QWidget {
                background-color: #FFFFFF;
                border: 1px solid #e5e7eb;
                border-radius: 6px;
                padding: 8px 10px;
            }
        """)
        
        layout = QtWidgets.QVBoxLayout(card)
        layout.setSpacing(0)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # 指標網格 - 直接顯示,不要標題
        metrics_grid = QtWidgets.QGridLayout()
        metrics_grid.setSpacing(4)
        metrics_grid.setHorizontalSpacing(8)
        metrics_grid.setVerticalSpacing(3)
        metrics_grid.setColumnStretch(1, 1)
        metrics_grid.setColumnStretch(3, 1)
        
        # 計算數據
        initial_ooc = result.get('Ori_OOC_Count', 0)  # ✅ 修正：使用正確的欄位名
        final_ooc = result.get('Final_OOC_Count', 'N/A')
        data_count = result.get('DataCountUsed', 0)
        ooc_rate = f"{(initial_ooc / data_count * 100):.1f}%" if data_count > 0 else "N/A"
        
        # 處理 Pattern 文字（確保是字符串類型）
        pattern_text = result.get('Pattern', 'N/A')
        if pd.isna(pattern_text) or not isinstance(pattern_text, str):
            pattern_text = 'N/A'
        
        hard_rule = result.get('HardRule', 'None')
        if pd.notna(hard_rule) and str(hard_rule) != 'None' and str(hard_rule) not in pattern_text:
            pattern_text += f" ({hard_rule})"
        
        # K值
        ori_k_set = result.get('Ori_K_Set', np.nan)
        sug_k_set = result.get('Sug_K_Set', np.nan)
        ori_k_display = f"{ori_k_set:.1f}σ" if not pd.isna(ori_k_set) else "N/A"
        sug_k_display = f"{sug_k_set:.1f}σ" if not pd.isna(sug_k_set) else "N/A"
        
        # 第一行
        self.add_metric_item(metrics_grid, 0, 0, "Pattern", pattern_text)
        self.add_metric_item(metrics_grid, 0, 2, "Data Count", str(data_count))
        
        # 第二行
        self.add_metric_item(metrics_grid, 1, 0, "OOC Count", f"{initial_ooc} → {final_ooc}", highlight=True)
        self.add_metric_item(metrics_grid, 1, 2, "OOC Rate", ooc_rate, highlight=True)
        
        # 第三行
        self.add_metric_item(metrics_grid, 2, 0, "Ori K Set", ori_k_display)
        self.add_metric_item(metrics_grid, 2, 2, "Sug K Set", sug_k_display, color="#344CB7")
        
        layout.addLayout(metrics_grid)
        
        return card
    
    def create_cl_comparison_card(self, result):
        """創建管制線比較卡片 - 緊湊版"""
        card = QtWidgets.QWidget()
        card.setStyleSheet("""
            QWidget {
                background-color: #FFFFFF;
                border: 1px solid #e5e7eb;
                border-radius: 6px;
                padding: 8px 10px;
            }
        """)
        
        layout = QtWidgets.QVBoxLayout(card)
        layout.setSpacing(0)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # 比較表格 - 直接顯示,不要標題
        comparison_layout = QtWidgets.QGridLayout()
        comparison_layout.setSpacing(4)
        comparison_layout.setHorizontalSpacing(6)
        comparison_layout.setVerticalSpacing(3)
        
        # 表頭
        headers = ["", "UCL", "CL", "LCL"]
        for col, header in enumerate(headers):
            header_label = QtWidgets.QLabel(header)
            header_label.setFont(get_app_font(9, QtGui.QFont.Weight.Bold))
            header_label.setStyleSheet("color: #64748B; background: transparent;")
            header_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            comparison_layout.addWidget(header_label, 0, col)
        
        # 原始值
        ori_ucl = result.get('UCL', np.nan)
        ori_lcl = result.get('LCL', np.nan)
        cl_center = result.get('CL_Center', np.nan)
        
        ori_label = QtWidgets.QLabel("Original")
        ori_label.setFont(get_app_font(9))
        ori_label.setStyleSheet("color: #64748B; background: transparent;")
        comparison_layout.addWidget(ori_label, 1, 0)
        
        # 使用完整精度顯示，與圖表一致
        ori_ucl_text = f"{ori_ucl}" if not pd.isna(ori_ucl) else "N/A"
        ori_cl_text = f"{cl_center}" if not pd.isna(cl_center) else "N/A"
        ori_lcl_text = f"{ori_lcl}" if not pd.isna(ori_lcl) else "N/A"
        
        for col, text in enumerate([ori_ucl_text, ori_cl_text, ori_lcl_text], 1):
            value_label = QtWidgets.QLabel(text)
            value_label.setFont(get_app_font(9))
            value_label.setStyleSheet("color: #1A1F2C; background: transparent;")
            value_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            comparison_layout.addWidget(value_label, 1, col)
        
        # 建議值
        sug_ucl = result.get('Suggest UCL', np.nan)
        sug_lcl = result.get('Suggest LCL', np.nan)
        
        sug_label = QtWidgets.QLabel("Suggested")
        sug_label.setFont(get_app_font(9, QtGui.QFont.Weight.Bold))
        sug_label.setStyleSheet("color: #344CB7; background: transparent;")
        comparison_layout.addWidget(sug_label, 2, 0)
        
        # 使用完整精度顯示，與圖表一致
        sug_ucl_text = f"{sug_ucl}" if not pd.isna(sug_ucl) else "N/A"
        sug_cl_text = ori_cl_text  # CL 不變
        sug_lcl_text = f"{sug_lcl}" if not pd.isna(sug_lcl) else "N/A"
        
        for col, text in enumerate([sug_ucl_text, sug_cl_text, sug_lcl_text], 1):
            value_label = QtWidgets.QLabel(text)
            value_label.setFont(get_app_font(9, QtGui.QFont.Weight.Bold))
            value_label.setStyleSheet("color: #344CB7; background: transparent;")
            value_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            comparison_layout.addWidget(value_label, 2, col)
        
        layout.addLayout(comparison_layout)
        
        return card
    
    def add_metric_item(self, grid_layout, row, col, label, value, highlight=False, color=None):
        """添加指標項目到網格"""
        # 標籤
        label_widget = QtWidgets.QLabel(f"{label}:")
        label_widget.setFont(get_app_font(8))
        label_widget.setStyleSheet("color: #64748B; background: transparent;")
        grid_layout.addWidget(label_widget, row, col)
        
        # 值
        value_widget = QtWidgets.QLabel(str(value))
        font = get_app_font(8)
        if highlight:
            font.setBold(True)
        value_widget.setFont(font)
        
        if color:
            value_widget.setStyleSheet(f"color: {color}; background: transparent;")
        elif highlight:
            value_widget.setStyleSheet("color: #1A1F2C; background: transparent; font-weight: bold;")
        else:
            value_widget.setStyleSheet("color: #1A1F2C; background: transparent;")
        
        value_widget.setWordWrap(True)
        grid_layout.addWidget(value_widget, row, col + 1)
    
    def add_info_row(self, layout, row, label, value, color="#2c3e50", bold_value=False):
        """添加資訊行 - 舊方法保持相容性"""
        self.add_info_row_to_layout(layout, row, label, value, color, bold_value)
    
    def add_info_row_to_layout(self, layout, row, label, value, color="#1A1F2C", bold_value=False):
        """添加資訊行到指定的佈局"""
        label_widget = QtWidgets.QLabel(f"{label}:")
        label_widget.setFont(get_app_font(9))
        label_widget.setStyleSheet("color: #64748B; font-weight: bold;")
        
        value_widget = QtWidgets.QLabel(str(value))
        font = get_app_font(9)
        if bold_value:
            font.setBold(True)
        value_widget.setFont(font)
        value_widget.setStyleSheet(f"color: {color};")
        value_widget.setWordWrap(True)
        
        layout.addWidget(label_widget, row, 0, QtCore.Qt.AlignmentFlag.AlignTop)
        layout.addWidget(value_widget, row, 1, QtCore.Qt.AlignmentFlag.AlignTop)
    
    def clear_layout(self, layout):
        """清除布局中的所有元素"""
        if layout is not None:
            while layout.count():
                item = layout.takeAt(0)
                widget = item.widget()
                if widget:
                    widget.deleteLater()
                else:
                    self.clear_layout(item.layout())
    
    def create_info_section(self, title, items):
        """創建資訊區塊"""
        section = QtWidgets.QGroupBox(title)
        section.setFont(get_app_font(10, QtGui.QFont.Weight.Bold))
        section.setStyleSheet("""
            QGroupBox {
                border: 1px solid #ccc;
                border-radius: 5px;
                margin-top: 10px;
                padding-top: 10px;
                background-color: #f8f9fa;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px;
            }
        """)
        
        layout = QtWidgets.QGridLayout(section)
        layout.setSpacing(8)
        
        for row, (label, value) in enumerate(items):
            label_widget = QtWidgets.QLabel(f"{label}:")
            label_widget.setFont(get_app_font(9))
            label_widget.setStyleSheet("color: #6c757d;")
            
            value_widget = QtWidgets.QLabel(str(value))
            value_widget.setFont(get_app_font(9, QtGui.QFont.Weight.Bold))
            value_widget.setStyleSheet("color: #2c3e50;")
            
            layout.addWidget(label_widget, row, 0)
            layout.addWidget(value_widget, row, 1)
        
        return section
    
    def create_cl_info_section(self, result):
        """創建管制線資訊區塊"""
        section = QtWidgets.QGroupBox("管制線資訊")
        section.setFont(get_app_font(10, QtGui.QFont.Weight.Bold))
        section.setStyleSheet("""
            QGroupBox {
                border: 1px solid #ccc;
                border-radius: 5px;
                margin-top: 10px;
                padding-top: 10px;
                background-color: #f8f9fa;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px;
            }
        """)
        
        layout = QtWidgets.QGridLayout(section)
        layout.setSpacing(8)
        
        # UCL
        layout.addWidget(QtWidgets.QLabel("UCL:"), 0, 0)
        orig_ucl = f"{result.get('UCL', 'N/A'):.4f}" if isinstance(result.get('UCL'), (int, float)) else str(result.get('UCL', 'N/A'))
        sug_ucl = f"{result.get('Suggest UCL', 'N/A'):.4f}" if isinstance(result.get('Suggest UCL'), (int, float)) else str(result.get('Suggest UCL', 'N/A'))
        
        orig_ucl_label = QtWidgets.QLabel(f"Original: {orig_ucl}")
        orig_ucl_label.setStyleSheet("color: #6c757d;")
        layout.addWidget(orig_ucl_label, 0, 1)
        
        sug_ucl_label = QtWidgets.QLabel(f"Suggest: {sug_ucl}")
        sug_ucl_label.setStyleSheet("color: #007bff; font-weight: bold;")
        layout.addWidget(sug_ucl_label, 0, 2)
        
        # LCL
        layout.addWidget(QtWidgets.QLabel("LCL:"), 1, 0)
        orig_lcl = f"{result.get('LCL', 'N/A'):.4f}" if isinstance(result.get('LCL'), (int, float)) else str(result.get('LCL', 'N/A'))
        sug_lcl = f"{result.get('Suggest LCL', 'N/A'):.4f}" if isinstance(result.get('Suggest LCL'), (int, float)) else str(result.get('Suggest LCL', 'N/A'))
        
        orig_lcl_label = QtWidgets.QLabel(f"Original: {orig_lcl}")
        orig_lcl_label.setStyleSheet("color: #6c757d;")
        layout.addWidget(orig_lcl_label, 1, 1)
        
        sug_lcl_label = QtWidgets.QLabel(f"Suggest: {sug_lcl}")
        sug_lcl_label.setStyleSheet("color: #007bff; font-weight: bold;")
        layout.addWidget(sug_lcl_label, 1, 2)
        
        return section
    
    def create_tighten_section(self, result):
        """創建 Tighten 判斷區塊"""
        section = QtWidgets.QGroupBox("Tighten 判斷")
        section.setFont(get_app_font(10, QtGui.QFont.Weight.Bold))
        
        tighten_value = self._format_tighten_needed(result)
        if "Yes" in tighten_value:
            section.setStyleSheet("""
                QGroupBox {
                    border: 2px solid #ffc107;
                    border-radius: 5px;
                    margin-top: 10px;
                    padding-top: 10px;
                    background-color: #fff8e1;
                }
                QGroupBox::title {
                    subcontrol-origin: margin;
                    left: 10px;
                    padding: 0 5px;
                    color: #f57c00;
                }
            """)
        else:
            section.setStyleSheet("""
                QGroupBox {
                    border: 2px solid #28a745;
                    border-radius: 5px;
                    margin-top: 10px;
                    padding-top: 10px;
                    background-color: #f1f8f4;
                }
                QGroupBox::title {
                    subcontrol-origin: margin;
                    left: 10px;
                    padding: 0 5px;
                    color: #28a745;
                }
            """)
        
        layout = QtWidgets.QGridLayout(section)
        layout.setSpacing(8)
        
        # Tighten Needed
        layout.addWidget(QtWidgets.QLabel("Tighten Needed:"), 0, 0)
        tighten_label = QtWidgets.QLabel(tighten_value)
        tighten_label.setFont(get_app_font(10, QtGui.QFont.Weight.Bold))
        if "Yes" in tighten_value:
            tighten_label.setStyleSheet("color: #f57c00;")
        else:
            tighten_label.setStyleSheet("color: #28a745;")
        layout.addWidget(tighten_label, 0, 1, 1, 2)
        
        # Diff Ratio
        diff_ratio = result.get('Diff_Ratio_%', np.nan)
        if not pd.isna(diff_ratio):
            layout.addWidget(QtWidgets.QLabel("Diff Ratio:"), 1, 0)
            diff_label = QtWidgets.QLabel(f"{diff_ratio:.2f}%")
            diff_label.setStyleSheet("color: #2c3e50; font-weight: bold;")
            layout.addWidget(diff_label, 1, 1)
            
            # Threshold
            threshold = result.get('Tighten_Threshold_%', np.nan)
            if not pd.isna(threshold):
                layout.addWidget(QtWidgets.QLabel("Threshold:"), 1, 2)
                threshold_label = QtWidgets.QLabel(f"{threshold:.0f}%")
                threshold_label.setStyleSheet("color: #6c757d;")
                layout.addWidget(threshold_label, 1, 3)
        
        return section
        
    def filter_charts(self):
        """過濾圖表清單"""
        search_text = self.search_input.text().lower()
        
        for i in range(self.chart_list.count()):
            item = self.chart_list.item(i)
            chart_name = item.text().lower()
            item.setHidden(search_text not in chart_name)
            
    def view_full_chart(self):
        """查看完整圖表"""
        current_item = self.chart_list.currentItem()
        if not current_item:
            return
            
        chart_key = current_item.data(QtCore.Qt.ItemDataRole.UserRole)
        result = self.results_data.get(chart_key, {})
        plot_file = result.get('PlotFile')
        
        if plot_file and isinstance(plot_file, str) and os.path.exists(plot_file):
            self.show_full_image_dialog(plot_file, chart_key)
        else:
            QtWidgets.QMessageBox.information(self, "Info", "Chart image not available")
            
    def show_full_image_dialog(self, image_path, chart_name):
        """顯示完整圖表對話框"""
        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle(f"Control Chart - {chart_name}")
        dialog.setModal(True)
        dialog.resize(1400, 800)
        
        layout = QtWidgets.QVBoxLayout(dialog)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # 檢查是否為SVG格式
        if image_path.lower().endswith('.svg'):
            from PyQt6.QtSvgWidgets import QSvgWidget
            
            # 使用SVG widget,不使用ScrollArea
            svg_widget = QSvgWidget(image_path)
            
            # 創建容器並設置白色背景
            container = QtWidgets.QWidget()
            container.setStyleSheet("background-color: white;")
            container_layout = QtWidgets.QVBoxLayout(container)
            container_layout.addStretch()
            
            # 內層容器來置中SVG
            svg_container = QtWidgets.QWidget()
            svg_container.setStyleSheet("background-color: transparent;")
            svg_h_layout = QtWidgets.QHBoxLayout(svg_container)
            svg_h_layout.addStretch()
            svg_h_layout.addWidget(svg_widget)
            svg_h_layout.addStretch()
            svg_h_layout.setContentsMargins(0, 0, 0, 0)
            
            container_layout.addWidget(svg_container)
            container_layout.addStretch()
            container_layout.setContentsMargins(0, 0, 0, 0)
            
            layout.addWidget(container)
        else:
            # PNG格式使用ScrollArea
            scroll_area = QtWidgets.QScrollArea()
            scroll_area.setWidgetResizable(True)
            scroll_area.setStyleSheet("background-color: white;")
            
            image_label = QtWidgets.QLabel()
            pixmap = QtGui.QPixmap(image_path)
            image_label.setPixmap(pixmap)
            image_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            scroll_area.setWidget(image_label)
            
            layout.addWidget(scroll_area)
        
        # 關閉按鈕
        close_button = QtWidgets.QPushButton("Close")
        close_button.clicked.connect(dialog.close)
        layout.addWidget(close_button, alignment=QtCore.Qt.AlignmentFlag.AlignCenter)
        
        dialog.exec()
        
    def apply_new_cl(self):
        """應用新的管制線"""
        current_item = self.chart_list.currentItem()
        if not current_item:
            return
            
        chart_key = current_item.data(QtCore.Qt.ItemDataRole.UserRole)
        result = self.results_data.get(chart_key, {})
        
        # 確認對話框
        reply = QtWidgets.QMessageBox.question(
            self, "Confirm Action",
            f"Apply new control limits for {chart_key}?\n\n"
            f"Original UCL: {result.get('UCL', 'N/A')}\n"
            f"Original LCL: {result.get('LCL', 'N/A')}\n\n"
            f"New UCL: {result.get('Suggest UCL', 'N/A')}\n"
            f"New LCL: {result.get('Suggest LCL', 'N/A')}",
            QtWidgets.QMessageBox.StandardButton.Yes | QtWidgets.QMessageBox.StandardButton.No
        )
        
        if reply == QtWidgets.QMessageBox.StandardButton.Yes:
            # 這裡可以實現實際的應用邏輯
            # 例如：更新資料庫、生成新的配置檔等
            QtWidgets.QMessageBox.information(self, "Success", 
                f"New control limits applied for {chart_key}")
                
    def export_results(self):
        """匯出結果"""
        if not self.results_data:
            QtWidgets.QMessageBox.warning(self, "Warning", "No results to export")
            return
            
        file_path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self, "Export Results", "CL_Tighten_Results.xlsx", 
            "Excel Files (*.xlsx);;All Files (*)"
        )
        
        if file_path:
            try:
                # 如果有 calculator 和結果 DataFrame，使用完整的匯出功能（包含圖片）
                if hasattr(self, 'calculator') and hasattr(self, 'results_df') and self.results_df is not None:
                    success = self.calculator.export_results(self.results_df, file_path)
                    if success:
                        QtWidgets.QMessageBox.information(self, "Success", 
                            f"Results exported to {file_path}")
                    else:
                        QtWidgets.QMessageBox.critical(self, "Error", 
                            "Export failed. Please check console for details.")
                else:
                    # 備用方案：使用簡單的 DataFrame 匯出
                    import pandas as pd
                    df = pd.DataFrame(list(self.results_data.values()))
                    df.to_excel(file_path, index=False)
                    
                    QtWidgets.QMessageBox.information(self, "Success", 
                        f"Results exported to {file_path}")
                        
            except Exception as e:
                QtWidgets.QMessageBox.critical(self, "Error", 
                    f"Export failed: {str(e)}")

if __name__ == "__main__":
    # ========== 編碼與環境設定（防止 Big5 環境閃退）==========
    import sys
    import os
    import locale
    
    # 1. 設定環境變數，強制使用 UTF-8
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    os.environ['PYTHONUTF8'] = '1'  # Python 3.7+ 啟用 UTF-8 模式
    
    # 2. 設定 stdout/stderr 編碼（錯誤處理更寬容）
    try:
        if hasattr(sys.stdout, 'reconfigure'):
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        if hasattr(sys.stderr, 'reconfigure'):
            sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception as e:
        print(f"Warning: Failed to reconfigure stdout/stderr encoding: {e}")
    
    # 3. 設定系統 locale（處理中文路徑）
    try:
        if sys.platform == 'win32':
            # Windows 環境嘗試設定繁體中文
            try:
                locale.setlocale(locale.LC_ALL, 'Chinese (Traditional)_Taiwan.950')
            except locale.Error:
                try:
                    locale.setlocale(locale.LC_ALL, 'zh_TW.UTF-8')
                except locale.Error:
                    locale.setlocale(locale.LC_ALL, '')  # 使用系統預設
        else:
            locale.setlocale(locale.LC_ALL, 'zh_TW.UTF-8')
    except Exception as e:
        print(f"Warning: Failed to set locale: {e}")
        try:
            locale.setlocale(locale.LC_ALL, '')
        except:
            pass
    
    # 4. 確保工作目錄正確（特別是打包後）
    if getattr(sys, 'frozen', False):
        # 打包環境：切換到 exe 所在目錄
        os.chdir(os.path.dirname(sys.executable))
    # ======================================
    
    app = QtWidgets.QApplication(sys.argv)
    app.setStyle("windowsvista")
    
    # =======================================================
    # 🔥 [新增] 全域設定：將所有視窗預設背景改為 #F8FAFC
    # =======================================================
    palette = app.palette()
    # ColorRole.Window 控制一般視窗與 Widget 的背景色
    palette.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#F8FAFC"))
    # ColorRole.Base 控制輸入框(TextEdit)等的背景色，通常維持白色，這裡不改它以保持卡片白色
    app.setPalette(palette)
    # =======================================================

    spc_app = SPCApp()
    spc_app.show()
    sys.exit(app.exec())
