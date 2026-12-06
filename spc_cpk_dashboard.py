import os
import sys
import json
import re
import pandas as pd
import numpy as np
from PyQt6 import QtWidgets, QtCore, QtGui
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
import matplotlib.pyplot as plt
import oob_module_NGK_nostatic as oob_module
from analysis_selection import filter_chart_info_for_analysis, warn_if_no_analysis_selection

SITE_COLUMN_PATTERN = re.compile(r"^site([1-9]\d*)$", re.IGNORECASE)
PERIOD_MODE_EQUAL_THIRDS = "equal_thirds"
PERIOD_MODE_WEEKLY = "weekly_7d"


def analysis_group_sort_key(value):
    """Keep numbered Sites in their measurement order."""
    text = str(value)
    match = SITE_COLUMN_PATTERN.fullmatch(text.strip())
    return (0, int(match.group(1))) if match else (1, text)


def fit_analysis_category_labels(ax, count):
    """Leave room for every category, including twenty Sites on a small canvas."""
    rotation = 90 if count > 12 else (45 if count > 5 else 0)
    ax.tick_params(axis='x', labelrotation=rotation, labelsize=7 if count > 5 else 8)
    for label in ax.get_xticklabels():
        label.set_horizontalalignment('right' if rotation == 45 else 'center')
    ax.figure.set_layout_engine('tight', pad=0.8)


def get_site_columns(df: pd.DataFrame):
    """Return site1..siteN columns in numeric order (case-insensitive)."""
    if df is None:
        return []
    matched = []
    for column in df.columns:
        match = SITE_COLUMN_PATTERN.fullmatch(str(column).strip())
        if match:
            matched.append((int(match.group(1)), column))
    return [column for _, column in sorted(matched, key=lambda item: item[0])]


def prepare_cpk_data(raw_df: pd.DataFrame, data_mode: str = "point_val") -> pd.DataFrame:
    """Normalize either point_val or wide site1..siteN input for Cpk calculations."""
    base_columns = ['point_time', 'point_val', 'site']
    if raw_df is None or raw_df.empty:
        return pd.DataFrame(columns=base_columns)

    if data_mode == "by_site":
        site_columns = get_site_columns(raw_df)
        if not site_columns:
            return pd.DataFrame(columns=base_columns)
        id_columns = [column for column in raw_df.columns if column not in site_columns]
        normalized = raw_df.melt(
            id_vars=id_columns,
            value_vars=site_columns,
            var_name='site',
            value_name='_site_value',
        )
        normalized['point_val'] = pd.to_numeric(normalized['_site_value'], errors='coerce')
        normalized = normalized.drop(columns=['_site_value'])
    else:
        if 'point_val' not in raw_df.columns:
            return pd.DataFrame(columns=base_columns)
        normalized = raw_df.copy()
        normalized['point_val'] = pd.to_numeric(normalized['point_val'], errors='coerce')
        normalized['site'] = 'point_val'

    normalized = normalized.dropna(subset=['point_val']).copy()
    if 'point_time' in normalized.columns:
        normalized['point_time'] = pd.to_datetime(normalized['point_time'], errors='coerce')
        normalized = normalized.dropna(subset=['point_time'])
    return normalized


def build_weekly_cpk_windows(point_times):
    """Build three non-overlapping 7-calendar-day windows from the latest data date."""
    parsed = pd.to_datetime(pd.Series(point_times), errors='coerce').dropna()
    if parsed.empty:
        return None

    anchor_date = parsed.max().normalize()
    current_end = anchor_date + pd.Timedelta(days=1)
    current_start = anchor_date - pd.Timedelta(days=6)
    l1_start = anchor_date - pd.Timedelta(days=13)
    l2_start = anchor_date - pd.Timedelta(days=20)
    return {
        'anchor_date': anchor_date,
        'current': (current_start, current_end),
        'l1': (l1_start, current_start),
        'l2': (l2_start, l1_start),
        'display': (l2_start, current_end),
    }


def filter_half_open_time_window(frame: pd.DataFrame, start_time, end_time) -> pd.DataFrame:
    """Return rows in [start_time, end_time), keeping weekly boundaries unambiguous."""
    if frame is None or frame.empty or 'point_time' not in frame.columns:
        return frame.iloc[0:0].copy() if frame is not None else pd.DataFrame()
    times = pd.to_datetime(frame['point_time'], errors='coerce')
    return frame.loc[(times >= start_time) & (times < end_time)].copy()


def prepare_weekly_period_frames(raw_df: pd.DataFrame, data_mode: str):
    """Normalize source data and return pooled Current/W-1/W-2 weekly frames."""
    metric_df = prepare_cpk_data(raw_df, data_mode)
    if metric_df.empty or 'point_time' not in metric_df.columns:
        return None
    metric_df = metric_df.copy()
    metric_df['point_time'] = pd.to_datetime(metric_df['point_time'], errors='coerce')
    metric_df = metric_df.dropna(subset=['point_time'])
    windows = build_weekly_cpk_windows(metric_df['point_time'])
    if metric_df.empty or windows is None:
        return None
    return {
        'all': metric_df,
        'current': filter_half_open_time_window(metric_df, *windows['current']),
        'l1': filter_half_open_time_window(metric_df, *windows['l1']),
        'l2': filter_half_open_time_window(metric_df, *windows['l2']),
        'windows': windows,
    }


def calculate_cpk_degradation_rates(current_cpk, previous_cpk, older_cpk):
    """Return the existing decline-only R1/R2 percentages."""
    r1 = r2 = None
    if (
        current_cpk is not None
        and previous_cpk is not None
        and previous_cpk != 0
        and current_cpk <= previous_cpk
    ):
        r1 = (1 - (current_cpk / previous_cpk)) * 100
    if (
        current_cpk is not None
        and previous_cpk is not None
        and older_cpk is not None
        and older_cpk != 0
        and current_cpk <= previous_cpk <= older_cpk
    ):
        r2 = (1 - (current_cpk / older_cpk)) * 100
    return r1, r2


def calculate_weekly_cpk_results(raw_df: pd.DataFrame, data_mode: str, chart_info):
    result = {
        'Cpk': None,
        'Cpk_last_month': None,
        'Cpk_last2_month': None,
        'AnchorDate': None,
    }
    period_frames = prepare_weekly_period_frames(raw_df, data_mode)
    if period_frames is None:
        return result
    result['Cpk'] = calculate_cpk(period_frames['current'], chart_info)['Cpk']
    result['Cpk_last_month'] = calculate_cpk(period_frames['l1'], chart_info)['Cpk']
    result['Cpk_last2_month'] = calculate_cpk(period_frames['l2'], chart_info)['Cpk']
    result['AnchorDate'] = period_frames['windows']['anchor_date']
    return result

class SlidingToggleSwitch(QtWidgets.QAbstractButton):
    """iOS 風格滑動開關"""
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setCheckable(True)
        self.setMinimumWidth(66)
        self.setMinimumHeight(32)
        self.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        
    def paintEvent(self, event):
        painter = QtGui.QPainter(self)
        painter.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)
        
        # 背景軌道
        track_color = QtGui.QColor("#2563eb") if self.isChecked() else QtGui.QColor("#d1d5db")
        painter.setBrush(track_color)
        painter.setPen(QtCore.Qt.PenStyle.NoPen)
        painter.drawRoundedRect(0, 0, self.width(), self.height(), self.height() / 2, self.height() / 2)
        
        # 滑塊
        thumb_radius = self.height() - 6
        thumb_x = self.width() - thumb_radius - 3 if self.isChecked() else 3
        painter.setBrush(QtGui.QColor("#ffffff"))
        painter.drawEllipse(thumb_x, 3, thumb_radius, thumb_radius)
        
    def sizeHint(self):
        return QtCore.QSize(66, 32)

class DateSettingsDialog(QtWidgets.QDialog):
    """日期設定對話框"""
    def __init__(self, parent=None, current_mode=False, start_date=None, end_date=None):
        super().__init__(parent)
        from translations import tr
        self.setWindowTitle(tr('settings'))
        self.setModal(True)
        self.resize(450, 250)
        
        layout = QtWidgets.QVBoxLayout(self)
        layout.setContentsMargins(24, 24, 24, 24)
        layout.setSpacing(18)
        
        # 標題
        title = QtWidgets.QLabel(tr('calculation_mode_settings'))
        title.setStyleSheet("font-size: 16px; font-weight: bold; color: #1f2937;")
        layout.addWidget(title)
        
        # 第一行：滑動開關 + 標籤
        toggle_row = QtWidgets.QHBoxLayout()
        self.toggle_switch = SlidingToggleSwitch()
        self.toggle_switch.setChecked(current_mode)
        toggle_label = QtWidgets.QLabel(tr('custom_calculation_mode'))
        toggle_label.setStyleSheet("font-size: 14px; color: #374151;")
        toggle_row.addWidget(toggle_label)
        toggle_row.addWidget(self.toggle_switch)
        toggle_row.addStretch()
        layout.addLayout(toggle_row)
        
        # 說明文字
        self.mode_hint = QtWidgets.QLabel()
        self.mode_hint.setWordWrap(True)
        self.mode_hint.setStyleSheet("font-size: 12px; color: #6b7280; padding: 8px; background: #f3f4f6; border-radius: 6px;")
        layout.addWidget(self.mode_hint)
        
        # 第二、三行：日期選擇器
        date_layout = QtWidgets.QFormLayout()
        date_layout.setSpacing(12)
        
        self.start_date = QtWidgets.QDateEdit()
        self.start_date.setCalendarPopup(True)
        self.start_date.setDate(start_date if start_date else QtCore.QDate.currentDate().addMonths(-3))
        self.start_date.setFixedHeight(36)
        
        self.end_date = QtWidgets.QDateEdit()
        self.end_date.setCalendarPopup(True)
        self.end_date.setDate(end_date if end_date else QtCore.QDate.currentDate())
        self.end_date.setFixedHeight(36)
        
        date_layout.addRow(tr('start_date') + ":", self.start_date)
        date_layout.addRow(tr('end_date') + ":", self.end_date)
        layout.addLayout(date_layout)
        
        layout.addStretch()
        
        # 按鈕
        button_box = QtWidgets.QDialogButtonBox(
            QtWidgets.QDialogButtonBox.StandardButton.Ok | 
            QtWidgets.QDialogButtonBox.StandardButton.Cancel
        )
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
        
        # 連接開關事件
        self.toggle_switch.toggled.connect(self._on_mode_changed)
        self._on_mode_changed(current_mode)
        
    def _on_mode_changed(self, checked):
        from translations import tr
        if checked:
            # 自訂模式
            self.start_date.setEnabled(True)
            self.end_date.setEnabled(True)
            self.mode_hint.setText(tr('custom_mode_hint'))
        else:
            # 自動偵測模式
            self.start_date.setEnabled(False)
            self.end_date.setEnabled(False)
            self.mode_hint.setText(tr('auto_mode_hint'))
    
    def get_settings(self):
        """返回 (is_custom_mode, start_date, end_date)"""
        return (
            self.toggle_switch.isChecked(),
            self.start_date.date(),
            self.end_date.date()
        )

def calculate_cpk(raw_df, chart_info):
    # 檢查數據是否足夠
    if raw_df is None or raw_df.empty or len(raw_df) < 2:
        return {'Cpk': None}
    
    mean = raw_df['point_val'].mean()
    std = raw_df['point_val'].std()
    
    # 引入極小閾值，避免除以接近0的數
    # 使用較大的閾值以避免計算出不合理的超大 Cpk 值
    epsilon = 1e-6
    if pd.isna(std) or std < epsilon:
        return {'Cpk': None}
    
    characteristic = chart_info['Characteristics']
    usl = chart_info.get('USL', None)
    lsl = chart_info.get('LSL', None)
    cpk = None
    if std > epsilon:  # 再次確認
        characteristic_lower = str(characteristic).lower()
        if characteristic_lower == 'nominal':
            if usl is not None and lsl is not None:
                cpu = (usl - mean) / (3 * std)
                cpl = (mean - lsl) / (3 * std)
                cpk = min(cpu, cpl)
        elif characteristic_lower == 'smaller':
            if usl is not None:
                cpk = (usl - mean) / (3 * std)
        elif characteristic_lower == 'bigger':
            if lsl is not None:
                cpk = (mean - lsl) / (3 * std)
    if cpk is not None:
        cpk = round(cpk, 3)
    return {'Cpk': cpk}

def get_app_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(__file__)

class SPCCpkDashboard(QtWidgets.QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        from translations import tr, TranslationManager
        self.chart_excel_path = getattr(
            parent, "filepath", os.path.join(get_app_dir(), 'input', 'All_Chart_Information.xlsx')
        )
        self.raw_data_dir = getattr(
            parent, "raw_data_directory", os.path.join(get_app_dir(), 'input', 'raw_charts')
        )
        self.setWindowTitle(tr('spc_cpk_dashboard'))
        self.resize(1200, 800)
        # 資料結構初始化
        self.all_charts_info = None
        self.raw_charts_dict = {}
        self.cpk_results = {}  # {(group_name, chart_name): {'Cpk': value}}
        self.chart_date_states = {}  # 每張圖的日期狀態：{'custom': bool, 'start': date, 'end': date}
        self.axis_mode = 'index'  # 'index' (等距) 或 'time'
        self.settings_path = os.path.join(get_app_dir(), 'input', 'cpk_settings.json')
        self.data_mode = self._load_data_mode_setting()
        self.period_mode = self._load_period_mode_setting()
        
        # 計算模式設定
        self.is_custom_mode = False  # False: 自動偵測, True: 自訂計算區間
        self.custom_start_date = QtCore.QDate.currentDate().addMonths(-3)
        self.custom_end_date = QtCore.QDate.currentDate()
        
        # 新增子圖控制物件
        self.fig_sub1 = Figure(figsize=(4, 4))
        self.canvas_sub1 = FigureCanvas(self.fig_sub1)
        self.fig_sub2 = Figure(figsize=(4, 4))
        self.canvas_sub2 = FigureCanvas(self.fig_sub2)
        self.fig_sub3 = Figure(figsize=(4, 4))
        self.canvas_sub3 = FigureCanvas(self.fig_sub3)
        
        self.init_ui()
        TranslationManager().register_observer(self)

    def _load_data_mode_setting(self):
        try:
            with open(self.settings_path, 'r', encoding='utf-8') as settings_file:
                value = json.load(settings_file).get('data_mode', 'point_val')
                return value if value in {'point_val', 'by_site'} else 'point_val'
        except (OSError, ValueError, TypeError):
            return 'point_val'

    def _load_period_mode_setting(self):
        try:
            with open(self.settings_path, 'r', encoding='utf-8') as settings_file:
                value = json.load(settings_file).get('period_mode', PERIOD_MODE_EQUAL_THIRDS)
                return value if value in {PERIOD_MODE_EQUAL_THIRDS, PERIOD_MODE_WEEKLY} else PERIOD_MODE_EQUAL_THIRDS
        except (OSError, ValueError, TypeError):
            return PERIOD_MODE_EQUAL_THIRDS

    def _save_data_mode_setting(self):
        try:
            os.makedirs(os.path.dirname(self.settings_path), exist_ok=True)
            with open(self.settings_path, 'w', encoding='utf-8') as settings_file:
                json.dump({
                    'data_mode': self.data_mode,
                    'period_mode': self.period_mode,
                }, settings_file, indent=2)
        except OSError as exc:
            print(f"[WARN] Unable to save Cpk settings: {exc}")

    def _prepare_cpk_dataframe(self, raw_df):
        return prepare_cpk_data(raw_df, self.data_mode)

    def _on_data_mode_changed(self, index):
        self.data_mode = self.data_mode_combo.itemData(index) or 'point_val'
        self._save_data_mode_setting()
        self._update_data_mode_status()
        self.update_cpk_labels()

    def _on_period_mode_changed(self, index):
        self.period_mode = self.period_mode_combo.itemData(index) or PERIOD_MODE_EQUAL_THIRDS
        self._save_data_mode_setting()
        self._update_period_mode_ui()
        self.update_cpk_labels()

    def _update_period_mode_ui(self):
        if not hasattr(self, 'period_mode_combo') or not hasattr(self, 'settings_btn'):
            return
        from translations import tr
        weekly = self.period_mode == PERIOD_MODE_WEEKLY
        self.settings_btn.setEnabled(not weekly)
        self.settings_btn.setToolTip(tr('weekly_settings_disabled') if weekly else '')
        if not hasattr(self, 'metric_cards'):
            return
        if weekly:
            self.metric_cards['cpk']['title_label'].setText(tr('weekly_current_cpk'))
            self.metric_cards['l1']['title_label'].setText(tr('weekly_l1_cpk'))
            self.metric_cards['l2']['title_label'].setText(tr('weekly_l2_cpk'))
        else:
            self.metric_cards['cpk']['title_label'].setText(tr('cpk'))
            self.metric_cards['l1']['title_label'].setText(tr('l1_cpk'))
            self.metric_cards['l2']['title_label'].setText(tr('l2_cpk'))

    def _update_data_mode_status(self):
        if not hasattr(self, 'data_mode_status'):
            return
        if self.data_mode == 'point_val':
            self.data_mode_status.setText('Using point_val')
            self.data_mode_status.setStyleSheet('color: #64748b; font-size: 11px;')
            return
        idx = self.chart_combo.currentIndex() if hasattr(self, 'chart_combo') else -1
        site_columns = []
        if idx >= 0 and self.all_charts_info is not None and idx < len(self.all_charts_info):
            info = self.all_charts_info.iloc[idx]
            raw_df = self.raw_charts_dict.get((str(info['GroupName']), str(info['ChartName'])))
            site_columns = get_site_columns(raw_df)
        if site_columns:
            self.data_mode_status.setText(f"{len(site_columns)} sites: {site_columns[0]} - {site_columns[-1]}")
            self.data_mode_status.setStyleSheet('color: #047857; font-size: 11px; font-weight: 600;')
        else:
            self.data_mode_status.setText('No site1...siteN columns')
            self.data_mode_status.setStyleSheet('color: #dc2626; font-size: 11px; font-weight: 600;')

    def update_paths(self, excel_path, raw_data_dir):
        self.chart_excel_path = excel_path
        self.raw_data_dir = raw_data_dir
        self.all_charts_info = None
        self.raw_charts_dict = {}
        self.cpk_results = {}
    
    def refresh_ui_texts(self):
        """刷新UI文字（當語言切換時）"""
        from translations import tr
        
        self.setWindowTitle(tr('spc_cpk_dashboard'))
        self.recalc_btn.setText("▶ " + tr('run_analysis'))
        self.export_excel_btn.setText("⬇ " + tr('download_cpk_detail'))
        self.lbl_chart.setText(tr('chart'))
        self.period_mode_label.setText(tr('cpk_period'))
        self.period_mode_combo.setItemText(
            self.period_mode_combo.findData(PERIOD_MODE_EQUAL_THIRDS), tr('equal_thirds_period')
        )
        self.period_mode_combo.setItemText(
            self.period_mode_combo.findData(PERIOD_MODE_WEEKLY), tr('weekly_7d_period')
        )
        self.settings_btn.setText("⚙ " + tr('settings'))
        
        # 更新 metric cards 標題
        self.metric_cards['cpk']['title_label'].setText(tr('cpk'))
        self.metric_cards['l1']['title_label'].setText(tr('l1_cpk'))
        self.metric_cards['l2']['title_label'].setText(tr('l2_cpk'))
        self.metric_cards['custom']['title_label'].setText(tr('long_term_cpk'))
        self.metric_cards['r1']['title_label'].setText(tr('r1'))
        self.metric_cards['r2']['title_label'].setText(tr('r2'))
        self.metric_cards['kval']['title_label'].setText(tr('k'))
        self._update_period_mode_ui()
        
        # 更新圖表標題和按鈕
        self.title_lbl.setText(tr('spc_chart'))
        self.prev_chart_btn.setText(tr('prev'))
        self.next_chart_btn.setText(tr('next'))
    
    def open_settings_dialog(self):
        """打開設定對話框"""
        dialog = DateSettingsDialog(
            self, 
            self.is_custom_mode, 
            self.custom_start_date, 
            self.custom_end_date
        )
        if dialog.exec() == QtWidgets.QDialog.DialogCode.Accepted:
            is_custom, start_date, end_date = dialog.get_settings()
            self.is_custom_mode = is_custom
            self.custom_start_date = start_date
            self.custom_end_date = end_date
            # 重新計算當前圖表
            idx = self.chart_combo.currentIndex()
            if idx >= 0 and self.all_charts_info is not None and idx < len(self.all_charts_info):
                chart_info = self.all_charts_info.iloc[idx]
                self._update_current_chart_dynamic(chart_info)
    def load_all_chart_data(self):
        # 已廢棄，邏輯移到 recalculate
        pass

    def init_ui(self):
        # 重新打造為 Dashboard 版型
        from translations import tr
        
        root = QtWidgets.QVBoxLayout(self)
        root.setContentsMargins(20, 16, 20, 16)
        root.setSpacing(14)
        # ===== Top Filter / Action Bar =====
        top_bar = QtWidgets.QVBoxLayout()
        top_bar.setSpacing(8)
        selector_row = QtWidgets.QHBoxLayout()
        selector_row.setSpacing(10)
        action_row = QtWidgets.QHBoxLayout()
        action_row.setSpacing(10)
        self.chart_combo = QtWidgets.QComboBox()
        self.chart_combo.setMinimumWidth(320)
        self.chart_combo.setFixedHeight(34)
        self.chart_combo.setSizePolicy(
            QtWidgets.QSizePolicy.Policy.Expanding,
            QtWidgets.QSizePolicy.Policy.Fixed,
        )
        # 只保留執行分析按鈕，並重新設計
        self.recalc_btn = QtWidgets.QPushButton("▶ " + tr('run_analysis'))
        self.recalc_btn.setFixedHeight(40)
        self.recalc_btn.setFixedWidth(140)
        self.recalc_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #2563eb, stop:1 #1d4fd8);
                color: #fff;
                border: none;
                border-radius: 8px;
                font-size: 14px;
                font-weight: bold;
                padding: 0px;
                min-width: 140px;
                max-width: 140px;
                min-height: 40px;
                max-height: 40px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #1d4fd8, stop:1 #2563eb);
            }
            QPushButton:pressed {
                background: #163fae;
            }
        """)
        # 新增下載 Excel 按鈕
        self.export_excel_btn = QtWidgets.QPushButton("⬇ " + tr('download_cpk_detail'))
        self.export_excel_btn.setFixedHeight(40)
        self.export_excel_btn.setFixedWidth(180)
        self.export_excel_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #2563eb, stop:1 #1d4fd8);
                color: #fff;
                border: none;
                border-radius: 8px;
                font-size: 14px;
                font-weight: bold;
                padding: 0px;
                min-width: 180px;
                max-width: 180px;
                min-height: 40px;
                max-height: 40px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #1d4fd8, stop:1 #2563eb);
            }
            QPushButton:pressed {
                background: #163fae;
            }
        """)
        self.lbl_chart = QtWidgets.QLabel(tr('chart'))
        self.lbl_chart.setObjectName("plainLabel")

        self.data_mode_label = QtWidgets.QLabel('Cpk Data')
        self.data_mode_label.setObjectName('plainLabel')
        self.data_mode_combo = QtWidgets.QComboBox()
        self.data_mode_combo.addItem('Point Value', 'point_val')
        self.data_mode_combo.addItem('By Site', 'by_site')
        selected_mode = self.data_mode_combo.findData(self.data_mode)
        self.data_mode_combo.setCurrentIndex(max(0, selected_mode))
        self.data_mode_combo.setFixedHeight(34)
        self.data_mode_combo.setMinimumWidth(120)
        self.data_mode_combo.setToolTip('Point Value uses point_val. By Site pools site1...siteN for Cpk.')
        self.data_mode_status = QtWidgets.QLabel()
        self.data_mode_status.setMinimumWidth(170)
        self.data_mode_status.setMaximumWidth(220)

        self.period_mode_label = QtWidgets.QLabel(tr('cpk_period'))
        self.period_mode_label.setObjectName('plainLabel')
        self.period_mode_combo = QtWidgets.QComboBox()
        self.period_mode_combo.addItem(tr('equal_thirds_period'), PERIOD_MODE_EQUAL_THIRDS)
        self.period_mode_combo.addItem(tr('weekly_7d_period'), PERIOD_MODE_WEEKLY)
        selected_period = self.period_mode_combo.findData(self.period_mode)
        self.period_mode_combo.setCurrentIndex(max(0, selected_period))
        self.period_mode_combo.setFixedHeight(34)
        self.period_mode_combo.setMinimumWidth(145)
        
        # 新增設定按鈕
        self.settings_btn = QtWidgets.QPushButton("⚙ " + tr('settings'))
        self.settings_btn.setFixedHeight(40)
        self.settings_btn.setFixedWidth(120)
        self.settings_btn.setStyleSheet("""
            QPushButton {
                background: #6b7280;
                color: #fff;
                border: none;
                border-radius: 8px;
                font-size: 13px;
                font-weight: 600;
                padding: 0px;
            }
            QPushButton:hover {
                background: #4b5563;
            }
            QPushButton:pressed {
                background: #374151;
            }
        """)
        
        selector_row.addWidget(self.lbl_chart)
        selector_row.addWidget(self.chart_combo, 1)
        selector_row.addWidget(self.data_mode_label)
        selector_row.addWidget(self.data_mode_combo)
        selector_row.addWidget(self.data_mode_status)

        action_row.addWidget(self.period_mode_label)
        action_row.addWidget(self.period_mode_combo)
        action_row.addStretch(1)
        action_row.addWidget(self.settings_btn)
        action_row.addWidget(self.recalc_btn)
        action_row.addWidget(self.export_excel_btn)

        top_bar.addLayout(selector_row)
        top_bar.addLayout(action_row)
        root.addLayout(top_bar)
        # ===== Metric Cards Row =====
        self.metric_cards = {}
        cards_layout = QtWidgets.QGridLayout()
        cards_layout.setHorizontalSpacing(12)  # 減少水平間距
        cards_layout.setVerticalSpacing(10)  # 減少垂直間距
        def create_metric_card(key, title, col, row=0):
            frame = QtWidgets.QFrame()
            frame.setObjectName("metricCard")
            frame.setProperty("status", "neutral")
            pal = frame.palette()
            pal.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#ffffff"))
            frame.setAutoFillBackground(True)
            frame.setPalette(pal)
            layout = QtWidgets.QVBoxLayout(frame)
            layout.setContentsMargins(12, 8, 12, 8)  # 減少內邊距
            layout.setSpacing(2)  # 減少間距
            title_label = QtWidgets.QLabel(title)
            title_label.setObjectName("metricTitle")
            title_label.setAutoFillBackground(True)
            tpal = title_label.palette()
            tpal.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#ffffff"))
            title_label.setPalette(tpal)
            value_label = QtWidgets.QLabel("-")
            value_label.setObjectName("metricValue")
            value_label.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeft | QtCore.Qt.AlignmentFlag.AlignVCenter)
            value_label.setAutoFillBackground(True)
            vpal = value_label.palette()
            vpal.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#ffffff"))
            value_label.setPalette(vpal)
            layout.addWidget(title_label)
            layout.addWidget(value_label)
            layout.addStretch(1)
            cards_layout.addWidget(frame, row, col)
            self.metric_cards[key] = {"frame": frame, "value_label": value_label, "title_label": title_label}
        create_metric_card("cpk", tr('cpk'), 0)
        create_metric_card("l1", tr('l1_cpk'), 1)
        create_metric_card("l2", tr('l2_cpk'), 2)
        create_metric_card("custom", tr('long_term_cpk'), 3)
        create_metric_card("r1", tr('r1'), 4)
        create_metric_card("r2", tr('r2'), 5)
        create_metric_card("kval", tr('k'), 6)
        root.addLayout(cards_layout)
        # ===== Chart Area =====
        self.chart_frame = QtWidgets.QFrame()
        self.chart_frame.setObjectName("chartFrame")
        main_vbox = QtWidgets.QVBoxLayout(self.chart_frame)
        # 壓縮內部邊距以節省垂直空間（左, 上, 右, 下）
        main_vbox.setContentsMargins(10, 5, 10, 10)
        main_vbox.setSpacing(5)  # 縮小元素間間距
        
        # 1. 頂部標題與按鈕
        header = QtWidgets.QHBoxLayout()
        self.title_lbl = QtWidgets.QLabel(tr('spc_chart'))
        self.title_lbl.setObjectName("sectionTitle")
        header.addWidget(self.title_lbl)
        header.addStretch(1)
        
        # 加上切換按鈕
        self.prev_chart_btn = QtWidgets.QPushButton(tr('prev'))
        self.prev_chart_btn.setFixedHeight(34)
        self.prev_chart_btn.setFixedWidth(80)
        self.prev_chart_btn.setStyleSheet("""
            QPushButton {
                background: #6b7280;
                color: #fff;
                border: none;
                border-radius: 6px;
                font-size: 12px;
                font-weight: 500;
                padding: 0px;
                min-width: 80px;
                max-width: 80px;
                min-height: 34px;
                max-height: 34px;
            }
            QPushButton:hover {
                background: #4b5563;
            }
            QPushButton:pressed {
                background: #374151;
            }
        """)
        
        self.next_chart_btn = QtWidgets.QPushButton(tr('next'))
        self.next_chart_btn.setFixedHeight(34)
        self.next_chart_btn.setFixedWidth(80)
        self.next_chart_btn.setStyleSheet("""
            QPushButton {
                background: #6b7280;
                color: #fff;
                border: none;
                border-radius: 6px;
                font-size: 12px;
                font-weight: 500;
                padding: 0px;
                min-width: 80px;
                max-width: 80px;
                min-height: 34px;
                max-height: 34px;
            }
            QPushButton:hover {
                background: #4b5563;
            }
            QPushButton:pressed {
                background: #374151;
            }
        """)
        
        header.addWidget(self.prev_chart_btn)
        header.addWidget(self.next_chart_btn)
        main_vbox.addLayout(header)

        # 2. 上方：SPC 大圖
        self.figure = Figure(figsize=(8, 5.5))
        self.canvas = FigureCanvas(self.figure)
        main_vbox.addWidget(self.canvas, 6) # 權重調高

        # 3. 下方：兩張分析小圖 (水平排列)
        analysis_layout = QtWidgets.QHBoxLayout()
        analysis_layout.setSpacing(10) # 縮小間距
        analysis_layout.setContentsMargins(0, 0, 0, 0) # 移除邊距
        
        # 包裝小圖的函數（移除標題以節省空間）
        def wrap_sub_chart(canvas):
            container = QtWidgets.QVBoxLayout()
            container.setContentsMargins(0, 0, 0, 0)
            container.addWidget(canvas)
            return container

        # 只保留 Grouped Tool 和 QQ Plot
        analysis_layout.addLayout(wrap_sub_chart(self.canvas_sub2), 1)
        analysis_layout.addLayout(wrap_sub_chart(self.canvas_sub3), 1)
        
        main_vbox.addLayout(analysis_layout, 4) # 權重調低
        
        root.addWidget(self.chart_frame, 1)
        # 事件連接
        self.recalc_btn.clicked.connect(self.recalculate)
        self.chart_combo.currentIndexChanged.connect(self.update_cpk_labels)
        self.data_mode_combo.currentIndexChanged.connect(self._on_data_mode_changed)
        self.period_mode_combo.currentIndexChanged.connect(self._on_period_mode_changed)
        self.settings_btn.clicked.connect(self.open_settings_dialog)
        self.export_excel_btn.clicked.connect(self.export_chart_info_excel)
        self.prev_chart_btn.clicked.connect(self.prev_chart)
        self.next_chart_btn.clicked.connect(self.next_chart)
        self._update_data_mode_status()
        self._update_period_mode_ui()
        self.apply_theme()
    def export_chart_info_excel(self):
        # 匯出所有 chart 的 group_name@chart_name@characteristics 及 Cpk 指標到 Excel，並加上 debug log
        from translations import tr
        if self.all_charts_info is None:
            QtWidgets.QMessageBox.warning(self, tr('warning'), tr('chart_info_not_loaded'))
            return
        
        # 創建進度對話框
        export_charts_info = filter_chart_info_for_analysis(self, self.all_charts_info)
        if export_charts_info.empty:
            warn_if_no_analysis_selection(self)
            return

        total_charts = len(export_charts_info)
        progress = QtWidgets.QProgressDialog(tr('exporting_charts'), tr('cancel'), 0, total_charts, self)
        progress.setWindowTitle(tr('export_progress'))
        progress.setWindowModality(QtCore.Qt.WindowModality.WindowModal)
        progress.setMinimumDuration(0)
        progress.setValue(0)
        
        rows = []
        chart_images = []
        for idx, (_, chart_info) in enumerate(export_charts_info.iterrows()):
            # 更新進度
            progress.setValue(idx)
            progress.setLabelText(f"{tr('processing_chart')} {idx+1}/{total_charts}: {chart_info.get('GroupName', '')}@{chart_info.get('ChartName', '')}")
            QtWidgets.QApplication.processEvents()
            
            # 檢查使用者是否取消
            if progress.wasCanceled():
                QtWidgets.QMessageBox.information(self, tr('export_cancelled'), tr('export_cancelled_msg'))
                # 清理已產生的臨時圖片
                for img_path in chart_images:
                    try:
                        import os
                        os.unlink(img_path)
                    except:
                        pass
                return
            group_name = str(chart_info.get('GroupName', ''))
            chart_name = str(chart_info.get('ChartName', ''))
            characteristics = str(chart_info.get('Characteristics', ''))
            usl = chart_info.get('USL', None)
            lsl = chart_info.get('LSL', None)
            target = None
            for key_t in ['Target', 'TARGET', 'TargetValue', '中心線', 'Center']:
                if key_t in chart_info and pd.notna(chart_info[key_t]):
                    target = chart_info[key_t]
                    break
            key = (group_name, chart_name)
            cpk = None
            cpk_last_month = None
            cpk_last2_month = None
            custom_cpk = None
            r1 = None
            r2 = None
            anchor_date = None
            mean_month = sigma_month = mean_last_month = sigma_last_month = mean_last2_month = sigma_last2_month = mean_all = sigma_all = None
            
            # 使用當前模式計算 Cpk（與 UI 一致）
            if key in self.raw_charts_dict:
                raw_df = self.raw_charts_dict[key]
                
                # 使用統一的計算方法
                cpk_res = self._recompute_cpk_for_chart(chart_info)
                print(f"[DEBUG] cpk_res: {cpk_res}")
                cpk = cpk_res.get('Cpk')
                cpk_last_month = cpk_res.get('Cpk_last_month')
                cpk_last2_month = cpk_res.get('Cpk_last2_month')
                anchor_date = cpk_res.get('AnchorDate')
                if raw_df is not None:
                    export_metric_df = self._prepare_cpk_dataframe(raw_df)
                    custom_cpk = calculate_cpk(export_metric_df, chart_info)['Cpk'] if not export_metric_df.empty else None
                # 只有當所有 Cpk 值都有效時才計算衰退率
                r1, r2 = calculate_cpk_degradation_rates(
                    cpk, cpk_last_month, cpk_last2_month,
                )
                # 計算四個區間的 mean, sigma 並印出
                def print_mean_sigma(df, label, group_name, chart_name):
                    if df is not None and not df.empty:
                        mean = df['point_val'].mean()
                        sigma = df['point_val'].std()
                        print(f"[MEAN_SIGMA][{group_name}@{chart_name}][{label}] mean: {mean:.4f}, sigma: {sigma:.4f}")
                    else:
                        print(f"[MEAN_SIGMA][{group_name}@{chart_name}][{label}] 無資料")
                # 取得各區間資料（使用等長區間）
                if raw_df is not None and not raw_df.empty and 'point_time' in raw_df.columns:
                    raw_df_local = self._prepare_cpk_dataframe(raw_df)
                    raw_df_local['point_time'] = pd.to_datetime(raw_df_local['point_time'])
                    
                    # 根據模式決定區間
                    if self.is_custom_mode:
                        end_time = pd.to_datetime(self.custom_end_date.toPyDate()) + pd.Timedelta(days=1) - pd.Timedelta(milliseconds=1)
                        start_time = pd.to_datetime(self.custom_start_date.toPyDate())
                    else:
                        end_time = raw_df_local['point_time'].max()
                        start_time = end_time - pd.DateOffset(months=3)
                    
                    # --- 關鍵修正：平分總時長 ---
                    total_range = end_time - start_time
                    duration_segment = total_range / 3  # 每一小格佔 1/3 時長
                    
                    # 重新定義三個等長區間
                    # [Start] --(L2)-- [Start+1/3] --(L1)-- [Start+2/3] --(Current)-- [End]
                    curr_start, curr_end = end_time - duration_segment, end_time
                    l1_start, l1_end     = curr_start - duration_segment, curr_start
                    l2_start, l2_end     = l1_start - duration_segment, l1_start
                    
                    df_all = raw_df_local  # 全部資料
                    df_month = raw_df_local[(raw_df_local['point_time'] >= curr_start) & (raw_df_local['point_time'] <= curr_end)]
                    df_last_month = raw_df_local[(raw_df_local['point_time'] >= l1_start) & (raw_df_local['point_time'] < l1_end)]
                    df_last2_month = raw_df_local[(raw_df_local['point_time'] >= l2_start) & (raw_df_local['point_time'] < l2_end)]

                    if self.period_mode == PERIOD_MODE_WEEKLY:
                        period_frames = self._weekly_period_frames(raw_df)
                        if period_frames is None:
                            df_month = df_last_month = df_last2_month = raw_df_local.iloc[0:0]
                        else:
                            df_all = period_frames['all']
                            df_month = period_frames['current']
                            df_last_month = period_frames['l1']
                            df_last2_month = period_frames['l2']
                    
                    mean_month = df_month['point_val'].mean() if not df_month.empty else None
                    sigma_month = df_month['point_val'].std() if not df_month.empty else None
                    mean_last_month = df_last_month['point_val'].mean() if not df_last_month.empty else None
                    sigma_last_month = df_last_month['point_val'].std() if not df_last_month.empty else None
                    mean_last2_month = df_last2_month['point_val'].mean() if not df_last2_month.empty else None
                    sigma_last2_month = df_last2_month['point_val'].std() if not df_last2_month.empty else None
                    mean_all = df_all['point_val'].mean() if not df_all.empty else None
                    sigma_all = df_all['point_val'].std() if not df_all.empty else None
                    print_mean_sigma(df_month, 'Current', group_name, chart_name)
                    print_mean_sigma(df_last_month, 'L1', group_name, chart_name)
                    print_mean_sigma(df_last2_month, 'L2', group_name, chart_name)
                    print_mean_sigma(df_all, 'All', group_name, chart_name)
            # --- 新增：用與 UI 完全一致的方式繪製圖表並存成圖片 ---
            # 計算 K 參數
            kval = None
            try:
                epsilon = 1e-9
                if target is not None and usl is not None and lsl is not None:
                    mean_val = None
                    plot_df = self._prepare_cpk_dataframe(self.raw_charts_dict.get(key))
                    if self.period_mode == PERIOD_MODE_WEEKLY:
                        period_frames = self._weekly_period_frames(self.raw_charts_dict.get(key))
                        if period_frames is not None and not period_frames['current'].empty:
                            mean_val = period_frames['current']['point_val'].mean()
                    elif plot_df is not None and not plot_df.empty:
                        mean_val = plot_df['point_val'].mean()
                    # 檢查 USL-LSL 是否過小（接近0）
                    if abs(usl - lsl) < epsilon:
                        kval = None  # 規格範圍過小，無法計算 K
                    else:
                        rng = (usl - lsl) / 2
                        if mean_val is not None and target is not None:
                            kval = abs(mean_val - target) / rng
            except Exception:
                kval = None
            import tempfile
            tmp_img = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
            tmp_img.close()
            # 用 draw_spc_chart 的繪圖邏輯（x軸刻度與UI一致，點與點等距）
            from matplotlib.figure import Figure
            fig = Figure(figsize=(8, 5))
            ax = fig.add_subplot(111)
            characteristics = chart_info.get('Characteristics', '')
            ax.set_title(f"{group_name}@{chart_name}@{characteristics}", pad=18)
            ax.set_xlabel("")
            ax.set_ylabel("")
            plot_df = self._prepare_cpk_dataframe(self.raw_charts_dict.get(key))
            analysis_export_df = plot_df
            if plot_df is None or plot_df.empty:
                ax.text(0.5, 0.5, tr('no_data'), ha='center', va='center', transform=ax.transAxes)
            else:
                plot_df2 = plot_df.copy()
                # 日期過濾 (若有 point_time 欄位)
                if 'point_time' in plot_df2.columns:
                    try:
                        plot_df2['point_time'] = pd.to_datetime(plot_df2['point_time'])
                        plot_df2 = plot_df2.sort_values('point_time').reset_index(drop=True)
                        if self.period_mode == PERIOD_MODE_WEEKLY:
                            weekly_windows = build_weekly_cpk_windows(plot_df2['point_time'])
                            if weekly_windows is not None:
                                plot_df2 = filter_half_open_time_window(
                                    plot_df2, *weekly_windows['display']
                                ).reset_index(drop=True)
                    except Exception:
                        pass
                analysis_export_df = plot_df2
                y = plot_df2['point_val'].values
                # x軸等距模式（與UI一致）
                if self.data_mode == 'by_site' and 'point_time' in plot_df2.columns:
                    export_times = pd.Index(plot_df2['point_time'].drop_duplicates().sort_values())
                    export_positions = {time: position + 1 for position, time in enumerate(export_times)}
                    x = plot_df2['point_time'].map(export_positions).to_numpy()
                else:
                    export_times = pd.Index([])
                    x = range(1, len(y) + 1)
                # === 在圖上標示「當月/上月/上上月」區間 ===
                # --- 徹底修正：使用索引百分比來分配底色 ---
                if 'point_time' in plot_df2.columns and not plot_df2.empty:
                    try:
                        import matplotlib.transforms as mtransforms
                        n = len(export_times) if self.data_mode == 'by_site' and len(export_times) else len(plot_df2)
                        x_min, x_max = 0.5, n + 0.5
                        
                        # 取得數據的時間區間
                        times = (pd.to_datetime(export_times).to_numpy()
                                 if self.data_mode == 'by_site' and len(export_times)
                                 else pd.to_datetime(plot_df2['point_time']).to_numpy())
                        t_start, t_end = times.min(), times.max()
                        
                        # 根據模式定義時間界線
                        if self.period_mode == PERIOD_MODE_WEEKLY:
                            weekly_windows = build_weekly_cpk_windows(plot_df2['point_time'])
                            if weekly_windows is None:
                                raise ValueError("Weekly mode requires valid point_time data")
                            start_dt, end_dt = weekly_windows['display']
                            export_window_labels = ('W-2', 'W-1', 'Current')
                        elif self.is_custom_mode:
                            end_dt = pd.to_datetime(self.custom_end_date.toPyDate()) + pd.Timedelta(days=1) - pd.Timedelta(milliseconds=1)
                            start_dt = pd.to_datetime(self.custom_start_date.toPyDate())
                            export_window_labels = ('L2', 'L1', 'L0')
                        else:
                            end_dt = pd.Timestamp(t_end)
                            start_dt = end_dt - pd.DateOffset(months=3)
                            export_window_labels = ('L2', 'L1', 'L0')

                        # 1. 算出各時間界線對應的「浮點數索引」位置
                        def get_x_pos(target_t):
                            target_t = np.datetime64(target_t)
                            if target_t <= t_start: return x_min
                            if target_t >= t_end: return x_max
                            # 找到最接近的兩個點，進行線性插值，確保底色平滑銜接
                            idx = np.searchsorted(times, target_t)
                            return (idx) + 0.5

                        # 2. 定義三個區間的物理邊界點 (由右往左推)
                        total_delta = end_dt - start_dt
                        seg = total_delta / 3
                        
                        p3 = get_x_pos(end_dt)            # Current 結束 (最右)
                        p2 = get_x_pos(end_dt - seg)      # Current 開始 / L1 結束
                        p1 = get_x_pos(end_dt - 2 * seg)  # L1 開始 / L2 結束
                        p0 = get_x_pos(start_dt)          # L2 開始

                        # 強制讓 Current 延伸到最右邊界，解決懸空問題
                        p3 = x_max 

                        draw_windows = [
                            (p2, p3, export_window_labels[2], '#fee2e2'),
                            (p1, p2, export_window_labels[1], '#fef9c3'),
                            (p0, p1, export_window_labels[0], '#ede9fe'),
                        ]

                        text_trans = mtransforms.blended_transform_factory(ax.transData, ax.transAxes)
                        for xl, xr, lab, col in draw_windows:
                            if xr <= xl: continue
                            # 加入 linewidth=0 消除重疊處的深色條紋
                            ax.axvspan(xl, xr, color=col, alpha=0.25, zorder=0, linewidth=0)
                            ax.text((xl + xr) / 2, 1.04, lab, transform=text_trans, ha='center', va='top', 
                                    fontsize=9, color='#374151', alpha=0.9)
                            
                    except Exception as e:
                        print(f"[DEBUG] 底色繪製失敗: {e}")
                # 主數據線
                if self.data_mode == 'by_site' and 'site' in plot_df2.columns:
                    site_names = get_site_columns(self.raw_charts_dict.get(key))
                    export_palette = plt.get_cmap('tab20')
                    grouped = plot_df2.groupby('point_time', sort=True)['point_val'].agg(['min', 'max', 'median'])
                    grouped_x = [export_positions[time] for time in grouped.index]
                    ax.vlines(grouped_x, grouped['min'], grouped['max'], color='#94a3b8', alpha=0.32, linewidth=1)
                    ax.plot(grouped_x, grouped['median'], color='#0f172a', linewidth=1.7, alpha=0.78, label='Site median')
                    for site_index, site_name in enumerate(site_names):
                        site_df = plot_df2[plot_df2['site'] == site_name]
                        color = export_palette(site_index % 20)
                        site_x = site_df['point_time'].map(export_positions).to_numpy()
                        ax.plot(site_x, site_df['point_val'], color=color, linewidth=0.7, alpha=0.28)
                        ax.scatter(site_x, site_df['point_val'], color=color, s=25, alpha=0.82,
                                   edgecolors='white', linewidth=0.5, label=site_name, zorder=4)
                    ax.legend(loc='upper left', fontsize=7, ncol=min(6, max(2, len(site_names) // 3 + 1)))
                else:
                    ax.plot(x, y, linestyle='-', marker='o', color='#2563eb', markersize=5, linewidth=1.2, label='_nolegend_')
                usl = chart_info.get('USL', None)
                lsl = chart_info.get('LSL', None)
                target = None
                for key_t in ['Target', 'TARGET', 'TargetValue', '中心線', 'Center']:
                    if key_t in chart_info and pd.notna(chart_info[key_t]):
                        target = chart_info[key_t]
                        break
                # mean_val = float(np.mean(y)) if len(y) else None
                # 超規點
                if usl is not None:
                    ax.scatter([xi for xi, yi in zip(x, y) if yi > usl], [yi for yi in y if yi > usl], color='#dc2626', s=36, zorder=5, label='_nolegend_')
                if lsl is not None:
                    ax.scatter([xi for xi, yi in zip(x, y) if yi < lsl], [yi for yi in y if yi < lsl], color='#dc2626', marker='s', s=36, zorder=5, label='_nolegend_')
                # Y軸範圍（納入 USL/LSL/Target/Mean）
                extra_vals = [v for v in [usl, lsl, target, mean_val]
                              if v is not None and not (isinstance(v, float) and np.isnan(v))]
                if len(y) > 0:
                    ymin_sel = float(np.min(y))
                    ymax_sel = float(np.max(y))
                else:
                    ymin_sel, ymax_sel = (0.0, 1.0)
                if extra_vals:
                    ymin_sel = min(ymin_sel, min(extra_vals))
                    ymax_sel = max(ymax_sel, max(extra_vals))
                rng = ymax_sel - ymin_sel
                margin = 0.05 * rng if rng > 0 else 1.0
                ax.set_ylim(ymin_sel - margin, ymax_sel + margin)
                # 畫短水平線，文字貼右
                from matplotlib import transforms as mtransforms
                trans = mtransforms.blended_transform_factory(ax.transAxes, ax.transData)
                def segment_with_label(val, name, color, va='center'):
                    if val is None or (isinstance(val, float) and np.isnan(val)):
                        return
                    x0, x1 = 0.0, 0.965
                    ax.plot([x0, x1], [val, val], transform=trans, color=color, linestyle='--', linewidth=1.1)
                    ax.text(x1, val, name, transform=trans, color=color, va=va, ha='left', fontsize=9)
                segment_with_label(usl, 'USL', '#ef4444', va='center')
                segment_with_label(lsl, 'LSL', '#ef4444', va='center')
                segment_with_label(target, 'Target', '#f59e0b', va='center')
                # segment_with_label(mean_val, 'Mean', '#16a34a', va='center')
                # x軸刻度（等距模式顯示日期）
                if self.data_mode == 'by_site' and len(export_times):
                    total = len(export_times)
                    step = max(1, total // 8)
                    tick_indices = list(range(0, total, step))
                    if tick_indices[-1] != total - 1:
                        tick_indices.append(total - 1)
                    ax.set_xticks([index + 1 for index in tick_indices])
                    ax.set_xticklabels([export_times[index].strftime('%Y-%m-%d') for index in tick_indices], rotation=90, ha='center', fontsize=8)
                elif 'point_time' in plot_df2.columns and not plot_df2.empty:
                    times = plot_df2['point_time'].tolist()
                    total = len(times)
                    if total <= 12:
                        tick_idx = list(range(1, total + 1))
                    else:
                        step = max(1, total // 8)
                        tick_idx = list(range(1, total + 1, step))
                        if tick_idx[-1] != total:
                            tick_idx.append(total)
                    labels = [times[i-1].strftime('%Y-%m-%d') for i in tick_idx]
                    ax.set_xticks(tick_idx)
                    ax.set_xticklabels(labels, rotation=90, ha='center', fontsize=8)
                ax.grid(True, linestyle=':', linewidth=0.6, alpha=0.5)
            fig.tight_layout()
            fig.savefig(tmp_img.name)
            chart_images.append(tmp_img.name)
            
            # 生成子圖 1: Tool Variation Comparison
            tmp_img_sub2 = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
            tmp_img_sub2.close()
            self._generate_tool_comparison_chart(analysis_export_df, tmp_img_sub2.name)
            chart_images.append(tmp_img_sub2.name)
            
            # 生成子圖 2: By Tool/Site Boxplot
            tmp_img_sub3 = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
            tmp_img_sub3.close()
            self._generate_by_tool_boxplot_chart(analysis_export_df, tmp_img_sub3.name)
            chart_images.append(tmp_img_sub3.name)
            
            # 釋放記憶體：清除並關閉圖形對象
            fig.clear()
            plt.close(fig)
            del fig, ax
            rows.append({
                'ChartImage': '',  # 主圖佔位
                'SubChart1': '',  # 子圖1佔位
                'SubChart2': '',  # 子圖2佔位
                'ChartKey': f"{group_name}@{chart_name}@{characteristics}",
                'DataMode': 'By Site' if self.data_mode == 'by_site' else 'Point Value',
                'PeriodMode': 'Weekly 7 Days' if self.period_mode == PERIOD_MODE_WEEKLY else 'Equal Thirds',
                'AnchorDate': anchor_date.date().isoformat() if isinstance(anchor_date, pd.Timestamp) else None,
                'GroupName': group_name,
                'ChartName': chart_name,
                'Characteristics': characteristics,
                'USL': usl,
                'LSL': lsl,
                'Target': target,
                'K(%)': kval,
                'Cpk_Current': cpk,
                'Cpk_L1': cpk_last_month,
                'Cpk_L2': cpk_last2_month,
                'Custom_Cpk': custom_cpk,
                'R1(%)': r1,
                'R2(%)': r2,
                'Mean_Current': mean_month,
                'Sigma_CurrentMonth': sigma_month,
                'Mean_LastMonth': mean_last_month,
                'Sigma_LastMonth': sigma_last_month,
                'Mean_Last2Month': mean_last2_month,
                'Sigma_Last2Month': sigma_last2_month,
                'Mean_All': mean_all,
                'Sigma_All': sigma_all
            })
        
        # 完成進度
        progress.setValue(total_charts)
        progress.close()
        
        df = pd.DataFrame(rows)
        path, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Download Chart Information Excel", "cpk_analysis_report.xlsx", "Excel Files (*.xlsx)")
        if path:
            try:
                import xlsxwriter
                # 欄位順序：三張圖片 + 其他欄位
                columns = ['ChartImage', 'SubChart1', 'SubChart2'] + [c for c in df.columns if c not in ['ChartImage', 'SubChart1', 'SubChart2']]
                workbook = xlsxwriter.Workbook(path)
                worksheet = workbook.add_worksheet()
                # 設定欄寬（前三欄放圖片，每欄設寬 40，ChartKey 設寬 40，其他 18）
                worksheet.set_column(0, 2, 40)  # 三張圖片的欄位
                for i in range(3, len(columns)):
                    if columns[i] == 'ChartKey':
                        worksheet.set_column(i, i, 40)
                    else:
                        worksheet.set_column(i, i, 18)
                # 標題粗體
                bold = workbook.add_format({'bold': True, 'align': 'center', 'valign': 'vcenter'})
                cell_format = workbook.add_format({'align': 'center', 'valign': 'vcenter'})
                percentage_format = workbook.add_format({
                    'align': 'center',
                    'valign': 'vcenter',
                    'num_format': '0.0%',
                })
                for col_idx, col_name in enumerate(columns):
                    worksheet.write(0, col_idx, col_name, bold)
                
                # 寫入資料 & 插入圖片
                # 主圖尺寸 (15x2 inch, 100 dpi) -> 1500x200 px
                # 子圖尺寸 (4x4 inch, 100 dpi) -> 400x400 px
                main_img_width_px = 1500
                main_img_height_px = 200
                sub_img_width_px = 400
                sub_img_height_px = 400
                
                # Excel 單位：欄寬用字元寬度（96 DPI 下，1 字元 ≈ 7 px），列高用點 (1 點 = 1.333 px)
                # 目標顯示尺寸（像素）- 稍微加大以改善視覺效果
                target_main_width = 500   # 主圖目標顯示寬度（像素）
                target_main_height = 50  # 主圖目標顯示高度（像素）
                target_sub_width = 300    # 子圖目標顯示寬度（像素）
                target_sub_height = 150   # 子圖目標顯示高度（像素）
                
                # 計算縮放比例
                main_x_scale = target_main_width / main_img_width_px
                main_y_scale = target_main_height / main_img_height_px
                sub_x_scale = target_sub_width / sub_img_width_px
                sub_y_scale = target_sub_height / sub_img_height_px
                
                # 設定欄寬（字元單位）- 根據目標像素寬度調整
                # 主圖 300px ≈ 43 字元，加大到 45 避免邊緣被切
                # 子圖 150px ≈ 21 字元，設為 22
                main_col_width = 45  # 主圖欄位寬度
                sub_col_width = 45  # 子圖欄位寬度
                
                worksheet.set_column(0, 0, main_col_width)  # 主圖欄
                worksheet.set_column(1, 1, sub_col_width)   # 子圖1欄
                worksheet.set_column(2, 2, sub_col_width)   # 子圖2欄
                
                for row_idx, row in enumerate(df.to_dict('records')):
                    # 插入三張圖片：主圖、子圖1、子圖2 
                    img_idx = row_idx * 3  # 每個 row 對應 3 張圖
                    main_img = chart_images[img_idx]
                    sub1_img = chart_images[img_idx + 1]
                    sub2_img = chart_images[img_idx + 2]
                    
                    # 設定列高（點數）
                    # 1 點 = 1.333 像素，所以像素高度 * 0.75 = 點數
                    # 加 15 點作為上下留白，避免圖片頂到格線
                    max_img_height = max(target_main_height, target_sub_height)
                    row_height_pts = (max_img_height * 0.75) + 15
                    worksheet.set_row(row_idx+1, row_height_pts)
                    
                    # 圖片偏移量（像素）
                    # x_offset: 向右偏移，避免緊貼左邊界
                    # y_offset: 向下偏移，避免頂到上方格線
                    main_x_offset = 10
                    main_y_offset = 8
                    sub_x_offset = 10
                    sub_y_offset = 8
                    
                    # 主圖 (object_position=2: 移動並隨儲存格調整大小)
                    worksheet.insert_image(row_idx+1, 0, main_img, {
                        'x_scale': main_x_scale,
                        'y_scale': main_y_scale,
                        'object_position': 2,
                        'x_offset': main_x_offset,
                        'y_offset': main_y_offset
                    })
                    
                    # 子圖1
                    worksheet.insert_image(row_idx+1, 1, sub1_img, {
                        'x_scale': sub_x_scale,
                        'y_scale': sub_y_scale,
                        'object_position': 2,
                        'x_offset': sub_x_offset,
                        'y_offset': sub_y_offset
                    })
                    
                    # 子圖2
                    worksheet.insert_image(row_idx+1, 2, sub2_img, {
                        'x_scale': sub_x_scale,
                        'y_scale': sub_y_scale,
                        'object_position': 2,
                        'x_offset': sub_x_offset,
                        'y_offset': sub_y_offset
                    })
                    
                    # 其他欄位（置中）
                    for col_idx, col_name in enumerate(columns[3:], 3):  # 從第4欄開始（前3欄是圖片）
                        val = row.get(col_name, '')
                        # 修正 NaN/Inf/None 問題
                        import math
                        if val is None:
                            val = 'N/A'
                        elif isinstance(val, float):
                            if math.isnan(val) or math.isinf(val):
                                val = 'N/A'
                        if col_name in {'K(%)', 'R1(%)', 'R2(%)'}:
                            if isinstance(val, (int, float, np.number)):
                                excel_value = float(val)
                                if col_name in {'R1(%)', 'R2(%)'}:
                                    excel_value /= 100.0
                                worksheet.write_number(
                                    row_idx + 1, col_idx, excel_value, percentage_format,
                                )
                            else:
                                worksheet.write(
                                    row_idx + 1, col_idx, val, percentage_format,
                                )
                        else:
                            worksheet.write(row_idx+1, col_idx, val, cell_format)
                workbook.close()
                QtWidgets.QMessageBox.information(self, tr('export_successful'), f"{tr('export_successful_msg')} {path}")
            except Exception as e:
                QtWidgets.QMessageBox.critical(self, tr('export_failed'), f"{tr('export_failed_msg')} {e}")
            finally:
                # 清理臨時圖片檔案
                import os
                for img_path in chart_images:
                    try:
                        if os.path.exists(img_path):
                            os.unlink(img_path)
                    except Exception as cleanup_err:
                        print(f"[WARN] 清理臨時圖片失敗: {img_path}, {cleanup_err}")

    def _generate_tool_comparison_chart(self, df, output_path):
        """生成 Tool Variation Comparison 子圖並儲存"""
        import scipy.stats as stats
        from matplotlib.figure import Figure
        import matplotlib.pyplot as plt
        
        fig = Figure(figsize=(4, 4))
        ax = fig.add_subplot(111)
        
        if df is None or df.empty:
            ax.text(0.5, 0.5, "No Data", ha='center', va='center')
            fig.savefig(output_path)
            plt.close(fig)
            return
        
        # 自動偵測 Tool 欄位
        tool_col = next((c for c in ['site', 'Matching', 'ByTool', 'tool_id', 'Tool', '機台'] if c in df.columns), None)
        
        if tool_col:
            df_plot = df.copy()
            df_plot['point_val'] = pd.to_numeric(df_plot['point_val'], errors='coerce')
            df_plot = df_plot.dropna(subset=['point_val'])
            df_plot = df_plot[pd.notna(df_plot[tool_col])].copy()
            
            if not df_plot.empty:
                tools = sorted(df_plot[tool_col].unique(), key=analysis_group_sort_key)
                color_cycle = ['#2563eb', '#dc2626', '#16a34a', '#f59e0b', '#7c3aed', '#0891b2']
                tool_colors = {t: color_cycle[i % len(color_cycle)] for i, t in enumerate(tools)}
                
                ax.set_title("Tool Variation Comparison", fontsize=10, fontweight='bold', pad=10)
                ax.set_ylabel("Measured Value", fontsize=8)
                
                group_width = 10 
                gap = 5
                for i, t in enumerate(tools):
                    subset = df_plot[df_plot[tool_col] == t]
                    if 'point_time' in subset.columns:
                        subset = subset.sort_values('point_time').reset_index(drop=True)
                    else:
                        subset = subset.reset_index(drop=True)
                        
                    start_x = i * (group_width + gap)
                    x_internal = start_x + subset.index
                    color = tool_colors[t]
                    
                    ax.plot(x_internal, subset['point_val'], color=color, alpha=0.3, linewidth=1, zorder=2, label='_nolegend_')
                    ax.scatter(x_internal, subset['point_val'], color=color, s=20, alpha=0.7, zorder=3, edgecolors='white', linewidth=0.5, label=str(t))
                
                ax.set_xticks([])
                ax.grid(True, axis='y', linestyle=':', alpha=0.4)
                ax.tick_params(labelsize=8)
                ax.legend(fontsize=7, loc='upper left', frameon=True, ncol=4, framealpha=0.9, edgecolor='#d1d5db')
            else:
                ax.text(0.5, 0.5, "No Tool Info", ha='center', va='center')
        else:
            ax.text(0.5, 0.5, "No Tool Column", ha='center', va='center')
        
        fig.subplots_adjust(left=0.18, bottom=0.22, right=0.95, top=0.85)
        fig.savefig(output_path)
        plt.close(fig)

    def _generate_by_tool_boxplot_chart(self, df, output_path):
        """Generate the export version of the By Tool/Site boxplot."""
        from matplotlib.figure import Figure
        import matplotlib.pyplot as plt
        
        fig = Figure(figsize=(4, 4))
        ax = fig.add_subplot(111)
        
        if df is None or df.empty:
            ax.text(0.5, 0.5, "No Data", ha='center', va='center')
            fig.savefig(output_path)
            plt.close(fig)
            return
        
        # 自動偵測 Tool 欄位
        tool_col = next((c for c in ['Matching', 'ByTool', 'tool_id', 'Tool', '機台', 'site'] if c in df.columns), None)
        category_name = 'Site' if tool_col == 'site' else 'Tool'
        
        if tool_col:
            df_plot = df.copy()
            df_plot['point_val'] = pd.to_numeric(df_plot['point_val'], errors='coerce')
            df_plot = df_plot.dropna(subset=['point_val'])
            df_plot = df_plot[pd.notna(df_plot[tool_col])].copy()
            
            if not df_plot.empty:
                tools = sorted(df_plot[tool_col].unique(), key=analysis_group_sort_key)
                color_cycle = ['#2563eb', '#dc2626', '#16a34a', '#f59e0b', '#7c3aed', '#0891b2']
                data_to_plot = [df_plot[df_plot[tool_col] == tool]['point_val'].values for tool in tools]
                boxplot = ax.boxplot(
                    data_to_plot,
                    labels=[str(tool) for tool in tools],
                    patch_artist=True,
                    widths=0.58,
                    showfliers=True,
                    showmeans=True,
                    medianprops={'color': 'white', 'linewidth': 1.6},
                    meanprops={
                        'marker': 'D', 'markerfacecolor': '#111827',
                        'markeredgecolor': 'white', 'markersize': 4,
                    },
                    flierprops={
                        'marker': 'o', 'markerfacecolor': '#ef4444',
                        'markeredgecolor': 'none', 'markersize': 3, 'alpha': 0.55,
                    },
                )
                for index, box in enumerate(boxplot['boxes']):
                    box.set(facecolor=color_cycle[index % len(color_cycle)], alpha=0.72)
                ax.set_title(f"By {category_name} Boxplot", fontsize=10, fontweight='bold', pad=10)
                ax.grid(True, axis='y', linestyle=':', alpha=0.5)
                fit_analysis_category_labels(ax, len(tools))
            else:
                ax.text(0.5, 0.5, "No Tool Info", ha='center', va='center')
        else:
            ax.text(0.5, 0.5, "No Tool Column", ha='center', va='center')
        
        fig.subplots_adjust(left=0.18, bottom=0.22, right=0.95, top=0.85)
        fig.savefig(output_path)
        plt.close(fig)

    # === File Loading ===
    def load_csv(self):
        path, _ = QtWidgets.QFileDialog.getOpenFileName(self, "Select CSV File", "", "CSV Files (*.csv)")
        if path:
            try:
                self.data = pd.read_csv(path)
                self.file_label.setText(f"Loaded: {os.path.basename(path)}")
            except Exception as e:
                QtWidgets.QMessageBox.critical(self, "Error", f"Loading failed: {e}")
                self.file_label.setText("Loading failed")
            self.recalculate()

    # === 重新計算 ===
    def recalculate(self):
        from translations import tr
        print("[DEBUG] recalculate called")
        
        # 1. 設定路徑
        chart_excel_path = self.chart_excel_path
        
        # 2. 載入 Excel 
        try:
            self.all_charts_info = oob_module.load_chart_information(chart_excel_path)
            if self.all_charts_info is None or self.all_charts_info.empty:
                raise ValueError("Excel 返回內容為空或無法讀取")
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Error", f"無法讀取 Chart 設定檔: {e}")
            return

        # --- 新增：進度條初始化 ---
        self.all_charts_info = filter_chart_info_for_analysis(self, self.all_charts_info)
        if self.all_charts_info.empty:
            warn_if_no_analysis_selection(self)
            return

        total_charts = len(self.all_charts_info)
        progress = QtWidgets.QProgressDialog(tr('running_analysis'), tr('cancel'), 0, total_charts, self)
        progress.setWindowTitle(tr('processing'))
        progress.setWindowModality(QtCore.Qt.WindowModality.WindowModal)
        progress.setMinimumDuration(0)  # 立即顯示
        progress.setValue(0)

        # 3. 更新下拉選單
        self.chart_combo.blockSignals(True)
        self.chart_combo.clear()
        for _, info in self.all_charts_info.iterrows():
            self.chart_combo.addItem(f"{info['GroupName']} - {info['ChartName']}")
        self.chart_combo.blockSignals(False)

        # 4. 重置內部資料狀態
        self.raw_charts_dict = {}
        self.cpk_results = {}
        self.chart_date_states = {}

        # 5. 載入所有圖表的 raw data 並計算初始 Cpk
        raw_data_dir = self.raw_data_dir
        
        for idx, (_, chart_info) in enumerate(self.all_charts_info.iterrows()):
            # --- 新增：更新進度條數值與文字 ---
            if progress.wasCanceled():
                break
            
            g_name = str(chart_info['GroupName'])
            c_name = str(chart_info['ChartName'])
            progress.setLabelText(f"{tr('loading_data')}: {g_name} - {c_name}")
            progress.setValue(idx)
            # 強制 UI 刷新，避免畫面卡死
            QtWidgets.QApplication.processEvents()

            raw_path = oob_module.find_matching_file(raw_data_dir, g_name, c_name)
            if raw_path and os.path.exists(raw_path):
                try:
                    raw_df = pd.read_csv(raw_path)
                    self.raw_charts_dict[(g_name, c_name)] = raw_df
                    cpk_df = self._prepare_cpk_dataframe(raw_df)
                    quick_cpk = calculate_cpk(cpk_df, chart_info)['Cpk'] if not cpk_df.empty else None
                    self.cpk_results[(g_name, c_name)] = {'Cpk': quick_cpk}
                    self.chart_date_states[(g_name, c_name)] = {'custom': False, 'start': None, 'end': None}
                except Exception as e:
                    self.raw_charts_dict[(g_name, c_name)] = None
                    self.cpk_results[(g_name, c_name)] = {'Cpk': None}
                    print(f"[ERROR] raw chart 載入失敗 {g_name}/{c_name}: {e}")
            else:
                self.raw_charts_dict[(g_name, c_name)] = None
                self.cpk_results[(g_name, c_name)] = {'Cpk': None}

        # --- 新增：完成進度條 ---
        progress.setValue(total_charts)
        progress.close()

        # 6. 自動觸發第一張圖表的分析
        if self.chart_combo.count() > 0:
            self.chart_combo.setCurrentIndex(0)
            self.update_cpk_labels()

    def apply_theme(self, mode: str = "light"):
        if mode == "light":
            self.setStyleSheet("""
            QWidget { background:#eef1f5; color:#222; font-family:'Microsoft YaHei'; font-size:13px; }
            QComboBox, QDateEdit { background:#ffffff; border:1px solid #c5ccd4; padding:4px 8px; border-radius:7px; }
            QComboBox:hover, QDateEdit:hover { border:1px solid #98a3af; }
            QPushButton { background:#2563eb; color:#fff; border:none; padding:7px 18px; border-radius:8px; font-weight:600; }
            QPushButton:hover { background:#1d4fd8; }
            QPushButton:pressed { background:#163fae; }
            QFrame#metricCard, QFrame#metricCard * { background:#ffffff !important; }
            QFrame#metricCard { border:1px solid #d8dde2; border-radius:16px; }
            QLabel#metricTitle { font-size:11px; font-weight:600; color:#6c7681; letter-spacing:1px; }
            QLabel#metricValue { font-size:30px; font-weight:700; color:#111827; }
            QFrame#metricCard:hover { border:1px solid #aeb5bb; }
            QFrame#chartFrame { background:#ffffff; border:1px solid #d2d7dc; border-radius:22px; }
            QLabel#sectionTitle { font-size:15px; font-weight:600; color:#1f2937; background:transparent; }
            QLabel#plainLabel { font-size:13px; font-weight:600; color:#1f2937; background:transparent; }
            """)
        for meta in self.metric_cards.values():
            if meta["frame"].graphicsEffect() is None:
                eff = QtWidgets.QGraphicsDropShadowEffect(self)
                eff.setBlurRadius(18)
                eff.setOffset(0, 4)
                eff.setColor(QtGui.QColor(0, 0, 0, 26))
                meta["frame"].setGraphicsEffect(eff)
        if self.chart_frame.graphicsEffect() is None:
            eff2 = QtWidgets.QGraphicsDropShadowEffect(self)
            eff2.setBlurRadius(28)
            eff2.setOffset(0, 5)
            eff2.setColor(QtGui.QColor(0, 0, 0, 30))
            self.chart_frame.setGraphicsEffect(eff2)

    # ==== 重複定義刪除 (上方已有 recalculate) ====

    # (duplicate apply_theme & recalculate removed)

    def _apply_card_status(self, key: str, status: str):
        # 不再改變邊框顏色，保持固定樣式
        return

    def update_cpk_labels(self):
        """選擇 chart 時：若該 chart 尚未自訂日期 -> 自動用最新往回三個月"""
        self._update_data_mode_status()
        idx = self.chart_combo.currentIndex()
        for key, comp in self.metric_cards.items():
            comp["value_label"].setText("-")
        
        # idx=-1 或無效索引時不處理
        if idx < 0 or self.all_charts_info is None or idx >= len(self.all_charts_info):
            self.figure.clear()
            ax = self.figure.add_subplot(111)
            ax.set_title("SPC Control Chart (Not Selected)")
            self.canvas.draw()
            return
            
        # chart_combo 的索引直接對應 DataFrame 索引
        chart_info = self.all_charts_info.iloc[idx]
        group_name = str(chart_info['GroupName'])
        chart_name = str(chart_info['ChartName'])
        key = (group_name, chart_name)
        raw_df = self.raw_charts_dict.get(key)
        
        state = self.chart_date_states.get(key)
        if state is None:
            state = {'custom': False, 'start': None, 'end': None}
            self.chart_date_states[key] = state

        # --- 修正點：移除對 self.start_date / self.end_date 的呼叫 ---
        if (not state['custom']) and raw_df is not None and not raw_df.empty:
            try:
                tmp = raw_df.copy()
                tmp['point_time'] = pd.to_datetime(tmp['point_time'], errors='coerce')
                tmp = tmp.dropna(subset=['point_time'])
                if not tmp.empty:
                    latest = tmp['point_time'].max()
                    start_candidate = latest - pd.DateOffset(months=3)
                    
                    # 直接更新狀態變數，主視窗不需要去 setDate 給不存在的 widget
                    state['start'] = start_candidate.date()
                    state['end'] = latest.date()
                    
                    # 同步更新主視窗保存的預設日期
                    self.custom_start_date = QtCore.QDate(start_candidate.year, start_candidate.month, start_candidate.day)
                    self.custom_end_date = QtCore.QDate(latest.year, latest.month, latest.day)
            except Exception as e:
                print(f"[WARN] 自動日期設定失敗: {e}")

        # 執行繪圖與計算
        self._update_current_chart_dynamic(chart_info)

    # === Cpk 動態計算 - 重構支持兩種模式 ===
    def _weekly_period_frames(self, raw_df: pd.DataFrame):
        return prepare_weekly_period_frames(raw_df, self.data_mode)

    def _compute_cpk_weekly_windows(self, raw_df: pd.DataFrame, chart_info: pd.Series):
        return calculate_weekly_cpk_results(raw_df, self.data_mode, chart_info)

    def _compute_cpk_equal_duration_windows(self, raw_df: pd.DataFrame, chart_info: pd.Series, start_time: pd.Timestamp, end_time: pd.Timestamp):
        """根據指定區間，將其平分為三段：L2, L1, Current"""
        result = {'Cpk': None, 'Cpk_last_month': None, 'Cpk_last2_month': None}
        
        if raw_df is None or raw_df.empty:
            return result
        
        df = raw_df.copy()
        df['point_time'] = pd.to_datetime(df['point_time'])
        
        # --- 關鍵修正：平分總時長 ---
        total_range = end_time - start_time
        duration_segment = total_range / 3  # 每一小格佔 1/3 時長
        
        # 重新定義三個等長區間
        # [Start] --(L2)-- [Start+1/3] --(L1)-- [Start+2/3] --(Current)-- [End]
        curr_start, curr_end = end_time - duration_segment, end_time
        l1_start, l1_end     = curr_start - duration_segment, curr_start
        l2_start, l2_end     = l1_start - duration_segment, l1_start
        
        # 篩選數據
        mask_curr = (df['point_time'] >= curr_start) & (df['point_time'] <= curr_end)
        mask_l1   = (df['point_time'] >= l1_start)   & (df['point_time'] < l1_end)
        mask_l2   = (df['point_time'] >= l2_start)   & (df['point_time'] < l2_end)
        
        # 分段計算 Cpk
        if mask_curr.any():
            cpk_df = self._prepare_cpk_dataframe(df[mask_curr])
            result['Cpk'] = calculate_cpk(cpk_df, chart_info)['Cpk'] if not cpk_df.empty else None
        if mask_l1.any():
            cpk_df = self._prepare_cpk_dataframe(df[mask_l1])
            result['Cpk_last_month'] = calculate_cpk(cpk_df, chart_info)['Cpk'] if not cpk_df.empty else None
        if mask_l2.any():
            cpk_df = self._prepare_cpk_dataframe(df[mask_l2])
            result['Cpk_last2_month'] = calculate_cpk(cpk_df, chart_info)['Cpk'] if not cpk_df.empty else None
            
        return result

    def _recompute_cpk_for_chart(self, chart_info: pd.Series):
        """根據當前模式重新計算 Cpk"""
        group_name = str(chart_info['GroupName'])
        chart_name = str(chart_info['ChartName'])
        raw_df = self.raw_charts_dict.get((group_name, chart_name))
        
        if raw_df is None or raw_df.empty:
            return {'Cpk': None, 'Cpk_last_month': None, 'Cpk_last2_month': None}

        if self.period_mode == PERIOD_MODE_WEEKLY:
            return self._compute_cpk_weekly_windows(raw_df, chart_info)
        
        if 'point_time' not in raw_df.columns:
            cpk_df = self._prepare_cpk_dataframe(raw_df)
            cpk = calculate_cpk(cpk_df, chart_info)['Cpk'] if not cpk_df.empty else None
            return {'Cpk': cpk, 'Cpk_last_month': None, 'Cpk_last2_month': None}
        
        raw_df_local = raw_df.copy()
        raw_df_local['point_time'] = pd.to_datetime(raw_df_local['point_time'])
        
        if self.is_custom_mode:
            # 自訂模式：使用指定的起始和結束時間
            start_time = pd.to_datetime(self.custom_start_date.toPyDate())
            end_time = pd.to_datetime(self.custom_end_date.toPyDate()) + pd.Timedelta(days=1) - pd.Timedelta(milliseconds=1)
        else:
            # 自動偵測模式：找最新時間點，往回推 3 個月
            latest = raw_df_local['point_time'].max()
            end_time = latest
            start_time = end_time - pd.DateOffset(months=3)
        
        return self._compute_cpk_equal_duration_windows(raw_df_local, chart_info, start_time, end_time)

    def _update_current_chart_dynamic(self, chart_info: pd.Series):
        group_name = str(chart_info['GroupName'])
        chart_name = str(chart_info['ChartName'])
        
        # 定義卡片更新函數（放在開頭以避免未定義錯誤）
        def set_card(key, value, is_percent=False):
            comp = self.metric_cards[key]
            if value is None:
                comp['value_label'].setText('-')
            else:
                comp['value_label'].setText(f"{value:.1f}%" if is_percent else f"{value:.3f}")
        
        raw_df = self.raw_charts_dict.get((group_name, chart_name))
        
        # 檢查數據有效性
        if raw_df is None or raw_df.empty:
            # 無數據，所有指標設為空
            for key in ['kval', 'cpk', 'l1', 'l2', 'custom', 'r1', 'r2']:
                set_card(key, None)
            self.draw_spc_chart(group_name, chart_name, chart_info)
            return
        
        # 根據當前模式計算 Cpk
        cpk_res = self._recompute_cpk_for_chart(chart_info)
        
        # 計算全部資料 Cpk (Long-term Cpk)
        all_cpk_df = self._prepare_cpk_dataframe(raw_df)
        all_data_cpk = calculate_cpk(all_cpk_df, chart_info)['Cpk'] if not all_cpk_df.empty else None
        
        # 計算 K 參數
        kval = None
        try:
            epsilon = 1e-9
            usl = chart_info.get('USL', None)
            lsl = chart_info.get('LSL', None)
            target = None
            for key_t in ['Target', 'TARGET', 'TargetValue', '中心線', 'Center']:
                if key_t in chart_info and pd.notna(chart_info[key_t]):
                    target = chart_info[key_t]
                    break
            
            mean_val = None
            metric_df = self._prepare_cpk_dataframe(raw_df)
            if raw_df is not None and not raw_df.empty:
                # 根據模式決定使用哪段數據的 mean
                if self.period_mode == PERIOD_MODE_WEEKLY:
                    period_frames = self._weekly_period_frames(raw_df)
                    if period_frames is not None and not period_frames['current'].empty:
                        mean_val = period_frames['current']['point_val'].mean()
                elif self.is_custom_mode:
                    # 自訂模式：使用指定區間的數據
                    start_time = pd.to_datetime(self.custom_start_date.toPyDate())
                    end_time = pd.to_datetime(self.custom_end_date.toPyDate()) + pd.Timedelta(days=1) - pd.Timedelta(milliseconds=1)
                    if 'point_time' in raw_df.columns:
                        filtered_df = metric_df[(pd.to_datetime(metric_df['point_time']) >= start_time) &
                                               (pd.to_datetime(metric_df['point_time']) <= end_time)]
                        if not filtered_df.empty:
                            mean_val = filtered_df['point_val'].mean()
                    else:
                        mean_val = metric_df['point_val'].mean()
                else:
                    # 自動模式：使用最近 3 個月的數據
                    if 'point_time' in raw_df.columns:
                        df_local = metric_df.copy()
                        df_local['point_time'] = pd.to_datetime(df_local['point_time'])
                        latest = df_local['point_time'].max()
                        start_time = latest - pd.DateOffset(months=3)
                        filtered_df = df_local[(df_local['point_time'] >= start_time) & (df_local['point_time'] <= latest)]
                        if not filtered_df.empty:
                            mean_val = filtered_df['point_val'].mean()
                    else:
                        mean_val = metric_df['point_val'].mean()
            
            # 檢查 USL-LSL 是否過小
            if usl is not None and lsl is not None:
                if abs(usl - lsl) < epsilon:
                    kval = None
                else:
                    rng = (usl - lsl) / 2
                    if mean_val is not None and target is not None:
                        kval = abs(mean_val - target) / rng
        except Exception:
            kval = None
        
        # 更新卡片
        set_card('kval', kval)
        set_card('cpk', cpk_res.get('Cpk'))
        set_card('l1', cpk_res.get('Cpk_last_month'))
        set_card('l2', cpk_res.get('Cpk_last2_month'))
        set_card('custom', all_data_cpk)
        
        # 計算衰退率
        cpk = cpk_res.get('Cpk')
        l1 = cpk_res.get('Cpk_last_month')
        l2 = cpk_res.get('Cpk_last2_month')
        
        r1, r2 = calculate_cpk_degradation_rates(cpk, l1, l2)
        
        set_card('r1', r1, is_percent=True)
        set_card('r2', r2, is_percent=True)
        
        # 依目前設定重畫圖
        self.draw_spc_chart(group_name, chart_name, chart_info)

    # === X 軸模式切換 ===
    def toggle_axis_mode(self):
        self.axis_mode = 'time' if self.axis_mode == 'index' else 'index'
        # 更新按鈕文字
        self.axis_mode_btn.setText('Equal Spacing' if self.axis_mode == 'time' else 'Time Axis')
        # 重新繪圖（若已選 chart）
        idx = self.chart_combo.currentIndex()
        if idx >= 0 and self.all_charts_info is not None:
            chart_info = self.all_charts_info.iloc[idx]
            group_name = str(chart_info['GroupName'])
            chart_name = str(chart_info['ChartName'])
            self.draw_spc_chart(group_name, chart_name, chart_info)

    def draw_spc_chart(self, group_name: str, chart_name: str, chart_info):
        try:
            raw_df = self.raw_charts_dict.get((group_name, chart_name))
            self.figure.clear()
            ax = self.figure.add_subplot(111)
            # 標題格式: [GroupName@ChartName@Characteristics]
            characteristics = chart_info.get('Characteristics', '')
            ax.set_title(f"{group_name}@{chart_name}@{characteristics}", pad=10)  # 減少 pad 以節省空間
            ax.set_xlabel("" if self.axis_mode == 'index' else "")
            # ax.set_ylabel("值")
            if raw_df is None or raw_df.empty:
                from translations import tr
                ax.text(0.5, 0.5, tr('no_data'), ha='center', va='center', transform=ax.transAxes)
                self.canvas.draw()
                return

            if self.data_mode == 'by_site':
                self._draw_by_site_chart(ax, raw_df, chart_info, group_name, chart_name)
                return
            
            plot_df = raw_df.copy()
            
            # 數據清理：先過濾掉非數字的 point_val
            plot_df['point_val'] = pd.to_numeric(plot_df['point_val'], errors='coerce')
            plot_df = plot_df.dropna(subset=['point_val'])
            
            # X 軸處理：確保時間排序
            if 'point_time' in plot_df.columns:
                try:
                    plot_df['point_time'] = pd.to_datetime(plot_df['point_time'], errors='coerce')
                    plot_df = plot_df.dropna(subset=['point_time'])
                    plot_df = plot_df.sort_values('point_time').reset_index(drop=True)
                    
                    # 同步指標計算區間：若為自動模式，只顯示最近 3 個月的數據
                    if self.period_mode == PERIOD_MODE_WEEKLY and not plot_df.empty:
                        weekly_windows = build_weekly_cpk_windows(plot_df['point_time'])
                        if weekly_windows is not None:
                            plot_df = filter_half_open_time_window(
                                plot_df, *weekly_windows['display']
                            ).reset_index(drop=True)
                    elif not self.is_custom_mode and not plot_df.empty:
                        latest = plot_df['point_time'].max()
                        three_months_ago = latest - pd.DateOffset(months=3)
                        plot_df = plot_df[plot_df['point_time'] >= three_months_ago].reset_index(drop=True)
                except Exception as e:
                    print(f"[WARN] 時間轉換失敗: {e}")
                    pass
            
            if plot_df.empty:
                from translations import tr
                ax.text(0.5, 0.5, tr('no_data'), ha='center', va='center', transform=ax.transAxes)
                self.canvas.draw()
                return
            
            # X 軸處理：
            y = plot_df['point_val'].values
            use_time_axis = False
            if self.axis_mode == 'time' and 'point_time' in plot_df.columns:
                try:
                    plot_df['point_time'] = pd.to_datetime(plot_df['point_time'])
                    plot_df = plot_df.sort_values('point_time')
                    x = plot_df['point_time'].values
                    use_time_axis = True
                except Exception:
                    x = range(1, len(y) + 1)
            else:
                # 等距模式：保持所有點等距，避免同時間戳疊在一起
                if 'point_time' in plot_df.columns:
                    try:
                        plot_df['point_time'] = pd.to_datetime(plot_df['point_time'])
                        plot_df = plot_df.sort_values('point_time').reset_index(drop=True)
                    except Exception:
                        pass
                x = range(1, len(y) + 1)

            # === 在圖上標示三個等長區間 (Curr, L1, L2) ===
            # --- 徹底修正：使用索引百分比來分配底色 ---
            if 'point_time' in plot_df.columns and not plot_df.empty:
                try:
                    # 確保所有 point_time 都是有效的 datetime
                    plot_df_times = plot_df[pd.notna(plot_df['point_time'])].copy()
                    if plot_df_times.empty:
                        raise ValueError("無有效時間數據")
                    import matplotlib.transforms as mtransforms
                    n = len(plot_df)
                    x_min, x_max = 0.5, n + 0.2
                    
                    # 取得數據的時間區間
                    times = pd.to_datetime(plot_df['point_time']).to_numpy()
                    t_start, t_end = times.min(), times.max()
                    
                    # 根據模式定義時間界線
                    if self.period_mode == PERIOD_MODE_WEEKLY:
                        weekly_windows = build_weekly_cpk_windows(plot_df['point_time'])
                        if weekly_windows is None:
                            raise ValueError("Weekly mode requires valid point_time data")
                        start_dt, end_dt = weekly_windows['display']
                        window_labels = ('W-2', 'W-1', 'Current')
                    elif self.is_custom_mode:
                        end_dt = pd.to_datetime(self.custom_end_date.toPyDate()) + pd.Timedelta(days=1) - pd.Timedelta(milliseconds=1)
                        start_dt = pd.to_datetime(self.custom_start_date.toPyDate())
                        window_labels = ('L2', 'L1', 'Current')
                    else:
                        end_dt = pd.Timestamp(t_end)
                        start_dt = end_dt - pd.DateOffset(months=3)
                        window_labels = ('L2', 'L1', 'Current')

                    # 1. 算出各時間界線對應的「浮點數索引」位置
                    def get_x_pos(target_t):
                        try:
                            # 確保 target_t 是 pandas Timestamp
                            if not isinstance(target_t, pd.Timestamp):
                                target_t = pd.Timestamp(target_t)
                            
                            # 轉為 numpy datetime64 進行比較
                            target_np = np.datetime64(target_t)
                            if target_np <= t_start: 
                                return x_min
                            if target_np >= t_end: 
                                return x_max
                            
                            # 找到最接近的索引位置
                            time_diff = np.abs((times - target_np).astype('timedelta64[s]').astype(float))
                            closest_idx = np.argmin(time_diff)
                            return closest_idx + 1  # 轉換為 1-based 索引
                        except Exception as e:
                            print(f"[WARN] get_x_pos 失敗 for {target_t}: {e}")
                            return x_min

                    # 2. 定義三個區間的物理邊界點 (由右往左推)
                    total_delta = end_dt - start_dt
                    seg = total_delta / 3
                    
                    # 確保時間計算正確
                    if total_delta.total_seconds() <= 0:
                        raise ValueError("時間區間無效")
                    
                    p3 = get_x_pos(end_dt)            # Current 結束 (最右)
                    p2 = get_x_pos(end_dt - seg)      # Current 開始 / L1 結束
                    p1 = get_x_pos(end_dt - 2 * seg)  # L1 開始 / L2 結束
                    p0 = get_x_pos(start_dt)          # L2 開始

                    # 強制讓 Current 延伸到最右邊界，解決懸空問題
                    p3 = x_max 

                    draw_windows = [
                        (p2, p3, window_labels[2], '#fee2e2'),
                        (p1, p2, window_labels[1], '#fef9c3'),
                        (p0, p1, window_labels[0], '#ede9fe'),
                    ]

                    text_trans = mtransforms.blended_transform_factory(ax.transData, ax.transAxes)
                    for xl, xr, lab, col in draw_windows:
                        # 確保區間有效且不是 NaN
                        if xl < xr and not np.isnan(xl) and not np.isnan(xr):
                            # 加入 linewidth=0 消除重疊處的深色條紋
                            ax.axvspan(xl, xr, color=col, alpha=0.2, zorder=0, linewidth=0)
                            mid_x = (xl + xr) / 2
                            if not np.isnan(mid_x):
                                ax.text(mid_x, 0.98, lab, transform=text_trans, ha='center', va='top', 
                                        fontsize=8, color='#374151', alpha=0.9)
                        
                except Exception as e:
                    print(f"[DEBUG] 底色繪製失敗: {e}")
            
            # 計算統計線
            usl = chart_info.get('USL', None)
            lsl = chart_info.get('LSL', None)
            target = None
            for key in ['Target', 'TARGET', 'TargetValue', '中心線', 'Center']:
                if key in chart_info and pd.notna(chart_info[key]):
                    target = chart_info[key]
                    break
            mean_val = float(np.mean(y)) if len(y) else None
            # 繪製點與線 (主數據線與超規點不加入 legend)
            # 找到原本 ax.plot 畫趨勢線的地方，將它設為底層 zorder
            ax.plot(x, y, linestyle='-', color='#d1d5db', linewidth=1, zorder=1) 

            # --- 新增：按 Tool 分色畫點（若無 Tool 則使用統一顏色）---
            tool_col = next((c for c in ['Matching', 'ByTool', 'tool_id', '機台'] if c in plot_df.columns), None)
            
            if tool_col and not plot_df[tool_col].isna().all():
                try:
                    # 過濾掉 NaN 和無效的 Tool 值
                    plot_df_with_tool = plot_df.copy()
                    plot_df_with_tool[tool_col] = plot_df_with_tool[tool_col].astype(str)
                    plot_df_tools = plot_df_with_tool[plot_df_with_tool[tool_col] != 'nan'].copy()
                    
                    if not plot_df_tools.empty:
                        tools = sorted(plot_df_tools[tool_col].unique())
                        colors = ['#2563eb', '#dc2626', '#16a34a', '#f59e0b', '#7c3aed']
                        for i, tool in enumerate(tools):
                            mask = plot_df_with_tool[tool_col] == tool
                            if mask.any():
                                x_masked = [x[j] for j in range(len(x)) if mask.iloc[j]]
                                y_masked = [y[j] for j in range(len(y)) if mask.iloc[j]]
                                if x_masked and y_masked:
                                    ax.scatter(x_masked, y_masked, 
                                               color=colors[i % len(colors)], label=str(tool), 
                                               s=35, zorder=3, edgecolors='white', linewidth=0.5)
                        if tools:  # 只有在有有效 Tool 時才顯示圖例
                            ax.legend(loc='upper left', fontsize=7, frameon=True, ncol=4, framealpha=0.9, edgecolor='#d1d5db')
                    else:
                        # 無有效 Tool 資訊：使用統一深藍色點
                        ax.scatter(x, y, color='#2563eb', s=35, zorder=3, edgecolors='white', linewidth=0.5)
                except Exception as e:
                    print(f"[WARN] 繪製 By Tool 點失敗: {e}")
                    # 發生錯誤時也使用統一顏色
                    ax.scatter(x, y, color='#2563eb', s=35, zorder=3, edgecolors='white', linewidth=0.5)
            else:
                # 無機台資訊：使用統一深藍色點（解決只有線沒有點的問題）
                ax.scatter(x, y, color='#2563eb', s=35, zorder=3, edgecolors='white', linewidth=0.5)
            # === Y 軸全域同步：統一計算包含數據、USL、LSL、Target 的範圍 ===
            all_relevant_vals = list(y)
            if usl is not None and not np.isnan(usl):
                all_relevant_vals.append(usl)
            if lsl is not None and not np.isnan(lsl):
                all_relevant_vals.append(lsl)
            if target is not None and not np.isnan(target):
                all_relevant_vals.append(target)
            
            if len(all_relevant_vals) > 0:
                y_min_global = min(all_relevant_vals)
                y_max_global = max(all_relevant_vals)
                y_rng = y_max_global - y_min_global
                margin = y_rng * 0.15 if y_rng > 0 else 1.0
                shared_ylim = (y_min_global - margin, y_max_global + margin)
            else:
                shared_ylim = (0.0, 1.0)
            
            ax.set_ylim(shared_ylim)
            
            # 標記超規點（繪製於統一 Y 軸範圍內）
            if usl is not None:
                ax.scatter([xi for xi, yi in zip(x, y) if yi > usl], [yi for yi in y if yi > usl], color='#dc2626', s=36, zorder=5, label='_nolegend_')
            if lsl is not None:
                ax.scatter([xi for xi, yi in zip(x, y) if yi < lsl], [yi for yi in y if yi < lsl], color='#dc2626', marker='s', s=36, zorder=5, label='_nolegend_')

            # 畫短水平線，並讓文字直接接在線的末端
            from matplotlib import transforms as mtransforms
            trans = mtransforms.blended_transform_factory(ax.transAxes, ax.transData)
            def segment_with_label(val, name, color, va='center'):
                if val is None or (isinstance(val, float) and np.isnan(val)):
                    return
                x0, x1 = 0.0, 0.965  # 線更長，文字更貼近右邊界
                ax.plot([x0, x1], [val, val], transform=trans, color=color, linestyle='--', linewidth=1.1)
                ax.text(x1, val, name, transform=trans, color=color, va=va, ha='left', fontsize=9)

            segment_with_label(usl, 'USL', '#ef4444', va='center')
            segment_with_label(lsl, 'LSL', '#ef4444', va='center')
            segment_with_label(target, 'Target', '#f59e0b', va='center')
            # segment_with_label(mean_val, 'Mean', '#16a34a', va='center')
            # 時間軸格式化
            if use_time_axis:
                try:
                    import matplotlib.dates as mdates
                    locator = mdates.AutoDateLocator(minticks=3, maxticks=8)
                    formatter = mdates.ConciseDateFormatter(locator)
                    ax.xaxis.set_major_locator(locator)
                    ax.xaxis.set_major_formatter(formatter)
                    for label in ax.get_xticklabels():
                        label.set_rotation(90)
                        label.set_ha('center')
                except Exception:
                    pass
            else:
                # 等距模式若有時間欄位，挑選部分刻度顯示對應日期字串
                if 'point_time' in plot_df.columns and not plot_df.empty:
                    times = plot_df['point_time'].tolist()
                    total = len(times)
                    # 減少標籤數量以避免水平顯示時重疊
                    if total <= 8:
                        tick_idx = list(range(1, total + 1))
                    else:
                        step = max(1, total // 6)  # 從 8 改為 6，顯示更少標籤
                        tick_idx = list(range(1, total + 1, step))
                        if tick_idx[-1] != total:
                            tick_idx.append(total)
                    labels = [times[i-1].strftime('%Y-%m-%d') for i in tick_idx]
                    ax.set_xticks(tick_idx)
                    # 改為水平顯示，左對齊以避免重疊
                    ax.set_xticklabels(labels, rotation=0, ha='center', fontsize=8)
            ax.grid(True, linestyle=':', linewidth=0.6, alpha=0.5)
            # 使用 subplots_adjust 手動控制邊距，讓圖表更往上頂
            self.figure.subplots_adjust(top=0.90, bottom=0.12, left=0.08, right=0.95)
            self.canvas.draw()
            
            # 繪製完成後呼叫子圖繪製（傳遞統一的 Y 軸範圍）
            self._draw_analysis_plots(plot_df, chart_info, shared_ylim)
        except Exception as e:
            # 發生任何錯誤時，顯示錯誤訊息而非閃退
            print(f"[ERROR] 繪製圖表時發生錯誤: {e}")
            from translations import tr
            self.figure.clear()
            ax = self.figure.add_subplot(111)
            ax.text(0.5, 0.5, f"{tr('chart_error')}\n{str(e)}", ha='center', va='center', transform=ax.transAxes, color='red')
            self.canvas.draw()

    def _draw_by_site_chart(self, ax, raw_df, chart_info, group_name, chart_name):
        """Draw pooled site measurements with all sites aligned at the same time position."""
        from translations import tr
        plot_df = self._prepare_cpk_dataframe(raw_df)
        if plot_df.empty:
            ax.text(
                0.5, 0.5, 'By Site requires columns named site1, site2, ... siteN',
                ha='center', va='center', transform=ax.transAxes, color='#dc2626', fontsize=11,
            )
            ax.set_title(f"{group_name}@{chart_name}@{chart_info.get('Characteristics', '')}", pad=10)
            self.canvas.draw()
            self._draw_analysis_plots(plot_df, chart_info, (0.0, 1.0))
            return

        if 'point_time' in plot_df.columns:
            plot_df = plot_df.sort_values(['point_time', 'site']).reset_index(drop=True)
            if self.period_mode == PERIOD_MODE_WEEKLY:
                weekly_windows = build_weekly_cpk_windows(plot_df['point_time'])
                if weekly_windows is None:
                    start_time = end_time = None
                else:
                    start_time, end_time = weekly_windows['display']
                window_styles = [('W-2', '#ede9fe'), ('W-1', '#fef9c3'), ('Current', '#fee2e2')]
            elif self.is_custom_mode:
                start_time = pd.to_datetime(self.custom_start_date.toPyDate())
                end_time = pd.to_datetime(self.custom_end_date.toPyDate()) + pd.Timedelta(days=1) - pd.Timedelta(milliseconds=1)
                window_styles = [('L2', '#ede9fe'), ('L1', '#fef9c3'), ('Current', '#fee2e2')]
            else:
                end_time = plot_df['point_time'].max()
                start_time = end_time - pd.DateOffset(months=3)
                window_styles = [('L2', '#ede9fe'), ('L1', '#fef9c3'), ('Current', '#fee2e2')]
            if start_time is None or end_time is None:
                plot_df = plot_df.iloc[0:0].copy()
            elif self.period_mode == PERIOD_MODE_WEEKLY:
                plot_df = filter_half_open_time_window(plot_df, start_time, end_time)
            else:
                plot_df = plot_df[(plot_df['point_time'] >= start_time) & (plot_df['point_time'] <= end_time)].copy()

        if plot_df.empty:
            ax.text(0.5, 0.5, tr('no_data'), ha='center', va='center', transform=ax.transAxes)
            self.canvas.draw()
            self._draw_analysis_plots(plot_df, chart_info, (0.0, 1.0))
            return

        sites = get_site_columns(raw_df)
        palette = plt.get_cmap('tab20')
        site_colors = {site: palette(i % 20) for i, site in enumerate(sites)}

        use_time_axis = self.axis_mode == 'time' and 'point_time' in plot_df.columns
        if 'point_time' in plot_df.columns:
            unique_times = pd.Index(plot_df['point_time'].drop_duplicates().sort_values())
            time_positions = {time: index + 1 for index, time in enumerate(unique_times)}
            plot_df['_x'] = plot_df['point_time'] if use_time_axis else plot_df['point_time'].map(time_positions)

            total_range = end_time - start_time
            if total_range.total_seconds() > 0:
                segment = total_range / 3
                boundaries = [start_time, end_time - 2 * segment, end_time - segment, end_time]
                if use_time_axis:
                    span_boundaries = boundaries
                else:
                    span_boundaries = []
                    for boundary in boundaries:
                        position = int(unique_times.searchsorted(boundary, side='left')) + 1
                        span_boundaries.append(max(0.5, min(len(unique_times) + 0.5, position)))
                for window_index, (label, color) in enumerate(window_styles):
                    left, right = span_boundaries[window_index], span_boundaries[window_index + 1]
                    ax.axvspan(left, right, color=color, alpha=0.22, linewidth=0, zorder=0)
                    ax.text(left + (right - left) / 2, 0.985, label,
                            transform=ax.get_xaxis_transform(), ha='center', va='top',
                            fontsize=8, color='#475569')
        else:
            plot_df['_row'] = plot_df.groupby('site').cumcount() + 1
            plot_df['_x'] = plot_df['_row']
            unique_times = pd.Index([])

        # A soft vertical range makes the same-time site cluster immediately readable.
        if 'point_time' in plot_df.columns:
            ranges = plot_df.groupby('point_time', sort=True)['point_val'].agg(['min', 'max', 'median'])
            range_x = ranges.index if use_time_axis else [time_positions[t] for t in ranges.index]
            ax.vlines(range_x, ranges['min'], ranges['max'], color='#94a3b8', alpha=0.32, linewidth=1.0, zorder=1)
            ax.plot(range_x, ranges['median'], color='#0f172a', linewidth=1.8, alpha=0.78,
                    label='Site median', zorder=3)

        for site in sites:
            subset = plot_df[plot_df['site'] == site]
            if subset.empty:
                continue
            color = site_colors[site]
            ax.plot(subset['_x'], subset['point_val'], color=color, linewidth=0.75, alpha=0.28, zorder=2)
            ax.scatter(
                subset['_x'], subset['point_val'], color=color, label=site, s=28,
                alpha=0.82, edgecolors='white', linewidth=0.55, zorder=4,
            )

        usl = chart_info.get('USL', None)
        lsl = chart_info.get('LSL', None)
        target = next((chart_info[key] for key in ['Target', 'TARGET', 'TargetValue', 'Center']
                       if key in chart_info and pd.notna(chart_info[key])), None)
        for value, label, color in [(usl, 'USL', '#dc2626'), (lsl, 'LSL', '#dc2626'), (target, 'Target', '#d97706')]:
            if value is not None and pd.notna(value):
                ax.axhline(value, color=color, linestyle='--', linewidth=1.1, alpha=0.9)
                ax.text(0.995, value, label, transform=ax.get_yaxis_transform(), ha='right', va='bottom',
                        color=color, fontsize=8, fontweight='bold')

        out_of_spec = pd.Series(False, index=plot_df.index)
        if usl is not None and pd.notna(usl):
            out_of_spec |= plot_df['point_val'] > usl
        if lsl is not None and pd.notna(lsl):
            out_of_spec |= plot_df['point_val'] < lsl
        if out_of_spec.any():
            oos = plot_df[out_of_spec]
            ax.scatter(oos['_x'], oos['point_val'], facecolors='none', edgecolors='#dc2626',
                       linewidth=1.4, s=58, zorder=6, label='Out of spec')

        values_for_scale = plot_df['point_val'].tolist()
        values_for_scale.extend([v for v in [usl, lsl, target] if v is not None and pd.notna(v)])
        y_min, y_max = min(values_for_scale), max(values_for_scale)
        y_range = y_max - y_min
        margin = y_range * 0.12 if y_range > 0 else 1.0
        shared_ylim = (y_min - margin, y_max + margin)
        ax.set_ylim(shared_ylim)

        if use_time_axis:
            import matplotlib.dates as mdates
            locator = mdates.AutoDateLocator(minticks=3, maxticks=8)
            ax.xaxis.set_major_locator(locator)
            ax.xaxis.set_major_formatter(mdates.ConciseDateFormatter(locator))
        elif len(unique_times):
            count = len(unique_times)
            step = max(1, count // 7)
            tick_indices = list(range(0, count, step))
            if tick_indices[-1] != count - 1:
                tick_indices.append(count - 1)
            ax.set_xticks([index + 1 for index in tick_indices])
            ax.set_xticklabels([unique_times[index].strftime('%Y-%m-%d') for index in tick_indices], fontsize=8)

        ax.set_title(
            f"{group_name}@{chart_name}@{chart_info.get('Characteristics', '')} | By Site ({len(sites)} sites)",
            pad=10,
        )
        ax.set_ylabel('Measurement')
        ax.grid(True, axis='y', linestyle=':', linewidth=0.7, alpha=0.45)
        ax.set_axisbelow(True)
        legend_columns = min(6, max(2, len(sites) // 3 + 1))
        ax.legend(loc='upper left', fontsize=7, ncol=legend_columns, frameon=True,
                  framealpha=0.92, edgecolor='#e2e8f0')
        self.figure.subplots_adjust(top=0.88, bottom=0.13, left=0.08, right=0.97)
        self.canvas.draw()
        self._draw_analysis_plots(plot_df, chart_info, shared_ylim)

    def _draw_analysis_plots(self, df, chart_info, shared_ylim):
        """
        優化版：下方兩張小圖獨立 Scale，不再受大圖的 USL/LSL 限制而縮小
        """
        import pandas as pd
        import numpy as np
        
        self.fig_sub2.clear()
        self.fig_sub3.clear()

        # 1. 自動偵測 Tool 欄位
        tool_col = next((c for c in ['site', 'Matching', 'ByTool', 'tool_id', '機台'] if c in df.columns), None)
        category_name = 'Site' if tool_col == 'site' else 'Tool'
        # 統一顏色調色盤 (與大圖分色邏輯一致)
        colors = ['#2563eb', '#dc2626', '#16a34a', '#f59e0b', '#7c3aed']

        if df is not None and not df.empty and tool_col:
            df_plot = df.copy()
            df_plot['point_val'] = pd.to_numeric(df_plot['point_val'], errors='coerce')
            df_plot = df_plot.dropna(subset=['point_val'])
            df_plot = df_plot[pd.notna(df_plot[tool_col])].copy()
            
            if not df_plot.empty:
                tools = sorted(df_plot[tool_col].unique(), key=analysis_group_sort_key)
                tool_colors = {t: colors[i % len(colors)] for i, t in enumerate(tools)}

                # --- 核心邏輯：計算這兩張圖專用的 Y 軸範圍 ---
                y_min_local = df_plot['point_val'].min()
                y_max_local = df_plot['point_val'].max()
                y_range = y_max_local - y_min_local
                # 給予 10% 的上下留白，讓圖表不會頂到邊框
                margin = y_range * 0.1 if y_range > 0 else 1.0
                analysis_ylim = (y_min_local - margin, y_max_local + margin)

                # --- 圖 2: Boxplot ---
                ax2 = self.fig_sub2.add_subplot(111)
                ax2.set_title(f"{category_name} Variation (Boxplot)", fontsize=10, fontweight='bold', pad=10)
                
                data_to_plot = [df_plot[df_plot[tool_col] == t]['point_val'].values for t in tools]
                
                bp = ax2.boxplot(data_to_plot, labels=[str(t) for t in tools], 
                                 patch_artist=True, widths=0.5, showfliers=False,
                                 medianprops={'color': 'white', 'linewidth': 1.5})
                
                # 填充顏色與抖動點
                for i, box in enumerate(bp['boxes']):
                    color = colors[i % len(colors)]
                    box.set(facecolor=color, alpha=0.7)
                    # 加入抖動點增加密度感
                    vals = data_to_plot[i]
                    x_jitter = np.random.normal(i + 1, 0.04, size=len(vals))
                    ax2.scatter(x_jitter, vals, alpha=0.3, color=color, s=8, zorder=3)

                ax2.set_ylim(analysis_ylim)
                ax2.grid(True, axis='y', linestyle=':', alpha=0.4)
                fit_analysis_category_labels(ax2, len(tools))

                # --- 圖 3: By Tool/Site Boxplot ---
                summary_group_col = next(
                    (column for column in ['Matching', 'ByTool', 'tool_id', 'Tool', '機台', 'site']
                     if column in df_plot.columns and df_plot[column].notna().any()),
                    tool_col,
                )
                summary_category = 'Site' if summary_group_col == 'site' else 'Tool'
                summary_df = df_plot[pd.notna(df_plot[summary_group_col])].copy()
                summary_groups = sorted(summary_df[summary_group_col].unique(), key=analysis_group_sort_key)
                summary_data = [
                    summary_df[summary_df[summary_group_col] == group]['point_val'].values
                    for group in summary_groups
                ]
                ax3 = self.fig_sub3.add_subplot(111)
                ax3.set_title(f"By {summary_category} Boxplot", fontsize=10, fontweight='bold', pad=10)
                summary_box = ax3.boxplot(
                    summary_data,
                    labels=[str(group) for group in summary_groups],
                    patch_artist=True,
                    widths=0.58,
                    showfliers=True,
                    showmeans=True,
                    medianprops={'color': 'white', 'linewidth': 1.6},
                    meanprops={
                        'marker': 'D', 'markerfacecolor': '#111827',
                        'markeredgecolor': 'white', 'markersize': 4,
                    },
                    flierprops={
                        'marker': 'o', 'markerfacecolor': '#ef4444',
                        'markeredgecolor': 'none', 'markersize': 3, 'alpha': 0.55,
                    },
                )
                for i, box in enumerate(summary_box['boxes']):
                    box.set(facecolor=colors[i % len(colors)], alpha=0.72)
                ax3.set_ylim(analysis_ylim)
                ax3.grid(True, axis='y', linestyle=':', alpha=0.4)
                fit_analysis_category_labels(ax3, len(summary_groups))
            
            # 調整下方邊距確保 Label 不會被擋住
            self.fig_sub2.subplots_adjust(left=0.18, bottom=0.25, right=0.95, top=0.85)
            self.fig_sub3.subplots_adjust(left=0.18, bottom=0.25, right=0.95, top=0.85)
            
            self.canvas_sub2.draw()
            self.canvas_sub3.draw()
        else:
            # 若無 Tool 資訊，兩張圖都只顯示文字提示
            ax2 = self.fig_sub2.add_subplot(111)
            ax2.set_title(f"{category_name} Variation (Boxplot)", fontsize=10, fontweight='bold', pad=10)
            ax2.text(0.5, 0.5, f"No {category_name} Info", ha='center', va='center', transform=ax2.transAxes, fontsize=12)
            ax2.set_xticks([])
            ax2.set_yticks([])
            
            ax3 = self.fig_sub3.add_subplot(111)
            ax3.set_title(f"By {category_name} Boxplot", fontsize=10, fontweight='bold', pad=10)
            ax3.text(0.5, 0.5, f"No {category_name} Info", ha='center', va='center', transform=ax3.transAxes, fontsize=12)
            ax3.set_xticks([])
            ax3.set_yticks([])

            # 最終佈局調整：確保 Title 和 Label 不會被裁切
            self.fig_sub2.subplots_adjust(left=0.18, bottom=0.25, right=0.95, top=0.85)
            self.fig_sub3.subplots_adjust(left=0.18, bottom=0.25, right=0.95, top=0.85)
            
            self.canvas_sub2.draw()
            self.canvas_sub3.draw()

    def prev_chart(self):
        """切換到上一張圖表"""
        current_idx = self.chart_combo.currentIndex()
        if current_idx > 0:
            self.chart_combo.setCurrentIndex(current_idx - 1)
    
    def next_chart(self):
        """切換到下一張圖表"""
        current_idx = self.chart_combo.currentIndex()
        if current_idx < self.chart_combo.count() - 1:
            self.chart_combo.setCurrentIndex(current_idx + 1)
