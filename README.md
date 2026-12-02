# OSAT V2 Python 原始碼

## 啟動方式

請將下列 9 個 `.py` 放在同一個資料夾，並從專案根目錄執行：

```powershell
python oob_module_NGK_nostatic.py
```

### 啟動入口與功能頁

- `oob_module_NGK_nostatic.py`：主程式入口與 OOB 分析介面。
- `spc_cpk_dashboard.py`：SPC／Cpk Dashboard。
- `data_health_check.py`：資料健康檢查與分析項目選擇介面。
- `tool_matching_widget.py`：Tool Matching 分析介面。
- `CL_limit_class.py`：Control Limit Tighten 計算與圖表功能。

### 公用模組

- `translations.py`：繁中、英文、韓文翻譯。
- `analysis_selection.py`：共用的分析項目選擇與篩選邏輯。
- `chart_limit_rules.py`：共用的管制界限與 Particle／PAR 規則。
- `by_tool_oob_analysis.py`：By-Tool OOB 共用計算、判定與繪圖邏輯。

## 非正式啟動檔案

下列檔案不需要放入正式啟動版本：

- `tests/`、`test_data/`：測試程式與測試資料。
- `generate_*.py`：測試／展示資料產生工具。
- `spc_cpk_dashboard copy.py`：舊版備份，不是目前程式引用的 Dashboard。
- `__pycache__/`、`.venv*/`、`build*/`、`dist*/`：快取、虛擬環境與建置產物。

