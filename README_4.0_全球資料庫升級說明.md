# 新生兒死亡率管理系統 4.0｜全球完整國家資料庫版

## 本版本保留的原有功能
- 出生資料登錄、死亡通報、出生至死亡日齡計算。
- 早期（0–6 天）與晚期（7–27 天）新生兒死亡分析。
- 個案審查、資料品質檢查、CSV 匯出。
- 台灣官方歷年統計同步與 SDG 3.2.2 參考目標。

## 新增功能
- 全球國家新生兒死亡率資料庫。
- 國家名稱搜尋與各國最新可用年度查詢。
- 全球共同年度死亡率排名。
- 指定國家歷年死亡率折線圖。
- 多國歷年死亡率比較折線圖。
- 世界銀行 API 手動同步、本機 JSON 快取與 CSV 匯出。

## Mac／Windows 的 VS Code 啟動方式
1. 解壓縮 ZIP 檔案。
2. 在 VS Code 選擇「檔案 → 開啟資料夾」，開啟最外層 `neonatal_mortality_system_升級版`。
3. 第一次啟動請在 VS Code 終端機執行 `python3 -m venv .venv`（Windows 可用 `py -m venv .venv`）。
4. Mac 執行 `source .venv/bin/activate`；Windows PowerShell 執行 `.venv\Scripts\Activate.ps1`。
5. 執行 `pip install -r requirements.txt`。
6. 執行 `python app.py`（Mac 若 `python` 不存在則使用 `python3 app.py`）。
7. 瀏覽器開啟 `http://127.0.0.1:5000`。
8. 在首頁點選「全球國家資料庫」，或直接開啟 `http://127.0.0.1:5000/global`。

## 全球資料來源
- 世界銀行指標：`SH.DYN.NMRT`（Mortality rate, neonatal, per 1,000 live births）。
- API：`https://api.worldbank.org/v2/country/all/indicator/SH.DYN.NMRT?date=1960:2030&format=json&per_page=20000`。
- 指標資料說明：`https://data.worldbank.org/indicator/SH.DYN.NMRT`。
- 指標估計來源為 UN Inter-agency Group for Child Mortality Estimation（UN IGME）。

## 重要統計提醒
- 新生兒死亡率是出生後未滿 28 天死亡的年度估計指標，單位為每 1,000 名活產新生兒。
- 世界銀行資料不是即時死亡通報；官方資料發布具有時間差。畫面會顯示資料統計年度及本機下載時間，兩者不可混淆。
- 「各國最新可用資料」可能來自不同年度；全球排名則採用資料集中最新的共同年度，避免把不同年度直接混在同一排名。
- 國際估計值可能因資料來源與估計方法更新而修訂，正式報告請記錄下載日期與版本。
- 本系統為課堂專題原型，不可取代正式醫療資訊系統；請勿輸入真實病患個資。

## 每行程式碼註解
本次新增的 Python 模組、HTML 模板及 CSS 樣式均加入繁體中文用途註解；原有 2.0 系統程式碼亦保留原本的中文行內註解。
