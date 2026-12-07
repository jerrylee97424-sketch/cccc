# 匯入 Flask 網站框架與表單、提示、檔案下載等功能
from flask import Flask, render_template, request, redirect, url_for, flash, send_file  # 中文註解：將後端整理好的資料交給指定 HTML 範本，產生網頁內容。
# 匯入日期時間、JSON、CSV、記憶體檔案、作業系統、執行緒與時間工具
from datetime import date, datetime  # 中文註解：載入後續程式會使用的模組或工具。
import json  # 中文註解：載入後續程式會使用的模組或工具。
import csv  # 中文註解：載入後續程式會使用的模組或工具。
import io  # 中文註解：載入後續程式會使用的模組或工具。
import os  # 中文註解：載入後續程式會使用的模組或工具。
import re  # 中文註解：載入後續程式會使用的模組或工具。
import threading  # 中文註解：載入後續程式會使用的模組或工具。
import time  # 中文註解：載入後續程式會使用的模組或工具。
# 匯入 HTTP、HTML 解析與 Excel 讀取工具，用於取得政府公開統計資料
import requests  # 中文註解：載入後續程式會使用的模組或工具。
from bs4 import BeautifulSoup  # 中文註解：載入後續程式會使用的模組或工具。
from openpyxl import load_workbook  # 中文註解：載入後續程式會使用的模組或工具。
# 匯入路徑與網址合併工具，避免不同作業系統路徑格式不一致
from pathlib import Path  # 中文註解：載入後續程式會使用的模組或工具。
from urllib.parse import urljoin  # 中文註解：載入後續程式會使用的模組或工具。
# 建立 Flask 應用程式
app = Flask(__name__)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
# 設定 Flask 訊息金鑰，正式部署時應改用環境變數中的隨機字串
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "local-demo-change-this-key")  # 中文註解：雲端正式環境使用 Render 提供的隨機金鑰保護 Flash 訊息 Session。
app.config["SESSION_COOKIE_HTTPONLY"] = True  # 中文註解：禁止瀏覽器 JavaScript 直接讀取 Session Cookie，降低遭竊取風險。
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"  # 中文註解：限制跨網站請求攜帶 Cookie，降低部分跨站請求風險。
app.config["SESSION_COOKIE_SECURE"] = bool(os.environ.get("RENDER"))  # 中文註解：Render 使用 HTTPS 時，只允許透過安全連線傳送 Session Cookie。
# 匯入全球新生兒死亡率資料庫功能
from global_data import global_bp  # 中文註解：載入全球國家資料、歷年查詢與比較頁面。
# 將全球資料庫頁面整合到原有 Flask 網站
app.register_blueprint(global_bp)  # 中文註解：啟用 /global 全球資料庫網址。
# 取得專案根目錄，讓程式從任何工作目錄啟動都能找到資料
BASE_DIR = Path(__file__).resolve().parent  # 中文註解：組合專案中的檔案路徑，讓程式不必依賴使用者電腦的固定資料夾位置。
# 設定資料夾、個案資料、官方統計資料及同步狀態檔案位置
DATA_DIR = Path(os.environ.get("DATA_DIR", str(BASE_DIR / "data"))).expanduser()  # 中文註解：Render 可將 DATA_DIR 指向持久化磁碟；本機未設定時仍使用專案內 data 資料夾。
RECORDS_FILE = DATA_DIR / "records.json"  # 中文註解：組合專案中的檔案路徑，讓程式不必依賴使用者電腦的固定資料夾位置。
OFFICIAL_FILE = DATA_DIR / "taiwan_neonatal_rates.json"  # 中文註解：組合專案中的檔案路徑，讓程式不必依賴使用者電腦的固定資料夾位置。
SYNC_FILE = DATA_DIR / "sync_status.json"  # 中文註解：組合專案中的檔案路徑，讓程式不必依賴使用者電腦的固定資料夾位置。
# 設定衛生福利部官方統計指標頁面與 3.1-03 歷年統計表
MOHW_INDEX_URL = "https://dep.mohw.gov.tw/dos/fp-5339-59467-113.html"  # 中文註解：執行這項資料整理或設定，供後續流程使用。
MOHW_SOURCE_PAGE = "https://dep.mohw.gov.tw/dos/fp-5339-59467-113.html"  # 中文註解：執行這項資料整理或設定，供後續流程使用。
# 設定官方來源名稱與統計定義，避免將嬰兒死亡率誤當新生兒死亡率
OFFICIAL_SOURCE_NAME = "衛生福利部統計處：3.1-03 嬰兒與孕產婦死亡數及死亡率歷年概況"  # 中文註解：執行這項資料整理或設定，供後續流程使用。
RATE_DEFINITION = "出生未滿 4 週之新生兒死亡數 ÷ 同年度活產數 × 1,000；實際口徑以官方表註為準。"  # 中文註解：執行這項資料整理或設定，供後續流程使用。
# 設定系統下拉選項
CAUSES = ["早產併發症", "先天異常", "感染", "出生窒息", "意外事故", "其他／不明"]  # 中文註解：執行這項資料整理或設定，供後續流程使用。
SEX_OPTIONS = ["男", "女", "未記錄"]  # 中文註解：執行這項資料整理或設定，供後續流程使用。
BIRTH_TYPES = ["活產", "死產"]  # 中文註解：執行這項資料整理或設定，供後續流程使用。
PLACE_OPTIONS = ["院內", "院外／社區"]  # 中文註解：執行這項資料整理或設定，供後續流程使用。
DELIVERY_OPTIONS = ["自然產", "剖腹產", "其他／未記錄"]  # 中文註解：執行這項資料整理或設定，供後續流程使用。
REVIEW_OPTIONS = ["未審查", "審查中", "已結案"]  # 中文註解：執行這項資料整理或設定，供後續流程使用。
# 建立資料夾與空白資料檔案
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def ensure_files():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    DATA_DIR.mkdir(parents=True, exist_ok=True)  # 中文註解：建立資料儲存資料夾；parents=True 可建立 Render /var/data 這類多層路徑。
    (BASE_DIR / "uploads").mkdir(exist_ok=True)  # 中文註解：組合專案中的檔案路徑，讓程式不必依賴使用者電腦的固定資料夾位置。
    if not RECORDS_FILE.exists():  # 中文註解：只有在持久化磁碟尚無個案檔時才初始化，避免每次部署覆蓋既有資料。
        seed_file = BASE_DIR / "data" / "records.json"  # 中文註解：指定專案附帶的初始資料，讓第一次掛載空磁碟時仍可匯入範例資料。
        RECORDS_FILE.write_text(seed_file.read_text(encoding="utf-8") if seed_file.exists() else "[]", encoding="utf-8")  # 中文註解：先複製原始範例資料；沒有範例檔才建立空清單。
    if not OFFICIAL_FILE.exists():  # 中文註解：只有在官方統計檔不存在時才初始化，保留持久化磁碟內的舊資料。
        seed_file = BASE_DIR / "data" / "taiwan_neonatal_rates.json"  # 中文註解：指定專案內附帶的台灣官方統計初始檔。
        OFFICIAL_FILE.write_text(seed_file.read_text(encoding="utf-8") if seed_file.exists() else "[]", encoding="utf-8")  # 中文註解：將初始官方資料複製到雲端磁碟；沒有來源檔時才建立空清單。
    if not SYNC_FILE.exists():  # 中文註解：第一次啟動且沒有同步狀態檔時，建立預設狀態供首頁顯示。
        SYNC_FILE.write_text(json.dumps({"last_checked": "尚未檢查", "last_success": "尚未成功", "message": "尚未同步", "source": OFFICIAL_SOURCE_NAME}, ensure_ascii=False, indent=2), encoding="utf-8")  # 中文註解：將預設同步狀態存入持久化資料夾。
# 讀取 JSON 檔案並在檔案異常時回傳預設值
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def read_json(path, default):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
        return json.loads(path.read_text(encoding="utf-8"))  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
    except (OSError, json.JSONDecodeError):  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
        return default  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 將 JSON 資料安全寫入檔案
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def write_json(path, value):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")  # 中文註解：將整理後的內容寫入檔案，作為下次啟動仍可讀取的本機資料。
# 讀取手動管理的新生兒個案資料
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def load_records():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    ensure_files()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    return read_json(RECORDS_FILE, [])  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 儲存手動管理的新生兒個案資料
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def save_records(records):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    write_json(RECORDS_FILE, records)  # 中文註解：將最新資料寫回 JSON 檔，讓系統重新啟動後仍能保留這次更新。
# 讀取政府官方歷年統計資料
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def load_official_rates():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    ensure_files()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    rows = read_json(OFFICIAL_FILE, [])  # 中文註解：讀取 JSON 檔案並轉成 Python 字典或清單，供系統後續查詢。
    return sorted(rows, key=lambda item: int(item.get("year", 0)))  # 中文註解：回傳整理並排序後的結果，讓後續畫面或統計能依固定順序使用。
# 讀取官方資料同步狀態
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def load_sync_status():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    ensure_files()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    return read_json(SYNC_FILE, {})  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 將民國年或西元年文字轉換成西元年
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def parse_year(value):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    text = str(value).strip()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    match = re.search(r"(民國)?\s*(\d{2,4})\s*年?", text)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    if not match:  # 中文註解：找不到符合年份格式的文字時，回傳 None，讓呼叫端知道無法解析。
        return None  # 中文註解：回傳空值，表示目前輸入無法轉換或沒有可用結果。
    year = int(match.group(2))  # 中文註解：取得或轉換統計年度，讓資料能依年份比較。
    if year < 1911:  # 中文註解：小於 1911 的年份視為民國年，需加上 1911 才能轉成西元年。
        return year + 1911  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
    return year  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 將 Excel 儲存格內容轉成有效數字
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def numeric_value(value):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    if value is None:  # 中文註解：沒有數值代表官方資料缺值，不能當成有效死亡率計算。
        return None  # 中文註解：回傳空值，表示目前輸入無法轉換或沒有可用結果。
    if isinstance(value, (int, float)):  # 中文註解：若來源已經是數字，就直接轉成浮點數，統一後續資料型態。
        return float(value)  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
    text = str(value).replace(",", "").replace("‰", "").strip()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
        return float(text)  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
    except ValueError:  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
        return None  # 中文註解：回傳空值，表示目前輸入無法轉換或沒有可用結果。
# 從衛福部官方 Excel 中辨識新生兒死亡率欄位與年度資料
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def parse_official_workbook(file_bytes):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    workbook = load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    found = {}  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    for sheet in workbook.worksheets:  # 中文註解：逐一檢查 Excel 活頁簿中的每張工作表，避免資料只存在其他分頁而漏讀。
        grid = list(sheet.iter_rows(values_only=True))  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        neonatal_rate_columns = set()  # 中文註解：準備存放官方表格中真正的新生兒死亡率欄位。
        for row_index, row in enumerate(grid):  # 中文註解：逐列檢查 Excel 的欄位標題。
            for col_index, cell in enumerate(row):  # 中文註解：逐欄檢查目前列的標題文字。
                label = str(cell or "").replace(" ", "").replace("\n", "")  # 中文註解：移除空白以方便辨識合併標題。
                if "新生兒死亡率" in label:  # 中文註解：若標題直接寫出新生兒死亡率。
                    neonatal_rate_columns.add(col_index)  # 中文註解：記錄這個死亡率欄位。
                if "新生兒" in label:  # 中文註解：若找到新生兒群組標題。
                    group_start = col_index  # 中文註解：先將群組起始欄設為標題所在欄。
                    group_end = col_index  # 中文註解：先將群組結束欄設為標題所在欄。
                    for merged_range in sheet.merged_cells.ranges:  # 中文註解：檢查 Excel 是否以合併儲存格表示新生兒群組。
                        if merged_range.min_row == row_index + 1 and merged_range.min_col == col_index + 1:  # 中文註解：比對目前標題儲存格是否為合併區塊左上角。
                            group_start = merged_range.min_col - 1  # 中文註解：取得合併群組起始欄索引。
                            group_end = merged_range.max_col - 1  # 中文註解：取得合併群組結束欄索引。
                            break  # 中文註解：找到合併群組後停止搜尋。
                    if group_end == group_start:  # 中文註解：若沒有合併資訊則改用下一個群組標題推算範圍。
                        following_groups = [index for index, value in enumerate(row) if index > col_index and any(word in str(value or "").replace(" ", "") for word in ["嬰兒", "孕產婦"])]  # 中文註解：尋找右側的嬰兒或孕產婦群組標題。
                        group_end = min(following_groups) - 1 if following_groups else len(row) - 1  # 中文註解：將新生兒群組範圍限制在下一個群組之前。
                    for next_index in range(row_index, min(row_index + 5, len(grid))):  # 中文註解：往下檢查多層欄位標題。
                        for next_col, next_cell in enumerate(grid[next_index]):  # 中文註解：逐欄讀取下一層標題。
                            sub_label = str(next_cell or "").replace(" ", "")  # 中文註解：清理子標題文字。
                            if group_start <= next_col <= group_end and "死亡率" in sub_label:  # 中文註解：只接受新生兒群組範圍內的死亡率欄位。
                                neonatal_rate_columns.add(next_col)  # 中文註解：記錄正確的新生兒死亡率欄位。
        for row in grid:  # 中文註解：逐列讀取 Excel 內容，從每一列找出年度與對應的新生兒死亡率。
            year = None  # 中文註解：取得或轉換統計年度，讓資料能依年份比較。
            for cell in row[:5]:  # 中文註解：只逐一檢查目前 Excel 資料列前五個儲存格，因為年度通常位於前面的欄位。
                year = parse_year(cell)  # 中文註解：取得或轉換統計年度，讓資料能依年份比較。
                if year and 1900 <= year <= 2100:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                    break  # 中文註解：已找到符合條件的項目，停止目前這一層迴圈，避免繼續做不必要的搜尋。
            if not year:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                continue  # 中文註解：目前這筆資料不符合分析條件，跳過它並直接檢查下一筆。
            for col_index in neonatal_rate_columns:  # 中文註解：逐一讀取已確認的新生兒死亡率欄位索引，避免誤讀其他死亡率欄位。
                if col_index < len(row):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                    rate = numeric_value(row[col_index])  # 中文註解：依每千名活產計算新生兒死亡率；沒有活產資料時不進行除法。
                    if rate is not None and 0 <= rate <= 100:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                        found[year] = {"year": year, "rate": round(rate, 3), "deaths": None, "source": OFFICIAL_SOURCE_NAME}  # 中文註解：保存出生後未滿 28 天死亡的活產個案，作為死亡率計算的分子。
    workbook.close()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    if not found:  # 中文註解：若整份 Excel 都找不到可用的新生兒死亡率，停止匯入並提示檢查來源格式。
        raise ValueError("已下載官方 Excel，但程式無法辨識新生兒死亡率欄位；請使用官方 CSV 匯入功能或檢查來源表格格式。")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
    return sorted(found.values(), key=lambda item: item["year"])  # 中文註解：回傳整理並排序後的結果，讓後續畫面或統計能依固定順序使用。
# 從衛福部統計處頁面尋找 3.1-03 的 Excel 下載連結並下載
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def download_official_workbook():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    response = requests.get(MOHW_INDEX_URL, timeout=25, headers={"User-Agent": "Mozilla/5.0"})  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    response.raise_for_status()  # 中文註解：若伺服器回傳 HTTP 錯誤狀態，就立即產生例外，避免把錯誤頁面當成正常資料。
    soup = BeautifulSoup(response.content, "html.parser")  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    target_row = None  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    for row in soup.find_all("tr"):  # 中文註解：逐一查看官方網頁中的表格列，直到找到名稱符合的統計表。
        if "3.1-03" in row.get_text(" ", strip=True) and "嬰兒與孕產婦死亡數" in row.get_text(" ", strip=True):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            target_row = row  # 中文註解：執行這項資料整理或設定，供後續流程使用。
            break  # 中文註解：已找到符合條件的項目，停止目前這一層迴圈，避免繼續做不必要的搜尋。
    if target_row is None:  # 中文註解：官方頁面沒有找到指定統計表時，停止下載並回報原因。
        raise ValueError("在衛福部統計處頁面找不到 3.1-03 官方統計表。")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
    links = target_row.find_all("a", href=True)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    excel_link = next((link for link in links if "xlsx" in link.get_text(" ", strip=True).lower() or ".xlsx" in link["href"].lower()), None)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    if excel_link is None:  # 中文註解：找到統計表但沒有 XLSX 連結時，提示使用者來源頁面可能已變更。
        raise ValueError("已找到 3.1-03 表格，但頁面未提供可辨識的 XLSX 連結。")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
    file_url = urljoin(MOHW_INDEX_URL, excel_link["href"])  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    file_response = requests.get(file_url, timeout=35, headers={"User-Agent": "Mozilla/5.0"})  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    file_response.raise_for_status()  # 中文註解：若伺服器回傳 HTTP 錯誤狀態，就立即產生例外，避免把錯誤頁面當成正常資料。
    if not file_response.content.startswith(b"PK"):  # 中文註解：檢查下載內容是否為 XLSX 壓縮檔格式，避免把錯誤網頁當成 Excel 解析。
        raise ValueError("官方下載內容不是 XLSX 格式，可能是網站改版或下載連結變更。")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
    return file_response.content, file_url  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 同步官方統計資料；下載或解析失敗時保留既有資料不覆蓋
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def sync_official_data():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    ensure_files()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    status = load_sync_status()  # 中文註解：更新同步狀態，讓首頁能顯示最近檢查時間與結果。
    status["last_checked"] = datetime.now().astimezone().isoformat(timespec="seconds")  # 中文註解：記錄目前日期與時間，方便追蹤資料建立或同步的時間點。
    try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
        workbook_bytes, source_url = download_official_workbook()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        rows = parse_official_workbook(workbook_bytes)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        write_json(OFFICIAL_FILE, rows)  # 中文註解：將最新資料寫回 JSON 檔，讓系統重新啟動後仍能保留這次更新。
        status.update({"last_success": datetime.now().astimezone().isoformat(timespec="seconds"), "message": f"同步成功，共取得 {len(rows)} 個年度資料。", "source": OFFICIAL_SOURCE_NAME, "source_url": source_url, "record_count": len(rows)})  # 中文註解：記錄目前日期與時間，方便追蹤資料建立或同步的時間點。
        status["error"] = ""  # 中文註解：更新同步狀態，讓首頁能顯示最近檢查時間與結果。
        write_json(SYNC_FILE, status)  # 中文註解：將最新資料寫回 JSON 檔，讓系統重新啟動後仍能保留這次更新。
        return True, status["message"]  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
    except Exception as error:  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
        status["message"] = "同步未完成，保留上次成功資料。"  # 中文註解：更新同步狀態，讓首頁能顯示最近檢查時間與結果。
        status["error"] = str(error)  # 中文註解：更新同步狀態，讓首頁能顯示最近檢查時間與結果。
        write_json(SYNC_FILE, status)  # 中文註解：將最新資料寫回 JSON 檔，讓系統重新啟動後仍能保留這次更新。
        return False, status["message"] + "原因：" + str(error)  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 背景排程每天檢查一次政府是否公布新資料
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def daily_sync_worker():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    time.sleep(15)  # 中文註解：暫停目前背景工作一段時間，避免持續重複連線造成不必要的請求。
    while True:  # 中文註解：持續執行背景同步工作；每次完成後等待指定時間，再進行下一次檢查。
        sync_official_data()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        time.sleep(24 * 60 * 60)  # 中文註解：暫停目前背景工作一段時間，避免持續重複連線造成不必要的請求。
# 確保背景排程只啟動一次
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def start_daily_sync():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    if not app.config.get("SYNC_THREAD_STARTED"):  # 中文註解：確認每日同步背景執行緒尚未啟動，避免同一網站重複建立排程。
        app.config["SYNC_THREAD_STARTED"] = True  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        thread = threading.Thread(target=daily_sync_worker, daemon=True)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        thread.start()  # 中文註解：啟動背景執行緒，讓每日同步工作在背景執行，不阻塞主要網頁服務。
# 解析表單日期文字
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def parse_date(value):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    return datetime.strptime(value, "%Y-%m-%d").date()  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 計算出生日期至死亡日期之間的日齡
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def calculate_age_days(birth_date, death_date):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    return (death_date - birth_date).days  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 計算本機手動登錄資料的統計結果
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def get_statistics(records):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    births = [record for record in records if record.get("birth_type") == "活產"]  # 中文註解：從所有個案中篩選出生類型為「活產」的紀錄，因為死亡率的分母只計算活產數。
    deaths = [record for record in records if record.get("death_date") and record.get("birth_type") == "活產" and 0 <= int(record.get("age_days", -1)) <= 27]  # 中文註解：從所有個案中篩選已登錄死亡日期、出生類型為活產且日齡介於 0～27 天的紀錄，作為新生兒死亡數。
    rate = len(deaths) / len(births) * 1000 if births else None  # 中文註解：以新生兒死亡數除以活產數再乘以 1,000；若沒有活產資料就回傳 None，避免除以零。
    early = sum(1 for record in deaths if int(record.get("age_days", 0)) <= 6)  # 中文註解：逐筆計算死亡日齡在 0～6 天的個案數，作為早期新生兒死亡數。
    late = sum(1 for record in deaths if 7 <= int(record.get("age_days", 0)) <= 27)  # 中文註解：逐筆計算死亡日齡在 7～27 天的個案數，作為晚期新生兒死亡數。
    high_risk = [record for record in births if int(record.get("gestational_weeks") or 0) < 37 or int(record.get("birth_weight") or 0) < 2500]  # 中文註解：從活產個案中挑出孕週未滿 37 週或出生體重低於 2,500 公克者，作為高風險個案清單。
    return {"births": len(births), "deaths": len(deaths), "rate": rate, "early": early, "late": late, "high_risk": high_risk}  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 檢查個案資料的基本欄位與日期品質
# 中文註解：此處保留空行，讓程式區塊更容易閱讀。
def check_data_quality(records):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    problems = []  # 中文註解：累積資料品質檢查發現的問題，最後一次回傳給畫面顯示。
    seen_codes = set()  # 中文註解：記錄已檢查過的個案代號，用來偵測重複資料。
    for record in records:  # 中文註解：逐筆讀取 records 清單中的個案資料；每次迴圈的 record 都代表目前正在檢查的那一筆個案。
        code = record.get("case_code", "未命名個案")  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        if not record.get("case_code") or not record.get("birth_date"):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            problems.append(f"{code}：個案代號或出生日期缺漏")  # 中文註解：將這筆通過檢查的資料加入結果清單，供後續儲存或顯示。
        if code in seen_codes:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            problems.append(f"{code}：個案代號重複")  # 中文註解：將這筆通過檢查的資料加入結果清單，供後續儲存或顯示。
        seen_codes.add(code)  # 中文註解：記錄已檢查過的個案代號，用來偵測重複資料。
        if record.get("death_date") and record.get("birth_date"):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
                if parse_date(record["death_date"]) < parse_date(record["birth_date"]):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                    problems.append(f"{code}：死亡日期早於出生日期")  # 中文註解：將這筆通過檢查的資料加入結果清單，供後續儲存或顯示。
            except ValueError:  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
                problems.append(f"{code}：日期格式錯誤")  # 中文註解：將這筆通過檢查的資料加入結果清單，供後續儲存或顯示。
        missing = [field for field in ["sex", "birth_type", "gestational_weeks", "birth_weight", "region"] if str(record.get(field, "")).strip() == ""]  # 中文註解：逐一檢查性別、出生類型、孕週、出生體重與地區欄位，將空白欄位名稱整理到 missing 清單。
        if missing:  # 中文註解：只要有必要欄位未填，就將缺漏項目加入資料品質警示。
            problems.append(f"{code}：必要欄位缺漏（{', '.join(missing)}）")  # 中文註解：將這筆通過檢查的資料加入結果清單，供後續儲存或顯示。
    return problems  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 首頁顯示本機個案管理與官方歷年統計趨勢
@app.route("/")  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def index():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    records = load_records()  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    stats = get_statistics(records)  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    causes = {}  # 中文註解：建立空字典，用來累計各種死因出現的次數；例如每遇到一筆感染死因就將感染計數加一。
    for record in records:  # 中文註解：逐筆讀取 records 清單中的個案資料；每次迴圈的 record 都代表目前正在檢查的那一筆個案。
        if record.get("death_date") and record.get("cause"):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            causes[record["cause"]] = causes.get(record["cause"], 0) + 1  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    quality = check_data_quality(records)  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    official_rates = load_official_rates()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    sync_status = load_sync_status()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    chart_years = [item["year"] for item in official_rates]  # 中文註解：取得或轉換統計年度，讓資料能依年份比較。
    chart_rates = [item["rate"] for item in official_rates]  # 中文註解：依每千名活產計算新生兒死亡率；沒有活產資料時不進行除法。
    latest_official = official_rates[-1] if official_rates else None  # 中文註解：若官方統計清單不為空，取排序後最後一筆作為最新年度資料；沒有資料時設定為 None。
    previous_official = official_rates[-2] if len(official_rates) > 1 else None  # 中文註解：至少有兩筆年度資料時，取倒數第二筆作為前一年度資料，供比較年度變化。
    rate_change = round(latest_official["rate"] - previous_official["rate"], 3) if latest_official and previous_official else None  # 中文註解：同時有最新年度與前一年度資料時，計算兩年的死亡率差值並保留三位小數。
    return render_template("index.html", records=records, stats=stats, causes=causes, quality=quality, official_rates=official_rates, sync_status=sync_status, chart_years=chart_years, chart_rates=chart_rates, latest_official=latest_official, previous_official=previous_official, rate_change=rate_change, rate_definition=RATE_DEFINITION)  # 中文註解：把整理好的資料傳給 HTML 範本，產生使用者瀏覽器看到的頁面。
# 新增出生個案資料
@app.route("/add", methods=["GET", "POST"])  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def add_record():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    if request.method == "POST":  # 中文註解：使用者送出表單時才執行新增或更新資料；一般 GET 請求只顯示表單。
        records = load_records()  # 中文註解：取得或整理系統目前使用的個案／統計資料。
        code = request.form.get("case_code", "").strip()  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        if not code:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            flash("請輸入匿名個案代號。", "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
            return redirect(url_for("add_record"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
        if any(record.get("case_code") == code for record in records):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            flash("個案代號重複，請使用不同代號。", "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
            return redirect(url_for("add_record"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
        try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
            birth_date = parse_date(request.form.get("birth_date", ""))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
            gestational_weeks = int(request.form.get("gestational_weeks", "0"))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
            birth_weight = int(request.form.get("birth_weight", "0"))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
            if not 1 <= gestational_weeks <= 45 or not 100 <= birth_weight <= 7000:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                raise ValueError("孕週或出生體重超出合理範圍")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
        except ValueError as error:  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
            flash(f"資料格式錯誤：{error}", "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
            return redirect(url_for("add_record"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
        record = {"case_code": code, "region": request.form.get("region", "").strip(), "facility": request.form.get("facility", "").strip(), "birth_date": birth_date.isoformat(), "birth_type": request.form.get("birth_type", "活產"), "sex": request.form.get("sex", "未記錄"), "gestational_weeks": gestational_weeks, "birth_weight": birth_weight, "delivery": request.form.get("delivery", "其他／未記錄"), "birth_place": request.form.get("birth_place", "院內"), "death_date": "", "death_place": "", "age_days": "", "cause": "", "icd_pm": "", "review_status": "未審查", "avoidable": "", "care_issue": "", "review_advice": "", "created_at": datetime.now().isoformat(timespec="seconds")}  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        records.append(record)  # 中文註解：將這筆通過檢查的資料加入結果清單，供後續儲存或顯示。
        save_records(records)  # 中文註解：取得或整理系統目前使用的個案／統計資料。
        flash("出生資料新增成功。", "success")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
        return redirect(url_for("index"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
    return render_template("add.html", sex_options=SEX_OPTIONS, birth_types=BIRTH_TYPES, place_options=PLACE_OPTIONS, delivery_options=DELIVERY_OPTIONS)  # 中文註解：把整理好的資料傳給 HTML 範本，產生使用者瀏覽器看到的頁面。
# 登錄指定個案的新生兒死亡通報
@app.route("/death/<case_code>", methods=["GET", "POST"])  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def report_death(case_code):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    records = load_records()  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    record = next((item for item in records if item.get("case_code") == case_code), None)  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    if record is None:  # 中文註解：找不到指定個案時，不繼續修改不存在的資料，改回首頁並提示使用者。
        flash("找不到此個案。", "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
        return redirect(url_for("index"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
    if request.method == "POST":  # 中文註解：使用者送出表單時才執行新增或更新資料；一般 GET 請求只顯示表單。
        try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
            death_date = parse_date(request.form.get("death_date", ""))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
            age_days = calculate_age_days(parse_date(record["birth_date"]), death_date)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
            if not 0 <= age_days <= 27:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                raise ValueError("死亡日期必須介於出生當日到出生後第 27 天")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
            if record.get("birth_type") != "活產":  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                raise ValueError("死產個案不能登錄為出生後新生兒死亡")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
        except ValueError as error:  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
            flash(f"死亡通報失敗：{error}", "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
            return redirect(url_for("report_death", case_code=case_code))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
        record.update({"death_date": death_date.isoformat(), "age_days": age_days, "death_period": "早期新生兒死亡" if age_days <= 6 else "晚期新生兒死亡", "death_place": request.form.get("death_place", "院內"), "cause": request.form.get("cause", "其他／不明"), "icd_pm": request.form.get("icd_pm", "").strip()})  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        save_records(records)  # 中文註解：取得或整理系統目前使用的個案／統計資料。
        flash("死亡通報資料已儲存。", "success")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
        return redirect(url_for("index"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
    return render_template("death.html", record=record, causes=CAUSES, place_options=PLACE_OPTIONS)  # 中文註解：把整理好的資料傳給 HTML 範本，產生使用者瀏覽器看到的頁面。
# 編輯死亡個案審查結果
@app.route("/review/<case_code>", methods=["GET", "POST"])  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def review_record(case_code):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    records = load_records()  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    record = next((item for item in records if item.get("case_code") == case_code), None)  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    if record is None or not record.get("death_date"):  # 中文註解：找不到指定個案時，不繼續修改不存在的資料，改回首頁並提示使用者。
        flash("找不到死亡個案，或個案尚未通報死亡。", "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
        return redirect(url_for("index"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
    if request.method == "POST":  # 中文註解：使用者送出表單時才執行新增或更新資料；一般 GET 請求只顯示表單。
        record.update({"review_status": request.form.get("review_status", "未審查"), "avoidable": request.form.get("avoidable", "未判定"), "care_issue": request.form.get("care_issue", "").strip(), "review_advice": request.form.get("review_advice", "").strip(), "reviewed_at": datetime.now().isoformat(timespec="seconds")})  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        save_records(records)  # 中文註解：取得或整理系統目前使用的個案／統計資料。
        flash("個案審查資料已更新。", "success")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
        return redirect(url_for("index"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
    return render_template("review.html", record=record, review_options=REVIEW_OPTIONS)  # 中文註解：把整理好的資料傳給 HTML 範本，產生使用者瀏覽器看到的頁面。
# 手動觸發官方資料同步，讓使用者不必等待每日排程
@app.route("/sync", methods=["POST"])  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def sync_now():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    success, message = sync_official_data()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    flash(message, "success" if success else "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
    return redirect(url_for("index"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
# 匯入使用者從官方網站下載的 CSV 或 XLSX 歷年統計檔
@app.route("/official/upload", methods=["POST"])  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def upload_official_file():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    uploaded = request.files.get("official_file")  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    if not uploaded or not uploaded.filename:  # 中文註解：沒有選擇上傳檔案時，不進行匯入，直接返回首頁。
        flash("請先選擇官方 CSV 或 XLSX 檔案。", "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
        return redirect(url_for("index"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
    try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
        raw = uploaded.read()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        filename = uploaded.filename.lower()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        if filename.endswith(".xlsx"):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            rows = parse_official_workbook(raw)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        elif filename.endswith(".csv"):  # 中文註解：前一個條件不成立時，再檢查這個替代條件，決定接下來要採用哪種處理方式。
            decoded = raw.decode("utf-8-sig")  # 中文註解：執行這項資料整理或設定，供後續流程使用。
            rows = []  # 中文註解：執行這項資料整理或設定，供後續流程使用。
            for item in csv.DictReader(io.StringIO(decoded)):  # 中文註解：將 CSV 文字轉成可逐列讀取的資料，每次迴圈的 item 都是一筆匯入紀錄。
                year = parse_year(item.get("year") or item.get("年度") or item.get("年別"))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
                rate = numeric_value(item.get("rate") or item.get("新生兒死亡率") or item.get("死亡率"))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
                deaths = numeric_value(item.get("deaths") or item.get("新生兒死亡數") or item.get("死亡數"))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
                if year and rate is not None:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                    rows.append({"year": year, "rate": round(rate, 3), "deaths": int(deaths) if deaths is not None else None, "source": "使用者匯入的官方統計檔"})  # 中文註解：將這筆通過檢查的資料加入結果清單，供後續儲存或顯示。
            if not rows:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
                raise ValueError("CSV 欄位請使用 year、rate、deaths，或年度、死亡率、新生兒死亡數。")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
        else:  # 中文註解：執行這項資料整理或設定，供後續流程使用。
            raise ValueError("目前只接受 .csv 或 .xlsx 檔案。")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
        write_json(OFFICIAL_FILE, sorted(rows, key=lambda item: item["year"]))  # 中文註解：依指定欄位排序資料，讓畫面呈現的年度或國家順序一致。
        status = load_sync_status()  # 中文註解：更新同步狀態，讓首頁能顯示最近檢查時間與結果。
        status.update({"last_success": datetime.now().astimezone().isoformat(timespec="seconds"), "message": f"手動匯入成功，共 {len(rows)} 筆年度資料。", "source": "使用者匯入的官方統計檔", "record_count": len(rows), "error": ""})  # 中文註解：記錄目前日期與時間，方便追蹤資料建立或同步的時間點。
        write_json(SYNC_FILE, status)  # 中文註解：將最新資料寫回 JSON 檔，讓系統重新啟動後仍能保留這次更新。
        flash(status["message"], "success")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
    except Exception as error:  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
        flash(f"匯入失敗：{error}", "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
    return redirect(url_for("index"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
# 匯出本機手動管理個案的去識別化 CSV
@app.route("/export")  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def export_csv():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    records = load_records()  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    output = io.StringIO()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    fields = ["case_code", "region", "facility", "birth_date", "birth_type", "sex", "gestational_weeks", "birth_weight", "delivery", "birth_place", "death_date", "age_days", "death_period", "death_place", "cause", "icd_pm", "review_status"]  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    writer = csv.DictWriter(output, fieldnames=fields, extrasaction="ignore")  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    writer.writeheader()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    writer.writerows(records)  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    memory_file = io.BytesIO(output.getvalue().encode("utf-8-sig"))  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    memory_file.seek(0)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    return send_file(memory_file, mimetype="text/csv", as_attachment=True, download_name="neonatal_records.csv")  # 中文註解：將整理完成的資料清單交回呼叫這個函式的程式繼續使用。
# 啟動網站時建立資料檔案並啟動每日官方資料檢查排程
@app.get("/health")  # 中文註解：提供 Render 健康檢查網址，平台可確認網站是否正常回應。
def health_check():  # 中文註解：回傳簡短狀態，避免健康檢查觸發外部資料下載。
    return {"status": "ok", "service": "neonatal-mortality-system"}, 200  # 中文註解：以 HTTP 200 表示網站程序正常。

if __name__ == "__main__":  # 中文註解：只有直接執行 app.py 時才啟動本機開發伺服器；Render 會由 Gunicorn 載入 app 物件。
    ensure_files()  # 中文註解：啟動前先建立本機或雲端持久化資料檔案。
    start_daily_sync()  # 中文註解：本機單程序執行時啟動每日檢查；Render 正式環境請改用外部排程以免多個 Worker 重複執行。
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)  # 中文註解：監聽所有網路介面並讀取平台指定 PORT，讓 Render 能連入網站。
