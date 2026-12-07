# 匯入 Flask Blueprint 與頁面渲染、請求及提示功能
from flask import Blueprint, render_template, request, redirect, url_for, flash, Response  # 中文註解：將後端整理好的資料交給指定 HTML 範本，產生網頁內容。
# 匯入日期時間、JSON、CSV、記憶體檔案及路徑工具
from datetime import datetime  # 中文註解：載入後續程式會使用的模組或工具。
import json  # 中文註解：載入後續程式會使用的模組或工具。
import csv  # 中文註解：載入後續程式會使用的模組或工具。
import io  # 中文註解：載入後續程式會使用的模組或工具。
import re  # 中文註解：支援以多種中英文標點分隔國家名稱。
import os  # 中文註解：讀取 Render 提供的 DATA_DIR 環境變數，決定資料保存位置。
from pathlib import Path  # 中文註解：載入後續程式會使用的模組或工具。
# 匯入 requests 以連線世界銀行公開 API
import requests  # 中文註解：載入後續程式會使用的模組或工具。
# 建立全球資料功能的 Blueprint，方便整合到原有 Flask 系統
global_bp = Blueprint("global_data", __name__)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
# 取得本模組所在專案目錄
BASE_DIR = Path(__file__).resolve().parent  # 中文註解：組合專案中的檔案路徑，讓程式不必依賴使用者電腦的固定資料夾位置。
# 設定全球資料快取檔案路徑
DATA_DIR = Path(os.environ.get("DATA_DIR", str(BASE_DIR / "data"))).expanduser()  # 中文註解：與主程式共用 Render 持久化磁碟資料夾。
CACHE_FILE = DATA_DIR / "global_neonatal_rates.json"  # 中文註解：將全球統計快取存到持久化資料夾，避免重新部署後遺失。
# 設定世界銀行新生兒死亡率指標代碼（SDG 3.2.2）
INDICATOR_CODE = "SH.DYN.NMRT"  # 中文註解：執行這項資料整理或設定，供後續流程使用。
# 設定世界銀行 API 網址，取得所有國家與所有可用年度
API_URL = f"https://api.worldbank.org/v2/country/all/indicator/{INDICATOR_CODE}"  # 中文註解：執行這項資料整理或設定，供後續流程使用。
# 設定統計單位文字
UNIT_TEXT = "每 1,000 名活產新生兒（‰）"  # 中文註解：執行這項資料整理或設定，供後續流程使用。
# 建立資料資料夾與初始快取檔案
def ensure_cache():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    CACHE_FILE.parent.mkdir(parents=True, exist_ok=True)  # 中文註解：建立資料夾，確保 Render 第一次掛載空白磁碟時可以寫入快取。
    if not CACHE_FILE.exists():  # 中文註解：只在雲端磁碟尚無全球快取時初始化，不覆蓋已更新的資料。
        seed_file = BASE_DIR / "data" / "global_neonatal_rates.json"  # 中文註解：指定專案附帶的全球資料初始快取檔。
        if seed_file.exists() and seed_file.resolve() != CACHE_FILE.resolve():  # 中文註解：當資料夾位置不同且有初始檔時，先複製原有資料。
            CACHE_FILE.write_text(seed_file.read_text(encoding="utf-8"), encoding="utf-8")  # 中文註解：將初始快取複製到持久化磁碟。
        else:  # 中文註解：沒有可複製的初始檔時，建立空的快取結構。
            CACHE_FILE.write_text(json.dumps({"records": [], "last_updated": "", "source": API_URL}, ensure_ascii=False, indent=2), encoding="utf-8")  # 中文註解：建立符合系統預期格式的空快取。
# 讀取本機全球資料快取
def read_cache():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    ensure_cache()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
        return json.loads(CACHE_FILE.read_text(encoding="utf-8"))  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
    except (OSError, json.JSONDecodeError):  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
        return {"records": [], "last_updated": "", "source": API_URL}  # 中文註解：將整理完成的資料清單交回呼叫這個函式的程式繼續使用。
# 儲存全球資料快取與更新時間
def write_cache(records):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    payload = {"records": records, "last_updated": datetime.now().astimezone().isoformat(timespec="seconds"), "source": API_URL, "indicator": INDICATOR_CODE}  # 中文註解：記錄目前日期與時間，方便追蹤資料建立或同步的時間點。
    CACHE_FILE.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")  # 中文註解：將整理後的內容寫入檔案，作為下次啟動仍可讀取的本機資料。
    return payload  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 從世界銀行 API 下載全部可用國家與年度的死亡率資料
def fetch_world_bank_data():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    params = {"format": "json", "per_page": 20000, "date": "1960:2030"}  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    response = requests.get(API_URL, params=params, timeout=60, headers={"User-Agent": "NeonatalMortalityClassProject/4.0"})  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    response.raise_for_status()  # 中文註解：若伺服器回傳 HTTP 錯誤狀態，就立即產生例外，避免把錯誤頁面當成正常資料。
    payload = response.json()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    if not isinstance(payload, list) or len(payload) < 2 or not isinstance(payload[1], list):  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
        raise ValueError("世界銀行 API 回傳格式不符合預期。")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
    records = []  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    for item in payload[1]:  # 中文註解：逐筆讀取世界銀行 API 回傳的年度資料；每個 item 通常代表某國某一年的一筆統計值。
        country = item.get("country") or {}  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        region = item.get("region") or {}  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        value = item.get("value")  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        year = item.get("date")  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        if value is None or not year or not country.get("id"):  # 中文註解：沒有數值代表官方資料缺值，不能當成有效死亡率計算。
            continue  # 中文註解：目前這筆資料不符合分析條件，跳過它並直接檢查下一筆。
        if region.get("id") == "NA":  # 中文註解：排除世界銀行標示為無區域分類的彙總項目，避免把區域合計誤當國家。
            continue  # 中文註解：目前這筆資料不符合分析條件，跳過它並直接檢查下一筆。
        try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
            rate = float(value)  # 中文註解：依每千名活產計算新生兒死亡率；沒有活產資料時不進行除法。
            year_number = int(year)  # 中文註解：取得或轉換統計年度，讓資料能依年份比較。
        except (TypeError, ValueError):  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
            continue  # 中文註解：目前這筆資料不符合分析條件，跳過它並直接檢查下一筆。
        records.append({"country_code": country.get("id"), "country": country.get("value", "未知國家"), "year": year_number, "rate": round(rate, 3), "unit": UNIT_TEXT, "source": "World Bank WDI / UN IGME"})  # 中文註解：將這筆通過檢查的資料加入結果清單，供後續儲存或顯示。
    if not records:  # 中文註解：API 雖然有回應，但沒有任何有效紀錄時視為資料取得失敗。
        raise ValueError("API 已連線，但沒有取得可用的新生兒死亡率資料。")  # 中文註解：遇到不合理或無法繼續處理的資料時，主動產生錯誤，交由上層統一處理。
    records.sort(key=lambda row: (row["country"].casefold(), row["year"]))  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    return records  # 中文註解：將整理完成的資料清單交回呼叫這個函式的程式繼續使用。
# 取得全球資料；快取不存在時先嘗試下載，下載失敗則回傳快取內容
def get_records(force_refresh=False):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    cached = read_cache()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    if force_refresh or not cached.get("records"):  # 中文註解：使用者要求強制更新，或本機尚無快取資料時，才向世界銀行重新下載。
        try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
            fresh_records = fetch_world_bank_data()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
            return write_cache(fresh_records), "官方資料同步成功。"  # 中文註解：將整理完成的資料清單交回呼叫這個函式的程式繼續使用。
        except Exception as error:  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
            if cached.get("records"):  # 中文註解：線上更新失敗但本機已有舊資料時，改用快取，避免整個頁面沒有資料可看。
                return cached, f"線上更新失敗，已改用上次快取資料：{error}"  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
            return cached, f"目前無法連線取得官方資料：{error}"  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
    return cached, "已載入本機快取資料；可按更新按鈕檢查最新官方資料。"  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 將世界銀行英文國名、中文國名及常見別名建立對照表，讓查詢可以使用中英文
COUNTRY_ZH = {"Taiwan": "台灣", "Taiwan, China": "台灣", "China": "中國", "India": "印度", "Nigeria": "奈及利亞", "Pakistan": "巴基斯坦", "Afghanistan": "阿富汗", "Somalia": "索馬利亞", "South Sudan": "南蘇丹", "Zimbabwe": "辛巴威", "Liberia": "賴比瑞亞", "Niger": "尼日", "Guinea-Bissau": "幾內亞比索", "Central African Republic": "中非共和國", "Chad": "查德", "Sierra Leone": "獅子山", "Guinea": "幾內亞", "Lesotho": "賴索托", "Benin": "貝南", "Cameroon": "喀麥隆", "Cote d'Ivoire": "象牙海岸", "Ethiopia": "衣索比亞", "Uganda": "烏干達", "Tanzania": "坦尚尼亞", "Kenya": "肯亞", "Bangladesh": "孟加拉", "Indonesia": "印尼", "Japan": "日本", "Korea, Rep.": "南韓", "United States": "美國", "United Kingdom": "英國", "Dominica": "多米尼克", "Dominican Republic": "多明尼加共和國", "Brazil": "巴西", "Mexico": "墨西哥", "Canada": "加拿大", "Australia": "澳洲", "New Zealand": "紐西蘭", "France": "法國", "Germany": "德國", "Italy": "義大利", "Spain": "西班牙", "Portugal": "葡萄牙", "Netherlands": "荷蘭", "Belgium": "比利時", "Switzerland": "瑞士", "Sweden": "瑞典", "Norway": "挪威", "Denmark": "丹麥", "Finland": "芬蘭", "Iceland": "冰島", "Ireland": "愛爾蘭", "Poland": "波蘭", "Ukraine": "烏克蘭", "Russian Federation": "俄羅斯", "Türkiye": "土耳其", "Turkey": "土耳其", "Saudi Arabia": "沙烏地阿拉伯", "United Arab Emirates": "阿拉伯聯合大公國", "Israel": "以色列", "Iran, Islamic Rep.": "伊朗", "Iraq": "伊拉克", "Egypt, Arab Rep.": "埃及", "South Africa": "南非", "Ghana": "迦納", "Senegal": "塞內加爾", "Mali": "馬利", "Burkina Faso": "布吉納法索", "Rwanda": "盧安達", "Burundi": "蒲隆地", "Malawi": "馬拉威", "Zambia": "尚比亞", "Mozambique": "莫三比克", "Madagascar": "馬達加斯加", "Thailand": "泰國", "Vietnam": "越南", "Viet Nam": "越南", "Malaysia": "馬來西亞", "Singapore": "新加坡", "Philippines": "菲律賓", "Sri Lanka": "斯里蘭卡", "Nepal": "尼泊爾", "Cambodia": "柬埔寨", "Lao PDR": "寮國", "Myanmar": "緬甸", "Korea, Dem. People's Rep.": "北韓", "Hong Kong SAR, China": "香港", "Macao SAR, China": "澳門"}  # 中文註解：儲存常見國家與地區的繁體中文名稱。
# 建立中文名稱及常見別名對應到世界銀行國家代碼的表格
COUNTRY_ALIASES = {"台灣": ["Taiwan", "Taiwan, China", "TW"], "臺灣": ["Taiwan", "Taiwan, China", "TW"], "中華民國": ["Taiwan", "Taiwan, China", "TW"], "中國": ["China", "CN"], "美國": ["United States", "United States of America", "US"], "英國": ["United Kingdom", "UK", "GB"], "南韓": ["Korea, Rep.", "South Korea", "KOR"], "韓國": ["Korea, Rep.", "South Korea", "KOR"], "北韓": ["Korea, Dem. People's Rep."], "俄羅斯": ["Russian Federation", "Russia"], "土耳其": ["Türkiye", "Turkey"], "越南": ["Vietnam", "Viet Nam"], "伊朗": ["Iran, Islamic Rep.", "Iran"], "埃及": ["Egypt, Arab Rep.", "Egypt"], "奈及利亞": ["Nigeria"], "尼日利亞": ["Nigeria"], "巴基斯坦": ["Pakistan"], "南蘇丹": ["South Sudan"], "索馬利亞": ["Somalia"], "辛巴威": ["Zimbabwe"], "賴比瑞亞": ["Liberia"], "幾內亞比索": ["Guinea-Bissau"], "多米尼克": ["Dominica"], "多明尼加": ["Dominican Republic"], "日本": ["Japan", "JP"], "印度": ["India", "IN"], "澳洲": ["Australia", "AU"], "加拿大": ["Canada", "CA"], "巴西": ["Brazil", "BR"], "德國": ["Germany", "DE"], "法國": ["France", "FR"], "義大利": ["Italy"], "意大利": ["Italy"], "西班牙": ["Spain"], "泰國": ["Thailand"], "印尼": ["Indonesia"], "菲律賓": ["Philippines"], "新加坡": ["Singapore"], "馬來西亞": ["Malaysia"], "紐西蘭": ["New Zealand"], "南非": ["South Africa"], "阿富汗": ["Afghanistan"], "孟加拉": ["Bangladesh"], "尼日": ["Niger"], "肯亞": ["Kenya"], "衣索比亞": ["Ethiopia"], "烏干達": ["Uganda"], "坦尚尼亞": ["Tanzania"], "迦納": ["Ghana"], "查德": ["Chad"], "獅子山": ["Sierra Leone"]}  # 中文註解：支援繁體中文、常見異體及國家代碼輸入。
# 統一文字格式，忽略大小寫與多餘空白以提升國名比對成功率
def normalize_country_text(value):  # 中文註解：正規化使用者輸入的國家名稱。
    import unicodedata  # 中文註解：匯入 Unicode 正規化工具。
    return unicodedata.normalize("NFKC", str(value or "")).strip().casefold().replace(" ", "")  # 中文註解：統一全半形、去除空白並忽略英文大小寫。
# 將使用者輸入的中英文國名解析成世界銀行資料內的正式國名
# 將輸入國名比對至資料庫中的正式國名，支援中文、英文、別名及 ISO 代碼
def resolve_country_names(input_names, records):  # 中文註解：解析多國比較表單輸入的國家名稱。
    available = {}  # 中文註解：建立可查詢的國名索引。
    for row in records:  # 中文註解：逐筆處理全球國家年度資料；每次迴圈的 row 都代表某國某一年的新生兒死亡率紀錄。
        available[normalize_country_text(row["country"])] = row["country"]  # 中文註解：加入世界銀行英文正式名稱。
        available[normalize_country_text(row["country_code"])] = row["country"]  # 中文註解：加入國家代碼。
        available[normalize_country_text(display_country(row["country"]))] = row["country"]  # 中文註解：加入畫面使用的中文名稱。
    resolved = []  # 中文註解：建立成功解析的國家清單。
    unmatched = []  # 中文註解：建立無法辨識的輸入清單。
    for raw_name in input_names:  # 中文註解：逐一處理使用者輸入的國家名稱；每次迴圈只解析一個名稱，例如「台灣」或「Japan」。
        key = normalize_country_text(raw_name)  # 中文註解：正規化目前輸入文字。
        candidates = [raw_name] + COUNTRY_ALIASES.get(str(raw_name).strip(), [])  # 中文註解：加入中文別名對應的英文名稱或代碼。
        matched = next((available.get(normalize_country_text(item)) for item in candidates if available.get(normalize_country_text(item))), None)  # 中文註解：依序尋找資料庫中的正式國名。
        if matched is None:  # 中文註解：若完全找不到相符國家。
            matched = next((name for name in set(available.values()) if key and (key in normalize_country_text(name) or normalize_country_text(display_country(name)) in key)), None)  # 中文註解：再嘗試以部分英文或中文名稱比對。
        if matched and matched not in resolved:  # 中文註解：避免重複加入同一個國家。
            resolved.append(matched)  # 中文註解：加入成功辨識的正式國名。
        elif not matched:  # 中文註解：若仍無法辨識。
            unmatched.append(raw_name)  # 中文註解：記錄未辨識的輸入供畫面提示。
    return resolved, unmatched  # 中文註解：回傳正式國名清單及未辨識文字。
# 取得國家顯示名稱，沒有對照時保留世界銀行英文名稱
def display_country(name):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    return COUNTRY_ZH.get(name, name)  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
# 整理各國最新年度資料，並排除世界或區域合計值
def latest_by_country(records):  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    latest = {}  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    for row in records:  # 中文註解：逐筆處理全球國家年度資料；每次迴圈的 row 都代表某國某一年的新生兒死亡率紀錄。
        code = row["country_code"]  # 中文註解：執行這項資料整理或設定，供後續流程使用。
        if code not in latest or row["year"] > latest[code]["year"]:  # 中文註解：先檢查這個條件是否成立，再決定要執行哪個分支，避免不符合條件的資料繼續處理。
            latest[code] = row  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    return sorted(latest.values(), key=lambda row: row["rate"], reverse=True)  # 中文註解：回傳整理並排序後的結果，讓後續畫面或統計能依固定順序使用。
# 建立全球資料庫首頁，支援國家搜尋、年份範圍與多國比較
@global_bp.route("/global")  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def global_home():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    cache, notice = get_records()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    records = cache.get("records", [])  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    countries = sorted({row["country"] for row in records}, key=str.casefold)  # 中文註解：先用集合去除重複國名，再依英文大小寫不敏感的方式排序，產生國家選單。
    query = request.args.get("q", "").strip().casefold()  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    selected_country = request.args.get("country", "").strip()  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    compare_text = request.args.get("compare", "").strip()  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    compare_inputs = [name.strip() for name in re.split(r"[,，、;；\n\r]+", compare_text) if name.strip()]  # 中文註解：將輸入文字依中英文逗號、頓號、分號或換行切成多個國名，並排除空白項目。
    compare_names, compare_unmatched = resolve_country_names(compare_inputs, records)  # 中文註解：將中文或英文國名轉換成資料庫正式名稱。
    try:  # 中文註解：將可能發生格式或網路錯誤的操作放在保護區塊中，發生問題時交由 except 處理。
        start_year = int(request.args.get("start_year", "2000"))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
        end_year = int(request.args.get("end_year", "2030"))  # 中文註解：從表單或資料字典安全取得欄位內容；若欄位不存在，就使用指定的預設值。
    except ValueError:  # 中文註解：捕捉這一類錯誤，讓程式能顯示原因或使用備援資料，而不是直接中斷。
        start_year, end_year = 2000, 2030  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    start_year = max(1960, min(start_year, 2030))  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    end_year = max(start_year, min(end_year, 2030))  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    latest_rows = latest_by_country(records)  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    latest_common_year = max((row["year"] for row in records), default=None)  # 中文註解：從所有全球資料中找出目前資料集包含的最大年度，作為最新可用年度。
    ranking = sorted([row for row in records if row["year"] == latest_common_year], key=lambda row: row["rate"], reverse=True) if latest_common_year else []  # 中文註解：先挑出最新年度的各國資料，再依死亡率由高到低排序，供全球排名表使用。
    country_rows = [row for row in latest_rows if query in row["country"].casefold() or query in display_country(row["country"]).casefold()]  # 中文註解：從各國最新資料中篩選英文國名或中文顯示名稱包含搜尋文字的國家。
    history = [row for row in records if row["country"] == selected_country and start_year <= row["year"] <= end_year]  # 中文註解：從全球資料中挑出指定國家且年度落在使用者選擇範圍內的紀錄，供單一國家趨勢圖使用。
    compare_rows = [row for row in records if row["country"] in compare_names and start_year <= row["year"] <= end_year]  # 中文註解：從全球資料中挑出已辨識的比較國家，並限制在指定起訖年度內，供多國折線圖使用。
    history.sort(key=lambda row: row["year"])  # 中文註解：取得或轉換統計年度，讓資料能依年份比較。
    compare_rows.sort(key=lambda row: (row["country"], row["year"]))  # 中文註解：取得或轉換統計年度，讓資料能依年份比較。
    return render_template("global.html", countries=countries, country_rows=country_rows, ranking=ranking[:10], latest_common_year=latest_common_year, selected_country=selected_country, history=history, compare_rows=compare_rows, compare_names=compare_names, compare_text=compare_text, compare_labels={name: display_country(name) for name in compare_names}, compare_unmatched=compare_unmatched, start_year=start_year, end_year=end_year, query=query, cache=cache, notice=notice, display_country=display_country, unit_text=UNIT_TEXT, source_url="https://data.worldbank.org/indicator/SH.DYN.NMRT")  # 中文註解：把整理好的資料傳給 HTML 範本，產生使用者瀏覽器看到的頁面。
# 依最新死亡率級距提供政策改善優先順序；這是公共衛生規劃提示，不是對該國成因的診斷。
def solution_profile(rate):  # 中文註解：依死亡率高低選擇改善優先級與建議措施。
    if rate <= 12:  # 中文註解：達到 SDG 3.2.2 全球目標門檻。
        return {"level": "已達 SDG 目標", "priority": "維持成果並縮小國內差距", "actions": ["維持高品質產前檢查、分娩照護與新生兒急救訓練", "監測偏遠地區、低收入家庭與族群間的照護落差", "持續追蹤早產兒照護、母乳支持與感染預防成效"]}
    if rate <= 20:  # 中文註解：高於目標但差距相對較小，優先補強照護連續性。
        return {"level": "略高於目標", "priority": "補強高風險孕產婦與新生兒照護連續性", "actions": ["提高早期產前檢查及高風險妊娠轉診完成率", "確保每次分娩都有受訓人員及基本新生兒復甦設備", "建立出院後 48 小時內及第 7、28 天追蹤與母乳支持"]}
    if rate <= 30:  # 中文註解：中度偏高，需同時強化產前、分娩與出生後照護。
        return {"level": "中度偏高", "priority": "強化基層分娩照護及新生兒急救能力", "actions": ["擴大可近性產前照護，及早辨識早產、感染及妊娠併發症", "在分娩機構落實新生兒復甦、保暖、早期母乳餵養與感染控制", "建立 24 小時轉診聯絡、救護運輸及具新生兒照護能力的轉診中心"]}
    if rate <= 40:  # 中文註解：高死亡率國家應優先處理基礎照護可近性與品質。
        return {"level": "偏高", "priority": "優先投資基本孕產婦與新生兒照護服務", "actions": ["改善偏遠地區產前檢查、受訓接生人員及緊急產科服務可近性", "提供氧氣、保暖設備、復甦器材、抗生素及基本早產兒照護", "推動袋鼠式護理、母乳支持、臍帶與手部衛生及早期感染辨識"]}
    return {"level": "非常高", "priority": "啟動跨部門母嬰健康強化計畫", "actions": ["優先確保孕產婦能在具備緊急產科與新生兒照護能力的機構生產", "擴充新生兒急救、早產兒照護、感染診治及轉診運輸資源", "針對死亡個案進行保密審查，找出可避免因素並按季追蹤改善"]}

@global_bp.route("/global/solutions")  # 中文註解：新增各國死亡率分析與改善方案頁面。
def country_solutions():  # 中文註解：將每個國家的最新可用資料轉成公共衛生改善建議。
    cache, notice = get_records()  # 中文註解：載入全球死亡率資料；若線上更新失敗則沿用快取。
    latest = latest_by_country(cache.get("records", []))  # 中文註解：每個國家只保留最新年度，避免混用不同國家的年度數據。
    rows = []  # 中文註解：建立準備傳送到網頁的分析結果清單。
    for row in latest:  # 中文註解：逐國分析最新可用死亡率。
        profile = solution_profile(float(row["rate"]))  # 中文註解：依死亡率級距選取改善優先級與措施。
        rows.append({**row, **profile, "display_name": display_country(row["country"]), "gap": round(float(row["rate"]) - 12, 3)})  # 中文註解：合併國家資料、中文名稱、目標差距及改善建議。
    rows.sort(key=lambda item: item["rate"], reverse=True)  # 中文註解：將死亡率較高的國家排在前面，方便優先檢視。
    query = request.args.get("q", "").strip().casefold()  # 中文註解：讀取搜尋條件，支援中英文國名篩選。
    if query:  # 中文註解：使用者輸入國名時才進行篩選。
        rows = [row for row in rows if query in row["country"].casefold() or query in row["display_name"].casefold() or query in row["country_code"].casefold()]  # 中文註解：依英文名、中文名或國家代碼過濾結果。
    return render_template("solutions.html", rows=rows, query=request.args.get("q", ""), notice=notice, last_updated=cache.get("last_updated", ""))  # 中文註解：將分析結果交給改善方案頁面顯示。

# 讓使用者手動觸發世界銀行全球資料更新
@global_bp.route("/global/sync", methods=["POST"])  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def global_sync():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    cache, message = get_records(force_refresh=True)  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    flash(message, "success" if cache.get("records") and "成功" in message else "error")  # 中文註解：在網頁顯示操作結果或錯誤原因，讓使用者知道系統是否完成這項操作。
    return redirect(url_for("global_data.global_home"))  # 中文註解：完成處理後重新導向指定頁面，避免重新整理時重複送出表單。
# 匯出目前快取中的完整全球資料 CSV
@global_bp.route("/global/export")  # 中文註解：設定這個函式對應的網站網址與 HTTP 方法，讓瀏覽器能透過路由呼叫它。
def global_export():  # 中文註解：定義一個可重複使用的功能；括號內是呼叫時需要提供的資料。
    cache = read_cache()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    output = io.StringIO()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    writer = csv.DictWriter(output, fieldnames=["country_code", "country", "year", "rate", "unit", "source"])  # 中文註解：依每千名活產計算新生兒死亡率；沒有活產資料時不進行除法。
    writer.writeheader()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    writer.writerows(cache.get("records", []))  # 中文註解：取得或整理系統目前使用的個案／統計資料。
    content = "\ufeff" + output.getvalue()  # 中文註解：執行這項資料整理或設定，供後續流程使用。
    return Response(content, mimetype="text/csv", headers={"Content-Disposition": "attachment; filename=global_neonatal_mortality.csv"})  # 中文註解：將目前函式計算或整理出的結果交回呼叫端，供下一個步驟使用。
