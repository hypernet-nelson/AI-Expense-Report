# -*- coding: utf-8 -*-
"""AI智能報帳系統（核心）：讀 Excel -> 檢查 -> 登入 WebCRM -> 新增申請單 -> 逐列填單身。

填完後不存檔、不結束編輯，瀏覽器留著給使用者自己檢查。
網址、帳號、密碼都由操作視窗輸入後存在 config.json（密碼以 Windows 帳戶加密）。
測試用：python crm_fill.py 檔案.xlsx [--doc 既有單號] [--headless] [--no-keep] [--shot 截圖.png]
"""
import argparse
import base64
import ctypes
import ctypes.wintypes
import datetime
import hashlib
import html
import re
import unicodedata
import io
import json
import os
import sys
import threading
import time
import warnings as _warnings

import openpyxl
from playwright.sync_api import sync_playwright

APP_NAME = "AI智能報帳系統"
APP_VERSION = "1.10"
# 打包成執行檔時，設定、紀錄、範本都放在執行檔旁邊（不是放在解壓縮的暫存位置）
BASE_DIR = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
HISTORY_PATH = os.path.join(BASE_DIR, "history.json")
LOG_DIR = os.path.join(BASE_DIR, "logs")
REPORT_DIR = os.path.join(BASE_DIR, "填寫結果")
TEMPLATE_PATH = os.path.join(BASE_DIR, "表格範本", "費用申請單範本.xlsx")

DEFAULT_CONFIG = {
    "url": "",
    "account": "",
    "password_enc": "",
    "remember_password": True,
    "company": "",
    "form_type": "141",
    "browser_channel": "msedge",
    "seconds_per_row": 4,
    "column_widths": {},          # 使用者在表格拖拉調過的欄寬（欄位名稱 → 寬度）
    "mileage_rate": 6.19,
    # Google 日曆與里程
    "ical_url_enc": "",           # 私人 iCal 網址（等同日曆的鑰匙，加密存放）
    "start_name": "圓方科技",
    "start_address": "臺北市內湖區湖元里民權東路六段15巷16號",
    "distance_mode": "average",   # average（最近＋最遠）÷2、shortest、longest
    "mileage_mode": "farthest",   # farthest：只算當天最遠（起點→最遠→起點）；chain：依序串接每個地點；each：每個地點各自來回
    "round_trip": True,           # chain 模式：回程公里數加在當天最後一筆
    "default_category": "3B",
    "default_item": "593010",
    "parking_item": "593013",     # 行程說明欄寫「停車費 60」時，另外一筆用這個項目代號
    "consumable_item": "5901",    # 行程說明欄寫「耗材 80 壓條」時，另外一筆用這個項目代號（備註＝品項）
    "etc_item": "593014",         # 行程說明欄寫「ETC 60」時，另外一筆用這個項目代號（工程-過路費 eTag）
    "mileage_items": ["593010", "593011"],  # 要填里程數（油資）：沒填會黃色提醒，仍可上傳
    "mileage_optional_items": ["593012", "613010", "613011", "613012"],  # 里程數可填可不填：不擋也不提醒
    # 其他項目（停車費、耗材…）不用填里程數，填了只提醒，上傳時略過
    # 標題包含這些文字的日曆行程不列入（比對時不管括號、空白、全形半形、大小寫）
    "exclude_keywords": ["[工一組小組會議]", "[會議]工程業務協調會議", "[小組會議]", "[值班]", "工一組周會議", "[請假]",
                         "[健康檢查]"],
    "allowed_categories": ["3B"],
    "allowed_items": ["5901", "5911", "593010", "593011", "593012", "593013", "593014", "593015", "593016",
                      "6111", "613010", "613011", "613012", "613013", "613014", "613015", "613016"],
}

# 範本「代號對照」用的名稱（2026-10-13 從 CRM 實際帶出的名稱；清單裡沒有的代號名稱留空）
CATEGORY_NAMES = {"3B": "費用項目"}
ITEM_NAMES = {
    "5901": "耗材", "5911": "工程-交際費", "593010": "工程-油資(一般)", "593011": "工程-油資(主管)",
    "593012": "工程-油資(機車)", "593013": "工程-停車費", "593014": "工程-過路費 eTag", "593015": "工程-計程車資",
    "593016": "工程-鐵公路與捷運 (大眾運輸)", "6111": "業務-交際費", "613010": "業務-油資(一般)",
    "613011": "業務-油資(主管)", "613012": "業務-油資(機車)", "613013": "業務-停車費", "613014": "業務-過路費 eTag",
    "613015": "業務-計程車資", "613016": "業務-鐵公路與捷運 (大眾運輸)",
}
TEMPLATE_ROWS = 200  # 範本預先做好格式與限制的列數
MILEAGE_RATE = 6.19  # 範本預設的油資補助（元/公里）：115 年下半年。範本裡可以直接改
TEMPLATE_DATE_DAYS = 120  # 範本日期下拉選單列出最近幾天
DATE_FORMAT = 'yyyy/mm/dd" ("aaa")"'  # 顯示成 2026/10/12 (週一)

# 一律禁止的類別代號（就算設定頁的允許清單被加回去也不行）：3C 搭配不了任何費用項目代號
BLOCKED_CATEGORIES = ["3C"]

# Excel 第一列的欄位（順序同 CRM 單身）
EXCEL_HEADERS = ["序號", "資料來源", "來源單號", "客戶名稱", "日期", "類別代號", "類別名稱", "項目代號", "項目名稱",
                 "里程數", "原幣金額", "本幣金額", "專案代號", "備註"]
# 會填進 CRM 的欄位（依 CRM 單身由左到右的順序填）
FILL_COLUMNS = ["來源單號", "客戶名稱", "日期", "類別代號", "項目代號", "里程數", "原幣金額", "專案代號", "備註"]
# 系統自動帶出、Excel 不用填的欄位
AUTO_COLUMNS = ["序號", "資料來源", "類別名稱", "項目名稱", "本幣金額"]
REQUIRED_COLUMNS = ["日期", "類別代號", "項目代號", "原幣金額"]
# 填完後要檢查有沒有自動帶出的欄位
DEPENDENT = {"類別代號": "類別名稱", "項目代號": "項目名稱", "原幣金額": "本幣金額"}
# 讀不到表頭時使用的欄位位置
FALLBACK_HEADERS = {"來源單號": 2, "客戶名稱": 3, "日期": 4, "類別代號": 5, "類別名稱": 6, "項目代號": 7,
                    "項目名稱": 8, "里程數": 9, "原幣金額": 10, "本幣金額": 11, "專案代號": 12, "備註": 13}

GRID = "GridUserControl1"


class FillError(Exception):
    pass


class Stopped(Exception):
    pass


# ── 設定 ────────────────────────────────────────────────────────────────────────

class _Blob(ctypes.Structure):
    _fields_ = [("cbData", ctypes.wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]


def _dpapi(data, encrypt):
    """用目前 Windows 登入帳戶加解密；換一台電腦或換使用者就解不開。"""
    buf = ctypes.create_string_buffer(data, len(data))
    src = _Blob(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out = _Blob()
    func = ctypes.windll.crypt32.CryptProtectData if encrypt else ctypes.windll.crypt32.CryptUnprotectData
    if not func(ctypes.byref(src), None, None, None, None, 0, ctypes.byref(out)):
        raise OSError("DPAPI failed")
    try:
        return ctypes.string_at(out.pbData, out.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(out.pbData)


def encrypt_password(text):
    return base64.b64encode(_dpapi(text.encode("utf-8"), True)).decode("ascii") if text else ""


def decrypt_password(token):
    if not token:
        return ""
    try:
        return _dpapi(base64.b64decode(token), False).decode("utf-8")
    except Exception:
        return ""  # 換了電腦或 Windows 帳戶：請使用者重新輸入


def load_config():
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                cfg.update(json.load(f))
        except (ValueError, OSError):
            pass
    if cfg.get("password"):  # 舊版存的明碼：轉成加密
        cfg["password_enc"] = encrypt_password(cfg["password"])
    cfg.pop("password", None)
    if cfg.get("ical_url"):  # 不小心存成明碼的日曆網址：轉成加密
        cfg["ical_url_enc"] = encrypt_password(cfg["ical_url"])
    cfg.pop("ical_url", None)
    cfg["allowed_categories"] = [c for c in cfg.get("allowed_categories", [])
                                 if str(c).upper() not in BLOCKED_CATEGORIES]
    return cfg


def save_config(cfg):
    data = {k: v for k, v in cfg.items() if k in DEFAULT_CONFIG}
    if not data.get("remember_password"):
        data["password_enc"] = ""
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_history():
    try:
        with open(HISTORY_PATH, encoding="utf-8") as f:
            return json.load(f)
    except (ValueError, OSError):
        return []


def add_history(entry):
    history = load_history()
    history.append(entry)
    with open(HISTORY_PATH, "w", encoding="utf-8") as f:
        json.dump(history[-200:], f, ensure_ascii=False, indent=2)


def rows_fingerprint(rows):
    plain = [[row.get(c, "") for c in FILL_COLUMNS] for row in rows]
    return hashlib.sha1(json.dumps(plain, ensure_ascii=False).encode("utf-8")).hexdigest()


def single_instance():
    """同時只允許開一個視窗，避免兩邊一起填造成重複；回傳是不是第一個。"""
    global _instance_mutex
    _instance_mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "YuanFang.CrmExpenseFill.gui")
    return ctypes.windll.kernel32.GetLastError() != 183  # ERROR_ALREADY_EXISTS


def write_log_file(lines):
    os.makedirs(LOG_DIR, exist_ok=True)
    path = os.path.join(LOG_DIR, f"{datetime.date.today():%Y%m%d}.log")
    with open(path, "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


# ── Excel ───────────────────────────────────────────────────────────────────────

def round_half_up(value, digits=0):
    """四捨五入（Python 內建的 round 是「銀行家捨入」，2.5 會變 2，這裡一律 0.5 進位）。"""
    from decimal import ROUND_HALF_UP, Decimal
    q = Decimal(1).scaleb(-digits)
    return float(Decimal(str(value)).quantize(q, rounding=ROUND_HALF_UP))


def _number_text(value):
    """數字 → 文字（整數不帶小數點）；不是數字回傳 None。"""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        text = unicodedata.normalize("NFKC", str(value)).strip()
        text = re.sub(r"(?i)^(nt\$|\$|ntd)|(元|公里|km|公尺)$", "", text).replace(",", "").strip()
        try:
            number = float(text)
        except ValueError:
            return None
    number = round(number, 4)
    return str(int(number)) if number.is_integer() else str(number)


def _date_text(value):
    """日期 → YYYY/MM/DD；看不懂回傳 None。"""
    if isinstance(value, datetime.datetime):
        value = value.date()
    if isinstance(value, datetime.date):
        return value.strftime("%Y/%m/%d")
    text = unicodedata.normalize("NFKC", str(value)).strip()
    text = re.sub(r"\s*\(.*\)$", "", text)  # 範本顯示的「(週一)」
    text = re.sub(r"[年月]", "/", text).replace("日", "").replace("-", "/").replace(".", "/").split(" ")[0]
    for fmt in ("%Y/%m/%d", "%Y%m%d"):
        try:
            return datetime.datetime.strptime(text, fmt).strftime("%Y/%m/%d")
        except ValueError:
            pass
    m = re.fullmatch(r"(\d{2,3})/(\d{1,2})/(\d{1,2})", text)  # 民國年：115/10/01
    if m and int(m.group(1)) < 200:
        try:
            return datetime.date(int(m.group(1)) + 1911, int(m.group(2)), int(m.group(3))).strftime("%Y/%m/%d")
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})", text)  # 只寫月/日：今年；算出來比今天晚超過一個月就當去年
    if m:
        today = datetime.date.today()
        try:
            day = datetime.date(today.year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None
        if (day - today).days > 31:
            day = day.replace(year=day.year - 1)
        return day.strftime("%Y/%m/%d")
    return None


def mileage_items(cfg=None):
    """要填里程數的項目代號（油資），設定頁可以改；不在清單裡的項目都不用填里程數。"""
    cfg = cfg or DEFAULT_CONFIG
    return [str(c).strip() for c in cfg.get("mileage_items", DEFAULT_CONFIG["mileage_items"]) if str(c).strip()]


def needs_mileage(code, cfg=None):
    return str(code or "").strip() in mileage_items(cfg)


def mileage_optional_items(cfg=None):
    """里程數可填可不填的項目代號（不常用的機車、業務油資），不擋也不提醒。"""
    cfg = cfg or DEFAULT_CONFIG
    return [str(c).strip() for c in cfg.get("mileage_optional_items", DEFAULT_CONFIG["mileage_optional_items"])
            if str(c).strip()]


def allows_mileage(code, cfg=None):
    """這個項目可不可以填里程數。"""
    code = str(code or "").strip()
    return code in mileage_items(cfg) or code in mileage_optional_items(cfg)


def validate_row(raw, cfg=None):
    """檢查一筆單身並整理成文字。raw＝{欄位: 值}（值可以是 Excel 的數字/日期，或表格裡打的文字）。

    回傳 {欄位: 文字, "_errors": [...], "_warnings": [...]}；raw 裡底線開頭的欄位原樣保留。
    """
    cfg = cfg or DEFAULT_CONFIG
    categories = [str(c).strip().upper() for c in cfg.get("allowed_categories", []) if str(c).strip()]
    items = [str(c).strip() for c in cfg.get("allowed_items", []) if str(c).strip()]
    today = datetime.date.today().strftime("%Y/%m/%d")
    row = {k: v for k, v in raw.items() if k.startswith("_") and k not in ("_errors", "_warnings")}
    raw = {k: v for k, v in raw.items() if k in FILL_COLUMNS and v is not None and str(v).strip() != ""}
    errors, warns = [], []
    for name in REQUIRED_COLUMNS:
        if name not in raw:
            errors.append(f"沒有填{name}")
    if "客戶名稱" not in raw:
        warns.append("沒有填客戶名稱")
    for name, value in raw.items():
        if name == "日期":
            text = _date_text(value)
            if text is None:
                errors.append(f"日期「{value}」看不懂，請用 2026/10/12 這種格式")
                text = str(value).strip()
            elif text > today:
                warns.append(f"日期 {text} 還沒到")
        elif name in ("原幣金額", "里程數"):
            text = _number_text(value)
            if text is None:
                errors.append(f"{name}「{value}」不是數字")
                text = str(value).strip()
            elif float(text) < 0 or (name == "原幣金額" and float(text) == 0):
                errors.append(f"{name}不能是 {text}")
            elif name == "里程數" and not float(text).is_integer():
                text = _number_text(round_half_up(float(text)))  # 里程數不要小數：四捨五入
        elif name == "類別代號":
            text = unicodedata.normalize("NFKC", str(value)).strip().upper().split(" ")[0]
            if text in BLOCKED_CATEGORIES:
                errors.append(f"類別代號「{text}」禁止使用")
            elif categories and text not in categories:
                errors.append(f"類別代號「{text}」不在允許清單（{'、'.join(categories)}）")
        elif name == "項目代號":
            plain = unicodedata.normalize("NFKC", str(value)).strip()
            code = re.match(r"\d{4,6}", plain)
            text = code.group(0) if code else (_number_text(value) or plain)
            if items and text not in items:
                errors.append(f"項目代號「{text}」不在允許清單")
        else:
            text = _number_text(value) if isinstance(value, (int, float)) else str(value).strip()
            if len(text) > 100:
                warns.append(f"{name}有 {len(text)} 字，CRM 可能放不下，請確認")
        row[name] = text
    code = row.get("項目代號")
    if code:
        name = f"{code} {ITEM_NAMES.get(code, '')}".strip()
        if row.get("里程數") and not allows_mileage(code, cfg):
            warns.append(f"{name} 不用填里程數，上傳時會略過里程數")  # 不擋：上傳時不填這格
        elif not row.get("里程數") and needs_mileage(code, cfg):
            warns.append("沒有填里程數")  # 油資沒填公里數：提醒但仍可上傳
        if code == (cfg.get("consumable_item") or "5901") and not row.get("備註"):
            warns.append("未填寫備註（耗材品項）")  # 耗材要寫買了什麼：提醒但仍可上傳
    row["_errors"] = errors
    row["_warnings"] = warns
    return row


def export_rows(rows, path, cfg):
    """把單身存成目前範本格式的 Excel（之後可以再匯入）。金額一律存成數字，不放公式。"""
    create_template(cfg, path, max(TEMPLATE_ROWS, len(rows) + 20))
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    col = {name: i for i, name in enumerate(EXCEL_HEADERS, start=1)}
    for r, row in enumerate(rows, start=2):
        for name in FILL_COLUMNS:
            value = row.get(name)
            if value in (None, ""):
                ws.cell(row=r, column=col[name], value=None)  # 蓋掉範本預先放的公式
                continue
            if name == "日期":
                parsed = _date_text(value)
                value = datetime.datetime.strptime(parsed, "%Y/%m/%d") if parsed else value
            elif name in ("里程數", "原幣金額"):
                number = _number_text(value)
                if number is not None:
                    value = float(number)
                    value = int(value) if value.is_integer() else value
            ws.cell(row=r, column=col[name], value=value)
    wb.save(path)
    return path


def read_excel(path, cfg=None):
    """回傳 (rows, warnings)。

    rows 每筆是 {欄位: 文字, "_excel_row": 列號, "_errors": [...], "_warnings": [...]}。
    _errors 不是空的就不能開始填寫。檔案本身有問題（缺欄位、沒資料）丟 FillError。
    """
    cfg = cfg or DEFAULT_CONFIG
    with _warnings.catch_warnings():  # Excel 存過的範本帶有 openpyxl 不認得的下拉設定，讀資料用不到
        _warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, data_only=True)
    ws, head_row, headers = _find_header(wb)
    if not headers:
        raise FillError("Excel 裡找不到認得的欄位名稱（例如：日期、客戶名稱、項目代號、原幣金額）。\n"
                        "請確認有一列是欄位名稱，或用「產生空白 Excel 範本」重新填。")
    warnings = []
    if ws.title != wb.worksheets[0].title or head_row != 1:
        warnings.append(f"欄位名稱在「{ws.title}」工作表第 {head_row} 列，從它下面開始讀")
    found = set(headers.values())
    lacks = [h for h in REQUIRED_COLUMNS if h not in found]
    defaults = {"類別代號": cfg.get("default_category") or "3B", "項目代號": cfg.get("default_item") or "593010"}
    filled = [h for h in lacks if h in defaults]
    if filled:
        warnings.append("Excel 沒有" + "、".join(filled) + "欄，先用設定的預設值（" +
                        "、".join(defaults[h] for h in filled) + "），可以在表格裡改")
    if [h for h in lacks if h not in defaults]:
        warnings.append("Excel 沒有" + "、".join(h for h in lacks if h not in defaults) + "欄，請在表格裡補上")
    rate = float(cfg.get("mileage_rate") or MILEAGE_RATE)

    rows = []
    for r in range(head_row + 1, ws.max_row + 1):
        raw = {}
        for col, header in headers.items():
            value = ws.cell(row=r, column=col).value
            if value is not None and str(value).strip() != "" and header not in raw:
                raw[header] = value
        if not raw:
            continue
        for h in filled:
            raw[h] = defaults[h]
        km = _number_text(raw["里程數"]) if "里程數" in raw else None
        if "原幣金額" not in raw and km is not None and allows_mileage(_number_text(raw.get("項目代號", "")) or
                                                                      str(raw.get("項目代號", "")).strip(), cfg):
            raw["原幣金額"] = round_half_up(round_half_up(float(km)) * rate)  # 金額是公式但沒有算好的值：照里程數算
            raw["_auto_amount"] = True
            raw["_note"] = f"金額照里程數 × {rate} 算出"
        row = validate_row(raw, cfg)
        row["_excel_row"] = r
        rows.append(row)
    if not rows:
        raise FillError(f"Excel「{ws.title}」第 {head_row + 1} 列以下沒有任何資料。")
    return rows, warnings


# Excel 欄位名稱的別名：別人做的表格也盡量讀得懂
HEADER_ALIASES = {
    "客戶名稱": ["客戶名稱", "客戶", "客戶名", "公司名稱", "單位", "案名"],
    "日期": ["日期", "費用日期", "發生日期", "出差日期"],
    "類別代號": ["類別代號", "類別", "費用類別"],
    "項目代號": ["項目代號", "項目", "費用項目", "科目", "科目代號"],
    "里程數": ["里程數", "里程", "公里數", "公里", "km"],
    "原幣金額": ["原幣金額", "金額", "費用", "費用金額", "報帳金額"],
    "專案代號": ["專案代號", "案號", "專案編號", "專案"],
    "備註": ["備註", "說明", "內容", "事由"],
    "來源單號": ["來源單號"],
}


def _header_name(text):
    """欄位名稱 → 標準名稱（認不得回傳 None）。"""
    plain = re.sub(r"[\s*＊()（）:：]", "", unicodedata.normalize("NFKC", str(text or ""))).lower()
    for name, aliases in HEADER_ALIASES.items():
        if plain in [a.lower() for a in aliases]:
            return name
    return None


def _find_header(wb):
    """找出欄位名稱那一列：每個工作表看前 15 列，認得最多欄位（至少 2 個）的那列。回傳 (工作表, 列號, {欄: 名稱})。"""
    best = (None, 0, {})
    for ws in wb.worksheets:
        for r in range(1, min(ws.max_row, 15) + 1):
            headers = {}
            for cell in ws[r]:
                name = _header_name(cell.value)
                if name and name not in headers.values():
                    headers[cell.column] = name
            if len(headers) >= 2 and len(headers) > len(best[2]):
                best = (ws, r, headers)
        if best[0] is not None:
            break  # 第一個找得到表頭的工作表就用它
    return best


def total_amount(rows):
    total = 0.0
    for row in rows:
        try:
            total += float(row.get("原幣金額", 0))
        except ValueError:
            pass
    return total


def create_template(cfg, path=TEMPLATE_PATH, rows=TEMPLATE_ROWS):
    """產生空白範本：代號用下拉選單、日期與金額有輸入限制、名稱與本幣金額自動帶出、漏填必填欄會標紅。

    第一個工作表第一列一定是欄位名稱（read_excel 靠它認欄位），說明與代號對照放在後面的工作表。
    """
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    os.makedirs(os.path.dirname(path), exist_ok=True)
    categories = [str(v) for v in cfg.get("allowed_categories", [])] or ["3B"]
    items = [str(v) for v in cfg.get("allowed_items", [])]
    last = rows + 1
    col = {name: get_column_letter(i) for i, name in enumerate(EXCEL_HEADERS, start=1)}

    ink, white = "161A2E", "FFFFFF"
    fill_required = PatternFill("solid", fgColor="4361EE")
    fill_optional = PatternFill("solid", fgColor="8FA2F5")
    fill_auto_head = PatternFill("solid", fgColor="A2A9C4")
    fill_auto = PatternFill("solid", fgColor="F1F4FB")
    fill_missing = PatternFill("solid", bgColor="FDE2E0")
    thin = Side(style="thin", color="E1E6F4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    font = Font(name="Microsoft JhengHei", size=11, color=ink)
    centered = ("序號", "資料來源", "日期", "類別代號", "類別名稱", "項目代號")
    numeric = ("里程數", "原幣金額", "本幣金額")
    widths = {"序號": 6, "資料來源": 10, "來源單號": 12, "客戶名稱": 24, "日期": 23, "類別代號": 10, "類別名稱": 12,
              "項目代號": 11, "項目名稱": 30, "里程數": 9, "原幣金額": 12, "本幣金額": 12, "專案代號": 19, "備註": 30}

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "費用明細"

    # ---- 代號對照（下拉選單與自動帶出名稱的來源）----
    ref = wb.create_sheet("代號對照")
    for c, (title, width) in enumerate((("項目代號", 12), ("項目名稱", 34), ("", 4), ("類別代號", 12), ("類別名稱", 16)), start=1):
        cell = ref.cell(row=1, column=c, value=title or None)
        ref.column_dimensions[get_column_letter(c)].width = width
        if title:
            cell.font = Font(name="Microsoft JhengHei", bold=True, color=white)
            cell.fill = fill_required
            cell.alignment = Alignment(horizontal="center")
    for r, code in enumerate(items, start=2):
        ref.cell(row=r, column=1, value=code).number_format = "@"
        ref.cell(row=r, column=2, value=ITEM_NAMES.get(code, ""))
    for r, code in enumerate(categories, start=2):
        ref.cell(row=r, column=4, value=code).number_format = "@"
        ref.cell(row=r, column=5, value=CATEGORY_NAMES.get(code, ""))
    item_range = f"'代號對照'!$A$2:$B${max(2, len(items) + 1)}"
    item_codes = f"'代號對照'!$A$2:$A${max(2, len(items) + 1)}"
    cat_range = f"'代號對照'!$D$2:$E${len(categories) + 1}"
    cat_codes = f"'代號對照'!$D$2:$D${len(categories) + 1}"

    # ---- 表頭 ----
    for i, name in enumerate(EXCEL_HEADERS, start=1):
        cell = ws.cell(row=1, column=i, value=name)
        cell.font = Font(name="Microsoft JhengHei", size=11, bold=True, color=white)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
        cell.fill = fill_auto_head if name in AUTO_COLUMNS else fill_required if name in REQUIRED_COLUMNS else fill_optional
        ws.column_dimensions[cell.column_letter].width = widths[name]
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "E2"  # 往右、往下捲時，客戶名稱和表頭都還看得到

    # ---- 資料列 ----
    started = "OR(" + ",".join(f'${col[n]}{{r}}<>""' for n in FILL_COLUMNS) + ")"
    side = get_column_letter(len(EXCEL_HEADERS) + 2)
    side2 = get_column_letter(len(EXCEL_HEADERS) + 3)
    rate_cell = f"${side2}$6"  # 油資補助（元/公里），使用者可以直接改
    auto_amount = f'ROUND(ROUND(${col["里程數"]}{{r}},0)*{rate_cell},0)'  # 里程數先四捨五入成整數再算金額
    for r in range(2, last + 1):
        ws.row_dimensions[r].height = 21
        for name in EXCEL_HEADERS:
            cell = ws[f"{col[name]}{r}"]
            cell.font = font
            cell.border = border
            cell.alignment = Alignment(vertical="center", horizontal="center" if name in centered else
                                       "right" if name in numeric else "left")
            if name in AUTO_COLUMNS:
                cell.fill = fill_auto
                cell.font = Font(name="Microsoft JhengHei", size=11, color="6B7391")
            else:
                cell.protection = Protection(locked=False)
        ws[f"{col['序號']}{r}"] = f"=IF({started.format(r=r)},ROW()-1,\"\")"
        ws[f"{col['類別名稱']}{r}"] = f'=IF({col["類別代號"]}{r}="","",IFERROR(VLOOKUP({col["類別代號"]}{r}&"",{cat_range},2,FALSE),"代號不在清單"))'
        ws[f"{col['項目名稱']}{r}"] = f'=IF({col["項目代號"]}{r}="","",IFERROR(VLOOKUP({col["項目代號"]}{r}&"",{item_range},2,FALSE),"代號不在清單"))'
        # 原幣金額：有填里程數就自動算（里程 × 每公里補助，四捨五入到元）；沒填里程數就直接在這格打數字
        ws[f"{col['原幣金額']}{r}"] = f'=IF(${col["里程數"]}{r}="","",{auto_amount.format(r=r)})'
        ws[f"{col['本幣金額']}{r}"] = f'=IF({col["原幣金額"]}{r}="","",{col["原幣金額"]}{r})'
        ws[f"{col['日期']}{r}"].number_format = DATE_FORMAT
        for name in ("類別代號", "項目代號", "專案代號", "來源單號", "備註", "客戶名稱"):
            ws[f"{col[name]}{r}"].number_format = "@"
        for name in ("原幣金額", "本幣金額", "里程數"):
            ws[f"{col[name]}{r}"].number_format = "General"

    # ---- 輸入限制 ----
    def rule(name, **kw):
        dv = DataValidation(allow_blank=True, showErrorMessage=True, showInputMessage=True, errorStyle="stop", **kw)
        ws.add_data_validation(dv)
        dv.add(f"{col[name]}2:{col[name]}{last}")

    rule("類別代號", type="list", formula1=f"={cat_codes}", errorTitle="類別代號",
         error="類別代號只能從下拉選單選（" + "、".join(categories) + "）。", promptTitle="類別代號", prompt="請從下拉選單選。")
    rule("項目代號", type="list", formula1=f"={item_codes}", errorTitle="項目代號",
         error="項目代號只能從下拉選單選，名稱可以看「代號對照」工作表。", promptTitle="項目代號",
         prompt="請從下拉選單選；選完右邊會顯示項目名稱。")
    # 日期：按右邊的箭頭可以從最近的日期裡選，也可以自己打（所以不擋輸入，改用紅底標出不正確的日期）
    dates = wb.create_sheet("日期清單")
    dates.column_dimensions["A"].width = 20
    dates["A1"] = "最近的日期（自動更新）"
    dates["A1"].font = Font(name="Microsoft JhengHei", bold=True)
    for r in range(2, TEMPLATE_DATE_DAYS + 2):
        dates[f"A{r}"] = f"=TODAY()-{r - 2}"
        dates[f"A{r}"].number_format = DATE_FORMAT
    dv = DataValidation(type="list", formula1=f"='日期清單'!$A$2:$A${TEMPLATE_DATE_DAYS + 1}", allow_blank=True,
                        showErrorMessage=False, showInputMessage=True, promptTitle="日期",
                        prompt=f"按右邊的箭頭選最近 {TEMPLATE_DATE_DAYS} 天的日期，或直接打，例如 2026/10/12")
    ws.add_data_validation(dv)
    dv.add(f"{col['日期']}2:{col['日期']}{last}")
    bad_date = PatternFill("solid", bgColor="F04438")
    ws.conditional_formatting.add(
        f"{col['日期']}2:{col['日期']}{last}",
        FormulaRule(formula=[f'AND(${col["日期"]}2<>"",OR(NOT(ISNUMBER(${col["日期"]}2)),${col["日期"]}2>TODAY(),${col["日期"]}2<DATE(2020,1,1)))'],
                    fill=bad_date, font=Font(color="FFFFFF", bold=True)))
    rule("原幣金額", type="decimal", operator="greaterThan", formula1="0", errorTitle="原幣金額",
         error="金額要是大於 0 的數字。", promptTitle="原幣金額", prompt="只填數字，不要加「元」或逗號。")
    rule("里程數", type="decimal", operator="greaterThanOrEqual", formula1="0", errorTitle="里程數",
         error="里程數要是數字。", promptTitle="里程數", prompt="沒有就留空白。")

    # ---- 只有油資（清單內的項目）要填里程數：其他項目有填就標紅；油資沒填就標黃 ----
    codes = mileage_items(cfg)
    if codes:
        is_oil = "OR(" + ",".join(f'${col["項目代號"]}2&""="{c}"' for c in codes) + ")"
        may_km = "OR(" + ",".join(f'${col["項目代號"]}2&""="{c}"' for c in codes + mileage_optional_items(cfg)) + ")"
        ws.conditional_formatting.add(
            f"{col['里程數']}2:{col['里程數']}{last}",
            FormulaRule(formula=[f'AND(${col["里程數"]}2<>"",${col["項目代號"]}2<>"",NOT({may_km}))'],
                        fill=PatternFill("solid", bgColor="F04438"), font=Font(color="FFFFFF", bold=True)))
        ws.conditional_formatting.add(
            f"{col['里程數']}2:{col['里程數']}{last}",
            FormulaRule(formula=[f'AND(${col["里程數"]}2="",{is_oil})'], fill=PatternFill("solid", bgColor="FFE8A3")))

    # ---- 這一列開始填了但必填欄還空著：標紅 ----
    for name in REQUIRED_COLUMNS + ["客戶名稱"]:
        ws.conditional_formatting.add(
            f"{col[name]}2:{col[name]}{last}",
            FormulaRule(formula=[f'AND({started.format(r=2)},${col[name]}2="")'], fill=fill_missing))

    # ---- 右側小計（不在第一列，不會被當成欄位）----
    ws.column_dimensions[side].width = 22
    ws.column_dimensions[side2].width = 16
    for r, (title, formula, fmt) in enumerate((
            ("筆數", f'=COUNT({col["序號"]}2:{col["序號"]}{last})', "0"),
            ("合計金額", f'=SUM({col["原幣金額"]}2:{col["原幣金額"]}{last})', "General"),
            ("還沒填完", f'=SUMPRODUCT(({col["序號"]}2:{col["序號"]}{last}<>"")*((' + "=\"\")+(".join(
                f'{col[n]}2:{col[n]}{last}' for n in REQUIRED_COLUMNS) + '="")>0))', "0")), start=2):
        head = ws[f"{side}{r}"]
        head.value, head.font, head.fill, head.border = title, Font(name="Microsoft JhengHei", bold=True, color=white), fill_required, border
        head.alignment = Alignment(horizontal="center", vertical="center")
        value = ws[f"{side2}{r}"]
        value.value, value.number_format, value.border = formula, fmt, border
        value.font = Font(name="Microsoft JhengHei", size=12, bold=True, color=ink)
        value.alignment = Alignment(horizontal="right", vertical="center")
    ws.conditional_formatting.add(f"{side2}4", FormulaRule(formula=[f"${side2}$4>0"], fill=fill_missing))

    # ---- 油資補助（元/公里）：黃色格子可以直接改，改了整張表的金額會跟著重算 ----
    fill_edit = PatternFill("solid", fgColor="FFF4C2")
    head = ws[f"{side}6"]
    head.value, head.font, head.fill, head.border = "油資補助（元/公里）", Font(name="Microsoft JhengHei", bold=True, color=white), fill_required, border
    head.alignment = Alignment(horizontal="center", vertical="center")
    rate = ws[f"{side2}6"]
    rate.value = float(cfg.get("mileage_rate") or MILEAGE_RATE)
    rate.font = Font(name="Microsoft JhengHei", size=12, bold=True, color=ink)
    rate.fill, rate.border, rate.number_format = fill_edit, border, "General"
    rate.alignment = Alignment(horizontal="right", vertical="center")
    rate.protection = Protection(locked=False)
    note = ws[f"{side}7"]
    note.value = "↑ 黃色格子可以改。有填里程數的列，金額＝里程數 × 這個數字（四捨五入到元）"
    note.font = Font(name="Microsoft JhengHei", size=9, color="6B7391")
    dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=False, showErrorMessage=True,
                        errorTitle="油資補助", error="請輸入大於 0 的數字，例如 6.19")
    ws.add_data_validation(dv)
    dv.add(f"{side2}6")
    # 有填里程數，但金額不是「里程數 × 補助」（公式被自己打的數字蓋掉了）：標成橘色提醒
    ws.conditional_formatting.add(
        f"{col['原幣金額']}2:{col['原幣金額']}{last}",
        FormulaRule(formula=[f'AND(${col["里程數"]}2<>"",${col["原幣金額"]}2<>"",${col["原幣金額"]}2<>{auto_amount.format(r=2)})'],
                    fill=PatternFill("solid", bgColor="FFD8A8")))

    # 自動帶出的欄位上鎖，避免公式被蓋掉（沒有設密碼，需要時可以在「校閱」取消保護）
    ws.protection.sheet = True
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.formatCells = False
    ws.protection.sort = False
    ws.protection.autoFilter = False

    # ---- 說明 ----
    info = wb.create_sheet("說明")
    info.column_dimensions["A"].width = 4
    info.column_dimensions["B"].width = 18
    info.column_dimensions["C"].width = 92
    lines = [
        ("怎麼填", None),
        ("", "在「費用明細」工作表從第 2 列開始填，一列就是 CRM 申請單的一筆單身；一個檔案 = 一張申請單。"),
        ("", "填完存檔、關閉 Excel，再到「AI智能報帳系統」選這個檔案。"),
        ("", f"最多 {TEMPLATE_ROWS} 列。中間不要留空白列以外的東西；整列空白會被略過。"),
        ("欄位顏色", None),
        ("深藍色", "必填：" + "、".join(REQUIRED_COLUMNS) + "。"),
        ("淺藍色", "選填：客戶名稱、里程數、專案代號、備註、來源單號。客戶名稱沒填程式會提醒，但還是可以填寫。"),
        ("灰色", "自動帶出，不用填也不能改：" + "、".join(AUTO_COLUMNS) + "。CRM 也會自己帶，這裡顯示只是讓你確認代號選對。"),
        ("粉紅色的格子", "這一列已經開始填，但這格必填還空著。右邊「還沒填完」不是 0 就代表還有漏填。"),
        ("限制", None),
        ("類別代號", "只能從下拉選單選：" + "、".join(categories) + "。"),
        ("項目代號", "只能從下拉選單選，代號和名稱列在「代號對照」工作表。"),
        ("日期", f"按格子右邊的箭頭可以從最近 {TEMPLATE_DATE_DAYS} 天裡選，也可以自己打（例如 2026/10/12）。"
                 "打錯、打成未來的日期，格子會變紅色。"),
        ("原幣金額", "有填里程數：會自動算出來（里程數四捨五入成整數 × 油資補助，再四捨五入到元），不用自己打。"),
        ("", "沒填里程數：直接在金額那一格打數字（大於 0）。"),
        ("", "有填里程數又自己打了金額：以你打的為準，但格子會變橘色提醒你和換算結果不同。"
             "想恢復自動計算，把別列的金額格複製過來貼上即可。"),
        ("油資補助", "在「費用明細」右邊的黃色格子，預設 6.19 元/公里（115 年下半年）。補助金額調整時直接改那一格。"),
        ("里程數", "只有油資（" + "、".join(mileage_items(cfg)) + "）要填里程數；沒填格子會變黃，仍然可以上傳。"
                 "、".join(mileage_optional_items(cfg)) + " 可填可不填。"
                 "其他項目（停車費、耗材…）不用填，填了格子會變紅，上傳時程式會略過。"),
        ("注意", None),
        ("", "用貼上的方式填資料會跳過 Excel 的限制，不過程式開始前還會再檢查一次，有錯會告訴你第幾列。"),
        ("", "要改可以選的代號：到程式的「設定」頁改清單，再按「建立範本」重新產生這個檔案。"),
        ("範例", None),
        ("", "客戶名稱：範例客戶　日期：2026/10/11　類別代號：3B　項目代號：593010　里程數：123（金額自動算出 761）"),
    ]
    for r, (key, value) in enumerate(lines, start=2):
        if value is None:
            cell = info.cell(row=r, column=2, value=key)
            cell.font = Font(name="Microsoft JhengHei", size=13, bold=True, color="4361EE")
        else:
            info.cell(row=r, column=2, value=key).font = Font(name="Microsoft JhengHei", size=11, bold=True, color=ink)
            cell = info.cell(row=r, column=3, value=value)
            cell.font = font
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    wb.active = 0
    wb.save(path)
    return path


REPORT_COLUMNS = ["序號", "客戶名稱", "日期", "類別代號", "類別名稱", "項目代號", "項目名稱", "里程數", "原幣金額",
                  "本幣金額", "專案代號", "備註", "來源單號"]


def write_report(doc, source_name, report, summary):
    """把這次填寫的結果存成 Excel：每一筆 Excel 資料對應 CRM 的哪個序號、CRM 上實際的內容、是否相符。"""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    os.makedirs(REPORT_DIR, exist_ok=True)
    now = datetime.datetime.now()
    path = os.path.join(REPORT_DIR, f"{doc}_{now:%Y%m%d_%H%M%S}.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "填寫結果"
    bold = Font(name="Microsoft JhengHei", bold=True)
    for r, (key, value) in enumerate((("申請單號", doc), ("填寫時間", f"{now:%Y-%m-%d %H:%M:%S}"), ("資料來源", source_name),
                                      ("結果", summary)), start=1):
        ws.cell(row=r, column=1, value=key).font = bold
        ws.cell(row=r, column=2, value=value)
    head = 6
    titles = ["第幾筆", "表格列", "結果"] + [f"CRM {c}" for c in REPORT_COLUMNS] + ["說明"]
    for c, title in enumerate(titles, start=1):
        cell = ws.cell(row=head, column=c, value=title)
        cell.font = Font(name="Microsoft JhengHei", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4361EE")
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(c)].width = 30 if title in ("說明", "CRM 項目名稱", "CRM 備註") else \
            22 if title == "CRM 客戶名稱" else 14
    colors = {"相符": "12B76A", "不符": "F04438", "未完成": "F79009", "未填": "A2A9C4"}
    for r, item in enumerate(report, start=head + 1):
        values = [item["index"], item["excel_row"], item["status"]] + [item["crm"].get(c, "") for c in REPORT_COLUMNS] + [item["note"]]
        for c, value in enumerate(values, start=1):
            title = titles[c - 1]
            if title in ("CRM 里程數", "CRM 原幣金額", "CRM 本幣金額") and value not in ("", None):
                try:
                    value = float(str(value).replace(",", ""))
                    value = int(value) if value.is_integer() else value
                except ValueError:
                    pass
            ws.cell(row=r, column=c, value=value)
        ws.cell(row=r, column=3).font = Font(name="Microsoft JhengHei", bold=True, color=colors.get(item["status"], "161A2E"))
    ws.freeze_panes = ws.cell(row=head + 1, column=4)
    wb.save(path)
    return path


def _same(expected, actual):
    a, b = expected.strip(), actual.strip()
    if a == b:
        return True
    try:
        return float(a.replace(",", "")) == float(b.replace(",", ""))
    except ValueError:
        return False


# ── 操作 CRM ────────────────────────────────────────────────────────────────────

class CrmFiller:
    """log(文字)、on_row(第幾筆, 狀態, 說明)、on_problem(標題, 內容)、on_state(狀態) 都會在背景執行緒被呼叫。

    stop_event：停止填寫，但瀏覽器留著給使用者檢查；close_event：關閉瀏覽器並結束。
    on_state 的狀態：filling（開始逐筆填）、done（填完等檢查）、stopped（被停止）、error（中斷）。
    """

    def __init__(self, cfg, password, log=print, on_row=None, on_problem=None, on_state=None,
                 stop_event=None, close_event=None, on_user_dialog=None):
        self.cfg = cfg
        self.password = password
        self.log = log
        self.on_row = on_row or (lambda index, status, note: None)
        self.on_problem = on_problem or (lambda title, text: None)
        self.on_state = on_state or (lambda state: None)
        self.stop_event = stop_event or threading.Event()
        self.close_event = close_event or threading.Event()
        # 填完、等使用者檢查時，CRM 跳出的訊息交給畫面問使用者：on_user_dialog(種類, 訊息, 已取消?) → True＝確定
        self.on_user_dialog = on_user_dialog
        self.manual = False  # True 之後瀏覽器的對話框留給使用者自己按
        self.alerts = []
        self.page = None
        self.doc_no = ""
        self.companies = []

    # ---- 基礎 ----
    def _check_stop(self):
        if self.stop_event.is_set() or self.close_event.is_set():
            raise Stopped()

    def _wait(self, ms):
        self._check_stop()
        self.page.wait_for_timeout(ms)

    def _on_dialog(self, dialog):
        if self.manual:
            # 使用者自己在操作網頁：訊息原樣問使用者，照他的選擇按確定或取消（不處理的話網頁會卡住）
            try:
                ok = True
                if self.on_user_dialog:
                    ok = bool(self.on_user_dialog(dialog.type, dialog.message, self.close_event.is_set))
                if dialog.type == "alert" or ok:
                    dialog.accept()
                else:
                    dialog.dismiss()
            except Exception:
                pass
            return
        self.alerts.append(dialog.message)
        self.log(f"  [CRM 訊息] {dialog.message}")
        try:
            if dialog.type in ("alert", "beforeunload"):
                dialog.accept()
            else:
                dialog.dismiss()  # 確認類的問題一律按取消，避免誤觸存檔、刪除
        except Exception:
            pass

    def _hook(self, page):
        page.on("dialog", self._on_dialog)

    def _alert_text(self):
        return "；".join(self.alerts)

    def _fail_if_alert(self, doing):
        if self.alerts:
            raise FillError(f"{doing}時，CRM 跳出訊息：\n「{self._alert_text()}」")

    def _form(self):
        for f in self.page.frames:
            if "PORMI51/PORMI51.aspx" in f.url:
                return f
        return None

    def _wait_for(self, js, what, timeout=30000, arg=None):
        """等表單 frame 裡的 js 條件成立（frame 會因為 postback 重新載入，所以每次重抓）。"""
        waited = 0
        while waited < timeout:
            self._check_stop()
            f = self._form()
            if f:
                try:
                    if f.evaluate(js, arg):
                        return f
                except Exception:
                    pass
            if self.alerts:
                raise FillError(f"等待「{what}」時，CRM 跳出訊息：\n「{self._alert_text()}」")
            self.page.wait_for_timeout(300)
            waited += 300
        raise FillError(f"等不到「{what}」，CRM 可能太慢或畫面有變動。")

    # ---- 流程 ----
    def login(self):
        cfg, page = self.cfg, self.page
        self.log("開啟登入頁…")
        try:
            page.goto(cfg["url"], wait_until="load", timeout=60000)
        except Exception:
            raise FillError("打不開 CRM 網址，請確認網址正確、電腦連得到公司網路。\n" + cfg["url"])
        if not page.locator("#TextBox1").count() or not page.locator("#DropDownList1").count():
            raise FillError("這個網址不是 CRM 登入頁（找不到帳號欄位），請到「設定」確認網址。")
        page.click("#TextBox1")
        page.keyboard.type(cfg["account"], delay=10)
        page.keyboard.press("Tab")
        for _ in range(25):  # 打完帳號，公司別選單才會出現選項
            self._wait(200)
            if page.evaluate("() => document.getElementById('DropDownList1').options.length > 0"):
                break
        page.click("#TextBox2")
        page.keyboard.type(self.password, delay=10)
        page.keyboard.press("Tab")
        self._wait(400)
        options = page.evaluate("() => Array.from(document.getElementById('DropDownList1').options).map(o => o.text.trim())")
        self.companies = [o for o in options if o]
        company = (cfg.get("company") or "").strip()
        if company:
            if company not in self.companies:
                raise FillError(f"公司別「{company}」不在登入頁的選項裡。\n可以選的有：{'、'.join(self.companies) or '（沒有，請確認帳號）'}")
            page.select_option("#DropDownList1", label=company)
            self._wait(400)
        self.alerts.clear()
        page.click("#ImageButton1")
        waited = 0
        while "TreeMainFrame.aspx" not in page.url:
            if self.alerts:
                raise FillError(f"登入失敗，CRM 回覆：\n「{self._alert_text()}」\n請到「設定」確認帳號、密碼、公司別。")
            if waited > 30000:
                raise FillError("登入逾時，請確認帳號、密碼、公司別。")
            self._wait(150)
            waited += 150
        self.log(f"登入成功（{company or '預設公司別'}）")

    def open_form(self):
        self.log("開啟「費用申請單建立作業」…")
        # 上方捷徑列的按鈕會變動，所以直接呼叫它背後的開分頁函式
        waited = 0
        while True:
            banner = self.page.frame(name="banner")
            try:
                if banner and banner.evaluate("() => typeof createTab === 'function' && !!top.main && document.readyState === 'complete'"):
                    break
            except Exception:
                pass
            if waited > 30000:
                raise FillError("登入後的主畫面沒有載入完成。")
            self._wait(200)
            waited += 200
        self._wait(1200)
        self.alerts.clear()
        banner.evaluate("() => createTab('../../../../../POR/PORMI51/PORMI51.aspx', 'PORMI51', '*費用申請單建立作業', '132', false, false)")
        self._wait_for("() => !!document.getElementById('BtnAdd') && document.readyState === 'complete'",
                       "費用申請單畫面（這個帳號可能沒有此作業的權限）")
        self._wait(600)

    def new_document(self):
        form_type = self.cfg["form_type"]
        self.log("按「新增」…")
        self.alerts.clear()
        self._form().click("#BtnAdd")
        f = self._wait_for("() => { const e = document.getElementById('MY003_txt'); return e && e.value !== ''; }", "新增後帶出單據日期")
        self._wait(400)
        self.log(f"申請單別填入 {form_type}…")
        f.click("#MY001_txt")
        self.page.keyboard.type(form_type, delay=50)
        self.page.keyboard.press("Tab")
        f = self._wait_for("() => { const e = document.getElementById('MY002_txt'); return e && e.value !== ''; }",
                           f"單別 {form_type} 帶出申請單號")
        self.doc_no = f.evaluate("() => document.getElementById('MY002_txt').value")
        self.log(f"申請單號：{form_type}-{self.doc_no}")

    def open_document(self, doc_no):
        self.log(f"查詢既有單號 {self.cfg['form_type']}-{doc_no}…")
        self.alerts.clear()
        self._form().click("#BtnQuery")
        waited = 0
        while True:
            q = self.page.frame(name="dialogIframe")
            if q and "QBEForm" in q.url and q.locator("#txtQBE002").count():
                break
            if waited > 20000:
                raise FillError("查詢視窗沒有出現。")
            self._wait(400)
            waited += 400
        q.fill("#txtQBE001", self.cfg["form_type"])
        q.select_option("#ddlQBE002", label="=")
        q.fill("#txtQBE002", doc_no)
        q.click("#ImgOk_c")
        hit = None
        for _ in range(50):  # 等查詢結果出現
            self._wait(300)
            self._fail_if_alert(f"查詢單號 {doc_no} ")
            try:
                hit = self._form().get_by_text(doc_no, exact=True)
                if hit.count():
                    break
            except Exception:
                pass
        if hit is None or not hit.count():
            raise FillError(f"查不到單號 {self.cfg['form_type']}-{doc_no}，請確認單號正確、而且是你自己的單。")
        hit.first.dblclick()
        self._wait_for("(d) => { const e = document.getElementById('MY002_txt'); return e && e.value === d; }",
                       f"開啟單號 {doc_no}", arg=doc_no)
        self.doc_no = doc_no
        self._wait(500)

    def edit_detail(self):
        self.log("按「編輯單身」…")
        self.alerts.clear()
        f = self._form()
        btn = f.locator(f"#{GRID}_BtnToEditDetailAll")
        if not btn.count() or btn.is_disabled():
            raise FillError(f"單號 {self.cfg['form_type']}-{self.doc_no} 的「編輯單身」不能按，"
                            "這張單可能已作廢、已送簽或已確認，不能再加單身。")
        f.click(f"#{GRID}_BtnToEditDetailAll")
        self._wait_for(f"() => {{ const e = document.getElementById('{GRID}_BtnAddNewRow'); return e && e.offsetWidth > 0; }}",
                       "單身進入編輯狀態")
        self._wait(300)
        self._idle()

    def _grid(self, body, arg=None):
        """在表單 frame 執行 JS；body 裡可以用 g（表格物件）和 a（參數）。"""
        return self._form().evaluate(f"(a) => {{ const g = window.{GRID}_obj; {body} }}", arg)

    def _idle(self, timeout=90000, settle=80):
        """等 CRM 忙完（轉圈圈結束）才繼續：沒有進行中的回傳、載入圖示消失，而且持續 settle 毫秒。"""
        js = f"""() => {{ try {{
            if (typeof isFinished !== 'undefined' && isFinished !== true) return false;
            if (typeof Sys !== 'undefined' && Sys.WebForms && Sys.WebForms.PageRequestManager
                && Sys.WebForms.PageRequestManager.getInstance().get_isInAsyncPostBack()) return false;
            for (const id of ['loading', 'progressBar']) {{
                const e = document.getElementById(id);
                if (e && e.offsetWidth > 0 && e.offsetHeight > 0) return false;
            }}
            return document.readyState === 'complete' && !!window.{GRID}_obj;
        }} catch (e) {{ return false; }} }}"""
        waited = calm = 0
        while waited < timeout:
            self._check_stop()
            try:
                f = self._form()
                ok = bool(f and f.evaluate(js))
            except Exception:
                ok = False
            calm = calm + 40 if ok else 0
            if calm >= settle:
                self.idle_at = time.time()
                if waited > 5000:
                    self.log(f"    （CRM 忙了 {waited / 1000:.0f} 秒，已等它完成）")
                return
            self.page.wait_for_timeout(40)
            waited += 40
        raise FillError(f"CRM 一直在轉圈圈（超過 {timeout // 1000} 秒沒有回應），已停止填寫。")

    def _headers(self):
        try:
            texts = self._grid("""const out = [];
                for (let c = 0; c < g.getColumnCount(); c++) out.push(String(g.getHeaderText(c)).replace(/<[^>]*>/g, '').trim());
                return out;""")
            headers = {t: i for i, t in enumerate(texts) if t}
            if "客戶名稱" in headers:
                return headers
        except Exception:
            pass
        self.log("  （讀不到單身表頭，改用預設欄位位置）")
        return dict(FALLBACK_HEADERS)

    def _row_count(self):
        # 表格只會畫出看得到的那幾列，所以列數要問表格物件，不能數畫面上的格子
        return int(self._grid("return g.getRowCount();"))

    def _cell_text(self, col, row):
        """讀表格資料（不管那一列有沒有畫在畫面上）。"""
        text = self._grid("""const v = g.getCellText(a.col, a.row);
            return v === null || v === undefined ? '' : String(v);""", {"col": col, "row": row})
        return html.unescape(text).replace("\xa0", " ").strip()

    def _row_texts(self, row, cols):
        texts = self._grid("""return a.cols.map(c => { const v = g.getCellText(c, a.row);
            return v === null || v === undefined ? '' : String(v); });""",
                           {"row": row, "cols": cols})
        return {c: html.unescape(t).replace("\xa0", " ").strip() for c, t in zip(cols, texts)}

    def _show_cell(self, col, row):
        """把指定格子捲進表格可視範圍（上下、左右），確定它真的畫在畫面上。"""
        js = f"""const cell = document.getElementById('{GRID}-cell-' + a.col + '-' + a.row);
            const box = document.getElementById('{GRID}').getBoundingClientRect();
            const h = g.getRowHeight() || 25;
            const top = Math.max(0, (a.row - 3) * h);
            if (!cell) {{  // 沒畫出來：先上下捲到那一列；還是沒有就是被左右捲動藏住了
                if (g.getScrollTop() !== top && a.tries % 2 === 0) g.setScrollTop(top); else g.setScrollLeft(0);
                return 'moved';
            }}
            const c = cell.getBoundingClientRect();
            // 捲軸約 17px：整格露在捲軸上方就不用捲（每捲一次要多等 0.25 秒）
            if (c.bottom > box.bottom - 18 || c.top < box.top + 10) {{ g.setScrollTop(top); return 'moved'; }}
            const left = g.getScrollLeft();
            // 右邊要整格露出來（扣掉約 17px 的捲軸）；只露一部分時點下去會漏掉第一個字（實測）
            if (c.right > box.right - 18) {{ g.setScrollLeft(left + (c.right - box.right) + 140); return 'moved'; }}
            if (c.left < box.left + 160 && left > 0) {{ g.setScrollLeft(0); return 'moved'; }}
            return 'ok';"""
        for tries in range(14):
            if self._grid(js, {"col": col, "row": row, "tries": tries}) == "ok":
                return
            # 表格捲動後要等它重畫完才能點；實測縮短這段等待，靠右的欄位會漏字
            self._wait(250)
        raise FillError(f"單身第 {row + 1} 列捲不到畫面上，無法填寫。")

    def _current(self):
        pos = self._grid("return [parseInt(g.getCurrentRow()), parseInt(g.getCurrentColumn())];")
        return pos[0], pos[1]

    def _click_cell(self, col, row):
        """點到指定格子，並確認表格的游標真的在那一格（不在就不打字）。"""
        for attempt in range(3):
            if time.time() - getattr(self, "idle_at", 0) > 0.05:  # 剛剛才確認過 CRM 閒置就不用再等一次
                self._idle()
            self._show_cell(col, row)
            self._form().locator(f"[id='{GRID}-cell-{col}-{row}']").click()
            for _ in range(12):
                self._wait(40)
                if self._current() == (row, col):
                    return
            self._wait(400)
        raise FillError(f"游標移不到單身第 {row + 1} 列（目前在第 {self._current()[0] + 1} 列），為避免填錯列已停止。")

    def _add_row(self):
        self._idle()
        before = self._row_count()
        if before and self._current()[0] != before - 1:
            self._click_cell(self.home_col, before - 1)  # 「新增」是從游標所在列往下加，所以先回到最後一列
        self.alerts.clear()
        self._form().click(f"#{GRID}_BtnAddNewRow")
        waited = 0
        while self._row_count() <= before:
            self._fail_if_alert("按單身「新增」")
            if waited > 60000:
                raise FillError("按了單身「新增」但沒有多出一列。")
            self._wait(50)
            waited += 50
        self._idle()
        self._fail_if_alert("按單身「新增」")
        count = self._row_count()
        if count != before + 1:
            raise FillError(f"按一次單身「新增」後列數從 {before} 變成 {count}，不如預期，已停止。")
        self._wait(200)  # 新的一列剛畫出來，馬上點它打字有時會漏掉（實測），稍等一下比事後重打快
        self._idle()
        return count - 1

    def _type_cell(self, col, row, text, careful=False):
        """在指定格子輸入：每一格都先點到那一格、確認游標位置後才打字（不靠 Tab 跳格，多筆時才不會跑掉）。

        careful＝第一次沒打進去時，放慢再打一次。
        """
        self._click_cell(col, row)
        self.page.keyboard.press("Control+A")
        self.page.keyboard.type(text, delay=25 if careful else 0)
        self.page.keyboard.press("Tab")
        self._wait(40)
        self._idle()

    def _wait_cell(self, col, row, ok, timeout=5000):
        waited = 0
        while waited < timeout and not self.alerts:
            text = self._cell_text(col, row)
            if ok(text):
                return text
            self._wait(60)
            waited += 60
        return self._cell_text(col, row)

    def _check_row(self, headers, row, data):
        """整列回讀，和 Excel 比對；回傳不一致的說明。"""
        names = [n for n in FILL_COLUMNS if n in data and n in headers]
        deps = [d for n, d in DEPENDENT.items() if n in data and d in headers]
        got = self._row_texts(row, [headers[n] for n in names + deps])
        notes = []
        for name in names:
            actual = got[headers[name]]
            if not _same(data[name], actual):
                notes.append(f"{name} 應為「{data[name]}」，CRM 是「{actual}」")
        for dep in deps:
            if got[headers[dep]] in ("", "0"):
                notes.append(f"{dep} 沒有自動帶出")
        return notes

    def _build_report(self, headers, rows):
        """每一筆 Excel 資料：填在 CRM 哪個序號、CRM 上實際的內容、和 Excel 是否相符。"""
        cols = {name: headers[name] for name in REPORT_COLUMNS if name in headers}
        report = []
        for index, data in enumerate(rows):
            item = {"index": index + 1, "excel_row": data["_excel_row"], "status": "未填", "crm": {}, "note": ""}
            if index < len(self.row_map):
                got = self._row_texts(self.row_map[index], list(cols.values()))
                item["crm"] = {name: got[c] for name, c in cols.items()}
                if index >= self.done_count:
                    item["status"], item["note"] = "未完成", "填到一半中斷，這一列沒有存進 CRM"
                else:
                    notes = self._check_row(headers, self.row_map[index], data)
                    item["status"], item["note"] = ("不符", "；".join(notes)) if notes else ("相符", "")
            report.append(item)
        return report

    def fill_rows(self, rows, resume_base=None):
        """逐筆填入。resume_base＝上次中斷時「開始填之前單子上原有幾列」；有給就先核對已填的部分，再從中斷處接著填。"""
        headers = self._headers()
        self.home_col = headers["客戶名稱"]
        probe = [headers["客戶名稱"], headers["類別代號"], headers["項目代號"]]
        self._idle()
        existing = self._row_count()
        # 剛進編輯單身時，空的單子系統會先給一列空白的 0001
        blank_first = existing == 1 and not any(self._row_texts(0, probe).values())
        base = 0 if blank_first else existing
        start = 0
        self.row_map = []   # 第 i 筆 Excel 資料填在表格的哪一列
        self.done_count = 0  # 已經完整填好的筆數
        self.mismatches = []
        self.report = []
        self.on_state("filling")
        try:
            if resume_base is not None:
                base = resume_base
                start = 0 if blank_first else existing - base
                if start < 0 or start > len(rows):
                    raise FillError(f"單號 {self.cfg['form_type']}-{self.doc_no} 現在有 {existing} 列單身，"
                                    f"和上次的紀錄對不起來（上次開始前有 {base} 列、這份 Excel 共 {len(rows)} 筆），無法自動接續。")
                for index in range(start):
                    notes = self._check_row(headers, base + index, rows[index])
                    if notes:
                        raise FillError(f"CRM 上已經有的第 {base + index + 1} 列，和 Excel 第 {index + 1} 筆不一樣"
                                        f"（{'；'.join(notes)}），無法自動接續。\n請到 CRM 確認這張單，或改成重新開一張新單。")
                    self.row_map.append(base + index)
                    self.on_row(index, "完成", "先前已填")
                self.done_count = start
                self.log(f"核對完成：前 {start} 筆已經在 CRM 上而且和 Excel 相同，從第 {start + 1} 筆接著填。")
            self.base = base

            for index in range(start, len(rows)):
                data = rows[index]
                self._check_stop()
                self.on_row(index, "填寫中", "")
                notes = []
                try:
                    reuse = index == 0 and blank_first
                    row = 0 if reuse else self._add_row()
                    if not reuse and any(self._row_texts(row, probe).values()):
                        raise FillError(f"新增出來的單身第 {row + 1} 列不是空白的，為避免蓋掉資料已停止。")
                    self.row_map.append(row)
                    self.log(f"第 {index + 1} 筆（表格第 {data['_excel_row']} 列）→ 單身序號 {self._cell_text(0, row) or row + 1}")
                    for name in FILL_COLUMNS:
                        if name not in data:
                            continue
                        if name not in headers:
                            notes.append(f"單身沒有「{name}」欄，未填")
                            continue
                        col, value, doing = headers[name], data[name], f"第 {index + 1} 筆填「{name}」= {data[name]} "
                        self.alerts.clear()
                        self._type_cell(col, row, value)
                        actual = self._wait_cell(col, row, lambda t, v=value: _same(v, t), timeout=1200)
                        self._fail_if_alert(doing)
                        if not _same(value, actual):  # 沒打進去：放慢再打一次
                            self.log(f"    （{name} 第一次沒有打進去，重打一次）")
                            self._type_cell(col, row, value, careful=True)
                            self._wait_cell(col, row, lambda t, v=value: _same(v, t), timeout=3000)
                            self._fail_if_alert(doing)
                        dep = DEPENDENT.get(name)
                        if dep and dep in headers:
                            self._wait_cell(headers[dep], row, lambda t: t not in ("", "0"))
                            self._fail_if_alert(doing)
                    notes += self._check_row(headers, row, data)
                except Stopped:
                    self.on_row(index, "已停止", "這一筆沒有填完，也沒有存進 CRM")
                    raise
                except FillError as e:
                    self.on_row(index, "失敗", str(e).replace("\n", " "))
                    raise
                self.done_count = index + 1
                if notes:
                    self.log("    ⚠ " + "；".join(notes))
                self.on_row(index, "需檢查" if notes else "完成", "；".join(notes))

            # 游標移到別列，讓最後一列也送出；再整份回讀一次，確認每一列都和 Excel 相同
            last = self._row_count() - 1
            self._click_cell(self.home_col, last - 1 if last > 0 else last)
            self.log("全部填完，正在整份回讀比對…")
            wrong = []
            for index, data in enumerate(rows):
                notes = self._check_row(headers, self.row_map[index], data)
                if notes:
                    wrong.append(f"第 {index + 1} 筆（表格第 {data['_excel_row']} 列）：{'；'.join(notes)}")
                    self.on_row(index, "需檢查", "；".join(notes))
            if self._row_count() != base + len(rows):
                wrong.append(f"單身應該有 {base + len(rows)} 列，CRM 現在是 {self._row_count()} 列")
            if wrong:
                self.log("⚠ 回讀比對有不一致：" + " / ".join(wrong))
            else:
                self.log(f"回讀比對：{len(rows)} 筆全部和表格相同。")
            self.mismatches = wrong
        finally:
            try:
                self.report = self._build_report(headers, rows)
            except Exception:
                pass
        return base

    def _check_total(self, rows):
        try:
            expected = total_amount(rows)
            head = ""
            for _ in range(40):  # 單頭總金額是 CRM 在背景重算的，最後一筆送出後要等一下才會更新
                self._idle()
                head = self._form().evaluate("() => document.getElementById('MY008_txt').value")
                if _same(_number_text(expected), head):
                    break
                self._wait(250)
            if _same(_number_text(expected), head):
                self.log(f"單頭本幣總金額 {head}，與表格合計相符。")
            else:
                self.log(f"⚠ 單頭本幣總金額是 {head}，表格合計是 {_number_text(expected)}，請檢查。")
                return f"單頭本幣總金額是 {head}，但表格合計是 {_number_text(expected)}。"
        except Exception:
            pass
        return ""

    def _launch(self, p, headless):
        last = None
        for channel in dict.fromkeys([self.cfg.get("browser_channel") or "msedge", "msedge", "chrome"]):
            try:
                return p.chromium.launch(channel=channel, headless=headless, args=["--start-maximized"])
            except Exception as e:
                last = e
        raise FillError(f"無法啟動瀏覽器（需要 Edge 或 Chrome）。\n{str(last).splitlines()[0] if last else ''}")

    def _screenshot(self, tag):
        try:
            os.makedirs(LOG_DIR, exist_ok=True)
            path = os.path.join(LOG_DIR, f"{datetime.datetime.now():%Y%m%d_%H%M%S}_{tag}.png")
            self.page.screenshot(path=path)
            self.log(f"  （當時的畫面已存到 {path}）")
        except Exception:
            pass

    def _session(self, headless, steps, keep_open):
        """開瀏覽器跑 steps()；回傳 {"ok", "doc", "error", "stopped"}。出錯時留著瀏覽器讓使用者看。"""
        result = {"ok": False, "doc": "", "error": "", "stopped": False}
        for key in ("url", "account"):
            if not (self.cfg.get(key) or "").strip():
                result["error"] = "還沒有設定 CRM 網址或帳號，請先到「設定」填寫。"
                return result
        if not self.password:
            result["error"] = "還沒有輸入密碼，請先到「設定」填寫。"
            return result
        with sync_playwright() as p:
            browser = None
            try:
                browser = self._launch(p, headless)
                if headless:
                    ctx = browser.new_context(viewport={"width": 1600, "height": 950}, locale="zh-TW")
                else:
                    ctx = browser.new_context(no_viewport=True, locale="zh-TW")
                self.page = ctx.new_page()
                self._hook(self.page)
                ctx.on("page", self._hook)
                try:  # 就算使用者切到別的視窗，網頁也當作自己還在最前面，輸入才不會中斷
                    ctx.new_cdp_session(self.page).send("Emulation.setFocusEmulationEnabled", {"enabled": True})
                except Exception:
                    pass
                try:
                    steps()
                    result["ok"] = True
                except Stopped:
                    result["stopped"] = True
                    self.log("已停止填寫。" + ("已經填進去的資料都還在 CRM 裡。" if self.doc_no else ""))
                    self.on_state("stopped")
                except Exception as e:
                    if isinstance(e, FillError):
                        result["error"] = str(e)
                    elif not browser.is_connected() or self.page.is_closed():
                        result["error"] = "瀏覽器被關掉了，填寫中斷。"
                    else:
                        result["error"] = f"發生未預期的錯誤：{type(e).__name__}: {str(e).splitlines()[0] if str(e) else ''}"
                    self.log("✖ " + result["error"].replace("\n", " "))
                    if browser.is_connected() and not self.page.is_closed():
                        self._screenshot("error")
                    self.on_state("error")
                    self.on_problem("填寫中斷" if self.doc_no else "無法開始", result["error"] + (
                        f"\n\n單號 {self.cfg['form_type']}-{self.doc_no} 已經建立，已填的資料都在 CRM 裡，請到瀏覽器確認。"
                        if self.doc_no else ""))
                result["doc"] = self.doc_no
                if not result["ok"] and getattr(self, "after_steps", None):
                    self.after_steps()
                if keep_open and not headless and self.doc_no and browser.is_connected() and not self.close_event.is_set():
                    self.manual = True
                    self.log("瀏覽器保持開啟，請檢查後自行按「結束編輯」。檢查完按「關閉瀏覽器」或直接關掉瀏覽器視窗。")
                    while browser.is_connected() and ctx.pages and not self.close_event.is_set():
                        try:
                            ctx.pages[0].wait_for_timeout(500)
                        except Exception:
                            break
            except FillError as e:
                result["error"] = str(e)
                self.log("✖ " + result["error"].replace("\n", " "))
                self.on_problem("無法開始", result["error"])
            finally:
                try:
                    if browser:
                        browser.close()
                except Exception:
                    pass
        return result

    def run(self, rows, existing_doc="", headless=False, keep_open=True, shot="", resume_base=None, source_name=""):
        """resume_base 有給＝接續上次中斷的單（existing_doc 是那張單的單號）。"""
        result_extra = {}
        self.report, self.base, self.done_count = [], 0, 0

        def steps():
            self.login()
            self.open_form()
            if existing_doc:
                self.open_document(existing_doc)
            else:
                self.new_document()
            self.edit_detail()
            base = self.fill_rows(rows, resume_base)
            if shot:
                self.page.screenshot(path=shot)
            self.log(f"填寫完成：{self.cfg['form_type']}-{self.doc_no}，共 {len(rows)} 筆。尚未結束編輯。")
            warnings = list(self.mismatches)
            if base == 0:
                total = self._check_total(rows)
                if total:
                    warnings.append(total)
            result_extra["warning"] = "\n".join(warnings)
            self._save_report(rows, source_name, result_extra)
            self.on_state("done")

        def save_report_on_failure():
            if "report" not in result_extra:
                self._save_report(rows, source_name, result_extra)

        self.after_steps = save_report_on_failure
        result = self._session(headless, steps, keep_open)
        result.update(result_extra)
        result.update(base=self.base, done=self.done_count)
        return result

    def _save_report(self, rows, source_name, result_extra):
        if not self.report or not self.doc_no:
            return
        counts = {}
        for item in self.report:
            counts[item["status"]] = counts.get(item["status"], 0) + 1
        summary = f"共 {len(rows)} 筆：" + "、".join(f"{k} {v}" for k, v in counts.items())
        try:
            path = write_report(f"{self.cfg['form_type']}-{self.doc_no}", source_name, self.report, summary)
            result_extra["report"] = path
            self.log(f"結果報告已存到：{path}")
        except Exception as e:
            self.log(f"（結果報告存檔失敗：{e}）")

    def test_login(self):
        """只測試能不能登入、能不能開啟費用申請單作業，不新增任何資料。"""
        def steps():
            self.login()
            self.open_form()
            self.log("測試成功：可以登入，也可以開啟「費用申請單建立作業」。")

        result = self._session(True, steps, False)
        result["companies"] = self.companies
        return result


def selftest():
    """確認這台電腦跑得起來：能啟動瀏覽器、打得開設定的 CRM 登入頁（不登入、不新增資料）。結果寫到 logs\\selftest.txt。"""
    lines = [f"{APP_NAME} v{APP_VERSION} 自我檢查 {datetime.datetime.now():%Y-%m-%d %H:%M:%S}", f"程式位置：{BASE_DIR}"]
    try:
        cfg = load_config()
        import tempfile
        with tempfile.TemporaryDirectory() as tmp:  # Excel 讀寫（範本、結果報告）
            path = create_template(cfg, os.path.join(tmp, "t.xlsx"))
            wb = openpyxl.load_workbook(path)
            wb.worksheets[0]["D2"], wb.worksheets[0]["E2"] = "自我檢查", datetime.datetime(2026, 1, 1)
            wb.worksheets[0]["F2"], wb.worksheets[0]["H2"], wb.worksheets[0]["K2"] = "3B", cfg["allowed_items"][0], 1
            wb.save(path)
            rows, _ = read_excel(path, cfg)
            lines.append(f"Excel 讀寫：{'OK' if len(rows) == 1 and not rows[0]['_errors'] else '異常 ' + str(rows)}")
        import calendar_sync  # Google 日曆：時區資料、iCal 解析、案號／停車費／耗材解析
        ics = ("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:a\r\nDTSTART:20261001T010000Z\r\n"
               "SUMMARY:test\r\nDESCRIPTION:EN2026000001 X\\n停車費 40\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n").encode("utf-8")
        cal = calendar_sync.icalendar.Calendar.from_ical(ics)
        evs = calendar_sync.recurring_ical_events.of(cal).between(datetime.datetime(2026, 9, 30, tzinfo=calendar_sync.TZ),
                                                                   datetime.datetime(2026, 10, 2, tzinfo=calendar_sync.TZ))
        desc = calendar_sync._clean(evs[0].get("DESCRIPTION"))
        ok = calendar_sync.parse_case(desc)[0] == "EN2026000001" and calendar_sync.parse_parking(desc) == ["40"]
        lines.append(f"Google 日曆解析：{'OK' if ok else '異常 ' + repr(desc)}")
        filler = CrmFiller(cfg, "x", log=lines.append)
        with sync_playwright() as p:
            browser = filler._launch(p, True)
            lines.append(f"瀏覽器啟動：OK（{browser.version}）")
            page = browser.new_page()
            if cfg.get("url"):
                page.goto(cfg["url"], wait_until="load", timeout=60000)
                found = page.locator("#TextBox1").count() and page.locator("#DropDownList1").count()
                lines.append("CRM 登入頁：" + ("OK" if found else "打得開，但不是登入頁"))
            else:
                lines.append("CRM 登入頁：還沒有設定網址，略過")
            browser.close()
        lines.append("結果：OK")
    except Exception as e:
        lines.append(f"結果：失敗 - {type(e).__name__}: {e}")
    os.makedirs(LOG_DIR, exist_ok=True)
    with open(os.path.join(LOG_DIR, "selftest.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def main():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("excel")
    ap.add_argument("--doc", default="", help="接續填寫既有單號（不新增）")
    ap.add_argument("--headless", action="store_true")
    ap.add_argument("--no-keep", action="store_true")
    ap.add_argument("--shot", default="")
    args = ap.parse_args()
    cfg = load_config()
    rows, warnings = read_excel(args.excel, cfg)
    for w in warnings:
        print("⚠", w)
    bad = [f"第 {r['_excel_row']} 列：{'；'.join(r['_errors'])}" for r in rows if r["_errors"]]
    if bad:
        print("Excel 有錯誤，不執行：\n" + "\n".join(bad))
        return
    print(f"Excel 共 {len(rows)} 筆")
    filler = CrmFiller(cfg, decrypt_password(cfg.get("password_enc", "")),
                       on_row=lambda i, s, n: print(f"  [{i + 1}] {s} {n}"),
                       on_problem=lambda t, m: print(f"!! {t}: {m}"))
    print(filler.run(rows, existing_doc=args.doc, headless=args.headless, keep_open=not args.no_keep, shot=args.shot))


if __name__ == "__main__":
    main()
