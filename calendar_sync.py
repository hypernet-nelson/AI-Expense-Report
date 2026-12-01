# -*- coding: utf-8 -*-
"""從 Google 日曆（私人 iCal 網址）產生油資單身：

一個行程一筆；有地點的行程用 Google 地圖算公里數（第一個從「起點」出發，之後從上一個地點出發）。
回程（最後一個地點回到起點）不另外一筆，公里數加在當天最後一個有地點的那一筆。
同一天連續去同一個地點只算一筆，備註用第一個行程的標題。
說明欄裡的「EN2026050010-國防部-情次室」會拆成專案代號與客戶名稱。
"""
import datetime
import html
import json
import os
import re
import time
import unicodedata
import urllib.parse
from zoneinfo import ZoneInfo

import icalendar
import recurring_ical_events
import requests
import urllib3.util.connection

import crm_fill as core

# 只用 IPv4 連線：有些網路（家用 WiFi）IPv6 不通，requests 會先把每個 IPv6 位址等到逾時才換 IPv4，看起來像卡住
urllib3.util.connection.HAS_IPV6 = False

TZ = ZoneInfo("Asia/Taipei")
CACHE_PATH = os.path.join(core.BASE_DIR, "distance_cache.json")
CACHE_DAYS = 180  # 同樣的起訖點，半年內不重查
DISTANCE_MODES = {"average": "平均（最近＋最遠）÷ 2", "shortest": "最近的路線", "longest": "最遠的路線"}
MILEAGE_MODES = {"farthest": "只算當天最遠（起點 → 最遠 → 起點，單程 ×2）",
                 "chain": "依序串接（起點 → 每個地點 → … ，可加回程）",
                 "each": "每個地點各自來回（起點 → 地點 → 起點，每趟分開算）"}


class CalendarError(Exception):
    pass


# ── 讀日曆 ──────────────────────────────────────────────────────────────────────

def _clean(text):
    """日曆文字可能帶 HTML（說明欄）或 &quot; 之類的編碼：轉成純文字。"""
    if text is None:
        return ""
    text = html.unescape(str(text))
    text = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</li>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    return html.unescape(text).replace("\xa0", " ").strip()


def fetch_events(url, start_date, end_date):
    """讀取 start_date～end_date（含）的行程，依時間排序。

    回傳 [{"start": datetime, "allday": bool, "title", "location", "description"}]
    """
    url = (url or "").strip()
    if not url:
        raise CalendarError("還沒有設定 Google 日曆的 iCal 網址，請到「設定」填寫。")
    if url.startswith("webcal://"):
        url = "https://" + url[len("webcal://"):]
    try:
        resp = requests.get(url, timeout=40)
    except requests.RequestException as e:
        raise CalendarError(f"連不到 Google 日曆：{type(e).__name__}。請確認網路。")
    if resp.status_code in (401, 403, 404):
        raise CalendarError("Google 日曆拒絕讀取（網址錯誤，或私人網址已經被重設）。\n"
                            "請到 Google 日曆「設定 → 整合日曆 → iCal 格式的私人網址」重新複製。")
    if resp.status_code != 200 or b"BEGIN:VCALENDAR" not in resp.content[:2000]:
        raise CalendarError(f"讀到的內容不是日曆（HTTP {resp.status_code}），請確認貼上的是「iCal 格式」的網址。")
    try:
        cal = icalendar.Calendar.from_ical(resp.content)
        begin = datetime.datetime.combine(start_date, datetime.time(0), TZ)
        end = datetime.datetime.combine(end_date + datetime.timedelta(days=1), datetime.time(0), TZ)
        occurrences = recurring_ical_events.of(cal).between(begin, end)
    except Exception as e:
        raise CalendarError(f"日曆內容解析失敗：{type(e).__name__}: {e}")
    owner = urllib.parse.unquote(url.split("/ical/")[1].split("/")[0]).lower() if "/ical/" in url else ""
    events = []
    for ev in occurrences:
        if str(ev.get("STATUS", "")).upper() == "CANCELLED":
            continue
        declined = False
        attendees = ev.get("ATTENDEE")
        for att in attendees if isinstance(attendees, list) else ([attendees] if attendees else []):
            if owner and owner in str(att).lower() and str(att.params.get("PARTSTAT", "")).upper() == "DECLINED":
                declined = True
        start = ev.get("DTSTART").dt
        allday = not isinstance(start, datetime.datetime)
        if allday:
            start = datetime.datetime.combine(start, datetime.time(0), TZ)
        elif start.tzinfo is None:
            start = start.replace(tzinfo=TZ)
        else:
            start = start.astimezone(TZ)
        if not (start_date <= start.date() <= end_date):  # 前一天開始、跨進期間的行程不算
            continue
        events.append({"start": start, "allday": allday, "title": _clean(ev.get("SUMMARY")) or "（沒有標題）",
                       "location": _clean(ev.get("LOCATION")), "description": _clean(ev.get("DESCRIPTION")),
                       "declined": declined})
    events.sort(key=lambda e: (e["start"], e["title"]))
    return events


# ── 說明欄：案號與客戶名稱 ────────────────────────────────────────────────────

CASE_RE = re.compile(r"(?<![A-Za-z0-9])([A-Za-z]{2})\s*[-_]?\s*(\d{10})(?!\d)")
SEPARATORS = r"\s\-_—–－~～:：、,，/／|｜.。·•"


# 說明欄裡的停車費，例如「停車費 60」「停車費：120元」「停車費$80」
PARKING_RE = re.compile(r"停車費\s*[:：=]?\s*(?:NT\$|\$)?\s*(\d[\d,]*(?:\.\d+)?)\s*元?")


# 說明欄裡的 ETC 過路費，例如「ETC 60」「etc：120元」「ETC$80」（不分大小寫；英文單字裡的 etc 不算，後面一定要有金額）
ETC_RE = re.compile(r"(?<![A-Za-z])ETC(?![A-Za-z])\s*[:：=]?\s*(?:NT\$|\$)?\s*(\d[\d,]*(?:\.\d+)?)\s*元?", re.I)


# 說明欄裡的耗材，例如「耗材 80 壓條」「耗材：壓條 80元」「耗材 80」（品項可以寫在金額前面或後面）
CONSUMABLE_RE = re.compile(r"耗材[\s:：=]*(?P<pre>[^\d\n$]*?)[\s$]*(?:NT\$)?(?P<amt>\d[\d,]*(?:\.\d+)?)\s*元?[ \t]*(?P<post>[^\n]*)")
_YUAN_RE = re.compile(r"(\d[\d,]*(?:\.\d+)?)\s*元")


def parse_consumables(description):
    """回傳說明欄裡每一筆耗材 [(金額, 品項)]；品項沒寫就是空字串。"""
    text = unicodedata.normalize("NFKC", description or "")
    items = []
    for m in CONSUMABLE_RE.finditer(text):
        amount = core._number_text(m.group("amt").replace(",", ""))
        post = re.split(r"停車費|耗材|(?<![A-Za-z])ETC(?![A-Za-z])", m.group("post"), flags=re.I)[0]  # 同一行後面接著寫的停車費、ETC、下一筆耗材不算品項
        yuan = _YUAN_RE.search(post)
        if yuan and not re.match(r"\s*元", text[m.end("amt"):]):  # 「耗材 2包 80元」：金額是 80，「2包」是品項
            post = (m.group("amt") + post[:yuan.start()] + post[yuan.end():]).strip()
            amount = core._number_text(yuan.group(1).replace(",", ""))
        if not amount or float(amount) <= 0:
            continue
        name = " ".join(p.strip(" ：:、,，-－") for p in (m.group("pre"), post) if p.strip(" ：:、,，-－"))
        items.append((amount, name[:100]))
    return items


def parse_parking(description):
    """回傳說明欄裡每一筆停車費的金額（文字），沒有就是空清單。"""
    text = unicodedata.normalize("NFKC", description or "")
    amounts = []
    for m in PARKING_RE.finditer(text):
        amount = core._number_text(m.group(1).replace(",", ""))
        if amount and float(amount) > 0:
            amounts.append(amount)
    return amounts


def parse_etc(description):
    """回傳說明欄裡每一筆 ETC 過路費的金額（文字），沒有就是空清單。"""
    text = unicodedata.normalize("NFKC", description or "")
    amounts = []
    for m in ETC_RE.finditer(text):
        amount = core._number_text(m.group(1).replace(",", ""))
        if amount and float(amount) > 0:
            amounts.append(amount)
    return amounts


def parse_case(description):
    """從說明欄找「案號 + 客戶名稱」，例如 EN2026050010-國防部-情次室。

    每個人寫法不同：全形半形、空白、各種破折號、冒號都可以；客戶名稱在同一行或下一行都可以。
    回傳 (案號, 客戶名稱)，找不到就是空字串。客戶名稱裡的分隔符號統一成「-」。
    """
    text = unicodedata.normalize("NFKC", description or "")
    text = CONSUMABLE_RE.sub("", ETC_RE.sub("", PARKING_RE.sub("", text))).replace("停車費", "").replace("耗材", "")  # 停車費、ETC、耗材不算客戶名稱
    m = CASE_RE.search(text)
    if not m:
        return "", ""
    case_no = (m.group(1) + m.group(2)).upper()
    rest = text[m.end():]
    lines = [ln for ln in rest.split("\n")]
    first = lines[0] if lines else ""
    if not re.sub(f"[{SEPARATORS}]", "", first) and len(lines) > 1:  # 案號後面同一行沒東西：看下一行
        first = next((ln for ln in lines[1:] if ln.strip()), "")
    name = re.sub(f"^[{SEPARATORS}]+|[{SEPARATORS}]+$", "", first.strip())
    name = re.sub(r"[\s\-_—–－~～/／|｜·•]+", "-", name)
    return case_no, name


# ── 過濾不用報的行程 ──────────────────────────────────────────────────────────

_BRACKETS = r"[\s\[\]【】「」『』()（）〔〕［］<>《》｛｝{}]"


def _plain(text):
    return re.sub(_BRACKETS, "", unicodedata.normalize("NFKC", text or "")).lower()


def excluded_by(title, keywords):
    """標題包含任一個排除文字就回傳那個文字，否則回傳空字串。

    比對時忽略括號、空白、全形半形與大小寫，所以「[值班]」也會排除「［值班］」「[EOC值班]」。
    """
    plain = _plain(title)
    for kw in keywords or []:
        key = _plain(kw)
        if key and key in plain:
            return kw
    return ""


# ── Google 地圖算距離 ────────────────────────────────────────────────────────

_DISTANCE_JS = r"""() => {
  const main = document.querySelector('[role="main"]');
  if (!main) return {km: [], done: false};
  const km = [];
  for (const e of main.querySelectorAll('div, span')) {
    if (e.children.length) continue;
    const t = (e.textContent || '').trim();
    const m = t.match(/^([\d.,]+)\s*(公里|公尺)$/);
    if (m) km.push(parseFloat(m[1].replace(/,/g, '')) / (m[2] === '公尺' ? 1000 : 1));
  }
  const inputs = Array.from(document.querySelectorAll('input')).filter(i => i.offsetWidth && i.value).map(i => i.value);
  const body = document.body.innerText;
  return {km, inputs, notFound: /找不到|無法計算|could not calculate|can't find/i.test(body.slice(0, 3000))};
}"""


def location_key(text):
    """比對「是不是同一個地點」用：去掉空白與標點、全形轉半形。"""
    text = unicodedata.normalize("NFKC", text or "")
    return re.sub(r"[\s,，、.。()（）\-]", "", text).replace("臺", "台")


class MapsRouter:
    """在背景開一個瀏覽器查 Google 地圖的開車路線；查過的起訖點存在 distance_cache.json。"""

    def __init__(self, cfg, log=print, stop_check=None):
        self.cfg = cfg
        self.log = log
        self.stop_check = stop_check or (lambda: False)
        self.cache = {}
        self._pw = self._browser = self._page = None
        try:
            with open(CACHE_PATH, encoding="utf-8") as f:
                self.cache = json.load(f)
        except (OSError, ValueError):
            self.cache = {}

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    def close(self):
        try:
            if self._browser:
                self._browser.close()
            if self._pw:
                self._pw.stop()
        except Exception:
            pass
        self._pw = self._browser = self._page = None
        try:
            with open(CACHE_PATH, "w", encoding="utf-8") as f:
                json.dump(self.cache, f, ensure_ascii=False, indent=1)
        except OSError:
            pass

    def _open(self):
        if self._page:
            return self._page
        from playwright.sync_api import sync_playwright
        self._pw = sync_playwright().start()
        last = None
        for channel in dict.fromkeys([self.cfg.get("browser_channel") or "msedge", "msedge", "chrome"]):
            try:
                self._browser = self._pw.chromium.launch(channel=channel, headless=True)
                break
            except Exception as e:
                last = e
        if not self._browser:
            raise CalendarError(f"無法啟動瀏覽器查地圖：{last}")
        self._page = self._browser.new_context(locale="zh-TW", viewport={"width": 1400, "height": 900}).new_page()
        return self._page

    def routes(self, origin, destination):
        """回傳 {"km": [各條建議路線的公里數], "from": Google 認定的起點, "to": 認定的終點}；查不到回傳 None。"""
        key = f"{location_key(origin)}|{location_key(destination)}"
        hit = self.cache.get(key)
        if hit and time.time() - hit.get("time", 0) < CACHE_DAYS * 86400:
            return hit
        page = self._open()
        url = ("https://www.google.com/maps/dir/?api=1&travelmode=driving&hl=zh-TW&origin=" + urllib.parse.quote(origin)
               + "&destination=" + urllib.parse.quote(destination))
        for attempt in range(2):
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            last, stable = None, 0
            for _ in range(80):  # 最多約 20 秒
                if self.stop_check():
                    return None
                page.wait_for_timeout(250)
                got = page.evaluate(_DISTANCE_JS)
                if got.get("notFound") and not got["km"]:
                    break
                if got["km"]:
                    stable = stable + 1 if got["km"] == last else 0
                    last = got["km"]
                    if stable >= 2:  # 連續幾次都一樣，表示路線都列出來了
                        inputs = got.get("inputs") or []
                        result = {"km": got["km"], "from": inputs[0] if len(inputs) > 1 else "",
                                  "to": inputs[1] if len(inputs) > 1 else "", "time": time.time()}
                        self.cache[key] = result
                        return result
            if last:  # 有讀到但不夠穩定，還是用
                result = {"km": last, "from": "", "to": "", "time": time.time()}
                self.cache[key] = result
                return result
        return None


def pick_distance(km_list, mode):
    if not km_list:
        return None
    lo, hi = min(km_list), max(km_list)
    value = {"shortest": lo, "longest": hi}.get(mode, (lo + hi) / 2)
    return round(value + 1e-9, 1)


# ── 行程 → 單身 ─────────────────────────────────────────────────────────────

def plan_rows(events, cfg):
    """把選好的行程排成單身（還沒算公里）。

    回傳 [{"row": 單身欄位, "origin": 出發地或 None, "destination": 目的地或 None, "label": 說明,
            "return": 回程 {"origin", "destination", "label"} 或 None, "note": 給畫面看的說明（可省略）}]

    說明欄有「停車費 60」：緊接在那個行程後面另外一筆停車費（項目代號用設定的 parking_item、備註「停車費」）。
    說明欄有「ETC 60」：另外一筆過路費（etc_item，預設 593014、備註「ETC」）。
    說明欄有「耗材 80 壓條」：再另外一筆耗材（consumable_item、備註「壓條」；沒寫品項就留空，畫面會提醒）。
    """
    start_name = (cfg.get("start_name") or "起點").strip()
    start_addr = (cfg.get("start_address") or "").strip()
    farthest = cfg.get("mileage_mode", "farthest") == "farthest" and bool(start_addr)
    each = cfg.get("mileage_mode") == "each" and bool(start_addr)   # 每個地點都從起點出發、各自回到起點
    plans = []
    by_day = {}
    for ev in events:
        if not ev.get("allday"):
            by_day.setdefault(ev["start"].date(), []).append(ev)
    for day in sorted(by_day):
        prev_addr, prev_name, prev_key = start_addr, start_name, None
        last_located = None
        seen = set()  # 只算最遠：同一天去過的地點只查一次
        for ev in by_day[day]:
            case_no, customer = parse_case(ev.get("description"))
            row = {"日期": day.strftime("%Y/%m/%d"), "類別代號": cfg.get("default_category") or "3B",
                   "項目代號": cfg.get("default_item") or "593010", "備註": ev["title"][:100]}
            if case_no:
                row["專案代號"] = case_no
            if customer:
                row["客戶名稱"] = customer
            parking = []
            for amount in parse_parking(ev.get("description")):
                fee = {k: v for k, v in row.items() if k in ("日期", "類別代號", "專案代號", "客戶名稱")}
                fee.update({"項目代號": cfg.get("parking_item") or "593013", "備註": "停車費", "原幣金額": amount})
                parking.append({"row": fee, "origin": None, "destination": None, "label": "停車費", "return": None,
                                "note": f"由行程「{ev['title'][:30]}」說明欄的停車費 {amount} 元產生"})
            for amount in parse_etc(ev.get("description")):
                fee = {k: v for k, v in row.items() if k in ("日期", "類別代號", "專案代號", "客戶名稱")}
                fee.update({"項目代號": cfg.get("etc_item") or "593014", "備註": "ETC", "原幣金額": amount})
                parking.append({"row": fee, "origin": None, "destination": None, "label": "ETC", "return": None,
                                "note": f"由行程「{ev['title'][:30]}」說明欄的 ETC {amount} 元產生"})
            for amount, item_name in parse_consumables(ev.get("description")):
                fee = {k: v for k, v in row.items() if k in ("日期", "類別代號", "專案代號", "客戶名稱")}
                fee.update({"項目代號": cfg.get("consumable_item") or "5901", "原幣金額": amount})
                if item_name:
                    fee["備註"] = item_name
                parking.append({"row": fee, "origin": None, "destination": None, "label": "耗材", "return": None,
                                "note": f"由行程「{ev['title'][:30]}」說明欄的耗材 {amount} 元產生"})
            loc = (ev.get("location") or "").strip()
            if not loc:
                plans.append({"row": row, "origin": None, "destination": None,
                              "label": f"{ev['start']:%H:%M} 沒有地點，只填備註", "return": None})
                plans.extend(parking)
                continue
            key = location_key(loc)
            if key == prev_key or (farthest and key in seen):  # 同一天連續去同一個地點：只算一筆，備註用第一個行程（停車費還是要報）
                plans.extend(parking)
                continue
            if each:
                # 每個地點各自來回：起點 → 地點（去程）＋ 地點 → 起點（回程），每趟一列，不接續到下一個地點
                plans.append({"row": row, "origin": start_addr, "destination": loc,
                              "label": f"{start_name} → {loc}",
                              "return": {"origin": loc, "destination": start_addr,
                                         "label": f"{_short(loc)} → {start_name}（回程）"}})
                plans.extend(parking)
                prev_key = key
                continue
            if farthest:
                # 只算當天最遠：每個地點都從起點查單程，算完再挑最遠的那一筆 ×2（來回）
                seen.add(key)
                plans.append({"row": row, "origin": start_addr, "destination": loc,
                              "label": f"{start_name} → {loc}", "return": None, "farthest_day": day})
                plans.extend(parking)
                continue
            last_located = {"row": row, "origin": prev_addr if start_addr or prev_key else None, "destination": loc,
                            "label": f"{prev_name} → {loc}", "return": None}
            plans.append(last_located)
            plans.extend(parking)
            prev_addr, prev_name, prev_key = loc, loc, key
        if not farthest and cfg.get("round_trip", True) and last_located and start_addr:
            # 回程不另外一筆：回到起點的公里數加在當天最後一個有地點的那一筆
            last_located["return"] = {"origin": prev_addr, "destination": start_addr,
                                      "label": f"{_short(prev_name)} → {start_name}（回程）"}
    return plans


def _short(place):
    """「延平路607號, 320台灣桃園市中壢區…」這種取逗號前面那段，備註比較短。"""
    return re.split(r"[,，]", place)[0].strip() or place


def compute_rows(plans, cfg, log=print, progress=None, stop_check=None):
    """查每一段的公里數，回傳單身列表（每列多帶 _route / _note 給畫面顯示）。

    有回程的那一筆：里程數＝去程＋回程（各自依設定取最近/最遠/平均後相加），金額用加總後的公里數算。
    """
    mode = cfg.get("distance_mode") or "average"
    rate = float(cfg.get("mileage_rate") or core.MILEAGE_RATE)
    rows = []
    far = {}  # 只算當天最遠：日期 → [(rows 的位置, 單程公里數)]
    total_legs =sum((1 if p["origin"] and p["destination"] else 0) + (1 if p.get("return") else 0) for p in plans)
    done = 0
    with MapsRouter(cfg, log=log, stop_check=stop_check) as router:
        def leg(origin, destination, label):
            nonlocal done
            done += 1
            if progress:
                progress(done, total_legs, label)
            found = router.routes(origin, destination)
            km = pick_distance(found["km"], mode) if found else None
            if km is None:
                log(f"  ⚠ 查不到路線：{label}")
                return None, f"查不到路線：{label}"
            routes = "、".join(core._number_text(k) for k in found["km"])
            resolved = f"（Google 認定：{found['to']}）" if found.get("to") else ""
            log(f"  {label}：{routes} 公里 → {core._number_text(km)} 公里")
            return km, f"{label}：路線 {routes} 公里，取 {core._number_text(km)}{resolved}"

        for p in plans:
            if stop_check and stop_check():
                raise CalendarError("已取消。")
            row = dict(p["row"])
            row["_route"] = p["label"]
            if not (p["origin"] and p["destination"]):
                if p.get("note"):
                    row["_note"] = p["note"]
                elif "沒有地點" in p["label"]:
                    row["_note"] = "日曆沒有地點：請自己填金額，或刪掉這一列"
                rows.append(row)
                continue
            if p.get("farthest_day"):
                km, note = leg(p["origin"], p["destination"], p["label"])
                row["_note"] = note
                far.setdefault(p["farthest_day"], []).append((len(rows), km))
                rows.append(row)
                continue
            notes, total, missing = [], 0.0, False
            for origin, destination, label in [(p["origin"], p["destination"], p["label"])] + (
                    [(p["return"]["origin"], p["return"]["destination"], p["return"]["label"])] if p.get("return") else []):
                km, note = leg(origin, destination, label)
                notes.append(note)
                if km is None:
                    missing = True
                else:
                    total += km
            if p.get("return"):
                row["_route"] = f"{p['label']}，再{p['return']['label']}"
            if missing:
                notes.insert(0, "有一段查不到路線，請自己確認公里數與金額")
            if total > 0:
                km = core.round_half_up(round(total, 4))  # 里程數不要小數：去程＋回程加總後四捨五入
                row["里程數"] = core._number_text(km)
                row["原幣金額"] = core._number_text(core.round_half_up(km * rate))
                row["_auto_amount"] = True
                if p.get("return"):
                    notes.append(f"去程＋回程共 {core._number_text(round(total, 1))} 公里，四捨五入 {row['里程數']} 公里")
            row["_note"] = f"取{DISTANCE_MODES.get(mode, '')}。" + "；".join(notes)
            rows.append(row)
    start_name = (cfg.get("start_name") or "起點").strip()
    drop = set()
    for day, legs in far.items():
        # 只算當天最遠：一天只報一趟「起點 → 最遠 → 起點」＝單程 ×2；其他地點那一列拿掉（停車費、耗材照留）
        found = [(i, km) for i, km in legs if km is not None]
        best = max(found, key=lambda x: x[1])[0] if found else None
        head = f"取{DISTANCE_MODES.get(mode, '')}，只算當天最遠。"
        others = [rows[i]["備註"] for i, km in legs if i != best and km is not None]
        for i, km in legs:
            row = rows[i]
            if i == best:
                miles = core.round_half_up(round(km * 2, 4))
                row["里程數"] = core._number_text(miles)
                row["原幣金額"] = core._number_text(core.round_half_up(miles * rate))
                row["_auto_amount"] = True
                row["_route"] = f"{row['_route']} → {start_name}（當天最遠，來回）"
                row["_note"] = head + f"{row['_note']}；來回 ×2 共 {core._number_text(round(km * 2, 1))} 公里，四捨五入 {row['里程數']} 公里" \
                    + (f"；當天另外去的（比較近，不另列）：{'、'.join(others)}" if others else "")
            elif km is None:
                row["_note"] = head + f"{row['_note']}；查不到路線，不知道是不是最遠：不需要就刪掉這一列，是最遠的話請自己填公里數與金額"
            else:
                drop.add(i)
                log(f"  {row['日期']} {row['備註']}：不是當天最遠，不另列")
    return [r for i, r in enumerate(rows) if i not in drop]
