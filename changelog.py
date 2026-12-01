# -*- coding: utf-8 -*-
"""版本紀錄：「關於」分頁、release/version.json 與 GitHub Release 說明都讀這裡。
新版本加在最上面；crm_fill.APP_VERSION 要和第一筆一致。"""

CHANGES = [
    ("1.11", "2026-12-01", [
        "「使用規則說明」圖片加上 ETC 的寫法（第 7 點），範例改成 4 筆單身",
    ]),
    ("1.10", "2026-12-01", [
        "Google 日曆行程說明欄寫「ETC 60」，會另外產生一筆過路費（項目代號 3B 593014，金額 60），寫法和停車費一樣",
    ]),
    ("1.9", "2026-11-30", [
        "新增 GitHub 自動更新：開啟程式時自動檢查新版，按「更新」就會下載並換新，設定與紀錄都會保留",
        "新增「關於」分頁：版本資訊、檢查更新與每一版的更新紀錄",
    ]),
    ("1.8", "2026-11-30", [
        "里程計算新增「每個地點各自來回」：每趟都從起點出發再回到起點（例如一天三個地點就是三趟來回），去程＋回程分別查 Google 路線",
    ]),
    ("1.7", "2026-10-23", ["修正 IPv6 不通的網路（如家用 WiFi）讀 Google 日曆卡住"]),
    ("1.6", "2026-10-16", ["里程預設「只算當天最遠」（其他地點不另列）", "「沒勾的加入排除名單」"]),
    ("1.5", "2026-10-14", [
        "改名 AI智能報帳系統",
        "Google 日曆產生單身＋Google 地圖算公里數",
        "4 步驟引導介面、停車費／耗材另成一筆、iCal 圖解教學、日曆使用規則說明、期間選擇器",
    ]),
    ("1.4", "2026-10-13", ["速度約快一倍、填寫結果報告、中斷後接續、新版 Excel 範本、里程自動算油資"]),
    ("1.0–1.3", "2026-10-13", ["可行性測試、PySide6 介面、代號防呆、DPAPI 加密、單一實例、執行中提示視窗與停止"]),
]


def notes(version):
    """某一版的更新說明（純文字）"""
    for v, _d, items in CHANGES:
        if v == version:
            return "\n".join(f"- {i}" for i in items)
    return ""


def html(accent="#2563eb", muted="#6b7280", on_accent="#ffffff"):
    out = []
    for i, (v, d, items) in enumerate(CHANGES):
        tag = (f' <span style="color:{on_accent}; background:{accent};">&nbsp;目前版本&nbsp;</span>' if i == 0 else "")
        out.append(f'<p style="margin:14px 0 4px 0"><b style="font-size:11pt">v{v}</b>{tag}'
                   f'　<span style="color:{muted}">{d}</span></p><ul style="margin-top:0">')
        out += [f"<li>{x}</li>" for x in items]
        out.append("</ul>")
    return "".join(out)
