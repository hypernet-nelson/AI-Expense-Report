# AI智能報帳系統

[![Version](https://img.shields.io/badge/version-1.11-blue)](https://github.com/hypernet-nelson/expense-report/releases)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%20%2F%2011-0078D6)](#-下載與安裝)
[![Python](https://img.shields.io/badge/python-3.9-3776AB?logo=python&logoColor=white)](#2-開發環境)

把費用明細自動填進公司 WebCRM「費用申請單建立作業」的單身。
資料來源可以是 **Google 日曆**（自動算公里數與油資）、**Excel 範本**，或在程式裡手動輸入。
程式填完就停下來，**不會**按「結束編輯」，也**不會**送簽，最後由使用者自己檢查。

<p align="center">
  <img src="assets/home.png" width="900" alt="首頁：選擇資料來源，上方是 4 個步驟">
</p>
<p align="center"><sub>↑ 首頁：照上方 4 個步驟走——選擇資料來源 → 選擇行程 → 確認單身 → 上傳到 CRM。</sub></p>

## ✨ 特色

- **從 Google 日曆產生單身** — 行程標題變備註、地點用 Google 地圖算開車公里數，金額＝公里 × 油資補助。
- **說明欄關鍵字** — 第一行寫案號與客戶名稱；「停車費 40」「ETC 60」「耗材 40 買壓條」各自另成一筆。
- **三種里程算法** — 只算當天最遠（預設）、依序串接、每個地點各自來回。
- **防呆** — 類別與項目代號白名單、必填檢查；CRM 跳出任何訊息就立刻停下來報錯，不會亂填。
- **填完會核對** — 全部填完後回讀 CRM 單身與來源資料比對，產生「填寫結果」對照表。
- **中斷可接續** — 用同一份資料再按「開始填寫」，會先核對已存的筆數再從中斷處繼續；同一份資料填過會先警告。
- **帳密加密** — 密碼與日曆網址用 Windows DPAPI 加密，綁這台電腦的 Windows 帳戶。
- **自動更新** — 開啟時檢查新版，按一下「更新」就換新，設定與紀錄都保留。

## 🚀 下載與安裝

1. 到 [Releases](https://github.com/hypernet-nelson/expense-report/releases) 下載最新的 `AIExpenseReport.zip`。
2. 解壓縮到任何資料夾，執行 `AI智能報帳系統.exe`（不用安裝；請不要只複製裡面的執行檔）。
3. Windows 如果跳出「已保護您的電腦」，按「其他資訊」→「仍要執行」。

需要 Windows 10 或 11 與 Microsoft Edge（Windows 內建），並連得到公司的 CRM 與網路。

## ⚡ 怎麼用

**第一次使用**：到「設定」頁填自己的 CRM 帳號、密碼，按「測試登入」，出現「登入成功」後按「儲存設定」。
要用 Google 日曆的話，在首頁點「從 Google 日曆產生」，程式會一步一步教你複製「iCal 非公開網址」貼上。

**每次報帳**：

| 步驟 | 做什麼 |
|---|---|
| 1. 選擇資料來源 | Google 日曆、匯入 Excel，或空白表格自己填 |
| 2. 選擇行程 | 只有 Google 日曆才有：選期間、讀取、勾選要報的行程 |
| 3. 確認單身 | 在表格裡點兩下就能修改；紅框是必填，黃色「未填」是提醒（仍可上傳） |
| 4. 上傳到 CRM | 按「開始填寫」；填寫中請不要操作電腦，要中止按上方紅色的「停止填寫」 |

填完到瀏覽器檢查，沒問題自己按「結束編輯」再送簽。完整的操作說明在 [`使用說明.txt`](使用說明.txt)。

> **注意**：CRM 是邊填邊存的，按下「開始填寫」就會產生申請單號。不要的單請自己到 CRM 作廢。

### Google 日曆要怎麼寫

行程照下圖的方式填，程式就讀得到案號、停車費、耗材與 ETC（程式裡按「! 使用規則說明」也看得到這張圖）：

<p align="center">
  <img src="說明圖片/rules.png" width="820" alt="Google 日曆的填寫規則：標題、日期、地點、案號與客戶名稱、停車費、耗材、ETC">
</p>

### 版本與更新

「關於」分頁可以看目前版本、檢查更新，以及每一版的更新內容。

<p align="center">
  <img src="assets/about.png" width="820" alt="關於分頁：版本資訊、檢查更新與版本紀錄">
</p>

---

# 給開發者

## 1. 專案結構

```
expense-report/
├─ crm_gui.py            操作視窗（PySide6）：4 步驟流程、設定頁、日曆教學、執行時的進度視窗
├─ crm_fill.py           核心：設定讀寫（DPAPI 加密）、Excel 讀取與檢查、範本產生、Playwright 自動填 CRM、結果報表
├─ calendar_sync.py      Google 日曆（iCal）→ 單身；用 Google 地圖算開車公里數（有快取）
├─ updater.py            程式自動更新：檢查 GitHub Releases、下載並替換（保留個人資料）
├─ changelog.py          版本紀錄（「關於」分頁、Release 說明都讀這裡）
├─ build.bat             打包：dist\AI智能報帳系統\ 與 release\AIExpenseReport.zip
├─ tools/                make_version_json.py、publish_github.py（發佈到 GitHub Releases）
├─ 啟動AI智能報帳系統.bat  開發時用 pythonw 直接啟動 GUI
├─ 使用說明.txt           給使用者的說明
├─ icon/                 logo.png（視窗圖示）、logo.ico（打包 exe 用）
├─ 表格範本/              費用申請單範本.xlsx（程式也可以用 create_template() 重新產生）
├─ 說明圖片/              程式內「iCal 教學」「日曆使用規則」對話框用的圖（ical_1~5.png、rules.png）
├─ assets/               這份說明用的截圖
└─ 開發紀錄.md            每一輪的需求、做法、測試結果與踩過的坑
```

程式執行後會在程式旁邊自動產生下列檔案／資料夾（含個人資料，**不要**提交或轉發）：

| 路徑 | 內容 |
|---|---|
| `config.json` | 儲存設定後會寫入帳號、加密密碼、加密的 iCal 網址、排除清單、欄寬 |
| `history.json` | 每次填寫的紀錄（單號、筆數、資料指紋，用來偵測重複報帳與接續填寫） |
| `distance_cache.json` | Google 地圖查過的起訖點公里數（快取 180 天） |
| `logs/` | 每日執行紀錄、錯誤截圖 |
| `填寫結果/` | 每次填寫的對照表 Excel |

---

## 2. 開發環境

- Windows 10/11（密碼加密用 Windows DPAPI，只能在 Windows 跑）
- Python **3.9**（原開發環境 3.9.11）
- Microsoft Edge（Playwright 用 `channel="msedge"`，不需要另外下載 Playwright 瀏覽器）

```bash
pip install PySide6 playwright openpyxl icalendar recurring-ical-events requests
python crm_gui.py              # 開 GUI
python crm_gui.py --selftest   # 不開視窗，自我檢查（相依套件、日曆解析、瀏覽器啟動），結果寫到 logs/
python crm_fill.py 檔案.xlsx [--doc 既有單號] [--headless] [--no-keep] [--shot 截圖.png]   # 命令列直接填單（測試用）
```

## 3. 打包發佈

1. 改 `crm_fill.py` 的 `APP_VERSION`，並在 `changelog.py` 最上面加一筆版本紀錄。
2. 執行 `build.bat`：PyInstaller onedir 打包到 `dist\AI智能報帳系統\`，把 `使用說明.txt`、`icon\`、`表格範本\`、`說明圖片\` 放到 exe 旁（程式打包後用 exe 所在資料夾當 `BASE_DIR`），再壓成 `release\AIExpenseReport.zip`。
   **不放 `config.json`**：第一次執行會用預設值自動建立，避免把帳號、CRM 網址、個人排除清單發出去。
3. `python tools\publish_github.py`：建立 GitHub Release 並上傳 zip（需要 GitHub CLI 並已登入）。已安裝的程式開啟時就會偵測到新版。
4. 打包後可執行 `AI智能報帳系統.exe --selftest` 確認沒問題。

---

## 4. 主要流程與設計重點

### 4.1 填 CRM（`crm_fill.CrmFiller`）
1. 開 Edge → 登入 WebCRM（網址、帳號、公司別取自設定）
2. 開「費用申請單建立作業」→ 新增 → 申請單別（預設 141）→ 取得申請單號
3. 「編輯單身」逐列填：來源單號、客戶名稱、日期、類別代號、項目代號、里程數、原幣金額、專案代號、備註
4. 每填一欄就檢查 CRM 自動帶出的欄位（類別名稱、項目名稱、本幣金額）；CRM 跳出任何訊息就立刻停下來報錯
5. 全部填完後回讀 CRM 單身，與來源資料比對，產生「填寫結果」對照表
6. 瀏覽器保持開啟，讓使用者自己檢查、結束編輯、送簽

- **邊填邊存**：CRM 一按新增就產生單號，每筆單身即時存檔。中斷後用同一份資料再按「開始填寫」會問要不要「接著填」：先核對 CRM 上已存的筆數與內容，再從中斷處繼續（`history.json` 的 `fingerprint`、`base`、`done`）。
- **重複報帳警告**：同一份資料（`rows_fingerprint`）填過會先警告。
- **代號限制**：`allowed_categories`、`allowed_items` 白名單；`BLOCKED_CATEGORIES`（3C）一律禁止。
- **里程**：`mileage_items` 必填（沒填黃色提醒，仍可上傳）；`mileage_optional_items` 可填可不填；其他項目不填里程。金額＝四捨五入整數公里 × 油資補助（`mileage_rate`，預設 6.19 元/公里），四捨五入到元。
- **安全**：密碼與 iCal 網址用 Windows DPAPI 加密（綁該台電腦的 Windows 帳戶，換電腦解不開）；舊版存成明碼的會在讀設定時自動轉成加密。

### 4.2 Google 日曆（`calendar_sync.py`）
- 用使用者的**iCal 非公開網址**讀行程（`icalendar` + `recurring_ical_events`，時區 Asia/Taipei）；全天行程不列入。
- 標題 → 備註；地點 → 用 Google 地圖算公里數；說明欄第一行「EN2026000001 客戶名稱」→ 專案代號＋客戶名稱。
- 說明欄「停車費 40」→ 另一筆停車費（`parking_item`，593013）；「ETC 60」→ 另一筆過路費（`etc_item`，593014，不分大小寫）；「耗材 40 買壓條」→ 另一筆耗材（`consumable_item`，5901）。
- `exclude_keywords`：標題含這些字的行程略過（比對時忽略括號、空白、全半形、大小寫）。
- 公里數：`MapsRouter` 在背景開瀏覽器查 Google 地圖開車路線，結果存 `distance_cache.json`。
  - `distance_mode`：average（最近＋最遠 ÷2，預設）／shortest／longest
  - `mileage_mode`：**farthest**（預設，一天只報「起點 → 當天最遠 → 起點」，單程 ×2）／chain（依序串接每個地點，可加回程 `round_trip`）／each（每個地點各自來回：起點 → 地點 → 起點，一天三個地點就是三趟，各算去程＋回程）
- 起點：`start_name`、`start_address`（預設公司地址）。

### 4.3 GUI（`crm_gui.py`）
4 步驟：①選擇資料來源（日曆／Excel／空白表格）→ ②選擇行程（只有日曆）→ ③確認單身（可直接編輯、紅框必填、黃色提醒）→ ④上傳到 CRM。
填寫在 `Worker`（QThread）中跑，畫面上方 `RunOverlay` 顯示進度、預估時間與「停止填寫」。只允許開一個實例（`single_instance`）。

---

## 5. 版本紀錄

完整的逐輪開發過程、測試結果與踩過的坑請看 **[`開發紀錄.md`](開發紀錄.md)**。

| 版本 | 日期 | 重點 |
|---|---|---|
| v1.0–v1.3 | 2026-10-13 | 可行性測試 → PySide6 介面、防呆、DPAPI 加密 → 3C 禁止、單一實例 → 修正超過 12 列填錯列、執行中提示視窗與停止 |
| v1.4 | 2026-10-13 | 「費用申請單自動填寫」第一個發佈版：速度約快一倍、填寫結果報告、中斷接續、Excel 範本（里程自動算油資） |
| v1.5 | 2026-10-14 | **改名 AI智能報帳系統**：Google 日曆＋Google 地圖算公里、4 步驟引導介面、停車費／耗材另成一筆、里程必填／選填規則、讀取放寬、iCal 圖解、使用規則說明、期間選擇器、欄寬記憶 |
| v1.6 | 2026-10-16 | 里程預設「只算當天最遠」（其他地點不另列）、「沒勾的加入排除名單」 |
| v1.7 | 2026-10-23 | 修正 IPv6 不通的網路（如家用 WiFi）讀 Google 日曆卡住 |
| v1.8 | 2026-11-30 | 里程計算新增第 3 種「每個地點各自來回」（每趟都從起點出發再回起點，去程＋回程分別查 Google 路線） |
| v1.9 | 2026-11-30 | GitHub 自動更新（開啟時檢查、一鍵更新、保留個人資料）＋「關於」分頁與版本紀錄 |
| v1.10 | 2026-12-01 | 行程說明欄寫「ETC 60」會另外產生一筆過路費（593014） |
| v1.11 | 2026-12-01 | 「使用規則說明」圖片加上 ETC 的寫法，範例改成 4 筆單身。**目前版本** |

各版的執行檔在 [Releases](https://github.com/hypernet-nelson/expense-report/releases)；要自己打包請看第 3 節。

---

## 6. 已知限制

- **CRM 改版風險**：填單是靠 Playwright 操作 WebCRM 的畫面（元件 ID 如 `GridUserControl1`），CRM 畫面一改就要跟著修。程式偵測到不對會停下來報錯，不會亂填。
- **Google 地圖改版風險**：公里數是讀 Google 地圖網頁的結果，不是用 API，地圖網頁一改就要調 `MapsRouter`。
- **只支援 Windows**（DPAPI、`ctypes.windll`）。
- 設定預設值寫死公司資訊（登入網址、公司別「圓方科技」、起點地址、單別 141、類別 3B、項目代號清單、油資 6.19），換公司或規則時改 `crm_fill.DEFAULT_CONFIG` 與 `config.json`。
- 項目代號名稱對照 `ITEM_NAMES` 是 2026-10-13 從 CRM 抄出來的，CRM 新增代號時要更新。
- `exclude_keywords` 預設值是原部門（工一組）的例行會議名稱，給其他部門用時要調整。
- `說明圖片/` 是 Google 日曆畫面截圖，個人姓名已打馬賽克；Google 日曆介面改版時要重拍。
- `說明圖片/rules.png` 第 3 點的里程說明還是 v1.5 的「依序串接」，v1.6 預設已改成「只算當天最遠」，圖要更新。
- 沒有自動化測試；`--selftest` 只檢查環境與相依套件。
