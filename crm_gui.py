# -*- coding: utf-8 -*-
"""AI智能報帳系統 - 操作視窗（PySide6，外觀沿用 wexex 的 indigo 色系）"""
import colorsys
import ctypes
import os
import sys
import threading
import time
from datetime import datetime

from PySide6.QtCore import QDate, QEvent, QObject, QPointF, QRectF, QSize, Qt, QThread, QTimer, Signal
from PySide6.QtGui import (
    QBrush, QColor, QDoubleValidator, QIcon, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap, QRadialGradient,
    QTextCursor)
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QDateEdit, QDialog, QFileDialog, QFrame, QGridLayout,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox, QProgressBar, QPushButton, QScrollArea,
    QSizePolicy, QStackedWidget, QStyledItemDelegate, QTableWidget, QTableWidgetItem, QTextBrowser, QTextEdit,
    QVBoxLayout, QWidget)

import calendar_sync as calsync
import changelog
import updater
import crm_fill as core

ICON_PATH = os.path.join(core.BASE_DIR, "icon", "logo.png")
ICON_MARGIN = 0.075  # logo.png 四周的留白比例，顯示時裁掉
DATA_COLUMNS = ["客戶名稱", "日期", "類別代號", "項目代號", "里程數", "原幣金額", "專案代號", "備註", "來源單號"]
TABLE_COLUMNS = ["列", "狀態"] + DATA_COLUMNS + ["說明"]
STATUS_COL, NOTE_COL = 1, len(TABLE_COLUMNS) - 1
# 表格標題（「說明」只是給人看的，不會填進 CRM）
TABLE_HEADERS = [("說明（只在系統顯示，不會上傳 CRM）" if c == "說明" else c) for c in TABLE_COLUMNS]
COLUMN_WIDTHS = {"列": 40, "狀態": 78, "客戶名稱": 132, "日期": 90, "類別代號": 72, "項目代號": 90, "里程數": 74,
                 "原幣金額": 78, "專案代號": 114, "備註": 120, "來源單號": 72}
STATUS_TOKEN = {"可上傳": "muted", "填寫中": "accent", "完成": "good", "需檢查": "warn", "失敗": "bad", "要修正": "bad", "已停止": "warn"}
STATUS_HELP = ("上傳前：「可上傳」＝檢查通過；「要修正」＝有欄位要改，原因在最右邊「說明」。\n"
               "上傳中／後：填寫中、完成、需檢查（CRM 上的內容和表格不一樣）、失敗、已停止。")

# ── Design tokens（與 wexex 相同）────────────────────────────────────────────────
_TOKENS = {"bg": "#F1F4FB", "panel": "#FFFFFF", "panel2": "#F7F9FE",
           "ink": "#161A2E", "muted": "#6B7391", "faint": "#A2A9C4", "line": "#E1E6F4",
           "accent": "#4361EE", "accent2": "#6480F5", "accentInk": "#FFFFFF",
           "soft": "#E9EDFC", "softLine": "#CFD8F6",
           "good": "#12B76A", "bad": "#F04438", "warn": "#F79009",
           "field": "#EEF2FB", "fieldLine": "#B9C5EA"}  # 輸入格子：比卡片深一點的底色與明顯框線，一眼看得出哪裡可以填


def T(name):
    return _TOKENS[name]


def _rgb(hex_color):
    h = hex_color.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _tint(token, alpha):
    r, g, b = _rgb(T(token))
    return f"rgba({r},{g},{b},{alpha})"


def _lighten(hex_color, amt):
    r, g, b = _rgb(hex_color)
    h, l, s = colorsys.rgb_to_hls(r / 255, g / 255, b / 255)
    r, g, b = colorsys.hls_to_rgb(h, min(1.0, l + amt), s)
    return f"#{int(r * 255):02X}{int(g * 255):02X}{int(b * 255):02X}"


def card_css():
    return f"background: {T('panel')}; border: 1px solid {T('line')}; border-radius: 16px;"


def _primary_btn_css(radius=13, fs=15):
    hi = _lighten(T("accent2"), 0.10)
    hi_hover = _lighten(T("accent2"), 0.17)
    ring = _lighten(T("accent"), 0.30)
    return (f"QPushButton {{ background: qlineargradient(x1:0,y1:0,x2:0.9,y2:1,"
            f" stop:0 {hi}, stop:0.55 {T('accent2')}, stop:1 {T('accent')});"
            f" color: {T('accentInk')}; font-weight: 800; font-size: {fs}px;"
            f" border-radius: {radius}px; border: 2px solid transparent; padding: 0 16px; }}"
            f"QPushButton:hover {{ background: qlineargradient(x1:0,y1:0,x2:0.9,y2:1,"
            f" stop:0 {hi_hover}, stop:1 {T('accent2')}); }}"
            f"QPushButton:pressed {{ background: {T('accent')}; padding-top: 2px; }}"
            f"QPushButton:focus {{ border: 2px solid {ring}; }}"
            f"QPushButton:disabled {{ background: {T('line')}; color: {T('faint')};"
            " border: 2px solid transparent; }")


def _ghost_btn_css(radius=11):
    return (f"QPushButton {{ background: {T('panel2')}; color: {T('ink')};"
            f" border: 1px solid {T('line')}; border-radius: {radius}px; font-size: 13px; padding: 0 16px; }}"
            f"QPushButton:hover {{ background: {T('soft')}; border-color: {T('softLine')}; }}"
            f"QPushButton:pressed {{ background: {T('soft')}; padding-top: 1px; }}"
            f"QPushButton:focus {{ border: 1px solid {T('accent')}; }}"
            f"QPushButton:disabled {{ color: {T('faint')}; }}")


def _soft_btn_css(pad="6px 14px", fs=13):
    press_top = int(pad.split()[0].rstrip("px")) + 1
    return (f"QPushButton {{ background: {T('panel2')}; color: {T('ink')};"
            f" border: 1px solid {T('line')}; border-radius: 10px;"
            f" padding: {pad}; font-size: {fs}px; }}"
            f"QPushButton:hover {{ background: {T('soft')}; border-color: {T('softLine')}; }}"
            f"QPushButton:pressed {{ background: {T('soft')}; padding-top: {press_top}px; }}"
            f"QPushButton:focus {{ border: 1px solid {T('accent')}; }}"
            f"QPushButton:disabled {{ color: {T('faint')}; }}")


def _ui_assets():
    """下拉箭頭與勾勾的 SVG（樣式表只能用檔案路徑），寫到暫存資料夾。"""
    import tempfile
    folder = os.path.join(tempfile.gettempdir(), "crm_expense_fill_ui")
    os.makedirs(folder, exist_ok=True)
    files = {
        "chevron": f'<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 12 12">'
                   f'<path d="M2.5 4.5 L6 8 L9.5 4.5" fill="none" stroke="{_TOKENS["muted"]}" stroke-width="1.6" '
                   f'stroke-linecap="round" stroke-linejoin="round"/></svg>',
        "check": '<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 12 12">'
                 '<path d="M2.5 6.2 L5 8.6 L9.6 3.6" fill="none" stroke="#FFFFFF" stroke-width="1.8" '
                 'stroke-linecap="round" stroke-linejoin="round"/></svg>',
        "left": f'<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 12 12">'
                f'<path d="M7.5 2.5 L4 6 L7.5 9.5" fill="none" stroke="{_TOKENS["ink"]}" stroke-width="1.6" '
                f'stroke-linecap="round" stroke-linejoin="round"/></svg>',
        "right": f'<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 12 12">'
                 f'<path d="M4.5 2.5 L8 6 L4.5 9.5" fill="none" stroke="{_TOKENS["ink"]}" stroke-width="1.6" '
                 f'stroke-linecap="round" stroke-linejoin="round"/></svg>',
    }
    paths = {}
    for name, svg in files.items():
        path = os.path.join(folder, name + ".svg")
        with open(path, "w", encoding="utf-8") as f:
            f.write(svg)
        paths[name] = path.replace("\\", "/")
    return paths


_QSS_TEMPLATE = """
QWidget {{
    font-family: "Segoe UI Variable Display", "Segoe UI", "Microsoft JhengHei UI", sans-serif;
    color: {ink};
    font-size: 13px;
    background: transparent;
}}
QMainWindow {{ background: {bg}; }}
QScrollArea {{ border: none; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: {softLine}; border-radius: 4px; min-height: 28px; }}
QScrollBar::handle:vertical:hover {{ background: {accent}; }}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: transparent; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 2px; }}
QScrollBar::handle:horizontal {{ background: {softLine}; border-radius: 4px; min-width: 28px; }}
QScrollBar::handle:horizontal:hover {{ background: {accent}; }}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: transparent; }}
QLineEdit {{
    background: {field};
    border: 1.5px solid {fieldLine};
    border-radius: 10px;
    padding: 8px 12px;
    color: {ink};
    selection-background-color: {accent};
    selection-color: {accentInk};
}}
QLineEdit:hover {{ border-color: {accent2}; }}
QLineEdit:focus {{ border: 1.5px solid {accent}; background: {panel}; }}
QLineEdit:disabled {{ background: {panel2}; color: {faint}; border-color: {line}; }}
QProgressBar {{ background: {line}; border: none; border-radius: 3px; }}
QProgressBar::chunk {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 {accent2}, stop:1 {accent});
    border-radius: 3px;
}}
QTextEdit {{
    background: {field}; border: 1.5px solid {fieldLine}; border-radius: 10px; padding: 6px;
    color: {ink}; selection-background-color: {accent}; selection-color: {accentInk};
}}
QTextEdit:focus {{ border: 1.5px solid {accent}; background: {panel}; }}
QTextEdit[readOnly="true"] {{ background: {panel2}; border: 1px solid {line}; }}
QTableWidget {{
    background: {panel}; alternate-background-color: {panel2}; border: 1px solid {line};
    border-radius: 10px; gridline-color: {line}; selection-background-color: {soft}; selection-color: {ink};
}}
QTableWidget {{ outline: 0; }}
QTableWidget::item {{ padding: 4px 8px; border: none; }}
QTableWidget::item:selected {{ background: {soft}; color: {ink}; border: none; }}
QHeaderView::section {{
    background: {panel2}; color: {muted}; border: none; border-bottom: 1px solid {line};
    padding: 8px 8px; font-size: 12px; font-weight: 700;
}}
QHeaderView::section:hover {{ background: {soft}; color: {ink}; }}
QTableCornerButton::section {{ background: {panel2}; border: none; }}
QComboBox, QDateEdit {{
    background: {field}; border: 1.5px solid {fieldLine}; border-radius: 10px; padding: 6px 30px 6px 12px; color: {ink};
}}
QComboBox:hover, QDateEdit:hover {{ border-color: {accent2}; }}
QComboBox:focus, QDateEdit:focus, QComboBox:on {{ border: 1.5px solid {accent}; background: {panel}; }}
QComboBox::drop-down, QDateEdit::drop-down {{
    subcontrol-origin: padding; subcontrol-position: center right; width: 26px; border: none; background: transparent;
}}
QComboBox::down-arrow, QDateEdit::down-arrow {{ image: url("{chevron}"); width: 12px; height: 12px; }}
QComboBox::down-arrow:on {{ top: 1px; }}
QComboBox QAbstractItemView {{
    background: {panel}; border: 1px solid {line}; border-radius: 8px; padding: 4px; outline: 0;
    selection-background-color: {soft}; selection-color: {ink};
}}
QComboBox QAbstractItemView::item {{ min-height: 28px; padding: 0 8px; }}
QTableWidget QLineEdit, QTableWidget QComboBox, QTableWidget QDateEdit {{
    border-radius: 6px; padding: 0 18px 0 6px; background: {panel}; border: 1.5px solid {accent};
}}
QTableWidget QComboBox::drop-down, QTableWidget QDateEdit::drop-down {{ width: 16px; }}
QTableWidget QLineEdit {{ padding: 2px 8px; }}
QCalendarWidget {{ background: {panel}; }}
QCalendarWidget QWidget#qt_calendar_navigationbar {{ background: {panel2}; border-bottom: 1px solid {line}; }}
QCalendarWidget QToolButton {{
    color: {ink}; font-weight: 700; font-size: 13px; background: transparent; border: none; border-radius: 6px;
    padding: 4px 8px; margin: 2px;
}}
QCalendarWidget QToolButton:hover {{ background: {soft}; }}
QCalendarWidget QToolButton::menu-indicator {{ image: none; width: 0; }}
QCalendarWidget QToolButton#qt_calendar_prevmonth {{ qproperty-icon: url("{left}"); }}
QCalendarWidget QToolButton#qt_calendar_nextmonth {{ qproperty-icon: url("{right}"); }}
QCalendarWidget QMenu {{ background: {panel}; color: {ink}; }}
QCalendarWidget QSpinBox {{ background: {panel}; color: {ink}; border: 1px solid {line}; border-radius: 6px; padding: 2px 6px; }}
QCalendarWidget QAbstractItemView {{
    background: {panel}; color: {ink}; outline: 0;
    selection-background-color: {accent}; selection-color: {accentInk};
}}
QCalendarWidget QAbstractItemView:disabled {{ color: {faint}; }}
QCheckBox {{ spacing: 8px; }}
QCheckBox::indicator, QTableWidget::indicator {{
    width: 16px; height: 16px; border: 1.5px solid {softLine}; border-radius: 5px; background: {panel};
}}
QCheckBox::indicator:hover, QTableWidget::indicator:hover {{ border-color: {accent}; }}
QCheckBox::indicator:checked, QTableWidget::indicator:checked {{ background: {accent}; border-color: {accent}; image: url("{check}"); }}
QToolTip {{ background: {ink}; border: none; color: {panel}; padding: 6px 10px; border-radius: 8px; }}
QMessageBox {{ background: {panel}; }}
QMessageBox QLabel {{ background: transparent; color: {ink}; }}
QMessageBox QPushButton {{
    background: {panel2}; color: {ink}; border: 1px solid {line};
    border-radius: 9px; padding: 7px 18px; min-width: 78px;
}}
QMessageBox QPushButton:hover {{ background: {soft}; border-color: {accent}; color: {accent}; }}
QMessageBox QPushButton:default {{ background: {accent}; color: {accentInk}; border: 1px solid {accent}; }}
"""


def app_icon(size=64):
    """程式圖示：icon/logo.png（裁掉外圍留白並修成圓角）；沒有圖檔時改用自繪的圖示。"""
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    src = QPixmap(ICON_PATH)
    if not src.isNull():
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        clip = QPainterPath()
        clip.addRoundedRect(QRectF(0, 0, size, size), size * 0.2, size * 0.2)
        p.setClipPath(clip)
        m = src.width() * ICON_MARGIN
        p.drawPixmap(QRectF(0, 0, size, size), src, QRectF(m, m, src.width() - 2 * m, src.height() - 2 * m))
        p.end()
        return pm
    grad = QLinearGradient(0, 0, size, size)
    grad.setColorAt(0, QColor(T("accent2")))
    grad.setColorAt(1, QColor(T("accent")))
    p.setPen(Qt.NoPen)
    p.setBrush(QBrush(grad))
    p.drawRoundedRect(QRectF(0, 0, size, size), size * 0.26, size * 0.26)
    pen = QPen(QColor("#FFFFFF"))
    pen.setWidthF(size * 0.08)
    pen.setCapStyle(Qt.RoundCap)
    pen.setJoinStyle(Qt.RoundJoin)
    p.setPen(pen)
    for y, x2 in ((0.32, 0.72), (0.48, 0.60)):
        p.drawLine(QPointF(size * 0.28, size * y), QPointF(size * x2, size * y))
    p.drawLine(QPointF(size * 0.30, size * 0.68), QPointF(size * 0.42, size * 0.78))
    p.drawLine(QPointF(size * 0.42, size * 0.78), QPointF(size * 0.72, size * 0.58))
    p.end()
    return pm


# ── 共用元件 ────────────────────────────────────────────────────────────────────

class GradBg(QWidget):
    """柔和光暈背景底 + 裝飾曲線／點陣。"""

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        W, H = self.width(), self.height()
        p.fillRect(self.rect(), QColor(T("bg")))
        g = QRadialGradient(W * 0.16, -H * 0.08, max(W, H) * 0.9)
        acc = QColor(T("accent"))
        acc.setAlpha(24)
        g.setColorAt(0.0, acc)
        acc0 = QColor(T("accent"))
        acc0.setAlpha(0)
        g.setColorAt(0.7, acc0)
        p.fillRect(self.rect(), QBrush(g))
        r, gg, b = _rgb(T("accent"))
        p.setBrush(Qt.NoBrush)
        pen = QPen(QColor(r, gg, b, 20))
        pen.setWidthF(1.6)
        p.setPen(pen)
        for rad in (H * 0.58, H * 0.74, H * 0.92):
            p.drawEllipse(QPointF(0.0, H * 1.02), rad, rad)


class TabBtn(QPushButton):
    """頂欄分頁按鈕（膠囊、可勾選）。"""

    def __init__(self, text):
        super().__init__(text)
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedHeight(36)
        self._restyle()
        self.toggled.connect(lambda _: self._restyle())

    def _restyle(self):
        if self.isChecked():
            self.setStyleSheet(
                f"QPushButton {{ background: {T('soft')}; color: {T('accent')};"
                " border: none; border-radius: 10px; padding: 0 18px;"
                " font-weight: 700; font-size: 13px; }")
        else:
            self.setStyleSheet(
                f"QPushButton {{ background: transparent; color: {T('muted')};"
                " border: none; border-radius: 10px; padding: 0 18px; font-size: 13px; }"
                f"QPushButton:hover {{ background: {T('soft')}; color: {T('ink')}; }}")


def label(text="", css="", wrap=False):
    lbl = QLabel(text)
    lbl.setStyleSheet(f"border: none; background: transparent; {css}")
    lbl.setWordWrap(wrap)
    return lbl


def card(margins=(18, 16, 18, 16), spacing=10):
    frame = QFrame()
    frame.setObjectName("card")
    frame.setStyleSheet(f"QFrame#card {{ {card_css()} }}")
    inner = QVBoxLayout(frame)
    inner.setContentsMargins(*margins)
    inner.setSpacing(spacing)
    return frame, inner


def card_title(text):
    return label(text, f"font-size: 14px; font-weight: 800; color: {T('ink')}; letter-spacing: 0.2px;")


def section_title(text):
    return label(text, f"font-size: 15px; font-weight: 800; color: {T('ink')};"
                       " letter-spacing: 0.2px; margin-top: 6px; margin-bottom: 2px;")


def chip_css(token):
    return (f"background: {_tint(token, 28)}; color: {T(token)}; border-radius: 9px;"
            " padding: 3px 10px; font-size: 12px; font-weight: 700;")


def button(text, css, height=None, tip=""):
    btn = QPushButton(text)
    btn.setCursor(Qt.PointingHandCursor)
    btn.setStyleSheet(css)
    if height:
        btn.setFixedHeight(height)
    if tip:
        btn.setToolTip(tip)
    return btn


def fmt_duration(seconds):
    seconds = max(0, int(round(seconds)))
    if seconds < 60:
        return f"{seconds} 秒"
    return f"{seconds // 60} 分 {seconds % 60:02d} 秒"


class RunOverlay(QWidget):
    """執行中的置頂小視窗：蓋在瀏覽器上面，顯示進度、預估時間，並提供停止按鈕。

    不搶鍵盤焦點（避免打斷瀏覽器的輸入），可以用滑鼠拖到別的位置。
    """

    HEADLINES = {"starting": ("AI智能報帳系統啟動中", "accent"), "filling": ("AI智能報帳系統執行中", "accent"),
                 "done": ("填寫完成，請檢查", "good"), "stopped": ("已停止填寫", "warn"), "error": ("填寫中斷", "bad")}

    def __init__(self, window):
        super().__init__(None, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.WindowDoesNotAcceptFocus)
        self.window = window
        self.drag = None
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setAttribute(Qt.WA_ShowWithoutActivating)
        self.setFixedWidth(600)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        self.frame = QFrame()
        self.frame.setObjectName("overlay")
        outer.addWidget(self.frame)
        lay = QVBoxLayout(self.frame)
        lay.setContentsMargins(20, 16, 20, 16)
        lay.setSpacing(8)
        head = QHBoxLayout()
        head.setSpacing(10)
        logo = QLabel()
        logo.setPixmap(app_icon(64))
        logo.setScaledContents(True)
        logo.setFixedSize(30, 30)
        head.addWidget(logo)
        self.title = label("", "font-size: 17px; font-weight: 800;")
        head.addWidget(self.title, 1)
        self.button = QPushButton()
        self.button.setCursor(Qt.PointingHandCursor)
        self.button.setFixedHeight(38)
        self.button.setFocusPolicy(Qt.NoFocus)
        self.button.clicked.connect(self.clicked)
        head.addWidget(self.button)
        lay.addLayout(head)
        self.warning = label("", f"font-size: 13.5px; font-weight: 700; color: {T('ink')};", wrap=True)
        lay.addWidget(self.warning)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(8)
        lay.addWidget(self.progress)
        self.detail = label("", f"font-size: 13px; color: {T('muted')};", wrap=True)
        lay.addWidget(self.detail)
        self.state = "starting"
        self.set_state("starting")

    def set_state(self, state, note=""):
        self.state = state
        text, token = self.HEADLINES[state]
        self.title.setText(text)
        self.title.setStyleSheet(f"border: none; background: transparent; font-size: 17px; font-weight: 800; color: {T(token)};")
        self.frame.setStyleSheet(f"QFrame#overlay {{ background: {T('panel')}; border: 2px solid {T(token)}; border-radius: 16px; }}")
        running = state in ("starting", "filling")
        self.button.setEnabled(True)
        if running:
            self.button.setText("■  停止填寫")
            self.button.setStyleSheet(
                f"QPushButton {{ background: {T('bad')}; color: white; font-weight: 800; font-size: 14px;"
                " border: none; border-radius: 11px; padding: 0 18px; }"
                f"QPushButton:hover {{ background: {_lighten(T('bad'), 0.08)}; }}"
                f"QPushButton:disabled {{ background: {T('line')}; color: {T('faint')}; }}")
            self.warning.setText("請勿操作電腦：不要點瀏覽器裡的 CRM、不要關閉瀏覽器，等它填完。")
        else:
            self.button.setText("✕  關閉這個視窗")
            self.button.setStyleSheet(_ghost_btn_css(11))
            self.warning.setText({
                "done": "請到瀏覽器檢查內容，沒問題再自己按「結束編輯」。檢查完到主視窗按「關閉瀏覽器」。",
                "stopped": "已經填進去的資料都還在 CRM 裡，瀏覽器留著給你檢查。",
                "error": "瀏覽器留著給你檢查。已經填進去的資料都還在 CRM 裡。"}[state])
            if note:
                self.detail.setText(note)
        self.adjustSize()

    def set_progress(self, done, total, detail):
        self.progress.setRange(0, max(1, total))
        self.progress.setValue(done)
        self.detail.setText(detail)

    def clicked(self):
        if self.state in ("starting", "filling"):
            self.button.setEnabled(False)
            self.button.setText("正在停止…")
            self.window.stop()
        else:
            self.hide()  # 只關掉這個提示視窗；瀏覽器留著，要關請到主視窗按「關閉瀏覽器」
            self.window.activateWindow()
            self.window.raise_()

    def show_at_top(self):
        screen = QApplication.primaryScreen().availableGeometry()
        self.adjustSize()
        self.move(screen.x() + (screen.width() - self.width()) // 2, screen.y() + 6)
        self.show()

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.drag = event.globalPosition().toPoint() - self.frameGeometry().topLeft()

    def mouseMoveEvent(self, event):
        if self.drag is not None and event.buttons() & Qt.LeftButton:
            self.move(event.globalPosition().toPoint() - self.drag)

    def mouseReleaseEvent(self, _):
        self.drag = None


# ── 背景執行緒 ──────────────────────────────────────────────────────────────────

class Worker(QThread):
    log = Signal(str)
    row = Signal(int, str, str)
    problem = Signal(str, str)
    state = Signal(str)
    ask = Signal(str, str)  # 填完後 CRM 跳出的訊息：請主視窗問使用者
    result = Signal(dict)

    def __init__(self, parent, cfg, password, rows=None, doc="", resume_base=None, source_name=""):
        super().__init__(parent)
        self.cfg, self.password, self.rows, self.doc = cfg, password, rows, doc
        self.resume_base, self.source_name = resume_base, source_name
        self.stop_event = threading.Event()
        self.close_event = threading.Event()
        self.answer_event = threading.Event()
        self.answer = True

    def user_dialog(self, kind, message, closing):
        """背景執行緒：請主視窗跳出 CRM 的訊息，等使用者按了再回答。"""
        self.answer_event.clear()
        self.ask.emit(kind, message)
        while not self.answer_event.wait(0.2):
            if closing():
                return False
        return self.answer

    def run(self):
        filler = core.CrmFiller(self.cfg, self.password, log=self.log.emit, on_row=self.row.emit,
                                on_problem=self.problem.emit, on_state=self.state.emit,
                                stop_event=self.stop_event, close_event=self.close_event,
                                on_user_dialog=self.user_dialog)
        try:
            if self.rows is None:
                result = filler.test_login()
                result["test"] = True
            else:
                result = filler.run(self.rows, existing_doc=self.doc, resume_base=self.resume_base,
                                    source_name=self.source_name)
        except Exception as e:  # _session 已處理流程內的錯誤；這裡只防 Playwright 啟動等意外
            result = {"ok": False, "doc": filler.doc_no, "error": f"{type(e).__name__}: {e}", "test": self.rows is None}
            self.problem.emit("發生錯誤", result["error"])
        self.result.emit(result)


# ── 填寫頁 ──────────────────────────────────────────────────────────────────────

def _tint_qcolor(token, alpha):
    r, g, b = _rgb(T(token))
    return QColor(r, g, b, alpha)


def style_calendar(date_edit):
    """月曆彈出視窗：白底、週末淡紅、不要顯示週數。"""
    from PySide6.QtGui import QTextCharFormat
    cal = date_edit.calendarWidget()
    cal.setVerticalHeaderFormat(cal.VerticalHeaderFormat.NoVerticalHeader)
    cal.setGridVisible(False)
    cal.setMinimumSize(320, 260)
    weekend = QTextCharFormat()
    weekend.setForeground(QColor(T("bad")))
    for day in (Qt.Saturday, Qt.Sunday):
        cal.setWeekdayTextFormat(day, weekend)
    head = QTextCharFormat()
    head.setForeground(QColor(T("muted")))
    head.setBackground(QColor(T("panel")))
    cal.setHeaderTextFormat(head)


class RowHover(QObject):
    """記住滑鼠目前在表格的哪一列（table.hover_row），讓 delegate 把整列畫成淡淡的底色。"""

    def __init__(self, table):
        super().__init__(table)
        self.table = table
        table.hover_row = -1
        table.setMouseTracking(True)
        table.viewport().setMouseTracking(True)
        table.viewport().installEventFilter(self)

    def eventFilter(self, obj, event):
        kind = event.type()
        if kind == QEvent.MouseMove:
            row = self.table.rowAt(int(event.position().y()))
            if row != self.table.hover_row:
                self.table.hover_row = row
                self.table.viewport().update()
        elif kind == QEvent.Leave:
            self.table.hover_row = -1
            self.table.viewport().update()
        return False


def paint_hover(painter, option, index):
    """目前滑鼠所在的那一列：淡淡的藍底，最左邊一條藍色細線。"""
    table = option.widget
    if table is None or getattr(table, "hover_row", -1) != index.row():
        return
    painter.save()
    painter.fillRect(option.rect, _tint_qcolor("accent", 26))
    if index.column() == 0:
        painter.fillRect(QRectF(option.rect.left(), option.rect.top(), 3, option.rect.height()), QColor(T("accent")))
    painter.restore()


class HoverDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index):
        paint_hover(painter, option, index)
        super().paint(painter, option, index)


class ResizableHeader(QHeaderView):
    """表格標題列：每欄右邊畫一條看得到的分隔把手，滑鼠移上去變藍，提示可以拖拉調整欄寬。"""

    def __init__(self, parent=None):
        super().__init__(Qt.Horizontal, parent)
        self.setSectionsClickable(True)
        self.setMouseTracking(True)
        self.hover_edge = -1
        self.setToolTip("拖拉欄位之間的分隔線可以調整欄寬；在分隔線上點兩下，會自動調成剛好的寬度")

    def _edge_at(self, x):
        for i in range(self.count()):
            if self.isSectionHidden(i):
                continue
            right = self.sectionViewportPosition(i) + self.sectionSize(i)
            if abs(x - right) <= 5:
                return i
        return -1

    def mouseMoveEvent(self, event):
        edge = self._edge_at(event.position().x())
        if edge != self.hover_edge:
            self.hover_edge = edge
            self.viewport().update()
        super().mouseMoveEvent(event)

    def leaveEvent(self, event):
        self.hover_edge = -1
        self.viewport().update()
        super().leaveEvent(event)

    def paintSection(self, painter, rect, index):
        super().paintSection(painter, rect, index)
        if index == self.count() - 1:
            return
        painter.save()
        on = index == self.hover_edge
        x = rect.right()
        # 分隔線：平常淡淡的兩條小直線（把手），滑鼠移到上面變成藍色粗線
        if on:
            painter.fillRect(QRectF(x - 1.5, rect.top() + 4, 3, rect.height() - 8), QColor(T("accent")))
        else:
            pen = QPen(QColor(T("softLine")), 1.4)
            painter.setPen(pen)
            mid, half = rect.center().y(), rect.height() * 0.28
            painter.drawLine(QPointF(x - 2, mid - half), QPointF(x - 2, mid + half))
            painter.drawLine(QPointF(x + 1, mid - half), QPointF(x + 1, mid + half))
        painter.restore()


class CellDelegate(QStyledItemDelegate):
    """表格編輯器：日期用月曆、代號用下拉選單、數字只能打數字。"""

    def __init__(self, page):
        super().__init__(page.table)
        self.page = page

    def _name(self, index):
        return TABLE_COLUMNS[index.column()]

    def _no_km(self, index):
        """這一列的項目不用填里程數（耗材、停車費…）。"""
        row = index.row()
        rows = self.page.rows
        return (self._name(index) == "里程數" and row < len(rows) and bool(rows[row].get("項目代號"))
                and not core.allows_mileage(rows[row].get("項目代號"), self.page.window.cfg))

    def createEditor(self, parent, option, index):
        name = self._name(index)
        cfg = self.page.window.cfg
        if self._no_km(index) and not (index.data() or "").strip():
            return None  # 不用填里程數的項目：不給編輯
        if name == "日期":
            edit = QDateEdit(parent)
            edit.setCalendarPopup(True)
            edit.setDisplayFormat("yyyy/MM/dd")
            style_calendar(edit)
            return edit
        if name in ("類別代號", "項目代號"):
            box = QComboBox(parent)
            codes = cfg.get("allowed_categories" if name == "類別代號" else "allowed_items", [])
            names = core.CATEGORY_NAMES if name == "類別代號" else core.ITEM_NAMES
            for code in codes:
                box.addItem(f"{code}　{names.get(code, '')}".strip(), code)
            box.view().setMinimumWidth(280)  # 表格欄位窄，展開的清單要夠寬才看得到名稱
            QTimer.singleShot(0, box.showPopup)  # 點兩下就直接展開清單，少點一次
            return box
        edit = QLineEdit(parent)
        if name in ("里程數", "原幣金額"):
            validator = QDoubleValidator(0, 99999999, 2, edit)
            validator.setNotation(QDoubleValidator.StandardNotation)
            edit.setValidator(validator)
        else:
            edit.setMaxLength(100)
        return edit

    def paint(self, painter, option, index):
        paint_hover(painter, option, index)
        super().paint(painter, option, index)
        name = self._name(index)
        if name not in DATA_COLUMNS or self.page.running or (index.data() or "").strip():
            return
        if self._no_km(index):  # 停車費、耗材：里程數不用填
            painter.save()
            painter.setPen(QColor(T("faint")))
            painter.drawText(QRectF(option.rect).adjusted(10, 0, -4, 0), Qt.AlignVCenter | Qt.AlignLeft, "不需填")
            painter.restore()
            return
        # 空白的格子：畫一個虛線框和提示字，讓人知道這裡可以（或必須）填
        required = name in core.REQUIRED_COLUMNS
        rows = self.page.rows
        cfg = self.page.window.cfg
        code = rows[index.row()].get("項目代號") if index.row() < len(rows) else ""
        if (name == "里程數" and core.needs_mileage(code, cfg)) or \
                (name == "備註" and code and code == (cfg.get("consumable_item") or "5901")):
            # 油資的里程數：沒填只是提醒（黃色），仍可上傳
            painter.save()
            painter.setRenderHint(QPainter.Antialiasing)
            rect = QRectF(option.rect).adjusted(4, 4, -4, -4)
            painter.setPen(QPen(QColor(T("warn")), 1.2, Qt.DashLine))
            painter.setBrush(_tint_qcolor("warn", 30))
            painter.drawRoundedRect(rect, 5, 5)
            painter.setPen(QColor(T("warn")))
            painter.drawText(rect.adjusted(6, 0, -4, 0), Qt.AlignVCenter | Qt.AlignLeft, "⚠未填")
            painter.restore()
            return
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        rect = QRectF(option.rect).adjusted(4, 4, -4, -4)
        painter.setPen(QPen(QColor(T("bad") if required else T("fieldLine")), 1.2, Qt.DashLine))
        painter.setBrush(QColor(_tint_qcolor("bad", 22) if required else T("field")))
        painter.drawRoundedRect(rect, 5, 5)
        painter.setPen(QColor(T("bad") if required else T("faint")))
        painter.drawText(rect.adjusted(6, 0, -4, 0), Qt.AlignVCenter | Qt.AlignLeft, "必填" if required else "選填")
        painter.restore()

    def setEditorData(self, editor, index):
        text = index.data() or ""
        if isinstance(editor, QDateEdit):
            date = QDate.fromString(core._date_text(text) or "", "yyyy/MM/dd")
            editor.setDate(date if date.isValid() else QDate.currentDate())
        elif isinstance(editor, QComboBox):
            pos = editor.findData(text)
            if pos < 0 and text:  # 目前的值不在清單裡：放在最上面保留原值，不要默默換掉
                editor.insertItem(0, f"{text}　（不在清單）", text)
                pos = 0
            editor.setCurrentIndex(max(pos, 0))
        else:
            editor.setText(text)

    def setModelData(self, editor, model, index):
        if isinstance(editor, QDateEdit):
            model.setData(index, editor.date().toString("yyyy/MM/dd"))
        elif isinstance(editor, QComboBox):
            model.setData(index, editor.currentData() or "")
        else:
            model.setData(index, editor.text().strip())


class FetchWorker(QThread):
    """背景讀日曆。"""
    done = Signal(object, str)

    def __init__(self, parent, url, start, end):
        super().__init__(parent)
        self.url, self.start_date, self.end_date = url, start, end

    def run(self):
        try:
            self.done.emit(calsync.fetch_events(self.url, self.start_date, self.end_date), "")
        except calsync.CalendarError as e:
            self.done.emit(None, str(e))
        except Exception as e:
            self.done.emit(None, f"{type(e).__name__}: {e}")


class RouteWorker(QThread):
    """背景用 Google 地圖算公里數。"""
    progress = Signal(int, int, str)
    done = Signal(object, str)

    def __init__(self, parent, plans, cfg):
        super().__init__(parent)
        self.plans, self.cfg = plans, cfg
        self.cancelled = False

    def run(self):
        try:
            rows = calsync.compute_rows(self.plans, self.cfg, log=lambda m: None,
                                        progress=self.progress.emit, stop_check=lambda: self.cancelled)
            self.done.emit(rows, "")
        except calsync.CalendarError as e:
            self.done.emit(None, str(e))
        except Exception as e:
            self.done.emit(None, f"{type(e).__name__}: {e}")


WEEKDAYS = "一二三四五六日"


def _qdate_text(d):
    return f"{d.toString('yyyy/MM/dd')}（{WEEKDAYS[d.dayOfWeek() - 1]}）"


class MonthGrid(QWidget):
    """自己畫的月曆：一格一天，選到的期間整段淡藍、頭尾深藍，滑鼠移過去會預覽。"""
    clicked = Signal(QDate)
    hovered = Signal(QDate)
    CELL, HEAD = 46, 74

    def __init__(self, picker):
        super().__init__()
        self.picker = picker
        self.month = QDate.currentDate()
        self.setMouseTracking(True)
        self.setFixedSize(self.CELL * 7, self.HEAD + self.CELL * 6)
        self.setCursor(Qt.PointingHandCursor)

    def set_month(self, first):
        self.month = QDate(first.year(), first.month(), 1)
        self.update()

    def _date_at(self, pos):
        if pos.y() < self.HEAD:
            return None
        col, row = int(pos.x() // self.CELL), int((pos.y() - self.HEAD) // self.CELL)
        if not (0 <= col < 7 and 0 <= row < 6):
            return None
        d = self.month.addDays(row * 7 + col - (self.month.dayOfWeek() - 1))
        return d if d.month() == self.month.month() else None

    def mouseMoveEvent(self, event):
        d = self._date_at(event.position())
        if d:
            self.hovered.emit(d)

    def mouseReleaseEvent(self, event):
        d = self._date_at(event.position())
        if d and event.button() == Qt.LeftButton:
            self.clicked.emit(d)

    def leaveEvent(self, _):
        self.hovered.emit(QDate())

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        font = p.font()
        font.setPixelSize(16)
        font.setBold(True)
        p.setFont(font)
        p.setPen(QColor(T("ink")))
        p.drawText(QRectF(0, 0, self.width(), 34), Qt.AlignCenter, f"{self.month.year()} 年 {self.month.month()} 月")
        font.setPixelSize(12)
        font.setBold(False)
        p.setFont(font)
        for i, w in enumerate(WEEKDAYS):
            p.setPen(QColor(T("bad") if i >= 5 else T("muted")))
            p.drawText(QRectF(i * self.CELL, 40, self.CELL, 28), Qt.AlignCenter, w)
        start, end = self.picker.preview_range()
        today = QDate.currentDate()
        font.setPixelSize(14)
        first_col = self.month.dayOfWeek() - 1
        for n in range(self.month.daysInMonth()):
            d = self.month.addDays(n)
            idx = n + first_col
            x, y = (idx % 7) * self.CELL, self.HEAD + (idx // 7) * self.CELL
            cell = QRectF(x, y + 3, self.CELL, self.CELL - 6)
            inside = start.isValid() and end.isValid() and start <= d <= end
            edge = d == start or d == end
            if inside and start != end:  # 期間中間的淡藍帶子，頭尾接成圓角
                band = QRectF(cell)
                if d == start:
                    band.setLeft(x + self.CELL / 2)
                if d == end:
                    band.setRight(x + self.CELL / 2)
                p.setPen(Qt.NoPen)
                p.setBrush(QColor(T("soft")))
                p.drawRect(band)
            circle = QRectF(x + 4, y + 3, self.CELL - 8, self.CELL - 6)
            if edge:
                p.setPen(Qt.NoPen)
                p.setBrush(QColor(T("accent")))
                p.drawEllipse(circle)
            elif d == self.picker.hover and not inside:
                p.setPen(Qt.NoPen)
                p.setBrush(QColor(T("panel2")))
                p.drawEllipse(circle)
            if d == today and not edge:
                p.setPen(QPen(QColor(T("accent")), 1.5))
                p.setBrush(Qt.NoBrush)
                p.drawEllipse(circle)
            font.setBold(edge or d == today)
            p.setFont(font)
            weekend = d.dayOfWeek() >= 6
            p.setPen(QColor("white" if edge else T("faint") if d > today else T("bad") if weekend else T("ink")))
            p.drawText(cell, Qt.AlignCenter, str(d.day()))
        p.end()


class RangePopup(QFrame):
    """期間選擇視窗：左邊常用期間，右邊兩個月的月曆；點第一下是開始、第二下是結束。"""
    chosen = Signal(QDate, QDate)

    PRESETS = ["本月", "上個月", "本週", "上週", "最近 7 天", "最近 30 天", "今天", "昨天"]

    def __init__(self, parent):
        super().__init__(parent, Qt.Popup)
        self.setObjectName("rangePopup")
        self.setStyleSheet(f"QFrame#rangePopup {{ background: {T('panel')}; border: 1px solid {T('softLine')}; border-radius: 14px; }}")
        self.start, self.end, self.hover, self.picking = QDate(), QDate(), QDate(), False
        lay = QHBoxLayout(self)
        lay.setContentsMargins(14, 14, 18, 14)
        lay.setSpacing(16)

        side = QVBoxLayout()
        side.setSpacing(4)
        side.addWidget(label("常用期間", f"font-size: 12px; color: {T('muted')}; font-weight: 700; padding: 4px 8px;"))
        self.preset_btns = {}
        for name in self.PRESETS:
            btn = QPushButton(name)
            btn.setCursor(Qt.PointingHandCursor)
            btn.setFixedWidth(120)
            btn.clicked.connect(lambda _=False, n=name: self.apply_preset(n, close=True))
            side.addWidget(btn)
            self.preset_btns[name] = btn
        side.addStretch()
        lay.addLayout(side)
        sep = QFrame()
        sep.setFixedWidth(1)
        sep.setStyleSheet(f"background: {T('line')};")
        lay.addWidget(sep)

        right = QVBoxLayout()
        right.setSpacing(6)
        months = QHBoxLayout()
        months.setSpacing(24)
        nav = f"QPushButton {{ background: {T('panel2')}; border: 1px solid {T('line')}; border-radius: 16px; padding: 0;" \
              f" font-size: 22px; font-weight: 700; color: {T('accent')}; }}" \
              f"QPushButton:hover {{ background: {T('soft')}; border-color: {T('accent2')}; }}" \
              f"QPushButton:disabled {{ color: {T('line')}; }}"
        self.prev_btn = button("", nav, tip="上個月")
        self.prev_btn.setIcon(QIcon(_ui_assets()["left"]))
        self.prev_btn.setFixedSize(36, 36)
        self.prev_btn.setIconSize(QSize(18, 18))
        self.prev_btn.clicked.connect(lambda: self.shift(-1))
        self.next_btn = button("", nav, tip="下個月")
        self.next_btn.setIcon(QIcon(_ui_assets()["right"]))
        self.next_btn.setFixedSize(36, 36)
        self.next_btn.setIconSize(QSize(18, 18))
        self.next_btn.clicked.connect(lambda: self.shift(1))
        self.grids = [MonthGrid(self), MonthGrid(self)]
        months.addWidget(self.prev_btn, 0, Qt.AlignTop)
        for g in self.grids:
            g.clicked.connect(self.pick)
            g.hovered.connect(self.set_hover)
            months.addWidget(g)
        months.addWidget(self.next_btn, 0, Qt.AlignTop)
        right.addLayout(months)
        foot = QHBoxLayout()
        self.summary = label("", f"font-size: 13px; color: {T('ink')};")
        foot.addWidget(self.summary, 1)
        cancel = button("取消", _ghost_btn_css(10), 36)
        cancel.clicked.connect(self.close)
        self.ok = button("確定", _primary_btn_css(10, 13), 36)
        self.ok.setMinimumWidth(96)
        self.ok.clicked.connect(self.confirm)
        foot.addWidget(cancel)
        foot.addWidget(self.ok)
        right.addLayout(foot)
        lay.addLayout(right)

    # ---- 狀態 ----
    def open_at(self, anchor, start, end):
        self.start, self.end, self.hover, self.picking = start, end, QDate(), False
        self.show_months(end.addMonths(-1))
        self.refresh()
        self.adjustSize()
        pos = anchor.mapToGlobal(anchor.rect().bottomLeft())
        screen = QApplication.screenAt(pos) or QApplication.primaryScreen()
        area = screen.availableGeometry()
        x = min(pos.x(), area.right() - self.width() - 8)
        self.move(max(area.left() + 8, x), pos.y() + 6)
        self.show()

    def show_months(self, first):
        first = QDate(first.year(), first.month(), 1)
        self.grids[0].set_month(first)
        self.grids[1].set_month(first.addMonths(1))
        self.next_btn.setEnabled(first.addMonths(1) < QDate(QDate.currentDate().year(), QDate.currentDate().month(), 1))

    def shift(self, n):
        self.show_months(self.grids[0].month.addMonths(n))

    def preview_range(self):
        if self.picking and self.hover.isValid():
            return min(self.start, self.hover), max(self.start, self.hover)
        return self.start, self.end

    def set_hover(self, d):
        self.hover = d
        for g in self.grids:
            g.update()

    def pick(self, d):
        if not self.picking:  # 第一下：開始日
            self.start, self.end, self.picking = d, d, True
        else:  # 第二下：結束日（點到比開始早的日子就對調）
            self.start, self.end = min(self.start, d), max(self.start, d)
            self.picking = False
        self.refresh()

    def apply_preset(self, name, close=False):
        today = QDate.currentDate()
        monday = today.addDays(1 - today.dayOfWeek())
        first = QDate(today.year(), today.month(), 1)
        start, end = {
            "本月": (first, today),
            "上個月": (first.addMonths(-1), first.addDays(-1)),
            "本週": (monday, today),
            "上週": (monday.addDays(-7), monday.addDays(-1)),
            "最近 7 天": (today.addDays(-6), today),
            "最近 30 天": (today.addDays(-29), today),
            "今天": (today, today),
            "昨天": (today.addDays(-1), today.addDays(-1)),
        }[name]
        self.start, self.end, self.picking = start, end, False
        if close:
            self.chosen.emit(start, end)
            self.close()
            return
        self.show_months(end.addMonths(-1))
        self.refresh()

    def refresh(self):
        for g in self.grids:
            g.update()
        days = self.start.daysTo(self.end) + 1
        if self.picking:
            self.summary.setText(f"開始：<b>{_qdate_text(self.start)}</b>　→　再點一下結束的日子")
        else:
            self.summary.setText(f"<b>{_qdate_text(self.start)}</b>　～　<b>{_qdate_text(self.end)}</b>　共 {days} 天")
        self.ok.setEnabled(not self.picking)
        for name, btn in self.preset_btns.items():
            on = not self.picking and self._preset_matches(name)
            btn.setStyleSheet(
                f"QPushButton {{ text-align: left; padding: 8px 12px; border: none; border-radius: 9px; font-size: 13.5px;"
                f" background: {T('soft') if on else 'transparent'}; color: {T('accent') if on else T('ink')};"
                f" font-weight: {800 if on else 400}; }}"
                f"QPushButton:hover {{ background: {T('soft')}; }}")

    def _preset_matches(self, name):
        keep = (self.start, self.end, self.picking)
        today = QDate.currentDate()
        monday = today.addDays(1 - today.dayOfWeek())
        first = QDate(today.year(), today.month(), 1)
        table = {"本月": (first, today), "上個月": (first.addMonths(-1), first.addDays(-1)), "本週": (monday, today),
                 "上週": (monday.addDays(-7), monday.addDays(-1)), "最近 7 天": (today.addDays(-6), today),
                 "最近 30 天": (today.addDays(-29), today), "今天": (today, today), "昨天": (today.addDays(-1), today.addDays(-1))}
        self.start, self.end, self.picking = keep
        return table[name] == (self.start, self.end)

    def confirm(self):
        if not self.picking:
            self.chosen.emit(self.start, self.end)
            self.close()


class _DateProxy:
    """讓舊程式的 from_date.date() / setDate() 照樣能用。"""

    def __init__(self, field, which):
        self.field, self.which = field, which

    def date(self):
        return self.field.start if self.which == 0 else self.field.end

    def setDate(self, d):
        start, end = (d, self.field.end) if self.which == 0 else (self.field.start, d)
        self.field.set_range(min(start, end), max(start, end))


class DateRangeField(QPushButton):
    """一顆顯示「開始 ～ 結束（共幾天）」的按鈕，點了打開期間選擇視窗。"""
    changed = Signal()

    def __init__(self):
        super().__init__()
        today = QDate.currentDate()
        self.start, self.end = QDate(today.year(), today.month(), 1), today
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(42)
        self.setMinimumWidth(420)
        self.setStyleSheet(f"QPushButton {{ background: {T('field')}; border: 1.5px solid {T('fieldLine')}; border-radius: 10px;"
                           f" padding: 0 16px; text-align: left; font-size: 14px; color: {T('ink')}; }}"
                           f"QPushButton:hover {{ border-color: {T('accent2')}; background: {T('panel')}; }}")
        self.popup = RangePopup(self)
        self.popup.chosen.connect(self.set_range)
        self.clicked.connect(lambda: self.popup.open_at(self, self.start, self.end))
        self.from_date, self.to_date = _DateProxy(self, 0), _DateProxy(self, 1)
        self._render()

    def set_range(self, start, end):
        self.start, self.end = start, end
        self._render()
        self.changed.emit()

    def _render(self):
        self.setText(f"📅　{_qdate_text(self.start)}　～　{_qdate_text(self.end)}　　共 {self.start.daysTo(self.end) + 1} 天　▾")


class CalendarStep(QWidget):
    """引導第 2 步：從 Google 日曆挑行程 → 算公里 → 產生單身。"""
    COLS = ["", "日期", "時間", "標題", "地點", "案號", "客戶名稱"]

    def __init__(self, page):
        super().__init__()
        self.page = page
        self.window_ = page.window
        self.events = []      # 清單上顯示的行程（和表格列一一對應）
        self.all_events = []  # 讀到的全部行程（不含整天）
        self.excluded = {}    # id(行程) → 排除它的關鍵字
        self.worker = None
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(12)

        frame, inner = card(spacing=8)
        inner.addWidget(card_title("選擇期間"))
        line = QHBoxLayout()
        line.setSpacing(8)
        self.range = DateRangeField()
        self.from_date, self.to_date = self.range.from_date, self.range.to_date
        line.addWidget(self.range)
        for text in ("本月", "上個月", "上週"):  # 最常用的直接一鍵選好
            btn = button(text, _soft_btn_css("9px 14px", 13))
            btn.clicked.connect(lambda _=False, t=text: self.quick(t))
            line.addWidget(btn)
        self.fetch_btn = button("讀取行程", _primary_btn_css(11, 13), 36)
        self.fetch_btn.setMinimumWidth(130)
        self.fetch_btn.clicked.connect(self.fetch)
        line.addWidget(self.fetch_btn)
        line.addStretch()
        inner.addLayout(line)
        self.status = label("選好期間後按「讀取行程」。", f"color: {T('muted')}; font-size: 12.5px;", wrap=True)
        inner.addWidget(self.status)
        root.addWidget(frame)

        frame, inner = card(spacing=8)
        head = QHBoxLayout()
        head.addWidget(card_title("勾選要報的行程"))
        rules = button("!  使用規則說明", f"QPushButton {{ background: transparent; color: {T('warn')}; border: 1.5px solid {T('warn')};"
                       " border-radius: 11px; padding: 3px 10px; font-size: 12.5px; font-weight: 800; }"
                       f"QPushButton:hover {{ background: {_tint('warn', 30)}; }}")
        rules.clicked.connect(lambda: RulesDialog(self).exec())
        head.addWidget(rules)
        head.addStretch()
        for text, mode in (("全選", "all"), ("全不選", "none"), ("只勾有地點的", "located")):
            btn = button(text, _soft_btn_css("4px 10px", 12))
            btn.clicked.connect(lambda _=False, m=mode: self.check(m))
            head.addWidget(btn)
        btn = button("沒勾的加入排除名單…", _soft_btn_css("4px 10px", 12),
                     tip="把目前沒勾的行程標題加進「設定 → 排除的行程」，以後讀取時自動過濾")
        btn.clicked.connect(self.exclude_unchecked)
        head.addWidget(btn)
        inner.addLayout(head)
        line = QHBoxLayout()
        line.addWidget(label("有地點的會用 Google 地圖算公里數（設定「只算當天最遠」時，一天只列最遠那一筆來回，其他地點不另列；停車費、ETC、耗材照列）。"
                             "沒有地點的只會把標題放進備註，金額要自己填。同一天連續去同一個地點只算一筆。", f"color: {T('faint')}; font-size: 11.5px;", wrap=True), 1)
        self.show_filtered = QCheckBox("顯示被過濾的行程")
        self.show_filtered.setStyleSheet(f"color: {T('muted')}; font-size: 12px;")
        self.show_filtered.setToolTip("標題符合「設定 → 排除的行程」的行程平常不列出；勾這裡可以看到它們（預設不勾選）")
        self.show_filtered.toggled.connect(lambda _: self.render_events())
        line.addWidget(self.show_filtered)
        inner.addLayout(line)
        self.table = QTableWidget(0, len(self.COLS))
        self.table.setHorizontalHeader(ResizableHeader(self.table))
        self.table.setHorizontalHeaderLabels(self.COLS)
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setShowGrid(False)
        for i, w in enumerate((34, 132, 56, 290, 300, 120)):
            self.table.setColumnWidth(i, w)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.itemChanged.connect(lambda _: self.page.update_nav())
        self.table.setItemDelegate(HoverDelegate(self.table))
        RowHover(self.table)
        self.table.setCursor(Qt.PointingHandCursor)
        self.table.setToolTip("點這一列任何地方就能勾選／取消")
        self.table.cellClicked.connect(self.toggle_row)
        self.table.setMinimumHeight(200)
        inner.addWidget(self.table, 1)
        self.settings_lbl = label("", f"color: {T('muted')}; font-size: 12px;", wrap=True)
        inner.addWidget(self.settings_lbl)
        self.progress_lbl = label("", f"color: {T('accent')}; font-size: 12.5px; font-weight: 700;", wrap=True)
        inner.addWidget(self.progress_lbl)
        root.addWidget(frame, 1)

    def show_settings(self):
        cfg = self.window_.cfg
        item = cfg.get("default_item", "")
        self.settings_lbl.setText(
            f"起點：{cfg.get('start_name', '')}（{cfg.get('start_address', '')}）　・　公里數：{calsync.DISTANCE_MODES.get(cfg.get('distance_mode'), '')}"
            + (f"　・　里程：只算當天最遠 ×2（來回）" if cfg.get("mileage_mode", "farthest") == "farthest" else
               f"　・　里程：每個地點各自來回（每趟分開算）" if cfg.get("mileage_mode") == "each" else
               f"　・　里程：依序串接，回程{'要算' if cfg.get('round_trip', True) else '不算'}")
            + f"　・　項目代號：{item} {core.ITEM_NAMES.get(item, '')}"
            f"　・　油資：{cfg.get('mileage_rate')} 元/公里　・　說明欄的停車費（{cfg.get('parking_item', '593013')}）、ETC（{cfg.get('etc_item', '593014')}）、耗材（{cfg.get('consumable_item', '5901')}）各自另成一筆"
            "　（要改請到「設定」）")

    def quick(self, name):
        popup = self.range.popup
        popup.apply_preset(name)
        self.range.set_range(popup.start, popup.end)

    def set_month(self, back):
        today = QDate.currentDate()
        first = QDate(today.year(), today.month(), 1).addMonths(-back)
        self.from_date.setDate(first)
        self.to_date.setDate(today if back == 0 else first.addMonths(1).addDays(-1))

    def span(self):
        return f"{self.from_date.date().toString('yyyy/MM/dd')}～{self.to_date.date().toString('yyyy/MM/dd')}"

    def fetch(self):
        if self.worker:
            return
        url = self.window_.ical_url
        if not url:
            QMessageBox.information(self, core.APP_NAME, "還沒有設定 Google 日曆的 iCal 網址，請先到「設定」頁填寫並儲存。")
            return
        start, end = self.from_date.date().toPython(), self.to_date.date().toPython()
        if start > end:
            QMessageBox.information(self, core.APP_NAME, "開始日期不能晚於結束日期。")
            return
        self.fetch_btn.setEnabled(False)
        self.status.setText("讀取中…")
        self.worker = FetchWorker(self, url, start, end)
        self.worker.done.connect(self.fetched)
        self.worker.start()
        self.page.update_nav()

    def fetched(self, events, error):
        self.worker.deleteLater()
        self.worker = None
        self.fetch_btn.setEnabled(True)
        if error:
            self.status.setText("✖ " + error.replace("\n", " "))
            self.status.setStyleSheet(f"border: none; background: transparent; color: {T('bad')}; font-size: 12.5px;")
            self.page.update_nav()
            return
        self.status.setStyleSheet(f"border: none; background: transparent; color: {T('muted')}; font-size: 12.5px;")
        allday = [e for e in events if e["allday"]]
        self.all_events = [e for e in events if not e["allday"]]
        keywords = self.window_.cfg.get("exclude_keywords", [])
        self.excluded = {id(e): kw for e in self.all_events
                         for kw in ["已婉拒的邀請" if e.get("declined") else calsync.excluded_by(e["title"], keywords)] if kw}
        kept = [e for e in self.all_events if id(e) not in self.excluded]
        located = sum(1 for e in kept if e["location"])
        self.status.setText(f"讀到 {len(kept)} 個行程（{located} 個有地點）"
                            + (f"；依設定過濾掉 {len(self.excluded)} 個" if self.excluded else "")
                            + (f"；整天的行程 {len(allday)} 個不列入" if allday else ""))
        self.show_filtered.setText(f"顯示被過濾的行程（{len(self.excluded)} 個）")
        self.events = []
        self.render_events()

    def render_events(self):
        """依「顯示被過濾的行程」重畫清單；被過濾的灰色、預設不勾。"""
        show = self.show_filtered.isChecked()
        keep = {id(e): self.table.item(r, 0).checkState() for r, e in enumerate(self.events) if self.table.item(r, 0)}
        self.events = [e for e in self.all_events if show or id(e) not in self.excluded]
        self.table.blockSignals(True)
        self.table.setRowCount(len(self.events))
        for r, ev in enumerate(self.events):
            case_no, customer = calsync.parse_case(ev["description"])
            hidden_by = self.excluded.get(id(ev), "")
            check = QTableWidgetItem()
            check.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            check.setCheckState(keep.get(id(ev), Qt.Unchecked if hidden_by else Qt.Checked))
            self.table.setItem(r, 0, check)
            values = [ev["start"].strftime("%Y/%m/%d (%a)").replace("Mon", "一").replace("Tue", "二").replace("Wed", "三")
                      .replace("Thu", "四").replace("Fri", "五").replace("Sat", "六").replace("Sun", "日"),
                      ev["start"].strftime("%H:%M"), ev["title"], ev["location"] or "（沒有地點）", case_no, customer]
            if hidden_by:
                values[2] = f"{ev['title']}　（被「{hidden_by}」過濾）"
            for c, value in enumerate(values, start=1):
                item = QTableWidgetItem(value)
                item.setToolTip(ev["description"] if c >= 5 and ev["description"] else value)
                if (c == 4 and not ev["location"]) or hidden_by:
                    item.setForeground(QColor(T("faint")))
                self.table.setItem(r, c, item)
        self.table.blockSignals(False)
        self.page.update_nav()

    def toggle_row(self, row, col):
        """點這一列任何地方都能勾／取消（點勾選框本身由表格自己處理）。"""
        item = self.table.item(row, 0)
        if col == 0 or item is None:
            return
        item.setCheckState(Qt.Unchecked if item.checkState() == Qt.Checked else Qt.Checked)

    def check(self, mode):
        self.table.blockSignals(True)
        for r, ev in enumerate(self.events):
            on = (mode == "all" or (mode == "located" and bool(ev["location"]))) and id(ev) not in self.excluded
            self.table.item(r, 0).setCheckState(Qt.Checked if on else Qt.Unchecked)
        self.table.blockSignals(False)
        self.page.update_nav()

    def selected(self):
        return [ev for r, ev in enumerate(self.events) if self.table.item(r, 0).checkState() == Qt.Checked]

    def exclude_unchecked(self):
        """沒勾、也還沒被過濾的行程：問要不要把標題加進排除名單。"""
        titles = list(dict.fromkeys(
            ev["title"].strip() for r, ev in enumerate(self.events)
            if self.table.item(r, 0).checkState() != Qt.Checked and id(ev) not in self.excluded and ev["title"].strip()))
        if not titles:
            QMessageBox.information(self, core.APP_NAME, "目前沒有「沒勾」的行程。\n先把不需要的行程取消勾選，再按這個按鈕。")
            return
        dlg = ExcludeDialog(self, titles)
        if not dlg.exec():
            return
        added = dlg.keywords()
        if not added:
            return
        cfg = self.window_.cfg
        cfg["exclude_keywords"] = list(dict.fromkeys(cfg.get("exclude_keywords", []) + added))
        core.save_config(cfg)
        self.window_.settings.excludes.setPlainText("\n".join(cfg["exclude_keywords"]))
        for e in self.all_events:  # 馬上套用：符合的行程變成「被過濾」
            kw = calsync.excluded_by(e["title"], added)
            if kw and id(e) not in self.excluded:
                self.excluded[id(e)] = kw
        self.show_filtered.setText(f"顯示被過濾的行程（{len(self.excluded)} 個）")
        self.render_events()
        self.page.add_log(f"已加入排除名單：{'、'.join(added)}")
        QMessageBox.information(self, core.APP_NAME, f"已加入排除名單 {len(added)} 個，以後讀取行程會自動過濾。\n"
                                "要修改或刪除，請到「設定 → 排除的行程」。")

    def generate(self):
        picked = self.selected()
        if not picked or self.worker:
            return
        cfg = dict(self.window_.cfg)
        if any(e["location"] for e in picked) and not cfg.get("start_address"):
            QMessageBox.information(self, core.APP_NAME, "還沒有設定起點地址，請先到「設定」頁填寫。")
            return
        plans = calsync.plan_rows(picked, cfg)
        legs = sum((1 if p["origin"] and p["destination"] else 0) + (1 if p.get("return") else 0) for p in plans)
        self.fetch_btn.setEnabled(False)
        self.progress_lbl.setText(f"正在用 Google 地圖算 {legs} 段路線的公里數…" if legs else "整理中…")
        self.worker = RouteWorker(self, plans, cfg)
        self.worker.progress.connect(lambda d, n, l: self.progress_lbl.setText(f"算公里數 {d} / {n}：{l}"))
        self.worker.done.connect(self.generated)
        self.worker.start()
        self.page.update_nav()

    def generated(self, rows, error):
        self.worker.deleteLater()
        self.worker = None
        self.fetch_btn.setEnabled(True)
        self.page.update_nav()
        if error:
            self.progress_lbl.setText("✖ " + error)
            return
        self.progress_lbl.setText(f"✔ 已產生 {len(rows)} 筆單身。")
        if self.page.take_rows(rows, f"Google 日曆 {self.span()}"):
            located = sum(1 for r in rows if r.get("里程數"))
            self.page.add_log(f"已從 Google 日曆（{self.span()}）產生 {len(rows)} 筆，其中 {located} 筆有算公里數，"
                              f"合計 {core.total_amount(rows):,.0f} 元")
            self.page.go(STEP_TABLE)

    def cancel(self):
        if self.worker:
            self.worker.cancelled = True
            self.worker.wait(30000)


STEP_SOURCE, STEP_CALENDAR, STEP_TABLE, STEP_UPLOAD = range(4)
STEP_TITLES = ["選擇資料來源", "選擇行程", "確認單身", "上傳到 CRM"]
GUIDE_DIR = os.path.join(core.BASE_DIR, "說明圖片")


def _source_icon(kind, size=96):
    """首頁卡片的大圖示：日曆、Excel、表單＋筆（自己畫，不用外部圖檔）。"""
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    s = size / 96
    if kind == "calendar":
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 30))
        p.drawRoundedRect(QRectF(10 * s, 12 * s, 78 * s, 78 * s), 12 * s, 12 * s)
        for color, rect in (("#4285F4", (8, 8, 78, 26)), ("#34A853", (8, 60, 40, 26)), ("#FBBC04", (60, 8, 26, 78)),
                            ("#EA4335", (60, 60, 26, 26))):
            p.setBrush(QColor(color))
            p.drawRoundedRect(QRectF(*(v * s for v in rect)), 12 * s, 12 * s)
        p.setBrush(QColor("#FFFFFF"))
        p.drawRect(QRectF(20 * s, 22 * s, 54 * s, 52 * s))
        p.setBrush(QColor("#4285F4"))
        p.drawRect(QRectF(20 * s, 18 * s, 54 * s, 8 * s))
        font = p.font()
        font.setPixelSize(int(34 * s))
        font.setBold(True)
        p.setFont(font)
        p.setPen(QColor("#1A73E8"))
        p.drawText(QRectF(20 * s, 26 * s, 54 * s, 48 * s), Qt.AlignCenter, "31")
    elif kind == "excel":
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 30))
        p.drawRoundedRect(QRectF(28 * s, 12 * s, 62 * s, 78 * s), 8 * s, 8 * s)
        for i, color in enumerate(("#21A366", "#107C41", "#185C37", "#33C481")):
            p.setBrush(QColor(color))
            p.drawRect(QRectF(46 * s + (i % 2) * 20 * s, 10 * s + (i // 2) * 38 * s, 20 * s, 38 * s))
        p.setBrush(QColor("#107C41"))
        p.drawRoundedRect(QRectF(26 * s, 8 * s, 62 * s, 78 * s), 8 * s, 8 * s)
        p.setBrush(QColor("#21A366"))
        p.drawRect(QRectF(57 * s, 8 * s, 31 * s, 39 * s))
        p.setBrush(QColor("#33C481"))
        p.drawRoundedRect(QRectF(57 * s, 8 * s, 31 * s, 39 * s), 8 * s, 8 * s)
        p.setBrush(QColor("#0B6A37"))
        p.drawRoundedRect(QRectF(8 * s, 26 * s, 44 * s, 44 * s), 6 * s, 6 * s)
        pen = QPen(QColor("#FFFFFF"), 6 * s)
        pen.setCapStyle(Qt.RoundCap)
        p.setPen(pen)
        p.drawLine(QPointF(19 * s, 37 * s), QPointF(41 * s, 59 * s))
        p.drawLine(QPointF(41 * s, 37 * s), QPointF(19 * s, 59 * s))
    else:
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 28))
        p.drawRoundedRect(QRectF(16 * s, 12 * s, 58 * s, 76 * s), 8 * s, 8 * s)
        p.setBrush(QColor("#FFFFFF"))
        p.setPen(QPen(QColor("#D5DBEF"), 1.5 * s))
        p.drawRoundedRect(QRectF(13 * s, 8 * s, 58 * s, 76 * s), 8 * s, 8 * s)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor("#B8C2E0"))
        for y, w in ((22, 30), (34, 40), (46, 34), (58, 26)):
            p.drawRoundedRect(QRectF(22 * s, y * s, w * s, 5 * s), 2.5 * s, 2.5 * s)
        p.save()
        p.translate(70 * s, 52 * s)
        p.rotate(45)
        p.setBrush(QColor("#4361EE"))
        p.drawRoundedRect(QRectF(-6 * s, -32 * s, 12 * s, 46 * s), 3 * s, 3 * s)
        p.setBrush(QColor("#2B3FC4"))
        p.drawRect(QRectF(-6 * s, -32 * s, 12 * s, 7 * s))
        p.setBrush(QColor("#F5C38B"))
        path = QPainterPath()
        path.moveTo(-6 * s, 14 * s)
        path.lineTo(6 * s, 14 * s)
        path.lineTo(0, 26 * s)
        path.closeSubpath()
        p.drawPath(path)
        p.restore()
    p.end()
    return pm


class SourceCard(QFrame):
    """首頁的來源卡片：大圖示＋標題＋說明＋箭頭，整張可以點。"""

    def __init__(self, kind, title, subtitle, tint, slot, help_slot=None):
        super().__init__()
        self.slot = slot
        self.setObjectName("sourceCard")
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(150)
        base, border, hover = tint
        self.setStyleSheet(f"QFrame#sourceCard {{ background: {base}; border: 1px solid {border}; border-radius: 18px; }}"
                           f"QFrame#sourceCard:hover {{ background: {hover}; border: 1.5px solid {T('accent2')}; }}")
        lay = QHBoxLayout(self)
        lay.setContentsMargins(26, 20, 22, 20)
        lay.setSpacing(18)
        icon = QLabel()
        icon.setPixmap(_source_icon(kind, 96))
        icon.setFixedSize(96, 96)
        icon.setStyleSheet("background: transparent; border: none;")
        lay.addWidget(icon)
        text = QVBoxLayout()
        text.setSpacing(6)
        text.addStretch()
        text.addWidget(label(title, f"font-size: 19px; font-weight: 800; color: {T('ink')};", wrap=True))
        if help_slot:
            info = QPushButton("!  使用規則說明")
            info.setCursor(Qt.PointingHandCursor)
            info.setToolTip("Google 日曆的行程要怎麼填，程式才讀得到公里數、案號、停車費、ETC、耗材")
            info.setStyleSheet(f"QPushButton {{ background: {T('panel')}; color: {T('warn')}; border: 1.5px solid {T('warn')};"
                               " border-radius: 11px; padding: 3px 10px; font-size: 12.5px; font-weight: 800; text-align: left; }"
                               f"QPushButton:hover {{ background: {_tint('warn', 30)}; }}")
            info.clicked.connect(help_slot)
            row = QHBoxLayout()
            row.addWidget(info)
            row.addStretch()
            text.addLayout(row)
        text.addWidget(label(subtitle, f"font-size: 13px; color: {T('muted')};", wrap=True))
        text.addStretch()
        lay.addLayout(text, 1)
        lay.addWidget(label("›", f"font-size: 30px; color: {T('muted')};"))

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton and self.rect().contains(event.position().toPoint()):
            self.slot()


class StepBar(QWidget):
    """上方的步驟條：圓圈數字＋名稱，中間用線連起來；走過的線是藍色。"""

    def __init__(self):
        super().__init__()
        lay = QHBoxLayout(self)
        lay.setContentsMargins(20, 2, 20, 2)
        lay.setSpacing(10)
        self.items, self.lines = [], []
        for i, title in enumerate(STEP_TITLES):
            if i:
                line = QFrame()
                line.setFixedHeight(3)
                line.setMinimumWidth(30)
                lay.addWidget(line, 1)
                self.lines.append(line)
            dot = QLabel()
            dot.setFixedSize(34, 34)
            dot.setAlignment(Qt.AlignCenter)
            name = label(title)
            lay.addWidget(dot)
            lay.addWidget(name)
            self.items.append((dot, name, title))

    def set_step(self, current, skipped=()):
        for i, (dot, name, title) in enumerate(self.items):
            done = i < current and i not in skipped
            now = i == current
            dot.setText("✓" if done else str(i + 1))
            color = T("accent") if (now or done) else ("#C3CAE0" if i in skipped else "#9AA3BF")
            dot.setStyleSheet(f"background: {color}; color: white; border-radius: 17px; font-size: 15px; font-weight: 800; border: none;")
            name.setText(f"{title}（不需要）" if i in skipped else title)
            name.setStyleSheet("border: none; background: transparent; font-size: 15px; "
                               + (f"color: {T('accent')}; font-weight: 800;" if now else
                                  f"color: {T('accent')}; font-weight: 700;" if done else
                                  f"color: {T('faint')};" if i in skipped else f"color: {T('muted')}; font-weight: 600;"))
        for i, line in enumerate(self.lines):  # 第 i 條線連接第 i 與 i+1 步
            if i < current:
                css = f"background: {T('accent')};"
            elif i == current:
                css = (f"background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 {T('accent2')}, stop:0.5 {T('accent2')},"
                       f" stop:0.501 {T('line')}, stop:1 {T('line')});")
            else:
                css = f"background: {T('line')};"
            line.setStyleSheet(f"{css} border: none; border-radius: 1px;")


class ExcludeDialog(QDialog):
    """把沒勾的行程標題加進排除名單：每個都可以取消，或把文字改短一點（例如只留「[值班]」）。"""

    def __init__(self, parent, titles):
        super().__init__(parent)
        self.setWindowTitle(f"{core.APP_NAME} - 加入排除名單")
        self.setStyleSheet(f"QDialog {{ background: {T('bg')}; }}")
        self.resize(640, min(560, 220 + 44 * len(titles)))
        root = QVBoxLayout(self)
        root.setContentsMargins(22, 18, 22, 18)
        root.setSpacing(10)
        root.addWidget(label("要把這些行程加入排除名單嗎？", f"font-size: 18px; font-weight: 800; color: {T('ink')};"))
        root.addWidget(label("勾選的會加進「設定 → 排除的行程」，以後讀取時，標題「包含」這段文字的行程都會自動過濾。"
                             "文字可以改短，例如「[值班] 王小明」改成「[值班]」，就能排除所有值班。",
                             f"font-size: 12.5px; color: {T('muted')};", wrap=True))
        box = QWidget()
        lines = QVBoxLayout(box)
        lines.setContentsMargins(0, 0, 0, 0)
        lines.setSpacing(6)
        self.rows = []
        for title in titles:
            line = QHBoxLayout()
            check = QCheckBox()
            check.setChecked(True)
            edit = QLineEdit(title)
            edit.setCursorPosition(0)
            check.toggled.connect(edit.setEnabled)
            line.addWidget(check)
            line.addWidget(edit, 1)
            lines.addLayout(line)
            self.rows.append((check, edit))
        lines.addStretch()
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(box)
        root.addWidget(scroll, 1)
        line = QHBoxLayout()
        line.addStretch()
        cancel = button("不要", _ghost_btn_css(), 40)
        cancel.setMinimumWidth(100)
        cancel.clicked.connect(self.reject)
        line.addWidget(cancel)
        ok = button("加入排除名單", _primary_btn_css(11, 14), 40)
        ok.setMinimumWidth(140)
        ok.clicked.connect(self.accept)
        line.addWidget(ok)
        root.addLayout(line)

    def keywords(self):
        return list(dict.fromkeys(edit.text().strip() for check, edit in self.rows
                                  if check.isChecked() and edit.text().strip()))


class RulesDialog(QDialog):
    """Google 日曆使用規則：行程要怎麼填，程式才讀得到。"""

    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle(f"{core.APP_NAME} - Google 日曆使用規則")
        screen = QApplication.primaryScreen().availableGeometry()
        self.resize(min(1500, screen.width() - 60), min(1000, screen.height() - 60))
        self.setStyleSheet(f"QDialog {{ background: {T('bg')}; }}")
        root = QVBoxLayout(self)
        root.setContentsMargins(22, 18, 22, 18)
        root.setSpacing(10)
        root.addWidget(label("Google 日曆使用規則", f"font-size: 20px; font-weight: 800; color: {T('ink')};"))
        root.addWidget(label("在 Google 日曆建立行程時照下圖填，程式就能自動讀出日期、公里數、油資、案號、客戶名稱、停車費、ETC 過路費和耗材。說明欄寫「ETC 60」會另外產生一筆過路費（項目 593014）。",
                             f"font-size: 13.5px; color: {T('muted')};", wrap=True))
        self.path = os.path.join(GUIDE_DIR, "rules.png")
        self._pixmap = QPixmap(self.path)
        self.image = QLabel()
        self.image.setAlignment(Qt.AlignCenter)
        self.image.setCursor(Qt.PointingHandCursor)
        self.image.setToolTip("點圖片可以用原尺寸打開")
        self.image.mousePressEvent = lambda _e: os.path.exists(self.path) and os.startfile(self.path)
        self.image.setStyleSheet(f"background: {T('panel')}; border: 1px solid {T('line')}; border-radius: 12px;")
        root.addWidget(self.image, 1)
        line = QHBoxLayout()
        line.addWidget(label("點圖片可以用原尺寸打開", f"font-size: 12px; color: {T('faint')};"))
        line.addStretch()
        ok = button("知道了", _primary_btn_css(11, 14), 40)
        ok.setMinimumWidth(120)
        ok.clicked.connect(self.accept)
        line.addWidget(ok)
        root.addLayout(line)

    def _fit(self):
        if self._pixmap.isNull():
            self.image.setText("（找不到說明圖片：說明圖片\\rules.png）")
            return
        ratio = self.devicePixelRatioF()
        size = self.image.size()
        w = min(self._pixmap.width(), int((size.width() - 16) * ratio))
        h = min(self._pixmap.height(), int((size.height() - 16) * ratio))
        pm = self._pixmap.scaled(w, h, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        pm.setDevicePixelRatio(ratio)
        self.image.setPixmap(pm)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit()

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self._fit)


class IcalGuideDialog(QDialog):
    """還沒設定 Google 日曆網址時：一步一步看圖教怎麼拿，最後直接在這裡貼上儲存。"""

    STEPS = [("ical_1.png", "打開 Google 日曆", "在 Google 首頁右上角點「九個點」的應用程式按鈕，再點「日曆」。也可以直接打開 calendar.google.com。"),
             ("ical_2.png", "找到自己的日曆，打開選項", "左下角「我的日曆」，滑鼠移到自己的名字上，點右邊出現的「三個點」按鈕。"),
             ("ical_3.png", "點「設定和共用」", "在跳出的選單點「設定和共用」。"),
             ("ical_4.png", "到「整合日曆」那一段", "點左邊的「整合日曆」，或一直往下捲到「整合日曆」那一段。"),
             ("ical_5.png", "複製「非公開網址（iCal 格式）」", "按右邊的「複製」圖示，再回到這裡貼到下面的欄位。"
                                                         "注意：要用「非公開網址」，不是上面的公開網址；這個網址不要給別人。")]

    def __init__(self, window, parent=None):
        super().__init__(parent or window)
        self.window_ = window
        self.index = 0
        self.saved = False
        self.setWindowTitle(f"{core.APP_NAME} - 連結 Google 日曆")
        screen = QApplication.primaryScreen().availableGeometry()
        self.resize(min(1300, screen.width() - 60), min(1000, screen.height() - 60))
        self.setMinimumSize(900, 680)
        self.setStyleSheet(f"QDialog {{ background: {T('bg')}; }}")
        root = QVBoxLayout(self)
        root.setContentsMargins(22, 18, 22, 18)
        root.setSpacing(12)
        root.addWidget(label("還沒有連結你的 Google 日曆", f"font-size: 20px; font-weight: 800; color: {T('ink')};"))
        root.addWidget(label("需要一個「iCal 非公開網址」，程式才讀得到你的行程。只要做一次，照下面 5 個步驟拿到網址、貼上就好。",
                             f"font-size: 13.5px; color: {T('muted')};", wrap=True))
        frame, inner = card(spacing=10)
        head = QHBoxLayout()
        self.step_lbl = label("", f"font-size: 16px; font-weight: 800; color: {T('accent')};")
        head.addWidget(self.step_lbl, 1)
        self.dots = label("", f"font-size: 18px; color: {T('accent')}; letter-spacing: 4px;")
        head.addWidget(self.dots)
        inner.addLayout(head)
        self.text_lbl = label("", f"font-size: 14px; color: {T('ink')};", wrap=True)
        inner.addWidget(self.text_lbl)
        self.image = QLabel()
        self.image.setAlignment(Qt.AlignCenter)
        self.image.setMinimumHeight(360)
        self.image.setCursor(Qt.PointingHandCursor)
        self.image.setToolTip("點圖片可以用原尺寸打開")
        self.image.mousePressEvent = lambda _e: self.open_full()
        self.image.setStyleSheet(f"background: {T('panel2')}; border: 1px solid {T('line')}; border-radius: 10px;")
        inner.addWidget(self.image, 1)
        nav = QHBoxLayout()
        nav.addWidget(label("點圖片可以用原尺寸打開", f"font-size: 12px; color: {T('faint')};"))
        nav.addStretch()
        self.prev_btn = button("←  上一步", _ghost_btn_css(10), 38)
        self.prev_btn.clicked.connect(lambda: self.show_step(self.index - 1))
        self.next_btn = button("下一步  →", _soft_btn_css("8px 18px", 13), 38)
        self.next_btn.clicked.connect(lambda: self.show_step(self.index + 1))
        nav.addWidget(self.prev_btn)
        nav.addSpacing(8)
        nav.addWidget(self.next_btn)
        inner.addLayout(nav)
        root.addWidget(frame, 1)

        frame, inner = card(spacing=8)
        inner.addWidget(card_title("貼上你的 iCal 非公開網址"))
        line = QHBoxLayout()
        self.url_edit = QLineEdit()
        self.url_edit.setPlaceholderText("https://calendar.google.com/calendar/ical/……/private-……/basic.ics")
        self.url_edit.textChanged.connect(self.check_url)
        line.addWidget(self.url_edit, 1)
        self.save_btn = button("儲存並開始", _primary_btn_css(11, 14), 42)
        self.save_btn.setMinimumWidth(150)
        self.save_btn.clicked.connect(self.save)
        line.addWidget(self.save_btn)
        later = button("稍後再設定", _ghost_btn_css(11), 42)
        later.clicked.connect(self.reject)
        line.addWidget(later)
        inner.addLayout(line)
        self.hint = label("", f"font-size: 12.5px; color: {T('muted')};", wrap=True)
        inner.addWidget(self.hint)
        root.addWidget(frame)
        self.show_step(0)
        self.check_url("")

    def show_step(self, index):
        self.index = max(0, min(index, len(self.STEPS) - 1))
        name, title, text = self.STEPS[self.index]
        self.step_lbl.setText(f"步驟 {self.index + 1} / {len(self.STEPS)}：{title}")
        self.text_lbl.setText(text)
        self.dots.setText("".join("●" if i == self.index else "○" for i in range(len(self.STEPS))))
        self.prev_btn.setEnabled(self.index > 0)
        self.next_btn.setEnabled(self.index < len(self.STEPS) - 1)
        self._pixmap = QPixmap(os.path.join(GUIDE_DIR, name))
        self._fit()

    def _fit(self):
        if getattr(self, "_pixmap", None) is None or self._pixmap.isNull():
            self.image.setText("（找不到說明圖片：說明圖片\\" + self.STEPS[self.index][0] + "）")
            return
        size = self.image.size()
        ratio = self.devicePixelRatioF()
        w = min(self._pixmap.width(), int((size.width() - 12) * ratio))  # 只縮小、不放大，避免糊掉
        h = min(self._pixmap.height(), int((size.height() - 12) * ratio))
        pm = self._pixmap.scaled(w, h, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        pm.setDevicePixelRatio(ratio)  # 高解析度螢幕用實際像素顯示，不要再被縮一次
        self.image.setPixmap(pm)

    def open_full(self):
        path = os.path.join(GUIDE_DIR, self.STEPS[self.index][0])
        if os.path.exists(path):
            os.startfile(path)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit()

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self._fit)

    @staticmethod
    def problem(url):
        url = url.strip()
        if not url:
            return "貼上第 5 步複製的網址。"
        if "/public/" in url:
            return "這是「公開網址」，請改用下面那個「非公開網址（iCal 格式）」，網址裡會有 private。"
        if not url.lower().startswith(("https://", "http://", "webcal://")) or "calendar" not in url.lower():
            return "看起來不是 Google 日曆的網址，請確認是第 5 步複製的「非公開網址（iCal 格式）」。"
        if not url.lower().split("?")[0].endswith(".ics"):
            return "網址結尾應該是 basic.ics，請確認複製的是「iCal 格式」的那一個。"
        return ""

    def check_url(self, text):
        problem = self.problem(text)
        self.save_btn.setEnabled(not problem)
        self.hint.setText(problem or "✔ 網址格式正確。按「儲存並開始」後，網址會加密存在這台電腦。")
        self.hint.setStyleSheet(f"border: none; background: transparent; font-size: 12.5px; "
                                f"color: {T('muted') if not text.strip() else T('bad') if problem else T('good')};")

    def save(self):
        url = self.url_edit.text().strip()
        if self.problem(url):
            return
        w = self.window_
        w.ical_url = url
        w.cfg["ical_url_enc"] = core.encrypt_password(url)
        core.save_config(w.cfg)
        w.settings.ical.setText(url)
        self.saved = True
        self.accept()


class FillPage(GradBg):
    """填寫頁：引導式四個步驟，一次只顯示一個步驟該有的東西，可以回上一步。"""

    def __init__(self, window):
        super().__init__()
        self.window = window
        self.rows = []
        self.source_name = ""
        self.source_kind = ""  # calendar / excel / manual
        self.running = False
        self.step = STEP_SOURCE
        self.log_lines = []
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 14, 24, 16)
        root.setSpacing(12)

        self.steps = StepBar()
        root.addWidget(self.steps)
        # 橫幅：錯誤或需要注意的事
        self.banner = label("", wrap=True)
        self.banner.setVisible(False)
        self.banner.setTextInteractionFlags(Qt.TextSelectableByMouse)
        root.addWidget(self.banner)

        self.stack = QStackedWidget()
        root.addWidget(self.stack, 1)
        self.stack.addWidget(self._build_source())
        self.calendar = CalendarStep(self)
        self.stack.addWidget(self.calendar)
        self.stack.addWidget(self._build_table())
        self.stack.addWidget(self._build_upload())

        # 下方導覽列
        nav = QHBoxLayout()
        nav.setSpacing(10)
        self.back_btn = button("←  上一步", _ghost_btn_css(12), 44)
        self.back_btn.setMinimumWidth(130)
        self.back_btn.clicked.connect(self.back)
        self.nav_info = label("", f"color: {T('muted')}; font-size: 12.5px;")
        self.next_btn = button("下一步  →", _primary_btn_css(12, 15), 44)
        self.next_btn.setMinimumWidth(240)
        self.next_btn.clicked.connect(self.forward)
        nav.addWidget(self.back_btn)
        nav.addWidget(self.nav_info, 1)
        nav.addWidget(self.next_btn)
        root.addLayout(nav)

        self.render()
        self.set_running(False)
        self.go(STEP_SOURCE)

    # ---- 各步驟畫面 ----
    def _build_source(self):
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 0, 0, 0)
        frame, inner = card(margins=(40, 30, 40, 34), spacing=10)
        inner.addStretch()
        inner.addWidget(label("這次要報的費用從哪裡來？", f"font-size: 26px; font-weight: 800; color: {T('ink')};"), 0, Qt.AlignHCenter)
        inner.addWidget(label("選一個開始；之後每一步都可以按「上一步」回來改。", f"color: {T('muted')}; font-size: 14px;"), 0, Qt.AlignHCenter)
        inner.addSpacing(26)
        line = QHBoxLayout()
        line.setSpacing(22)
        for kind, title, sub, tint, slot, help_slot in (
                ("calendar", "從 Google 日曆產生", "讀你的行程，用 Google 地圖計算公里數與油資",
                 ("#EEF3FD", "#D9E3F8", "#E3ECFC"), self.choose_calendar, self.show_rules),
                ("excel", "匯入 Excel", "用範本填好的費用明細", ("#ECF7F1", "#D2EADB", "#E0F2E8"), self.import_excel, None),
                ("manual", "空白表格自己填", "一筆一筆手動輸入", ("#F1EFFC", "#DFDAF5", "#E8E4FA"), self.choose_manual, None)):
            line.addWidget(SourceCard(kind, title, sub, tint, slot, help_slot), 1)
        inner.addLayout(line)
        inner.addSpacing(26)
        extra = QHBoxLayout()
        extra.addStretch()
        self.resume_btn = button("", _soft_btn_css("10px 22px", 14))
        self.resume_btn.clicked.connect(lambda: self.go(STEP_TABLE))
        extra.addWidget(self.resume_btn)
        tpl = button("🗎  產生空白 Excel 範本", f"QPushButton {{ background: {T('panel')}; color: {T('accent')}; border: 1.5px solid {T('line')};"
                     f" border-radius: 12px; padding: 12px 34px; font-size: 15px; font-weight: 700; }}"
                     f"QPushButton:hover {{ background: {T('soft')}; border-color: {T('accent2')}; }}",
                     tip="範本有下拉選單、日期與金額檢查，填好後用「匯入 Excel」讀進來")
        tpl.clicked.connect(self.make_template)
        extra.addWidget(tpl)
        extra.addStretch()
        inner.addLayout(extra)
        inner.addStretch()
        lay.addWidget(frame, 1)
        return page

    def _build_table(self):
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 0, 0, 0)
        frame, inner = card(spacing=8)
        head = QHBoxLayout()
        head.addWidget(card_title("確認／編輯單身"))
        self.source_lbl = label("", f"color: {T('muted')}; font-size: 12.5px; padding-left: 10px;")
        head.addWidget(self.source_lbl)
        head.addStretch()
        self.chips = QHBoxLayout()
        self.chips.setSpacing(6)
        head.addLayout(self.chips)
        inner.addLayout(head)
        tools = QHBoxLayout()
        self.edit_btns = []
        for text, slot in (("＋ 新增一列", self.add_row), ("刪除選取列", self.delete_rows), ("清空", self.clear_rows),
                           ("匯出 Excel", self.export_excel)):
            btn = button(text, _soft_btn_css("5px 12px", 12))
            btn.clicked.connect(slot)
            tools.addWidget(btn)
            self.edit_btns.append(btn)
        tools.addSpacing(10)
        tools.addWidget(label("✎ <b>點兩下格子</b>填寫或修改。紅色虛線框「必填」、灰色「選填」。"
                              "<b>↔ 拖拉標題列的分隔線</b>可以調欄寬（會記住）。"
                              "狀態「要修正」的原因寫在最右邊「說明」（說明只在系統顯示，不會上傳 CRM）。",
                              f"color: {T('muted')}; font-size: 12px;", wrap=True), 1)
        inner.addLayout(tools)

        self.table = QTableWidget(0, len(TABLE_COLUMNS))
        self.table.setHorizontalHeader(ResizableHeader(self.table))
        self.table.setHorizontalHeaderLabels(TABLE_HEADERS)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(30)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setShowGrid(False)
        self.table.setWordWrap(False)
        self.table.setItemDelegate(CellDelegate(self))
        RowHover(self.table)
        header = self.table.horizontalHeader()
        header.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        for i, name in enumerate(TABLE_COLUMNS):
            if name in COLUMN_WIDTHS:
                self.table.setColumnWidth(i, COLUMN_WIDTHS[name])
        header.setMinimumSectionSize(40)
        header.setStretchLastSection(True)
        self.table.itemChanged.connect(self.cell_changed)
        self.table.horizontalHeaderItem(STATUS_COL).setToolTip(STATUS_HELP)
        saved = self.window.cfg.get("column_widths") or {}
        for i, name in enumerate(TABLE_COLUMNS):  # 上次調過的欄寬
            if name in saved and i != len(TABLE_COLUMNS) - 1:
                self.table.setColumnWidth(i, int(saved[name]))
        self.table.horizontalHeader().sectionResized.connect(self._remember_width)
        inner.addWidget(self.table, 1)
        lay.addWidget(frame, 1)
        return page

    def _build_upload(self):
        page = QWidget()
        lay = QHBoxLayout(page)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)

        frame, inner = card(spacing=10)
        inner.addWidget(card_title("上傳到 CRM"))
        self.summary_lbl = label("", f"font-size: 14px; color: {T('ink')};", wrap=True)
        inner.addWidget(self.summary_lbl)
        inner.addWidget(label("接續既有單號（選填）", f"color: {T('muted')}; font-size: 12px; margin-top: 6px;"))
        self.doc_edit = QLineEdit()
        self.doc_edit.setPlaceholderText("留空 = 新增一張申請單")
        self.doc_edit.setToolTip("填單號（例如 2026100021）就不新增，直接在那張單後面加單身")
        inner.addWidget(self.doc_edit)
        inner.addSpacing(6)
        self.start_btn = button("▶  開始填寫", _primary_btn_css(), 52)
        self.start_btn.clicked.connect(self.start)
        inner.addWidget(self.start_btn)
        line = QHBoxLayout()
        line.setSpacing(8)
        self.stop_btn = button("■ 停止填寫", _ghost_btn_css(), 40, "馬上停止填寫；瀏覽器會留著讓你檢查已經填進去的資料")
        self.stop_btn.clicked.connect(self.window.stop)
        self.close_btn = button("關閉瀏覽器", _ghost_btn_css(), 40, "檢查完畢後，關閉程式開的那個瀏覽器")
        self.close_btn.clicked.connect(self.window.close_browser)
        line.addWidget(self.stop_btn, 1)
        line.addWidget(self.close_btn, 1)
        inner.addLayout(line)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(8)
        inner.addWidget(self.progress)
        self.result_lbl = label("", f"color: {T('muted')}; font-size: 12.5px;", wrap=True)
        self.result_lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        inner.addWidget(self.result_lbl)
        inner.addStretch()
        after = QHBoxLayout()
        self.after_btns = []
        for text, slot, tip in (("查看每筆結果", lambda: self.go(STEP_TABLE), "回到表格看每一筆的狀態"),
                                ("匯出 Excel", self.export_excel, "把這次的單身存一份 Excel"),
                                ("開始新的一份", self.new_batch, "清空表格，回到第 1 步")):
            btn = button(text, _soft_btn_css("7px 12px", 12), tip=tip)
            btn.clicked.connect(slot)
            after.addWidget(btn)
            self.after_btns.append(btn)
        inner.addLayout(after)
        frame.setMinimumWidth(380)
        frame.setMaximumWidth(460)
        lay.addWidget(frame)

        frame, inner = card(spacing=8)
        head = QHBoxLayout()
        head.addWidget(card_title("執行紀錄"))
        head.addStretch()
        report_btn = button("結果報告", _soft_btn_css("4px 10px", 12), tip="每次填寫都會存一份對照表：表格第幾列 → CRM 序號、CRM 上實際的內容、是否相符")
        report_btn.clicked.connect(self.open_reports)
        head.addWidget(report_btn)
        open_btn = button("紀錄", _soft_btn_css("4px 10px", 12), tip="開啟執行紀錄與錯誤截圖的資料夾")
        open_btn.clicked.connect(self.open_logs)
        head.addWidget(open_btn)
        inner.addLayout(head)
        self.log_view = QTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setStyleSheet("font-family: Consolas, 'Microsoft JhengHei UI'; font-size: 12px;")
        inner.addWidget(self.log_view, 1)
        lay.addWidget(frame, 1)
        return page

    def _remember_width(self, index, _old, size):
        """使用者拖拉調整欄寬後記下來，下次打開還是一樣。"""
        if index >= len(TABLE_COLUMNS) - 1 or not self.isVisible():
            return
        widths = dict(self.window.cfg.get("column_widths") or {})
        widths[TABLE_COLUMNS[index]] = size
        self.window.cfg["column_widths"] = widths
        if not hasattr(self, "_save_timer"):
            self._save_timer = QTimer(self)
            self._save_timer.setSingleShot(True)
            self._save_timer.timeout.connect(lambda: core.save_config(self.window.cfg))
        self._save_timer.start(800)  # 拖拉停下來才存檔

    # ---- 步驟切換 ----
    def go(self, step):
        if self.running and step != STEP_UPLOAD and step != STEP_TABLE:
            return
        self.step = step
        self.stack.setCurrentIndex(step)
        if step == STEP_CALENDAR:
            self.calendar.show_settings()
        if step == STEP_TABLE:
            self.summarize()
        else:
            self.set_banner()
        if step == STEP_UPLOAD:
            self.summary_lbl.setText(f"來源：{self.source_name or '手動輸入'}<br><b>{len(self.rows)} 筆，合計 "
                                     f"{core.total_amount(self.rows):,.0f} 元</b><br>"
                                     f"<span style='color:{T('muted')}; font-size:12.5px;'>按「開始填寫」後程式會打開瀏覽器自動輸入；"
                                     "填完會停下來讓你檢查，不會自動存檔或送簽。</span>")
            if not self.running and not self.result_lbl.text():
                self.show_result("確認無誤就按「開始填寫」。")
        if step == STEP_SOURCE:
            self.resume_btn.setVisible(bool(self.rows))
            self.resume_btn.setText(f"繼續編輯目前的 {len(self.rows)} 筆 →")
        self.update_nav()

    def update_nav(self):
        step = self.step
        skipped = () if self.source_kind == "calendar" or step == STEP_CALENDAR else (STEP_CALENDAR,)
        self.steps.set_step(step, skipped if step != STEP_SOURCE else ())
        self.back_btn.setVisible(step != STEP_SOURCE)
        self.back_btn.setEnabled(not self.running and not (step == STEP_CALENDAR and self.calendar.worker))
        self.next_btn.setVisible(step in (STEP_CALENDAR, STEP_TABLE))
        self.nav_info.setText("")
        if step == STEP_CALENDAR:
            picked = len(self.calendar.selected()) if self.calendar.events else 0
            busy = bool(self.calendar.worker)
            self.next_btn.setText(f"產生單身（{picked} 個行程）  →" if picked else "產生單身  →")
            self.next_btn.setEnabled(bool(picked) and not busy)
            self.nav_info.setText("" if self.calendar.events else "先選期間並按「讀取行程」。")
        elif step == STEP_TABLE:
            bad = sum(1 for r in self.rows if r["_errors"])
            self.next_btn.setText("下一步：上傳到 CRM  →")
            self.next_btn.setEnabled(bool(self.rows) and not bad and not self.running)
            self.nav_info.setText(f"還有 {bad} 列要修正" if bad else ("" if self.rows else "表格是空的：按「＋ 新增一列」開始填"))
            self.nav_info.setStyleSheet(f"border: none; background: transparent; color: {T('bad' if bad else 'muted')}; font-size: 12.5px;")

    def back(self):
        if self.running:
            return
        if self.step == STEP_CALENDAR:
            self.calendar.cancel()
            self.go(STEP_SOURCE)
        elif self.step == STEP_TABLE:
            self.go(STEP_CALENDAR if self.source_kind == "calendar" else STEP_SOURCE)
        elif self.step == STEP_UPLOAD:
            self.go(STEP_TABLE)

    def forward(self):
        if self.step == STEP_CALENDAR:
            self.calendar.generate()
        elif self.step == STEP_TABLE:
            self.revalidate()
            if self.summarize():
                self.go(STEP_UPLOAD)

    def show_rules(self):
        RulesDialog(self).exec()

    def choose_calendar(self):
        if not self.window.ical_url:  # 還沒連結日曆：先看圖解教學、在那裡貼上網址
            dialog = IcalGuideDialog(self.window, self)
            if dialog.exec() != QDialog.Accepted or not self.window.ical_url:
                return
            self.add_log("已連結 Google 日曆（網址加密存在這台電腦）。")
        self.go(STEP_CALENDAR)

    def choose_manual(self):
        if self.rows and not self.take_rows([], "手動輸入"):
            return
        self.source_kind = "manual"
        self.source_name = self.source_name or "手動輸入"
        self.source_lbl.setText(self.source_name)
        self.go(STEP_TABLE)
        if not self.rows:
            self.add_row()

    def new_batch(self):
        if self.running:
            return
        if self.rows and QMessageBox.question(self, core.APP_NAME, "清空目前的表格，開始新的一份？") != QMessageBox.Yes:
            return
        self.rows, self.source_name, self.source_kind = [], "", ""
        self.doc_edit.clear()
        self.show_result("")
        self.render()
        self.go(STEP_SOURCE)

    # ---- 顯示 ----
    def set_banner(self, text="", token="bad"):
        self.banner.setVisible(bool(text))
        self.banner.setText(text)
        self.banner.setStyleSheet(
            f"background: {_tint(token, 26)}; color: {T('ink')}; border: 1px solid {_tint(token, 110)};"
            " border-radius: 12px; padding: 10px 14px; font-size: 13px;")

    def set_chips(self, chips):
        while self.chips.count():
            item = self.chips.takeAt(0)
            if item.widget():
                item.widget().setParent(None)
        for text, token in chips:
            self.chips.addWidget(label(text, chip_css(token)))

    def show_result(self, text, token="muted"):
        self.result_lbl.setText(text)
        self.result_lbl.setStyleSheet(f"border: none; background: transparent; color: {T(token)}; font-size: 12.5px;")

    def add_log(self, text):
        stamp = f"{datetime.now():%H:%M:%S}  {text}"
        self.log_lines.append(stamp)
        self.log_view.append(text)
        self.log_view.moveCursor(QTextCursor.End)

    def flush_log(self):
        if self.log_lines:
            try:
                core.write_log_file(self.log_lines)
            except OSError:
                pass
            self.log_lines = []

    def open_reports(self):
        os.makedirs(core.REPORT_DIR, exist_ok=True)
        os.startfile(core.REPORT_DIR)

    def open_logs(self):
        os.makedirs(core.LOG_DIR, exist_ok=True)
        os.startfile(core.LOG_DIR)

    def set_row_status(self, index, status, note):
        if index >= self.table.rowCount():
            return
        token = STATUS_TOKEN.get(status, "muted")
        self.table.blockSignals(True)
        item = QTableWidgetItem(status)
        item.setFlags(item.flags() & ~Qt.ItemIsEditable)
        item.setForeground(QColor(T(token)))
        font = item.font()
        font.setBold(True)
        item.setFont(font)
        self.table.setItem(index, STATUS_COL, item)
        note_item = QTableWidgetItem(note)
        note_item.setFlags(note_item.flags() & ~Qt.ItemIsEditable)
        note_item.setToolTip(note)
        if token in ("bad", "warn"):
            note_item.setForeground(QColor(T(token)))
        self.table.setItem(index, NOTE_COL, note_item)
        self.table.blockSignals(False)
        if status == "填寫中":
            self.table.scrollToItem(item)
        if status in ("完成", "需檢查", "失敗"):
            self.progress.setValue(index + 1)

    def set_running(self, running, filling=None):
        """filling：瀏覽器開著時，True＝還在填、False＝已經停下來等檢查。"""
        filling = running if filling is None else filling
        self.running = running
        self.start_btn.setEnabled(not running)
        self.start_btn.setText(("填寫中…" if filling else "等你檢查瀏覽器…") if running else "▶  開始填寫")
        self.stop_btn.setEnabled(running and filling)
        self.close_btn.setEnabled(running)
        self.doc_edit.setEnabled(not running)
        for btn in self.edit_btns[:3] + self.after_btns[1:]:
            btn.setEnabled(not running)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers if running else
                                   QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed |
                                   QAbstractItemView.AnyKeyPressed)
        self.update_nav()

    # ---- 表格 ----
    def _status_of(self, row):
        if row["_errors"]:
            return "要修正", "；".join(row["_errors"])
        notes = [w for w in row["_warnings"]] + ([row["_note"]] if row.get("_note") else [])
        return "可上傳", ("⚠ " if row["_warnings"] else "") + "；".join(notes)

    def render(self):
        """依 self.rows 重畫整個表格。"""
        self.table.blockSignals(True)
        self.table.setRowCount(len(self.rows))
        numeric = {"里程數", "原幣金額"}
        for i, row in enumerate(self.rows):
            num = QTableWidgetItem(str(i + 1))
            num.setFlags(num.flags() & ~Qt.ItemIsEditable)
            num.setForeground(QColor(T("faint")))
            self.table.setItem(i, 0, num)
            for name in DATA_COLUMNS:
                value = row.get(name, "")
                item = QTableWidgetItem(value)
                item.setToolTip(row.get("_route", "") if name == "里程數" and row.get("_route") else value)
                if name in numeric:
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.table.setItem(i, TABLE_COLUMNS.index(name), item)
            self.table.blockSignals(False)
            self.set_row_status(i, *self._status_of(row))
            self.table.blockSignals(True)
        self.table.blockSignals(False)
        self.table.setColumnHidden(TABLE_COLUMNS.index("來源單號"), not any(r.get("來源單號") for r in self.rows))
        self.progress.setRange(0, max(1, len(self.rows)))
        self.progress.setValue(0)
        self.summarize()

    def summarize(self):
        rows = self.rows
        bad = [(i, r) for i, r in enumerate(rows) if r["_errors"]]
        chips = [(f"{len(rows)} 筆", "accent"), (f"合計 {core.total_amount(rows):,.0f} 元", "accent")] if rows else []
        if bad:
            chips.append((f"{len(bad)} 筆要修正", "bad"))
        self.set_chips(chips)
        if self.step == STEP_TABLE:
            if bad:
                detail = "<br>".join(f"・第 {i + 1} 列：{'；'.join(r['_errors'])}" for i, r in bad[:5])
                more = f"<br>…還有 {len(bad) - 5} 列" if len(bad) > 5 else ""
                self.set_banner(f"<b>有 {len(bad)} 列要修正才能上傳</b>（在表格裡點兩下直接改，或刪掉不要的列）<br>{detail}{more}")
            else:
                self.set_banner()
        self.update_nav()
        return bool(rows) and not bad

    def revalidate(self, i=None):
        targets = range(len(self.rows)) if i is None else [i]
        for k in targets:
            self.rows[k] = core.validate_row(self.rows[k], self.window.cfg)
        if i is None:
            self.render()
        else:
            self.set_row_status(i, *self._status_of(self.rows[i]))
            self.summarize()

    def cell_changed(self, item):
        name = TABLE_COLUMNS[item.column()]
        i = item.row()
        if name not in DATA_COLUMNS or i >= len(self.rows) or self.running:
            return
        row = self.rows[i]
        text = item.text().strip()
        if text:
            row[name] = text
        else:
            row.pop(name, None)
        if name == "里程數":
            km = core._number_text(text) if text else None
            if km is not None and (row.get("_auto_amount") or not row.get("原幣金額")):
                rate = float(self.window.cfg.get("mileage_rate") or core.MILEAGE_RATE)
                row["原幣金額"] = core._number_text(core.round_half_up(core.round_half_up(float(km)) * rate))
                row["_auto_amount"] = True
                self.table.blockSignals(True)
                self.table.item(i, TABLE_COLUMNS.index("原幣金額")).setText(row["原幣金額"])
                self.table.blockSignals(False)
        elif name == "原幣金額":
            row["_auto_amount"] = False
        elif name == "項目代號" and row.get("里程數") and not core.allows_mileage(text, self.window.cfg):
            row.pop("里程數", None)  # 停車費、耗材不用里程數：清掉，金額保留給使用者確認
            row["_auto_amount"] = False
            self.table.blockSignals(True)
            self.table.item(i, TABLE_COLUMNS.index("里程數")).setText("")
            self.table.blockSignals(False)
            self.add_log(f"第 {i + 1} 列改成 {text}（不用填里程數），已清掉里程數；金額請自己確認。")
        row.pop("_note", None)
        self.revalidate(i)
        clean = self.rows[i].get(name, "")  # 例如 3b → 3B、2026-10-1 → 2026/10/01
        if clean != text:
            self.table.blockSignals(True)
            item.setText(clean)
            self.table.blockSignals(False)

    def new_row(self):
        cfg = self.window.cfg
        return core.validate_row({"日期": datetime.now().strftime("%Y/%m/%d"), "類別代號": cfg.get("default_category") or "3B",
                                  "項目代號": cfg.get("default_item") or "593010"}, cfg)

    def add_row(self):
        if self.running:
            return
        self.rows.append(self.new_row())
        self.source_name = self.source_name or "手動輸入"
        self.source_kind = self.source_kind or "manual"
        self.source_lbl.setText(self.source_name)
        self.render()
        r = len(self.rows) - 1
        self.table.setCurrentCell(r, TABLE_COLUMNS.index("客戶名稱"))
        self.table.editItem(self.table.item(r, TABLE_COLUMNS.index("客戶名稱")))

    def delete_rows(self):
        picked = sorted({ix.row() for ix in self.table.selectionModel().selectedRows()}, reverse=True)
        if not picked:
            QMessageBox.information(self, core.APP_NAME, "先在表格點選要刪除的列（可以按住 Ctrl 或 Shift 多選）。")
            return
        if len(picked) > 1 and QMessageBox.question(self, core.APP_NAME, f"刪除選取的 {len(picked)} 列？") != QMessageBox.Yes:
            return
        for i in picked:
            del self.rows[i]
        self.render()

    def clear_rows(self):
        if self.rows and QMessageBox.question(self, core.APP_NAME, f"清空表格裡的 {len(self.rows)} 筆？") != QMessageBox.Yes:
            return
        self.rows = []
        self.render()

    def take_rows(self, rows, source):
        """放入新資料：表格已經有資料時，問要取代還是加在後面。"""
        if self.rows:
            box = QMessageBox(self)
            box.setWindowTitle(core.APP_NAME)
            box.setIcon(QMessageBox.Question)
            box.setText(f"表格裡已經有 {len(self.rows)} 筆" + (f"，新讀到 {len(rows)} 筆" if rows else "") + "。要怎麼處理？")
            append = box.addButton("加在後面" if rows else "保留現有的", QMessageBox.AcceptRole)
            replace = box.addButton("取代現有的" if rows else "清空重來", QMessageBox.DestructiveRole)
            box.addButton("取消", QMessageBox.RejectRole)
            box.setDefaultButton(append)
            box.exec()
            if box.clickedButton() is append:
                rows = self.rows + rows
                source = f"{self.source_name} + {source}" if rows and source != self.source_name else self.source_name
            elif box.clickedButton() is not replace:
                return False
        self.rows = [core.validate_row(r, self.window.cfg) for r in rows]
        self.source_name = source
        self.source_kind = "calendar" if source.startswith("Google 日曆") else ("manual" if source == "手動輸入" else "excel")
        self.source_lbl.setText(source)
        self.show_result("")
        self.render()
        return True

    def import_excel(self):
        if self.running:
            return
        path, _ = QFileDialog.getOpenFileName(self, "選擇 Excel", os.path.join(core.BASE_DIR, "表格範本"), "Excel (*.xlsx *.xlsm)")
        if not path:
            return
        try:
            rows, warnings = core.read_excel(path, self.window.cfg)
        except PermissionError:
            QMessageBox.warning(self, core.APP_NAME, "讀不到檔案：Excel 正開著這個檔，請先存檔並關閉 Excel。")
            return
        except core.FillError as e:
            QMessageBox.warning(self, core.APP_NAME, str(e))
            return
        except Exception as e:
            QMessageBox.warning(self, core.APP_NAME, f"讀不到檔案：{type(e).__name__}: {e}")
            return
        for r in rows:
            r.pop("_excel_row", None)
        if self.take_rows(rows, os.path.basename(path)):
            self.add_log(f"已匯入 {os.path.basename(path)}：{len(rows)} 筆，合計 {core.total_amount(rows):,.0f} 元")
            for w in warnings:
                self.add_log("⚠ " + w)
            self.go(STEP_TABLE)

    def export_excel(self):
        if not self.rows:
            QMessageBox.information(self, core.APP_NAME, "表格是空的。")
            return
        default = os.path.join(core.BASE_DIR, f"費用明細_{datetime.now():%Y%m%d_%H%M}.xlsx")
        path, _ = QFileDialog.getSaveFileName(self, "匯出 Excel", default, "Excel (*.xlsx)")
        if not path:
            return
        try:
            core.export_rows(self.rows, path, self.window.cfg)
        except PermissionError:
            QMessageBox.warning(self, core.APP_NAME, "存不進去：這個檔案正被 Excel 開著，請先關閉。")
            return
        except core.FillError as e:
            QMessageBox.warning(self, core.APP_NAME, str(e))
            return
        self.add_log(f"已匯出 Excel：{path}")
        QMessageBox.information(self, core.APP_NAME, f"已匯出 {len(self.rows)} 筆：\n{path}\n\n這個檔案之後也可以用「匯入 Excel」讀回來。")

    def make_template(self):
        path = core.TEMPLATE_PATH
        if os.path.exists(path) and QMessageBox.question(
                self, core.APP_NAME, f"範本已經存在，要重新產生並蓋掉嗎？\n{path}") != QMessageBox.Yes:
            os.startfile(os.path.dirname(path))
            return
        try:
            core.create_template(self.window.cfg, path)
        except PermissionError:
            QMessageBox.warning(self, core.APP_NAME, "範本正被 Excel 開著，請先關閉再試。")
            return
        self.add_log(f"已建立範本：{path}")
        os.startfile(os.path.dirname(path))

    # ---- 開始 ----
    def start(self):
        window = self.window
        if window.worker:
            return
        if not self.rows:
            QMessageBox.information(self, core.APP_NAME, "表格是空的，請回到第 1 步選資料來源。")
            return
        self.revalidate()
        if not self.summarize():
            QMessageBox.warning(self, core.APP_NAME, "表格還有錯誤，請回到「確認單身」修正。")
            self.go(STEP_TABLE)
            return
        problem = window.settings.missing()
        if problem:
            QMessageBox.information(self, core.APP_NAME, problem)
            window.show_page(1)
            return
        for i, row in enumerate(self.rows):
            row["_excel_row"] = i + 1  # 填寫紀錄、結果報告裡的「表格第幾列」
        cfg = window.cfg
        doc = self.doc_edit.text().strip()
        if doc and not doc.isdigit():
            QMessageBox.warning(self, core.APP_NAME, "「接續既有單號」只要填單號的數字部分，例如 2026100021。")
            return
        fingerprint = core.rows_fingerprint(self.rows)
        same = [h for h in core.load_history() if h.get("fingerprint") == fingerprint]
        resume_base = None
        last = same[-1] if same else None
        if last and not doc and not last.get("ok") and last.get("doc_no") and last.get("done", 0) < len(self.rows):
            # 同一份內容上次沒填完：問要不要從中斷的地方接著填
            box = QMessageBox(self)
            box.setWindowTitle(core.APP_NAME)
            box.setIcon(QMessageBox.Question)
            box.setText(f"這份內容在 {last.get('time', '')} 填到一半就中斷了：\n"
                        f"單號 {last.get('doc', '')}，已完成 {last.get('done', 0)} / {len(self.rows)} 筆。\n\n"
                        "要從中斷的地方接著填嗎？\n"
                        "（會先核對 CRM 上已經有的每一筆都和表格相同，不一樣就不會動它。）")
            resume = box.addButton("接著填", QMessageBox.AcceptRole)
            fresh = box.addButton("重新開一張新單", QMessageBox.DestructiveRole)
            box.addButton("取消", QMessageBox.RejectRole)
            box.setDefaultButton(resume)
            box.exec()
            if box.clickedButton() is resume:
                doc, resume_base = last["doc_no"], int(last.get("base", 0))
            elif box.clickedButton() is not fresh:
                return
        before = [h for h in same if h.get("ok")] if resume_base is None else []
        target = (f"接著填單號 {cfg['form_type']}-{doc}（從上次中斷的地方）" if resume_base is not None else
                  f"接續單號 {cfg['form_type']}-{doc}" if doc else f"新增一張 {cfg['form_type']} 申請單")
        text = (f"將在「{cfg.get('company') or '預設公司別'}」{target}，\n"
                f"填入 {len(self.rows)} 筆單身，合計 {core.total_amount(self.rows):,.0f} 元。\n\n"
                "CRM 會在填寫當下就把資料存進去，不是等你按存檔才存。\n"
                "填完後請在瀏覽器檢查，再自行按「結束編輯」。")
        box = QMessageBox(self)
        box.setWindowTitle(core.APP_NAME)
        box.setIcon(QMessageBox.Warning if before else QMessageBox.Question)
        if before:
            last = before[-1]
            text = (f"⚠ 這份內容在 {last.get('time', '')} 已經填過一次（單號 {last.get('doc', '')}）。\n"
                    "再填一次會產生重複的資料。\n\n") + text
        box.setText(text)
        go = box.addButton("仍要再填一次" if before else "開始填寫", QMessageBox.AcceptRole)
        cancel = box.addButton("取消", QMessageBox.RejectRole)
        box.setDefaultButton(cancel if before else go)
        box.exec()
        if box.clickedButton() is not go:
            return
        for i in range(len(self.rows)):
            self.set_row_status(i, "可上傳", "")
        self.progress.setValue(0)
        self.set_banner()
        self.show_result("填寫中，請不要操作電腦。要中止請按「停止填寫」。", "accent")
        self.add_log(f"===== {datetime.now():%Y-%m-%d %H:%M:%S} 開始填寫 =====")
        send = []
        for r in self.rows:  # 不用填里程數的項目（停車費、耗材…）就算表格裡有寫，也不填進 CRM
            r = dict(r)
            if r.get("里程數") and not core.allows_mileage(r.get("項目代號"), cfg):
                r.pop("里程數")
            send.append(r)
        window.start_worker(rows=send, doc=doc, resume_base=resume_base, fingerprint=fingerprint,
                            excel=self.source_name or "手動輸入")


# ── 設定頁 ──────────────────────────────────────────────────────────────────────

class SettingsPage(QWidget):
    def __init__(self, window):
        super().__init__()
        self.window = window
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        body = QWidget()
        scroll.setWidget(body)
        cols = QHBoxLayout(body)
        cols.setContentsMargins(24, 14, 24, 20)
        cols.setSpacing(20)
        left, right = QVBoxLayout(), QVBoxLayout()
        for col in (left, right):
            col.setSpacing(8)
            cols.addLayout(col, 1)

        # CRM 登入
        left.addWidget(section_title("CRM 登入"))
        frame, inner = card(spacing=0)
        grid = self.grid(inner)
        self.url = self.field(grid, "登入頁網址", "CRM 登入畫面的完整網址（結尾通常是 Newlogin.aspx）",
                              "http://…/Newlogin.aspx")
        self.account = self.field(grid, "帳號", "你的 CRM 帳號（員工編號）")
        self.password = self.field(grid, "密碼", "", secret=True)
        self.remember = QCheckBox("記住密碼（用這台電腦的 Windows 帳戶加密，換電腦或換人登入就要重新輸入）")
        self.remember.setStyleSheet(f"color: {T('muted')}; font-size: 12px;")
        grid.addWidget(self.remember, grid.rowCount(), 1, 1, 2)
        self.company = self.field(grid, "公司別", "要和登入畫面「公司別」下拉選單的文字完全相同，例如：圓方科技。"
                                                 "不確定可以先按下面的「測試登入」，會列出可以選的公司別")
        inner.addLayout(grid)
        line = QHBoxLayout()
        line.setContentsMargins(0, 6, 0, 0)
        self.test_btn = button("測試登入", _soft_btn_css("8px 16px"), tip="在背景試著登入並開啟費用申請單作業，不會新增任何資料")
        self.test_btn.clicked.connect(self.test_login)
        self.test_lbl = label("", f"color: {T('muted')}; font-size: 12.5px;", wrap=True)
        self.test_lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        line.addWidget(self.test_btn)
        line.addWidget(self.test_lbl, 1)
        inner.addLayout(line)
        left.addWidget(frame)

        left.addWidget(section_title("申請單"))
        frame, inner = card(spacing=0)
        grid = self.grid(inner)
        self.form_type = self.field(grid, "申請單別", "新增申請單時填入的單別，例如 141（員工費用申請單）")
        left.addWidget(frame)

        left.addWidget(section_title("Google 日曆與里程"))
        frame, inner = card(spacing=0)
        grid = self.grid(inner)
        self.ical = self.field(grid, "iCal 網址", "Google 日曆 → 右上齒輪「設定」→ 左邊點你的日曆 → 「整合日曆」→ 複製「iCal 格式的私人網址」貼上。"
                                                 "這個網址等於你日曆的鑰匙：會加密儲存，不要給別人。", "https://calendar.google.com/calendar/ical/…/basic.ics", secret=True)
        how = button("怎麼取得？", f"QPushButton {{ background: transparent; border: none; color: {T('accent')};"
                     " font-size: 12.5px; font-weight: 700; text-decoration: underline; padding: 0; text-align: left; }",
                     tip="看圖解：怎麼從 Google 日曆複製 iCal 非公開網址")
        how.clicked.connect(self.ical_guide)
        grid.addWidget(how, grid.rowCount() - 1, 0, Qt.AlignTop | Qt.AlignLeft)  # 放在「iCal 網址」標籤下面
        self.start_name = self.field(grid, "起點名稱", "備註「回程」用的名稱，例如：圓方科技")
        self.start_address = self.field(grid, "起點地址", "每天第一個行程從這裡出發算公里數；回程也算回這裡")
        self.distance_mode = self.combo(grid, "公里數", "Google 地圖通常有 2～3 條建議路線，要取哪一個",
                                        [(v, k) for k, v in calsync.DISTANCE_MODES.items()])
        self.mileage_mode = self.combo(grid, "里程計算", "只算當天最遠：每個地點都從起點算單程，取最遠的那一筆 ×2（來回），其他地點不另列（停車費、耗材照列）。"
                                       "依序串接：起點 → 第一個 → 第二個…，每筆各算一段。"
                                       "每個地點各自來回：每個地點都從起點出發再回起點，一天三個地點就是三趟來回", [(v, k) for k, v in calsync.MILEAGE_MODES.items()])
        self.round_trip = QCheckBox("算回程（依序串接才有用）：最後一個地點回到起點的公里數，加在當天最後一個有地點的那一筆（不另外一筆）")
        self.round_trip.setStyleSheet(f"color: {T('muted')}; font-size: 12px;")
        grid.addWidget(self.round_trip, grid.rowCount(), 1, 1, 2)
        self.mileage_mode.currentIndexChanged.connect(
            lambda: self.round_trip.setEnabled(self.mileage_mode.currentData() == "chain"))
        self.default_category = self.combo(grid, "預設類別", "", [])
        self.default_item = self.combo(grid, "預設項目", "日曆產生的單身、表格新增的列，項目代號預設用這個", [])
        self.parking_item = self.combo(grid, "停車費項目", "行程說明欄寫「停車費 60」時，另外產生一筆停車費，項目代號用這個", [])
        self.consumable_item = self.combo(grid, "耗材項目", "行程說明欄寫「耗材 80 壓條」時，另外產生一筆耗材（備註＝壓條），項目代號用這個", [])
        self.rate = self.field(grid, "油資補助", "元/公里。日曆算出的公里數 × 這個數字 = 金額（四捨五入到元）；表格裡改里程數也會用它重算")
        row = grid.rowCount()
        lbl = label("排除的行程", f"color: {T('muted')}; font-size: 12.5px;")
        lbl.setMinimumWidth(84)
        grid.addWidget(lbl, row, 0, Qt.AlignTop)
        self.excludes = QTextEdit()
        self.excludes.setAcceptRichText(False)
        self.excludes.setFixedHeight(120)
        self.excludes.setPlaceholderText("一行一個，例如：\n[值班]\n[小組會議]")
        grid.addWidget(self.excludes, row, 1, 1, 2)
        grid.addWidget(label("一行一個。日曆行程的標題「包含」其中任一段文字，就不列入（不用報）。"
                             "比對時不管括號、空白、全形半形，所以「[值班]」也會排除「[EOC值班]」。"
                             "被排除的行程在讀日曆時還是可以勾「顯示被過濾的行程」看到。",
                             f"color: {T('faint')}; font-size: 11.5px; padding: 0 2px 6px 2px;", wrap=True), row + 1, 1, 1, 2)
        left.addWidget(frame)
        left.addStretch()

        # 防呆規則
        right.addWidget(section_title("防呆規則"))
        frame, inner = card(spacing=6)
        hint = f"color: {T('faint')}; font-size: 11.5px;"
        inner.addWidget(label("類別代號只能是", f"color: {T('muted')}; font-size: 12.5px;"))
        self.categories = QTextEdit()
        self.categories.setAcceptRichText(False)
        self.categories.setFixedHeight(48)
        inner.addWidget(self.categories)
        inner.addWidget(label("項目代號只能是", f"color: {T('muted')}; font-size: 12.5px; margin-top: 6px;"))
        self.items = QTextEdit()
        self.items.setAcceptRichText(False)
        self.items.setFixedHeight(96)
        inner.addWidget(self.items)
        inner.addWidget(label("要填里程數的項目代號（油資）", f"color: {T('muted')}; font-size: 12.5px; margin-top: 6px;"))
        self.no_km = QLineEdit()
        self.no_km.setPlaceholderText("例如：593010, 593011")
        inner.addWidget(self.no_km)
        inner.addWidget(label("里程數可填可不填的項目代號", f"color: {T('muted')}; font-size: 12.5px; margin-top: 6px;"))
        self.opt_km = QLineEdit()
        self.opt_km.setPlaceholderText("例如：593012, 613010, 613011")
        inner.addWidget(self.opt_km)
        inner.addWidget(label("用逗號或換行分開。Excel 裡出現清單以外的代號就不能開始填寫；整格清空＝不檢查。"
                              "「要填里程數」的項目沒填會黃色提醒但仍可上傳；「可填可不填」的項目不擋也不提醒；"
                              "兩個清單以外的項目（停車費、耗材…）不用填里程數，填了會提醒、上傳時略過。"
                              f"類別代號 {'、'.join(core.BLOCKED_CATEGORIES)} 一律禁止，不能加進清單。", hint, wrap=True))
        right.addWidget(frame)

        right.addWidget(section_title("程式也會檢查"))
        frame, inner = card(spacing=4)
        for text in ("日期、類別代號、項目代號、原幣金額必填；日期要是真的日期；金額要是大於 0 的數字",
                     "同一份內容填過一次，再填時會先警告，避免重複",
                     "填的時候 CRM 跳出任何訊息就立刻停下來並通知你",
                     "每格填完會讀回來比對；名稱、本幣金額沒有自動帶出會標「需檢查」",
                     "只填單身，不會按「結束編輯」、不會存檔或送簽"):
            inner.addWidget(label("・" + text, f"color: {T('muted')}; font-size: 12.5px;", wrap=True))
        right.addWidget(frame)
        right.addStretch()
        for frame in body.findChildren(QFrame, "card"):  # 卡片照內容高度，不要被拉長（多出來的空間給最下面）
            frame.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        root.addWidget(scroll, 1)

        bar = QFrame()
        bar.setObjectName("savebar")
        bar.setStyleSheet(f"QFrame#savebar {{ background: {T('panel')}; border-top: 1px solid {T('line')}; }}")
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(24, 12, 24, 12)
        lay.setSpacing(10)
        save = button("儲存設定", _primary_btn_css(12, 14))
        save.setFixedSize(150, 42)
        save.clicked.connect(lambda: self.save())
        cancel = button("放棄修改", _ghost_btn_css(12), 42)
        cancel.clicked.connect(self.fill)
        self.saved_lbl = label("", f"color: {T('good')}; font-size: 12.5px; font-weight: 600;")
        lay.addWidget(save)
        lay.addWidget(cancel)
        lay.addWidget(self.saved_lbl)
        lay.addStretch()
        root.addWidget(bar)
        self.fill()

    def grid(self, inner):
        grid = QGridLayout()
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(4)
        grid.setColumnStretch(1, 1)
        inner.addLayout(grid)
        return grid

    def field(self, grid, text, hint, placeholder="", secret=False):
        row = grid.rowCount()
        lbl = label(text, f"color: {T('muted')}; font-size: 12.5px;")
        lbl.setMinimumWidth(84)
        edit = QLineEdit()
        edit.setPlaceholderText(placeholder)
        grid.addWidget(lbl, row, 0)
        if secret:
            edit.setEchoMode(QLineEdit.Password)
            show = button("顯示", _soft_btn_css("7px 12px", 12))
            show.clicked.connect(lambda _=False, e=edit, b=show: self.toggle_secret(e, b))
            grid.addWidget(edit, row, 1)
            grid.addWidget(show, row, 2)
        else:
            grid.addWidget(edit, row, 1, 1, 2)
        if hint:
            grid.addWidget(label(hint, f"color: {T('faint')}; font-size: 11.5px; padding: 0 2px 6px 2px;", wrap=True),
                           row + 1, 1, 1, 2)
        return edit

    def combo(self, grid, text, hint, options):
        row = grid.rowCount()
        lbl = label(text, f"color: {T('muted')}; font-size: 12.5px;")
        lbl.setMinimumWidth(84)
        box = QComboBox()
        for title, data in options:
            box.addItem(title, data)
        grid.addWidget(lbl, row, 0)
        grid.addWidget(box, row, 1, 1, 2)
        if hint:
            grid.addWidget(label(hint, f"color: {T('faint')}; font-size: 11.5px; padding: 0 2px 6px 2px;", wrap=True),
                           row + 1, 1, 1, 2)
        return box

    def fill_code_boxes(self, categories, items, category, item):
        self.default_category.clear()
        for code in categories:
            self.default_category.addItem(f"{code}　{core.CATEGORY_NAMES.get(code, '')}".strip(), code)
        self.default_item.clear()
        for code in items:
            self.default_item.addItem(f"{code}　{core.ITEM_NAMES.get(code, '')}".strip(), code)
        for box in (self.parking_item, self.consumable_item):
            box.clear()
            for code in items:
                box.addItem(f"{code}　{core.ITEM_NAMES.get(code, '')}".strip(), code)
        for box, value in ((self.default_category, category), (self.default_item, item),
                           (self.parking_item, self.window.cfg.get("parking_item", "593013")),
                           (self.consumable_item, self.window.cfg.get("consumable_item", "5901"))):
            pos = box.findData(value)
            box.setCurrentIndex(pos if pos >= 0 else 0)

    def ical_guide(self):
        IcalGuideDialog(self.window, self).exec()

    def toggle_secret(self, edit, btn):
        hidden = edit.echoMode() == QLineEdit.Password
        edit.setEchoMode(QLineEdit.Normal if hidden else QLineEdit.Password)
        btn.setText("隱藏" if hidden else "顯示")

    @staticmethod
    def split_codes(text):
        return [c.strip() for c in text.replace("，", ",").replace("、", ",").replace("\n", ",").split(",") if c.strip()]

    def fill(self):
        cfg = self.window.cfg
        self.url.setText(cfg.get("url", ""))
        self.account.setText(cfg.get("account", ""))
        self.password.setText(self.window.password)
        self.remember.setChecked(bool(cfg.get("remember_password", True)))
        self.company.setText(cfg.get("company", ""))
        self.form_type.setText(cfg.get("form_type", ""))
        self.categories.setPlainText(", ".join(cfg.get("allowed_categories", [])))
        self.items.setPlainText(", ".join(cfg.get("allowed_items", [])))
        self.no_km.setText(", ".join(core.mileage_items(cfg)))
        self.opt_km.setText(", ".join(core.mileage_optional_items(cfg)))
        self.ical.setText(self.window.ical_url)
        self.start_name.setText(cfg.get("start_name", ""))
        self.start_address.setText(cfg.get("start_address", ""))
        pos = self.distance_mode.findData(cfg.get("distance_mode", "average"))
        self.distance_mode.setCurrentIndex(max(0, pos))
        self.round_trip.setChecked(bool(cfg.get("round_trip", True)))
        self.mileage_mode.setCurrentIndex(max(0, self.mileage_mode.findData(cfg.get("mileage_mode", "farthest"))))
        self.round_trip.setEnabled(self.mileage_mode.currentData() == "chain")
        self.fill_code_boxes(cfg.get("allowed_categories", []), cfg.get("allowed_items", []),
                             cfg.get("default_category"), cfg.get("default_item"))
        self.rate.setText(str(cfg.get("mileage_rate", core.MILEAGE_RATE)))
        self.excludes.setPlainText("\n".join(cfg.get("exclude_keywords", [])))
        for edit in (self.url, self.account, self.company, self.start_address):
            edit.setCursorPosition(0)
        self.saved_lbl.setText("")

    def save(self, quiet=False):
        if self.window.worker:
            QMessageBox.warning(self, core.APP_NAME, "正在執行中，請等結束後再儲存設定。")
            return False
        url = self.url.text().strip()
        if url and not url.lower().startswith(("http://", "https://")):
            QMessageBox.critical(self, core.APP_NAME, "登入頁網址要以 http:// 或 https:// 開頭。")
            return False
        if not self.form_type.text().strip():
            QMessageBox.critical(self, core.APP_NAME, "申請單別不能空白。")
            return False
        categories = [c.upper() for c in self.split_codes(self.categories.toPlainText())]
        blocked = [c for c in categories if c in core.BLOCKED_CATEGORIES]
        if blocked:
            QMessageBox.critical(self, core.APP_NAME, f"類別代號 {'、'.join(blocked)} 禁止使用，不能加進允許清單。")
            return False
        try:
            rate = float(self.rate.text().strip())
            if rate <= 0:
                raise ValueError
        except ValueError:
            QMessageBox.critical(self, core.APP_NAME, "油資補助要是大於 0 的數字，例如 6.19。")
            return False
        ical = self.ical.text().strip()
        if ical and not ical.lower().startswith(("https://", "http://", "webcal://")):
            QMessageBox.critical(self, core.APP_NAME, "iCal 網址要以 https:// 開頭（從 Google 日曆設定複製）。")
            return False
        items = self.split_codes(self.items.toPlainText())
        cfg = self.window.cfg
        self.window.ical_url = ical
        cfg.update(ical_url_enc=core.encrypt_password(ical) if ical else "",
                   start_name=self.start_name.text().strip(), start_address=self.start_address.text().strip(),
                   distance_mode=self.distance_mode.currentData() or "average", round_trip=self.round_trip.isChecked(),
                   mileage_mode=self.mileage_mode.currentData() or "farthest",
                   default_category=self.default_category.currentData() or (categories[0] if categories else "3B"),
                   default_item=self.default_item.currentData() or (items[0] if items else ""), mileage_rate=rate,
                   parking_item=self.parking_item.currentData() or "593013",
                   consumable_item=self.consumable_item.currentData() or "5901",
                   exclude_keywords=list(dict.fromkeys(
                       ln.strip() for ln in self.excludes.toPlainText().splitlines() if ln.strip())))
        self.fill_code_boxes(categories, items, cfg["default_category"], cfg["default_item"])
        self.window.password = self.password.text()
        cfg.update(url=url, account=self.account.text().strip(), company=self.company.text().strip(),
                   form_type=self.form_type.text().strip(), remember_password=self.remember.isChecked(),
                   password_enc=core.encrypt_password(self.window.password) if self.remember.isChecked() else "",
                   allowed_categories=categories,
                   allowed_items=self.split_codes(self.items.toPlainText()),
                   mileage_items=self.split_codes(self.no_km.text()),
                   mileage_optional_items=self.split_codes(self.opt_km.text()))
        core.save_config(cfg)
        if not quiet:
            self.saved_lbl.setText(f"已儲存（{datetime.now():%H:%M:%S}）")
            if self.window.fill.rows and not self.window.fill.running:
                self.window.fill.revalidate()  # 規則可能變了，重新檢查
        return True

    def missing(self):
        cfg = self.window.cfg
        lacks = [name for name, value in (("登入頁網址", cfg.get("url")), ("帳號", cfg.get("account")),
                                         ("密碼", self.window.password)) if not value]
        return f"還沒有填{'、'.join(lacks)}，請先到「設定」填好並儲存。" if lacks else ""

    def test_login(self):
        if self.window.worker or not self.save(quiet=True):
            return
        problem = self.missing()
        if problem:
            QMessageBox.information(self, core.APP_NAME, problem)
            return
        self.test_lbl.setText("測試中，約 20 秒…")
        self.test_lbl.setStyleSheet(f"border: none; background: transparent; color: {T('muted')}; font-size: 12.5px;")
        self.window.start_worker(rows=None)

    def test_done(self, result):
        ok = result.get("ok")
        text = "✔ 登入成功，可以開啟費用申請單作業。" if ok else "✖ " + result.get("error", "").replace("\n", " ")
        if result.get("companies"):
            text += "　可選的公司別：" + "、".join(result["companies"])
        self.test_lbl.setText(text)
        self.test_lbl.setStyleSheet(
            f"border: none; background: transparent; color: {T('good' if ok else 'bad')}; font-size: 12.5px;")


# ── 主視窗 ──────────────────────────────────────────────────────────────────────

class AboutPage(QWidget):
    """關於：版本、檢查更新、版本紀錄"""

    def __init__(self, window):
        super().__init__()
        self.window = window
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 14, 24, 20)
        root.setSpacing(12)
        top, inner = card((22, 18, 22, 18), 6)
        row = QHBoxLayout()
        row.setSpacing(18)
        logo = QLabel()
        logo.setPixmap(app_icon(160))
        logo.setScaledContents(True)
        logo.setFixedSize(80, 80)
        row.addWidget(logo, 0, Qt.AlignTop)
        info = QVBoxLayout()
        info.setSpacing(4)
        info.addWidget(label(core.APP_NAME, f"font-size: 18px; font-weight: 800; color: {T('ink')};"))
        info.addWidget(label(f"版本 v{core.APP_VERSION}　（{changelog.CHANGES[0][1]}）", f"color: {T('ink')}; font-size: 13px;"))
        info.addWidget(label("Google 日曆 → 自動算公里數與油資 → 自動填入 WebCRM 費用申請單。", f"color: {T('muted')}; font-size: 12.5px;", True))
        self.status = label(f"更新來源：{updater.DEFAULT_SOURCE}", f"color: {T('muted')}; font-size: 12px;", True)
        info.addWidget(self.status)
        row.addLayout(info, 1)
        self.check_btn = button("檢查更新", _soft_btn_css(), 36)
        self.check_btn.clicked.connect(lambda: self.window.check_update(quiet=False))
        row.addWidget(self.check_btn, 0, Qt.AlignTop)
        inner.addLayout(row)
        root.addWidget(top)
        root.addWidget(section_title("版本紀錄"))
        log, log_inner = card((6, 6, 6, 6), 0)
        view = QTextBrowser()
        view.setOpenExternalLinks(True)
        view.setStyleSheet(f"QTextBrowser {{ border: none; background: transparent; color: {T('ink')}; font-size: 13px; }}")
        view.document().setDocumentMargin(14)
        view.setHtml(changelog.html(T("accent"), T("muted"), T("accentInk")))
        log_inner.addWidget(view)
        root.addWidget(log, 1)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.worker = None
        self.run_info = {}
        self.overlay = RunOverlay(self)
        self.timer = QTimer(self)
        self.timer.setInterval(1000)
        self.timer.timeout.connect(self.tick)
        self.cfg = core.load_config()
        self.password = core.decrypt_password(self.cfg.get("password_enc", ""))
        self.ical_url = core.decrypt_password(self.cfg.get("ical_url_enc", ""))
        self.setWindowTitle(f"{core.APP_NAME} v{core.APP_VERSION}")
        self.setWindowIcon(QIcon(app_icon(256)))
        self.resize(1440, 860)
        self.setMinimumSize(1060, 700)
        self.build()

    def build(self):
        QApplication.instance().setStyleSheet(_QSS_TEMPLATE.format(**_TOKENS, **_ui_assets()))
        central = QWidget()
        central.setObjectName("central")
        central.setStyleSheet(f"QWidget#central {{ background: {T('bg')}; }}")
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        bar = QFrame()
        bar.setObjectName("topbar")
        bar.setFixedHeight(68)
        bar.setStyleSheet(f"QFrame#topbar {{ background: {T('panel')}; border-bottom: 1px solid {T('line')}; }}")
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(22, 0, 18, 0)
        lay.setSpacing(10)
        logo = QLabel()
        logo.setPixmap(app_icon(72))
        logo.setScaledContents(True)
        logo.setFixedSize(36, 36)
        lay.addWidget(logo)
        lay.addWidget(label(core.APP_NAME, f"font-size: 16px; font-weight: 800; color: {T('ink')};"
                                           " letter-spacing: 0.3px; padding-left: 4px;"))
        lay.addWidget(label(f"v{core.APP_VERSION}", f"background: {T('soft')}; color: {T('accent')};"
                                                    " border-radius: 8px; padding: 3px 9px;"
                                                    " font-size: 12px; font-weight: 700;"), 0, Qt.AlignVCenter)
        lay.addSpacing(18)
        self.tabs = [TabBtn("填寫"), TabBtn("設定"), TabBtn("關於")]
        for i, tab in enumerate(self.tabs):
            tab.clicked.connect(lambda _=False, i=i: self.show_page(i))
            lay.addWidget(tab)
        lay.addStretch()
        self.upd_lbl = label("", f"color: {T('accent')}; font-size: 12.5px; font-weight: 700; padding-right: 4px;")
        self.upd_btn = button("更新", _soft_btn_css(), 32, "下載新版並重新啟動，設定與紀錄都會保留")
        self.upd_btn.clicked.connect(self.do_update)
        self.upd_lbl.hide()
        self.upd_btn.hide()
        lay.addWidget(self.upd_lbl)
        lay.addWidget(self.upd_btn)
        lay.addSpacing(8)
        self.state_lbl = label("", f"color: {T('muted')}; font-size: 12.5px; padding-right: 6px;")
        lay.addWidget(self.state_lbl)
        root.addWidget(bar)

        self.fill = FillPage(self)
        self.settings = SettingsPage(self)
        self.about = AboutPage(self)
        self.stack = QStackedWidget()
        self.stack.addWidget(self.fill)
        self.stack.addWidget(self.settings)
        self.stack.addWidget(self.about)
        root.addWidget(self.stack, 1)
        self.setCentralWidget(central)
        self.set_state("待命", "good")
        first_time = bool(self.settings.missing())
        self.show_page(1 if first_time else 0)
        if first_time:
            self.settings.saved_lbl.setText("第一次使用：請先填 CRM 網址、帳號、密碼，再按「儲存設定」。")
        QTimer.singleShot(4000, lambda: self.check_update(quiet=True))

    # ---- 程式更新（GitHub Releases） ----
    def check_update(self, quiet=True):
        if not quiet:
            self.about.status.setText("檢查中…")

        def work():
            return updater.check(updater.DEFAULT_SOURCE, core.APP_VERSION)

        def done(res):
            newer, info = res
            if newer:
                self._upd_info = info
                self.upd_lbl.setText(f"有新版 v{info['version']}")
                self.upd_lbl.setToolTip(info.get("notes", ""))
                self.upd_lbl.show()
                self.upd_btn.show()
                self.about.status.setText(f"有新版 v{info['version']}（{info.get('date', '')}）：按右上角「更新」即可。")
            elif isinstance(info, dict):
                self.about.status.setText(f"目前已是最新版本（GitHub 最新為 v{info.get('version')}）。")
            else:
                self.about.status.setText(info)
            if not quiet and not newer:
                QMessageBox.information(self, "檢查更新", self.about.status.text())
        self._bg(work, done)

    def _bg(self, work, done):
        """背景執行 work()，完成後在畫面執行緒呼叫 done(結果)"""
        import threading

        class _Relay(QObject):
            fired = Signal(object)
        relay = _Relay()
        relay.fired.connect(done)
        self._relays = getattr(self, "_relays", [])
        self._relays.append(relay)

        def run():
            try:
                res = work()
            except Exception as e:
                res = (False, str(e))
            relay.fired.emit(res)
        threading.Thread(target=run, daemon=True).start()

    def do_update(self):
        info = getattr(self, "_upd_info", None)
        if not info:
            return
        if not updater.can_self_update():
            QMessageBox.information(self, "開發版", "開發版（python 執行）不支援自動更新。")
            return
        if self.worker:
            QMessageBox.information(self, "請稍候", "目前正在填寫，完成後再更新。")
            return
        if QMessageBox.question(self, "更新", f"更新到 v{info['version']}？\n程式會關閉、換上新版後自動重新開啟，設定與紀錄都會保留。") \
                != QMessageBox.Yes:
            return
        self.upd_btn.setEnabled(False)
        self.upd_btn.setText("下載中…")

        def work():
            try:
                return True, updater.prepare(updater.DEFAULT_SOURCE, info)
            except Exception as e:
                return False, str(e)

        def done(res):
            ok, data = res
            if not ok:
                self.upd_btn.setEnabled(True)
                self.upd_btn.setText("更新")
                QMessageBox.warning(self, "更新失敗", f"下載新版失敗：{data}")
                return
            new_dir, work_dir = data
            new_exe = next(n for n in os.listdir(new_dir) if n.lower().endswith(".exe"))
            updater.launch_swap(new_dir, work_dir, core.BASE_DIR, new_exe, os.getpid(),
                                old_exe=os.path.basename(sys.executable))
            QTimer.singleShot(300, QApplication.instance().quit)
        self._bg(work, done)

    def show_page(self, index):
        self.stack.setCurrentIndex(index)
        for i, tab in enumerate(self.tabs):
            tab.setChecked(i == index)

    def set_state(self, text, token):
        self.state_lbl.setText(f'<span style="color:{T(token)};">●</span>&nbsp; {text}')

    # ---- 執行 ----
    def start_worker(self, rows, doc="", resume_base=None, **info):
        if self.worker:
            return
        self.run_info = dict(info, rows=len(rows) if rows else 0)
        self.worker = Worker(self, dict(self.cfg), self.password, rows, doc, resume_base, info.get("excel", ""))
        self.worker.log.connect(self.on_log)
        self.worker.row.connect(self.on_row)
        self.worker.problem.connect(self.on_problem)
        self.worker.state.connect(self.on_state)
        self.worker.ask.connect(self.on_crm_dialog)
        self.worker.result.connect(self.on_result)
        self.worker.finished.connect(self.worker_done)
        self.settings.test_btn.setEnabled(False)
        if rows is None:
            self.set_state("測試登入中…", "warn")
            self.fill.start_btn.setEnabled(False)
        else:
            self.set_state("填寫中…", "warn")
            self.fill.set_running(True)
            self.run_info.update(started=time.time(), fill_started=None, marks=[], done=0, phase="starting")
            self.overlay.set_state("starting")
            self.tick()
            self.overlay.show_at_top()
            self.timer.start()
        self.worker.start()

    def on_crm_dialog(self, kind, message):
        """填完後使用者自己操作 CRM 時，CRM 跳出的訊息（例如結束編輯的確認）：照原樣問使用者。"""
        worker = self.worker
        if not worker:
            return
        box = QMessageBox(QMessageBox.Question if kind != "alert" else QMessageBox.Information,
                          "CRM 網頁的訊息", f"CRM 網頁跳出訊息：\n\n{message}", parent=self)
        box.setWindowFlag(Qt.WindowStaysOnTopHint, True)  # 瀏覽器是最大化的，要蓋在它上面
        if kind == "alert":
            box.addButton("確定", QMessageBox.AcceptRole)
        else:
            ok = box.addButton("確定", QMessageBox.AcceptRole)
            box.addButton("取消", QMessageBox.RejectRole)
        box.exec()
        worker.answer = kind == "alert" or box.clickedButton() is ok
        worker.answer_event.set()

    def stop(self):
        """停止填寫；瀏覽器留著。"""
        if self.worker:
            self.worker.stop_event.set()
            self.set_state("正在停止…", "warn")
            self.fill.stop_btn.setEnabled(False)

    def close_browser(self):
        """關閉程式開的瀏覽器並結束這次執行。"""
        if self.worker:
            self.worker.stop_event.set()
            self.worker.close_event.set()
            self.set_state("正在關閉瀏覽器…", "warn")

    def on_row(self, index, status, note):
        self.fill.set_row_status(index, status, note)
        info = self.run_info
        if status == "填寫中":
            info["current"] = index
        elif note == "先前已填":  # 接續時，上次已經填好的部分：不算進這次的速度
            info["done"] = index + 1
        elif status in ("完成", "需檢查") and info.get("phase") == "filling":
            info["marks"].append(time.time())
            info["done"] = index + 1
        self.tick()

    def per_row(self):
        """每筆大約幾秒：這次已經填的平均；還沒有就用上次記下來的。"""
        info = self.run_info
        marks = [info["fill_started"]] + info["marks"] if info.get("fill_started") else []
        if len(marks) >= 3:
            recent = marks[-11:]
            return (recent[-1] - recent[0]) / (len(recent) - 1)
        return float(self.cfg.get("seconds_per_row") or 8)

    def tick(self):
        info = self.run_info
        phase, total = info.get("phase"), info.get("rows", 0)
        if phase not in ("starting", "filling"):
            return
        now = time.time()
        elapsed = now - info["started"]
        per = self.per_row()
        if phase == "starting":
            remaining = max(5, 20 - elapsed) + total * per
            self.overlay.set_progress(0, total, f"正在登入並開啟申請單…　共 {total} 筆，預估全部需要約 {fmt_duration(remaining)}")
            return
        done = info["done"]
        last = info["marks"][-1] if info["marks"] else info["fill_started"]
        remaining = max(0, (total - done) * per - (now - last)) + 5
        current = min(done + 1, total)
        self.overlay.set_progress(done, total, f"正在填第 {current} / {total} 筆　・　已經過 {fmt_duration(elapsed)}"
                                               f"　・　預估還要約 {fmt_duration(remaining)}")
        self.set_state(f"填寫中 {done}/{total}，約剩 {fmt_duration(remaining)}", "warn")

    def on_state(self, state):
        info = self.run_info
        if state == "filling":
            info.update(phase="filling", fill_started=time.time())
            self.overlay.set_state("filling")
            self.tick()
            return
        info["phase"] = state
        if len(info.get("marks", [])) >= 5:  # 記下這次的速度，下次一開始的預估會比較準
            self.cfg["seconds_per_row"] = round((info["marks"][-1] - info["fill_started"]) / len(info["marks"]), 1)
            core.save_config(self.cfg)
        done, total = info.get("done", 0), info.get("rows", 0)
        took = fmt_duration(time.time() - info["started"])
        note = {"done": f"共 {total} 筆全部填完，花了 {took}。", "stopped": f"停在第 {done} / {total} 筆之後。",
                "error": f"已完成 {done} / {total} 筆。詳細原因請看主視窗。"}[state]
        self.overlay.set_state(state, note)
        self.overlay.progress.setValue(done)
        self.fill.set_running(True, filling=False)
        self.set_state({"done": "填寫完成，等你檢查", "stopped": "已停止，等你檢查", "error": "需要處理"}[state],
                       {"done": "good", "stopped": "warn", "error": "bad"}[state])
        if state == "stopped":
            self.fill.show_result(f"已停止，完成 {done} / {total} 筆。已填的資料都在 CRM 裡，瀏覽器留著給你檢查。", "warn")
        self.alert_user()

    def on_log(self, text):
        self.fill.add_log(text)
        if text.startswith("填寫完成"):
            self.fill.show_result("✔ " + text + "\n請到瀏覽器檢查，沒問題再按「結束編輯」。檢查完按「關閉瀏覽器」。", "good")

    def alert_user(self):
        QApplication.alert(self, 0)  # 工作列閃爍
        self.raise_()

    def on_problem(self, title, text):
        if self.worker and self.worker.rows is None:
            return  # 測試登入的結果直接顯示在設定頁
        self.set_state("需要處理", "bad")
        self.show_page(0)
        if self.fill.step != STEP_UPLOAD:
            self.fill.go(STEP_UPLOAD)
        self.fill.set_banner(f"<b>{title}</b><br>" + text.replace("\n", "<br>"))
        self.fill.show_result("✖ " + text.split("\n")[0], "bad")
        self.alert_user()
        box = QMessageBox(QMessageBox.Critical, f"{core.APP_NAME} - {title}", text, QMessageBox.Ok, self)
        box.setWindowFlag(Qt.WindowStaysOnTopHint, True)  # 瀏覽器是最大化的，訊息要蓋在它上面才看得到
        box.exec()

    def on_result(self, result):
        if result.get("test"):
            self.settings.test_done(result)
            self.fill.add_log("測試登入：" + ("成功" if result.get("ok") else "失敗 - " + result.get("error", "").replace("\n", " ")))
            return
        if result.get("doc"):
            core.add_history({"time": f"{datetime.now():%Y-%m-%d %H:%M}", "doc": f"{self.cfg['form_type']}-{result['doc']}",
                              "doc_no": result["doc"], "excel": self.run_info.get("excel", ""),
                              "rows": self.run_info.get("rows", 0), "fingerprint": self.run_info.get("fingerprint", ""),
                              "ok": bool(result.get("ok")), "base": result.get("base", 0), "done": result.get("done", 0),
                              "report": os.path.basename(result.get("report", ""))})
        if result.get("warning"):
            self.on_problem("金額不一致", result["warning"])
        if result.get("ok"):
            self.fill.show_result(f"✔ 已填寫單號 {self.cfg['form_type']}-{result['doc']}，瀏覽器已關閉。", "good")
        elif result.get("stopped"):
            self.fill.show_result("已停止，瀏覽器已關閉。" + (f"單號 {self.cfg['form_type']}-{result['doc']} 已建立，已填的資料仍在 CRM 裡。"
                                              if result.get("doc") else ""), "warn")

    def worker_done(self):
        self.worker.deleteLater()
        self.worker = None
        self.timer.stop()
        self.overlay.hide()
        self.run_info["phase"] = None
        self.fill.set_running(False)
        self.fill.update_nav()
        self.settings.test_btn.setEnabled(True)
        self.set_state("待命", "good")
        self.fill.add_log("")
        self.fill.flush_log()

    def closeEvent(self, event):
        if self.worker:
            if QMessageBox.question(self, core.APP_NAME, "關閉程式會一併關閉它開的 CRM 瀏覽器，確定嗎？\n（已填的資料都已經在 CRM 裡）") \
                    != QMessageBox.Yes:
                event.ignore()
                return
            self.worker.stop_event.set()
            self.worker.close_event.set()
            self.worker.wait(10000)
        if self.fill.calendar.worker:
            self.fill.calendar.cancel()
        self.fill.flush_log()
        event.accept()


def main():
    if "--selftest" in sys.argv:  # 給打包後檢查用：不開視窗
        core.selftest()
        return
    try:  # 讓工作列顯示本程式的圖示，而不是 Python 的
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("YuanFang.CrmExpenseFill")
    except Exception:
        pass
    app = QApplication(sys.argv)
    app.setWindowIcon(QIcon(app_icon(256)))
    if not core.single_instance():  # 已經開著就把那個視窗叫到最前面
        hwnd = ctypes.windll.user32.FindWindowW(None, f"{core.APP_NAME} v{core.APP_VERSION}")
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 9)
            ctypes.windll.user32.SetForegroundWindow(hwnd)
        return
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
