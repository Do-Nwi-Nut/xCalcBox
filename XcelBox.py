#!/usr/bin/env python3
"""PySide6 시트 계산기 (Excel 함수 지원) - pip install PySide6"""
import sys, re, math, json, csv, statistics, datetime, random, time, traceback, ast, fnmatch
from pathlib import Path
from PySide6.QtCore import Qt, QItemSelectionModel, QItemSelection, QAbstractTableModel, QModelIndex, QSettings, QEvent, QTimer, QPoint, QStandardPaths
from PySide6.QtGui import QColor, QAction, QKeySequence, QFont, QBrush, QCursor, QPixmap, QPainter, QIcon
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QTableView,
    QLineEdit, QLabel, QComboBox, QPushButton, QDialog, QFormLayout, QFontComboBox, QSpinBox,
    QColorDialog, QScrollArea, QFileDialog, QAbstractItemView, QListWidget, QInputDialog, QStyledItemDelegate,
    QMessageBox, QMenu, QSplitter, QToolButton, QTextBrowser, QCheckBox, QTabWidget, QGroupBox, QGridLayout, QCompleter, QKeySequenceEdit)

# ───────────── 다국어 (ko, ja, en) ─────────────
LANGS = [("한국어", "ko"), ("日本語", "ja"), ("English", "en")]
LANG = "ko"
S = {
 "file": ("파일", "ファイル", "File"), "new": ("새로 만들기", "新規", "New"),
 "open": ("열기 (xlsx / CSV)", "開く (xlsx / CSV)", "Open (xlsx / CSV)"),
 "pick_sheet": ("불러올 시트를 선택하세요", "読み込むシートを選択してください", "Select a sheet to load"),
 "truncated": ("시트가 200행 × 26열보다 커서 범위를 벗어난 셀은 불러오지 못했습니다.",
               "シートが200行×26列を超えているため、範囲外のセルは読み込めませんでした。",
               "The sheet is larger than 200 rows × 26 columns; cells outside were skipped."),
 "undo": ("실행 취소", "元に戻す", "Undo"), "redo": ("다시 실행", "やり直し", "Redo"),
 "save": ("엑셀로 내보내기 (.xlsx)", "Excelにエクスポート (.xlsx)", "Export to Excel (.xlsx)"),
 "paste": ("붙여넣기", "貼り付け", "Paste"),
 "paste_val": ("값만 붙여넣기", "値のみ貼り付け", "Paste values only"),
 "paste_tr": ("행/열 바꿔 붙여넣기 (값)", "行/列を入れ替えて貼り付け (値)", "Paste transposed (values)"),
 "no_openpyxl": ("xlsx 내보내기에는 openpyxl 이 필요합니다.\n\n  pip install openpyxl",
                 "xlsxの書き出しには openpyxl が必要です。\n\n  pip install openpyxl",
                 "openpyxl is required for xlsx export.\n\n  pip install openpyxl"),
 "quit": ("종료", "終了", "Quit"), "theme": ("테마", "テーマ", "Theme"), "lang": ("언어", "言語", "Language"),
 "custom": ("사용자 지정...", "カスタマイズ...", "Customize..."),
 "default": ("기본 테마", "デフォルトテーマ", "Default"), "count": ("개수", "個数", "Count"),
 "sum": ("합계", "合計", "Sum"), "avg": ("평균", "平均", "Average"),
 "title": ("xCalcbox", "xCalcbox", "xCalcbox"),
 "reset": ("기본값으로 초기화", "デフォルトにリセット", "Reset to default"),
 "apply": ("적용", "適用", "Apply"), "close": ("닫기", "閉じる", "Close"),
 "colors": ("색상", "色", "Colors"), "fonts": ("글꼴 / 크기", "フォント / サイズ", "Fonts / Size"),
 "fill": ("선택한 모든 셀에 입력", "選択セルすべてに入力", "Fill all selected cells"),
 "ph": ("값 또는 SUM(A1:A3) 처럼 입력", "値または SUM(A1:A3) のように入力", "Enter a value or e.g. SUM(A1:A3)"),
 "view": ("보기", "表示", "View"), "memo": ("메모리", "メモリ", "Memory"),
 "m_save": ("현재 시트 저장", "現在のシートを保存", "Save current sheet"), "m_load": ("불러오기", "読み込み", "Load"),
 "m_over": ("덮어쓰기", "上書き", "Overwrite"), "m_ren": ("제목 변경", "タイトル変更", "Rename"),
 "m_del": ("삭제", "削除", "Delete"), "m_ask": ("제목을 입력하세요", "タイトルを入力してください", "Enter a title"),
 "c_window_bg": ("창 배경", "ウィンドウ背景", "Window background"), "c_window_text": ("창 글자", "ウィンドウ文字", "Window text"),
 "c_cell_bg": ("셀 배경", "セル背景", "Cell background"), "c_cell_text": ("셀 글자", "セル文字", "Cell text"),
 "c_grid": ("격자선", "グリッド線", "Grid lines"), "c_header_bg": ("헤더 배경", "ヘッダー背景", "Header background"),
 "c_header_text": ("헤더 글자", "ヘッダー文字", "Header text"), "c_select_bg": ("선택 배경", "選択背景", "Selection background"),
 "c_select_text": ("선택 글자", "選択文字", "Selection text"), "c_input_bg": ("입력창 배경", "入力欄背景", "Input background"),
 "c_input_text": ("입력창 글자", "入力欄文字", "Input text"), "c_button_bg": ("버튼 배경", "ボタン背景", "Button background"),
 "c_button_text": ("버튼 글자", "ボタン文字", "Button text"), "c_status_bg": ("상태바 배경", "ステータスバー背景", "Status bar background"),
 "c_status_text": ("상태바 글자", "ステータスバー文字", "Status bar text"),
 "f_ui": ("전체 UI", "全体UI", "General UI"), "f_cell": ("셀", "セル", "Cells"), "f_header": ("헤더", "ヘッダー", "Headers"),
 "f_formula": ("수식 입력줄", "数式バー", "Formula bar"), "f_status": ("상태바", "ステータスバー", "Status bar"),
 "settings": ("설정", "設定", "Settings"), "cancel": ("취소", "キャンセル", "Cancel"),
 "m_clear": ("전체 삭제", "すべて削除", "Delete all"),
 "m_clear_ask": ("저장된 메모리를 모두 삭제할까요?\n이 작업은 되돌릴 수 없습니다.",
                 "保存されたメモリをすべて削除しますか?\nこの操作は元に戻せません。",
                 "Delete all saved memories?\nThis cannot be undone."),
 "current_work": ("현재 작업 (Current Work)", "現在の作業 (Current Work)", "Current Work"),
 "cell_bg_btn": ("셀 배경색", "セル背景色", "Cell BG Color"),
 "cell_fg_btn": ("셀 글자색", "セル文字色", "Cell Text Color"),
 "cell_color_reset": ("셀 색상 초기화", "セル色リセット", "Reset Cell Colors"),
 "export_cfg": ("설정 내보내기", "設定エクスポート", "Export Config"),
 "import_cfg": ("설정 불러오기", "設定インポート", "Import Config"),
 "help": ("도움말", "ヘルプ", "Help"),
 "help_guide": ("단축키 및 함수 안내", "ショートカット・関数ガイド", "Shortcuts & Functions"),
 "about": ("xCalcbox 정보 / 라이선스", "xCalcbox について / ライセンス", "About xCalcbox / Licenses"),
 "num_fmt": ("표시 형식", "表示形式", "Number Format"),
 "fmt_general": ("일반", "標準", "General"),
 "fmt_comma": ("천 단위 (1,234)", "桁区切り (1,234)", "Thousands (1,234)"),
 "fmt_dec2": ("소수 2자리 (1,234.50)", "小数2桁 (1,234.50)", "Decimals (1,234.50)"),
 "fmt_pct0": ("백분율 (12%)", "パーセント (12%)", "Percent (12%)"),
 "fmt_pct1": ("백분율 소수 (12.3%)", "パーセント (12.3%)", "Percent (12.3%)"),
 "fmt_krw": ("원화 (₩1,234)", "ウォン (₩1,234)", "KRW (₩1,234)"),
 "fmt_usd": ("달러 ($1,234.50)", "ドル ($1,234.50)", "USD ($1,234.50)"),
 "fmt_date": ("날짜 (YYYY-MM-DD)", "日付 (YYYY-MM-DD)", "Date (YYYY-MM-DD)"),
 "save_csv": ("CSV로 내보내기 (.csv)", "CSVにエクスポート (.csv)", "Export to CSV (.csv)"),
 "find_replace": ("찾기 / 바꾸기", "検索 / 置換", "Find / Replace"),
 "find_lbl": ("찾을 내용", "検索する文字列", "Find what"),
 "replace_lbl": ("바꿀 내용", "置換後の文字列", "Replace with"),
 "match_case": ("대소문자 구분", "大文字と小文字を区別", "Match case"),
 "find_next": ("다음 찾기", "次を検索", "Find Next"),
 "replace_one": ("바꾸기", "置換", "Replace"),
 "replace_all": ("모두 바꾸기", "すべて置換", "Replace All"),
 "not_found": ("일치하는 항목을 찾지 못했습니다.", "一致する項目が見つかりませんでした。", "No matches found."),
 "replaced_n": ("{n}개 항목을 바꾸었습니다.", "{n}件を置換しました。", "Replaced {n} item(s)."),
 "tab_general": ("일반", "一般", "General"),
 "tab_colors": ("색상", "色", "Colors"),
 "tab_fonts": ("글꼴 / 크기", "フォント / サイズ", "Fonts / Size"),
 "grp_window": ("창 / 기본", "ウィンドウ / 基本", "Window / Base"),
 "grp_table": ("표 / 셀", "表 / セル", "Table / Cells"),
 "grp_controls": ("입력 / 버튼 / 상태바", "入力 / ボタン / ステータスバー", "Inputs / Buttons / Status"),
 "memo_search": ("메모 검색...", "メモリ検索...", "Search memos..."),
 "m_save_short": ("+ 저장", "+ 保存", "+ Save"),
 "memo_open": ("메모리 열기 ▶", "メモリを開く ▶", "Show Memory ▶"),
 "memo_close": ("◀ 메모리 접기", "◀ メモリを閉じる", "◀ Hide Memory"),
 "tip_memo": ("메모리 사이드바 열기/접기 (Alt ×2)", "メモリパネル切替 (Alt ×2)", "Toggle Memory Sidebar (Alt ×2)"),
 "tip_fill": ("선택한 모든 셀에 현재 수식/값 입력", "選択セルすべてに入力", "Fill all selected cells"),
 "tip_fmt": ("선택한 셀의 표시 형식 변경", "選択セルの表示形式を変更", "Change number format of selected cells"),
 "tip_bg": ("셀 배경색 ({c}) — 클릭: 바로 적용 / ▾: 다른 색 선택", "セル背景色 ({c}) — クリック: 適用 / ▾: 色を選択", "Cell Background Color ({c}) — Click: Apply / ▾: Pick Color"),
 "pick_bg": ("배경색 선택...", "背景色を選択...", "Pick Background Color..."),
 "tip_fg": ("셀 글자색 ({c}) — 클릭: 바로 적용 / ▾: 다른 색 선택", "セル文字色 ({c}) — クリック: 適用 / ▾: 色を選択", "Cell Text Color ({c}) — Click: Apply / ▾: Pick Color"),
 "pick_fg": ("글자색 선택...", "文字色を選択...", "Pick Text Color..."),
 "tip_settings": ("테마, 언어, 색상, 글꼴 설정", "テーマ・言語・色・フォント設定", "Theme, language, color & font settings"),
 "status_hint": ("💡 = 없이 계산 가능  |  Alt×2 메모리  |  F4 절대참조  |  Ctrl+F 찾기",
                 "💡 = なしで計算可  |  Alt×2 メモリ  |  F4 絶対参照  |  Ctrl+F 検索",
                 "💡 Auto calc without =  |  Alt×2 Memory  |  F4 Ref  |  Ctrl+F Find"),
 "tab_shortcuts": ("단축키", "ショートカット", "Shortcuts"),
 "sc_new": ("새로 만들기", "新規作成", "New Sheet"),
 "sc_open": ("열기 (xlsx / CSV)", "開く (xlsx / CSV)", "Open File"),
 "sc_save": ("엑셀로 내보내기", "Excelにエクスポート", "Export to Excel"),
 "sc_save_csv": ("CSV로 내보내기", "CSVにエクスポート", "Export to CSV"),
 "sc_quit": ("종료", "終了", "Quit"),
 "sc_find": ("찾기", "検索", "Find"),
 "sc_replace": ("바꾸기", "置換", "Replace"),
 "sc_memo_toggle": ("메모리 열기/접기", "メモリ切替", "Toggle Memory"),
 "sc_settings": ("설정 열기", "設定を開く", "Open Settings"),
 "sc_guide": ("단축키 및 함수 안내", "ショートカット・関数ガイド", "Shortcuts & Functions"),
 "sc_clear": ("지우기", "クリア", "Clear"),
 "saved_msg": ("저장 완료: {name}", "保存完了: {name}", "Saved: {name}"),
}
def tr(k): return S[k][[c for _, c in LANGS].index(LANG)]

# ───────────── 테마 ─────────────
THEMES = {
 "default": ("#f0f0f0", "#000000", "#ffffff", "#e1e1e1", "#3399ff", "#d0d0d0"),
 "Light": ("#fafafa", "#111111", "#ffffff", "#eaeaea", "#1a73e8", "#cccccc"),
 "Dark Gray": ("#2b2b2b", "#e6e6e6", "#353535", "#404040", "#78909c", "#505050"),
 "Latte": ("#eff1f5", "#4c4f69", "#e6e9ef", "#ccd0da", "#1e66f5", "#bcc0cc"),
 "Tokyo Night": ("#13141f", "#a9b1d6", "#10111a", "#1f2335", "#7aa2f7", "#292e42"),
 "Frappé": ("#3a3e54", "#d5ddf7", "#32364a", "#4a506b", "#ea999c", "#5c6382"),
 "Macchiato": ("#1e2030", "#cad3f5", "#181926", "#363a4f", "#c6a0f6", "#494d64"),
 "Pastel Mint": ("#e2f7ee", "#1f4d3a", "#f4fff9", "#bcebd7", "#26a69a", "#9adbc2"),
 "Pastel Pink": ("#ffeef4", "#5c2b3e", "#fff8fa", "#ffd4e4", "#ec407a", "#f4b8ce"),
 "Retro": ("#2d1b00", "#ffb000", "#1a1000", "#3d2800", "#ff8c00", "#5a3c00"),
 "Cyberpunk": ("#0d0221", "#00f0ff", "#12032e", "#241047", "#ff00a0", "#3a1a6e"),
 "Classic Windows": ("#c0c0c0", "#000000", "#ffffff", "#c0c0c0", "#000080", "#808080"),
 "Sage Green": ("#dde6d5", "#2c3a2b", "#eef3e8", "#c2d1b8", "#558b2f", "#9fb394"),
 "Dark Academia": ("#2a211b", "#d9c8a9", "#241c17", "#3a2d24", "#c48a47", "#4d3c30"),
 "Japanese Cherry Blossom": ("#2b1622", "#ffd6e7", "#21101a", "#452135", "#ff5c93", "#63324d"),
 "Nordic Forest": ("#14241e", "#d4e6dc", "#0f1c17", "#20382e", "#4caf50", "#315244"),
 "Mountain Lake": ("#dceef5", "#1b3644", "#f0f8fc", "#b5d8e6", "#0288d1", "#8fc0d4"),
 "Ocean": ("#06283d", "#d8f3ff", "#041c2c", "#0e3e5c", "#00bcd4", "#1b597d"),
 "Blue Sky": ("#d6ecff", "#0a3254", "#f7fbff", "#a9d6ff", "#1565c0", "#85bfe8"),
 "Deep Blue": ("#090d26", "#dce2ff", "#06091c", "#141d4d", "#536dfe", "#243173"),
 "Blurple Dark": ("#2c2f38", "#e3e5e8", "#23262e", "#1b1d24", "#5865f2", "#434754"),
 "Sunny Gold": ("#fff6cc", "#2b2100", "#fffdf2", "#ffd93d", "#d97706", "#e6be1a"),
 "Ark": ("#10161a", "#c7e6f0", "#0b1013", "#1b2830", "#e07b00", "#2a3b45"),
 "Atom One Dark": ("#282c34", "#abb2bf", "#21252b", "#2c313a", "#e5c07b", "#3e4451"),
 "Black Mint": ("#050a08", "#c9f5e1", "#000000", "#0f1c17", "#00e676", "#1c382c"),
}
COLOR_KEYS = ["window_bg", "window_text", "cell_bg", "cell_text", "grid", "header_bg", "header_text",
              "select_bg", "select_text", "input_bg", "input_text", "button_bg", "button_text", "status_bg", "status_text"]
FONT_KEYS = ["ui", "cell", "header", "formula", "status"]
DEF_FONTS = {"ui": ["맑은 고딕", 10], "cell": ["맑은 고딕", 11], "header": ["맑은 고딕", 10], "formula": ["맑은 고딕", 11], "status": ["맑은 고딕", 10]}
DEF_SHORTCUTS = {
    "new": "Ctrl+N", "open": "Ctrl+O", "save": "Ctrl+S", "save_csv": "Ctrl+Shift+S",
    "quit": "Ctrl+Q", "find": "Ctrl+F", "replace": "Ctrl+H",
    "memo_toggle": "Ctrl+M", "settings": "Ctrl+,", "guide": "F1",
}
SHORTCUT_KEYS = list(DEF_SHORTCUTS.keys())

def contrast(c):
    q = QColor(c)
    return "#000000" if 0.299 * q.red() + 0.587 * q.green() + 0.114 * q.blue() > 150 else "#ffffff"

def make_colors(t):
    bg, tx, cell, hd, ac, gr = THEMES[t]
    return dict(window_bg=bg, window_text=tx, cell_bg=cell, cell_text=tx, grid=gr, header_bg=hd, header_text=tx,
                select_bg=ac, select_text=contrast(ac), input_bg=cell, input_text=tx, button_bg=hd,
                button_text=tx, status_bg=hd, status_text=tx)

THEME_ALIASES = {"Discord": "Blurple Dark", "Pokémon": "Sunny Gold"}

def get_app_data_dir():
    base = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.AppDataLocation)
    p = Path(base) if base else (Path.home() / ".xcalcbox")
    p.mkdir(parents=True, exist_ok=True)
    old_dir = p.parent.parent / "XcelBox" / "XcelBox"
    if old_dir.exists() and old_dir != p:
        for fname in ("settings.ini", "memos.json"):
            if not (p / fname).exists() and (old_dir / fname).exists():
                try:
                    (p / fname).write_text((old_dir / fname).read_text(encoding="utf-8"), encoding="utf-8")
                except OSError:
                    pass
    return p

def get_memo_file():
    target = get_app_data_dir() / "memos.json"
    legacy = Path.home() / ".pysheet_calc_memos.json"
    if not target.exists() and legacy.exists():
        try:
            target.write_text(legacy.read_text(encoding="utf-8"), encoding="utf-8")
        except OSError:
            pass
    return target

QSS = """
QWidget{background:%(window_bg)s;color:%(window_text)s;%(f_ui)s}
QMenuBar{background:%(window_bg)s;border-bottom:1px solid %(grid)s;padding:2px 4px}
QMenuBar::item{padding:4px 10px;border-radius:5px}
QMenuBar::item:selected,QMenu::item:selected{background:%(select_bg)s;color:%(select_text)s;border-radius:4px}
QMenu{border:1px solid %(grid)s;border-radius:6px;padding:4px}
QMenu::item{padding:5px 18px 5px 12px}
QTableView{background:%(cell_bg)s;color:%(cell_text)s;gridline-color:%(grid)s;selection-background-color:%(select_bg)s;selection-color:%(select_text)s;border:none;border-top:1px solid %(grid)s;%(f_cell)s}
QHeaderView{%(f_header)s}
QHeaderView::section{background:%(header_bg)s;color:%(header_text)s;border:none;border-right:1px solid %(grid)s;border-bottom:1px solid %(grid)s;padding:3px 6px;font-weight:600;%(f_header)s}
QTableCornerButton::section{background:%(header_bg)s;border:none;border-right:1px solid %(grid)s;border-bottom:1px solid %(grid)s}
QLabel#fx_label{color:%(header_text)s;font-style:italic;font-weight:bold;padding:0 4px}
QLineEdit,QSpinBox,QComboBox,QFontComboBox{background:%(input_bg)s;color:%(input_text)s;border:1px solid %(grid)s;border-radius:6px;padding:4px 8px}
QLineEdit:focus,QSpinBox:focus,QComboBox:focus,QFontComboBox:focus{border:1.5px solid %(select_bg)s}
QLineEdit#formula{%(f_formula)s}
QLabel#cell_badge{background:%(header_bg)s;color:%(header_text)s;border:1px solid %(grid)s;border-radius:6px;padding:4px 8px;font-weight:bold}
QComboBox::drop-down{border:none;width:20px}
QComboBox QAbstractItemView{background:%(input_bg)s;color:%(input_text)s;selection-background-color:%(select_bg)s;selection-color:%(select_text)s;border:1px solid %(grid)s;border-radius:6px}
QPushButton,QToolButton{background:%(button_bg)s;color:%(button_text)s;border:1px solid %(grid)s;border-radius:6px;padding:5px 12px}
QPushButton:hover,QToolButton:hover{border-color:%(select_bg)s}
QPushButton:pressed,QToolButton:pressed{background:%(select_bg)s;color:%(select_text)s}
QPushButton#primary{background:%(select_bg)s;color:%(select_text)s;border:1px solid %(select_bg)s;font-weight:bold}
QPushButton#primary:hover{opacity:0.9}
QPushButton::menu-button,QToolButton::menu-button{border:none;width:16px}
QWidget#status_bar{background:%(status_bg)s;border-top:1px solid %(grid)s}
QLabel#status,QLabel#status_hint{background:%(status_bg)s;color:%(status_text)s;padding:5px 10px;%(f_status)s}
QScrollBar:vertical{background:%(window_bg)s;width:10px;margin:2px}
QScrollBar:horizontal{background:%(window_bg)s;height:10px;margin:2px}
QScrollBar::handle{background:%(grid)s;border-radius:5px;min-height:24px;min-width:24px}
QScrollBar::handle:hover{background:%(select_bg)s}
QScrollBar::add-line,QScrollBar::sub-line{width:0;height:0}
QScrollArea{border:none}
QListWidget{background:%(cell_bg)s;color:%(cell_text)s;border:1px solid %(grid)s;border-radius:6px;padding:4px;%(f_cell)s}
QListWidget::item{padding:7px 9px;border-radius:5px;margin-bottom:2px}
QListWidget::item:selected{background:%(select_bg)s;color:%(select_text)s}
QTabWidget::pane{border:1px solid %(grid)s;border-radius:6px;padding:6px}
QTabBar::tab{background:%(button_bg)s;color:%(button_text)s;border:1px solid %(grid)s;border-bottom:none;border-top-left-radius:6px;border-top-right-radius:6px;padding:6px 14px;margin-right:3px}
QTabBar::tab:selected{background:%(select_bg)s;color:%(select_text)s;font-weight:bold}
QGroupBox{border:1px solid %(grid)s;border-radius:6px;margin-top:10px;padding-top:10px;font-weight:bold}
QGroupBox::title{subcontrol-origin:margin;left:10px;padding:0 4px}
QSplitter::handle{background:%(grid)s;width:2px}
"""

def make_theme_icon(t):
    bg, _, cell, _, ac, _ = THEMES[t]
    pm = QPixmap(16, 16)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setBrush(QBrush(QColor(bg)))
    p.setPen(QColor("#888888"))
    p.drawRoundedRect(1, 1, 14, 14, 3, 3)
    p.setBrush(QBrush(QColor(ac)))
    p.setPen(Qt.PenStyle.NoPen)
    p.drawRoundedRect(8, 8, 6, 6, 2, 2)
    p.end()
    return QIcon(pm)

def make_color_icon(color_hex):
    pixmap = QPixmap(14, 14)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setBrush(QBrush(QColor(color_hex if color_hex else "#ffffff")))
    painter.setPen(QColor("#666666"))
    painter.drawRect(1, 1, 11, 11)
    painter.end()
    return QIcon(pixmap)

def toggle_f4_ref(text, pos):
    m = re.finditer(r"(\$?[A-Za-z]{1,3})(\$?\d+)", text)
    for match in m:
        start, end = match.span()
        if start <= pos <= end:
            col_part, row_part = match.group(1), match.group(2)
            has_c_abs = col_part.startswith("$")
            has_r_abs = row_part.startswith("$")
            c_name = col_part.lstrip("$").upper()
            r_name = row_part.lstrip("$")
            
            if not has_c_abs and not has_r_abs:
                new_ref = f"${c_name}${r_name}"
            elif has_c_abs and has_r_abs:
                new_ref = f"{c_name}${r_name}"
            elif not has_c_abs and has_r_abs:
                new_ref = f"${c_name}{r_name}"
            else:
                new_ref = f"{c_name}{r_name}"
            
            new_text = text[:start] + new_ref + text[end:]
            return new_text, start + len(new_ref)
    return text, pos

def col_name(n):
    s = ""; n += 1
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

def col_idx(s):
    c = 0
    for ch in s: c = c * 26 + ord(ch) - 64
    return c - 1

AUTO = re.compile(r"\s*(?:(?:\$?[A-Za-z]{1,3}\$?\d+|\d+\.?\d*|\.\d+|[-+*/^()%])\s*)+")

CALC_TOK = re.compile(
    r"\s*(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"   # A1 / A1:B2
    r"|\d+\.?\d*|\.\d+"                                          # numbers
    r"|[A-Za-z_][A-Za-z0-9_.]*\("                                  # function(
    r"|\"[^\"]*\"?"                                               # "text"
    r"|[-+*/^()%(),;:<>=&])\s*")

def calc_like(t):
    """'=' 없이 입력한 수식(예: 5446-sum( , 1+A1*max(B1,)도 수식 입력 중인지 판단"""
    if not t or t.startswith("'"): return False
    i, n, has_op = 0, len(t), False
    while i < n:
        m = CALC_TOK.match(t, i)
        if not m or m.end() == i: return False
        tok = m.group().strip()
        if tok.endswith("(") and len(tok) > 1:
            if tok[:-1].upper() not in F: return False
            has_op = True
        elif tok in ("+", "-", "*", "/", "^", "%"): has_op = True
        i = m.end()
    return has_op

def is_formula(t):
    if not t: return False
    if t.startswith("="): return True
    stripped = t.strip().upper()
    if any(stripped.startswith(k + "(") for k in F.keys()): return True
    if AUTO.fullmatch(t) and re.search(r"[-+*/^%A-Za-z]", t): return True
    if calc_like(t): return True
    return False

REF_RE = re.compile(r"(?<![A-Za-z0-9_.])(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)(?![\w(])")
NUM_RE = re.compile(r"[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?", re.I)

def shift_formula(formula, dr, dc):
    """상대 참조를 (dr, dc)만큼 이동 ($ 절대 참조는 유지, 문자열/함수명은 건드리지 않음)"""
    if not is_formula(formula):
        return formula
    has_eq = formula.startswith("=")
    body = formula[1:] if has_eq else formula

    def replace_ref(m):
        c_abs, c_str, r_abs, r_str = m.group(1), m.group(2).upper(), m.group(3), m.group(4)
        c_val, r_val = col_idx(c_str), int(r_str) - 1
        if not c_abs: c_val = max(0, c_val + dc)
        if not r_abs: r_val = max(0, r_val + dr)
        return (f"${c_str}" if c_abs else col_name(c_val)) + (f"${r_str}" if r_abs else str(r_val + 1))

    parts = re.split(r'("[^"]*")', body)
    for i in range(0, len(parts), 2):
        parts[i] = REF_RE.sub(replace_ref, parts[i])
    nb = "".join(parts)
    return "=" + nb if has_eq else nb

def fmt_full(v):
    """외부 복사용: 함수가 아닌 계산된 값 그대로 (소수점 15자리까지)"""
    if v is None: return ""
    if isinstance(v, Err): return v.code
    if isinstance(v, float) and not isinstance(v, Dt):
        if not math.isfinite(v): return str(v)
        return str(int(v)) if v == int(v) and abs(v) < 1e15 else f"{v:.15g}"
    return fmt(v)

def val_to_raw(v):
    """계산된 값을 '값으로 붙여넣기' 했을 때 셀에 들어갈 입력 문자열로 변환"""
    t = fmt_full(v)
    if isinstance(v, str) and t and (t[0] in "'=" or is_formula(t) or NUM_RE.fullmatch(t.strip())):
        return "'" + t          # 문자열이 수식/숫자로 오해되지 않게
    return t

def text_to_raw(t):
    """읽어 들인 '문자열'이 수식/숫자로 오해되지 않도록 텍스트 표시(')를 붙임"""
    if t and (t[0] in "'=" or is_formula(t) or NUM_RE.fullmatch(t.strip())): return "'" + t
    return t

def xl_cell_to_raw(cell):
    v = cell.value
    if v is None: return ""
    if cell.data_type == "f":                              # 수식
        t = str(getattr(v, "text", v)).replace("_xlfn.", "").replace("_xlws.", "")
        return t if t.startswith("=") else "=" + t
    if isinstance(v, bool): return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)): return fmt_full(float(v))
    if isinstance(v, datetime.datetime): return "'" + Dt(serial(v)).show()
    if isinstance(v, datetime.date): return "'" + v.strftime("%Y-%m-%d")
    return text_to_raw(str(v))

XLFN = re.compile(r"\b(CONCAT|TEXTJOIN|IFS|XOR|DAYS)\(")

def xl_formula(t):
    """계산기 수식 -> 엑셀 수식 ('=' 추가, 대문자화, 괄호 자동 닫기, 신규 함수 접두어)"""
    body = (t[1:] if t.startswith("=") else t).strip()
    parts = re.split(r'("[^"]*"?)', body)
    opn = 0
    for i in range(0, len(parts), 2):
        parts[i] = XLFN.sub(r"_xlfn.\1(", parts[i].upper())
        opn += parts[i].count("(") - parts[i].count(")")
    return "=" + "".join(parts) + ")" * max(opn, 0)

class Err(Exception):
    def __init__(s, code): super().__init__(code); s.code = code

def flat(a):
    for x in a:
        if isinstance(x, list): yield from x
        else: yield x
def isnum(x): return isinstance(x, (int, float)) and not isinstance(x, bool)
def nums(a): return [x for x in flat(a) if isnum(x)]
def num(x):
    if x in (None, ""): return 0
    try: return float(x)
    except (TypeError, ValueError): raise Err("#VALUE!")

CELL_FORMATS = [
    ("", "fmt_general"),
    ("#,##0", "fmt_comma"),
    ("#,##0.00", "fmt_dec2"),
    ("0%", "fmt_pct0"),
    ("0.0%", "fmt_pct1"),
    ("₩#,##0", "fmt_krw"),
    ("$#,##0.00", "fmt_usd"),
    ("yyyy-mm-dd", "fmt_date"),
]

def format_display(v, cell_fmt=""):
    if v is None or isinstance(v, (bool, str, Err)) or not cell_fmt or cell_fmt == "General":
        return fmt(v)
    if isnum(v):
        cf = cell_fmt.lower()
        if "yyyy" in cf or ("yy" in cf and "mm" in cf):
            try: return todate(v).strftime("%Y-%m-%d")
            except Exception: return fmt(v)
        if "%" in cell_fmt:
            dec = len(cell_fmt.split(".")[1].rstrip("%")) if "." in cell_fmt else 0
            return f"{float(v) * 100:,.{dec}f}%"
        if cell_fmt.startswith(("₩", "$")):
            sym = cell_fmt[0]
            dec = len(cell_fmt.split(".")[1]) if "." in cell_fmt else 0
            return f"{sym}{float(v):,.{dec}f}"
        if "," in cell_fmt or "." in cell_fmt:
            dec = len(cell_fmt.split(".")[1]) if "." in cell_fmt else 0
            return f"{float(v):,.{dec}f}" if "," in cell_fmt else f"{float(v):.{dec}f}"
    return fmt(v)

def fmt(v):
    if v is None: return ""
    if isinstance(v, bool): return "TRUE" if v else "FALSE"
    if isinstance(v, Dt): return v.show()
    if isinstance(v, float): return str(int(v)) if v == int(v) and abs(v) < 1e15 else f"{v:.10g}"
    return str(v)

def crit(c):
    op, v = "=", c
    if isinstance(c, str):
        m = re.match(r"(<=|>=|<>|<|>|=)?(.*)", c); op, v = m.group(1) or "=", m.group(2)
        try: v = float(v)
        except ValueError: pass
    if isinstance(v, str) and op in ("=", "<>"):
        pat = v.lower()
        has_wc = "*" in pat or "?" in pat
        def t(x):
            if x is None: return False
            sx = str(x).lower()
            matched = fnmatch.fnmatchcase(sx, pat) if has_wc else (sx == pat)
            return matched if op == "=" else (not matched)
        return t
    f = {"=": lambda a, b: a == b, "<>": lambda a, b: a != b, "<": lambda a, b: a < b,
         ">": lambda a, b: a > b, "<=": lambda a, b: a <= b, ">=": lambda a, b: a >= b}[op]
    def t(x):
        try: return x is not None and f(x, v)
        except TypeError: return False
    return t

def ROUND(x, n=0):
    m = 10 ** int(n); x = num(x)
    return math.copysign(math.floor(abs(x) * m + 0.5) / m, x)

def _left(s, n=1):
    k = int(n)
    if k < 0: raise Err("#VALUE!")
    return fmt(s)[:k]

def _right(s, n=1):
    k = int(n)
    if k < 0: raise Err("#VALUE!")
    return fmt(s)[-k:] if k else ""

def _substitute(s, o, n, k=None):
    src, old, new = fmt(s), fmt(o), fmt(n)
    if k is None:
        return src.replace(old, new)
    idx = int(k)
    if idx < 1: raise Err("#VALUE!")
    if not old: return src
    pos, count = 0, 0
    while True:
        found = src.find(old, pos)
        if found == -1: break
        count += 1
        if count == idx:
            return src[:found] + new + src[found + len(old):]
        pos = found + len(old)
    return src

def _rept(s, n):
    cnt = int(n)
    if cnt < 0: raise Err("#VALUE!")
    txt = fmt(s)
    if len(txt) * cnt > 32767: raise Err("#VALUE!")
    return txt * cnt

def _power(x, y):
    bx, ey = num(x), num(y)
    if abs(ey) > 10000 and abs(bx) > 1: raise Err("#NUM!")
    return float(bx) ** float(ey)

F = dict(
    SUM=lambda *a: sum(nums(a)), AVERAGE=lambda *a: sum(nums(a)) / len(nums(a)),
    COUNT=lambda *a: len(nums(a)), COUNTA=lambda *a: sum(1 for x in flat(a) if x not in (None, "")),
    MIN=lambda *a: min(nums(a) or [0]), MAX=lambda *a: max(nums(a) or [0]),
    PRODUCT=lambda *a: math.prod(nums(a)), MEDIAN=lambda *a: statistics.median(nums(a)),
    IF=lambda c, a=True, b=False: a if c else b, ROUND=ROUND,
    ABS=lambda x: abs(num(x)), SQRT=lambda x: math.sqrt(num(x)), POWER=_power,
    MOD=lambda x, y: num(x) % num(y), INT=lambda x: math.floor(num(x)),
    LOG=lambda x, b=10: math.log(num(x), num(b)), LN=lambda x: math.log(num(x)), EXP=lambda x: math.exp(num(x)),
    PI=lambda: math.pi, SIN=lambda x: math.sin(num(x)), COS=lambda x: math.cos(num(x)), TAN=lambda x: math.tan(num(x)),
    AND=lambda *a: all(flat(a)), OR=lambda *a: any(flat(a)), NOT=lambda x: not x,
    CONCAT=lambda *a: "".join(fmt(x) for x in flat(a)), CONCATENATE=lambda *a: "".join(fmt(x) for x in flat(a)),
    LEN=lambda s: len(fmt(s)), UPPER=lambda s: fmt(s).upper(), LOWER=lambda s: fmt(s).lower(),
    LEFT=_left, RIGHT=_right,
    SUMIF=lambda r, c, s=None: sum(y for x, y in zip(r, s if s is not None else r) if crit(c)(x) and isnum(y)),
    COUNTIF=lambda r, c: sum(1 for x in r if crit(c)(x)),
    TRUE=True, FALSE=False,
)

EPOCH = datetime.datetime(1899, 12, 30)
class Dt(float):
    def show(s):
        d = EPOCH + datetime.timedelta(days=float(s))
        return d.strftime("%Y-%m-%d" if float(s) == int(s) else "%Y-%m-%d %H:%M")
class Rng(list): nr = nc = 1

def todate(x): return EPOCH + datetime.timedelta(days=num(x))
def serial(d): return (d - EPOCH).total_seconds() / 86400
def DATE(y, m, d):
    y, m = int(y) + (int(m) - 1) // 12, (int(m) - 1) % 12 + 1
    return Dt(serial(datetime.datetime(y, m, 1)) + int(d) - 1)
def _rd(x, n, f): m = 10 ** int(n); x = num(x); return math.copysign(f(abs(x) * m) / m, x)
def _var(a, p):
    x = nums(a); m = sum(x) / len(x); return sum((i - m) ** 2 for i in x) / (len(x) if p else len(x) - 1)
def _idx(a):
    ts = [(r, crit(c)) for r, c in zip(a[::2], a[1::2])]
    return [i for i in range(len(a[0])) if all(t(r[i]) for r, t in ts)]
def _find(v, keys, approx):
    if not approx:
        for i, k in enumerate(keys):
            if k == v or (isinstance(k, str) and isinstance(v, str) and k.lower() == v.lower()): return i
        raise Err("#N/A")
    idx = None
    for i, k in enumerate(keys):
        try:
            if k is not None and k <= v: idx = i
        except TypeError: pass
    if idx is None: raise Err("#N/A")
    return idx
def VLOOKUP(v, rng, col, approx=True):
    if not 1 <= int(col) <= rng.nc: raise Err("#REF!")
    i = _find(v, [rng[r * rng.nc] for r in range(rng.nr)], bool(approx)); return rng[i * rng.nc + int(col) - 1]
def HLOOKUP(v, rng, row, approx=True):
    if not 1 <= int(row) <= rng.nr: raise Err("#REF!")
    i = _find(v, rng[:rng.nc], bool(approx)); return rng[(int(row) - 1) * rng.nc + i]
def INDEX(rng, r, c=None):
    r = int(r)
    if c is None: r, c = (1, r) if rng.nr == 1 else (r, 1)
    if not (1 <= r <= rng.nr and 1 <= int(c) <= rng.nc): raise Err("#REF!")
    return rng[(r - 1) * rng.nc + int(c) - 1]
def IFS(*a):
    for c, v in zip(a[::2], a[1::2]):
        if c: return v
    raise Err("#N/A")
def IFERROR(a, b):
    try: return a()
    except Exception: return b()
def ISERROR(a):
    try: a(); return False
    except Exception: return True
def TEXT(v, f):
    v = num(v); pct = "%" in f; v *= 100 if pct else 1
    dec = len(f.split(".")[1].rstrip("%")) if "." in f else 0
    return (f"{v:,.{dec}f}" if "," in f else f"{v:.{dec}f}") + ("%" if pct else "")

F.update(
    IF=lambda c, a=lambda: True, b=lambda: False: (a if c else b)(), IFERROR=IFERROR, ISERROR=ISERROR, IFS=IFS,
    XOR=lambda *a: sum(bool(x) for x in flat(a)) % 2 == 1, CHOOSE=lambda i, *a: a[int(i) - 1],
    ISNUMBER=lambda x: isnum(x), ISTEXT=lambda x: isinstance(x, str),
    ISEVEN=lambda x: int(num(x)) % 2 == 0, ISODD=lambda x: int(num(x)) % 2 == 1,
    SUMSQ=lambda *a: sum(x * x for x in nums(a)),
    SUMPRODUCT=lambda *a: sum(math.prod(num(x) for x in t) for t in zip(*a)),
    ROUNDUP=lambda x, n=0: _rd(x, n, math.ceil), ROUNDDOWN=lambda x, n=0: _rd(x, n, math.floor),
    TRUNC=lambda x, n=0: _rd(x, n, math.floor),
    CEILING=lambda x, s=1: math.ceil(num(x) / s) * s, FLOOR=lambda x, s=1: math.floor(num(x) / s) * s,
    SIGN=lambda x: (num(x) > 0) - (num(x) < 0), FACT=lambda x: math.factorial(int(num(x))),
    GCD=lambda *a: math.gcd(*[int(x) for x in nums(a)]), LCM=lambda *a: math.lcm(*[int(x) for x in nums(a)]),
    QUOTIENT=lambda x, y: math.trunc(num(x) / num(y)), LOG10=lambda x: math.log10(num(x)),
    ASIN=lambda x: math.asin(num(x)), ACOS=lambda x: math.acos(num(x)), ATAN=lambda x: math.atan(num(x)),
    ATAN2=lambda y, x: math.atan2(num(y), num(x)), DEGREES=lambda x: math.degrees(num(x)),
    RADIANS=lambda x: math.radians(num(x)), RAND=random.random, RANDBETWEEN=lambda a, b: random.randint(int(a), int(b)),
    COUNTBLANK=lambda r: sum(1 for x in flat([r]) if x in (None, "")),
    MODE=lambda *a: statistics.mode(nums(a)),
    LARGE=lambda r, k: sorted(nums([r]), reverse=True)[int(k) - 1], SMALL=lambda r, k: sorted(nums([r]))[int(k) - 1],
    RANK=lambda x, r, o=0: 1 + sum(1 for y in nums([r]) if (y < x if o else y > x)),
    STDEV=lambda *a: math.sqrt(_var(a, 0)), STDEVP=lambda *a: math.sqrt(_var(a, 1)),
    VAR=lambda *a: _var(a, 0), VARP=lambda *a: _var(a, 1),
    AVERAGEIF=lambda r, c, a=None: (lambda v: sum(v) / len(v))(
        [y for x, y in zip(r, r if a is None else a) if crit(c)(x) and isnum(y)]),
    SUMIFS=lambda s, *a: sum(s[i] for i in _idx(a) if isnum(s[i])), COUNTIFS=lambda *a: len(_idx(a)),
    AVERAGEIFS=lambda s, *a: (lambda v: sum(v) / len(v))([s[i] for i in _idx(a) if isnum(s[i])]),
    PROPER=lambda s: fmt(s).title(), TRIM=lambda s: " ".join(fmt(s).split()),
    MID=lambda s, i, n: fmt(s)[int(i) - 1:int(i) - 1 + int(n)],
    FIND=lambda t, s, st=1: fmt(s).index(fmt(t), int(st) - 1) + 1,
    SEARCH=lambda t, s, st=1: fmt(s).lower().index(fmt(t).lower(), int(st) - 1) + 1,
    SUBSTITUTE=_substitute, REPT=_rept,
    EXACT=lambda a, b: fmt(a) == fmt(b), VALUE=lambda s: num(s), TEXT=TEXT,
    TEXTJOIN=lambda d, ig, *a: fmt(d).join(fmt(x) for x in flat(a) if not (ig and x in (None, ""))),
    VLOOKUP=VLOOKUP, HLOOKUP=HLOOKUP, INDEX=INDEX, MATCH=lambda v, r, t=1: _find(v, list(r), bool(t)) + 1,
    ROWS=lambda r: getattr(r, "nr", 1), COLUMNS=lambda r: getattr(r, "nc", 1),
    TODAY=lambda: Dt(int(serial(datetime.datetime.now()))), NOW=lambda: Dt(serial(datetime.datetime.now())),
    DATE=DATE, YEAR=lambda x: todate(x).year, MONTH=lambda x: todate(x).month, DAY=lambda x: todate(x).day,
    WEEKDAY=lambda x: (todate(x).weekday() + 1) % 7 + 1, DAYS=lambda e, s: num(e) - num(s),
)

def eval_ast(node, env):
    if isinstance(node, ast.Expression):
        return eval_ast(node.body, env)
    if isinstance(node, ast.Constant):
        return node.value
    if isinstance(node, ast.Name):
        if node.id in env:
            return env[node.id]
        raise Err("#NAME?")
    if isinstance(node, ast.UnaryOp):
        v = eval_ast(node.operand, env)
        if isinstance(node.op, ast.UAdd): return +num(v)
        if isinstance(node.op, ast.USub): return -num(v)
        raise Err("#SYNTAX?")
    if isinstance(node, ast.BinOp):
        l = eval_ast(node.left, env)
        r = eval_ast(node.right, env)
        if isinstance(node.op, ast.BitAnd): return fmt(l) + fmt(r)
        if isinstance(node.op, ast.Add): return num(l) + num(r)
        if isinstance(node.op, ast.Sub): return num(l) - num(r)
        if isinstance(node.op, ast.Mult): return num(l) * num(r)
        if isinstance(node.op, ast.Div): return num(l) / num(r)
        if isinstance(node.op, ast.Pow): return _power(l, r)
        raise Err("#SYNTAX?")
    if isinstance(node, ast.Compare):
        l = eval_ast(node.left, env)
        for op, comp in zip(node.ops, node.comparators):
            r = eval_ast(comp, env)
            if isinstance(op, ast.Eq): ok = (l == r) if not (isinstance(l, str) and isinstance(r, str)) else (l.lower() == r.lower())
            elif isinstance(op, ast.NotEq): ok = (l != r) if not (isinstance(l, str) and isinstance(r, str)) else (l.lower() != r.lower())
            elif isinstance(op, ast.Lt): ok = l < r
            elif isinstance(op, ast.LtE): ok = l <= r
            elif isinstance(op, ast.Gt): ok = l > r
            elif isinstance(op, ast.GtE): ok = l >= r
            else: raise Err("#SYNTAX?")
            if not ok: return False
            l = r
        return True
    if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and not node.keywords:
        fn_name = node.func.id
        if fn_name == "IF":
            if not 1 <= len(node.args) <= 3: raise Err("#VALUE!")
            cond = eval_ast(node.args[0], env)
            if cond:
                return eval_ast(node.args[1], env) if len(node.args) >= 2 else True
            return eval_ast(node.args[2], env) if len(node.args) >= 3 else False
        if fn_name == "IFERROR":
            if len(node.args) != 2: raise Err("#VALUE!")
            try: return eval_ast(node.args[0], env)
            except Exception: return eval_ast(node.args[1], env)
        if fn_name == "ISERROR":
            if len(node.args) != 1: raise Err("#VALUE!")
            try: eval_ast(node.args[0], env); return False
            except Exception: return True
        fn = env.get(fn_name)
        if not callable(fn): raise Err("#NAME?")
        args = [eval_ast(a, env) for a in node.args]
        return fn(*args)
    raise Err("#SYNTAX?")

def ref(a):
    m = re.fullmatch(r"([A-Z]+)(\d+)", a); c = 0
    for ch in m.group(1): c = c * 26 + ord(ch) - 64
    return int(m.group(2)) - 1, c - 1

class Sheet:
    def __init__(s):
        s.raw = {}
        s.style = {}
        s.cache = {}
        s.stack = set()

    def value(s, k):
        if k in s.cache: return s.cache[k]
        if k in s.stack: raise Err("#REF!")
        s.stack.add(k)
        try: v = s.compute(s.raw.get(k, ""))
        except Err as e: v = e
        except ZeroDivisionError: v = Err("#DIV/0!")
        except NameError: v = Err("#NAME?")
        except SyntaxError: v = Err("#SYNTAX?")
        except (ValueError, OverflowError): v = Err("#NUM!")
        except Exception: v = Err("#VALUE!")
        finally: s.stack.discard(k)
        s.cache[k] = v
        return v

    def compute(s, t):
        if t == "": return None
        if t.startswith("'"): return t[1:]
        
        f_str = t[1:] if t.startswith("=") else t
        if re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?", t.strip(), re.I): return float(t)
        
        stripped = t.strip().upper()
        is_func_call = any(stripped.startswith(k + "(") for k in F.keys())
        
        if is_func_call or t.startswith("=") or (AUTO.fullmatch(t) and re.search(r"[-+*/^%A-Za-z]", t)) or calc_like(t):
            try:
                body = re.split(r'("[^"]*")', f_str)
                opn = sum(x.count("(") - x.count(")") for k, x in enumerate(body) if k % 2 == 0)
                if opn > 0: f_str += ")" * opn          # 엑셀처럼 닫는 괄호 자동 완성
                return s.evalf(f_str)
            except Exception:
                if is_func_call or t.startswith("="):
                    raise
                return t
        return t

    def evalf(s, f):
        def C(a):
            v = s.value(ref(a))
            if isinstance(v, Err): raise v
            return 0 if v is None else v
        def R(a, b):
            (r1, c1), (r2, c2) = ref(a), ref(b)
            if (abs(r2 - r1) + 1) * (abs(c2 - c1) + 1) > 50000: raise Err("#REF!")
            out = Rng(); out.nr = abs(r2 - r1) + 1; out.nc = abs(c2 - c1) + 1
            for r in range(min(r1, r2), max(r1, r2) + 1):
                for c in range(min(c1, c2), max(c1, c2) + 1):
                    v = s.value((r, c))
                    if isinstance(v, Err): raise v
                    out.append(v)
            return out
        out = []
        for i, p in enumerate(re.split(r'("[^"]*")', f)):
            if i % 2: out.append(p); continue
            p = p.upper()
            p = re.sub(r"\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)", r"R('\1\2','\3\4')", p)
            p = re.sub(r"(?<![A-Z0-9_.'])\$?([A-Z]{1,3})\$?(\d+)(?![\w('])", r"C('\1\2')", p)
            p = p.replace("<>", "!=")
            p = re.sub(r"(?<![<>!=])=(?!=)", "==", p).replace("^", "**").replace("%", "*0.01")
            out.append(p)
        expr = "".join(out)
        if "__" in expr: raise Err("#NAME?")
        tree = ast.parse(expr, mode="eval")
        r = eval_ast(tree, dict(F, C=C, R=R))
        if isinstance(r, list): raise Err("#VALUE!")
        if isinstance(r, complex): raise Err("#NUM!")
        return r

class Model(QAbstractTableModel):
    ROWS, COLS = 200, 26
    def __init__(s):
        super().__init__(); s.sh = Sheet(); s.hl = None; s.hl_color = QColor(0, 0, 0, 0)
        s.undo_st, s.redo_st = [], []
    def _snap(s): return dict(s.sh.raw), {k: dict(v) for k, v in s.sh.style.items()}
    def push_undo(s):
        s.undo_st.append(s._snap()); del s.undo_st[:-100]; s.redo_st.clear()
    def _restore(s, snap):
        s.sh.raw, s.sh.style = snap; s.sh.cache.clear()
        s.dataChanged.emit(s.index(0, 0), s.index(s.ROWS - 1, s.COLS - 1))
    def undo(s):
        if s.undo_st: s.redo_st.append(s._snap()); s._restore(s.undo_st.pop())
    def redo(s):
        if s.redo_st: s.undo_st.append(s._snap()); s._restore(s.redo_st.pop())
    def rowCount(s, p=QModelIndex()): return s.ROWS
    def columnCount(s, p=QModelIndex()): return s.COLS
    def headerData(s, sec, o, role=Qt.ItemDataRole.DisplayRole):
        if role == Qt.ItemDataRole.DisplayRole:
            return col_name(sec) if o == Qt.Orientation.Horizontal else str(sec + 1)
    def data(s, i, role=Qt.ItemDataRole.DisplayRole):
        k = (i.row(), i.column())
        if role == Qt.ItemDataRole.DisplayRole:
            v = s.sh.value(k)
            if isinstance(v, Err): return v.code
            return format_display(v, s.sh.style.get(k, {}).get("fmt", ""))
        if role == Qt.ItemDataRole.EditRole: return s.sh.raw.get(k, "")
        if role == Qt.ItemDataRole.BackgroundRole:
            if s.hl:
                r0, c0, r1, c1 = s.hl
                if r0 <= k[0] <= r1 and c0 <= k[1] <= c1: return QBrush(s.hl_color)
            if k in s.sh.style and "bg" in s.sh.style[k]:
                return QBrush(QColor(s.sh.style[k]["bg"]))
        if role == Qt.ItemDataRole.ForegroundRole:
            if k in s.sh.style and "fg" in s.sh.style[k]:
                return QBrush(QColor(s.sh.style[k]["fg"]))
        if role == Qt.ItemDataRole.TextAlignmentRole:
            a = Qt.AlignmentFlag.AlignRight if isnum(s.sh.value(k)) else Qt.AlignmentFlag.AlignLeft
            return (a | Qt.AlignmentFlag.AlignVCenter).value
    def flags(s, i):
        return Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEditable
    def setData(s, i, v, role=Qt.ItemDataRole.EditRole):
        if role != Qt.ItemDataRole.EditRole: return False
        s.put({(i.row(), i.column()): str(v)}); return True
    def put(s, d):
        if any((str(v).strip() == "" and k in s.sh.raw) or (str(v).strip() != "" and s.sh.raw.get(k) != str(v))
               for k, v in d.items()):
            s.push_undo()
        for k, v in d.items():
            if str(v).strip() == "": s.sh.raw.pop(k, None)
            else: s.sh.raw[k] = str(v)
        s.sh.cache.clear()
        s.dataChanged.emit(s.index(0, 0), s.index(s.ROWS - 1, s.COLS - 1))
    def set_cell_style(s, keys, bg=None, fg=None, fmt_str=None):
        s.push_undo()
        for k in keys:
            if k not in s.sh.style: s.sh.style[k] = {}
            if bg is not None: s.sh.style[k]["bg"] = bg
            if fg is not None: s.sh.style[k]["fg"] = fg
            if fmt_str is not None:
                if fmt_str == "": s.sh.style[k].pop("fmt", None)
                else: s.sh.style[k]["fmt"] = fmt_str
                if not s.sh.style[k]: s.sh.style.pop(k, None)
        s.dataChanged.emit(s.index(0, 0), s.index(s.ROWS - 1, s.COLS - 1))
    def reset_cell_style(s, keys):
        s.push_undo()
        for k in keys:
            if k in s.sh.style:
                s.sh.style[k].pop("bg", None)
                s.sh.style[k].pop("fg", None)
                if not s.sh.style[k]:
                    s.sh.style.pop(k, None)
        s.dataChanged.emit(s.index(0, 0), s.index(s.ROWS - 1, s.COLS - 1))
    def reset_data(s, d, styles=None):
        s.undo_st.clear(); s.redo_st.clear()
        s.beginResetModel()
        s.sh.raw = dict(d)
        s.sh.style = dict(styles or {})
        s.sh.cache.clear()
        s.endResetModel()

OPS = "=(,+-*/^<>&;:"

def attach_formula_completer(ed):
    from PySide6.QtCore import QObject
    comp = QCompleter(sorted(k for k in F.keys() if k not in ("TRUE", "FALSE")), ed)
    comp.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
    comp.setWidget(ed)
    comp.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)

    def _on_edit(text):
        pos = ed.cursorPosition()
        head = text[:pos]
        if head.startswith("'") or head.count('"') % 2 == 1:
            if comp.popup().isVisible(): comp.popup().hide()
            return
        m = re.search(r"([A-Za-z]+)$", head)
        if m and (len(m.group(1)) >= 2 or (head.startswith("=") and len(m.group(1)) >= 1)):
            comp.setCompletionPrefix(m.group(1).upper())
            if comp.completionCount() > 0:
                cr = ed.cursorRect()
                cr.setWidth(max(180, comp.popup().sizeHintForColumn(0) + 28))
                comp.complete(cr)
                return
        if comp.popup().isVisible():
            comp.popup().hide()

    def _insert(fn_name):
        text = ed.text()
        pos = ed.cursorPosition()
        head = text[:pos]
        m = re.search(r"([A-Za-z]+)$", head)
        start = m.start(1) if m else pos
        ed.setText(text[:start] + fn_name + "(" + text[pos:])
        ed.setCursorPosition(start + len(fn_name) + 1)

    class _KeyFilter(QObject):
        def eventFilter(self, obj, ev):
            if ev.type() == QEvent.Type.KeyPress and comp.popup().isVisible():
                if ev.key() in (Qt.Key.Key_Tab, Qt.Key.Key_Return, Qt.Key.Key_Enter):
                    idx = comp.popup().currentIndex()
                    fn = idx.data() if idx.isValid() else comp.currentCompletion()
                    if fn:
                        _insert(fn)
                        comp.popup().hide()
                        return True
            return False

    kf = _KeyFilter(ed)
    ed.installEventFilter(kf)
    comp.activated.connect(_insert)
    ed.textEdited.connect(_on_edit)
    ed._formula_comp = comp
    ed._formula_kf = kf
    ed._formula_insert = _insert
    return comp

class Deleg(QStyledItemDelegate):
    def createEditor(s, parent, option, index):
        ed = super().createEditor(parent, option, index)
        if isinstance(ed, QLineEdit):
            attach_formula_completer(ed)
        return ed

    def eventFilter(s, ed, ev):
        comp = getattr(ed, "_formula_comp", None)
        if comp and comp.popup().isVisible():
            if ev.type() == QEvent.Type.FocusOut and QApplication.focusWidget() is comp.popup():
                return False
            if ev.type() == QEvent.Type.KeyPress:
                if ev.key() in (Qt.Key.Key_Tab, Qt.Key.Key_Return, Qt.Key.Key_Enter):
                    idx = comp.popup().currentIndex()
                    fn = idx.data() if idx.isValid() else comp.currentCompletion()
                    if fn:
                        ed._formula_insert(fn)
                        comp.popup().hide()
                        return True
                if ev.key() in (Qt.Key.Key_Up, Qt.Key.Key_Down):
                    QApplication.sendEvent(comp.popup(), ev)
                    return True
                if ev.key() == Qt.Key.Key_Escape:
                    comp.popup().hide()
                    return True
        if ev.type() == QEvent.Type.FocusOut:
            v = s.parent()
            if QApplication.focusWidget() is v and v._ref_ctx(ed) is not None: return False
        if ev.type() == QEvent.Type.KeyPress and ev.key() == Qt.Key.Key_F4:
            if isinstance(ed, QLineEdit):
                t, p = ed.text(), ed.cursorPosition()
                nt, np = toggle_f4_ref(t, p)
                ed.setText(nt)
                ed.setCursorPosition(np)
                return True
        return super().eventFilter(ed, ev)

class Table(QTableView):
    formula_bar = None

    def __init__(s):
        super().__init__()
        s._drag = s._prev = s._last = None
        s._fill_drag = None
        s._clip = None          # 내부 복사 정보 (수식 원본)
        s._dg = Deleg(s); s.setItemDelegate(s._dg)
        QApplication.instance().focusChanged.connect(s._focus)
        s.setMouseTracking(True)
        s.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        s.customContextMenuRequested.connect(s.show_context_menu)

    def show_context_menu(s, pos):
        menu = QMenu(s)
        can = bool(QApplication.clipboard().text()) or s._clip is not None
        a_p = menu.addAction(tr("paste"))
        a_pv = menu.addAction(tr("paste_val"))
        a_pt = menu.addAction(tr("paste_tr"))
        for a in (a_p, a_pv, a_pt): a.setEnabled(can)
        menu.addSeparator()
        fmt_menu = menu.addMenu(tr("num_fmt"))
        fmt_actions = {}
        for f_code, f_key in CELL_FORMATS:
            fmt_actions[fmt_menu.addAction(tr(f_key))] = f_code
        menu.addSeparator()
        a_bg = menu.addAction(tr("cell_bg_btn"))
        a_fg = menu.addAction(tr("cell_fg_btn"))
        a_rst = menu.addAction(tr("cell_color_reset"))
        action = menu.exec(s.viewport().mapToGlobal(pos))
        
        if action is None: return
        if action == a_p: s.paste("formula"); return
        if action == a_pv: s.paste("values"); return
        if action == a_pt: s.paste("transpose"); return
        main_win = s.window()
        if action in fmt_actions and hasattr(main_win, "apply_cell_format"):
            main_win.apply_cell_format(fmt_actions[action])
            return
        if action == a_bg and hasattr(main_win, "change_cell_bg"): main_win.change_cell_bg()
        elif action == a_fg and hasattr(main_win, "change_cell_fg"): main_win.change_cell_fg()
        elif action == a_rst and hasattr(main_win, "reset_cell_color"): main_win.reset_cell_color()

    def _focus(s, old, new):
        if new is s and old is not None:
            s._prev = old; QTimer.singleShot(0, s._clr)
    def _clr(s): s._prev = None

    def _ok(s, w):
        return isinstance(w, QLineEdit) and (w is s.formula_bar or w.parent() is s.viewport())

    def _ref_ctx(s, w):
        try: t, p = w.text(), w.cursorPosition()
        except RuntimeError: return None
        # 방금 클릭/드래그로 넣은 참조가 있으면 그 자리를 다른 셀로 교체
        L = s._last
        if L and L[0] is w and L[3] == t and p == L[1] + L[2]: return L[1], L[2]
        if t == "": return p, 0
        h = t[:p]
        if not (t.startswith("=") or is_formula(t) or calc_like(h)): return None
        h = h.rstrip()
        if not h: return (p, 0) if t.startswith("=") else None
        if h[-1] in OPS and h.count('"') % 2 == 0: return p, 0
        return None

    def _set_ref(s, w, a, b, st, n):
        if w.text()[:st].rstrip().endswith(":"): a = b      # 'SUM(B4:' 뒤에는 끝 셀 하나만
        r0, r1 = sorted((a[0], b[0])); c0, c1 = sorted((a[1], b[1]))
        tl = f"{col_name(c0)}{r0 + 1}"
        r = tl if (r0, c0) == (r1, c1) else f"{tl}:{col_name(c1)}{r1 + 1}"
        t = w.text(); t = t[:st] + r + t[st + n:]
        w.setText(t); w.setCursorPosition(st + len(r))
        s._last = (w, st, len(r), t, a)
        s.model().hl = (r0, c0, r1, c1); s.viewport().update()

    def _clear_hl(s):
        if s.model() and s.model().hl: s.model().hl = None; s.viewport().update()

    def _ref_press(s, e):
        w, s._prev = s._prev, None
        i = s.indexAt(e.position().toPoint())
        if w is None or not i.isValid() or e.button() != Qt.MouseButton.LeftButton or not s._ok(w): return False
        c = s._ref_ctx(w)
        if c is None: return False
        st, n = c; b = (i.row(), i.column()); a = b; L = s._last
        if n and L and L[0] is w and e.modifiers() & Qt.KeyboardModifier.ShiftModifier: a = L[4]
        s._set_ref(w, a, b, st, n); s._drag = (w, a, st)
        w.setFocus(); return True

    def get_selection_bounds(s):
        indexes = s.selectedIndexes()
        if not indexes:
            cur = s.currentIndex()
            if cur.isValid():
                return cur.row(), cur.column(), cur.row(), cur.column()
            return None
        r_min = min(idx.row() for idx in indexes)
        r_max = max(idx.row() for idx in indexes)
        c_min = min(idx.column() for idx in indexes)
        c_max = max(idx.column() for idx in indexes)
        return r_min, c_min, r_max, c_max

    def mousePressEvent(s, e):
        if s._ref_press(e): return
        pos = e.position().toPoint()
        i = s.indexAt(pos)
        if i.isValid() and e.button() == Qt.MouseButton.LeftButton:
            bounds = s.get_selection_bounds()
            if bounds:
                r_min, c_min, r_max, c_max = bounds
                br_rect = s.visualRect(s.model().index(r_max, c_max))
                if abs(pos.x() - br_rect.right()) <= 6 and abs(pos.y() - br_rect.bottom()) <= 6:
                    s._fill_drag = (r_min, c_min, r_max, c_max)
                    return
            
        super().mousePressEvent(e)

    def mouseMoveEvent(s, e):
        if s._drag:
            w, a, st = s._drag; i = s.indexAt(e.position().toPoint())
            if i.isValid(): s._set_ref(w, a, (i.row(), i.column()), st, s._last[2])
            return
        
        pos = e.position().toPoint()
        i = s.indexAt(pos)
        if i.isValid():
            br_rect = s.visualRect(i)
            if abs(pos.x() - br_rect.right()) <= 6 and abs(pos.y() - br_rect.bottom()) <= 6:
                s.setCursor(Qt.CursorShape.CrossCursor)
            else:
                s.unsetCursor()
                
            if s._fill_drag and e.buttons() == Qt.MouseButton.LeftButton:
                r_min, c_min, r_max, c_max = s._fill_drag
                tr, tc = i.row(), i.column()
                s.model().hl = (min(r_min, tr), min(c_min, tc), max(r_max, tr), max(c_max, tc))
                s.viewport().update()
                return

        super().mouseMoveEvent(e)

    def mouseReleaseEvent(s, e):
        s.unsetCursor()
        if s._drag: w = s._drag[0]; s._drag = None; w.setFocus(); return
        
        pos = e.position().toPoint()
        i = s.indexAt(pos)
        
        if s._fill_drag and i.isValid():
            r_min, c_min, r_max, c_max = s._fill_drag
            tr, tc = i.row(), i.column()
            s._fill_drag = None
            s._clear_hl()
            s.perform_fill(r_min, c_min, r_max, c_max, tr, tc)
            return
            
        super().mouseReleaseEvent(e)

    def get_fill_sequence_1d(s, src_vals, source_start_pos, target_start_pos, target_end_pos, is_vertical=True):
        n = len(src_vals)
        if n == 0: return []
            
        numeric_vals = []
        all_numeric = True
        for v in src_vals:
            try:
                if v is None or str(v).strip() == "" or str(v).startswith("="):
                    all_numeric = False
                    break
                numeric_vals.append(float(v))
            except (ValueError, TypeError):
                all_numeric = False
                break
                
        if all_numeric and n >= 2:
            diffs = [numeric_vals[i+1] - numeric_vals[i] for i in range(n-1)]
            base_d = diffs[0]
            is_arithmetic = all(abs(d - base_d) < 1e-9 for d in diffs)
            if is_arithmetic:
                out = []
                for pos in range(target_start_pos, target_end_pos + 1):
                    offset = pos - source_start_pos
                    val = numeric_vals[0] + offset * base_d
                    if abs(val - round(val)) < 1e-9:
                        out.append(str(int(round(val))))
                    else:
                        out.append(str(val))
                return out

        all_formulas = all(str(v).startswith("=") for v in src_vals)
        if all_formulas:
            out = []
            for pos in range(target_start_pos, target_end_pos + 1):
                offset = pos - source_start_pos
                src_idx = (offset % n + n) % n
                formula = src_vals[src_idx]
                dr = offset if is_vertical else 0
                dc = 0 if is_vertical else offset
                out.append(shift_formula(formula, dr, dc))
            return out

        out = []
        for pos in range(target_start_pos, target_end_pos + 1):
            offset = pos - source_start_pos
            src_idx = (offset % n + n) % n
            out.append(src_vals[src_idx])
        return out

    def perform_fill(s, r_min, c_min, r_max, c_max, tr, tc):
        raw = s.model().sh.raw
        updates = {}
        
        d_row = tr - r_max if tr > r_max else (tr - r_min if tr < r_min else 0)
        d_col = tc - c_max if tc > c_max else (tc - c_min if tc < c_min else 0)
        
        if abs(d_row) >= abs(d_col) and d_row != 0:
            target_r_min = min(r_min, tr)
            target_r_max = max(r_max, tr)
            for c in range(c_min, c_max + 1):
                src_vals = [raw.get((r, c), "") for r in range(r_min, r_max + 1)]
                fill_vals = s.get_fill_sequence_1d(src_vals, r_min, target_r_min, target_r_max, is_vertical=True)
                for idx, r in enumerate(range(target_r_min, target_r_max + 1)):
                    if idx < len(fill_vals):
                        v = fill_vals[idx]
                        if v != "": updates[(r, c)] = v
                        else: updates.pop((r, c), None)
                            
        elif abs(d_col) > abs(d_row) and d_col != 0:
            target_c_min = min(c_min, tc)
            target_c_max = max(c_max, tc)
            for r in range(r_min, r_max + 1):
                src_vals = [raw.get((r, c), "") for c in range(c_min, c_max + 1)]
                fill_vals = s.get_fill_sequence_1d(src_vals, c_min, target_c_min, target_c_max, is_vertical=False)
                for idx, c in enumerate(range(target_c_min, target_c_max + 1)):
                    if idx < len(fill_vals):
                        v = fill_vals[idx]
                        if v != "": updates[(r, c)] = v
                        else: updates.pop((r, c), None)
                            
        if updates:
            s.model().put(updates)

    def mouseDoubleClickEvent(s, e):
        if not s._ref_press(e): super().mouseDoubleClickEvent(e)

    def closeEditor(s, ed, hint):
        s._clear_hl(); s._last = None; super().closeEditor(ed, hint)
        if hint == QStyledItemDelegate.EndEditHint.SubmitModelCache:
            cur = s.currentIndex()
            if cur.isValid() and cur.row() + 1 < s.model().rowCount():
                s.setCurrentIndex(s.model().index(cur.row() + 1, cur.column()))

    def keyPressEvent(s, e):
        if e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if s.state() != QTableView.State.EditingState:
                cur = s.currentIndex()
                if cur.isValid() and cur.row() + 1 < s.model().rowCount():
                    s.setCurrentIndex(s.model().index(cur.row() + 1, cur.column()))
                e.accept()
                return
        if e.matches(QKeySequence.StandardKey.Copy): s.copy_sel()
        elif e.matches(QKeySequence.StandardKey.Cut):
            s.copy_sel()
            if s._clip: s._clip["cut"] = True
            s.model().put({(i.row(), i.column()): "" for i in s.selectedIndexes()})
        elif e.matches(QKeySequence.StandardKey.Undo): s.model().undo()
        elif e.matches(QKeySequence.StandardKey.Redo): s.model().redo()
        elif e.matches(QKeySequence.StandardKey.Paste): s.paste()
        elif e.key() == Qt.Key.Key_Delete:
            s.model().put({(i.row(), i.column()): "" for i in s.selectedIndexes()})
        elif e.key() == Qt.Key.Key_Backspace and s.state() != QTableView.State.EditingState:
            cur = s.currentIndex()
            if cur.isValid():
                s.model().put({(cur.row(), cur.column()): ""})
                s.edit(cur)
                e.accept()
                return
        else: super().keyPressEvent(e)

    def copy_sel(s):
        idx = s.selectedIndexes()
        if not idx: return
        r0, r1 = min(i.row() for i in idx), max(i.row() for i in idx)
        c0, c1 = min(i.column() for i in idx), max(i.column() for i in idx)
        sh = s.model().sh
        rows, cols = range(r0, r1 + 1), range(c0, c1 + 1)
        vals = [[sh.value((r, c)) for c in cols] for r in rows]
        # 외부(클립보드 텍스트)에는 함수가 아니라 계산된 숫자/값만 복사
        text = "\n".join("\t".join(fmt_full(v) for v in row) for row in vals)
        QApplication.clipboard().setText(text)
        # 앱 내부 붙여넣기용으로는 수식 원본을 따로 보관
        s._clip = dict(text=text, origin=(r0, c0),
                       raw=[[sh.raw.get((r, c), "") for c in cols] for r in rows],
                       vraw=[[val_to_raw(v) for v in row] for row in vals])

    def paste(s, mode="formula"):
        """mode: formula(내부=수식 복사) / values(값만) / transpose(행·열 바꿔서, 값)"""
        cb = QApplication.clipboard().text().replace("\r", "")
        c = s._clip
        internal = c is not None and cb == c["text"]       # 클립보드가 우리가 복사한 그대로일 때만 내부
        if internal:
            raw_g, val_g, org = c["raw"], c["vraw"], c["origin"]
        else:
            if not cb: return
            raw_g = [l.split("\t") for l in cb.rstrip("\n").split("\n")]
            w = max(len(r) for r in raw_g)
            raw_g = val_g = [r + [""] * (w - len(r)) for r in raw_g]
            org = None
        use_vals = mode != "formula"
        src = val_g if use_vals else raw_g
        if mode == "transpose": src = [list(r) for r in zip(*src)]
        moved = internal and c.get("cut")                  # 잘라내기 후 붙여넣기 = 이동: 참조 유지
        shift = internal and not use_vals and not moved     # 내부 수식 복사: 상대 참조 이동
        if internal: c["cut"] = False

        m = s.model(); sel = s.selectedIndexes(); cur = s.currentIndex()
        if sel: r0 = min(i.row() for i in sel); c0 = min(i.column() for i in sel)
        elif cur.isValid(): r0, c0 = cur.row(), cur.column()
        else: r0 = c0 = 0

        out = {}
        if len(src) == 1 and len(src[0]) == 1 and len(sel) > 1:
            for i in sel:
                v = src[0][0]
                if shift: v = shift_formula(v, i.row() - org[0], i.column() - org[1])
                out[(i.row(), i.column())] = v
        else:
            for r, row in enumerate(src):
                for cc, v in enumerate(row):
                    tr_, tc_ = r0 + r, c0 + cc
                    if tr_ >= m.ROWS or tc_ >= m.COLS: continue
                    if shift: v = shift_formula(v, r0 - org[0], c0 - org[1])
                    out[(tr_, tc_)] = v
        m.put(out)
        if out:                                            # 붙여넣은 영역 선택
            rr = [k[0] for k in out]; cs = [k[1] for k in out]
            s.selectionModel().select(QItemSelection(m.index(min(rr), min(cs)), m.index(max(rr), max(cs))),
                                      QItemSelectionModel.SelectionFlag.ClearAndSelect)

class Dlg(QDialog):
    def __init__(s, main):
        super().__init__(main); s.m = main; s.body = None
        s.orig_theme = main.theme; s.orig_lang = LANG; s._applied = False
        s.theme = main.theme
        s.colors = dict(main.colors); s.fonts = {k: list(v) for k, v in main.fonts.items()}
        s.shortcuts = dict(main.shortcuts)
        s.resize(540, 580); s.lay = QVBoxLayout(s); s.lay.setContentsMargins(12, 12, 12, 12); s.build()

    def reject(s):
        if not s._applied:
            if s.m.theme != s.orig_theme:
                s.m.theme = s.orig_theme
                s.m.colors = dict(make_colors(s.orig_theme))
                s.m.apply_style()
            if LANG != s.orig_lang:
                s.m.set_lang(s.orig_lang)
        super().reject()

    def build(s):
        cur_tab = s.tabs.currentIndex() if hasattr(s, "tabs") else 0
        if s.body: s.lay.removeWidget(s.body); s.body.deleteLater()
        s.body = QWidget(); s.lay.addWidget(s.body); s.setWindowTitle(tr("settings"))
        lay = QVBoxLayout(s.body); lay.setContentsMargins(0, 0, 0, 0); lay.setSpacing(10)

        s.tabs = QTabWidget()

        # Tab 1: General (Theme, Language, Config Import/Export)
        t_gen = QWidget(); g_lay = QVBoxLayout(t_gen); g_lay.setContentsMargins(10, 12, 10, 10); g_lay.setSpacing(12)
        gen_form = QFormLayout(); gen_form.setSpacing(10)
        s.theme_cb, s.lang_cb = QComboBox(), QComboBox()
        for k in THEMES:
            s.theme_cb.addItem(make_theme_icon(k), tr("default") if k == "default" else k, k)
        s.theme_cb.setCurrentIndex(s.theme_cb.findData(s.m.theme))
        for n, c in LANGS: s.lang_cb.addItem(n, c)
        s.lang_cb.setCurrentIndex(s.lang_cb.findData(LANG))
        s.theme_cb.currentIndexChanged.connect(s.on_theme); s.lang_cb.currentIndexChanged.connect(s.on_lang)
        gen_form.addRow(tr("theme"), s.theme_cb); gen_form.addRow(tr("lang"), s.lang_cb)
        g_lay.addLayout(gen_form)

        io_box = QGroupBox(tr("export_cfg") + " / " + tr("import_cfg"))
        io_bar = QHBoxLayout(io_box)
        b_exp = QPushButton(tr("export_cfg")); b_exp.clicked.connect(s.export_cfg)
        b_imp = QPushButton(tr("import_cfg")); b_imp.clicked.connect(s.import_cfg)
        io_bar.addWidget(b_exp); io_bar.addWidget(b_imp)
        g_lay.addWidget(io_box)
        g_lay.addStretch(1)
        s.tabs.addTab(t_gen, tr("tab_general"))

        # Tab 2: Colors (Grouped)
        t_col = QWidget(); c_lay = QVBoxLayout(t_col); c_lay.setContentsMargins(4, 4, 4, 4)
        sc = QScrollArea(); sc.setWidgetResizable(True)
        col_box = QWidget(); col_v = QVBoxLayout(col_box); col_v.setSpacing(10)
        s.btns = {}
        groups = [
            ("grp_window", ["window_bg", "window_text", "header_bg", "header_text", "grid"]),
            ("grp_table", ["cell_bg", "cell_text", "select_bg", "select_text"]),
            ("grp_controls", ["input_bg", "input_text", "button_bg", "button_text", "status_bg", "status_text"]),
        ]
        for g_key, keys in groups:
            gb = QGroupBox(tr(g_key))
            grid = QGridLayout(gb); grid.setSpacing(8)
            for idx, k in enumerate(keys):
                b = QPushButton(); b.clicked.connect(lambda _, k=k: s.pick(k)); s.btns[k] = b
                s.paint(k)
                lbl = QLabel(tr("c_" + k))
                r, col_pos = divmod(idx, 2)
                cell_lay = QHBoxLayout(); cell_lay.addWidget(lbl, 1); cell_lay.addWidget(b)
                w_cell = QWidget(); w_cell.setLayout(cell_lay)
                grid.addWidget(w_cell, r, col_pos)
            col_v.addWidget(gb)
        col_v.addStretch(1)
        sc.setWidget(col_box); c_lay.addWidget(sc)
        s.tabs.addTab(t_col, tr("tab_colors"))

        # Tab 3: Fonts
        t_fnt = QWidget(); f_lay = QVBoxLayout(t_fnt); f_lay.setContentsMargins(10, 12, 10, 10)
        f_form = QFormLayout(); f_form.setSpacing(10)
        for k in FONT_KEYS:
            fc = QFontComboBox(); fc.setCurrentFont(QFont(s.fonts[k][0]) if s.fonts[k][0] else QFont("맑은 고딕"))
            sp = QSpinBox(); sp.setRange(6, 48); sp.setValue(s.fonts[k][1])
            fc.currentFontChanged.connect(lambda f, k=k: s.fonts[k].__setitem__(0, f.family()))
            sp.valueChanged.connect(lambda v, k=k: s.fonts[k].__setitem__(1, v))
            row = QHBoxLayout(); row.addWidget(fc, 1); row.addWidget(sp); f_form.addRow(tr("f_" + k), row)
        f_lay.addLayout(f_form); f_lay.addStretch(1)
        s.tabs.addTab(t_fnt, tr("tab_fonts"))

        # Tab 4: Shortcuts
        t_sc = QWidget(); sc_lay = QVBoxLayout(t_sc); sc_lay.setContentsMargins(4, 4, 4, 4)
        sc_scroll = QScrollArea(); sc_scroll.setWidgetResizable(True)
        sc_box = QWidget(); sc_form = QFormLayout(sc_box); sc_form.setSpacing(8)
        s.sc_edits = {}
        for k in SHORTCUT_KEYS:
            ke = QKeySequenceEdit(QKeySequence(s.shortcuts.get(k, "")))
            ke.keySequenceChanged.connect(lambda seq, k=k: s.shortcuts.__setitem__(k, seq.toString()))
            b_clr = QPushButton("×"); b_clr.setFixedWidth(30); b_clr.setToolTip(tr("sc_clear"))
            b_clr.clicked.connect(lambda _, ke=ke, k=k: (ke.clear(), s.shortcuts.__setitem__(k, "")))
            row = QHBoxLayout(); row.addWidget(ke, 1); row.addWidget(b_clr)
            sc_form.addRow(tr("sc_" + k), row)
            s.sc_edits[k] = ke
        sc_scroll.setWidget(sc_box); sc_lay.addWidget(sc_scroll)
        s.tabs.addTab(t_sc, tr("tab_shortcuts"))

        s.tabs.setCurrentIndex(min(cur_tab, s.tabs.count() - 1))
        lay.addWidget(s.tabs, 1)

        bar = QHBoxLayout(); bar.setSpacing(8)
        b_rst = QPushButton(tr("reset")); b_rst.clicked.connect(s.reset)
        b_cls = QPushButton(tr("close")); b_cls.clicked.connect(s.reject)
        b_app = QPushButton(tr("apply")); b_app.setObjectName("primary"); b_app.clicked.connect(s.apply)
        bar.addWidget(b_rst); bar.addStretch(1); bar.addWidget(b_cls); bar.addWidget(b_app)
        lay.addLayout(bar)

    def export_cfg(s):
        cfg = dict(lang=LANG, theme=s.theme, colors=s.colors, fonts=s.fonts, shortcuts=s.shortcuts)
        p, _ = QFileDialog.getSaveFileName(s, tr("export_cfg"), "xcalcbox_config.json", "JSON (*.json)")
        if p:
            Path(p).write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")

    def import_cfg(s):
        p, _ = QFileDialog.getOpenFileName(s, tr("import_cfg"), "", "JSON (*.json)")
        if p:
            try:
                cfg = json.loads(Path(p).read_text(encoding="utf-8"))
                if not isinstance(cfg, dict):
                    raise ValueError("Invalid config format")
                raw_theme = THEME_ALIASES.get(cfg.get("theme"), cfg.get("theme"))
                if raw_theme in THEMES:
                    s.theme = raw_theme
                raw_colors = cfg.get("colors")
                if isinstance(raw_colors, dict):
                    for k in COLOR_KEYS:
                        v = raw_colors.get(k)
                        if isinstance(v, str) and QColor(v).isValid():
                            s.colors[k] = v
                raw_fonts = cfg.get("fonts")
                if isinstance(raw_fonts, dict):
                    for k in FONT_KEYS:
                        v = raw_fonts.get(k)
                        if isinstance(v, (list, tuple)) and len(v) == 2 and isinstance(v[0], str):
                            try:
                                sz = max(6, min(48, int(v[1])))
                                s.fonts[k] = [v[0], sz]
                            except (TypeError, ValueError):
                                pass
                raw_sc = cfg.get("shortcuts")
                if isinstance(raw_sc, dict):
                    for k in SHORTCUT_KEYS:
                        if isinstance(raw_sc.get(k), str):
                            s.shortcuts[k] = raw_sc[k]
                valid_langs = {c for _, c in LANGS}
                if cfg.get("lang") in valid_langs:
                    global LANG
                    LANG = cfg["lang"]
                s.build()
            except Exception as e:
                QMessageBox.warning(s, "Error", f"Failed to load settings: {e}")

    def on_theme(s, i):
        s.theme = s.theme_cb.itemData(i)
        s.colors = make_colors(s.theme)
        s.m.theme = s.theme; s.m.colors = dict(s.colors); s.m.apply_style()
        for k in COLOR_KEYS: s.paint(k)
    def on_lang(s, i):
        global LANG
        LANG = s.lang_cb.itemData(i); s.m.retr(); QTimer.singleShot(0, s.build)

    def paint(s, k):
        c = s.colors[k]; s.btns[k].setText(c)
        s.btns[k].setStyleSheet(f"QPushButton{{background:{c};color:{contrast(c)};}}")
    def pick(s, k):
        c = QColorDialog.getColor(QColor(s.colors[k]), s, tr("c_" + k))
        if c.isValid(): s.colors[k] = c.name(); s.paint(k)
    def reset(s):
        s.colors = make_colors(s.theme)
        s.fonts = {k: list(v) for k, v in DEF_FONTS.items()}
        s.shortcuts = dict(DEF_SHORTCUTS)
        s.build()
    def apply(s):
        s._applied = True
        s.m.theme = s.theme
        s.m.colors = dict(s.colors); s.m.fonts = {k: list(v) for k, v in s.fonts.items()}
        s.m.shortcuts = dict(s.shortcuts)
        s.m.apply_shortcuts(); s.m.apply_style(); s.m.retr(); s.m.save()
        s.accept()

class FindReplaceDlg(QDialog):
    def __init__(s, main, show_replace=False):
        super().__init__(main)
        s.m = main
        s.setWindowTitle(tr("find_replace"))
        s.resize(380, 170)
        lay = QVBoxLayout(s)
        form = QFormLayout()
        s.find_ed = QLineEdit()
        s.rep_ed = QLineEdit()
        s.case_cb = QCheckBox(tr("match_case"))
        form.addRow(tr("find_lbl"), s.find_ed)
        form.addRow(tr("replace_lbl"), s.rep_ed)
        form.addRow("", s.case_cb)
        lay.addLayout(form)
        bar = QHBoxLayout()
        b_fn = QPushButton(tr("find_next")); b_fn.clicked.connect(s.find_next)
        b_ro = QPushButton(tr("replace_one")); b_ro.clicked.connect(s.replace_one)
        b_ra = QPushButton(tr("replace_all")); b_ra.clicked.connect(s.replace_all)
        b_cl = QPushButton(tr("close")); b_cl.clicked.connect(s.close)
        for b in (b_fn, b_ro, b_ra, b_cl): bar.addWidget(b)
        lay.addLayout(bar)
        s.find_ed.returnPressed.connect(s.find_next)
        s.find_ed.setFocus()

    def _matches(s, text, query):
        if not query: return False
        return (query in text) if s.case_cb.isChecked() else (query.lower() in text.lower())

    def find_next(s):
        q = s.find_ed.text()
        if not q: return False
        cur = s.m.table.currentIndex()
        start_r = cur.row() if cur.isValid() else 0
        start_c = (cur.column() + 1) if cur.isValid() else 0
        total = Model.ROWS * Model.COLS
        start_pos = start_r * Model.COLS + start_c
        raw = s.m.model.sh.raw
        for offset in range(total):
            pos = (start_pos + offset) % total
            r, c = divmod(pos, Model.COLS)
            txt = raw.get((r, c), "")
            disp = fmt(s.m.model.sh.value((r, c))) if txt else ""
            if s._matches(txt, q) or s._matches(disp, q):
                idx = s.m.model.index(r, c)
                s.m.table.setCurrentIndex(idx)
                s.m.table.scrollTo(idx)
                return True
        QMessageBox.information(s, tr("find_replace"), tr("not_found"))
        return False

    def _replace_str(s, src, q, rep):
        if s.case_cb.isChecked():
            return src.replace(q, rep)
        return re.sub(re.escape(q), lambda _: rep, src, flags=re.IGNORECASE)

    def replace_one(s):
        q = s.find_ed.text()
        if not q: return
        cur = s.m.table.currentIndex()
        if cur.isValid():
            k = (cur.row(), cur.column())
            txt = s.m.model.sh.raw.get(k, "")
            if s._matches(txt, q):
                s.m.model.put({k: s._replace_str(txt, q, s.rep_ed.text())})
        s.find_next()

    def replace_all(s):
        q = s.find_ed.text()
        if not q: return
        rep = s.rep_ed.text()
        updates = {}
        for k, txt in list(s.m.model.sh.raw.items()):
            if s._matches(txt, q):
                updates[k] = s._replace_str(txt, q, rep)
        if updates:
            s.m.model.put(updates)
        QMessageBox.information(s, tr("find_replace"), tr("replaced_n").format(n=len(updates)))

class Main(QMainWindow):
    def __init__(s):
        global LANG
        super().__init__()
        s.current_memo_index = 0
        s.last_bg_color = "#ffffcc"
        s.last_fg_color = "#000000"
        s.st = QSettings(str(get_app_data_dir() / "settings.ini"), QSettings.Format.IniFormat)
        try: cfg = json.loads(s.st.value("cfg", "{}") or "{}")
        except ValueError: cfg = {}
        LANG = cfg.get("lang", "ko")
        raw_theme = THEME_ALIASES.get(cfg.get("theme", "default"), cfg.get("theme", "default"))
        s.theme = raw_theme if raw_theme in THEMES else "default"
        s.colors = {**make_colors(s.theme), **cfg.get("colors", {})}
        s.fonts = {**{k: list(v) for k, v in DEF_FONTS.items()}, **cfg.get("fonts", {})}
        s.shortcuts = {**DEF_SHORTCUTS, **{k: v for k, v in cfg.get("shortcuts", {}).items()
                                           if k in DEF_SHORTCUTS and isinstance(v, str)}}
        s.last_bg_color = cfg.get("last_bg", "#ffffcc") if QColor(cfg.get("last_bg", "")).isValid() else "#ffffcc"
        s.last_fg_color = cfg.get("last_fg", "#000000") if QColor(cfg.get("last_fg", "")).isValid() else "#000000"

        s.model = Model(); s.table = Table(); s.table.setModel(s.model)
        s.table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        s.table.horizontalHeader().sectionDoubleClicked.connect(s.table.resizeColumnToContents)
        s.setAcceptDrops(True)

        s.b_cell_bg = QToolButton()
        s.b_cell_bg.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        s.b_cell_bg.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        s.b_cell_bg.setMenu(s.create_color_menu(True))
        s.b_cell_bg.clicked.connect(s.apply_last_cell_bg)
        
        s.b_cell_fg = QToolButton()
        s.b_cell_fg.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        s.b_cell_fg.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        s.b_cell_fg.setMenu(s.create_color_menu(False))
        s.b_cell_fg.clicked.connect(s.apply_last_cell_fg)

        s.fmt_cb = QComboBox()
        s.fmt_cb.currentIndexChanged.connect(s.on_format_combo_changed)

        s.b_memo_toggle = QPushButton(); s.b_memo_toggle.clicked.connect(s.toggle_memo)

        s.name = QLabel(); s.name.setObjectName("cell_badge"); s.name.setFixedWidth(64)
        s.name.setAlignment(Qt.AlignmentFlag.AlignCenter)
        s.fx_lbl = QLabel("fx"); s.fx_lbl.setObjectName("fx_label")
        s.formula = QLineEdit(); s.formula.setObjectName("formula")
        s.formula.returnPressed.connect(lambda: s.commit(False))
        s.formula.installEventFilter(s)
        s.comp = attach_formula_completer(s.formula)
        s.b_fill = QPushButton(); s.b_fill.clicked.connect(lambda: s.commit(True))
        
        # Row 1: Excel-style format toolbar
        tb = QHBoxLayout()
        tb.setContentsMargins(8, 5, 8, 3)
        tb.setSpacing(6)
        for w in (s.fmt_cb, s.b_cell_bg, s.b_cell_fg, s.b_fill):
            tb.addWidget(w)
        tb.addStretch(1)
        tb.addWidget(s.b_memo_toggle)

        # Row 2: Excel-style full-width formula bar
        fb = QHBoxLayout()
        fb.setContentsMargins(8, 2, 8, 5)
        fb.setSpacing(6)
        fb.addWidget(s.name, 0)
        fb.addWidget(s.fx_lbl, 0)
        fb.addWidget(s.formula, 1)

        s.status_bar = QWidget(); s.status_bar.setObjectName("status_bar")
        sb_lay = QHBoxLayout(s.status_bar); sb_lay.setContentsMargins(0, 0, 0, 0); sb_lay.setSpacing(0)
        s.status_hint = QLabel(); s.status_hint.setObjectName("status_hint")
        s.status = QLabel(); s.status.setObjectName("status")
        s.status.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        sb_lay.addWidget(s.status_hint, 1); sb_lay.addWidget(s.status, 0)
        
        sheet_widget = QWidget()
        v = QVBoxLayout(sheet_widget)
        v.setContentsMargins(0, 0, 0, 0); v.setSpacing(0)
        v.addLayout(tb); v.addLayout(fb); v.addWidget(s.table, 1); v.addWidget(s.status_bar)

        s.memo_container = QWidget()
        memo_lay = QVBoxLayout(s.memo_container)
        memo_lay.setContentsMargins(8, 8, 8, 8); memo_lay.setSpacing(8)

        memo_hdr = QHBoxLayout(); memo_hdr.setSpacing(6)
        s.memo_title = QLabel()
        s.b_memo_save = QPushButton(); s.b_memo_save.setObjectName("primary"); s.b_memo_save.clicked.connect(s.m_save)
        s.b_memo_close = QPushButton("◀"); s.b_memo_close.setFixedWidth(30); s.b_memo_close.clicked.connect(s.toggle_memo)
        memo_hdr.addWidget(s.memo_title, 1); memo_hdr.addWidget(s.b_memo_save); memo_hdr.addWidget(s.b_memo_close)
        memo_lay.addLayout(memo_hdr)

        s.memo_search = QLineEdit()
        s.memo_search.setClearButtonEnabled(True)
        s.memo_search.textChanged.connect(s.filter_memo_list)
        memo_lay.addWidget(s.memo_search)
        
        s.mlist = QListWidget()
        s.mlist.currentRowChanged.connect(s.on_memo_selection_changed)
        s.mlist.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        s.mlist.customContextMenuRequested.connect(s.show_memo_context_menu)
        memo_lay.addWidget(s.mlist, 1)
        
        memo_grid = QGridLayout(); memo_grid.setSpacing(6)
        s.mbtns = []
        for idx, (key, fn) in enumerate((("m_over", s.m_over), ("m_ren", s.m_ren),
                                         ("m_del", s.m_del), ("m_clear", s.m_clear))):
            b = QPushButton(); b.clicked.connect(fn)
            memo_grid.addWidget(b, idx // 2, idx % 2)
            s.mbtns.append((b, key))
        memo_lay.addLayout(memo_grid)

        s.splitter = QSplitter(Qt.Orientation.Horizontal)
        s.splitter.addWidget(sheet_widget)
        s.splitter.addWidget(s.memo_container)
        
        sw_sizes = s.st.value("splitter_sizes")
        if sw_sizes:
            try: s.splitter.setSizes([int(x) for x in sw_sizes])
            except: s.splitter.setSizes([850, 250])
        else:
            s.splitter.setSizes([850, 250])

        central_w = QWidget()
        cent_lay = QVBoxLayout(central_w)
        cent_lay.setContentsMargins(0, 0, 0, 0)
        cent_lay.addWidget(s.splitter)
        s.setCentralWidget(central_w)
        s.resize(1100, 650)

        s.m_file = s.menuBar().addMenu("")
        s.acts = []
        s.sc_map = {}
        for key, fn in (("new", s.new), ("open", s.open_file), ("save", s.save_xlsx), ("save_csv", s.save_csv), ("quit", s.close)):
            a = QAction(s); a.triggered.connect(fn)
            s.m_file.addAction(a); s.acts.append((a, key)); s.sc_map[key] = a

        s.m_view = s.menuBar().addMenu("")
        s.a_memo_toggle = QAction(s)
        s.a_memo_toggle.triggered.connect(s.toggle_memo)
        s.m_view.addAction(s.a_memo_toggle)
        s.a_find = QAction(s)
        s.a_find.triggered.connect(lambda: s.open_find_replace(False))
        s.a_replace = QAction(s)
        s.a_replace.triggered.connect(lambda: s.open_find_replace(True))
        s.m_view.addAction(s.a_find)
        s.m_view.addAction(s.a_replace)

        s.m_help = s.menuBar().addMenu("")
        s.a_guide = QAction(s); s.a_guide.triggered.connect(s.open_guide)
        s.a_about = QAction(s); s.a_about.triggered.connect(s.open_about)
        s.m_help.addAction(s.a_guide); s.m_help.addAction(s.a_about)

        s.a_settings = s.menuBar().addAction("")
        s.a_settings.triggered.connect(s.open_settings)

        s.sc_map.update(find=s.a_find, replace=s.a_replace, memo_toggle=s.a_memo_toggle,
                        settings=s.a_settings, guide=s.a_guide)
        s.apply_shortcuts()

        s.table.selectionModel().currentChanged.connect(s.on_cur)
        s.table.selectionModel().selectionChanged.connect(lambda *_: s.update_status())
        s.model.dataChanged.connect(lambda *_: (s.on_cur(), s.update_status(), s.auto_save_memo()))
        s.table.formula_bar = s.formula
        s._alt_clean = False; s._alt_t = 0.0
        
        memo_vis = s.st.value("memo_visible", True)
        if isinstance(memo_vis, str): memo_vis = memo_vis.lower() != "false"
        s.memo_container.setVisible(bool(memo_vis))

        s.load_memo_data()
        s.apply_style()
        s.retr()
        
        QApplication.instance().installEventFilter(s)
        
        try: last_m = int(s.st.value("last_memo_index", 0))
        except (ValueError, TypeError): last_m = 0
        if not (0 <= last_m <= len(s.memos)): last_m = 0
        s.current_memo_index = last_m
        s.mlist.blockSignals(True)
        s.mlist.setCurrentRow(last_m)
        s.mlist.blockSignals(False)
        target_memo = s.current_work_memo if last_m == 0 else s.memos[last_m - 1]
        if target_memo and (target_memo.get("raw") or target_memo.get("style")):
            raw = {tuple(map(int, k.split(","))): v for k, v in target_memo.get("raw", {}).items()}
            style = {tuple(map(int, k.split(","))): v for k, v in target_memo.get("style", {}).items()}
            s.model.reset_data(raw, style)
        
        g = s.st.value("geo")
        if g and s.restoreGeometry(g):
            if not any(scr.availableGeometry().intersects(s.frameGeometry()) for scr in QApplication.screens()):
                s.resize(1100, 650)

        # 시작 시 수식 입력칸이 아니라 표(셀 선택 상태)에 포커스, 마지막에 선택했던 셀을 현재 셀로
        try: lr, lc = (int(x) for x in str(s.st.value("last_cell", "0,0")).split(","))
        except (ValueError, TypeError): lr, lc = 0, 0
        lr = min(max(lr, 0), s.model.ROWS - 1); lc = min(max(lc, 0), s.model.COLS - 1)
        s._start_cell = (lr, lc)
        QTimer.singleShot(0, s._focus_table_on_start)

    def _focus_table_on_start(s):
        idx = s.model.index(*s._start_cell)
        s.formula.clearFocus()
        s.table.setFocus(Qt.FocusReason.OtherFocusReason)
        s.table.selectionModel().setCurrentIndex(idx, QItemSelectionModel.SelectionFlag.ClearAndSelect)
        s.table.scrollTo(idx)

    def create_color_menu(s, is_bg):
        menu = QMenu(s)
        action_pick = menu.addAction(tr("pick_bg" if is_bg else "pick_fg"))
        action_pick.triggered.connect(s.pick_new_color_bg if is_bg else s.pick_new_color_fg)
        
        action_reset = menu.addAction(tr("cell_color_reset"))
        action_reset.triggered.connect(s.reset_cell_color)
        return menu

    def update_color_buttons(s):
        s.b_cell_bg.setIcon(make_color_icon(s.last_bg_color))
        s.b_cell_bg.setToolTip(tr("tip_bg").format(c=s.last_bg_color))
        s.b_cell_fg.setIcon(make_color_icon(s.last_fg_color))
        s.b_cell_fg.setToolTip(tr("tip_fg").format(c=s.last_fg_color))

    def apply_last_cell_bg(s):
        idx = s.table.selectedIndexes()
        if not idx: return
        keys = [(i.row(), i.column()) for i in idx]
        s.model.set_cell_style(keys, bg=s.last_bg_color)

    def apply_last_cell_fg(s):
        idx = s.table.selectedIndexes()
        if not idx: return
        keys = [(i.row(), i.column()) for i in idx]
        s.model.set_cell_style(keys, fg=s.last_fg_color)

    def pick_new_color_bg(s):
        idx = s.table.selectedIndexes()
        c = QColorDialog.getColor(QColor(s.last_bg_color), s, tr("cell_bg_btn"))
        if c.isValid():
            s.last_bg_color = c.name()
            if idx:
                keys = [(i.row(), i.column()) for i in idx]
                s.model.set_cell_style(keys, bg=s.last_bg_color)
            s.update_color_buttons()

    def pick_new_color_fg(s):
        idx = s.table.selectedIndexes()
        c = QColorDialog.getColor(QColor(s.last_fg_color), s, tr("cell_fg_btn"))
        if c.isValid():
            s.last_fg_color = c.name()
            if idx:
                keys = [(i.row(), i.column()) for i in idx]
                s.model.set_cell_style(keys, fg=s.last_fg_color)
            s.update_color_buttons()

    def reset_cell_color(s):
        idx = s.table.selectedIndexes()
        if not idx: return
        keys = [(i.row(), i.column()) for i in idx]
        s.model.reset_cell_style(keys)

    def apply_style(s):
        def fc(k):
            fam, sz = s.fonts[k]
            return (f'font-family:"{fam}";' if fam else "") + f"font-size:{sz}pt;"
        d = dict(s.colors, **{"f_" + k: fc(k) for k in FONT_KEYS})
        s.setStyleSheet(QSS % d)
        c = QColor(s.colors["select_bg"]); c.setAlpha(90); s.model.hl_color = c
        cs = s.fonts["cell"][1]
        s.table.verticalHeader().setDefaultSectionSize(int(cs * 2.4))
        s.table.horizontalHeader().setDefaultSectionSize(int(cs * 8.5))

    def retr(s):
        s.setWindowTitle(tr("title")); s.m_file.setTitle(tr("file"))
        for a, k in s.acts: a.setText(tr(k))
        if hasattr(s, "a_settings"):
            s.a_settings.setText("⚙ " + tr("settings"))
            s.a_settings.setToolTip(tr("tip_settings"))
        
        s.b_cell_bg.setIcon(make_color_icon(s.last_bg_color))
        s.b_cell_bg.setText(tr("cell_bg_btn"))
        s.b_cell_bg.setMenu(s.create_color_menu(True))
        
        s.b_cell_fg.setIcon(make_color_icon(s.last_fg_color))
        s.b_cell_fg.setText(tr("cell_fg_btn"))
        s.b_cell_fg.setMenu(s.create_color_menu(False))

        cur_fmt = s.fmt_cb.currentData() if s.fmt_cb.count() else ""
        s.fmt_cb.blockSignals(True)
        s.fmt_cb.clear()
        for f_code, f_key in CELL_FORMATS:
            s.fmt_cb.addItem(tr(f_key), f_code)
        idx = s.fmt_cb.findData(cur_fmt or "")
        s.fmt_cb.setCurrentIndex(max(0, idx))
        s.fmt_cb.blockSignals(False)
        
        s.b_fill.setText(tr("fill")); s.b_fill.setToolTip(tr("tip_fill"))
        s.fmt_cb.setToolTip(tr("tip_fmt"))
        s.b_cell_bg.setToolTip(tr("tip_bg").format(c=s.last_bg_color))
        s.b_cell_fg.setToolTip(tr("tip_fg").format(c=s.last_fg_color))
        s.b_memo_toggle.setToolTip(tr("tip_memo"))
        s.b_memo_close.setToolTip(tr("memo_close"))
        s.update_memo_toggle_ui()
        s.formula.setPlaceholderText(tr("ph"))
        s.status_hint.setText(tr("status_hint"))
        s.memo_title.setText(f"<b>{tr('memo')}</b>")
        s.b_memo_save.setText(tr("m_save_short"))
        s.memo_search.setPlaceholderText(tr("memo_search"))
        s.update_status()
        
        if hasattr(s, "m_view"):
            s.m_view.setTitle(tr("view"))
            s.a_memo_toggle.setText(tr("memo") + "  (Alt ×2)")
            s.a_find.setText(tr("find_replace") + "  (Ctrl+F)")
            s.a_replace.setText(tr("replace_one") + "  (Ctrl+H)")
        if hasattr(s, "m_help"):
            s.m_help.setTitle(tr("help"))
            s.a_guide.setText(tr("help_guide"))
            s.a_about.setText(tr("about"))
        for b, k in s.mbtns: b.setText(tr(k))
        s.refresh_memo_list_titles()

    def on_format_combo_changed(s, idx):
        if idx < 0: return
        s.apply_cell_format(s.fmt_cb.itemData(idx) or "")

    def apply_cell_format(s, fmt_str):
        idx = s.table.selectedIndexes()
        if not idx:
            cur = s.table.currentIndex()
            if not cur.isValid(): return
            idx = [cur]
        keys = [(i.row(), i.column()) for i in idx]
        s.model.set_cell_style(keys, fmt_str=fmt_str)
        s.fmt_cb.blockSignals(True)
        f_idx = s.fmt_cb.findData(fmt_str)
        if f_idx >= 0: s.fmt_cb.setCurrentIndex(f_idx)
        s.fmt_cb.blockSignals(False)

    def apply_shortcuts(s):
        for k, act in s.sc_map.items():
            seq = s.shortcuts.get(k, "")
            act.setShortcut(QKeySequence(seq) if seq else QKeySequence())

    def show_saved_status(s, filename):
        s.status_hint.setText(tr("saved_msg").format(name=filename))
        QTimer.singleShot(3000, lambda: s.status_hint.setText(tr("status_hint")))

    def open_find_replace(s, show_replace=False):
        if not hasattr(s, "_find_dlg") or s._find_dlg is None:
            s._find_dlg = FindReplaceDlg(s, show_replace)
        s._find_dlg.show()
        s._find_dlg.raise_()
        s._find_dlg.activateWindow()
        if show_replace and s._find_dlg.find_ed.text():
            s._find_dlg.rep_ed.setFocus()
            s._find_dlg.rep_ed.selectAll()
        else:
            s._find_dlg.find_ed.setFocus()
            s._find_dlg.find_ed.selectAll()

    def open_settings(s): Dlg(s).exec()
    def open_guide(s):
        dlg = QDialog(s); dlg.setWindowTitle(tr("help_guide")); dlg.resize(560, 520)
        lay = QVBoxLayout(dlg)
        tb = QTextBrowser(); tb.setReadOnly(True)
        funcs = ", ".join(sorted(k for k in F.keys() if k not in ("TRUE", "FALSE")))
        if LANG == "ko":
            guide_html = (
                "<h4>1. 기본 계산 (= 없이도 자동 계산)</h4>"
                "<ul>"
                "<li><b>사칙연산 / 셀 참조</b>: <code>1+2</code>, <code>A1*10</code>, <code>(10+20)/3</code> 처럼 <code>=</code> 없이 바로 계산됩니다.</li>"
                "<li><b>함수 호출</b>: <code>SUM(A1:A5)</code>, <code>100+MAX(B1:B3)</code> 처럼 함수명만 써도 계산됩니다.</li>"
                "<li><b>문자열로 유지</b>: 앞에 작은따옴표(<code>'</code>)를 붙이세요. (예: <code>'2026-01-01</code>, <code>'1+2</code> — <code>'</code> 없이 <code>2026-01-01</code>만 입력하면 뺄셈으로 계산됩니다.)</li>"
                "<li><b>문자열 연결 / 백분율</b>: <code>\"합계: \" &amp; SUM(A1:A3)</code>, <code>10%</code> 지원</li>"
                "</ul>"
                "<h4>2. 단축키 및 편의 기능</h4>"
                "<ul>"
                "<li><b>Alt × 2</b>: 메모리 패널 열기/닫기</li>"
                "<li><b>F4</b> (수식 편집 중): <code>$A$1</code> ↔ <code>A$1</code> ↔ <code>$A1</code> ↔ <code>A1</code> 전환</li>"
                "<li><b>표시 형식</b>: 상단 콤보박스 또는 우클릭 메뉴에서 천 단위, 소수점, 백분율(%), 원화(₩), 달러($), 날짜 형식 지정 (.xlsx 내보내기 반영)</li>"
                "<li><b>채우기 핸들</b>: 선택 영역 우측 하단 모서리를 드래그해 연속 숫자/수식 자동 채우기</li>"
                "<li><b>Ctrl+C / Ctrl+X / Ctrl+V</b>: 복사(외부는 계산값, 내부는 수식 상대참조 이동) / 잘라내기 / 붙여넣기</li>"
                "<li><b>Ctrl+Z / Ctrl+Y</b>: 실행 취소 / 다시 실행 (최대 100단계)</li>"
                "<li><b>Ctrl+F / Ctrl+H</b>: 찾기 / 바꾸기</li>"
                "<li><b>드래그 앤 드롭 / 내보내기</b>: .xlsx, .csv 파일 끌어다 놓기 열기, Excel/CSV 내보내기</li>"
                "<li><b>열 헤더 더블클릭</b>: 열 너비 자동 맞춤</li>"
                "<li><b>단축키 커스터마이징</b>: 상단 [설정] → [단축키] 탭에서 자유롭게 변경</li>"
                "</ul>"
            )
        elif LANG == "ja":
            guide_html = (
                "<h4>1. 基本計算 (= なしでも自動計算)</h4>"
                "<ul>"
                "<li><b>四則演算 / セル参照</b>: <code>1+2</code>, <code>A1*10</code> のように <code>=</code> なしで計算されます。</li>"
                "<li><b>関数呼び出し</b>: <code>SUM(A1:A5)</code> のように関数名だけでも計算されます。</li>"
                "<li><b>文字列として保持</b>: 先頭に <code>'</code> を付けてください（例: <code>'2026-01-01</code>、<code>'1+2</code>）。</li>"
                "<li><b>文字列結合 / パーセント</b>: <code>\"合計: \" &amp; SUM(A1:A3)</code>、<code>10%</code> に対応</li>"
                "</ul>"
                "<h4>2. ショートカット・機能</h4>"
                "<ul>"
                "<li><b>Alt × 2</b>: メモリパネル表示切替</li>"
                "<li><b>F4</b> (編集中): <code>$A$1</code> / <code>A$1</code> / <code>$A1</code> / <code>A1</code> 切替</li>"
                "<li><b>表示形式</b>: ツールバーまたは右クリックメニューから桁区切り・%・通貨・日付を設定可能</li>"
                "<li><b>Ctrl+F / Ctrl+H</b>: 検索 / 置換</li>"
                "<li><b>ドラッグ＆ドロップ / CSV出力</b>: .xlsx/.csv ドロップで開く、Excel/CSV エクスポート</li>"
                "<li><b>列ヘッダーダブルクリック</b>: 列幅の自動調整</li>"
                "<li><b>ショートカット設定</b>: [設定] → [ショートカット] タブで変更可能</li>"
                "<li><b>Ctrl+Z / Ctrl+Y</b>: 元に戻す / やり直し（最大100段階）</li>"
                "</ul>"
            )
        else:
            guide_html = (
                "<h4>1. Auto Calculation (No leading = required)</h4>"
                "<ul>"
                "<li><b>Expressions &amp; Refs</b>: <code>1+2</code>, <code>A1*10</code>, <code>(10+20)/3</code> evaluate automatically without <code>=</code>.</li>"
                "<li><b>Functions</b>: <code>SUM(A1:A5)</code> or <code>100+MAX(B1:B3)</code> work directly.</li>"
                "<li><b>Force Plain Text</b>: Prefix with <code>'</code> (e.g. <code>'2026-01-01</code>, <code>'1+2</code>; otherwise <code>2026-01-01</code> evaluates as subtraction).</li>"
                "<li><b>Concat &amp; Percent</b>: Supports <code>\"Total: \" &amp; SUM(A1:A3)</code> and <code>10%</code>.</li>"
                "</ul>"
                "<h4>2. Shortcuts &amp; Formatting</h4>"
                "<ul>"
                "<li><b>Alt × 2</b>: Toggle Memory Panel</li>"
                "<li><b>F4</b> (editing): Cycle <code>$A$1</code> / <code>A$1</code> / <code>$A1</code> / <code>A1</code></li>"
                "<li><b>Number Format</b>: Toolbar dropdown or right-click menu for Thousands, Percent, Currency, Date (exported to .xlsx)</li>"
                "<li><b>Ctrl+F / Ctrl+H</b>: Find / Replace</li>"
                "<li><b>Drag &amp; Drop / Export</b>: Drop .xlsx/.csv files to open, export to .xlsx or .csv</li>"
                "<li><b>Double-click column header</b>: Auto-fit column width</li>"
                "<li><b>Custom Shortcuts</b>: Customize in [Settings] → [Shortcuts] tab</li>"
                "<li><b>Drag bottom-right corner</b>: Auto-fill sequences or shifted formulas</li>"
                "<li><b>Ctrl+Z / Ctrl+Y</b>: Undo / Redo (up to 100 steps)</li>"
                "</ul>"
            )
        tb.setHtml(
            f"<h3>xCalcbox {tr('help_guide')}</h3>"
            f"{guide_html}"
            f"<h4>Supported Functions ({len(F) - 2})</h4>"
            f"<p style='line-height:1.5'>{funcs}</p>"
        )
        lay.addWidget(tb)
        b = QPushButton(tr("close")); b.clicked.connect(dlg.accept); lay.addWidget(b)
        dlg.exec()
    def open_about(s):
        dlg = QDialog(s); dlg.setWindowTitle(tr("about")); dlg.resize(460, 340)
        lay = QVBoxLayout(dlg)
        tb = QTextBrowser(); tb.setReadOnly(True)
        if LANG == "ko":
            desc = "Excel 호환 수식과 메모리 기능을 갖춘 경량 독립 스프레드시트 계산기입니다."
            lic_title = "오픈소스 라이선스"
        elif LANG == "ja":
            desc = "Excel互換の数式とメモリ機能を備えた軽量・独立型スプレッドシート計算機です。"
            lic_title = "オープンソースライセンス"
        else:
            desc = "Lightweight independent spreadsheet calculator with Excel-compatible formulas."
            lic_title = "Open-Source Licenses"
        tb.setHtml(
            f"<h3>xCalcbox 1.0.0</h3>"
            f"<p>{desc}</p>"
            f"<h4>{lic_title}</h4>"
            "<ul>"
            "<li><b>PySide6 (Qt for Python)</b> — LGPL v3</li>"
            "<li><b>openpyxl</b> — MIT License</li>"
            "<li><b>Python Standard Library</b> — PSF License</li>"
            "</ul>"
        )
        lay.addWidget(tb)
        b = QPushButton(tr("close")); b.clicked.connect(dlg.accept); lay.addWidget(b)
        dlg.exec()
    def set_theme(s, k):
        s.theme = k; s.colors = make_colors(k); s.apply_style(); s.save()
    def set_lang(s, c):
        global LANG
        LANG = c; s.retr(); s.save()

    def on_cur(s, *_):
        s.table._clear_hl()
        i = s.table.currentIndex()
        if i.isValid():
            k = (i.row(), i.column())
            s.name.setText(f"{col_name(k[1])}{k[0] + 1}")
            s.formula.setText(s.model.sh.raw.get(k, ""))
            cell_fmt = s.model.sh.style.get(k, {}).get("fmt", "")
            s.fmt_cb.blockSignals(True)
            f_idx = s.fmt_cb.findData(cell_fmt)
            s.fmt_cb.setCurrentIndex(f_idx if f_idx >= 0 else 0)
            s.fmt_cb.blockSignals(False)

    def commit(s, fill):
        cur = s.table.currentIndex(); sel = s.table.selectedIndexes()
        targets = sel if fill and sel else [cur]
        txt = s.formula.text()
        if fill and txt == "":
            for i in sorted(targets, key=lambda x: (x.row(), x.column())):
                v = s.model.sh.raw.get((i.row(), i.column()), "")
                if v != "":
                    txt = v
                    s.formula.setText(txt)
                    break
            if txt == "":
                s.table.setFocus()
                return
        s.table._clear_hl(); s.table._last = None
        s.model.put({(i.row(), i.column()): txt for i in targets if i.isValid()})
        s.table.setFocus()

    def update_status(s):
        vals = [s.model.sh.value((i.row(), i.column())) for i in s.table.selectedIndexes()]
        ne = [v for v in vals if v not in (None, "")]; ns = [v for v in vals if isnum(v)]
        sm = sum(ns)
        s.status.setText(f"{tr('count')}: {len(ne)}     {tr('sum')}: {fmt(float(sm))}     "
                         f"{tr('avg')}: {fmt(sm / len(ns)) if ns else '-'}")

    def load_memo_data(s):
        try:
            data = json.loads(get_memo_file().read_text(encoding="utf-8"))
            s.current_work_memo = data.get("current_work", dict(title=tr("current_work"), time=s.now(), raw={}, style={}))
            s.memos = data.get("memos", [])
        except Exception:
            s.current_work_memo = dict(title=tr("current_work"), time=s.now(), raw={}, style={})
            s.memos = []

        s.refresh_memo_list(0)

    def refresh_memo_list(s, sel_idx=0):
        s.mlist.blockSignals(True)
        s.mlist.clear()
        
        curr_title = tr("current_work")
        s.current_work_memo["title"] = curr_title
        s.mlist.addItem(f"{curr_title}\n{s.current_work_memo.get('time', s.now())}")
        
        for m in s.memos:
            s.mlist.addItem(f"{m['title']}\n{m['time']}")
            
        s.current_memo_index = sel_idx
        s.mlist.setCurrentRow(sel_idx)
        s.mlist.blockSignals(False)
        if hasattr(s, "memo_search") and s.memo_search.text():
            s.filter_memo_list(s.memo_search.text())
        s.persist_memos_to_disk()

    def refresh_memo_list_titles(s):
        s.mlist.blockSignals(True)
        for idx in range(s.mlist.count()):
            item = s.mlist.item(idx)
            if idx == 0:
                item.setText(f"{tr('current_work')}\n{s.current_work_memo.get('time', s.now())}")
            else:
                m = s.memos[idx - 1]
                item.setText(f"{m['title']}\n{m['time']}")
        s.mlist.blockSignals(False)
        if hasattr(s, "memo_search") and s.memo_search.text():
            s.filter_memo_list(s.memo_search.text())

    def persist_memos_to_disk(s):
        try:
            payload = {"current_work": s.current_work_memo, "memos": s.memos}
            get_memo_file().write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        except OSError: pass

    def auto_save_memo(s):
        idx = s.current_memo_index
        now_time = s.now()
        raw_snap = s.snapshot()
        style_snap = s.snapshot_style()

        if idx == 0:
            s.current_work_memo.update(raw=raw_snap, style=style_snap, time=now_time)
            s.mlist.blockSignals(True)
            item = s.mlist.item(0)
            if item: item.setText(f"{tr('current_work')}\n{now_time}")
            s.mlist.blockSignals(False)
        elif 0 < idx <= len(s.memos):
            memo_idx = idx - 1
            s.memos[memo_idx].update(raw=raw_snap, style=style_snap, time=now_time)
            s.mlist.blockSignals(True)
            item = s.mlist.item(idx)
            if item: item.setText(f"{s.memos[memo_idx]['title']}\n{now_time}")
            s.mlist.blockSignals(False)
        
        s.persist_memos_to_disk()

    def on_memo_selection_changed(s, new_idx):
        if new_idx < 0: return
        
        s.auto_save_memo()
        
        s.current_memo_index = new_idx
        target_memo = s.current_work_memo if new_idx == 0 else s.memos[new_idx - 1]
        
        raw = {tuple(map(int, k.split(","))): v for k, v in target_memo.get("raw", {}).items()}
        style = {tuple(map(int, k.split(","))): v for k, v in target_memo.get("style", {}).items()}
        
        s.model.reset_data(raw, style)
        s.table.clearSelection()
        s.on_cur()
        s.update_status()

    def filter_memo_list(s, text=""):
        q = text.strip().lower()
        for idx in range(s.mlist.count()):
            item = s.mlist.item(idx)
            item.setHidden(bool(q) and q not in item.text().lower())

    def show_memo_context_menu(s, pos):
        item = s.mlist.itemAt(pos)
        if item:
            s.mlist.setCurrentItem(item)
        row = s.mlist.currentRow()
        menu = QMenu(s)
        a_save = menu.addAction(tr("m_save"))
        a_over = menu.addAction(tr("m_over"))
        a_ren = menu.addAction(tr("m_ren")); a_ren.setEnabled(row > 0)
        a_del = menu.addAction(tr("m_del")); a_del.setEnabled(row > 0)
        menu.addSeparator()
        a_clr = menu.addAction(tr("m_clear")); a_clr.setEnabled(bool(s.memos))
        act = menu.exec(s.mlist.viewport().mapToGlobal(pos))
        if act == a_save: s.m_save()
        elif act == a_over: s.m_over()
        elif act == a_ren: s.m_ren()
        elif act == a_del: s.m_del()
        elif act == a_clr: s.m_clear()

    def update_memo_toggle_ui(s):
        vis = not s.memo_container.isHidden()
        s.b_memo_toggle.setText(tr("memo_close") if vis else tr("memo_open"))

    def toggle_memo(s):
        vis = not s.memo_container.isHidden()
        s.memo_container.setVisible(not vis)
        s.update_memo_toggle_ui()

    def eventFilter(s, o, e):
        t = e.type()
        if t == QEvent.Type.KeyPress:
            if e.key() == Qt.Key.Key_Alt:
                if not e.isAutoRepeat(): s._alt_clean = True
                return True
            elif e.key() == Qt.Key.Key_F4 and o is s.formula:
                txt, pos = s.formula.text(), s.formula.cursorPosition()
                nt, np = toggle_f4_ref(txt, pos)
                s.formula.setText(nt)
                s.formula.setCursorPosition(np)
                return True
            elif e.key() == Qt.Key.Key_Escape and o is s.formula:
                if s.comp.popup().isVisible():
                    s.comp.popup().hide()
                    return True
                s.table._clear_hl(); s.table._last = None
                cur = s.table.currentIndex()
                s.formula.setText(s.model.sh.raw.get((cur.row(), cur.column()), "") if cur.isValid() else "")
                s.table.setFocus()
                return True
            s._alt_clean = False; s._alt_t = 0.0
        elif t == QEvent.Type.KeyRelease and e.key() == Qt.Key.Key_Alt:
            if not e.isAutoRepeat():
                if s._alt_clean and s.isActiveWindow():
                    n = time.monotonic()
                    if n - s._alt_t < 0.45: s._alt_t = 0.0; s.toggle_memo()
                    else: s._alt_t = n
                s._alt_clean = False;
            return True
        elif t == QEvent.Type.MouseButtonPress: s._alt_clean = False
        return False

    def snapshot(s):
        return {f"{r},{c}": v for (r, c), v in s.model.sh.raw.items()}
        
    def snapshot_style(s):
        return {f"{r},{c}": v for (r, c), v in s.model.sh.style.items()}
        
    def now(s): return datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

    def m_save(s):
        t, ok = QInputDialog.getText(s, tr("memo"), tr("m_ask"))
        if ok and t.strip():
            s.memos.append(dict(title=t.strip(), time=s.now(), raw=s.snapshot(), style=s.snapshot_style()))
            s.refresh_memo_list(len(s.memos))
            
    def m_over(s):
        i = s.mlist.currentRow()
        if i >= 0:
            s.auto_save_memo()
            
    def m_ren(s):
        i = s.mlist.currentRow()
        if i <= 0: return
        memo_idx = i - 1
        if memo_idx < len(s.memos):
            t, ok = QInputDialog.getText(s, tr("memo"), tr("m_ask"), QLineEdit.EchoMode.Normal, s.memos[memo_idx]["title"])
            if ok and t.strip():
                s.memos[memo_idx]["title"] = t.strip()
                s.refresh_memo_list(i)
                
    def m_del(s):
        i = s.mlist.currentRow()
        if i <= 0: return
        memo_idx = i - 1
        if memo_idx < len(s.memos):
            s.memos.pop(memo_idx)
            s.refresh_memo_list(0)
            
    def m_clear(s):
        if not s.memos: return
        b = QMessageBox(s); b.setWindowTitle(tr("memo")); b.setText(tr("m_clear_ask"))
        yes = b.addButton(tr("m_clear"), QMessageBox.ButtonRole.DestructiveRole)
        b.addButton(tr("cancel"), QMessageBox.ButtonRole.RejectRole); b.exec()
        if b.clickedButton() is yes:
            s.memos.clear()
            s.refresh_memo_list(0)

    def new(s):
        s.model.reset_data({}, {})
        s.table.clearSelection()
        s.auto_save_memo()
    
    def dragEnterEvent(s, e):
        if e.mimeData().hasUrls():
            for u in e.mimeData().urls():
                if u.isLocalFile() and u.toLocalFile().lower().endswith((".xlsx", ".xlsm", ".csv")):
                    e.acceptProposedAction()
                    return
        e.ignore()

    def dropEvent(s, e):
        for u in e.mimeData().urls():
            if u.isLocalFile():
                p = u.toLocalFile()
                if p.lower().endswith((".xlsx", ".xlsm", ".csv")):
                    s.load_file_path(p)
                    e.acceptProposedAction()
                    return

    def open_file(s):
        p, _ = QFileDialog.getOpenFileName(s, "", "", "Excel / CSV (*.xlsx *.xlsm *.csv);;Excel (*.xlsx *.xlsm);;CSV (*.csv)")
        if p:
            s.load_file_path(p)

    def load_file_path(s, p):
        try:
            res = s._read_xlsx(p) if p.lower().endswith((".xlsx", ".xlsm")) else s._read_csv(p)
        except ImportError:
            QMessageBox.warning(s, "xCalcbox", tr("no_openpyxl")); return
        except Exception as e:
            QMessageBox.warning(s, "xCalcbox", f"{type(e).__name__}: {e}"); return
        if res is None: return                              # 시트 선택 취소
        data, style, cut = res
        s.model.reset_data(data, style)
        s.table.clearSelection(); s.on_cur(); s.update_status(); s.auto_save_memo()
        if cut: QMessageBox.information(s, "xCalcbox", tr("truncated"))

    def _read_csv(s, p):
        for enc in ("utf-8-sig", "cp949"):                  # 한국어 엑셀이 만든 CSV(cp949)도 읽기
            try:
                with open(p, newline="", encoding=enc) as f: rows = list(csv.reader(f))
                break
            except UnicodeDecodeError: continue
        else: raise ValueError("Unsupported text encoding")
        cut = len(rows) > Model.ROWS or any(len(r) > Model.COLS for r in rows)
        return ({(r, c): v for r, row in enumerate(rows) for c, v in enumerate(row)
                 if v and r < Model.ROWS and c < Model.COLS}, {}, cut)

    def _read_xlsx(s, p):
        from openpyxl import load_workbook
        wb = load_workbook(p)                               # 수식은 문자열("=SUM(..)")로 읽힘
        try:
            ws = wb.active
            if len(wb.sheetnames) > 1:
                name, ok = QInputDialog.getItem(s, "xCalcbox", tr("pick_sheet"), wb.sheetnames,
                                                wb.sheetnames.index(ws.title), False)
                if not ok: return None
                ws = wb[name]
            cut = ws.max_row > Model.ROWS or ws.max_column > Model.COLS
            data, style = {}, {}
            for row in ws.iter_rows(max_row=Model.ROWS, max_col=Model.COLS):
                for cell in row:
                    k = (cell.row - 1, cell.column - 1)
                    t = xl_cell_to_raw(cell)
                    if t.strip(): data[k] = t
                    st = {}
                    try:
                        if cell.fill and cell.fill.fill_type == "solid" and cell.fill.start_color.type == "rgb":
                            rgb = cell.fill.start_color.rgb
                            if isinstance(rgb, str) and len(rgb) == 8 and rgb != "00000000": st["bg"] = "#" + rgb[2:].lower()
                        fc = cell.font.color if cell.font else None
                        if fc is not None and fc.type == "rgb" and isinstance(fc.rgb, str) and len(fc.rgb) == 8 \
                                and fc.rgb[2:] != "000000": st["fg"] = "#" + fc.rgb[2:].lower()
                        nf = cell.number_format
                        if isinstance(nf, str) and nf in {c for c, _ in CELL_FORMATS if c}:
                            st["fmt"] = nf
                    except Exception: pass
                    if st: style[k] = st
            return data, style, cut
        finally:
            wb.close()

    def save_xlsx(s):
        try:
            from openpyxl import Workbook
            from openpyxl.styles import PatternFill, Font
        except ImportError:
            QMessageBox.warning(s, "xCalcbox", tr("no_openpyxl")); return
        p, _ = QFileDialog.getSaveFileName(s, "", "sheet.xlsx", "Excel (*.xlsx)")
        if not p: return
        if not p.lower().endswith(".xlsx"): p += ".xlsx"
        wb = Workbook(); ws = wb.active
        for (r, c), t in s.model.sh.raw.items():
            cell = ws.cell(row=r + 1, column=c + 1)
            if t.startswith("'"):                       # 강제 텍스트
                cell.value = t[1:]; cell.data_type = "s"
            elif NUM_RE.fullmatch(t.strip()):           # 숫자
                f = float(t); cell.value = int(f) if f.is_integer() and abs(f) < 1e15 else f
            elif is_formula(t):                         # 함수 -> 앞에 '=' 붙여서 실제 엑셀 수식으로
                cell.value = xl_formula(t)
            else:
                cell.value = t
        for (r, c), st in s.model.sh.style.items():
            cell = ws.cell(row=r + 1, column=c + 1)
            if "bg" in st:
                h = st["bg"].lstrip("#").upper()
                cell.fill = PatternFill("solid", start_color=h, end_color=h)
            if "fg" in st:
                cell.font = Font(color="FF" + st["fg"].lstrip("#").upper())
            if "fmt" in st and st["fmt"]:
                cell.number_format = st["fmt"]
        from openpyxl.utils import get_column_letter
        for c in {k[1] for k in s.model.sh.raw}: ws.column_dimensions[get_column_letter(c + 1)].width = 14
        try:
            wb.save(p)
            s.show_saved_status(Path(p).name)
        except OSError as e: QMessageBox.warning(s, "xCalcbox", str(e))

    def save_csv(s):
        p, _ = QFileDialog.getSaveFileName(s, "", "sheet.csv", "CSV (*.csv)")
        if not p: return
        if not p.lower().endswith(".csv"): p += ".csv"
        raw = s.model.sh.raw
        if not raw:
            rows = []
        else:
            max_r = max(r for r, _ in raw)
            max_c = max(c for _, c in raw)
            rows = [[fmt_full(s.model.sh.value((r, c))) if (r, c) in raw else "" for c in range(max_c + 1)]
                    for r in range(max_r + 1)]
        try:
            with open(p, "w", newline="", encoding="utf-8-sig") as f:
                csv.writer(f).writerows(rows)
            s.show_saved_status(Path(p).name)
        except OSError as e:
            QMessageBox.warning(s, "xCalcbox", str(e))

    def save(s):
        s.st.setValue("cfg", json.dumps(dict(lang=LANG, theme=s.theme, colors=s.colors, fonts=s.fonts,
                                             shortcuts=s.shortcuts, last_bg=s.last_bg_color, last_fg=s.last_fg_color),
                                        ensure_ascii=False))
        s.st.setValue("splitter_sizes", s.splitter.sizes())
                                        
    def closeEvent(s, e):
        s.auto_save_memo()
        s.st.setValue("geo", s.saveGeometry())
        s.st.setValue("splitter_sizes", s.splitter.sizes())
        s.st.setValue("memo_visible", not s.memo_container.isHidden())
        s.st.setValue("last_memo_index", s.current_memo_index)
        cur = s.table.currentIndex()
        if cur.isValid(): s.st.setValue("last_cell", f"{cur.row()},{cur.column()}")
        s.save()
        super().closeEvent(e)

def resource_path(rel):
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / rel

def install_excepthook():
    def _hook(exc_type, exc_value, exc_tb):
        msg = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        try:
            log_file = get_app_data_dir() / "error.log"
            with open(log_file, "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.datetime.now().isoformat()}]\n{msg}\n")
        except OSError:
            pass
        app = QApplication.instance()
        if app is not None:
            QMessageBox.critical(None, "xCalcbox", f"{exc_type.__name__}: {exc_value}")
    sys.excepthook = _hook

if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setOrganizationName("xCalcbox")
    app.setApplicationName("xCalcbox")
    app.setStyle("Fusion")
    ico = resource_path("XcelBox ico.ico")
    if ico.exists():
        app.setWindowIcon(QIcon(str(ico)))
    install_excepthook()
    w = Main()
    if len(sys.argv) > 1:
        arg_p = Path(sys.argv[1])
        if arg_p.is_file() and arg_p.suffix.lower() in (".xlsx", ".xlsm", ".csv"):
            w.load_file_path(str(arg_p))
    w.show(); sys.exit(app.exec())