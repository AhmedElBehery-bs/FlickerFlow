#!/usr/bin/env python3
"""
FlickerView — a fast, themeable viewer/editor for Excel (.xlsx/.xlsm)
workbooks, built with PySide6.

Features: 11 themes, per-tab custom colors, live search, undo/redo,
multi-column sorting, editable cells, and safe atomic saves.

Requires: PySide6, openpyxl
"""
import sys, os, re, html, html.parser, json, copy, datetime, shutil, traceback, faulthandler, threading
from pathlib import Path

if getattr(sys, 'frozen', False):
    HERE = Path(sys.executable).resolve().parent
else:
    HERE = Path(__file__).resolve().parent
LOG = HERE / "Entry_Viewer.log"

_FAULT_LOG_FH = None
try:
    _FAULT_LOG_FH = open(LOG, "a", encoding="utf-8", buffering=1)
    _FAULT_LOG_FH.write(f"\n=== SESSION START {datetime.datetime.now().isoformat()} ===\n")
    faulthandler.enable(file=_FAULT_LOG_FH, all_threads=True)
except Exception:
    pass


def log_msg(msg):
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.datetime.now().isoformat()}] {msg}\n")
    except Exception:
        pass


def log_exc():
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(f"\n=== {datetime.datetime.now().isoformat()} ===\n")
            traceback.print_exc(file=f)
    except Exception:
        pass


def _global_excepthook(exc_type, exc_value, exc_tb):
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(f"\n=== UNCAUGHT EXCEPTION {datetime.datetime.now().isoformat()} ===\n")
            traceback.print_exception(exc_type, exc_value, exc_tb, file=f)
    except Exception:
        pass
    sys.__excepthook__(exc_type, exc_value, exc_tb)


sys.excepthook = _global_excepthook
if hasattr(threading, "excepthook"):
    threading.excepthook = lambda args: _global_excepthook(args.exc_type, args.exc_value, args.exc_traceback)

try:
    import openpyxl
    from openpyxl.utils import get_column_letter, column_index_from_string
    from PySide6.QtCore import (Qt, QAbstractTableModel, QModelIndex,
                                QSortFilterProxyModel, QTimer, QEvent, QRect,
                                QRectF, QPointF, QByteArray, QSize,
                                QVariantAnimation, QEasingCurve, QItemSelectionModel,
                                qInstallMessageHandler, QtMsgType)
    from PySide6.QtGui import (QFont, QColor, QBrush, QShortcut, QKeySequence,
                               QFontDatabase, QAction, QPen, QPainter,
                               QPainterPath, QIcon, QPalette, QFontMetrics, QFontMetricsF, QPixmap,
                               QTextDocument, QTextCursor, QTextCharFormat, QTextBlockFormat,
                               QTextOption, QAbstractTextDocumentLayout, QSyntaxHighlighter)
    from PySide6.QtSvg import QSvgRenderer
    from PySide6.QtWidgets import (
        QApplication, QMainWindow, QTableView, QTabBar, QWidget, QVBoxLayout,
        QHBoxLayout, QLineEdit, QPushButton, QLabel, QStatusBar, QMessageBox,
        QFileDialog, QDialog, QFormLayout, QSpinBox, QCheckBox, QComboBox,
        QToolBar, QHeaderView, QDialogButtonBox, QAbstractItemView,
        QSizePolicy, QMenu, QColorDialog, QInputDialog, QSlider, QSizeGrip,
        QStyledItemDelegate, QStyle, QStyleOptionSlider, QStyleOptionViewItem,
        QTabWidget, QScrollArea, QFrame, QTextEdit, QMenuBar,
        QAbstractItemDelegate, QKeySequenceEdit, QToolButton, QAbstractButton,
        QWidgetAction, QStyleOptionHeader)
except Exception:
    log_exc()
    try: print("Import failed. See", LOG, file=sys.stderr)
    finally: raise
    
class JumpSlider(QSlider):
    """QSlider that jumps to the clicked position instantly (like Excel)."""
    def mousePressEvent(self, ev):
        if ev.button() == Qt.LeftButton:
            opt = QStyleOptionSlider()
            self.initStyleOption(opt)
            style = self.style()
            groove = style.subControlRect(QStyle.CC_Slider, opt, QStyle.SC_SliderGroove, self)
            handle = style.subControlRect(QStyle.CC_Slider, opt, QStyle.SC_SliderHandle, self)
            
            if self.orientation() == Qt.Horizontal:
                pos = ev.position().x() - (handle.width() / 2)
                groove_len = groove.width() - handle.width()
                val = QStyle.sliderValueFromPosition(self.minimum(), self.maximum(), pos - groove.x(), groove_len)
                self.setValue(val)
            else:
                pos = ev.position().y() - (handle.height() / 2)
                groove_len = groove.height() - handle.height()
                val = QStyle.sliderValueFromPosition(self.minimum(), self.maximum(), pos - groove.y(), groove_len, upsideDown=True)
                self.setValue(val)
            self.setSliderDown(True)
            ev.accept()
            return
        super().mousePressEvent(ev)

# ============================================================
# CONFIG
# ============================================================
DEFAULT_SHORTCUTS = {
    "add_row":          "Ctrl+N",
    "insert_row_above": "Ctrl+Shift+B",
    "insert_row_below": "Ctrl+B",
    "duplicate_row":    "Ctrl+D",
    "delete_row":       "Ctrl+Shift+K",
    "undo":             "Ctrl+Z",
    "redo":             "Ctrl+Y",
    "find":             "Ctrl+F",
    "settings":         "Ctrl+,",
    "zoom_in":          "Ctrl+=",
    "zoom_out":         "Ctrl+-",
    "zoom_reset":       "Ctrl+0",
    "open_file":        "Ctrl+O",
    "save_file":        "Ctrl+S",
}

CONFIG = {
    "file_path": str(HERE / "Sample_Thoughts.xlsx"),
    "font_family": "Segoe UI",
    "font_size": 18,
    "row_height": 38,
    "theme": "midnight",              # midnight | darker | amoled | slate |
                                      # nord | gruvbox | ocean | forest |
                                      # sunset | rose | light
    "accent_color": "#3b82f6",
    "row_coloring": "cycle",
    "auto_remove_empty_rows": True,
    "spell_check": True,
    "spell_autocorrect": False,
    "spell_language": "en",
    "custom_dictionary": [],
    "first_row_is_header": True,
    "wrap_text": False,
    "max_row_height": 0,              # px; 0 = unlimited when wrap_text is on
    "frozen_first_col": False,
    "auto_backup": False,
    "max_col_width": 420,
    "min_col_width": 70,
    "window_width": 1400,
    "window_height": 900,
    "delete_row_shortcut": "Ctrl+Shift+K",
    "shortcuts": copy.deepcopy(DEFAULT_SHORTCUTS),
    "cell_newline_key": "Shift+Enter",   # "Shift+Enter" | "Alt+Enter"
    "enter_appends_row": True,           # pressing Enter on last row appends a new row
    "show_row_numbers": True,
    "show_col_letters": True,
    "show_gridlines": True,
    "grid_line_color": "",              # hex color or "" = theme default
    "grid_line_width": 1,               # 1 = thin, 2 = medium, 3 = thick
    "apply_to_all_sheets": True,
    "col_widths": {},
    "tab_colors": {},                 # UI-only tab text tints, keyed "filename::sheet"
    "tab_bg_colors": {},              # UI-only tab background tints
    "tab_accents": {},                # UI-only tab accent bar colors
    "tab_bg_alpha": 30,                # 0 = auto (theme-aware, 145–215); 1–255 = explicit
    "tab_accent_height": 2,           # px height of the accent bar (1–8)


    # --- Selection style ---
    "select_bg_override": "",         # hex or "" = theme default
    "select_fg_override": "",         # hex or "" = theme default (#ffffff)
    "select_border": True,            # draw a visible border on selected cells
    "select_border_color": "",        # hex or "" = use accent_color
    "select_border_width": 2,         # px

    # --- Row number (index) column ---
    "row_header_match_row": False,    # row numbers take the row's palette color
    "row_header_text_color": "",      # hex or "" = theme header_text
    "row_header_width": 40,           # px width of the row number strip

    # --- Table layout ---
    "header_row_height": 0,           # px; 0 = same as row_height
    # min_col_width already defined above (70)

    # --- UI chrome ---
    "show_toolbar": True,
    "show_statusbar": True,

    # --- Behavior ---
    "edit_trigger": "both",           # "double" | "any" | "both"
    "confirm_delete": False,          # confirm before deleting a row
    "save_zoom": True,                # remember zoom across sessions
    "default_sort_col": -1,           # -1 = unsorted on open
    "default_sort_desc": False,

    # --- Appearance extras ---
    "header_bold": True,              # bold column header row
    "header_text_color_override": "", # hex or "" = theme header_text

    # --- Table layout extras ---
    "cell_v_align": "middle",         # "top" | "middle" | "bottom"
    "autofit_on_open": True,          # autofit column widths when no saved widths
    "remember_col_widths": True,      # persist custom column widths

    # --- Behavior extras ---
    "confirm_exit_unsaved": True,     # prompt to save before closing with changes
}
CONFIG_FILE = HERE / ".entry_viewer_config.json"

THEMES = {
    "midnight": {
        "bg": "#0f1115", "bg_alt": "#161a21", "panel": "#1a1f27",
        "border": "#2a3038", "text": "#e6e8eb", "text_dim": "#8a9199",
        "header_bg": "#1f242d", "header_text": "#c9ced6",
        "gridline": "#232830", "select_bg": "#26406b",
        "row_alt1": "#14171d", "row_alt2": "#0f1115",
    },
    "darker": {
        "bg": "#08090c", "bg_alt": "#0e1014", "panel": "#12151a",
        "border": "#1e232a", "text": "#dfe2e6", "text_dim": "#6d747c",
        "header_bg": "#141820", "header_text": "#b8bec7",
        "gridline": "#181c22", "select_bg": "#1f3557",
        "row_alt1": "#0b0d11", "row_alt2": "#08090c",
    },
    "amoled": {
        "bg": "#000000", "bg_alt": "#0a0a0a", "panel": "#111111",
        "border": "#1f1f1f", "text": "#e8e8e8", "text_dim": "#808080",
        "header_bg": "#141414", "header_text": "#c9ced6",
        "gridline": "#1a1a1a", "select_bg": "#1a2f52",
        "row_alt1": "#050505", "row_alt2": "#000000",
    },
    "slate": {
        "bg": "#151821", "bg_alt": "#1b1f2a", "panel": "#202634",
        "border": "#2b3240", "text": "#e8ebef", "text_dim": "#8f97a3",
        "header_bg": "#242b3a", "header_text": "#cfd5de",
        "gridline": "#2a3040", "select_bg": "#2e4a7a",
        "row_alt1": "#181c26", "row_alt2": "#151821",
    },
    "nord": {
        "bg": "#2e3440", "bg_alt": "#3b4252", "panel": "#434c5e",
        "border": "#4c566a", "text": "#eceff4", "text_dim": "#8893a3",
        "header_bg": "#434c5e", "header_text": "#e5e9f0",
        "gridline": "#3b4252", "select_bg": "#5e81ac",
        "row_alt1": "#3b4252", "row_alt2": "#2e3440",
    },
    "gruvbox": {
        "bg": "#282828", "bg_alt": "#32302f", "panel": "#3c3836",
        "border": "#504945", "text": "#ebdbb2", "text_dim": "#a89984",
        "header_bg": "#3c3836", "header_text": "#fbf1c7",
        "gridline": "#3c3836", "select_bg": "#458588",
        "row_alt1": "#32302f", "row_alt2": "#282828",
    },
    "ocean": {
        "bg": "#0a1929", "bg_alt": "#0f2233", "panel": "#12263a",
        "border": "#1c3b57", "text": "#d9e6f2", "text_dim": "#7a91a8",
        "header_bg": "#142c46", "header_text": "#b8d4ec",
        "gridline": "#173550", "select_bg": "#1f5278",
        "row_alt1": "#0f2233", "row_alt2": "#0a1929",
    },
    "forest": {
        "bg": "#0f1a14", "bg_alt": "#14221a", "panel": "#18291f",
        "border": "#22392b", "text": "#dcead9", "text_dim": "#7d9880",
        "header_bg": "#1a2f22", "header_text": "#c7e0c0",
        "gridline": "#21382a", "select_bg": "#2e5a3c",
        "row_alt1": "#132018", "row_alt2": "#0f1a14",
    },
    "sunset": {
        "bg": "#1a100c", "bg_alt": "#241710", "panel": "#2d1e15",
        "border": "#3d2b1e", "text": "#f2e4d5", "text_dim": "#a08a75",
        "header_bg": "#2f1f15", "header_text": "#e8d1b6",
        "gridline": "#33241a", "select_bg": "#7a4a1f",
        "row_alt1": "#221610", "row_alt2": "#1a100c",
    },
    "rose": {
        "bg": "#170e14", "bg_alt": "#1e141c", "panel": "#251a23",
        "border": "#342432", "text": "#ecdee8", "text_dim": "#9d8894",
        "header_bg": "#261b24", "header_text": "#e0c8d8",
        "gridline": "#2a1d28", "select_bg": "#5c2e4d",
        "row_alt1": "#1e141c", "row_alt2": "#170e14",
    },
    "light": {
        "bg": "#ffffff", "bg_alt": "#f5f6f8", "panel": "#eef0f3",
        "border": "#d1d5db", "text": "#1f2328", "text_dim": "#57606a",
        "header_bg": "#e8ebf0", "header_text": "#1f2328",
        "gridline": "#e5e7eb", "select_bg": "#c7dbff",
        "row_alt1": "#f9fafb", "row_alt2": "#ffffff",
    },
}
ROW_PALETTE = ["#1a1f27", "#1d1a26", "#192430", "#1a241c",
               "#26201a", "#261a1d", "#182525", "#201a26"]
ROW_PALETTE_LIGHT = ["#ffffff", "#f7f9fc", "#fbf7ff", "#f6fff9",
                     "#fffaf3", "#fff5f5", "#f4fbfb", "#f9f6ff"]

ROW_PALETTES = {
    "cycle": (ROW_PALETTE, ROW_PALETTE_LIGHT),
    "pastel": (
        ["#231d2b", "#1c262b", "#1e2922", "#2b251c", "#2b1d22", "#1f222e"],
        ["#fdf2f8", "#f0f9ff", "#f0fdf4", "#fffbeb", "#fff1f2", "#eef2ff"],
    ),
    "oceanic": (
        ["#0d1e2e", "#102538", "#132c42", "#0f2936", "#12303d"],
        ["#f0f7ff", "#e6f2ff", "#ebf8ff", "#e6fffa", "#edf2f7"],
    ),
    "earth": (
        ["#241d18", "#262119", "#1f2419", "#29201a", "#211d1a"],
        ["#faf6f2", "#f7f3eb", "#f2f5ed", "#fcf5ed", "#f5f2ef"],
    ),
    "mono": (
        ["#141414", "#1b1b1b", "#222222", "#181818"],
        ["#ffffff", "#f4f4f5", "#e4e4e7", "#fafafa"],
    ),
}


LUCIDE_ICONS = {
    "open": (
        '<path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>'
    ),
    "save": (
        '<path d="M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/>'
        '<path d="M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7"/><path d="M7 3v4a1 1 0 0 0 1 1h7"/>'
    ),
    "row_add": (
        '<rect width="18" height="18" x="3" y="3" rx="2"/><path d="M21 9H3"/>'
        '<path d="M12 12v6"/><path d="M9 15h6"/>'
    ),
    "duplicate": (
        '<rect width="14" height="14" x="8" y="8" rx="2" ry="2"/>'
        '<path d="M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2"/>'
    ),
    "trash": (
        '<path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/>'
        '<path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/>'
        '<line x1="10" x2="10" y1="11" y2="17"/><line x1="14" x2="14" y1="11" y2="17"/>'
    ),
    "col_add": (
        '<rect width="6" height="16" x="3" y="4" rx="1.5"/>'
        '<path d="M13 12h8"/><path d="M17 8v8"/>'
    ),
    "col_del": (
        '<rect width="6" height="16" x="3" y="4" rx="1.5"/>'
        '<path d="M13 12h8"/>'
    ),
    "chevron_down": (
        '<path d="m6 9 6 6 6-6"/>'
    ),
    "minus": (
        '<line x1="5" x2="19" y1="12" y2="12"/>'
    ),
    "plus": (
        '<line x1="12" x2="12" y1="5" y2="19"/><line x1="5" x2="19" y1="12" y2="12"/>'
    ),
    "bold": (
        '<path d="M6 12h9a4 4 0 0 1 0 8H7a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h7a4 4 0 0 1 0 8"/>'
    ),
    "italic": (
        '<line x1="19" x2="10" y1="4" y2="4"/><line x1="14" x2="5" y1="20" y2="20"/>'
        '<line x1="15" x2="9" y1="4" y2="20"/>'
    ),
    "underline": (
        '<path d="M6 4v6a6 6 0 0 0 12 0V4"/><line x1="4" x2="20" y1="20" y2="20"/>'
    ),
    "strikethrough": (
        '<path d="M16 4H9a3 3 0 0 0-2.83 4"/><path d="M14 12a4 4 0 0 1 0 8H6"/>'
        '<line x1="4" x2="20" y1="12" y2="12"/>'
    ),
    "code": (
        '<polyline points="16 18 22 12 16 6"/><polyline points="8 6 2 12 8 18"/>'
    ),
    "list_checks": (
        '<path d="m3 17 2 2 4-4"/><path d="m3 7 2 2 4-4"/>'
        '<path d="M13 6h8"/><path d="M13 12h8"/><path d="M13 18h8"/>'
    ),
    "highlighter": (
        '<path d="m9 11-6 6v3h9l3-3"/><path d="m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4"/>'
    ),
    "type_color": (
        '<polyline points="4 7 4 4 20 4 20 7"/><line x1="9" x2="15" y1="20" y2="20"/>'
        '<line x1="12" x2="12" y1="4" y2="20"/>'
    ),
    "remove_format": (
        '<path d="M4 7V4h16v3"/><path d="M5 20h6"/><path d="M13 4 8 20"/><path d="m15 15 5 5"/><path d="m20 15-5 5"/>'
    ),
    "undo": (
        '<path d="M9 14 4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5a5.5 5.5 0 0 1-5.5 5.5H11"/>'
    ),
    "redo": (
        '<path d="m15 14 5-5-5-5"/><path d="M20 9H9.5A5.5 5.5 0 0 0 4 14.5A5.5 5.5 0 0 0 9.5 20H13"/>'
    ),
    "wrap": (
        '<line x1="3" x2="21" y1="6" y2="6"/>'
        '<path d="M3 12h15a3 3 0 1 1 0 6h-4"/><polyline points="16 16 14 18 16 20"/>'
        '<line x1="3" x2="10" y1="18" y2="18"/>'
    ),
    "search": (
        '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>'
    ),
    "palette": (
        '<circle cx="13.5" cy="6.5" r=".5" fill="currentColor"/>'
        '<circle cx="17.5" cy="10.5" r=".5" fill="currentColor"/>'
        '<circle cx="8.5" cy="7.5" r=".5" fill="currentColor"/>'
        '<circle cx="6.5" cy="12.5" r=".5" fill="currentColor"/>'
        '<path d="M12 2C6.5 2 2 6.5 2 12s4.5 10 10 10c.926 0 1.648-.746 1.648-1.688 0-.437-.18-.835-.437-1.125-.29-.289-.438-.652-.438-1.125a1.64 1.64 0 0 1 1.668-1.668h1.996c3.051 0 5.555-2.503 5.555-5.554C21.965 6.012 17.461 2 12 2z"/>'
    ),
    "settings": (
        '<path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z"/>'
        '<circle cx="12" cy="12" r="3"/>'
    ),
}


def make_lucide_icon(name, color="#e6e8eb", size=14):
    body = LUCIDE_ICONS.get(name, "")
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" '
        f'viewBox="0 0 24 24" fill="none" stroke="{color}" '
        f'stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">'
        f'{body}</svg>'
    ).encode("utf-8")
    renderer = QSvgRenderer(QByteArray(svg))
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.Antialiasing)
    renderer.render(painter)
    painter.end()
    return QIcon(pm)


def _rgba(hex_color, alpha):
    """Convert a hex color to an rgba() CSS string with the given alpha."""
    c = QColor(hex_color)
    return f"rgba({c.red()},{c.green()},{c.blue()},{alpha:.3f})"


# ============================================================
# SPELL CHECK ENGINE (HUNSPELL / SPYLLS + MULTI-LANGUAGE)
# ============================================================
try:
    from spylls.hunspell import Dictionary as _HunspellDict
except Exception:
    _HunspellDict = None

try:
    from spellchecker import SpellChecker as _PySpellChecker
except Exception:
    _PySpellChecker = None

# Unicode-aware word tokenizer (supports Latin, Accented Latin, Arabic, Cyrillic, etc.)
_WORD_TOKEN_RE = re.compile(r"[^\W\d_]+(?:['’][^\W\d_]+)*", re.UNICODE)
_SKIP_SPAN_RE = re.compile(
    r'https?://\S+|www\.\S+|[\w.+-]+@[\w-]+\.[\w.-]+|'
    r'==\[#[0-9a-fA-F]{3,8}\]|<[^>]+>|`[^`\n]+`|\b\w+_\w+\b'
)
_RTL_CHAR_RE = re.compile(r'[\u0590-\u08FF\uFB1D-\uFEFF]')
_ARABIC_TASHKEEL_RE = re.compile(r'[\u064B-\u065F\u0670\u0640]')


def is_rtl_text(text) -> bool:
    """Return True if text contains right-to-left script characters (Arabic, Hebrew, Persian, etc.)."""
    if not text or not isinstance(text, str):
        return False
    return bool(_RTL_CHAR_RE.search(text))


def _normalize_arabic(word: str) -> str:
    w = _ARABIC_TASHKEEL_RE.sub("", word)
    w = re.sub(r'[أإآٱ]', 'ا', w)
    w = w.replace('ى', 'ي').replace('ؤ', 'ء').replace('ئ', 'ء')
    return w

SUPPORTED_SPELL_LANGUAGES = [
    ("en", "English (en)"),
    ("ar", "العربية — Arabic (ar)"),
    ("es", "Español — Spanish (es)"),
    ("fr", "Français — French (fr)"),
    ("de", "Deutsch — German (de)"),
    ("pt", "Português — Portuguese (pt)"),
    ("it", "Italiano — Italian (it)"),
    ("ru", "Русский — Russian (ru)"),
    ("nl", "Nederlands — Dutch (nl)"),
    ("tr", "Türkçe — Turkish (tr)"),
    ("pl", "Polski — Polish (pl)"),
    ("sv", "Svenska — Swedish (sv)"),
    ("uk", "Українська — Ukrainian (uk)"),
    ("el", "Ελληνικά — Greek (el)"),
    ("hi", "हिन्दी — Hindi (hi)"),
    ("id", "Bahasa Indonesia (id)"),
    ("vi", "Tiếng Việt — Vietnamese (vi)"),
]

_BUILTIN_COMMON_WORDS = {
    "app", "apps", "ui", "ux", "gui", "cli", "api", "apis", "sdk", "os",
    "sync", "syncs", "syncing", "synced", "unsynced", "autosave", "autosaved",
    "autofit", "autofitting", "autocorrect", "spellcheck", "spellchecker",
    "wysiwyg", "markdown", "emoji", "emojis", "gif", "gifs", "svg", "svgs",
    "png", "jpg", "jpeg", "webp", "pdf", "pdfs", "csv", "xlsx", "json", "xml",
    "exe", "installer", "config", "configs", "preset", "presets",
    "hotkey", "hotkeys", "shortcut", "shortcuts", "plugin", "plugins",
    "addon", "addons", "widget", "widgets", "modal", "modals", "popup", "popups",
    "tooltip", "tooltips", "toolbar", "toolbars", "sidebar", "sidebars",
    "navbar", "scrollbar", "scrollbars", "viewport", "dropdown", "dropdowns",
    "checkbox", "checkboxes", "checklist", "checklists", "todo", "todos",
    "subtask", "subtasks", "kanban", "roadmap", "sprint", "milestone",
    "deadline", "assignee", "onboarding", "dashboard", "analytics",
    "workflow", "changelog", "metadata", "dataset", "timestamp", "timestamps",
    "filename", "filepath", "username", "passcode", "login", "logout", "signup",
    "online", "offline", "wifi", "localhost", "url", "urls", "uri", "uris",
    "http", "https", "hyperlink", "bookmark", "bookmarks", "screenshot",
    "screenshots", "webcam", "smartphone", "laptop", "tablet", "pixel", "pixels",
    "frontend", "backend", "fullstack", "repo", "repos", "commit", "commits",
    "debug", "debugging", "refactor", "refactoring", "async", "await",
    "boolean", "regex", "rgb", "rgba", "hex", "cpu", "gpu", "ram", "ssd", "usb",
    "blog", "vlog", "podcast", "crypto", "blockchain", "unarchive", "rehighlight",
}


def _get_dict_search_dirs():
    dirs = [HERE / "dictionaries"]
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        dirs.append(Path(meipass) / "dictionaries")
    return dirs


class SpellEngine:
    """Multi-language Hunspell (spylls) spell-checker with automatic pyspellchecker fallback."""

    def __init__(self, lang="en", custom_words=None):
        self._lang = lang or "en"
        self._custom = set(_BUILTIN_COMMON_WORDS) | {
            w.strip().lower() for w in (custom_words or []) if w and w.strip()
        }
        self._session_ignored = set()
        self._cache = {}
        self._suggest_cache = {}
        self._hunspell = None
        self._sc = None
        self._extra_hunspells = {}
        self._extra_scs = {}
        self._init_checker(self._lang)

    def _find_hunspell_base(self, lang):
        candidates = [lang]
        if lang == "en":
            candidates.extend(["en_US", "en_GB"])
        elif lang == "ar":
            candidates.extend(["ar_EG", "ar_SA"])
        elif lang == "es":
            candidates.extend(["es_ES", "es_MX"])
        elif lang == "fr":
            candidates.extend(["fr_FR"])
        elif lang == "de":
            candidates.extend(["de_DE"])
        elif lang == "pt":
            candidates.extend(["pt_BR", "pt_PT"])
        for d in _get_dict_search_dirs():
            if not d.is_dir():
                continue
            for code in candidates:
                dic_p = d / f"{code}.dic"
                aff_p = d / f"{code}.aff"
                if dic_p.is_file() and aff_p.is_file():
                    return str(d / code)
        return None

    def _init_checker(self, lang):
        self._lang = (lang or "en").strip()
        self._cache.clear()
        self._suggest_cache.clear()
        self._hunspell = None
        self._sc = None

        # 1. Try full Hunspell dictionary via spylls (300k+ morphological forms)
        if _HunspellDict is not None:
            base = self._find_hunspell_base(self._lang)
            if base:
                try:
                    self._hunspell = _HunspellDict.from_files(base)
                    return
                except Exception:
                    self._hunspell = None

        # 2. Fallback to pyspellchecker if installed for this language
        if _PySpellChecker is not None:
            try:
                self._sc = _PySpellChecker(language=self._lang)
                if self._custom:
                    self._sc.word_frequency.load_words(list(self._custom))
            except Exception:
                self._sc = None

    def set_language(self, lang):
        if (lang or "en").strip() != self._lang:
            self._init_checker((lang or "en").strip())

    def sync_custom_words(self, words):
        self._custom = set(_BUILTIN_COMMON_WORDS) | {
            w.strip().lower() for w in (words or []) if w and w.strip()
        }
        self._cache.clear()
        self._suggest_cache.clear()
        if self._sc is not None and self._custom:
            try:
                self._sc.word_frequency.load_words(list(self._custom))
            except Exception:
                pass

    def add_to_dictionary(self, word):
        w = (word or "").strip().lower()
        if not w:
            return
        self._custom.add(w)
        self._cache[w] = True
        self._suggest_cache.pop(w, None)
        if self._sc is not None:
            try:
                self._sc.word_frequency.load_words([w])
            except Exception:
                pass

    def ignore_word(self, word):
        w = (word or "").strip().lower()
        if not w:
            return
        self._session_ignored.add(w)
        self._cache[w] = True

    def _get_script_checker(self, token):
        """Auto-route tokens by script (e.g. Arabic -> 'ar', Cyrillic -> 'ru', Latin -> primary)."""
        ch = token[0]
        code = ord(ch)
        target_lang = None
        if 0x0600 <= code <= 0x06FF or 0x0750 <= code <= 0x08FF:
            target_lang = "ar"
        elif 0x0400 <= code <= 0x04FF:
            target_lang = "ru"
        elif 0x0370 <= code <= 0x03FF:
            target_lang = "el"
        elif 0x0900 <= code <= 0x097F:
            target_lang = "hi"
        elif "a" <= ch.lower() <= "z" and self._lang not in ("en", "es", "fr", "de", "pt", "it", "nl", "tr", "pl", "sv", "id", "vi"):
            target_lang = "en"

        if not target_lang or target_lang == self._lang:
            return self._hunspell, self._sc

        if target_lang not in self._extra_hunspells and target_lang not in self._extra_scs:
            hs, sc = None, None
            if _HunspellDict is not None:
                base = self._find_hunspell_base(target_lang)
                if base:
                    try:
                        hs = _HunspellDict.from_files(base)
                    except Exception:
                        hs = None
            if hs is None and _PySpellChecker is not None:
                try:
                    sc = _PySpellChecker(language=target_lang)
                except Exception:
                    sc = None
            self._extra_hunspells[target_lang] = hs
            self._extra_scs[target_lang] = sc

        return self._extra_hunspells.get(target_lang), self._extra_scs.get(target_lang)

    def _lookup_in_pair(self, hs, sc, token):
        if hs is not None:
            try:
                if hs.lookup(token):
                    return True
            except Exception:
                pass
        if sc is not None:
            try:
                if len(sc.unknown([token.lower()])) == 0:
                    return True
            except Exception:
                pass
        return False

    def _lookup_raw(self, token):
        hs, sc = self._get_script_checker(token)
        if hs is None and sc is None:
            return True
        if self._lookup_in_pair(hs, sc, token):
            return True
        # Arabic normalization fallback (strips tashkeel & normalizes hamza/alef/ya)
        if _RTL_CHAR_RE.search(token):
            norm_ar = _normalize_arabic(token)
            if norm_ar and norm_ar != token and self._lookup_in_pair(hs, sc, norm_ar):
                return True
        return False

    def is_correct(self, word):
        if self._hunspell is None and self._sc is None:
            return True
        if not word or len(word) <= 1:
            return True
        if any(ch.isdigit() for ch in word):
            return True
        if any("A" <= ch <= "Z" for ch in word) and word.isupper():
            return True
        if len(word) > 2 and any("a" <= ch <= "z" for ch in word[:1]) and any("A" <= ch <= "Z" for ch in word[1:]):
            return True

        norm = word.replace("’", "'")
        lw = norm.lower()
        if lw in self._custom or lw in self._session_ignored:
            return True
        hit = self._cache.get(norm)
        if hit is not None:
            return hit

        ok = self._lookup_raw(norm)
        if not ok and norm != lw:
            ok = self._lookup_raw(lw)
        if not ok and lw.endswith("'s") and len(lw) > 3:
            base = lw[:-2]
            ok = (base in self._custom) or self._lookup_raw(base)

        self._cache[norm] = ok
        return ok

    def suggestions(self, word, limit=5):
        if not word:
            return []
        key = word.lower()
        if key in self._suggest_cache:
            return self._suggest_cache[key][:limit]
        hs, sc = self._get_script_checker(word)
        res = []
        if hs is not None:
            try:
                res = list(hs.suggest(word))[:8]
            except Exception:
                res = []
        elif sc is not None:
            try:
                cands = sc.candidates(key)
                if cands:
                    ranked = sorted(
                        cands,
                        key=lambda c: (-sc.word_frequency[c], abs(len(c) - len(key))),
                    )
                    if word[0].isupper():
                        ranked = [c.capitalize() for c in ranked]
                    res = ranked[:8]
            except Exception:
                res = []
        self._suggest_cache[key] = res
        return res[:limit]

    def autocorrect_word(self, word):
        if (self._hunspell is None and self._sc is None) or self.is_correct(word):
            return None
        suggs = self.suggestions(word, limit=1)
        if not suggs:
            return None
        corr = suggs[0]
        if corr.lower() == word.lower():
            return None
        return corr

    def find_misspelled_spans(self, text):
        """Return [(start, length, word), ...] for misspelled words in text."""
        if (self._hunspell is None and self._sc is None) or not text:
            return []
        skip_ranges = [(m.start(), m.end()) for m in _SKIP_SPAN_RE.finditer(text)]
        out = []
        for m in _WORD_TOKEN_RE.finditer(text):
            s, e = m.start(), m.end()
            if any(ks <= s and e <= ke for ks, ke in skip_ranges):
                continue
            w = m.group(0)
            if not self.is_correct(w):
                out.append((s, e - s, w))
        return out


class SpellHighlighter(QSyntaxHighlighter):
    """Draws Windows Notepad-style red wavy underlines inside RichCellEditor."""

    def __init__(self, doc, get_spell_engine, is_enabled):
        super().__init__(doc)
        self._get_spell_engine = get_spell_engine
        self._is_enabled = is_enabled
        self._fmt = QTextCharFormat()
        self._fmt.setUnderlineStyle(QTextCharFormat.SpellCheckUnderline)
        self._fmt.setUnderlineColor(QColor("#ef4444"))

    def highlightBlock(self, text):
        if not self._is_enabled or not self._is_enabled():
            return
        eng = self._get_spell_engine() if self._get_spell_engine else None
        if eng is None:
            return
        for start, length, _ in eng.find_misspelled_spans(text):
            self.setFormat(start, length, self._fmt)


# ============================================================
# MARKDOWN <-> WYSIWYG HTML CONVERTERS
# ============================================================
_MD_SYNTAX_RE = re.compile(
    r'(\*\*[^*\n]+\*\*|\*[^*\n]+\*|~~[^~\n]+~~|==[^=\n]+==|`[^`\n]+`|'
    r'<u>.*?</u>|<span\s+style="[^"]*">.*?</span>|^\s*-\s+\[[ xX]\]\s+|^\s*[-*]\s+)',
    re.MULTILINE | re.DOTALL,
)


def has_markdown_formatting(text):
    if not text or not isinstance(text, str):
        return False
    return bool(_MD_SYNTAX_RE.search(text))


def md_to_html(text, default_fg="#e6e8eb", code_bg="rgba(255,255,255,0.08)", hl_bg="#fde047", hl_fg="#111827"):
    """Non-recursive Markdown + inline color/highlight converter into Qt-safe HTML."""
    if text is None:
        return ""
    s = str(text)
    if not s:
        return ""

    preserved = []

    def _stash(html_snippet):
        idx = len(preserved)
        preserved.append(html_snippet)
        return f"\x00STASH{idx}\x00"

    def _format_inline(chunk):
        c = html.escape(chunk)
        c = re.sub(
            r'`([^`\n]+)`',
            lambda m: _stash(
                f'<span style="font-family:Consolas,monospace;background-color:{code_bg};">'
                f'{m.group(1)}</span>'
            ),
            c,
        )

        def _repl_hl(m):
            custom_c = m.group(1)
            body = m.group(2)
            bg = custom_c if custom_c else hl_bg
            qc = QColor(bg)
            fg = "#111827" if (qc.isValid() and (0.299 * qc.red() + 0.587 * qc.green() + 0.114 * qc.blue()) > 145) else "#ffffff"
            return f'<span style="background-color:{bg};color:{fg};">{body}</span>'

        c = re.sub(r'==(?:\[(#[0-9a-fA-F]{3,8})\])?([^=\n]+)==', _repl_hl, c)
        c = re.sub(r'\*\*([^*\n]+)\*\*', r'<b>\1</b>', c)
        c = re.sub(r'(?<!\*)\*([^*\n]+)\*(?!\*)', r'<i>\1</i>', c)
        c = re.sub(r'~~([^~\n]+)~~', r'<s>\1</s>', c)
        return c

    # Stash valid safe color spans and <u> tags non-recursively
    def _stash_span(m):
        color_val = m.group(1).strip()
        if not re.match(r'^#[0-9a-fA-F]{3,8}$', color_val):
            return _format_inline(m.group(2))
        inner = _format_inline(m.group(2))
        return _stash(f'<span style="color:{color_val};">{inner}</span>')

    s = re.sub(r'<span\s+style="color:\s*([^";]+);?">(.*?)</span>', _stash_span, s, flags=re.DOTALL)
    s = re.sub(r'<u>(.*?)</u>', lambda m: _stash(f"<u>{_format_inline(m.group(1))}</u>"), s, flags=re.DOTALL)

    s = _format_inline(s)

    lines = s.split("\n")
    out_lines = []
    for ln in lines:
        m_chk = re.match(r'^(\s*)-\s+\[([ xX])\]\s+(.*)$', ln)
        if m_chk:
            indent = "&nbsp;" * (len(m_chk.group(1)) * 2)
            box = "☑" if m_chk.group(2).lower() == "x" else "☐"
            out_lines.append(f"{indent}{box} {m_chk.group(3)}")
            continue
        m_bul = re.match(r'^(\s*)[-*]\s+(.*)$', ln)
        if m_bul:
            indent = "&nbsp;" * (len(m_bul.group(1)) * 2)
            out_lines.append(f"{indent}• {m_bul.group(2)}")
            continue
        out_lines.append(ln)

    res = "<br/>".join(out_lines)
    for idx, snippet in enumerate(preserved):
        res = res.replace(f"\x00STASH{idx}\x00", snippet)
    return res


class _QtHtmlToMdParser(html.parser.HTMLParser):
    """Pure-Python HTML-to-Markdown parser for QTextDocument.toHtml() output."""

    def __init__(self, default_fg=""):
        super().__init__(convert_charrefs=True)
        self.default_fg = (default_fg or "").strip().lower()
        self.in_body = False
        self.lines = []
        self.cur = []
        self.stack = []

    def _cur_state(self):
        st = {"b": False, "i": False, "u": False, "s": False, "code": False, "fg": "", "bg": ""}
        for item in self.stack:
            for k, v in item.items():
                if v:
                    st[k] = v
        return st

    def _parse_style(self, style_str):
        res = {}
        if not style_str:
            return res
        for decl in style_str.split(";"):
            if ":" not in decl:
                continue
            prop, val = decl.split(":", 1)
            prop = prop.strip().lower()
            val = val.strip()
            if prop == "font-weight":
                if val in ("bold", "bolder") or (val.isdigit() and int(val) >= 600):
                    res["b"] = True
            elif prop == "font-style" and val == "italic":
                res["i"] = True
            elif prop == "text-decoration":
                if "underline" in val:
                    res["u"] = True
                if "line-through" in val:
                    res["s"] = True
            elif prop == "font-family":
                vl = val.lower()
                if "consolas" in vl or "courier" in vl or "monospace" in vl:
                    res["code"] = True
            elif prop == "color":
                qc = QColor(val)
                if qc.isValid() and qc.alpha() > 0:
                    hx = qc.name().lower()
                    if hx != self.default_fg:
                        res["fg"] = hx
            elif prop == "background-color":
                qc = QColor(val)
                if qc.isValid() and qc.alpha() > 0:
                    res["bg"] = qc.name().lower()
        return res

    def _flush_line(self):
        line = "".join(self.cur)
        self.cur = []
        if line.startswith("☐ "):
            line = "- [ ] " + line[2:]
        elif line.startswith("☑ "):
            line = "- [x] " + line[2:]
        elif line.startswith("• "):
            line = "- " + line[2:]
        self.lines.append(line)

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "body":
            self.in_body = True
            return
        if not self.in_body:
            return
        if t == "br":
            self._flush_line()
            return
        attr_dict = dict(attrs)
        st = self._parse_style(attr_dict.get("style", ""))
        if t in ("b", "strong"):
            st["b"] = True
        elif t in ("i", "em"):
            st["i"] = True
        elif t == "u":
            st["u"] = True
        elif t in ("s", "strike", "del"):
            st["s"] = True
        elif t == "code":
            st["code"] = True
        self.stack.append(st)

    def handle_endtag(self, tag):
        t = tag.lower()
        if t == "body":
            if self.cur:
                self._flush_line()
            self.in_body = False
            return
        if not self.in_body:
            return
        if t in ("p", "div", "li"):
            self._flush_line()
        if self.stack:
            self.stack.pop()

    def handle_data(self, data):
        if not self.in_body or not data:
            return
        txt = data.replace("\r", "").replace("\n", "")
        if not txt:
            return
        st = self._cur_state()
        seg = txt
        if st["code"] and not (st["b"] or st["i"] or st["u"] or st["s"]):
            seg = f"`{seg}`"
        else:
            if st["b"]:
                seg = f"**{seg}**"
            if st["i"]:
                seg = f"*{seg}*"
            if st["s"]:
                seg = f"~~{seg}~~"
            if st["u"]:
                seg = f"<u>{seg}</u>"
            if st["bg"]:
                seg = f"==[{st['bg']}]{seg}=="
            if st["fg"] and not st["bg"]:
                seg = f'<span style="color:{st["fg"]};">{seg}</span>'
        self.cur.append(seg)


def html_to_md(doc: QTextDocument, default_fg: str = "") -> str:
    """Safely convert a QTextDocument into clean Markdown via pure-Python HTML parsing."""
    if doc is None:
        return ""
    parser = _QtHtmlToMdParser(default_fg=default_fg)
    parser.feed(doc.toHtml())
    parser.close()
    if parser.cur:
        parser._flush_line()
    return "\n".join(parser.lines)


def load_config():
    cfg = copy.deepcopy(CONFIG)
    if CONFIG_FILE.exists():
        try: cfg.update(json.loads(CONFIG_FILE.read_text(encoding="utf-8")))
        except Exception: log_exc()
    return cfg


def save_config(cfg):
    try:
        CONFIG_FILE.write_text(json.dumps(cfg, indent=2, default=str),
                               encoding="utf-8")
    except Exception:
        log_exc()


# ============================================================
# STYLE HELPERS
# ============================================================
def _capture_style(cell):
    try:
        nf = cell.number_format
        f = cell.font; fill = cell.fill; b = cell.border
        is_default = (
            nf == "General"
            and not f.b and not f.i and not f.u
            and (f.sz is None or f.sz in (11, 11.0))
            and (f.color is None or f.color.rgb in (None, "FF000000"))
            and (fill.patternType is None)
            and (b.left.style is None and b.right.style is None
                 and b.top.style is None and b.bottom.style is None))
        if is_default:
            return None
        return {
            "font": copy.copy(f), "fill": copy.copy(fill),
            "border": copy.copy(b), "alignment": copy.copy(cell.alignment),
            "number_format": nf, "protection": copy.copy(cell.protection),
        }
    except Exception:
        return None


def _apply_style(cell, st):
    if not st: return
    try:
        cell.font = copy.copy(st["font"])
        cell.fill = copy.copy(st["fill"])
        cell.border = copy.copy(st["border"])
        cell.alignment = copy.copy(st["alignment"])
        cell.number_format = st["number_format"]
        cell.protection = copy.copy(st["protection"])
    except Exception:
        log_exc()


def _copy_style_row(row):
    return [dict(s) if s else None for s in row]


# ============================================================
# DATA
# ============================================================
class SheetData:
    __slots__ = ("name", "rows", "styles", "hidden_cols", "hidden",
                 "tab_color", "tab_bg_color", "tab_accent", "overrides")
    def __init__(self, name):
        self.name = name
        self.rows = []
        self.styles = []
        self.hidden_cols = set()
        self.hidden = False
        self.tab_color = None
        self.tab_bg_color = None
        self.tab_accent = None
        self.overrides = {}

    def max_cols(self):
        return max((len(r) for r in self.rows), default=0)

    def sync_styles_len(self):
        while len(self.styles) < len(self.rows):
            self.styles.append([])
        while len(self.styles) > len(self.rows):
            self.styles.pop()


class SheetModel(QAbstractTableModel):
    def __init__(self, app, sheet_data):
        super().__init__()
        self.app = app
        self.sheet = sheet_data

    def cfg(self, k, d=None): return self.app.config.get(k, d)
    def theme(self): return THEMES.get(self.cfg("theme", "midnight"), THEMES["midnight"])

    def _font_size_eff(self):
        base = self.sheet.overrides.get("font_size",
                                        self.app.config.get("font_size", 18))
        return max(8, int(round(base * getattr(self.app, "_zoom", 1.0))))

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.sheet.rows)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self.sheet.max_cols()

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role == Qt.DisplayRole:
            return (get_column_letter(section + 1) if orientation == Qt.Horizontal
                    else str(section + 1))
        if role == Qt.TextAlignmentRole:
            return int(Qt.AlignCenter)
        return None

    def _is_header_row(self, r):
        return self.cfg("first_row_is_header", True) and r == 0

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid(): return None
        r, c = index.row(), index.column()
        if r >= len(self.sheet.rows): return None
        row = self.sheet.rows[r]
        val = row[c] if c < len(row) else None
        theme = self.theme()
        is_hdr = self._is_header_row(r)

        if role in (Qt.DisplayRole, Qt.EditRole):
            if val is None: return ""
            if isinstance(val, datetime.datetime):
                return (val.strftime("%Y-%m-%d %H:%M")
                        if (val.hour or val.minute) else val.strftime("%Y-%m-%d"))
            if isinstance(val, datetime.date):
                return val.strftime("%Y-%m-%d")
            if isinstance(val, float) and val.is_integer():
                return str(int(val))
            return str(val)

        if role == Qt.TextAlignmentRole:
            v = {
                "top":    Qt.AlignTop,
                "middle": Qt.AlignVCenter,
                "bottom": Qt.AlignBottom,
            }.get(self.cfg("cell_v_align", "middle"), Qt.AlignVCenter)
            if isinstance(val, bool): return int(Qt.AlignCenter | v)
            if isinstance(val, (int, float)):
                return int(Qt.AlignRight | v)
            if isinstance(val, (datetime.datetime, datetime.date)):
                return int(Qt.AlignCenter | v)
            return int(Qt.AlignLeft | v)

        if role == Qt.FontRole:
            f = QFont(self.cfg("font_family", "Segoe UI"))
            f.setPixelSize(self._font_size_eff())
            if is_hdr and self.cfg("header_bold", True):
                f.setBold(True)
            return f

        if role == Qt.ForegroundRole and is_hdr:
            override = (self.cfg("header_text_color_override", "") or "").strip()
            color = override or theme["header_text"]
            return QBrush(QColor(color))

        if role == Qt.BackgroundRole:
            if is_hdr:
                return QBrush(QColor(theme["header_bg"]))

            dr = r - (1 if self.cfg("first_row_is_header", True) else 0)
            mode = self.cfg("row_coloring", "cycle")

            if mode == "alternate":
                return QBrush(QColor(theme["row_alt1"] if dr % 2 == 0
                                     else theme["row_alt2"]))
            if mode in ROW_PALETTES:
                dark_p, light_p = ROW_PALETTES[mode]
                palette = light_p if self.cfg("theme") == "light" else dark_p
                return QBrush(QColor(palette[dr % len(palette)]))
            return None
        return None

    def flags(self, index):
        if not index.isValid(): return Qt.NoItemFlags
        return Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable

    def setData(self, index, value, role=Qt.EditRole):
        if role != Qt.EditRole or not index.isValid(): return False
        r, c = index.row(), index.column()
        while len(self.sheet.rows) <= r: self.sheet.rows.append([])
        row = self.sheet.rows[r]
        while len(row) <= c: row.append(None)
        old = row[c]
        parsed = self._parse(value, old, c)
        if old == parsed: return False
        self.app.push_undo()
        row[c] = parsed
        self.dataChanged.emit(index, index, [Qt.DisplayRole, Qt.EditRole])
        self.app.mark_dirty()
        if (self.cfg("auto_remove_empty_rows", True)
                and not self._is_header_row(r)
                and self._is_row_empty(r)):
            QTimer.singleShot(10, self.app._cleanup_empty_rows)
        # Real-time sort: if we're sorting by this exact column, re-apply
        # the sort so the row jumps into its correct position immediately.
        self.app._after_cell_edit(c)
        return True

    def _is_row_empty(self, r):
        if r < 0 or r >= len(self.sheet.rows):
            return False
        for v in self.sheet.rows[r]:
            if v is not None and str(v).strip() != "":
                return False
        return True

    def remove_empty_rows(self):
        start = 1 if self.cfg("first_row_is_header", True) else 0
        to_del = [r for r in range(len(self.sheet.rows) - 1, start - 1, -1)
                  if self._is_row_empty(r)]
        if not to_del:
            return 0
        self.beginResetModel()
        for r in to_del:
            del self.sheet.rows[r]
            if r < len(self.sheet.styles):
                del self.sheet.styles[r]
        self.endResetModel()
        self.app.mark_dirty()
        return len(to_del)

    def _parse(self, value, old, col):
        if value is None: return None
        s = str(value).strip()
        if s == "": return None
        if isinstance(old, (datetime.datetime, datetime.date)):
            for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d",
                        "%d/%m/%Y %H:%M", "%d/%m/%Y", "%m/%d/%Y"):
                try:
                    dt = datetime.datetime.strptime(s, fmt)
                    if isinstance(old, datetime.date) and not isinstance(old, datetime.datetime):
                        return dt.date()
                    return dt
                except ValueError: continue
            return s
        if isinstance(old, (int, float)) and not isinstance(old, bool):
            try: return float(s) if ("." in s or "e" in s.lower()) else int(s)
            except ValueError: pass
        if old is None:
            vals = [row[col] for row in self.sheet.rows
                    if col < len(row) and row[col] is not None]
            if vals:
                dh = sum(1 for v in vals
                         if isinstance(v, (datetime.datetime, datetime.date)))
                if dh >= len(vals) * 0.5:
                    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d",
                                "%d/%m/%Y %H:%M", "%d/%m/%Y", "%m/%d/%Y"):
                        try: return datetime.datetime.strptime(s, fmt)
                        except ValueError: continue
        return s

    def _clone_row_styles(self, at):
        n = len(self.sheet.rows)
        if at is None or at >= n:
            src = n - 1
        else:
            src = at - 1
            if src >= 0 and self._is_header_row(src):
                src = at if at < n else None
        if src is None or src < 0 or src >= len(self.sheet.styles):
            return []
        return _copy_style_row(self.sheet.styles[src])

    def add_column(self):
        self.app.push_undo()
        self.beginResetModel()
        for row in self.sheet.rows:
            row.append(None)
        for styles in self.sheet.styles:
            styles.append(None)
        self.endResetModel()
        self.app.mark_dirty()

    def insert_column(self, at):
        self.app.push_undo()
        self.beginResetModel()
        for row in self.sheet.rows:
            row.insert(at, None)
        for styles in self.sheet.styles:
            styles.insert(at, None)
        new_hidden = set()
        for c in self.sheet.hidden_cols:
            new_hidden.add(c + 1 if c >= at else c)
        self.sheet.hidden_cols = new_hidden
        self.endResetModel()
        self.app.mark_dirty()

    def duplicate_column(self, col):
        self.app.push_undo()
        self.beginResetModel()
        for row in self.sheet.rows:
            val = row[col] if col < len(row) else None
            row.insert(col + 1, val)
        for styles in self.sheet.styles:
            st = styles[col] if col < len(styles) else None
            styles.insert(col + 1, _copy_style_row([st])[0] if st else None)
        new_hidden = set()
        for c in self.sheet.hidden_cols:
            new_hidden.add(c + 1 if c > col else c)
        self.sheet.hidden_cols = new_hidden
        self.endResetModel()
        self.app.mark_dirty()

    def delete_column(self, col):
        self.app.push_undo()
        self.beginResetModel()
        for row in self.sheet.rows:
            if col < len(row):
                del row[col]
        for styles in self.sheet.styles:
            if col < len(styles):
                del styles[col]
        new_hidden = set()
        for c in self.sheet.hidden_cols:
            if c == col: continue
            new_hidden.add(c - 1 if c > col else c)
        self.sheet.hidden_cols = new_hidden
        self.endResetModel()
        self.app.mark_dirty()

    def add_row(self, at=None):
        self.app.push_undo()
        self.beginResetModel()
        cols = max(self.columnCount(), 1)
        new_row = [None] * cols
        new_styles = self._clone_row_styles(at)
        if len(new_styles) < cols:
            new_styles += [None] * (cols - len(new_styles))
        if at is None or at >= len(self.sheet.rows):
            self.sheet.rows.append(new_row)
            self.sheet.styles.append(new_styles)
        else:
            self.sheet.rows.insert(at, new_row)
            self.sheet.styles.insert(at, new_styles)
        self.endResetModel()
        self.app.mark_dirty()

    def duplicate_row(self, r):
        if 0 <= r < len(self.sheet.rows):
            self.app.push_undo()
            self.beginResetModel()
            self.sheet.rows.insert(r + 1, list(self.sheet.rows[r]))
            src_styles = (self.sheet.styles[r]
                          if r < len(self.sheet.styles) else [])
            self.sheet.styles.insert(r + 1, _copy_style_row(src_styles))
            self.endResetModel()
            self.app.mark_dirty()

    def delete_row(self, r):
        if 0 <= r < len(self.sheet.rows) and not self._is_header_row(r):
            self.app.push_undo()
            self.beginResetModel()
            del self.sheet.rows[r]
            if r < len(self.sheet.styles):
                del self.sheet.styles[r]
            self.endResetModel()
            self.app.mark_dirty()

    def refresh_style(self):
        if self.sheet.rows and self.columnCount() > 0:
            self.dataChanged.emit(
                self.index(0, 0),
                self.index(len(self.sheet.rows) - 1, self.columnCount() - 1))


class FilterProxy(QSortFilterProxyModel):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.filter_text = ""
        self._sort_order = Qt.AscendingOrder
        self._sort_disabled = True    # start in original order
        self.setSortCaseSensitivity(Qt.CaseInsensitive)
        self.setDynamicSortFilter(False)

    def set_filter(self, text):
        self.filter_text = (text or "").strip().lower()
        self.invalidateFilter()

    def sort(self, column, order=Qt.AscendingOrder):
        self._sort_order = order
        self._sort_disabled = (column < 0)
        super().sort(column, order)

    def clear_sort(self):
        self._sort_disabled = True
        # column -1 restores source order in Qt 6; also invalidate as a safety net
        try:
            super().sort(-1, Qt.AscendingOrder)
        except Exception:
            pass
        self.invalidate()

    def filterAcceptsRow(self, source_row, source_parent):
        if not self.filter_text: return True
        m = self.sourceModel()
        if m is None: return True
        if m.cfg("first_row_is_header", True) and source_row == 0:
            return True
        for c in range(m.columnCount()):
            txt = m.data(m.index(source_row, c, source_parent), Qt.DisplayRole)
            if txt and self.filter_text in str(txt).lower(): return True
        return False

    def lessThan(self, left, right):
        m = self.sourceModel()
        if m is None: return False
        # Keep header row at top regardless of sort order
        if m.cfg("first_row_is_header", True):
            if left.row() == 0 and right.row() != 0:
                return True
            if right.row() == 0 and left.row() != 0:
                return False
        # "Original order" sort — sort by source row index
        if self._sort_disabled:
            return left.row() < right.row()
        lv = m.data(left, Qt.DisplayRole) or ""
        rv = m.data(right, Qt.DisplayRole) or ""
        # Numeric if both sides parse as numbers
        try:
            return float(lv) < float(rv)
        except (ValueError, TypeError):
            pass
        # Date-aware string comparison: try ISO parse
        try:
            ld = datetime.datetime.fromisoformat(str(lv))
            rd = datetime.datetime.fromisoformat(str(rv))
            return ld < rd
        except (ValueError, TypeError):
            pass
        return str(lv).lower() < str(rv).lower()


# ============================================================
# MARKDOWN FLOATING / CONTEXT TOOLBAR
# ============================================================
TEXT_COLOR_SWATCHES = [
    ("Default", None),
    ("Red", "#ef4444"),
    ("Orange", "#f97316"),
    ("Amber", "#eab308"),
    ("Green", "#22c55e"),
    ("Cyan", "#06b6d4"),
    ("Blue", "#3b82f6"),
    ("Purple", "#a855f7"),
    ("Pink", "#ec4899"),
]

HIGHLIGHT_SWATCHES = [
    ("None", None),
    ("Yellow", "#fde047"),
    ("Mint", "#86efac"),
    ("Sky", "#7dd3fc"),
    ("Lavender", "#d8b4fe"),
    ("Peach", "#fdba74"),
    ("Rose", "#fda4af"),
]


class MarkdownFormatBar(QFrame):
    """Theme-matched floating pill toolbar for WYSIWYG Markdown formatting."""

    def __init__(self, parent, get_theme, get_accent, on_action):
        super().__init__(parent, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowDoesNotAcceptFocus)
        self.setAttribute(Qt.WA_TranslucentBackground, False)
        self._get_theme = get_theme
        self._get_accent = get_accent
        self._on_action = on_action
        self.setObjectName("mdFormatBar")

        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 4, 6, 4)
        lay.setSpacing(3)

        self._btns = {}
        items = [
            ("bold", "Bold (Ctrl+B)"),
            ("italic", "Italic (Ctrl+I)"),
            ("underline", "Underline (Ctrl+U)"),
            ("strikethrough", "Strikethrough (Ctrl+Shift+X)"),
            ("code", "Inline Code (Ctrl+E)"),
            ("list_checks", "Toggle Checklist (Ctrl+Shift+L)"),
            ("type_color", "Font Color"),
            ("highlighter", "Highlight Color"),
            ("remove_format", "Clear Formatting"),
        ]
        for key, tip in items:
            b = QToolButton(self)
            b.setObjectName("mdFmtBtn")
            b.setToolTip(tip)
            b.setCursor(Qt.PointingHandCursor)
            b.setFixedSize(28, 28)
            b.setIconSize(QSize(15, 15))
            if key == "type_color":
                b.clicked.connect(lambda checked=False, btn=b: self._open_swatch_menu(btn, is_highlight=False))
            elif key == "highlighter":
                b.clicked.connect(lambda checked=False, btn=b: self._open_swatch_menu(btn, is_highlight=True))
            else:
                b.clicked.connect(lambda checked=False, k=key: self._on_action(k, None))
            lay.addWidget(b)
            self._btns[key] = b

        self.apply_theme()

    def apply_theme(self):
        t = self._get_theme()
        acc = self._get_accent()
        self.setStyleSheet(f"""
            QFrame#mdFormatBar {{
                background: {t['panel']};
                border: 1px solid {t['border']};
                border-radius: 14px;
            }}
            QToolButton#mdFmtBtn {{
                background: transparent;
                border: 1px solid transparent;
                border-radius: 8px;
                padding: 0px;
            }}
            QToolButton#mdFmtBtn:hover {{
                background: {t['header_bg']};
                border-color: {acc};
            }}
            QToolButton#mdFmtBtn:pressed {{
                background: {acc};
            }}
        """)
        for key, btn in self._btns.items():
            btn.setIcon(make_lucide_icon(key, t["text"], 15))

    def _open_swatch_menu(self, anchor_btn, is_highlight=False):
        t = self._get_theme()
        menu = QMenu(self)
        menu.setStyleSheet(f"""
            QMenu {{ background:{t['panel']}; color:{t['text']}; border:1px solid {t['border']}; padding:6px; border-radius:10px; }}
            QMenu::item {{ padding:5px 14px; border-radius:6px; }}
            QMenu::item:selected {{ background:{t['select_bg']}; color:#ffffff; }}
        """)
        swatches = HIGHLIGHT_SWATCHES if is_highlight else TEXT_COLOR_SWATCHES
        action_key = "highlight" if is_highlight else "text_color"
        for name, hex_val in swatches:
            pm = QPixmap(14, 14)
            pm.fill(Qt.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.Antialiasing)
            if hex_val:
                p.setBrush(QColor(hex_val))
                p.setPen(QPen(QColor(t["border"]), 1))
            else:
                p.setBrush(Qt.NoBrush)
                p.setPen(QPen(QColor(t["text_dim"]), 1.5))
            p.drawRoundedRect(1, 1, 12, 12, 3, 3)
            if not hex_val:
                p.drawLine(2, 12, 12, 2)
            p.end()
            act = menu.addAction(QIcon(pm), name)
            act.triggered.connect(lambda checked=False, v=hex_val: self._on_action(action_key, v))

        menu.addSeparator()
        custom_act = menu.addAction("Custom Color…")
        custom_act.triggered.connect(lambda: self._pick_custom(action_key))
        menu.exec(anchor_btn.mapToGlobal(anchor_btn.rect().bottomLeft()))

    def _pick_custom(self, action_key):
        c = QColorDialog.getColor(QColor("#3b82f6"), self, "Pick Formatting Color")
        if c.isValid():
            self._on_action(action_key, c.name())


# ============================================================
# TOAST
# ============================================================
class Toast(QLabel):
    def __init__(self, parent):
        super().__init__(parent)
        self.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.hide()
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.hide)

    def show_msg(self, text, ms=1800, color="#2d8a4e"):
        self.setText(text)
        self.setStyleSheet(
            f"QLabel {{ background:{color}; color:white; padding:10px 20px;"
            f" border-radius:10px; font-size:15px; font-weight:600; }}")
        self.adjustSize()
        p = self.parent()
        if p:
            self.move(max((p.width() - self.width()) // 2, 10),
                      max(p.height() - self.height() - 55, 10))
        self.show(); self.raise_()
        self._timer.start(ms)


# ============================================================
# SETTINGS DIALOG
# ============================================================
class SettingsDialog(QDialog):
    """Tabbed settings dialog — Appearance · Table Layout · Selection ·
    Behavior · Advanced. Each tab is independently scrollable so the
    dialog never grows past the screen even as more settings are added."""

    def __init__(self, parent, cfg):
        super().__init__(parent)
        self.setWindowTitle("Settings")
        self.setMinimumSize(880, 690)
        self._cfg = cfg
        self._reset_requested = False

        outer = QVBoxLayout(self)
        outer.setContentsMargins(10, 10, 10, 10)
        outer.setSpacing(10)

        self.tabs = QTabWidget()
        outer.addWidget(self.tabs, 1)

        self._build_appearance_tab()
        self._build_table_tab()
        self._build_selection_tab()
        self._build_behavior_tab()
        self._build_shortcuts_tab()
        self._build_advanced_tab()

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        outer.addWidget(bb)

    # ---- helpers ----
    def _add_tab(self, title):
        """Creates a scrollable tab with a QFormLayout and returns the layout."""
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        w = QWidget()
        form = QFormLayout(w)
        form.setContentsMargins(20, 20, 20, 20)
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)
        scroll.setWidget(w)
        self.tabs.addTab(scroll, title)
        return form

    def _section(self, form, title):
        """Bold section heading inside a form."""
        lbl = QLabel(f"<b>{title}</b>")
        lbl.setStyleSheet("margin-top: 6px;")
        form.addRow(lbl)

    def _color_row(self, initial_hex, fallback_hex):
        """Returns (layout, lineedit) for a color picker row."""
        edit = QLineEdit(initial_hex or "")
        edit.setPlaceholderText("(default)")
        btn = QPushButton("Pick…")
        btn.clicked.connect(
            lambda: self._pick_color(edit, fallback_hex))
        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        row.addWidget(edit, 1)
        row.addWidget(btn)
        return row, edit

    def _pick_color(self, target_field, fallback_hex):
        cur = target_field.text().strip() or fallback_hex
        c = QColorDialog.getColor(QColor(cur), self, "Pick color")
        if c.isValid():
            target_field.setText(c.name())

    def _pick_accent(self):
        c = QColorDialog.getColor(
            QColor(self.accent.text() or "#3b82f6"), self, "Accent color")
        if c.isValid():
            self.accent.setText(c.name())

    def _pick_grid_color(self):
        cur = self.grid_color.text().strip() or "#2a3038"
        c = QColorDialog.getColor(QColor(cur), self, "Grid line color")
        if c.isValid():
            self.grid_color.setText(c.name())

    def _browse(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "Select file", "", "Excel Files (*.xlsx *.xlsm)")
        if p:
            self.file_path.setText(p)

    # ================================================================
    # TAB 1 — Appearance
    # ================================================================
    def _build_appearance_tab(self):
        cfg = self._cfg
        form = self._add_tab("Appearance")

        self._section(form, "Theme")

        self.theme = QComboBox()
        self.theme.addItems(list(THEMES.keys()))
        self.theme.setCurrentText(cfg.get("theme", "midnight"))
        form.addRow("Theme:", self.theme)

        self.accent = QLineEdit(cfg.get("accent_color", "#3b82f6"))
        acc_btn = QPushButton("Pick…")
        acc_btn.clicked.connect(self._pick_accent)
        acc_row = QHBoxLayout()
        acc_row.setContentsMargins(0, 0, 0, 0)
        acc_row.addWidget(self.accent, 1)
        acc_row.addWidget(acc_btn)
        form.addRow("Accent color:", acc_row)

        self._section(form, "Header row")

        self.header_bold = QCheckBox()
        self.header_bold.setChecked(cfg.get("header_bold", True))
        self.header_bold.setToolTip(
            "Bold the first row (column headers). Off = same weight as data.")
        form.addRow("Header row bold:", self.header_bold)

        ht_row, self.header_text_color = self._color_row(
            cfg.get("header_text_color_override", ""), "#c9ced6")
        form.addRow("Header text color:", ht_row)

        self._section(form, "Typography")

        self.font_family = QComboBox()
        self.font_family.addItems(sorted(QFontDatabase.families()))
        self.font_family.setCurrentText(cfg.get("font_family", "Segoe UI"))
        form.addRow("Font family:", self.font_family)

        self.font_size = QSpinBox()
        self.font_size.setRange(8, 72)
        self.font_size.setValue(int(cfg.get("font_size", 18)))
        form.addRow("Font size:", self.font_size)

        self._section(form, "Rows")

        self.row_height = QSpinBox()
        self.row_height.setRange(16, 300)
        self.row_height.setValue(int(cfg.get("row_height", 38)))
        form.addRow("Row height:", self.row_height)

        self.header_row_height = QSpinBox()
        self.header_row_height.setRange(0, 300)
        self.header_row_height.setValue(
            int(cfg.get("header_row_height", 0)))
        self.header_row_height.setSpecialValueText("(same as rows)")
        self.header_row_height.setToolTip(
            "Height of the header row (row 0). 0 = same as regular rows.")
        form.addRow("Header row height:", self.header_row_height)

        self._section(form, "Row coloring")

        self.row_coloring = QComboBox()
        self.row_coloring.addItems(
            ["off", "alternate", "cycle", "pastel", "oceanic", "earth", "mono"])
        self.row_coloring.setCurrentText(cfg.get("row_coloring", "cycle"))
        form.addRow("Row coloring:", self.row_coloring)

        self.apply_all = QCheckBox()
        self.apply_all.setChecked(cfg.get("apply_to_all_sheets", True))
        self.apply_all.setToolTip(
            "ON = appearance settings affect every tab.\n"
            "OFF = only the current tab (stored as overrides).")
        form.addRow("Apply to all tabs:", self.apply_all)

    # ================================================================
    # TAB 2 — Table Layout
    # ================================================================
    def _build_table_tab(self):
        cfg = self._cfg
        form = self._add_tab("Table Layout")

        self._section(form, "Structure")

        self.first_hdr = QCheckBox()
        self.first_hdr.setChecked(cfg.get("first_row_is_header", True))
        form.addRow("First row is header:", self.first_hdr)

        self.wrap = QCheckBox()
        self.wrap.setChecked(cfg.get("wrap_text", False))
        form.addRow("Wrap text:", self.wrap)

        self.max_row_h = QSpinBox()
        self.max_row_h.setRange(0, 2000)
        self.max_row_h.setValue(int(cfg.get("max_row_height", 0)))
        self.max_row_h.setSpecialValueText("(unlimited)")
        self.max_row_h.setToolTip(
            "Maximum row height when Wrap Text is enabled.\n"
            "0 = unlimited so multi-line text never gets cut off.")
        form.addRow("Max row height (wrap):", self.max_row_h)

        self.frozen = QCheckBox()
        self.frozen.setChecked(cfg.get("frozen_first_col", False))
        form.addRow("Freeze first column:", self.frozen)

        self.cell_v_align = QComboBox()
        self.cell_v_align.addItems(["top", "middle", "bottom"])
        self.cell_v_align.setCurrentText(cfg.get("cell_v_align", "middle"))
        self.cell_v_align.setToolTip(
            "Vertical alignment of text inside each cell.")
        form.addRow("Cell text alignment:", self.cell_v_align)

        self._section(form, "Headers")

        self.show_rows = QCheckBox()
        self.show_rows.setChecked(cfg.get("show_row_numbers", True))
        form.addRow("Show row numbers:", self.show_rows)

        self.row_header_width = QSpinBox()
        self.row_header_width.setRange(20, 200)
        self.row_header_width.setValue(
            int(cfg.get("row_header_width", 40)))
        form.addRow("Row header width:", self.row_header_width)

        self.show_cols = QCheckBox()
        self.show_cols.setChecked(cfg.get("show_col_letters", True))
        form.addRow("Show column letters:", self.show_cols)

        self._section(form, "Grid")

        self.show_grid = QCheckBox()
        self.show_grid.setChecked(cfg.get("show_gridlines", True))
        form.addRow("Show gridlines:", self.show_grid)

        gc_row, self.grid_color = self._color_row(
            cfg.get("grid_line_color", ""), "#2a3038")
        # replace the default picker to keep our custom grid picker
        gc_row.itemAt(1).widget().clicked.disconnect()
        gc_row.itemAt(1).widget().clicked.connect(self._pick_grid_color)
        form.addRow("Grid line color:", gc_row)

        self.grid_width = QSpinBox()
        self.grid_width.setRange(0, 5)
        self.grid_width.setValue(int(cfg.get("grid_line_width", 1)))
        self.grid_width.setToolTip("0 = hidden, 1 = thin, 2–5 = thicker")
        form.addRow("Grid line width:", self.grid_width)

        self._section(form, "Columns")

        self.max_w = QSpinBox()
        self.max_w.setRange(100, 2000)
        self.max_w.setValue(int(cfg.get("max_col_width", 420)))
        form.addRow("Max column width:", self.max_w)

        self.min_w = QSpinBox()
        self.min_w.setRange(20, 400)
        self.min_w.setValue(int(cfg.get("min_col_width", 70)))
        form.addRow("Min column width:", self.min_w)

        self.autofit_on_open = QCheckBox()
        self.autofit_on_open.setChecked(
            cfg.get("autofit_on_open", True))
        self.autofit_on_open.setToolTip(
            "Auto-fit columns when a tab has no saved width yet.\n"
            "Off = keep the file's own widths on first open.")
        form.addRow("Autofit columns on open:", self.autofit_on_open)

        self.remember_col_widths = QCheckBox()
        self.remember_col_widths.setChecked(
            cfg.get("remember_col_widths", True))
        self.remember_col_widths.setToolTip(
            "Persist column widths you drag between sessions.\n"
            "Off = widths reset to the file's defaults each open.")
        form.addRow("Remember column widths:", self.remember_col_widths)

    # ================================================================
    # TAB 3 — Selection
    # ================================================================
    def _build_selection_tab(self):
        cfg = self._cfg
        form = self._add_tab("Selection")

        self._section(form, "Selection fill")

        sb_row, self.select_bg = self._color_row(
            cfg.get("select_bg_override", ""), "#26406b")
        form.addRow("Selection background:", sb_row)

        sf_row, self.select_fg = self._color_row(
            cfg.get("select_fg_override", ""), "#ffffff")
        form.addRow("Selection text color:", sf_row)

        self._section(form, "Selection border")

        self.select_border = QCheckBox()
        self.select_border.setChecked(cfg.get("select_border", True))
        self.select_border.setToolTip(
            "Adds a visible border around selected cells — helps when\n"
            "selection fill happens to match a row color.")
        form.addRow("Draw selection border:", self.select_border)

        sbc_row, self.select_border_color = self._color_row(
            cfg.get("select_border_color", ""), "#3b82f6")
        form.addRow("Border color:", sbc_row)

        self.select_border_width = QSpinBox()
        self.select_border_width.setRange(0, 6)
        self.select_border_width.setValue(
            int(cfg.get("select_border_width", 2)))
        form.addRow("Border width:", self.select_border_width)

        self._section(form, "Row number colors")

        self.row_header_match = QCheckBox()
        self.row_header_match.setChecked(
            cfg.get("row_header_match_row", False))
        self.row_header_match.setToolTip(
            "Row numbers on the left take the row's own color.\n"
            "Helps trace a row across the table when scrolling.")
        form.addRow("Row numbers match row color:", self.row_header_match)

        rht_row, self.row_header_text = self._color_row(
            cfg.get("row_header_text_color", ""), "#8a9199")
        form.addRow("Row number text color:", rht_row)

    # ================================================================
    # TAB 4 — Behavior
    # ================================================================
    def _build_behavior_tab(self):
        cfg = self._cfg
        form = self._add_tab("Behavior")

        self._section(form, "Editing")

        self.edit_trigger = QComboBox()
        self.edit_trigger.addItems(["double", "any", "both"])
        self.edit_trigger.setCurrentText(cfg.get("edit_trigger", "both"))
        self.edit_trigger.setToolTip(
            "double  = double-click a cell to edit\n"
            "any     = start typing on a focused cell\n"
            "both    = either works")
        form.addRow("Edit trigger:", self.edit_trigger)

        self.confirm_delete = QCheckBox()
        self.confirm_delete.setChecked(cfg.get("confirm_delete", False))
        form.addRow("Confirm before deleting row:", self.confirm_delete)

        self.auto_remove_empty = QCheckBox()
        self.auto_remove_empty.setChecked(
            cfg.get("auto_remove_empty_rows", True))
        self.auto_remove_empty.setToolTip(
            "Automatically remove completely blank rows while editing.")
        form.addRow("Auto-remove empty rows:", self.auto_remove_empty)

        self._section(form, "Spell Check & Auto-Correct")

        self.spell_check_cb = QCheckBox()
        self.spell_check_cb.setChecked(cfg.get("spell_check", True))
        self.spell_check_cb.setToolTip(
            "Underline misspelled words with red wavy lines in both view and edit mode.")
        form.addRow("Auto spell check:", self.spell_check_cb)

        self.spell_autocorrect_cb = QCheckBox()
        self.spell_autocorrect_cb.setChecked(cfg.get("spell_autocorrect", False))
        self.spell_autocorrect_cb.setToolTip(
            "Automatically correct clear typos when pressing Space or punctuation.")
        form.addRow("Auto-correct typos:", self.spell_autocorrect_cb)

        self.spell_lang_combo = QComboBox()
        self.spell_lang_combo.setEditable(True)
        seen_codes = set()
        for code, label in SUPPORTED_SPELL_LANGUAGES:
            self.spell_lang_combo.addItem(label, code)
            seen_codes.add(code.lower())
        # Auto-discover any extra .dic/.aff files placed in src/dictionaries/
        for d in _get_dict_search_dirs():
            if d.is_dir():
                for dic_file in sorted(d.glob("*.dic")):
                    stem = dic_file.stem
                    if (d / f"{stem}.aff").is_file() and stem.lower() not in seen_codes:
                        self.spell_lang_combo.addItem(f"Custom ({stem})", stem)
                        seen_codes.add(stem.lower())
        cur_lang = (cfg.get("spell_language", "en") or "en").strip()
        idx_found = self.spell_lang_combo.findData(cur_lang)
        if idx_found >= 0:
            self.spell_lang_combo.setCurrentIndex(idx_found)
        else:
            self.spell_lang_combo.setEditText(cur_lang)
        self.spell_lang_combo.setToolTip(
            "Select a language or drop any Hunspell .dic + .aff pair into the 'dictionaries' folder."
        )
        form.addRow("Dictionary language:", self.spell_lang_combo)

        self.custom_dict_edit = QLineEdit()
        self.custom_dict_edit.setPlaceholderText("Comma-separated words (e.g. FlickerView, PySide6)")
        self.custom_dict_edit.setText(", ".join(cfg.get("custom_dictionary", []) or []))
        self.custom_dict_edit.setToolTip("Words saved here will never be flagged as misspelled.")
        form.addRow("Custom dictionary:", self.custom_dict_edit)

        self._section(form, "Session")

        self.save_zoom = QCheckBox()
        self.save_zoom.setChecked(cfg.get("save_zoom", True))
        self.save_zoom.setToolTip(
            "Persist zoom level between sessions. Turn off to always\n"
            "start at 100%.")
        form.addRow("Remember zoom on close:", self.save_zoom)

        self._section(form, "On open")

        self.default_sort_col = QSpinBox()
        self.default_sort_col.setRange(-1, 999)
        self.default_sort_col.setValue(
            int(cfg.get("default_sort_col", -1)))
        self.default_sort_col.setSpecialValueText("(none)")
        self.default_sort_col.setToolTip(
            "Column to sort by when a file opens.\n"
            "-1 = unsorted; 0 = A; 1 = B; 2 = C; …\n"
            "Users can still click headers to sort manually.")
        form.addRow("Default sort column:", self.default_sort_col)

        self.default_sort_desc = QCheckBox()
        self.default_sort_desc.setChecked(
            cfg.get("default_sort_desc", False))
        form.addRow("Default sort descending:", self.default_sort_desc)

        self._section(form, "Safety")

        self.confirm_exit_unsaved = QCheckBox()
        self.confirm_exit_unsaved.setChecked(
            cfg.get("confirm_exit_unsaved", True))
        self.confirm_exit_unsaved.setToolTip(
            "Prompt to save before closing with unsaved changes.\n"
            "Off = close silently (unsaved changes are lost).")
        form.addRow("Confirm exit with unsaved changes:",
                    self.confirm_exit_unsaved)

    # ================================================================
    # TAB 5 — Shortcuts
    # ================================================================
    def _build_shortcuts_tab(self):
        cfg = self._cfg
        form = self._add_tab("Shortcuts")

        self._section(form, "Cell Editor Keys")

        self.cell_newline_key = QComboBox()
        self.cell_newline_key.addItems(["Shift+Enter", "Alt+Enter"])
        self.cell_newline_key.setCurrentText(
            cfg.get("cell_newline_key", "Shift+Enter"))
        self.cell_newline_key.setToolTip(
            "Enter confirms your edit and moves down.\n"
            "This key inserts a new line inside the cell.")
        form.addRow("New line inside cell:", self.cell_newline_key)

        self.enter_appends_row = QCheckBox()
        self.enter_appends_row.setChecked(
            cfg.get("enter_appends_row", True))
        self.enter_appends_row.setToolTip(
            "When pressing Enter on the last row, automatically add a new row below.")
        form.addRow("Enter on last row adds row:", self.enter_appends_row)

        self._section(form, "Row & Editing Shortcuts")

        saved_sc = copy.deepcopy(DEFAULT_SHORTCUTS)
        saved_sc.update(cfg.get("shortcuts", {}) or {})
        self._shortcut_edits = {}

        labels = [
            ("add_row",          "Add row at end:"),
            ("insert_row_above", "Insert row above:"),
            ("insert_row_below", "Insert row below:"),
            ("duplicate_row",    "Duplicate row(s):"),
            ("delete_row",       "Delete row(s):"),
            ("undo",             "Undo:"),
            ("redo",             "Redo:"),
            ("find",             "Search / Find:"),
            ("settings",         "Open Settings:"),
            ("zoom_in",          "Zoom in:"),
            ("zoom_out",         "Zoom out:"),
            ("zoom_reset",       "Reset zoom:"),
            ("open_file",        "Open file:"),
            ("save_file",        "Save file:"),
        ]

        for key, label in labels:
            kse = QKeySequenceEdit(QKeySequence(saved_sc.get(key, "")))
            clear_btn = QPushButton("Clear")
            clear_btn.setStyleSheet("padding: 5px 12px;")
            clear_btn.setMinimumWidth(78)
            clear_btn.clicked.connect(lambda checked=False, e=kse: e.clear())
            def_btn = QPushButton("Default")
            def_btn.setStyleSheet("padding: 5px 12px;")
            def_btn.setMinimumWidth(92)
            def_btn.clicked.connect(
                lambda checked=False, e=kse, k=key: e.setKeySequence(
                    QKeySequence(DEFAULT_SHORTCUTS[k])))
            row = QHBoxLayout()
            row.setContentsMargins(0, 0, 0, 0)
            row.setSpacing(6)
            row.addWidget(kse, 1)
            row.addWidget(clear_btn)
            row.addWidget(def_btn)
            form.addRow(label, row)
            self._shortcut_edits[key] = kse

    # ================================================================
    # TAB 6 — Advanced
    # ================================================================
    def _build_advanced_tab(self):
        cfg = self._cfg
        form = self._add_tab("Advanced")

        self._section(form, "Visibility")

        self.show_toolbar = QCheckBox()
        self.show_toolbar.setChecked(cfg.get("show_toolbar", True))
        self.show_toolbar.setToolTip(
            "Hide the top toolbar. Settings remains accessible via\n"
            "the menu (View → Settings) or Ctrl+,")
        form.addRow("Show toolbar:", self.show_toolbar)

        self.show_statusbar = QCheckBox()
        self.show_statusbar.setChecked(cfg.get("show_statusbar", True))
        form.addRow("Show status bar:", self.show_statusbar)

        self._section(form, "Saving")

        self.backup = QCheckBox()
        self.backup.setChecked(cfg.get("auto_backup", False))
        self.backup.setToolTip(
            "Copies the file to <name>.bak next to it before every save.")
        form.addRow("Auto-backup on save:", self.backup)

        self._section(form, "File")

        self.file_path = QLineEdit(cfg.get("file_path", ""))
        b = QPushButton("Browse")
        b.clicked.connect(self._browse)
        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        row.addWidget(self.file_path, 1)
        row.addWidget(b)
        form.addRow("Default file:", row)

        self._section(form, "Maintenance")

        reset_btn = QPushButton("Reset all settings to defaults…")
        reset_btn.setToolTip(
            "Restores every option on every tab to its factory default.\n"
            "Your XLSX files are not touched — only the app's settings.")
        reset_btn.clicked.connect(self._reset_to_defaults)
        form.addRow(reset_btn)

    def _reset_to_defaults(self):
        r = QMessageBox.question(
            self, "Reset to defaults",
            "Reset ALL settings to their factory defaults?\n\n"
            "This cannot be undone. Your XLSX files are not affected.",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if r == QMessageBox.Yes:
            self._reset_requested = True
            self.accept()

    # ---- collect values ----
    def values(self):
        return {
            # Appearance
            "theme": self.theme.currentText(),
            "accent_color": self.accent.text().strip() or "#3b82f6",
            "font_family": self.font_family.currentText(),
            "font_size": self.font_size.value(),
            "row_height": self.row_height.value(),
            "header_row_height": self.header_row_height.value(),
            "row_coloring": self.row_coloring.currentText(),
            "apply_to_all_sheets": self.apply_all.isChecked(),
            # Table layout
            "first_row_is_header": self.first_hdr.isChecked(),
            "wrap_text": self.wrap.isChecked(),
            "max_row_height": self.max_row_h.value(),
            "frozen_first_col": self.frozen.isChecked(),
            "show_row_numbers": self.show_rows.isChecked(),
            "row_header_width": self.row_header_width.value(),
            "show_col_letters": self.show_cols.isChecked(),
            "show_gridlines": self.show_grid.isChecked(),
            "grid_line_color": self.grid_color.text().strip(),
            "grid_line_width": self.grid_width.value(),
            "max_col_width": self.max_w.value(),
            "min_col_width": self.min_w.value(),
            # Selection
            "select_bg_override": self.select_bg.text().strip(),
            "select_fg_override": self.select_fg.text().strip(),
            "select_border": self.select_border.isChecked(),
            "select_border_color": self.select_border_color.text().strip(),
            "select_border_width": self.select_border_width.value(),
            "row_header_match_row": self.row_header_match.isChecked(),
            "row_header_text_color": self.row_header_text.text().strip(),
            # Shortcuts & Cell Editor
            "cell_newline_key": self.cell_newline_key.currentText(),
            "enter_appends_row": self.enter_appends_row.isChecked(),
            "shortcuts": {
                k: ed.keySequence().toString(QKeySequence.PortableText)
                for k, ed in self._shortcut_edits.items()
            },
            "delete_row_shortcut": self._shortcut_edits["delete_row"].keySequence().toString(QKeySequence.PortableText),
            # Behavior
            "edit_trigger": self.edit_trigger.currentText(),
            "confirm_delete": self.confirm_delete.isChecked(),
            "auto_remove_empty_rows": self.auto_remove_empty.isChecked(),
            "spell_check": self.spell_check_cb.isChecked(),
            "spell_autocorrect": self.spell_autocorrect_cb.isChecked(),
            "spell_language": (
                self.spell_lang_combo.currentData()
                if self.spell_lang_combo.currentIndex() >= 0
                and self.spell_lang_combo.currentText() == self.spell_lang_combo.itemText(self.spell_lang_combo.currentIndex())
                else self.spell_lang_combo.currentText().strip()
            ) or "en",
            "custom_dictionary": [
                w.strip() for w in self.custom_dict_edit.text().split(",") if w.strip()
            ],
            "save_zoom": self.save_zoom.isChecked(),
            "default_sort_col": self.default_sort_col.value(),
            "default_sort_desc": self.default_sort_desc.isChecked(),
            "confirm_exit_unsaved": self.confirm_exit_unsaved.isChecked(),
            # Appearance extras
            "header_bold": self.header_bold.isChecked(),
            "header_text_color_override":
                self.header_text_color.text().strip(),
            # Table layout extras
            "cell_v_align": self.cell_v_align.currentText(),
            "autofit_on_open": self.autofit_on_open.isChecked(),
            "remember_col_widths": self.remember_col_widths.isChecked(),
            # Advanced
            "show_toolbar": self.show_toolbar.isChecked(),
            "show_statusbar": self.show_statusbar.isChecked(),
            "auto_backup": self.backup.isChecked(),
            "file_path": self.file_path.text(),
        }

# ============================================================
# ROW & COLUMN HEADERS + CORNER SELECT-ALL BUTTON
# ============================================================
class TableCornerButton(QAbstractButton):
    """Top-left corner button between Column A and Row 1 with a centered
    theme-matched circle that selects all cells when clicked."""

    def __init__(self, parent, get_theme, get_accent, on_select_all):
        super().__init__(parent)
        self._get_theme = get_theme
        self._get_accent = get_accent
        self._on_select_all = on_select_all
        self._hovered = False
        self.setMouseTracking(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setToolTip("Select All (Ctrl+A)")
        self.clicked.connect(self._on_select_all)

    def enterEvent(self, ev):
        self._hovered = True
        self.update()
        super().enterEvent(ev)

    def leaveEvent(self, ev):
        self._hovered = False
        self.update()
        super().leaveEvent(ev)

    def paintEvent(self, ev):
        t = self._get_theme()
        acc = QColor(self._get_accent())
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)

        bg = QColor(t["select_bg"] if self.isDown() else (t["panel"] if self._hovered else t["header_bg"]))
        painter.fillRect(self.rect(), bg)

        # Match adjacent header gridlines
        painter.setPen(QPen(QColor(t["border"]), 1))
        painter.drawLine(self.rect().bottomLeft(), self.rect().bottomRight())
        painter.drawLine(self.rect().topRight(), self.rect().bottomRight())

        # Centered hollow circle matching the empty background space
        r = min(self.width(), self.height()) * 0.16
        r = max(3.5, min(5.5, r))
        center = QPointF(self.width() / 2.0, self.height() / 2.0)
        painter.setBrush(Qt.NoBrush)
        if self._hovered or self.isDown():
            painter.setPen(QPen(acc, 1.5))
        else:
            ring_c = QColor(t["header_text"])
            ring_c.setAlpha(165)
            painter.setPen(QPen(ring_c, 1.4))
        painter.drawEllipse(center, r, r)
        painter.end()


class ColHeader(QHeaderView):
    """Horizontal column-letter header with hover highlight feedback."""

    def __init__(self, parent, get_theme, get_accent):
        super().__init__(Qt.Horizontal, parent)
        self._get_theme = get_theme
        self._get_accent = get_accent
        self._hover_sec = -1
        self._font_px = 14
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
        self.setCursor(Qt.PointingHandCursor)

    def set_font_px(self, px):
        self._font_px = max(8, int(px))
        f = self.font()
        f.setPixelSize(self._font_px)
        self.setFont(f)
        self.viewport().update()

    def mouseMoveEvent(self, ev):
        sec = self.logicalIndexAt(ev.position().toPoint())
        if sec != self._hover_sec:
            self._hover_sec = sec
            self.viewport().update()
        super().mouseMoveEvent(ev)

    def leaveEvent(self, ev):
        if self._hover_sec != -1:
            self._hover_sec = -1
            self.viewport().update()
        super().leaveEvent(ev)

    def paintSection(self, painter, rect, logicalIndex):
        if logicalIndex != self._hover_sec:
            super().paintSection(painter, rect, logicalIndex)
            return
        t = self._get_theme()
        acc = QColor(self._get_accent())
        painter.save()
        hover_bg = QColor(t["select_bg"])
        hover_bg.setAlpha(140)
        painter.fillRect(rect, t["header_bg"])
        painter.fillRect(rect, hover_bg)

        painter.setPen(QPen(QColor(t["border"]), 1))
        painter.drawLine(rect.topRight(), rect.bottomRight())
        painter.setPen(QPen(acc, 2))
        painter.drawLine(rect.left(), rect.bottom() - 1, rect.right(), rect.bottom() - 1)

        f = painter.font()
        f.setPixelSize(self._font_px)
        f.setBold(True)
        painter.setFont(f)
        painter.setPen(QColor("#ffffff" if t.get("bg", "#000") != "#ffffff" else t["text"]))
        txt = ""
        if self.model() is not None:
            val = self.model().headerData(logicalIndex, Qt.Horizontal, Qt.DisplayRole)
            txt = str(val) if val is not None else ""
        painter.drawText(rect, Qt.AlignCenter, txt)
        painter.restore()


class RowHeader(QHeaderView):
    """Vertical row-number header.
    Font size is explicitly controlled via set_font_px() so it stays
    consistent regardless of QSS reapplication on Settings OK."""

    def __init__(self, parent, get_paint_data):
        super().__init__(Qt.Vertical, parent)
        self._get_paint_data = get_paint_data
        self._font_px = 16
        self._hover_sec = -1
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
        self.setCursor(Qt.PointingHandCursor)

    def mouseMoveEvent(self, ev):
        sec = self.logicalIndexAt(ev.position().toPoint())
        if sec != self._hover_sec:
            self._hover_sec = sec
            self.viewport().update()
        super().mouseMoveEvent(ev)

    def leaveEvent(self, ev):
        if self._hover_sec != -1:
            self._hover_sec = -1
            self.viewport().update()
        super().leaveEvent(ev)

    def set_font_px(self, px):
        self._font_px = max(8, int(px))
        f = self.font()
        f.setPixelSize(self._font_px)
        self.setFont(f)
        self.viewport().update()

    def paintSection(self, painter, rect, logicalIndex):
        is_hovered = (logicalIndex == self._hover_sec)
        info = None
        try:
            info = self._get_paint_data(logicalIndex, is_hovered)
        except TypeError:
            try:
                info = self._get_paint_data(logicalIndex)
            except Exception:
                info = None
        except Exception:
            info = None

        if not info:
            super().paintSection(painter, rect, logicalIndex)
            return

        bg, fg, border, is_selected, accent_bar = info
        painter.save()
        painter.fillRect(rect, bg)
        if border is not None:
            painter.setPen(border)
            painter.drawLine(rect.bottomLeft(), rect.bottomRight())
            painter.drawLine(rect.topRight(), rect.bottomRight())
        if accent_bar is not None:
            painter.setPen(QPen(accent_bar, 2))
            painter.drawLine(rect.right() - 1, rect.top(), rect.right() - 1, rect.bottom())
        # Always use the explicit font size — never inherit from stale state
        f = painter.font()
        f.setPixelSize(self._font_px)
        if is_selected or is_hovered:
            f.setBold(True)
        painter.setFont(f)
        if fg is not None:
            painter.setPen(fg)
        painter.drawText(rect, Qt.AlignCenter, str(logicalIndex + 1))
        painter.restore()

class RichCellEditor(QTextEdit):
    """Full WYSIWYG rich-text cell editor with inline formatting shortcuts
    and live auto-expanding height while typing."""

    def __init__(self, parent=None, on_show_toolbar=None, on_context_menu=None,
                 on_content_resized=None, get_spell_engine=None,
                 is_spell_enabled=None, is_autocorrect_enabled=None):
        super().__init__(parent)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setAcceptRichText(True)
        self._on_show_toolbar = on_show_toolbar
        self._on_context_menu = on_context_menu
        self._on_content_resized = on_content_resized
        self._get_spell_engine = get_spell_engine
        self._is_spell_enabled = is_spell_enabled
        self._is_autocorrect_enabled = is_autocorrect_enabled
        self._default_fg = "#e6e8eb"
        self._edit_index = QModelIndex()
        self._highlighter = SpellHighlighter(
            self.document(),
            get_spell_engine=self._get_spell_engine,
            is_enabled=self._is_spell_enabled,
        )
        self.document().contentsChanged.connect(self._notify_content_resized)

    def _sync_text_direction(self):
        """Automatically switch block alignment & direction between RTL (Arabic/etc.) and LTR."""
        doc = self.document()
        block = doc.begin()
        while block.isValid():
            txt = block.text()
            want_rtl = is_rtl_text(txt)
            bfmt = block.blockFormat()
            want_dir = Qt.RightToLeft if want_rtl else Qt.LeftToRight
            want_align = (Qt.AlignRight | Qt.AlignVCenter) if want_rtl else (Qt.AlignLeft | Qt.AlignVCenter)
            if bfmt.layoutDirection() != want_dir:
                c = QTextCursor(block)
                nb = QTextBlockFormat(bfmt)
                nb.setLayoutDirection(want_dir)
                nb.setAlignment(want_align)
                c.setBlockFormat(nb)
            block = block.next()

    def _notify_content_resized(self):
        self._sync_text_direction()
        if self._on_content_resized is not None:
            self._on_content_resized(self)

    def _apply_format_smart(self, fmt):
        cursor = self.textCursor()
        if not cursor.hasSelection():
            probe = QTextCursor(cursor)
            probe.select(QTextCursor.WordUnderCursor)
            if probe.selectedText().strip():
                probe.mergeCharFormat(fmt)
                self.mergeCurrentCharFormat(fmt)
                return
        self.mergeCurrentCharFormat(fmt)

    def toggle_bold(self):
        fmt = QTextCharFormat()
        cur_w = self.currentCharFormat().fontWeight()
        fmt.setFontWeight(QFont.Normal if cur_w >= QFont.Bold else QFont.Bold)
        self._apply_format_smart(fmt)

    def toggle_italic(self):
        fmt = QTextCharFormat()
        fmt.setFontItalic(not self.currentCharFormat().fontItalic())
        self._apply_format_smart(fmt)

    def toggle_underline(self):
        fmt = QTextCharFormat()
        fmt.setFontUnderline(not self.currentCharFormat().fontUnderline())
        self._apply_format_smart(fmt)

    def toggle_strike(self):
        fmt = QTextCharFormat()
        fmt.setFontStrikeOut(not self.currentCharFormat().fontStrikeOut())
        self._apply_format_smart(fmt)

    def toggle_code(self):
        cur = self.currentCharFormat()
        is_code = cur.hasProperty(QTextCharFormat.UserProperty + 1)
        fmt = QTextCharFormat()
        if is_code:
            fmt.setFontFamily(self.font().family())
            fmt.clearBackground()
            fmt.clearProperty(QTextCharFormat.UserProperty + 1)
        else:
            fmt.setFontFamily("Consolas")
            fmt.setBackground(QColor(255, 255, 255, 28))
            fmt.setProperty(QTextCharFormat.UserProperty + 1, True)
        self._apply_format_smart(fmt)

    def apply_text_color(self, hex_color):
        fmt = QTextCharFormat()
        if hex_color:
            fmt.setForeground(QColor(hex_color))
            fmt.setProperty(QTextCharFormat.UserProperty + 2, hex_color)
        else:
            fmt.clearForeground()
            fmt.clearProperty(QTextCharFormat.UserProperty + 2)
        self.mergeCurrentCharFormat(fmt)

    def apply_highlight(self, hex_color):
        fmt = QTextCharFormat()
        if hex_color:
            qc = QColor(hex_color)
            fmt.setBackground(qc)
            fg = "#111827" if (0.299 * qc.red() + 0.587 * qc.green() + 0.114 * qc.blue()) > 145 else "#ffffff"
            fmt.setForeground(QColor(fg))
        else:
            fmt.clearBackground()
            fmt.clearForeground()
        self.mergeCurrentCharFormat(fmt)

    def toggle_checklist(self):
        cursor = self.textCursor()
        cursor.beginEditBlock()
        block = cursor.block()
        txt = block.text()
        c2 = QTextCursor(block)
        c2.movePosition(QTextCursor.StartOfBlock)
        if txt.startswith("☐ "):
            c2.movePosition(QTextCursor.Right, QTextCursor.KeepAnchor, 2)
            c2.insertText("☑ ")
        elif txt.startswith("☑ "):
            c2.movePosition(QTextCursor.Right, QTextCursor.KeepAnchor, 2)
            c2.removeSelectedText()
        elif txt.startswith("• "):
            c2.movePosition(QTextCursor.Right, QTextCursor.KeepAnchor, 2)
            c2.insertText("☐ ")
        else:
            c2.insertText("☐ ")
        cursor.endEditBlock()

    def clear_formatting(self):
        cursor = self.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.WordUnderCursor)
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Normal)
        fmt.setFontItalic(False)
        fmt.setFontUnderline(False)
        fmt.setFontStrikeOut(False)
        fmt.setFontFamily(self.font().family())
        fmt.clearBackground()
        fmt.clearForeground()
        fmt.clearProperty(QTextCharFormat.UserProperty + 1)
        cursor.setCharFormat(fmt)
        self.setCurrentCharFormat(fmt)

    def event(self, ev):
        if ev.type() == QEvent.ShortcutOverride:
            mods = ev.modifiers()
            key = ev.key()
            if (mods & Qt.ControlModifier) and not (mods & Qt.AltModifier):
                if key in (Qt.Key_B, Qt.Key_I, Qt.Key_U, Qt.Key_E, Qt.Key_QuoteLeft, Qt.Key_Z, Qt.Key_Y):
                    ev.accept()
                    return True
                if (mods & Qt.ShiftModifier) and key in (Qt.Key_X, Qt.Key_H, Qt.Key_L):
                    ev.accept()
                    return True
        return super().event(ev)

    def keyPressEvent(self, ev):
        mods = ev.modifiers()
        key = ev.key()
        if (mods & Qt.ControlModifier) and not (mods & Qt.AltModifier):
            if not (mods & Qt.ShiftModifier):
                if key == Qt.Key_B:
                    self.toggle_bold(); return
                if key == Qt.Key_I:
                    self.toggle_italic(); return
                if key == Qt.Key_U:
                    self.toggle_underline(); return
                if key in (Qt.Key_E, Qt.Key_QuoteLeft):
                    self.toggle_code(); return
            else:
                if key == Qt.Key_X:
                    self.toggle_strike(); return
                if key == Qt.Key_H:
                    self.toggle_highlight_default(); return
                if key == Qt.Key_L:
                    self.toggle_checklist(); return
        if (not (mods & (Qt.ControlModifier | Qt.AltModifier))
                and ev.text() in (" ", ".", ",", "!", "?", ";", ":")):
            self._try_autocorrect_before_cursor()
        super().keyPressEvent(ev)

    def _try_autocorrect_before_cursor(self):
        if not self._is_autocorrect_enabled or not self._is_autocorrect_enabled():
            return
        if not self._is_spell_enabled or not self._is_spell_enabled():
            return
        eng = self._get_spell_engine() if self._get_spell_engine else None
        if eng is None:
            return
        cursor = self.textCursor()
        if cursor.hasSelection():
            return
        probe = QTextCursor(cursor)
        probe.select(QTextCursor.WordUnderCursor)
        word = probe.selectedText()
        if not word or not _WORD_TOKEN_RE.fullmatch(word):
            return
        corr = eng.autocorrect_word(word)
        if corr and corr != word:
            fmt = probe.charFormat()
            probe.beginEditBlock()
            probe.insertText(corr, fmt)
            probe.endEditBlock()

    def toggle_highlight_default(self):
        cur_bg = self.currentCharFormat().background()
        if cur_bg.style() != Qt.NoBrush and cur_bg.color().isValid() and cur_bg.color().alpha() > 0:
            self.apply_highlight(None)
        else:
            self.apply_highlight("#fde047")

    def mouseReleaseEvent(self, ev):
        super().mouseReleaseEvent(ev)
        if ev.button() == Qt.LeftButton and self.textCursor().hasSelection():
            if self._on_show_toolbar:
                self._on_show_toolbar(self)

    def contextMenuEvent(self, ev):
        if self._on_context_menu:
            self._on_context_menu(self, ev.globalPos())
            return
        super().contextMenuEvent(ev)


class GridDelegate(QStyledItemDelegate):
    """Draws gridlines + optional selection border on top of standard
    cell painting. super().paint() handles model BackgroundRole (row
    colors), selection fill, text, alignment etc. exactly as QTableView
    normally would."""

    def __init__(self, get_grid_cfg, get_sel_cfg, get_wrap_cfg=None,
                 get_newline_key=None, on_enter_commit=None,
                 on_show_toolbar=None, on_editor_context=None,
                 on_editor_resized=None, get_spell_engine=None,
                 is_spell_enabled=None, is_autocorrect_enabled=None):
        super().__init__()
        self._get_grid_cfg = get_grid_cfg
        self._get_sel_cfg = get_sel_cfg
        self._get_wrap_cfg = get_wrap_cfg
        self._get_newline_key = get_newline_key
        self._on_enter_commit = on_enter_commit
        self._on_show_toolbar = on_show_toolbar
        self._on_editor_context = on_editor_context
        self._on_editor_resized = on_editor_resized
        self._get_spell_engine = get_spell_engine
        self._is_spell_enabled = is_spell_enabled
        self._is_autocorrect_enabled = is_autocorrect_enabled
        self._editing_index = QModelIndex()

    def _draw_wave_underline(self, painter, x1, x2, y):
        if x2 - x1 < 2.0:
            return
        path = QPainterPath(QPointF(x1, y))
        step = 3.0
        amp = 1.25
        cur = x1
        up = True
        while cur < x2:
            nxt = min(x2, cur + step)
            mid = (cur + nxt) * 0.5
            cy = y - amp if up else y + amp
            path.quadTo(QPointF(mid, cy), QPointF(nxt, y))
            cur = nxt
            up = not up
        pen = QPen(QColor("#ef4444"), 1.35)
        pen.setCapStyle(Qt.RoundCap)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setBrush(Qt.NoBrush)
        painter.setPen(pen)
        painter.drawPath(path)

    def _draw_modern_doc(self, painter, doc, default_fg, clip_rect, spell_eng=None):
        """Render smooth rounded-pill highlights and typographically centered underline/strikethrough."""
        painter.save()
        painter.setClipRect(clip_rect)
        fmf = QFontMetricsF(doc.defaultFont())
        strike_offset = fmf.strikeOutPos()
        under_offset = max(2.0, fmf.underlinePos())
        strokes = []
        strip_ranges = []

        for b_idx in range(doc.blockCount()):
            block = doc.findBlockByNumber(b_idx)
            if not block.isValid():
                continue
            layout = block.layout()
            if layout is None:
                continue
            b_pos = layout.position()
            b_doc_start = block.position()
            b_len = max(0, block.length() - 1)
            if b_len <= 0:
                continue

            # Build contiguous per-character style runs safely via QTextCursor
            probe = QTextCursor(doc)
            runs = []
            cur_run = None
            for i in range(b_len):
                probe.setPosition(b_doc_start + i + 1)
                fmt = probe.charFormat()
                bg_b = fmt.background()
                has_bg = (bg_b.style() != Qt.NoBrush and bg_b.color().isValid() and bg_b.color().alpha() > 0)
                bg_c = bg_b.color() if has_bg else None
                is_under = fmt.fontUnderline()
                is_strike = fmt.fontStrikeOut()
                fg_b = fmt.foreground()
                line_c = (fg_b.color() if (fg_b.style() != Qt.NoBrush and fg_b.color().isValid() and fg_b.color().alpha() > 0)
                          else default_fg)
                key = (bg_c.rgba() if bg_c else 0, is_under, is_strike, line_c.rgba())
                if cur_run and cur_run[0] == key and cur_run[2] == i:
                    cur_run[2] = i + 1
                else:
                    if cur_run:
                        runs.append(cur_run)
                    cur_run = [key, i, i + 1, bg_c, is_under, is_strike, line_c]
            if cur_run:
                runs.append(cur_run)

            for _, start, end, bg_c, is_under, is_strike, line_c in runs:
                has_bg = bg_c is not None
                if not (has_bg or is_under or is_strike):
                    continue
                strip_ranges.append((b_doc_start + start, end - start, has_bg, is_under, is_strike))
                pos = start
                while pos < end:
                    line = layout.lineForTextPosition(pos)
                    if not line.isValid():
                        break
                    l_start = line.textStart()
                    l_end = l_start + line.textLength()
                    s_start = max(start, l_start)
                    s_end = min(end, l_end)
                    if s_end <= s_start:
                        pos = l_end + 1
                        continue
                    x1, _ = line.cursorToX(s_start)
                    x2, _ = line.cursorToX(s_end)
                    if x2 < x1:
                        x1, x2 = x2, x1
                    if x2 - x1 > 0.5:
                        lx = b_pos.x() + x1
                        ly = b_pos.y() + line.y()
                        lw = x2 - x1
                        lh = line.height()
                        if has_bg:
                            pad_x = 3.0
                            pill = QRectF(lx - pad_x, ly + 1.5, lw + pad_x * 2.0, max(6.0, lh - 3.0))
                            radius = min(7.0, pill.height() * 0.32)
                            painter.setRenderHint(QPainter.Antialiasing, True)
                            painter.setPen(Qt.NoPen)
                            painter.setBrush(bg_c)
                            painter.drawRoundedRect(pill, radius, radius)
                        if is_under or is_strike:
                            strokes.append((lx, ly, lw, lh, line.ascent(), line_c, is_under, is_strike))
                    pos = l_end

        # Explicitly clear flat backgrounds & native thin lines (clearBackground() alone is ignored by mergeCharFormat)
        for doc_pos, length, has_bg, is_under, is_strike in strip_ranges:
            c = QTextCursor(doc)
            c.setPosition(doc_pos)
            c.setPosition(doc_pos + length, QTextCursor.KeepAnchor)
            clean_fmt = QTextCharFormat()
            if has_bg:
                clean_fmt.setBackground(QBrush(Qt.NoBrush))
            if is_under:
                clean_fmt.setFontUnderline(False)
            if is_strike:
                clean_fmt.setFontStrikeOut(False)
            c.mergeCharFormat(clean_fmt)

        doc.drawContents(painter, clip_rect)

        xh = fmf.xHeight()
        for lx, ly, lw, lh, ascent, line_c, is_under, is_strike in strokes:
            pen = QPen(line_c)
            pen.setWidthF(max(1.5, lh * 0.068))
            pen.setCapStyle(Qt.RoundCap)
            painter.setRenderHint(QPainter.Antialiasing, True)
            painter.setPen(pen)
            if is_under:
                uy = ly + ascent + under_offset
                painter.drawLine(QPointF(lx, uy), QPointF(lx + lw, uy))
            if is_strike:
                sy = ly + ascent - (xh * 0.52)
                painter.drawLine(QPointF(lx, sy), QPointF(lx + lw, sy))

        if spell_eng is not None:
            for b_idx in range(doc.blockCount()):
                block = doc.findBlockByNumber(b_idx)
                if not block.isValid():
                    continue
                layout = block.layout()
                if layout is None:
                    continue
                b_pos = layout.position()
                b_txt = block.text()
                for w_start, w_len, _ in spell_eng.find_misspelled_spans(b_txt):
                    w_end = w_start + w_len
                    pos = w_start
                    while pos < w_end:
                        line = layout.lineForTextPosition(pos)
                        if not line.isValid():
                            break
                        l_start = line.textStart()
                        l_end = l_start + line.textLength()
                        s_start = max(w_start, l_start)
                        s_end = min(w_end, l_end)
                        if s_end <= s_start:
                            pos = l_end + 1
                            continue
                        x1, _ = line.cursorToX(s_start)
                        x2, _ = line.cursorToX(s_end)
                        if x2 < x1:
                            x1, x2 = x2, x1
                        wy = b_pos.y() + line.y() + line.ascent() + max(2.2, under_offset)
                        self._draw_wave_underline(painter, b_pos.x() + x1, b_pos.x() + x2, wy)
                        pos = l_end

        painter.restore()

    def createEditor(self, parent, option, index):
        self._editing_index = index
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        editor = RichCellEditor(
            parent,
            on_show_toolbar=self._on_show_toolbar,
            on_context_menu=self._on_editor_context,
            on_content_resized=self._on_editor_resized,
            get_spell_engine=self._get_spell_engine,
            is_spell_enabled=self._is_spell_enabled,
            is_autocorrect_enabled=self._is_autocorrect_enabled,
        )
        editor._edit_index = index
        editor.setFont(opt.font)
        editor.document().setDefaultFont(opt.font)
        editor.document().setDocumentMargin(3)
        px = opt.font.pixelSize() if opt.font.pixelSize() > 0 else max(12, opt.font.pointSize())
        editor.setStyleSheet(f"QTextEdit {{ font-family: '{opt.font.family()}'; font-size: {px}px; padding: 2px 4px; }}")
        return editor

    def setEditorData(self, editor, index):
        self._editing_index = index
        editor._edit_index = index
        text = index.model().data(index, Qt.EditRole)
        raw = str(text) if text else ""
        fg = editor.palette().color(QPalette.Text).name()
        editor._default_fg = fg
        editor.document().setDefaultFont(editor.font())
        if has_markdown_formatting(raw):
            editor.setHtml(md_to_html(raw, default_fg=fg))
        else:
            editor.setPlainText(raw)
        editor._sync_text_direction()
        cursor = editor.textCursor()
        cursor.movePosition(cursor.MoveOperation.End)
        editor.setTextCursor(cursor)
        QTimer.singleShot(0, lambda ed=editor: ed._notify_content_resized())

    def setModelData(self, editor, model, index):
        default_fg = getattr(editor, "_default_fg", "")
        md = html_to_md(editor.document(), default_fg=default_fg)
        model.setData(index, md, Qt.EditRole)

    def eventFilter(self, editor, event):
        if event.type() == QEvent.KeyPress:
            key = event.key()
            mods = event.modifiers()
            if key in (Qt.Key_Return, Qt.Key_Enter):
                nl_mode = "Shift+Enter"
                if self._get_newline_key:
                    try:
                        nl_mode = self._get_newline_key() or "Shift+Enter"
                    except Exception:
                        nl_mode = "Shift+Enter"
                want_alt = (nl_mode == "Alt+Enter")
                is_newline = bool(mods & Qt.AltModifier) if want_alt else bool(mods & Qt.ShiftModifier)
                if is_newline:
                    event.accept()
                    editor.insertPlainText("\n")
                    return True
                elif not (mods & (Qt.ControlModifier | Qt.AltModifier | Qt.ShiftModifier)):
                    cur_idx = self._editing_index
                    self.commitData.emit(editor)
                    self.closeEditor.emit(editor, QAbstractItemDelegate.NoHint)
                    if self._on_enter_commit and cur_idx.isValid():
                        QTimer.singleShot(0, lambda idx=cur_idx: self._on_enter_commit(idx))
                    return True
            if key == Qt.Key_Tab and not (mods & Qt.ControlModifier):
                self.commitData.emit(editor)
                self.closeEditor.emit(
                    editor,
                    QAbstractItemDelegate.EditPreviousItem if (mods & Qt.ShiftModifier)
                    else QAbstractItemDelegate.EditNextItem
                )
                return True
        return super().eventFilter(editor, event)

    def sizeHint(self, option, index):
        sh = super().sizeHint(option, index)
        wrap = False
        if self._get_wrap_cfg:
            try:
                wrap = bool(self._get_wrap_cfg())
            except Exception:
                wrap = False
        if wrap:
            opt = QStyleOptionViewItem(option)
            self.initStyleOption(opt, index)
            if opt.text:
                w = max(24, opt.rect.width() - 12) if opt.rect.width() > 24 else 200
                if has_markdown_formatting(opt.text):
                    doc = QTextDocument()
                    doc.setDefaultFont(opt.font)
                    doc.setDocumentMargin(0)
                    doc.setTextWidth(w)
                    doc.setHtml(md_to_html(opt.text))
                    sh.setHeight(max(sh.height(), int(doc.size().height()) + 12))
                else:
                    fm = QFontMetrics(opt.font)
                    br = fm.boundingRect(
                        QRect(0, 0, w, 100000),
                        Qt.TextWordWrap | Qt.TextExpandTabs | Qt.AlignLeft,
                        opt.text,
                    )
                    sh.setHeight(max(sh.height(), br.height() + 12))
        return sh

    def paint(self, painter, option, index):
        wrap = False
        if self._get_wrap_cfg:
            try:
                wrap = bool(self._get_wrap_cfg())
            except Exception:
                wrap = False

        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        text = opt.text
        cell_rtl = is_rtl_text(text)
        if cell_rtl:
            opt.displayAlignment = (opt.displayAlignment & ~Qt.AlignLeft & ~Qt.AlignHCenter) | Qt.AlignRight
        is_md = has_markdown_formatting(text)
        is_hdr_row = False
        try:
            m = index.model()
            src_row = m.mapToSource(index).row() if hasattr(m, "mapToSource") else index.row()
            src_m = m.sourceModel() if hasattr(m, "sourceModel") else m
            is_hdr_row = bool(getattr(src_m, "_is_header_row", lambda r: False)(src_row))
        except Exception:
            is_hdr_row = False

        spell_on = bool(self._is_spell_enabled and self._is_spell_enabled()) and not is_hdr_row
        spell_eng = self._get_spell_engine() if (spell_on and self._get_spell_engine) else None
        has_typos = bool(spell_eng and text and spell_eng.find_misspelled_spans(text))

        if wrap or is_md or has_typos or cell_rtl:
            opt.text = ""
            opt.textElideMode = Qt.ElideNone
            style = opt.widget.style() if opt.widget else QApplication.style()
            style.drawControl(QStyle.CE_ItemViewItem, opt, painter, opt.widget)
            if text:
                painter.save()
                cg = (QPalette.Normal if (opt.state & QStyle.State_Enabled)
                      else QPalette.Disabled)
                if opt.state & QStyle.State_Selected:
                    fg = opt.palette.color(cg, QPalette.HighlightedText)
                else:
                    brush = index.data(Qt.ForegroundRole)
                    fg = (brush.color() if isinstance(brush, QBrush)
                          else opt.palette.color(cg, QPalette.Text))
                text_rect = opt.rect.adjusted(6, 4, -6, -4)
                if is_md or has_typos or cell_rtl:
                    inner_rect = text_rect.adjusted(3, 0, -3, 0)
                    doc = QTextDocument()
                    doc.setDefaultFont(opt.font)
                    doc.setDocumentMargin(0)
                    topt = QTextOption()
                    if cell_rtl:
                        topt.setTextDirection(Qt.RightToLeft)
                        topt.setAlignment(Qt.AlignRight)
                    if wrap:
                        topt.setWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
                        doc.setTextWidth(max(10, inner_rect.width()))
                    doc.setDefaultTextOption(topt)
                    doc.setDefaultStyleSheet(f"body, div, p, span {{ color: {fg.name()}; }}")
                    html_body = md_to_html(text, default_fg=fg.name()) if is_md else html.escape(text).replace("\n", "<br/>")
                    dir_attr = ' dir="rtl" align="right"' if cell_rtl else ""
                    doc.setHtml(f'<div{dir_attr} style="color:{fg.name()};">{html_body}</div>')
                    doc_h = doc.size().height()
                    dy = 0
                    if opt.displayAlignment & Qt.AlignVCenter:
                        dy = max(0, int((inner_rect.height() - doc_h) / 2))
                    elif opt.displayAlignment & Qt.AlignBottom:
                        dy = max(0, int(inner_rect.height() - doc_h))
                    painter.translate(inner_rect.left(), inner_rect.top() + dy)
                    self._draw_modern_doc(
                        painter, doc, fg,
                        QRect(-3, 0, inner_rect.width() + 6, inner_rect.height()),
                        spell_eng=spell_eng,
                    )
                else:
                    painter.setFont(opt.font)
                    painter.setPen(fg)
                    align = opt.displayAlignment | Qt.TextWordWrap | Qt.TextExpandTabs
                    painter.drawText(text_rect, align, text)
                painter.restore()
        else:
            super().paint(painter, option, index)

        # ---- grid lines ----
        visible, width, color_str = False, 0, ""
        try:
            visible, width, color_str = self._get_grid_cfg()
        except Exception:
            visible = False
        if visible and width > 0:
            grid_c = QColor(color_str)
            if grid_c.isValid():
                painter.save()
                grid_pen = QPen(grid_c)
                grid_pen.setWidth(int(width))
                painter.setPen(grid_pen)
                grid_r = option.rect
                painter.drawLine(grid_r.topRight(), grid_r.bottomRight())
                painter.drawLine(grid_r.bottomLeft(), grid_r.bottomRight())
                painter.restore()

        # ---- selection border ----
        sel_cfg = None
        try:
            sel_cfg = self._get_sel_cfg()
        except Exception:
            sel_cfg = None
        if (sel_cfg and sel_cfg["border"]
                and (option.state & QStyle.State_Selected)):
            sel_c = QColor(sel_cfg["color"])
            if sel_c.isValid():
                painter.save()
                sel_pen = QPen(sel_c)
                sel_pen.setWidth(int(sel_cfg["width"]))
                painter.setPen(sel_pen)
                sel_r = option.rect.adjusted(0, 0, -1, -1)
                painter.drawRect(sel_r)
                painter.restore()

class ColoredTabBar(QTabBar):
    """Fully custom-painted QTabBar.
    Calls super().paintEvent(ev) so Qt calculates layout, but tells super() 
    to draw transparent text. Then we draw our backgrounds, accent, and 
    text exactly once — no double-rendering artifacts.
    """

    def __init__(self, parent=None,
                 get_default_accent=None,
                 get_default_border=None,
                 get_theme=None,
                 get_bg_alpha=None,
                 get_accent_height=None):
        super().__init__(parent)
        self._tab_bg = {}
        self._tab_accent = {}
        self._tab_text = {}
        self._get_default_accent = get_default_accent
        self._get_default_border = get_default_border
        self._get_theme = get_theme
        self._get_bg_alpha = get_bg_alpha
        self._get_accent_height = get_accent_height
        self._font_px = 12

    # ---------- transparency helpers ----------
    def _effective_bg_alpha(self):
        """Return the alpha for the custom background tint.
        - Config override (1–255) wins when set.
        - Otherwise auto-tune to the theme: light surfaces need ~84% opacity
          to read as a real tint; dark surfaces only need ~60%."""
        if self._get_bg_alpha:
            try:
                a = int(self._get_bg_alpha())
                if a > 0:
                    return max(1, min(255, a))
            except (TypeError, ValueError):
                pass
        t = self._get_theme() if self._get_theme else THEMES["midnight"]
        c = QColor(t["bg_alt"])
        lum = (0.299 * c.red() + 0.587 * c.green() + 0.114 * c.blue()) / 255.0
        return int(145 + 70 * lum)   # 145 (amoled) … 215 (light)

    def _effective_accent_height(self):
        if self._get_accent_height:
            try:
                return max(1, min(8, int(self._get_accent_height())))
            except (TypeError, ValueError):
                pass
        return 3

    def set_font_px(self, px):
        self._font_px = max(8, int(px))
        self.update()

    def set_tab_bg(self, idx, color_hex):
        if color_hex:
            self._tab_bg[idx] = QColor(color_hex)
        else:
            self._tab_bg.pop(idx, None)
        self.update()

    def set_tab_accent(self, idx, color_hex):
        if color_hex:
            self._tab_accent[idx] = QColor(color_hex)
        else:
            self._tab_accent.pop(idx, None)
        self.update()

    def set_tab_text_color(self, idx, color):
        self._tab_text[idx] = color
        # Make QTabBar's default text painter transparent so super() doesn't draw it
        self.setTabTextColor(idx, QColor(0, 0, 0, 0))
        self.update()

    def clear_all_custom(self):
        self._tab_bg.clear()
        self._tab_accent.clear()
        self._tab_text.clear()
        for i in range(self.count()):
            self.setTabTextColor(i, QColor(0, 0, 0, 0))
        self.update()


    def paintEvent(self, ev):
        # 1. Layout + default QSS background + transparent text
        super().paintEvent(ev)

        if not self._tab_bg and not self._tab_accent and not self._tab_text:
            return

        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        f = painter.font()
        f.setPixelSize(self._font_px)
        painter.setFont(f)

        cur_idx = self.currentIndex()

        # Layouts reparent widgets to their container, so self.parent()
        # is tab_container — NOT ExcelViewer. Use the injected callback.
        t = self._get_theme() if self._get_theme else THEMES["midnight"]
        default_text = QColor(t['text'])
        default_text_dim = QColor(t['text_dim'])

        # Theme-aware transparency + configurable accent thickness
        bg_alpha = self._effective_bg_alpha()
        accent_h = self._effective_accent_height()

        for i in range(self.count()):
            rect = self.tabRect(i)
            if rect.isEmpty():
                continue

            # tabRect() includes the QSS margin-right. Shrink it so the 
            # custom background tint and accent bar don't bleed into the gap.
            rect.setRight(rect.right() - 2)

            is_sel = (i == cur_idx)

            # ---- 2. Custom Background Tint ----
            bg = self._tab_bg.get(i)
            if bg:
                bg = QColor(bg)
                bg.setAlpha(bg_alpha)   # theme-aware (light themes get more)

                path = QPainterPath()
                r = 10
                path.moveTo(rect.left(), rect.bottom())
                path.lineTo(rect.left(), rect.top() + r)
                path.quadTo(rect.left(), rect.top(), rect.left() + r, rect.top())
                path.lineTo(rect.right() - r, rect.top())
                path.quadTo(rect.right(), rect.top(), rect.right(), rect.top() + r)
                path.lineTo(rect.right(), rect.bottom())
                path.closeSubpath()

                painter.fillPath(path, bg)

            # ---- 3. Accent Bar (selected tab only) ----
            # The accent bar is painted ONLY on the current tab. A per-tab
            # custom accent (Right-click → Set tab colors) overrides the
            # theme accent for that tab; otherwise the theme accent_color
            # is used. Non-selected tabs never draw an accent bar, so the
            # only "current tab" cue is this single underline.
            if is_sel:
                accent = self._tab_accent.get(i)
                if accent is None and self._get_default_accent:
                    accent = self._get_default_accent()

                if accent:
                    painter.save()
                    path = QPainterPath()
                    r = 10
                    path.moveTo(rect.left(), rect.bottom())
                    path.lineTo(rect.left(), rect.top() + r)
                    path.quadTo(rect.left(), rect.top(), rect.left() + r, rect.top())
                    path.lineTo(rect.right() - r, rect.top())
                    path.quadTo(rect.right(), rect.top(), rect.right(), rect.top() + r)
                    path.lineTo(rect.right(), rect.bottom())
                    path.closeSubpath()
                    painter.setClipPath(path)

                    painter.fillRect(
                        QRect(rect.left(), rect.bottom() - accent_h,
                              rect.width(), accent_h),
                        accent)
                    painter.restore()

            # ---- 4. Draw Text (Since super() drew transparent) ----
            text = self.tabText(i)
            if text:
                tc = self._tab_text.get(i)
                if not tc:
                    tc = default_text if is_sel else default_text_dim
                painter.setPen(QPen(tc))
                painter.drawText(rect, Qt.AlignCenter, text)

        painter.end()




# ============================================================
# MAIN WINDOW
# ============================================================
class ExcelViewer(QMainWindow):
    def __init__(self, cfg):
        super().__init__()
        self.config = cfg
        self._zoom = float(cfg.get("zoom", 1.0))                       # session-only, not persisted
        self.file_path = cfg.get("file_path") or ""
        self.workbook = None
        self.sheets = {}
        self.sheet_order = []
        self.models = {}
        self.proxies = {}
        self.current_sheet = None
        self.dirty = False
        self.undo_stack = []
        self.redo_stack = []
        self.max_undo = 20
        self._restoring = False
        self._autofitting = False
        self._syncing = False
        self._last_save = ""
        # sort state: -1 = original order, else column index
        self._sort_col = -1
        self._sort_desc = False
        # session state (Windows shutdown handshake)
        self._session_ending = False
        # pending column-width changes: {(sheet, col_idx): width}
        self._pending_col_sizes = {}
        # debounce timers for expensive operations
        self._zoom_apply_timer = QTimer(self)
        self._zoom_apply_timer.setSingleShot(True)
        self._zoom_apply_timer.timeout.connect(self._apply_zoom)
        self._zoom_save_timer = QTimer(self)
        self._zoom_save_timer.setSingleShot(True)
        self._zoom_save_timer.timeout.connect(self._persist_zoom)
        self._col_save_timer = QTimer(self)
        self._col_save_timer.setSingleShot(True)
        self._col_save_timer.timeout.connect(self._flush_col_widths)

        self.setWindowTitle("FlickerView")
        self.resize(cfg.get("window_width", 1400), cfg.get("window_height", 900))
        self._build_ui(); self._build_menu(); self._apply_theme()
        self._bind_shortcuts()
        # reflect saved zoom in the slider before any file loads
        if self._zoom != 1.0:
            self.zoom_slider.blockSignals(True)
            self.zoom_slider.setValue(int(round(self._zoom * 100)))
            self.zoom_slider.blockSignals(False)
            self.zoom_label.setText(f"{int(round(self._zoom * 100))}%")
        QTimer.singleShot(10, self._initial_file_load)
        # Windows sends WM_QUERYENDSESSION before shutdown/logout.
        # Qt surfaces this as commitDataRequest — use it to save
        # cleanly so Windows never has to force-kill the process.
        app = QApplication.instance()
        if app is not None:
            try:
                app.commitDataRequest.connect(self._on_commit_data)
            except Exception:
                log_exc()
    def _initial_file_load(self):
        if self.file_path and Path(self.file_path).exists():
            self._open_file(self.file_path)
        elif self.file_path:
            # Auto-generate a sample file if it doesn't exist
            try:
                import openpyxl
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Thoughts"
                ws.append(["ID", "Thought", "Timestamp"])
                ws.append([1, "This is a sample entry. Click 'Add Row' to try it!", "2023-10-27 10:00:00"])
                ws.append([2, "You can right-click the tabs to change colors.", "2023-10-27 10:05:00"])
                wb.save(self.file_path)
                self._toast.show_msg("Created Sample File ✓")
                self._open_file(self.file_path)
            except Exception as e:
                self._toast.show_msg(f"Could not create sample file: {e}", color="#a33")
        self._update_status()

    # ---------------------------------------------------------- session end
    def _on_commit_data(self, manager):
        """Windows is asking us to save before shutdown/logout.
        This fires during WM_QUERYENDSESSION — BEFORE closeEvent — so
        if we try to save here and set a flag, closeEvent will skip the
        'Save?' modal (which would otherwise block shutdown and make
        Windows force-kill the process, risking NTFS unclean state)."""
        self._session_ending = True
        try:
            # Flush pending debounced writes first
            if self._zoom_save_timer.isActive():
                self._zoom_save_timer.stop()
                self._persist_zoom()
            if self._col_save_timer.isActive():
                self._col_save_timer.stop()
                self._flush_col_widths()
            if self.dirty:
                self._save_file()
        except Exception:
            log_exc()

    # ---------------------------------------------------------- UI
    def _build_ui(self):
        central = QWidget(); self.setCentralWidget(central)
        central.setObjectName("centralWidget")
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0); root.setSpacing(0)

        # --- Menu Bar ---
        m = self.menuBar()
        m.setContextMenuPolicy(Qt.CustomContextMenu)
        m.customContextMenuRequested.connect(self._global_context_menu)

        # --- Toolbar (Ribbon — Style A: Compact Pill Ribbon) ---
        tb = QToolBar(); tb.setMovable(False)
        tb.setObjectName("ribbonBar")
        self._toolbar = tb
        self.addToolBar(tb)
        tb.setContextMenuPolicy(Qt.CustomContextMenu)
        tb.customContextMenuRequested.connect(self._global_context_menu)

        def _attach_centered_content(btn, label, icon_key, right_pad=0):
            lay = QHBoxLayout(btn)
            lay.setContentsMargins(10 if label else 0, 0, (10 + right_pad) if label else 0, 0)
            lay.setSpacing(6 if (label and icon_key) else 0)
            lay.setAlignment(Qt.AlignCenter)
            if icon_key:
                ic_lbl = QLabel()
                ic_lbl.setObjectName("ribbonIconLbl")
                ic_lbl.setAttribute(Qt.WA_TransparentForMouseEvents)
                ic_lbl.setAlignment(Qt.AlignCenter)
                btn.setProperty("lucide_icon", icon_key)
                btn._icon_lbl = ic_lbl
                lay.addWidget(ic_lbl, 0, Qt.AlignVCenter)
            if label:
                tx_lbl = QLabel(label)
                tx_lbl.setObjectName("ribbonTextLbl")
                tx_lbl.setAttribute(Qt.WA_TransparentForMouseEvents)
                tx_lbl.setAlignment(Qt.AlignCenter)
                btn._text_lbl = tx_lbl
                lay.addWidget(tx_lbl, 0, Qt.AlignVCenter)

        def _make_pill_btn(label, icon_key=None, checkable=False):
            btn = QToolButton()
            btn.setObjectName("ribbonIconOnlyBtn" if (not label and icon_key) else "ribbonBtn")
            btn.setCheckable(checkable)
            btn.setCursor(Qt.PointingHandCursor)
            btn.setSizePolicy(QSizePolicy.Minimum, QSizePolicy.Fixed)
            _attach_centered_content(btn, label, icon_key, right_pad=0)
            if label:
                fm = btn.fontMetrics()
                w = fm.horizontalAdvance(label) + (20 if icon_key else 0) + 24
                btn.setMinimumWidth(w)
            return btn

        def _make_split_btn(label, icon_key, default_fn, menu_items):
            wrap = QFrame()
            wrap.setObjectName("ribbonSplitWrap")
            wrap.setSizePolicy(QSizePolicy.Minimum, QSizePolicy.Fixed)
            hl = QHBoxLayout(wrap)
            hl.setContentsMargins(0, 0, 0, 0)
            hl.setSpacing(0)

            main_btn = QToolButton()
            main_btn.setObjectName("ribbonSplitMain")
            main_btn.setCursor(Qt.PointingHandCursor)
            main_btn.setSizePolicy(QSizePolicy.Minimum, QSizePolicy.Fixed)
            _attach_centered_content(main_btn, label, icon_key, right_pad=0)
            if label:
                fm = main_btn.fontMetrics()
                main_btn.setMinimumWidth(fm.horizontalAdvance(label) + (22 if icon_key else 0) + 22)
            main_btn.clicked.connect(default_fn)

            arrow_btn = QToolButton()
            arrow_btn.setObjectName("ribbonSplitArrow")
            arrow_btn.setCursor(Qt.PointingHandCursor)
            arrow_btn.setPopupMode(QToolButton.InstantPopup)
            arrow_btn.setProperty("lucide_icon", "chevron_down")
            arrow_btn.setIconSize(QSize(13, 13))

            menu = QMenu(wrap)
            for item_label, fn in menu_items:
                act = QAction(item_label, wrap)
                act.triggered.connect(fn)
                menu.addAction(act)
            arrow_btn.setMenu(menu)

            hl.addWidget(main_btn)
            hl.addWidget(arrow_btn)
            wrap._main_btn = main_btn
            wrap._arrow_btn = arrow_btn
            return wrap

        # File group
        self.open_btn = _make_pill_btn("Open", "open")
        self.save_btn = _make_pill_btn("Save", "save")
        tb.addWidget(self.open_btn)
        tb.addWidget(self.save_btn)
        tb.addSeparator()

        # Row group (Smart combined Add / Insert + Duplicate + Delete)
        self.row_smart_btn = _make_split_btn(
            "Row",
            "row_add",
            self._smart_add_or_insert_row,
            [
                ("Insert Row Below (Smart)", self._insert_row_below),
                ("Insert Row Above", self._insert_row),
                ("Add Row at End", self._add_row),
            ],
        )
        self.add_btn = self.row_smart_btn
        self.ins_btn = self.row_smart_btn
        self.dup_btn = _make_pill_btn("Duplicate", "duplicate")
        self.del_btn = _make_pill_btn("Delete", "trash")
        tb.addWidget(self.row_smart_btn)
        tb.addWidget(self.dup_btn)
        tb.addWidget(self.del_btn)
        tb.addSeparator()

        # Column group (Add / Insert Col + Remove Col)
        self.col_smart_btn = _make_split_btn(
            "Column",
            "col_add",
            self._add_col_at_end,
            [
                ("Add Column at End", self._add_col_at_end),
                ("Insert Column Left", self._insert_col_current_left),
                ("Insert Column Right", self._insert_col_current_right),
            ],
        )
        self.del_col_btn = _make_pill_btn("Remove Col", "col_del")
        tb.addWidget(self.col_smart_btn)
        tb.addWidget(self.del_col_btn)
        tb.addSeparator()

        # Edit & View group
        self.undo_btn = _make_pill_btn("", "undo")
        self.redo_btn = _make_pill_btn("", "redo")
        self.wrap_btn = _make_pill_btn("Wrap", "wrap", checkable=True)
        self.wrap_btn.setChecked(bool(self.config.get("wrap_text", False)))
        self.find_btn = _make_pill_btn("Find", "search")
        self.color_btn = _make_pill_btn("Colors", "palette")
        self.settings_btn = _make_pill_btn("Settings", "settings")
        for b in (self.undo_btn, self.redo_btn, self.wrap_btn,
                  self.find_btn, self.color_btn, self.settings_btn):
            tb.addWidget(b)

        self._search_wrap = QWidget()
        sr = QHBoxLayout(self._search_wrap)
        sr.setContentsMargins(10, 8, 10, 8)
        self.search = QLineEdit()
        self.search.setPlaceholderText("🔍 Search all columns…   (Esc to hide)")
        self.search.setClearButtonEnabled(True)
        sr.addWidget(self.search)
        self._search_wrap.setVisible(False)
        root.addWidget(self._search_wrap)

        self.tabbar = ColoredTabBar(
            self,
            get_default_accent=self._tab_default_accent,
            get_default_border=self._tab_default_border,
            get_theme=self._tab_theme,
            get_bg_alpha=self._tab_bg_alpha,
            get_accent_height=self._tab_accent_height,
        )
        self.tabbar.setExpanding(False)
        self.tabbar.setDrawBase(False)
        self.tabbar.setFixedHeight(38)
        self.tabbar.setContextMenuPolicy(Qt.CustomContextMenu)
        tab_container = QWidget()
        tab_container.setContextMenuPolicy(Qt.CustomContextMenu)
        tab_container.customContextMenuRequested.connect(self._global_context_menu)
        tab_lay = QHBoxLayout(tab_container)
        tab_lay.setContentsMargins(0, 8, 0, 0)
        tab_lay.setSpacing(0)
        tab_lay.addWidget(self.tabbar)
        self.add_sheet_btn = QPushButton("＋")
        self.add_sheet_btn.setObjectName("addSheetBtn")
        self.add_sheet_btn.setFixedSize(38, 38)
        self.add_sheet_btn.setCursor(Qt.PointingHandCursor)
        self.add_sheet_btn.clicked.connect(self._new_sheet)
        tab_lay.addWidget(self.add_sheet_btn, 0, Qt.AlignBottom)
        tab_lay.addStretch(1)
        root.addWidget(tab_container)

        self.frozen_view = QTableView()
        self.frozen_view.setVisible(False)
        self.frozen_view.setSelectionMode(QAbstractItemView.SingleSelection)
        self.frozen_view.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.frozen_view.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.frozen_view.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.frozen_view.setEditTriggers(
            QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed
            | QAbstractItemView.AnyKeyPressed)
        self.frozen_view.verticalHeader().hide()
        self.frozen_view.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.frozen_view.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)

        self.view = QTableView()
        self.view.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.view.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.view.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.view.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.view.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.view.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.view.setAutoScroll(True)
        self.view.setEditTriggers(
            QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed
            | QAbstractItemView.AnyKeyPressed)
        self.view.setSortingEnabled(True)
        self.view.setShowGrid(True)
        old_hh = self.view.horizontalHeader()
        old_hh.setParent(None)
        old_hh.deleteLater()
        hh = ColHeader(
            self.view,
            get_theme=self._tab_theme,
            get_accent=lambda: self.config.get("accent_color", "#3b82f6"),
        )
        self.view.setHorizontalHeader(hh)
        hh.setStretchLastSection(False)
        hh.setSectionsClickable(True)
        hh.setHighlightSections(False)
        hh.setContextMenuPolicy(Qt.CustomContextMenu)
        self.frozen_view.horizontalHeader().setContextMenuPolicy(Qt.CustomContextMenu)

        # Custom row header so it can optionally match row colors & hover
        old_vh = self.view.verticalHeader()
        old_vh.setParent(None)
        old_vh.deleteLater()
        self._row_header = RowHeader(self.view, self._row_header_paint_data)
        self._row_header.setSectionsClickable(True)
        self._row_header.setHighlightSections(True)
        self.view.setVerticalHeader(self._row_header)
        self._row_header.setContextMenuPolicy(Qt.CustomContextMenu)
        self._row_header.customContextMenuRequested.connect(self._row_header_context_menu)

        # Custom top-left corner Select-All button with centered theme circle
        self.view.setCornerButtonEnabled(False)
        self._corner_btn = TableCornerButton(
            self.view,
            get_theme=self._tab_theme,
            get_accent=lambda: self.config.get("accent_color", "#3b82f6"),
            on_select_all=self._select_all_cells,
        )
        self._corner_btn.show()

        # Manual 3-state sort (overrides Qt's auto-sorting)
        self.view.setSortingEnabled(False)
        # Kill Qt's built-in "click a header → select the whole column"
        # behavior. QTableView connects sectionPressed/sectionEntered to
        # its own selectColumn slot; disconnecting those makes header
        # clicks do ONLY sorting, nothing else.
        for _sig_name in ("sectionPressed", "sectionEntered"):
            try:
                getattr(hh, _sig_name).disconnect()
            except Exception:
                pass
        hh.sectionClicked.connect(self._on_header_clicked)

        self.view.setContextMenuPolicy(Qt.CustomContextMenu)
        self.view.customContextMenuRequested.connect(self._cell_context_menu)

        tc = QWidget(); tl = QHBoxLayout(tc)
        tl.setContentsMargins(10, 0, 10, 10); tl.setSpacing(0)
        tl.addWidget(self.frozen_view); tl.addWidget(self.view, 1)
        root.addWidget(tc, 1)

        sb = QStatusBar(); self.setStatusBar(sb)
        sb.setSizeGripEnabled(False)
        self.status_label = QLabel("Ready"); sb.addWidget(self.status_label, 1)

        # --- zoom bar (Excel-style, bottom right) ---
        self.zoom_out_btn = QToolButton()
        self.zoom_out_btn.setObjectName("zoomBtn")
        self.zoom_out_btn.setFixedSize(22, 22)
        self.zoom_out_btn.setIconSize(QSize(13, 13))
        self.zoom_out_btn.setCursor(Qt.PointingHandCursor)
        self.zoom_out_btn.setToolTip("Zoom out (Ctrl+-)")
        self.zoom_out_btn.clicked.connect(self.zoom_out)

        self.zoom_slider = JumpSlider(Qt.Horizontal)
        self.zoom_slider.setObjectName("zoomSlider")
        self.zoom_slider.setRange(50, 250)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(100)
        self.zoom_slider.setFixedHeight(22)
        self.zoom_slider.setCursor(Qt.PointingHandCursor)
        self.zoom_slider.setToolTip("Zoom 50–250%")

        # Ensure continuous, smooth dragging
        self.zoom_slider.setSingleStep(1)
        self.zoom_slider.setPageStep(5)
        self.zoom_slider.setTracking(True)
        self.zoom_slider.setTickPosition(QSlider.NoTicks)

        self.zoom_slider.valueChanged.connect(self._on_zoom_slider)

        self.zoom_in_btn = QToolButton()
        self.zoom_in_btn.setObjectName("zoomBtn")
        self.zoom_in_btn.setFixedSize(22, 22)
        self.zoom_in_btn.setIconSize(QSize(13, 13))
        self.zoom_in_btn.setCursor(Qt.PointingHandCursor)
        self.zoom_in_btn.setToolTip("Zoom in (Ctrl+=)")
        self.zoom_in_btn.clicked.connect(self.zoom_in)

        self.zoom_label = QLabel("100%")
        self.zoom_label.setObjectName("zoomPercent")
        self.zoom_label.setMinimumWidth(56)
        self.zoom_label.setFixedHeight(22)
        self.zoom_label.setAlignment(Qt.AlignCenter)

        self.save_label = QLabel("")
        self._zoom_group = QWidget()
        self._zoom_group.setObjectName("zoomGroup")
        self._zoom_group.setFixedHeight(24)
        zg_lay = QHBoxLayout(self._zoom_group)
        zg_lay.setContentsMargins(6, 1, 6, 1)
        zg_lay.setSpacing(4)
        zg_lay.setAlignment(Qt.AlignVCenter)
        zg_lay.addWidget(self.zoom_out_btn, 0, Qt.AlignVCenter)
        zg_lay.addWidget(self.zoom_slider, 0, Qt.AlignVCenter)
        zg_lay.addWidget(self.zoom_in_btn, 0, Qt.AlignVCenter)
        zg_lay.addWidget(self.zoom_label, 0, Qt.AlignVCenter)
        self.sort_label = QLabel("")
        self.sort_label.setObjectName("sortIndicator")
        self.sort_label.setVisible(False)
        sb.addPermanentWidget(self.sort_label)
        sb.addPermanentWidget(self.save_label)
        sb.addPermanentWidget(self._zoom_group)

        self._toast = Toast(self)
        self._spell_engine = SpellEngine(
            lang=self.config.get("spell_language", "en"),
            custom_words=self.config.get("custom_dictionary", []),
        )
        self._active_editor = None
        self._md_bar = MarkdownFormatBar(
            self,
            get_theme=self._tab_theme,
            get_accent=lambda: self.config.get("accent_color", "#3b82f6"),
            on_action=self._apply_md_format,
        )
        self._md_bar.hide()

        self.open_btn.clicked.connect(self._open_dialog)
        self.save_btn.clicked.connect(self._save_file)
        self.dup_btn.clicked.connect(self._duplicate_row)
        self.del_btn.clicked.connect(self._delete_row)
        self.del_col_btn.clicked.connect(self._delete_current_col)
        self.undo_btn.clicked.connect(self.undo)
        self.redo_btn.clicked.connect(self.redo)
        self.wrap_btn.toggled.connect(self._toggle_wrap_from_ribbon)
        self.find_btn.clicked.connect(self._toggle_search)
        self.color_btn.clicked.connect(self._cycle_row_coloring)
        self.settings_btn.clicked.connect(self._open_settings)
        self.search.textChanged.connect(self._on_search)
        self.tabbar.currentChanged.connect(self._on_tab_changed)
        self.tabbar.customContextMenuRequested.connect(self._tab_context_menu)
        hh.customContextMenuRequested.connect(self._col_header_context_menu)
        self.frozen_view.horizontalHeader().customContextMenuRequested.connect(
            self._col_header_context_menu)
        hh.sectionResized.connect(self._on_col_resized)
        self.frozen_view.horizontalHeader().sectionResized.connect(
            self._on_frozen_col_resized)

        self._vscroll_anim = None
        self._vscroll_target = 0

        vsb = self.view.verticalScrollBar()
        vsb.valueChanged.connect(self.frozen_view.verticalScrollBar().setValue)
        self.frozen_view.verticalScrollBar().valueChanged.connect(vsb.setValue)

        # Grid + selection border rendered by a delegate so model
        # BackgroundRole (row colors) is preserved. Native grid is off.
        self.view.setShowGrid(False)
        self.frozen_view.setShowGrid(False)
        self._row_height_anim = None
        self._grid_delegate = GridDelegate(
            self._grid_cfg, self._sel_cfg,
            lambda: self.config.get("wrap_text", False),
            lambda: self.config.get("cell_newline_key", "Shift+Enter"),
            self._on_cell_enter_commit,
            self._show_markdown_toolbar_for_editor,
            self._editor_context_menu,
            self._on_editor_content_resized,
            get_spell_engine=lambda: self._spell_engine,
            is_spell_enabled=lambda: bool(self.config.get("spell_check", True)),
            is_autocorrect_enabled=lambda: bool(self.config.get("spell_autocorrect", False)))
        self._grid_delegate.closeEditor.connect(self._hide_markdown_toolbar)
        self.view.setItemDelegate(self._grid_delegate)
        self.frozen_view.setItemDelegate(self._grid_delegate)

        self.view.installEventFilter(self)
        self.view.viewport().installEventFilter(self)
        self.view.horizontalHeader().installEventFilter(self)
        self.frozen_view.installEventFilter(self)
        self.frozen_view.viewport().installEventFilter(self)
        self.frozen_view.horizontalHeader().installEventFilter(self)
        self.search.installEventFilter(self)

    def _build_menu(self):
        self._menu_actions = {}
        m = self.menuBar()
        f = m.addMenu("&File")
        a = QAction("Open…", self)
        a.triggered.connect(self._open_dialog); f.addAction(a)
        self._menu_actions["open_file"] = a
        a = QAction("Save", self)
        a.triggered.connect(self._save_file); f.addAction(a)
        self._menu_actions["save_file"] = a
        a = QAction("Reload from disk", self)
        a.triggered.connect(self._reload_file); f.addAction(a)
        f.addSeparator()
        a = QAction("Exit", self); a.setShortcut("Ctrl+Q")
        a.triggered.connect(self.close); f.addAction(a)

        e = m.addMenu("&Edit")
        a = QAction("Undo", self)
        a.triggered.connect(self.undo); e.addAction(a)
        self._menu_actions["undo"] = a
        a = QAction("Redo", self)
        a.triggered.connect(self.redo); e.addAction(a)
        self._menu_actions["redo"] = a
        e.addSeparator()
        a = QAction("Copy", self); a.setShortcut("Ctrl+C")
        a.triggered.connect(self._on_copy); e.addAction(a)
        a = QAction("Cut", self); a.setShortcut("Ctrl+X")
        a.triggered.connect(self._on_cut); e.addAction(a)
        a = QAction("Paste", self); a.setShortcut("Ctrl+V")
        a.triggered.connect(self._on_paste); e.addAction(a)
        e.addSeparator()
        a = QAction("Add Row", self)
        a.triggered.connect(self._add_row); e.addAction(a)
        self._menu_actions["add_row"] = a
        a = QAction("Insert Row Above", self)
        a.triggered.connect(self._insert_row); e.addAction(a)
        self._menu_actions["insert_row_above"] = a
        a = QAction("Insert Row Below", self)
        a.triggered.connect(self._insert_row_below); e.addAction(a)
        self._menu_actions["insert_row_below"] = a
        a = QAction("Duplicate Row", self)
        a.triggered.connect(self._duplicate_row); e.addAction(a)
        self._menu_actions["duplicate_row"] = a
        a = QAction("Delete Row", self)
        a.triggered.connect(self._delete_row); e.addAction(a)
        self._menu_actions["delete_row"] = a

        v = m.addMenu("&View")

        # Direct visibility toggles
        self._act_show_ribbon = QAction("Show Ribbon", self)
        self._act_show_ribbon.setCheckable(True)
        self._act_show_ribbon.setChecked(
            self.config.get("show_toolbar", True))
        self._act_show_ribbon.toggled.connect(self._toggle_ribbon)
        v.addAction(self._act_show_ribbon)

        self._act_show_menubar = QAction("Show Menu Bar", self)
        self._act_show_menubar.setCheckable(True)
        self._act_show_menubar.setChecked(True)
        self._act_show_menubar.toggled.connect(self._toggle_menubar)
        v.addAction(self._act_show_menubar)

        self._act_show_statusbar = QAction("Show Status Bar", self)
        self._act_show_statusbar.setCheckable(True)
        self._act_show_statusbar.setChecked(
            self.config.get("show_statusbar", True))
        self._act_show_statusbar.toggled.connect(self._toggle_statusbar)
        v.addAction(self._act_show_statusbar)

        v.addSeparator()

        sort_menu = v.addMenu("Sort")
        a = QAction("Reset Sort (original order)", self)
        a.triggered.connect(lambda: self._set_sort(-1, False))
        sort_menu.addAction(a)
        sort_menu.addSeparator()
        # Common column shortcuts — these are the A/B/C columns typically
        # used by add_thought (index / entry / timestamp). Click a header
        # for any other column.
        a = QAction("By Index ↑", self)
        a.triggered.connect(lambda: self._set_sort(0, False))
        sort_menu.addAction(a)
        a = QAction("By Index ↓", self)
        a.triggered.connect(lambda: self._set_sort(0, True))
        sort_menu.addAction(a)
        sort_menu.addSeparator()
        a = QAction("By Entry ↑", self)
        a.triggered.connect(lambda: self._set_sort(1, False))
        sort_menu.addAction(a)
        a = QAction("By Entry ↓", self)
        a.triggered.connect(lambda: self._set_sort(1, True))
        sort_menu.addAction(a)
        sort_menu.addSeparator()
        a = QAction("By Date ↑", self)
        a.triggered.connect(lambda: self._set_sort(2, False))
        sort_menu.addAction(a)
        a = QAction("By Date ↓", self)
        a.triggered.connect(lambda: self._set_sort(2, True))
        sort_menu.addAction(a)

        v.addSeparator()
        a = QAction("Zoom In", self)
        a.triggered.connect(self.zoom_in); v.addAction(a)
        self._menu_actions["zoom_in"] = a
        a = QAction("Zoom Out", self)
        a.triggered.connect(self.zoom_out); v.addAction(a)
        self._menu_actions["zoom_out"] = a
        a = QAction("Reset Zoom", self)
        a.triggered.connect(self.zoom_reset); v.addAction(a)
        self._menu_actions["zoom_reset"] = a
        v.addSeparator()
        a = QAction("Cycle Row Coloring", self)
        a.triggered.connect(self._cycle_row_coloring); v.addAction(a)
        a = QAction("Settings…", self)
        a.triggered.connect(self._open_settings); v.addAction(a)
        self._menu_actions["settings"] = a

    def _bind_shortcuts(self):
        self._shortcuts = []
        self._apply_shortcuts()

    def _apply_shortcuts(self):
        for sc in getattr(self, "_shortcuts", []):
            try:
                sc.setEnabled(False)
                sc.deleteLater()
            except Exception:
                pass
        self._shortcuts = []

        sc_map = copy.deepcopy(DEFAULT_SHORTCUTS)
        sc_map.update(self.config.get("shortcuts", {}) or {})
        if not self.config.get("shortcuts") and self.config.get("delete_row_shortcut"):
            sc_map["delete_row"] = self.config["delete_row_shortcut"]

        # Sync menu action shortcut hints without creating duplicate QAction shortcuts
        for k, act in getattr(self, "_menu_actions", {}).items():
            seq_str = sc_map.get(k, "")
            act.setShortcut(QKeySequence(seq_str) if seq_str else QKeySequence())
            act.setShortcutContext(Qt.WindowShortcut)

        handlers = {
            "add_row":          self._add_row,
            "insert_row_above": self._insert_row,
            "insert_row_below": self._insert_row_below,
            "duplicate_row":    self._duplicate_row,
            "delete_row":       self._delete_row,
            "find":             self._toggle_search,
            "settings":         self._open_settings,
            "zoom_in":          self.zoom_in,
            "zoom_out":         self.zoom_out,
            "zoom_reset":       self.zoom_reset,
            "open_file":        self._open_dialog,
            "save_file":        self._save_file,
        }
        # Actions already bound on menu QActions don't need duplicate QShortcuts;
        # only bind standalone QShortcuts for actions NOT in _menu_actions, plus
        # secondary aliases that never collide.
        for k, fn in handlers.items():
            if k in getattr(self, "_menu_actions", {}):
                continue
            seq_str = (sc_map.get(k) or "").strip()
            if seq_str:
                sc = QShortcut(QKeySequence(seq_str), self)
                sc.setContext(Qt.WindowShortcut)
                sc.activated.connect(fn)
                self._shortcuts.append(sc)

        used = {s.strip().lower() for s in sc_map.values() if s}
        extra_aliases = [
            ("Ctrl+Shift+Z", self.redo),
            ("Ctrl++",       self.zoom_in),
            ("Ctrl+Shift+=", self.zoom_in),
            ("Ctrl+Num++",   self.zoom_in),
            ("Ctrl+Num+-",   self.zoom_out),
            ("Ctrl+Home",    self._go_first_cell),
            ("Ctrl+End",     self._go_last_cell),
        ]
        for alias_seq, fn in extra_aliases:
            if alias_seq.lower() not in used:
                sc = QShortcut(QKeySequence(alias_seq), self)
                sc.setContext(Qt.WindowShortcut)
                sc.activated.connect(fn)
                self._shortcuts.append(sc)

        # Refresh toolbar button tooltips with active shortcuts
        if hasattr(self, "row_smart_btn"):
            self.row_smart_btn.setToolTip(
                f"Smart Add / Insert Row (auto-enters edit mode)\n"
                f"Add at End: {sc_map.get('add_row', '')} · "
                f"Insert Below: {sc_map.get('insert_row_below', '')} · "
                f"Insert Above: {sc_map.get('insert_row_above', '')}"
            )
            self.dup_btn.setToolTip(f"Duplicate Row ({sc_map.get('duplicate_row', '')})")
            self.del_btn.setToolTip(f"Delete Row ({sc_map.get('delete_row', '')})")
            if hasattr(self, "col_smart_btn"):
                self.col_smart_btn.setToolTip("Add or Insert Column (dropdown for Left / Right)")
            if hasattr(self, "del_col_btn"):
                self.del_col_btn.setToolTip("Remove Selected Column")
            if hasattr(self, "undo_btn"):
                self.undo_btn.setToolTip(f"Undo ({sc_map.get('undo', '')})")
            if hasattr(self, "redo_btn"):
                self.redo_btn.setToolTip(f"Redo ({sc_map.get('redo', '')})")
            if hasattr(self, "wrap_btn"):
                self.wrap_btn.setToolTip("Toggle Wrap Text")
            if hasattr(self, "find_btn"):
                self.find_btn.setToolTip(f"Search ({sc_map.get('find', '')})")
            if hasattr(self, "settings_btn"):
                self.settings_btn.setToolTip(f"Settings ({sc_map.get('settings', '')})")

    def eventFilter(self, obj, ev):
        # Resolve widget refs safely — eventFilter can be called before
        # _build_ui finishes creating them (e.g. on the mini-bar's Polish event).
        pos = None
        view = getattr(self, "view", None)
        frozen_view = getattr(self, "frozen_view", None)
        search = getattr(self, "search", None)




        # Double-click on horizontal header (to add column past the end)
        if view is not None and (obj is view.horizontalHeader() or obj is frozen_view.horizontalHeader()):
            if ev.type() == QEvent.MouseButtonDblClick:
                pos = ev.position().toPoint()
                if view.horizontalHeader().logicalIndexAt(pos) < 0:
                    self._add_col_at_end()
                    return True

        if view is not None and (obj is view or obj is frozen_view or obj is view.viewport() or obj is frozen_view.viewport()):
            if ev.type() == QEvent.MouseButtonDblClick:
                pos = ev.position().toPoint()
                idx = view.indexAt(pos)
                if not idx.isValid() and view.model() is not None:
                    model = view.model()
                    
                    # Check if click is below the last row
                    if model.rowCount() > 0:
                        last_row_rect = view.visualRect(model.index(model.rowCount() - 1, 0))
                        if pos.y() > last_row_rect.bottom():
                            self._add_row_at_end()
                            return True
                            
                    # Check if click is right of the last column
                    if model.columnCount() > 0:
                        last_col_rect = view.visualRect(model.index(0, model.columnCount() - 1))
                        if pos.x() > last_col_rect.right():
                            self._add_col_at_end()
                            return True

            if ev.type() == QEvent.Wheel:
                if ev.modifiers() & Qt.ControlModifier:
                    delta = ev.angleDelta().y()
                    if delta > 0:
                        self.zoom_in()
                    elif delta < 0:
                        self.zoom_out()
                    ev.accept()
                    return True
                elif not (ev.modifiers() & Qt.ShiftModifier):
                    dy = ev.angleDelta().y()
                    if dy != 0:
                        px_step = int(round((-dy / 120.0) * max(48, self._row_height_eff() * 1.6)))
                        self._smooth_scroll_vertical(px_step)
                        ev.accept()
                        return True

            if ev.type() in (QEvent.ShortcutOverride, QEvent.KeyPress):
                mods = ev.modifiers(); key = ev.key()
                if key in (Qt.Key_Delete, Qt.Key_Backspace) and not mods:
                    if (self.view.state() != QAbstractItemView.EditingState
                            and self.frozen_view.state() != QAbstractItemView.EditingState):
                        if ev.type() == QEvent.KeyPress:
                            self._clear_selection()
                        ev.accept()
                        return True

            if ev.type() == QEvent.KeyPress:
                mods = ev.modifiers(); key = ev.key()
                if (key in (Qt.Key_Up, Qt.Key_Down)
                        and not (mods & (Qt.ControlModifier | Qt.AltModifier))
                        and self.view.state() != QAbstractItemView.EditingState
                        and self.frozen_view.state() != QAbstractItemView.EditingState):
                    delta_r = -1 if key == Qt.Key_Up else 1
                    self._navigate_row_arrow(delta_r, extend=bool(mods & Qt.ShiftModifier))
                    ev.accept()
                    return True
                if mods & Qt.ControlModifier:
                    if key == Qt.Key_C: self._on_copy(); return True
                    if key == Qt.Key_X: self._on_cut(); return True
                    if key == Qt.Key_V: self._on_paste(); return True
                if key == Qt.Key_Escape:
                    if self.view.state() != QAbstractItemView.EditingState:
                        self.close(); return True
        elif search is not None and obj is search:
            if ev.type() == QEvent.KeyPress and ev.key() == Qt.Key_Escape:
                if search.text():
                    search.clear()
                    return True
                self._hide_search()
                return True
        return super().eventFilter(obj, ev)

    # ---------------------------------------------------------- grid
    def _grid_cfg(self):
        """Returns (visible, width, color) for the grid delegate."""
        t = THEMES.get(self.config.get("theme", "midnight"), THEMES["midnight"])
        visible = bool(self.config.get("show_gridlines", True))
        width = int(self.config.get("grid_line_width", 1))
        color_str = (self.config.get("grid_line_color", "") or "").strip()
        if not color_str:
            color_str = t["gridline"]
        return (visible, width, color_str)
        
    # ---------------------------------------------------------- sort
    def _on_header_clicked(self, section):
        """3-state sort: none → asc → desc → none."""
        if self._sort_col == section:
            if not self._sort_desc:
                self._sort_desc = True   # asc → desc
            else:
                self._sort_col = -1      # desc → none
                self._sort_desc = False
        else:
            self._sort_col = section
            self._sort_desc = False      # first click on a column = asc
        self._apply_sort()

    def _set_sort(self, col, desc):
        self._sort_col = col
        self._sort_desc = desc
        self._apply_sort()

    def _apply_sort(self):
        proxy = self.view.model()
        if proxy is None:
            return
        if self._sort_col < 0:
            proxy.clear_sort()
        else:
            order = Qt.DescendingOrder if self._sort_desc else Qt.AscendingOrder
            proxy.sort(self._sort_col, order)
        self._update_sort_indicator()
        self._update_status()

    def _after_cell_edit(self, edited_col):
        """Called by SheetModel.setData after every successful edit.
        - Recompute row heights so wrapped/multiline content fits
        - If sorting is active on the edited column, re-sort the proxy."""
        self._apply_wrap()
        # Sorting: re-apply only when the edited cell is in the sort column
        if self._sort_col < 0:
            return
        if edited_col != self._sort_col:
            return
        proxy = self.view.model()
        if proxy is None:
            return
        cur = self.view.currentIndex()
        was_valid = cur.isValid()
        cur_row = cur.row() if was_valid else -1
        self._apply_sort()
        if was_valid and 0 <= cur_row < proxy.rowCount():
            self.view.setCurrentIndex(proxy.index(cur_row, cur.column()))

    def _update_sort_indicator(self):
        if not hasattr(self, "sort_label"):
            return
        if self._sort_col < 0:
            self.sort_label.setText("")
            self.sort_label.setVisible(False)
            return
        arrow = "↓" if self._sort_desc else "↑"
        letter = get_column_letter(self._sort_col + 1)
        self.sort_label.setText(f"  Sort: {arrow} {letter}  ")
        self.sort_label.setVisible(True)

    def _apply_default_sort(self):
        """Apply the user's configured default sort on file open."""
        col = int(self.config.get("default_sort_col", -1))
        desc = bool(self.config.get("default_sort_desc", False))
        self._sort_col = col if col >= 0 else -1
        self._sort_desc = desc
        proxy = self.view.model()
        if proxy is not None:
            if self._sort_col < 0:
                proxy.clear_sort()
            else:
                order = Qt.DescendingOrder if self._sort_desc \
                        else Qt.AscendingOrder
                proxy.sort(self._sort_col, order)
        self._update_sort_indicator()

    # ---------------------------------------------------------- selection style
    def _sel_cfg(self):
        t = THEMES.get(self.config.get("theme", "midnight"), THEMES["midnight"])
        color = (self.config.get("select_border_color", "") or "").strip() \
                or self.config.get("accent_color", "#3b82f6")
        return {
            "border": bool(self.config.get("select_border", True)),
            "color": color,
            "width": int(self.config.get("select_border_width", 2)),
        }

    def _select_all_cells(self):
        if self.view.model() is None:
            return
        self.view.setFocus(Qt.OtherFocusReason)
        self.view.selectAll()
        if hasattr(self, "_row_header"):
            self._row_header.viewport().update()

    def _sync_corner_button_geometry(self):
        if not hasattr(self, "_corner_btn") or self._corner_btn is None:
            return
        vh = self.view.verticalHeader()
        hh = self.view.horizontalHeader()
        if vh.isVisible() and hh.isVisible():
            self._corner_btn.setGeometry(0, 0, vh.width(), hh.height())
            self._corner_btn.show()
            self._corner_btn.raise_()
        else:
            self._corner_btn.hide()

    def _row_header_paint_data(self, logical_index, is_hovered=False):
        """Return (bg, fg, border, is_selected, accent_bar) for the row header."""
        model = self._row_header.model()
        if model is None:
            return None
        t = THEMES.get(self.config.get("theme", "midnight"), THEMES["midnight"])
        acc = QColor(self.config.get("accent_color", "#3b82f6"))
        sel_model = self.view.selectionModel()
        is_selected = False
        if sel_model is not None:
            if sel_model.isRowSelected(logical_index, QModelIndex()):
                is_selected = True
            else:
                for ix in sel_model.selectedIndexes():
                    if ix.row() == logical_index:
                        is_selected = True
                        break
        if is_selected:
            sel_bg = (self.config.get("select_bg_override", "") or "").strip() \
                     or t["select_bg"]
            sel_fg = (self.config.get("select_fg_override", "") or "").strip() \
                     or "#ffffff"
            return QColor(sel_bg), QColor(sel_fg), QColor(t["border"]), True, acc
        if is_hovered:
            hov_bg = QColor(t["select_bg"])
            hov_bg.setAlpha(150)
            fg_c = QColor("#ffffff" if t.get("bg", "#000") != "#ffffff" else t["text"])
            return hov_bg, fg_c, QColor(t["border"]), False, acc
        if not self.config.get("row_header_match_row", False):
            fg_hex = (self.config.get("row_header_text_color", "") or "").strip() \
                     or t["header_text"]
            return QColor(t["header_bg"]), QColor(fg_hex), QColor(t["border"]), False, None
        idx = model.index(logical_index, 0)
        bg_brush = model.data(idx, Qt.BackgroundRole)
        if bg_brush is None or not isinstance(bg_brush, QBrush):
            return None
        bg = bg_brush.color()
        fg_hex = (self.config.get("row_header_text_color", "") or "").strip() \
                 or t["text_dim"]
        border = QColor(t["border"])
        return bg, QColor(fg_hex), border, False, None

    # ---------------------------------------------------------- theme
    def _apply_theme(self):
        t = THEMES.get(self.config.get("theme", "midnight"), THEMES["midnight"])
        acc = self.config.get("accent_color", "#3b82f6")
        fs = self.config.get("font_size", 18)
        ff = self.config.get("font_family", "Segoe UI")
        small = max(fs - 5, 11); med = max(fs - 2, 12)

        # Row header must use the same font size as the main cell text so
        # the numbers match the data visually. Explicit size prevents QSS 
        # reapplication (or clicking OK on Settings) from resetting it.
        if hasattr(self, "_row_header"):
            self._row_header.set_font_px(fs)
        if hasattr(self.view.horizontalHeader(), "set_font_px"):
            self.view.horizontalHeader().set_font_px(med)
            
        # Tab bar custom paint must use the same font size as the QSS
        if hasattr(self, "tabbar"):
            self.tabbar.set_font_px(med)

        window_bg  = t['bg']
        panel_qss  = t['panel']
        alt_qss    = t['bg_alt']
        header_qss = t['header_bg']
        table_bg   = t['bg']
        table_alt  = t['bg_alt']
        btn_solid = t['bg_alt']   # buttons and inputs stay solid for comfort

        # --- selection colors (overridable) ---
        sel_bg = (self.config.get("select_bg_override", "") or "").strip() \
                 or t['select_bg']
        sel_fg = (self.config.get("select_fg_override", "") or "").strip() \
                 or "#ffffff"

        # Grid is drawn by GridDelegate (installed in _build_ui).
        # Do NOT add QTableView::item QSS — QStyleSheetStyle would then
        # override the model's BackgroundRole and kill row colors.

        app = QApplication.instance()
        f = QFont(ff); f.setPixelSize(fs); app.setFont(f)

        # Render a crisp theme-matched checkmark PNG in memory/temp for QSS indicators
        chk_path = (HERE / ".chk_icon.png").as_posix()
        try:
            from PySide6.QtGui import QPixmap
            pm = QPixmap(32, 32)
            pm.fill(Qt.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.Antialiasing)
            pen = QPen(QColor("#ffffff"))
            pen.setWidthF(4.2)
            pen.setCapStyle(Qt.RoundCap)
            pen.setJoinStyle(Qt.RoundJoin)
            p.setPen(pen)
            p.drawLine(7, 17, 13, 23)
            p.drawLine(13, 23, 25, 9)
            p.end()
            pm.save(str(HERE / ".chk_icon.png"), "PNG")
        except Exception:
            chk_path = ""

        chk_img_rule = f'image: url("{chk_path}");' if chk_path else ""

        self.setStyleSheet(f"""
            QMainWindow {{ background:{window_bg}; color:{t['text']}; }}
            QWidget {{ background:{window_bg}; color:{t['text']}; }}
            QMenuBar {{ background:{t['panel']}; color:{t['text']}; border-bottom: 1px solid {t['border']}; padding: 2px 4px; }}
            QMenuBar::item {{ background: transparent; padding: 3px 12px; margin: 1px 2px; border-radius: 12px; border: 1px solid transparent; }}
            QMenuBar::item:selected {{ background:{t['header_bg']}; border: 1px solid {acc}; color:{t['text']}; }}
            QMenuBar::item:pressed {{ background:{acc}; color:#ffffff; }}
            QMenu {{ background:{t['panel']}; color:{t['text']};
                     border:1px solid {t['border']}; padding: 6px 0px; }}
            QMenu::item {{ padding: 6px 24px 6px 28px; margin: 0px 2px; }}
            QMenu::item:selected {{ background:{t['select_bg']}; color:#ffffff;
                                    border-radius: 4px; }}
            QMenu::indicator {{ width: 16px; height: 16px; margin-left: 6px; border-radius: 4px;
                                border: 1.5px solid {t['text_dim']}; background: {btn_solid}; }}
            QMenu::indicator:hover {{ border-color: {acc}; }}
            QMenu::indicator:checked {{ background: {acc}; border: 1.5px solid {acc};
                                        {chk_img_rule} }}
            QMenu::separator {{ height: 1px; background: {t['border']}; margin: 4px 10px; }}
            QToolBar#ribbonBar {{ background:{panel_qss}; border-bottom:1px solid {t['border']}; padding:7px 12px; spacing:7px; }}
            QToolBar#ribbonBar::separator {{ background:{t['border']}; width:1px; margin:4px 4px; }}
            QPushButton {{ background:{btn_solid}; color:{t['text']};
                border:1px solid {t['border']}; border-radius:8px;
                padding:8px 16px; font-size:{med}px; }}
            QPushButton:hover {{ background:{t['header_bg']}; border-color:{t['text_dim']}; }}
            QPushButton:pressed {{ background:{t['text_dim']}; color:{t['bg']}; }}
            QToolButton#ribbonBtn {{ background:{btn_solid}; color:{t['text']};
                border:1px solid {t['border']}; border-radius:17px;
                min-height:34px; max-height:34px;
                padding:0px; font-size:{med}px; font-weight:500; }}
            QToolButton#ribbonBtn:hover {{ background:{t['header_bg']}; border-color:{acc}; color:{t['text']}; }}
            QToolButton#ribbonBtn:pressed {{ background:{acc}; border-color:{acc}; color:#ffffff; }}
            QToolButton#ribbonBtn:checked {{ background:{sel_bg}; border-color:{acc}; color:#ffffff; }}
            QToolButton#ribbonIconOnlyBtn {{ background:{btn_solid}; color:{t['text']};
                border:1px solid {t['border']}; border-radius:17px;
                min-height:34px; max-height:34px; min-width:36px; max-width:36px;
                padding:0px; }}
            QToolButton#ribbonIconOnlyBtn:hover {{ background:{t['header_bg']}; border-color:{acc}; }}
            QToolButton#ribbonIconOnlyBtn:pressed {{ background:{acc}; border-color:{acc}; }}
            QFrame#ribbonSplitWrap {{
                background:{btn_solid};
                border:1px solid {t['border']};
                border-radius:17px;
                min-height:32px; max-height:32px;
            }}
            QFrame#ribbonSplitWrap:hover {{
                background:{t['header_bg']};
                border-color:{acc};
            }}
            QToolButton#ribbonSplitMain {{
                background:transparent;
                border:none;
                border-top-left-radius:16px;
                border-bottom-left-radius:16px;
                min-height:32px; max-height:32px;
                padding:0px;
            }}
            QToolButton#ribbonSplitMain:hover {{
                background:rgba(255,255,255,0.04);
            }}
            QToolButton#ribbonSplitMain:pressed {{
                background:{acc};
            }}
            QToolButton#ribbonSplitArrow {{
                background:transparent;
                border:none;
                border-left:1px solid {t['border']};
                border-top-right-radius:16px;
                border-bottom-right-radius:16px;
                min-height:32px; max-height:32px;
                min-width:24px; max-width:24px;
                padding:0px;
            }}
            QToolButton#ribbonSplitArrow:hover {{
                background:rgba(255,255,255,0.08);
            }}
            QToolButton#ribbonSplitArrow:pressed {{
                background:{acc};
            }}
            QToolButton#ribbonSplitArrow::menu-indicator {{
                image:none; width:0px;
            }}
            QToolButton#ribbonBtn QLabel, QToolButton#ribbonSplitMain QLabel, QToolButton#ribbonIconOnlyBtn QLabel {{
                background:transparent; border:none; padding:0px; margin:0px;
                color:{t['text']}; font-size:{max(13, min(15, med - 1))}px; font-weight:500;
            }}
            QToolButton#ribbonBtn:checked QLabel {{
                color:#ffffff;
            }}
            QLabel#ribbonTextLbl {{
                padding-top:0px;
            }}
            QLineEdit {{ background:{btn_solid}; color:{t['text']};
                border:1px solid {t['border']}; border-radius:8px;
                padding:8px 12px; font-size:{med}px;
                selection-background-color:{acc}; }}
            QLineEdit:focus {{ border-color:{acc}; }}
            QComboBox, QSpinBox {{ background:{btn_solid}; color:{t['text']};
                border:1px solid {t['border']}; border-radius:6px;
                padding:6px 10px; font-size:{med}px; }}
            QCheckBox {{ color:{t['text']}; font-size:{med}px; spacing: 8px; padding: 2px 0px; min-height: 24px; }}
            QCheckBox::indicator {{ width: 18px; height: 18px; border-radius: 5px;
                                    border: 1.5px solid {t['text_dim']}; background: {btn_solid}; }}
            QCheckBox::indicator:hover {{ border-color: {acc}; background: {t['header_bg']}; }}
            QCheckBox::indicator:checked {{ background: {acc}; border: 1.5px solid {acc};
                                            {chk_img_rule} }}
            QCheckBox::indicator:checked:hover {{ background: {acc}; border-color: {t['text']}; }}
            QTextEdit {{ background:{btn_solid}; color:{t['text']}; 
                border:2px solid {acc}; font-size:{med}px; padding: 2px; }}
                
            QTabBar {{ padding: 0px; margin: 0px; border: none; }}
            QTabBar::tab {{ background: {alt_qss};
                padding:0px 22px; border:none;
                border-top-left-radius:10px;
                border-top-right-radius:10px; margin-right:2px; margin-top:0px; margin-bottom:0px; margin-left:0px;
                min-width: 60px; min-height: 38px; max-height: 38px;
                font-size:{med}px; }}
            QTabBar::tab:selected {{ background: {panel_qss}; }}
            QTabBar::tab:hover:!selected {{ background: {t['header_bg']}; }}
            QTableView {{ background:{table_bg}; alternate-background-color:{table_alt};
                color:{t['text']}; gridline-color:transparent;
                selection-background-color:{sel_bg}; selection-color:{sel_fg};
                border:1px solid {t['border']}; border-radius:8px; }}
            QHeaderView::section {{ background:{header_qss}; color:{t['header_text']};
                border:none; border-right:1px solid {t['border']};
                border-bottom:1px solid {t['border']};
                padding:8px; font-weight:700; font-size:{med}px; }}
            QStatusBar {{ background:{panel_qss}; color:{t['text_dim']};
                border-top:1px solid {t['border']}; font-size:{small}px; padding:2px 4px; }}
            QStatusBar::item {{ border:none; margin:0px 2px; }}
            QStatusBar QLabel {{ background:{t['bg']}; color:{t['text_dim']};
                border:none; border-radius:4px; padding:2px 8px; font-size:{small}px; }}
            QScrollBar:vertical {{
                background: transparent;
                border: none;
                width: 10px;
                margin: 4px 2px 4px 0px;
            }}
            QScrollBar:horizontal {{
                background: transparent;
                border: none;
                height: 10px;
                margin: 0px 4px 2px 4px;
            }}
            QScrollBar::handle:vertical {{
                background: {t['border']};
                border-radius: 4px;
                min-height: 32px;
            }}
            QScrollBar::handle:horizontal {{
                background: {t['border']};
                border-radius: 4px;
                min-width: 32px;
            }}
            QScrollBar::handle:vertical:hover, QScrollBar::handle:horizontal:hover {{
                background: {t['text_dim']};
            }}
            QScrollBar::handle:vertical:pressed, QScrollBar::handle:horizontal:pressed {{
                background: {acc};
            }}
            QScrollBar::add-line, QScrollBar::sub-line,
            QScrollBar::add-page, QScrollBar::sub-page {{
                background: none;
                border: none;
                width: 0px;
                height: 0px;
            }}
            QSlider {{ border: none; background: transparent; }}
            QSlider::groove:horizontal {{ background:{t['border']}; height:3px;
                border-radius:1px; margin:0px 6px; }}
            QSlider::sub-page:horizontal {{ background:{acc}; height:3px;
                border-radius:1px; margin:0px 6px; }}
            QSlider::add-page:horizontal {{ background:{t['border']}; height:3px;
                border-radius:1px; margin:0px 6px; }}
            QSlider::handle:horizontal {{ background:{t['text']}; border:none;
                width:12px; height:12px; margin:-4px -6px; border-radius:6px; }}
            QSlider::handle:horizontal:hover {{ background:{acc}; border:none; }}

            #zoomGroup {{
                background: {t['bg']};
                border: none;
                border-radius: 4px;
                padding: 0px;
                margin: 0px;
            }}
            #zoomGroup QLabel {{
                background: transparent;
                color: {t['text_dim']};
                font-size: {small}px;
                font-weight: 600;
                padding: 0px;
                margin: 0px;
            }}
            #zoomBtn {{
                background: transparent;
                border: none;
                border-radius: 4px;
                min-width: 22px; max-width: 22px;
                min-height: 22px; max-height: 22px;
                padding: 0px; margin: 0px;
            }}
            #zoomBtn:hover {{ background: {t['header_bg']}; }}
            #zoomBtn:pressed {{ background: {acc}; }}
            #zoomSlider {{
                min-height: 22px; max-height: 22px;
                background: transparent;
            }}
            #zoomPercent {{ color: {t['text_dim']}; font-size: {small}px;
                font-weight: 600; background: transparent;
                padding: 0; margin: 0; }}
            #zoomSlider {{ background: transparent; padding: 0; margin: 0; }}
            #zoomSlider::groove:horizontal {{ background: {t['border']};
                height: 3px; border-radius: 1px; }}
            #zoomSlider::sub-page:horizontal {{ background: {t['text_dim']};
                height: 3px; border-radius: 1px; }}
            #zoomSlider::handle:horizontal {{ background: {t['text_dim']};
                width: 12px; height: 12px; margin: -5px 0; border-radius: 6px; }}
            #zoomSlider::handle:horizontal:hover {{ background: {t['text']}; }}
            #vNavSlider {{ background: transparent; padding: 4px 0px; margin: 0px; }}
            #vNavSlider::groove:vertical {{ background: {t['border']};
                width: 4px; border-radius: 2px; }}
            #vNavSlider::sub-page:vertical {{ background: {t['border']};
                width: 4px; border-radius: 2px; }}
            #vNavSlider::add-page:vertical {{ background: {acc};
                width: 4px; border-radius: 2px; }}
            #vNavSlider::handle:vertical {{ background: {t['text_dim']};
                width: 12px; height: 22px; margin: 0 -4px; border-radius: 6px; }}
            #vNavSlider::handle:vertical:hover {{ background: {acc}; }}
            #vNavSlider::handle:vertical:pressed {{ background: #ffffff; }}
            #addSheetBtn {{ background: {alt_qss}; color: {t['text_dim']};
                border: none;
                border-top-left-radius: 10px; border-top-right-radius: 10px;
                font-size: {med}px; font-weight: 700; padding: 0;
                min-width: 38px; max-width: 38px; min-height: 38px; max-height: 38px;
                margin-top: 0px; margin-bottom: 0px; margin-right: 0px; margin-left: 0px; }}
            #addSheetBtn:hover {{ background: {t['header_bg']}; color: {t['text']}; }}
            #sortIndicator {{ color: {t['text_dim']}; font-size: {small}px;
                font-weight: 600; padding: 0 4px;
                background: {alt_qss}; border-radius: 8px; }}
        """)
        for m in self.models.values(): m.refresh_style()
        self._apply_headers_visibility()
        self._apply_tab_colors()
        self._update_sort_indicator()
        if hasattr(self, "_md_bar") and self._md_bar is not None:
            self._md_bar.apply_theme()

        if hasattr(self, "zoom_out_btn") and self.zoom_out_btn is not None:
            self.zoom_out_btn.setIcon(make_lucide_icon("minus", t["text_dim"], 13))
        if hasattr(self, "zoom_in_btn") and self.zoom_in_btn is not None:
            self.zoom_in_btn.setIcon(make_lucide_icon("plus", t["text_dim"], 13))

        # Render / recolor all Lucide vector icons on the ribbon
        if hasattr(self, "_toolbar"):
            icon_px = max(15, min(17, med - 1))
            rib_font = QFont(ff)
            rib_font.setPixelSize(max(13, min(15, med - 1)))
            rib_fm = QFontMetrics(rib_font)
            for btn in self._toolbar.findChildren(QAbstractButton):
                ikey = btn.property("lucide_icon")
                if ikey:
                    icon_pm = make_lucide_icon(ikey, t["text"], icon_px).pixmap(icon_px, icon_px)
                    if hasattr(btn, "_icon_lbl") and btn._icon_lbl is not None:
                        btn._icon_lbl.setPixmap(icon_pm)
                        btn._icon_lbl.setFixedSize(icon_px, icon_px)
                    else:
                        btn.setIconSize(QSize(icon_px, icon_px))
                        btn.setIcon(QIcon(icon_pm))
                if hasattr(btn, "_text_lbl") and btn._text_lbl is not None:
                    txt = btn._text_lbl.text()
                    extra = 22 if btn.objectName() == "ribbonSplitMain" else 28
                    btn.setMinimumWidth(rib_fm.horizontalAdvance(txt) + (icon_px + 7 if ikey else 0) + extra)

        # Repaint the row header when colors change
        if hasattr(self, "_row_header"):
            self._row_header.viewport().update()

    def _apply_headers_visibility(self):
        show_rows = self.config.get("show_row_numbers", True)
        show_cols = self.config.get("show_col_letters", True)
        self.view.verticalHeader().setVisible(show_rows)
        self.view.horizontalHeader().setVisible(show_cols)
        self.frozen_view.verticalHeader().setVisible(False)
        self.frozen_view.horizontalHeader().setVisible(show_cols)
        # Native grid stays disabled — the GridDelegate draws custom lines
        self.view.setShowGrid(False)
        self.frozen_view.setShowGrid(False)

        # Row header width & corner button geometry
        if hasattr(self, "_row_header"):
            rw = int(self.config.get("row_header_width", 40))
            self._row_header.setFixedWidth(rw)
        self._sync_corner_button_geometry()

        # Chrome visibility
        if hasattr(self, "_toolbar"):
            self._toolbar.setVisible(
                self.config.get("show_toolbar", True))
        sb = self.statusBar()
        if sb is not None:
            sb.setVisible(self.config.get("show_statusbar", True))

        # Edit trigger mode
        mode = self.config.get("edit_trigger", "both")
        trig = QAbstractItemView.NoEditTriggers
        if mode in ("double", "both"):
            trig = trig | QAbstractItemView.DoubleClicked
        if mode in ("any", "both"):
            trig = (trig | QAbstractItemView.EditKeyPressed
                    | QAbstractItemView.AnyKeyPressed)
        self.view.setEditTriggers(trig)
        self.frozen_view.setEditTriggers(trig)

        # Repaint so delegate picks up any grid config change immediately
        if hasattr(self, "view"):
            self.view.viewport().update()
            self.frozen_view.viewport().update()
            
    def _update_tab_text_colors(self):
        # Kept as an alias so existing callers keep working
        self._apply_tab_colors()

    # ---------------------------------------------------------- file ops
    def _open_dialog(self):
        start = str(Path(self.file_path).parent) if self.file_path else ""
        p, _ = QFileDialog.getOpenFileName(
            self, "Open Excel File", start, "Excel Files (*.xlsx *.xlsm)")
        if p: self._open_file(p)

    def _reload_file(self):
        if not self.file_path: return
        if self.dirty:
            r = QMessageBox.question(
                self, "Discard changes?",
                "You have unsaved changes. Reload anyway?",
                QMessageBox.Yes | QMessageBox.No)
            if r != QMessageBox.Yes: return
        self._open_file(self.file_path)

    def _open_file(self, path):
        if not path: return
        p = Path(path)
        if not p.exists():
            QMessageBox.warning(self, "File not found", f"Not found:\n{path}"); return
        
        # Remember this path so the same file reopens next launch.
        self.config["file_path"] = str(p)
        save_config(self.config)

        wb = None
        try:
            kwargs = {"data_only": False}
            if p.suffix.lower() == ".xlsm": kwargs["keep_vba"] = True
            wb = openpyxl.load_workbook(path, **kwargs)
        except PermissionError:
            QMessageBox.critical(self, "File locked",
                "The file is open in Excel.\n\nClose it first and try again."); return
        except Exception as e:
            QMessageBox.critical(self, "Could not open", str(e)); return
        if wb is None:
            return

        self.workbook = wb
        self.file_path = path
        self.sheets.clear(); self.sheet_order.clear()
        self.models.clear(); self.proxies.clear()
        self.undo_stack.clear(); self.redo_stack.clear()
        self.dirty = False

        for ws in wb.worksheets:
            sd = SheetData(ws.title)
            for row in ws.iter_rows():
                vals, styles = [], []
                for cell in row:
                    vals.append(cell.value)
                    styles.append(_capture_style(cell))
                sd.rows.append(vals)
                sd.styles.append(styles)
            for col_letter, dim in ws.column_dimensions.items():
                if getattr(dim, "hidden", False):
                    try: sd.hidden_cols.add(column_index_from_string(col_letter) - 1)
                    except (ValueError, TypeError): pass
            sd.hidden = (ws.sheet_state == "hidden")
            # Tab colors: read from CONFIG (UI-only) — never from the file.
            sd.tab_color = self._get_tab_color(ws.title)
            sd.tab_bg_color = self._get_tab_bg_color(ws.title)
            sd.tab_accent = self._get_tab_accent_color(ws.title)
            self.sheets[ws.title] = sd
            if not sd.hidden:
                self.sheet_order.append(ws.title)

        if not self.sheet_order and self.sheets:
            for n, sd in self.sheets.items():
                sd.hidden = False
                self.sheet_order.append(n)

        self._rebuild_tabbar()
        self._update_title()
        if self.sheet_order:
            self.tabbar.setCurrentIndex(0)
            self._switch_sheet(0)
            self._apply_default_sort()
        self._update_status()

    def _save_file(self):
        if not self.workbook or not self.file_path:
            self._toast.show_msg("No file open", color="#a33"); return
        if not self.dirty:
            self._toast.show_msg("No changes to save", color="#666"); return
        if self.config.get("auto_backup", False):
            try: shutil.copy2(self.file_path, str(self.file_path) + ".bak")
            except Exception: log_exc()
        try:
            for name, sd in self.sheets.items():
                ws = self.workbook[name]
                sd.sync_styles_len()
                nrows = len(sd.rows)
                ncols = max((len(r) for r in sd.rows), default=0)
                for r_i in range(nrows):
                    row_vals = sd.rows[r_i]
                    row_styles = sd.styles[r_i] if r_i < len(sd.styles) else []
                    for c_i in range(ncols):
                        cell = ws.cell(row=r_i + 1, column=c_i + 1)
                        cell.value = row_vals[c_i] if c_i < len(row_vals) else None
                        if c_i < len(row_styles) and row_styles[c_i]:
                            _apply_style(cell, row_styles[c_i])
                if nrows > 0 and ws.max_row > nrows:
                    ws.delete_rows(nrows + 1, ws.max_row - nrows)
                if ncols > 0 and ws.max_column > ncols:
                    ws.delete_cols(ncols + 1, ws.max_column - ncols)
                for col_letter, dim in ws.column_dimensions.items():
                    try: idx = column_index_from_string(col_letter) - 1
                    except (ValueError, TypeError): continue
                    dim.hidden = idx in sd.hidden_cols
                for idx in sd.hidden_cols:
                    ws.column_dimensions[get_column_letter(idx + 1)].hidden = True
                ws.sheet_state = "hidden" if sd.hidden else "visible"
                # NOTE: tab color is intentionally NOT written to the file
            # Atomic save: write to a temp file in the same folder, then
            # rename into place. If the process is killed mid-write
            # (Windows shutdown, crash, power loss), the ORIGINAL file
            # is untouched instead of being left truncated/corrupted.
            tgt = Path(self.file_path)
            tmp = tgt.with_name(tgt.stem + ".__saving__" + tgt.suffix)
            try:
                self.workbook.save(str(tmp))
                # os.replace is atomic on the same volume; retry briefly
                # in case Windows AV / Search Indexer holds the file.
                for _attempt in range(3):
                    try:
                        os.replace(str(tmp), str(tgt))
                        break
                    except PermissionError:
                        if _attempt == 2:
                            raise
                        import time as _t
                        _t.sleep(0.15)
            except Exception:
                try: tmp.unlink()
                except Exception: pass
                raise
            self.dirty = False
            self._last_save = datetime.datetime.now().strftime("%H:%M:%S")
            self._toast.show_msg("Saved ✓")
            self._update_title(); self._update_status()
        except PermissionError:
            QMessageBox.critical(self, "Cannot save",
                "The file is open in Excel.\n\nClose it first and try again.")
        except Exception as e:
            log_exc()
            QMessageBox.critical(self, "Save error", str(e))

    def closeEvent(self, ev):
        # Flush any pending debounced config writes before we exit
        try:
            if self._zoom_save_timer.isActive():
                self._zoom_save_timer.stop()
                self._persist_zoom()
            if self._col_save_timer.isActive():
                self._col_save_timer.stop()
                self._flush_col_widths()
        except Exception:
            log_exc()
        # During Windows shutdown / logout: don't show a modal — we
        # already saved in commitDataRequest. Showing one here makes
        # Windows force-kill the app (mid-write) which risks data loss
        # and dirty NTFS state.
        if self._session_ending:
            ev.accept()
            return
        if self.dirty and self.config.get("confirm_exit_unsaved", True):
            r = QMessageBox.question(
                self, "Unsaved changes",
                "You have unsaved changes. Save before closing?",
                QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
            if r == QMessageBox.Save:
                self._save_file()
                if self.dirty: ev.ignore(); return
            elif r == QMessageBox.Cancel:
                ev.ignore(); return
        ev.accept()

    # ---------------------------------------------------------- tab colors (UI only)
    def _tab_default_bg(self, is_selected):
        t = THEMES.get(self.config.get("theme", "midnight"),
                       THEMES["midnight"])
        return QColor(t["panel"] if is_selected else t["bg_alt"])

    def _tab_default_accent(self):
        return QColor(self.config.get("accent_color", "#3b82f6"))

    def _tab_theme(self):
        return THEMES.get(self.config.get("theme", "midnight"),
                          THEMES["midnight"])

    def _tab_bg_alpha(self):
        return int(self.config.get("tab_bg_alpha", 0) or 0)

    def _tab_accent_height(self):
        return int(self.config.get("tab_accent_height", 3) or 3)

    def _tab_default_border(self):
        t = THEMES.get(self.config.get("theme", "midnight"),
                       THEMES["midnight"])
        return QColor(t["border"])

    def _tab_default_text(self, is_selected):
        t = THEMES.get(self.config.get("theme", "midnight"),
                       THEMES["midnight"])
        return QColor(t["text"] if is_selected else t["text_dim"])

    def _tab_color_key(self, sheet_name):
        if not self.file_path: return None
        return f"{Path(self.file_path).name}::{sheet_name}"

    def _get_tab_color(self, sheet_name):
        k = self._tab_color_key(sheet_name)
        if not k: return None
        return self.config.get("tab_colors", {}).get(k)

    def _store_tab_color(self, sheet_name, color):
        k = self._tab_color_key(sheet_name)
        if not k: return
        tc = self.config.setdefault("tab_colors", {})
        if color: tc[k] = color
        else: tc.pop(k, None)
        save_config(self.config)

    def _get_tab_bg_color(self, sheet_name):
        k = self._tab_color_key(sheet_name)
        if not k: return None
        return self.config.get("tab_bg_colors", {}).get(k)

    def _store_tab_bg_color(self, sheet_name, color):
        k = self._tab_color_key(sheet_name)
        if not k: return
        tc = self.config.setdefault("tab_bg_colors", {})
        if color: tc[k] = color
        else: tc.pop(k, None)
        save_config(self.config)

    def _get_tab_accent_color(self, sheet_name):
        k = self._tab_color_key(sheet_name)
        if not k: return None
        return self.config.get("tab_accents", {}).get(k)

    def _store_tab_accent_color(self, sheet_name, color):
        k = self._tab_color_key(sheet_name)
        if not k: return
        tc = self.config.setdefault("tab_accents", {})
        if color: tc[k] = color
        else: tc.pop(k, None)
        save_config(self.config)

    # ---------------------------------------------------------- sheet switching
    def _on_tab_changed(self, idx):
        self._hide_markdown_toolbar()
        if 0 <= idx < len(self.sheet_order): self._switch_sheet(idx)
        self._update_tab_text_colors()

    def _switch_sheet(self, idx):
        name = self.sheet_order[idx]
        self.current_sheet = name
        if name not in self.models:
            m = SheetModel(self, self.sheets[name])
            p = FilterProxy(); p.setSourceModel(m)
            self.models[name] = m; self.proxies[name] = p
        proxy = self.proxies[name]
        proxy.set_filter(self.search.text())

        self._restoring = True
        self.view.setModel(proxy)
        self.frozen_view.setModel(proxy)
        self._restoring = False

        try: self.view.selectionModel().currentChanged.disconnect()
        except Exception: pass
        try: self.frozen_view.selectionModel().currentChanged.disconnect()
        except Exception: pass
        try: self.view.selectionModel().selectionChanged.disconnect()
        except Exception: pass
        try: self.frozen_view.selectionModel().selectionChanged.disconnect()
        except Exception: pass
        self.view.selectionModel().currentChanged.connect(self._sync_from_main)
        self.frozen_view.selectionModel().currentChanged.connect(self._sync_from_frozen)
        self.view.selectionModel().selectionChanged.connect(
            self._on_selection_changed)
        self.frozen_view.selectionModel().selectionChanged.connect(
            self._on_selection_changed)

        self._apply_col_widths()
        self._apply_column_visibility()
        self._apply_row_height()
        self._apply_wrap()
        self._apply_headers_visibility()
        # Sync sort state with this sheet's own proxy (sorting is per-sheet)
        sc = proxy.sortColumn()
        self._sort_col = sc if sc is not None and sc >= 0 else -1
        self._sort_desc = (proxy.sortOrder() == Qt.DescendingOrder)
        self._update_sort_indicator()
        self._update_status()

    def _sync_from_main(self, cur, prev):
        if self._syncing or not cur.isValid() or not self.frozen_view.isVisible():
            return
        self._syncing = True
        fi = self.frozen_view.model().index(cur.row(), 0)
        if fi.isValid(): self.frozen_view.setCurrentIndex(fi)
        self._syncing = False

    def _sync_from_frozen(self, cur, prev):
        if self._syncing or not cur.isValid() or not self.frozen_view.isVisible():
            return
        self._syncing = True
        proxy = self.view.model()
        for c in range(proxy.columnCount()):
            if not self.view.isColumnHidden(c):
                self.view.setCurrentIndex(proxy.index(cur.row(), c)); break
        self._syncing = False

    def _on_table_vscroll_range_changed(self, min_v, max_v):
        if not hasattr(self, "v_nav_slider"):
            return
        self._syncing_vslider = True
        self.v_nav_slider.setRange(min_v, max_v)
        self.v_nav_slider.setVisible(max_v > min_v)
        self._syncing_vslider = False

    def _on_table_vscroll_changed(self, val):
        if not hasattr(self, "v_nav_slider") or self._syncing_vslider:
            return
        self._syncing_vslider = True
        self.v_nav_slider.setValue(val)
        self._syncing_vslider = False

    def _on_vnav_slider_moved(self, val):
        if self._syncing_vslider:
            return
        if getattr(self, "_vscroll_anim", None) is not None:
            try:
                self._vscroll_anim.stop()
            except Exception:
                pass
        self._syncing_vslider = True
        self.view.verticalScrollBar().setValue(val)
        self._syncing_vslider = False

    def _smooth_scroll_vertical(self, delta_px):
        vsb = self.view.verticalScrollBar()
        if vsb.maximum() <= vsb.minimum():
            return
        if getattr(self, "_vscroll_anim", None) is not None and self._vscroll_anim.state() == QVariantAnimation.Running:
            base = self._vscroll_target
        else:
            base = vsb.value()
        target = max(vsb.minimum(), min(vsb.maximum(), base + delta_px))
        self._vscroll_target = target
        if target == vsb.value():
            return
        if getattr(self, "_vscroll_anim", None) is not None:
            try:
                self._vscroll_anim.stop()
            except Exception:
                pass
        anim = QVariantAnimation(self)
        anim.setDuration(95)
        anim.setStartValue(vsb.value())
        anim.setEndValue(target)
        anim.setEasingCurve(QEasingCurve.OutCubic)
        anim.valueChanged.connect(lambda v: vsb.setValue(int(v)))
        anim.start()
        self._vscroll_anim = anim

    def _navigate_row_arrow(self, delta_r, extend=False):
        proxy = self.view.model()
        if proxy is None or proxy.rowCount() == 0:
            return
        cur = self.view.currentIndex()
        if not cur.isValid() and self.frozen_view.isVisible():
            cur = self.frozen_view.currentIndex()
        if not cur.isValid():
            first_col = 0
            for c in range(proxy.columnCount()):
                if not self.view.isColumnHidden(c):
                    first_col = c
                    break
            nxt = proxy.index(0, first_col)
        else:
            nr = max(0, min(proxy.rowCount() - 1, cur.row() + delta_r))
            nc = cur.column()
            if self.view.isColumnHidden(nc):
                for c in range(proxy.columnCount()):
                    if not self.view.isColumnHidden(c):
                        nc = c
                        break
            nxt = proxy.index(nr, nc)
        if not nxt.isValid():
            return
        sm = self.view.selectionModel()
        if sm is not None:
            flags = (QItemSelectionModel.Select | QItemSelectionModel.Current) if extend else (
                QItemSelectionModel.ClearAndSelect | QItemSelectionModel.Current)
            sm.setCurrentIndex(nxt, flags)
        else:
            self.view.setCurrentIndex(nxt)
        self.view.scrollTo(nxt, QAbstractItemView.EnsureVisible)
        self._update_status()

    def _on_selection_changed(self, selected=None, deselected=None):
        """Ensure the viewport scrolls smoothly to keep the active cell visible
        and force full repaint on every selection change."""
        if hasattr(self, "view"):
            cur = self.view.currentIndex()
            if cur.isValid():
                self.view.scrollTo(cur, QAbstractItemView.EnsureVisible)
            self.view.viewport().update()
            self.frozen_view.viewport().update()
        if hasattr(self, "_row_header"):
            self._row_header.viewport().update()

    # ---------------------------------------------------------- column widths
    def _apply_col_widths(self):
        proxy = self.view.model()
        if proxy is None: return
        self._autofitting = True
        key = f"{Path(self.file_path).name}::{self.current_sheet}" if self.file_path else ""
        saved = self.config.get("col_widths", {}).get(key, {})
        if saved:
            for cs, w in saved.items():
                c = int(cs)
                if c < proxy.columnCount():
                    self.view.setColumnWidth(c, int(w))
        elif self.config.get("autofit_on_open", True):
            self._autofit()
        # else: leave the file's own default widths (Qt sizes from content)
        self._autofitting = False

    def _autofit(self):
        proxy = self.view.model()
        if proxy is None: return
        fm = self.view.fontMetrics()
        max_w = self.config.get("max_col_width", 420)
        min_w = self.config.get("min_col_width", 70)
        nrows = min(proxy.rowCount(), 100)
        for c in range(proxy.columnCount()):
            widest = min_w
            for r in range(nrows):
                txt = proxy.data(proxy.index(r, c), Qt.DisplayRole) or ""
                w = fm.horizontalAdvance(str(txt)) + 28
                if w > widest: widest = w
            hdr = fm.horizontalAdvance(get_column_letter(c + 1)) + 34
            widest = min(max(widest, hdr), max_w)
            self.view.setColumnWidth(c, widest)

    def _save_col_width(self, idx, w, persist=True):
        if not self.file_path or not self.current_sheet: return
        if not self.config.get("remember_col_widths", True):
            return
        key = f"{Path(self.file_path).name}::{self.current_sheet}"
        self.config.setdefault("col_widths", {}).setdefault(key, {})[str(idx)] = w
        if persist:
            save_config(self.config)

    def _on_col_resized(self, idx, old, new):
        if self._autofitting: return
        if not self.current_sheet: return
        # Key by (sheet, col) so the pending batch is correct even if
        # the user switches tabs before the debounce timer fires.
        self._pending_col_sizes[(self.current_sheet, idx)] = new
        self._col_save_timer.start(400)
        if self.config.get("wrap_text", False):
            self._apply_wrap()

    def _flush_col_widths(self):
        """Write all pending column widths in a single JSON update.
        Dragging a column fires sectionResized once per pixel, so the
        old per-tick save_config() was writing the entire config file
        hundreds of times per drag."""
        if not self._pending_col_sizes:
            return
        if not self.file_path or not self.config.get("remember_col_widths", True):
            self._pending_col_sizes.clear()
            return
        fname = Path(self.file_path).name
        by_sheet = {}
        for (sheet, idx), w in self._pending_col_sizes.items():
            by_sheet.setdefault(sheet, {})[str(idx)] = w
        for sheet, cols in by_sheet.items():
            key = f"{fname}::{sheet}"
            d = self.config.setdefault("col_widths", {}).setdefault(key, {})
            d.update(cols)
        self._pending_col_sizes.clear()
        save_config(self.config)

    def _on_frozen_col_resized(self, idx, old, new):
        if idx != 0: return
        self.view.setColumnWidth(0, new)
        self.frozen_view.setFixedWidth(
            new + self.frozen_view.verticalHeader().width() + 4)
        if self._autofitting: return
        if not self.current_sheet: return
        self._pending_col_sizes[(self.current_sheet, 0)] = new
        self._col_save_timer.start(400)

    # ---------------------------------------------------------- row height / wrap
    def _row_height_eff(self):
        sd = self.sheets.get(self.current_sheet) if self.current_sheet else None
        base = (sd.overrides.get("row_height", self.config.get("row_height", 38))
                if sd else self.config.get("row_height", 38))
        return max(16, int(round(base * self._zoom)))

    def _apply_row_height(self):
        rh = self._row_height_eff()
        hrh_raw = int(self.config.get("header_row_height", 0))
        hrh = max(16, int(round(hrh_raw * self._zoom))) \
            if hrh_raw > 0 else rh
        is_hdr = self.config.get("first_row_is_header", True)
        for v in (self.view, self.frozen_view):
            vh = v.verticalHeader()
            vh.setSectionResizeMode(QHeaderView.Fixed)
            vh.setDefaultSectionSize(rh)
            proxy = v.model()
            if proxy:
                for r in range(proxy.rowCount()):
                    height = hrh if (r == 0 and is_hdr) else rh
                    v.setRowHeight(r, height)

    def _apply_wrap(self):
        wrap = self.config.get("wrap_text", False)
        self.view.setWordWrap(wrap)
        self.frozen_view.setWordWrap(wrap)
        proxy = self.view.model()
        if not proxy:
            return
        base_rh = self._row_height_eff()
        hrh_raw = int(self.config.get("header_row_height", 0))
        base_hrh = max(16, int(round(hrh_raw * self._zoom))) if hrh_raw > 0 else base_rh
        is_hdr = self.config.get("first_row_is_header", True)
        max_rh = int(self.config.get("max_row_height", 0))
        if max_rh > 0:
            max_rh = max(base_rh, int(round(max_rh * self._zoom)))

        src_model = proxy.sourceModel()
        cell_font = QFont(self.config.get("font_family", "Segoe UI"))
        cell_font.setPixelSize(
            src_model._font_size_eff() if hasattr(src_model, "_font_size_eff")
            else max(8, int(round(self.config.get("font_size", 18) * self._zoom)))
        )
        hdr_font = QFont(cell_font)
        if self.config.get("header_bold", True):
            hdr_font.setBold(True)

        fm_cell = QFontMetrics(cell_font)
        fm_hdr = QFontMetrics(hdr_font)
        line_h = fm_cell.lineSpacing()
        col_widths = [max(24, self.view.columnWidth(c) - 12)
                      for c in range(proxy.columnCount())]

        for v in (self.view, self.frozen_view):
            v.setWordWrap(wrap)
            v.setTextElideMode(Qt.ElideNone if wrap else Qt.ElideRight)
            vh = v.verticalHeader()
            vh.setSectionResizeMode(QHeaderView.Interactive)
            vh.setDefaultSectionSize(base_rh)

        for r in range(proxy.rowCount()):
            row_is_hdr = (r == 0 and is_hdr)
            min_h = base_hrh if row_is_hdr else base_rh
            needed_h = min_h
            fm = fm_hdr if row_is_hdr else fm_cell
            for c in range(proxy.columnCount()):
                if self.view.isColumnHidden(c):
                    continue
                txt = proxy.data(proxy.index(r, c), Qt.DisplayRole)
                if not txt:
                    continue
                s = str(txt)
                if wrap:
                    if has_markdown_formatting(s):
                        doc = QTextDocument()
                        doc.setDefaultFont(hdr_font if row_is_hdr else cell_font)
                        doc.setDocumentMargin(0)
                        doc.setTextWidth(col_widths[c])
                        doc.setHtml(md_to_html(s))
                        h = int(doc.size().height()) + 12
                    else:
                        br = fm.boundingRect(
                            QRect(0, 0, col_widths[c], 100000),
                            Qt.TextWordWrap | Qt.TextExpandTabs | Qt.AlignLeft, s)
                        h = br.height() + 12
                elif "\n" in s:
                    h = (s.count("\n") + 1) * line_h + 12
                else:
                    h = min_h
                if h > needed_h:
                    needed_h = h
            if max_rh > 0 and needed_h > max_rh:
                needed_h = max_rh
            self.view.setRowHeight(r, needed_h)
            self.frozen_view.setRowHeight(r, needed_h)
        self.view.viewport().update()
        self.frozen_view.viewport().update()

    # ---------------------------------------------------------- column visibility
    def _apply_column_visibility(self):
        proxy = self.view.model()
        if proxy is None: return
        sd = self.sheets.get(self.current_sheet)
        if sd is None: return
        frozen_on = self.config.get("frozen_first_col", False)
        col0_hidden = 0 in sd.hidden_cols
        show_frozen = (frozen_on and not col0_hidden and proxy.columnCount() > 0)
        if show_frozen:
            self.frozen_view.show()
            self.frozen_view.setColumnHidden(0, False)
            w = self.view.columnWidth(0) or 200
            self.frozen_view.setColumnWidth(0, w)
            self.frozen_view.setFixedWidth(
                w + self.frozen_view.verticalHeader().width() + 4)
        else:
            self.frozen_view.hide()
        for c in range(proxy.columnCount()):
            hide = (c in sd.hidden_cols) or (show_frozen and c == 0)
            self.view.setColumnHidden(c, hide)

    # ---------------------------------------------------------- search
    def _on_search(self, text):
        proxy = self.view.model()
        if proxy and hasattr(proxy, "set_filter"):
            proxy.set_filter(text)
            self._apply_wrap()
        self._update_status()

    # ---------------------------------------------------------- markdown toolbar & formatting
    def _on_editor_content_resized(self, editor):
        if editor is None or not editor.isVisible():
            return
        idx = getattr(editor, "_edit_index", QModelIndex())
        if not idx.isValid():
            return
        r, c = idx.row(), idx.column()
        target_view = self.frozen_view if (self.frozen_view.isVisible() and c == 0) else self.view
        col_w = max(24, target_view.columnWidth(c) - 10)
        doc = editor.document()
        doc.setTextWidth(col_w)
        doc_h = int(doc.size().height()) + 10

        base_rh = self._row_height_eff()
        hrh_raw = int(self.config.get("header_row_height", 0))
        base_hrh = max(16, int(round(hrh_raw * self._zoom))) if hrh_raw > 0 else base_rh
        is_hdr = self.config.get("first_row_is_header", True)
        min_h = base_hrh if (r == 0 and is_hdr) else base_rh

        target_h = max(min_h, doc_h)
        max_rh = int(self.config.get("max_row_height", 0))
        if max_rh > 0:
            max_rh_eff = max(min_h, int(round(max_rh * self._zoom)))
            if target_h > max_rh_eff:
                target_h = max_rh_eff
                editor.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
            else:
                editor.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        else:
            editor.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)

        cur_h = target_view.rowHeight(r)
        if abs(target_h - cur_h) <= 1:
            rect = target_view.visualRect(idx)
            if rect.isValid():
                editor.setGeometry(rect)
            return

        if getattr(self, "_row_height_anim", None) is not None:
            try:
                self._row_height_anim.stop()
            except Exception:
                pass

        anim = QVariantAnimation(self)
        anim.setDuration(115)
        anim.setStartValue(cur_h)
        anim.setEndValue(target_h)
        anim.setEasingCurve(QEasingCurve.OutCubic)

        def _step(val):
            h = int(val)
            self.view.setRowHeight(r, h)
            if self.frozen_view.isVisible():
                self.frozen_view.setRowHeight(r, h)
            try:
                if editor is not None and editor.isVisible():
                    vrect = target_view.visualRect(idx)
                    if vrect.isValid():
                        editor.setGeometry(vrect)
            except RuntimeError:
                pass

        anim.valueChanged.connect(_step)
        anim.start()
        self._row_height_anim = anim

    def _hide_markdown_toolbar(self, editor=None, hint=None):
        self._active_editor = None
        if hasattr(self, "_md_bar") and self._md_bar is not None:
            self._md_bar.hide()

    def _show_markdown_toolbar_for_editor(self, editor):
        if editor is None or not editor.isVisible():
            return
        self._active_editor = editor
        self._md_bar.apply_theme()
        self._md_bar.adjustSize()
        sel_rect = editor.cursorRect()
        top_left = editor.mapToGlobal(sel_rect.topLeft())
        x = max(12, top_left.x() - 20)
        y = max(12, top_left.y() - self._md_bar.height() - 8)
        self._md_bar.move(x, y)
        self._md_bar.show()
        self._md_bar.raise_()

    def _apply_md_format(self, action_key, value=None):
        ed = self._active_editor
        if ed is None or not isinstance(ed, RichCellEditor):
            fw = QApplication.focusWidget()
            if isinstance(fw, RichCellEditor):
                ed = fw
        if ed is None:
            return
        if action_key == "bold":
            ed.toggle_bold()
        elif action_key == "italic":
            ed.toggle_italic()
        elif action_key == "underline":
            ed.toggle_underline()
        elif action_key == "strikethrough":
            ed.toggle_strike()
        elif action_key == "code":
            ed.toggle_code()
        elif action_key == "list_checks":
            ed.toggle_checklist()
        elif action_key == "text_color":
            ed.apply_text_color(value)
        elif action_key == "highlight":
            ed.apply_highlight(value)
        elif action_key == "remove_format":
            ed.clear_formatting()
        ed.setFocus(Qt.OtherFocusReason)

    def _build_menu_markdown_strip(self, menu, target_editor=None):
        """Build a theme-matched Markdown formatting toolbar embedded inside a QMenu."""
        t = self._tab_theme()
        acc = self.config.get("accent_color", "#3b82f6")
        strip = QFrame(menu)
        strip.setStyleSheet(f"""
            QFrame {{ background:{t['bg_alt']}; border:1px solid {t['border']}; border-radius:10px; margin:4px 6px; }}
            QToolButton {{ background:transparent; border:1px solid transparent; border-radius:7px; padding:0px; }}
            QToolButton:hover {{ background:{t['header_bg']}; border-color:{acc}; }}
            QToolButton:pressed {{ background:{acc}; }}
        """)
        hl = QHBoxLayout(strip)
        hl.setContentsMargins(6, 4, 6, 4)
        hl.setSpacing(2)

        def _run_fmt(act_key, val=None):
            if target_editor is not None:
                self._active_editor = target_editor
                self._apply_md_format(act_key, val)
            else:
                self._format_selected_cells(act_key, val)
            menu.close()

        items = [
            ("bold", "Bold (Ctrl+B)"),
            ("italic", "Italic (Ctrl+I)"),
            ("underline", "Underline (Ctrl+U)"),
            ("strikethrough", "Strikethrough (Ctrl+Shift+X)"),
            ("code", "Inline Code (Ctrl+E)"),
            ("list_checks", "Checklist (Ctrl+Shift+L)"),
            ("type_color", "Font Color"),
            ("highlighter", "Highlight"),
            ("remove_format", "Clear Formatting"),
        ]
        for key, tip in items:
            b = QToolButton(strip)
            b.setToolTip(tip)
            b.setCursor(Qt.PointingHandCursor)
            b.setFixedSize(26, 26)
            b.setIconSize(QSize(14, 14))
            b.setIcon(make_lucide_icon(key, t["text"], 14))
            if key == "type_color":
                b.clicked.connect(lambda checked=False, btn=b: self._open_menu_swatch(btn, menu, target_editor, False))
            elif key == "highlighter":
                b.clicked.connect(lambda checked=False, btn=b: self._open_menu_swatch(btn, menu, target_editor, True))
            else:
                b.clicked.connect(lambda checked=False, k=key: _run_fmt(k, None))
            hl.addWidget(b)

        wa = QWidgetAction(menu)
        wa.setDefaultWidget(strip)
        menu.addAction(wa)

    def _open_menu_swatch(self, anchor_btn, parent_menu, target_editor, is_highlight):
        t = self._tab_theme()
        sub = QMenu(parent_menu)
        sub.setStyleSheet(f"""
            QMenu {{ background:{t['panel']}; color:{t['text']}; border:1px solid {t['border']}; padding:6px; border-radius:10px; }}
            QMenu::item {{ padding:5px 14px; border-radius:6px; }}
            QMenu::item:selected {{ background:{t['select_bg']}; color:#ffffff; }}
        """)
        swatches = HIGHLIGHT_SWATCHES if is_highlight else TEXT_COLOR_SWATCHES
        action_key = "highlight" if is_highlight else "text_color"

        def _pick(val):
            if target_editor is not None:
                self._active_editor = target_editor
                self._apply_md_format(action_key, val)
            else:
                self._format_selected_cells(action_key, val)
            sub.close()
            parent_menu.close()

        for name, hex_val in swatches:
            pm = QPixmap(14, 14)
            pm.fill(Qt.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.Antialiasing)
            if hex_val:
                p.setBrush(QColor(hex_val))
                p.setPen(QPen(QColor(t["border"]), 1))
            else:
                p.setBrush(Qt.NoBrush)
                p.setPen(QPen(QColor(t["text_dim"]), 1.5))
            p.drawRoundedRect(1, 1, 12, 12, 3, 3)
            if not hex_val:
                p.drawLine(2, 12, 12, 2)
            p.end()
            act = sub.addAction(QIcon(pm), name)
            act.triggered.connect(lambda checked=False, v=hex_val: _pick(v))

        sub.addSeparator()
        c_act = sub.addAction("Custom Color…")
        def _pick_custom():
            c = QColorDialog.getColor(QColor("#3b82f6"), self, "Pick Formatting Color")
            if c.isValid():
                _pick(c.name())
        c_act.triggered.connect(_pick_custom)
        sub.exec(anchor_btn.mapToGlobal(anchor_btn.rect().bottomLeft()))

    def _format_selected_cells(self, action_key, value=None):
        """Apply Markdown/rich formatting across all currently selected cells."""
        proxy = self.view.model()
        if not proxy:
            return
        sel = self.view.selectionModel().selectedIndexes()
        if not sel:
            cur = self.view.currentIndex()
            if cur.isValid():
                sel = [cur]
        if not sel:
            return
        m = proxy.sourceModel()
        self.push_undo()
        self._restoring = True
        changed = False
        for idx in sel:
            src = proxy.mapToSource(idx)
            r, c = src.row(), src.column()
            if r >= len(m.sheet.rows) or c >= len(m.sheet.rows[r]):
                continue
            raw = m.sheet.rows[r][c]
            if raw is None or str(raw).strip() == "":
                continue
            doc = QTextDocument()
            doc.setHtml(md_to_html(str(raw)))
            doc_cursor = QTextCursor(doc)
            doc_cursor.select(QTextCursor.Document)
            if action_key == "remove_format":
                m.sheet.rows[r][c] = doc.toPlainText()
                changed = True
                continue
            fmt = QTextCharFormat()
            if action_key == "bold":
                fmt.setFontWeight(QFont.Bold)
            elif action_key == "italic":
                fmt.setFontItalic(True)
            elif action_key == "underline":
                fmt.setFontUnderline(True)
            elif action_key == "strikethrough":
                fmt.setFontStrikeOut(True)
            elif action_key == "code":
                fmt.setFontFamily("Consolas")
                fmt.setProperty(QTextCharFormat.UserProperty + 1, True)
            elif action_key == "text_color":
                if value:
                    fmt.setForeground(QColor(value))
                else:
                    fmt.clearForeground()
            elif action_key == "highlight":
                if value:
                    qc = QColor(value)
                    fmt.setBackground(qc)
                    fg = "#111827" if (0.299 * qc.red() + 0.587 * qc.green() + 0.114 * qc.blue()) > 145 else "#ffffff"
                    fmt.setForeground(QColor(fg))
                else:
                    fmt.clearBackground()
                    fmt.clearForeground()
            elif action_key == "list_checks":
                txt = str(raw)
                if txt.startswith("- [ ] "):
                    m.sheet.rows[r][c] = "- [x] " + txt[6:]
                elif txt.startswith("- [x] "):
                    m.sheet.rows[r][c] = txt[6:]
                else:
                    m.sheet.rows[r][c] = "- [ ] " + txt
                changed = True
                continue
            doc_cursor.mergeCharFormat(fmt)
            m.sheet.rows[r][c] = html_to_md(doc)
            changed = True
        self._restoring = False
        if changed:
            m.refresh_style()
            self.mark_dirty()
            self._apply_wrap()

    def _toggle_spell_check(self, checked=None):
        val = (not bool(self.config.get("spell_check", True))) if checked is None else bool(checked)
        self.config["spell_check"] = val
        save_config(self.config)
        if hasattr(self, "view"):
            self.view.viewport().update()
        if hasattr(self, "frozen_view"):
            self.frozen_view.viewport().update()
        fw = QApplication.focusWidget()
        if isinstance(fw, RichCellEditor) and hasattr(fw, "_highlighter"):
            fw._highlighter.rehighlight()
        self._toast.show_msg(f"Auto spell check {'on' if val else 'off'}", color="#555")

    def _add_word_to_dictionary(self, word, editor=None):
        w = (word or "").strip()
        if not w:
            return
        self._spell_engine.add_to_dictionary(w)
        cur_list = list(self.config.get("custom_dictionary", []) or [])
        if w.lower() not in {x.lower() for x in cur_list}:
            cur_list.append(w)
            self.config["custom_dictionary"] = cur_list
            save_config(self.config)
        if editor is not None and hasattr(editor, "_highlighter"):
            editor._highlighter.rehighlight()
        self.view.viewport().update()
        self.frozen_view.viewport().update()
        self._toast.show_msg(f'Added "{w}" to dictionary', color="#555")

    def _ignore_spell_word(self, word, editor=None):
        w = (word or "").strip()
        if not w:
            return
        self._spell_engine.ignore_word(w)
        if editor is not None and hasattr(editor, "_highlighter"):
            editor._highlighter.rehighlight()
        self.view.viewport().update()
        self.frozen_view.viewport().update()

    def _editor_context_menu(self, editor, global_pos):
        self._active_editor = editor
        menu = QMenu(self)

        # Windows Notepad-style spelling suggestions at top if right-clicked on a typo
        if self.config.get("spell_check", True) and self._spell_engine is not None:
            local_pos = editor.viewport().mapFromGlobal(global_pos)
            click_cur = editor.cursorForPosition(local_pos)
            click_cur.select(QTextCursor.WordUnderCursor)
            word = click_cur.selectedText()
            if word and _WORD_TOKEN_RE.fullmatch(word) and not self._spell_engine.is_correct(word):
                suggs = self._spell_engine.suggestions(word, limit=5)
                if suggs:
                    for s in suggs:
                        act = menu.addAction(s)
                        f = act.font()
                        f.setBold(True)
                        act.setFont(f)
                        def _replace_with(checked=False, rep=s, c=QTextCursor(click_cur)):
                            fmt = c.charFormat()
                            c.beginEditBlock()
                            c.insertText(rep, fmt)
                            c.endEditBlock()
                            if hasattr(editor, "_highlighter"):
                                editor._highlighter.rehighlight()
                        act.triggered.connect(_replace_with)
                else:
                    no_act = menu.addAction("No spelling suggestions")
                    no_act.setEnabled(False)
                menu.addSeparator()
                menu.addAction(
                    f'Add "{word}" to Dictionary',
                    lambda checked=False, w=word: self._add_word_to_dictionary(w, editor),
                )
                menu.addAction(
                    f'Ignore "{word}"',
                    lambda checked=False, w=word: self._ignore_spell_word(w, editor),
                )
                menu.addSeparator()

        self._build_menu_markdown_strip(menu, target_editor=editor)
        menu.addSeparator()
        menu.addAction("Undo", editor.undo)
        menu.addAction("Redo", editor.redo)
        menu.addSeparator()
        menu.addAction("Cut", editor.cut)
        menu.addAction("Copy", editor.copy)
        menu.addAction("Paste", editor.paste)
        menu.addAction("Select All", editor.selectAll)
        menu.addSeparator()
        sc_act = menu.addAction("Auto Spell Check")
        sc_act.setCheckable(True)
        sc_act.setChecked(bool(self.config.get("spell_check", True)))
        sc_act.triggered.connect(self._toggle_spell_check)
        menu.exec(global_pos)

    def _replace_cell_typo(self, proxy_index, start, length, replacement):
        proxy = self.view.model()
        if not proxy or not proxy_index.isValid():
            return
        src = proxy.mapToSource(proxy_index)
        m = proxy.sourceModel()
        r, c = src.row(), src.column()
        if r >= len(m.sheet.rows) or c >= len(m.sheet.rows[r]):
            return
        raw = str(m.sheet.rows[r][c] or "")
        if start < 0 or start + length > len(raw):
            return
        updated = raw[:start] + replacement + raw[start + length:]
        m.setData(src, updated, Qt.EditRole)
        self._apply_wrap()
        self.view.viewport().update()
        self.frozen_view.viewport().update()

    # ---------------------------------------------------------- context menus
    def _cell_context_menu(self, pos):
        menu = QMenu(self)

        # Windows Notepad-style spelling suggestions at top if cell has misspelled words
        idx = self.view.indexAt(pos)
        if idx.isValid() and self.config.get("spell_check", True) and self._spell_engine is not None:
            raw_txt = str(idx.data(Qt.EditRole) or idx.data(Qt.DisplayRole) or "")
            typos = self._spell_engine.find_misspelled_spans(raw_txt)
            if typos:
                w_start, w_len, word = typos[0]
                suggs = self._spell_engine.suggestions(word, limit=5)
                if suggs:
                    for s in suggs:
                        act = menu.addAction(s)
                        f = act.font()
                        f.setBold(True)
                        act.setFont(f)
                        act.triggered.connect(
                            lambda checked=False, ix=idx, st=w_start, ln=w_len, rep=s:
                                self._replace_cell_typo(ix, st, ln, rep)
                        )
                else:
                    no_act = menu.addAction("No spelling suggestions")
                    no_act.setEnabled(False)
                menu.addSeparator()
                menu.addAction(
                    f'Add "{word}" to Dictionary',
                    lambda checked=False, w=word: self._add_word_to_dictionary(w),
                )
                menu.addAction(
                    f'Ignore "{word}"',
                    lambda checked=False, w=word: self._ignore_spell_word(w),
                )
                menu.addSeparator()

        self._build_menu_markdown_strip(menu, target_editor=None)
        menu.addSeparator()
        # Edit group
        menu.addAction("Cut", self._on_cut)
        menu.addAction("Copy", self._on_copy)
        menu.addAction("Paste", self._on_paste)
        menu.addSeparator()
        # Cell group
        menu.addAction("Clear cell content", self._clear_selection)
        menu.addSeparator()
        sc_act = menu.addAction("Auto Spell Check")
        sc_act.setCheckable(True)
        sc_act.setChecked(bool(self.config.get("spell_check", True)))
        sc_act.triggered.connect(self._toggle_spell_check)
        menu.addSeparator()
        # Row group
        menu.addAction("Add row at end", self._add_row)
        menu.addAction("Insert row above", self._insert_row)
        menu.addAction("Duplicate row", self._duplicate_row)
        menu.addAction("Delete row", self._delete_row)
        menu.addSeparator()
        # View group
        ribbon_label = ("Hide Ribbon"
                        if self.config.get("show_toolbar", True)
                        else "Show Ribbon")
        menu.addAction(
            ribbon_label,
            lambda: self._toggle_ribbon(
                not self.config.get("show_toolbar", True)),
        )
        sb_label = ("Hide Status Bar"
                    if self.config.get("show_statusbar", True)
                    else "Show Status Bar")
        menu.addAction(
            sb_label,
            lambda: self._toggle_statusbar(
                not self.config.get("show_statusbar", True)),
        )
        menu.exec(self.view.viewport().mapToGlobal(pos))

    def _col_header_context_menu(self, pos):
        proxy = self.view.model()
        if proxy is None: return
        hh = self.sender()
        if not isinstance(hh, QHeaderView):
            hh = self.view.horizontalHeader()
        col = hh.logicalIndexAt(pos)
        if col < 0: return
        sd = self.sheets.get(self.current_sheet)
        if sd is None: return

        menu = QMenu(self)
        
        # Insert / Duplicate / Delete
        menu.addAction("Insert Column Left", lambda: self._insert_col(col))
        menu.addAction("Insert Column Right", lambda: self._insert_col(col + 1))
        menu.addAction("Duplicate Column", lambda: self._duplicate_col(col))
        menu.addAction("Delete Column", lambda: self._delete_col(col))
        menu.addSeparator()
        
        # Width Adjustments
        menu.addAction("Auto-Fit Column Width", lambda: self._autofit_col(col))
        menu.addAction("Set Column Width...", lambda: self._set_col_width(col))
        menu.addSeparator()
        
        # Hide/Unhide
        menu.addAction(f"Hide column {get_column_letter(col + 1)}",
                       lambda: self._hide_columns([col]))
        sel = self.view.selectionModel().selectedColumns()
        cols = sorted({s.column() for s in sel})
        if len(cols) > 1:
            menu.addAction(f"Hide {len(cols)} selected columns",
                           lambda: self._hide_columns(cols))
        if sd.hidden_cols:
            menu.addSeparator()
            menu.addAction(f"Show all hidden columns ({len(sd.hidden_cols)})",
                           self._show_all_columns)
            for hc in sorted(sd.hidden_cols):
                menu.addAction(f"Unhide column {get_column_letter(hc + 1)}",
                               lambda checked=False, c=hc: self._unhide_columns([c]))
        menu.exec(hh.mapToGlobal(pos))

    def _row_header_context_menu(self, pos):
        proxy = self.view.model()
        if proxy is None: return
        row = self._row_header.logicalIndexAt(pos)
        if row < 0: return
        
        # We need to convert visual row (if sorted) to source row
        # Since row headers map 1:1 with the view, we use the proxy
        proxy_idx = proxy.index(row, 0)
        src_idx = proxy.mapToSource(proxy_idx)
        src_row = src_idx.row()

        m = proxy.sourceModel()
        is_hdr = m._is_header_row(src_row)

        menu = QMenu(self)
        if not is_hdr:
            menu.addAction("Insert Row Above", lambda: self._insert_row_at(src_row))
            menu.addAction("Insert Row Below", lambda: self._insert_row_at(src_row + 1))
            menu.addAction("Duplicate Row", lambda: self._duplicate_row_at(src_row))
            menu.addAction("Delete Row", lambda: self._delete_row_at(src_row))
            menu.addSeparator()
        
        # Add an option to delete empty rows below or something if desired, 
        # but for now, just standard Excel-like actions.
        menu.exec(self._row_header.mapToGlobal(pos))

    def _tab_context_menu(self, pos):
        idx = self.tabbar.tabAt(pos)
        menu = QMenu(self)
        if 0 <= idx < len(self.sheet_order):
            name = self.sheet_order[idx]
            # Identity group
            menu.addAction("Rename tab…",
                           lambda: self._rename_sheet(name))
            menu.addAction("Duplicate tab",
                           lambda: self._duplicate_sheet(name))
            menu.addSeparator()
            # Appearance group
            menu.addAction("Set tab colors…",
                           lambda: self._set_tab_color(name))
            menu.addAction("Clear tab colors",
                           lambda: self._clear_tab_color(name))
            menu.addSeparator()
            # Lifecycle group
            menu.addAction("Hide tab",
                           lambda: self._hide_sheet(name))
            menu.addAction("Delete tab",
                           lambda: self._delete_sheet(name))
            menu.addSeparator()
        # Creation group
        menu.addAction("New tab…", self._new_sheet)
        menu.addAction("Unhide tabs…", self._unhide_sheet_dialog)
        menu.exec(self.tabbar.mapToGlobal(pos))

    # ---------------------------------------------------------- hide/unhide columns
    def _hide_columns(self, cols):
        sd = self.sheets.get(self.current_sheet)
        if sd is None or not cols: return
        self.push_undo()
        for c in cols: sd.hidden_cols.add(int(c))
        self.mark_dirty()
        self._apply_column_visibility()
        self._toast.show_msg(f"Hid {len(cols)} column(s)")

    def _unhide_columns(self, cols):
        sd = self.sheets.get(self.current_sheet)
        if sd is None: return
        self.push_undo()
        for c in cols: sd.hidden_cols.discard(int(c))
        self.mark_dirty()
        self._apply_column_visibility()
        self._toast.show_msg(f"Unhid {len(cols)} column(s)")

    def _show_all_columns(self):
        sd = self.sheets.get(self.current_sheet)
        if sd is None or not sd.hidden_cols:
            self._toast.show_msg("No hidden columns", color="#555"); return
        n = len(sd.hidden_cols)
        self.push_undo()
        sd.hidden_cols.clear()
        self.mark_dirty()
        self._apply_column_visibility()
        self._toast.show_msg(f"Showed {n} column(s)")

    # ---------------------------------------------------------- sheet ops
    def _rebuild_tabbar(self):
        current = self.current_sheet
        self.tabbar.blockSignals(True)
        while self.tabbar.count() > 0:
            self.tabbar.removeTab(0)
        for name in self.sheet_order:
            self.tabbar.addTab(name)
        self.tabbar.blockSignals(False)
        if current in self.sheet_order:
            idx = self.sheet_order.index(current)
            self.tabbar.setCurrentIndex(idx); self._switch_sheet(idx)
        elif self.sheet_order:
            self.tabbar.setCurrentIndex(0); self._switch_sheet(0)
        else:
            self.view.setModel(None); self.frozen_view.setModel(None)
            self.current_sheet = None; self._update_status()
        self._apply_tab_colors()

    def _apply_tab_colors(self):
        """Push per-tab custom colors to the ColoredTabBar.
        Text color: user's custom color, else theme default — auto-contrast
        against a custom background happens inside paintEvent."""
        if not hasattr(self, "tabbar") or self.tabbar is None:
            return
        if hasattr(self.tabbar, "clear_all_custom"):
            self.tabbar.clear_all_custom()
        t = THEMES.get(self.config.get("theme", "midnight"), THEMES["midnight"])
        cur_idx = self.tabbar.currentIndex()
        for i in range(self.tabbar.count()):
            if i >= len(self.sheet_order):
                break
            name = self.sheet_order[i]
            sd = self.sheets.get(name)
            if not sd:
                continue
            # If user picked a custom text color, ALWAYS use it exactly.
            # Otherwise fall back to theme default.
            if sd.tab_color:
                tc = QColor(sd.tab_color)
            else:
                color_hex = t["text"] if i == cur_idx else t["text_dim"]
                tc = QColor(color_hex)
                
            if hasattr(self.tabbar, "set_tab_text_color"):
                self.tabbar.set_tab_text_color(i, tc)
                
            if hasattr(self.tabbar, "set_tab_bg"):
                self.tabbar.set_tab_bg(i, sd.tab_bg_color)
                self.tabbar.set_tab_accent(i, sd.tab_accent)

    def _hide_sheet(self, name):
        if name not in self.sheet_order: return
        if len(self.sheet_order) <= 1:
            self._toast.show_msg("Cannot hide the last visible tab",
                                 color="#a33"); return
        self.push_undo()
        self.sheets[name].hidden = True
        self.sheet_order.remove(name)
        self.mark_dirty()
        self._rebuild_tabbar()
        self._toast.show_msg("Tab hidden")

    def _unhide_sheet_dialog(self):
        hidden = [n for n, sd in self.sheets.items() if sd.hidden]
        if not hidden:
            self._toast.show_msg("No hidden tabs", color="#555"); return
        dlg = QDialog(self)
        dlg.setWindowTitle("Unhide Tabs")
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel("Select tabs to unhide:"))
        checks = []
        for n in hidden:
            cb = QCheckBox(n); cb.setChecked(True)
            lay.addWidget(cb); checks.append((n, cb))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept); bb.rejected.connect(dlg.reject)
        lay.addWidget(bb)
        if dlg.exec() != QDialog.Accepted: return
        wb_order = [ws.title for ws in self.workbook.worksheets]
        changed = False
        for n, cb in checks:
            if not cb.isChecked(): continue
            self.sheets[n].hidden = False
            if n not in self.sheet_order:
                try:
                    target = wb_order.index(n)
                    pos = sum(1 for j in range(target)
                              if wb_order[j] in self.sheet_order)
                except ValueError:
                    pos = len(self.sheet_order)
                self.sheet_order.insert(pos, n)
                changed = True
        if changed:
            self.push_undo()
            self.mark_dirty(); self._rebuild_tabbar()
            self._toast.show_msg("Tabs unhidden")

    def _rename_sheet(self, old_name):
        if old_name not in self.sheets: return
        new_name, ok = QInputDialog.getText(
            self, "Rename tab", "New name:", text=old_name)
        if not ok: return
        new_name = new_name.strip()
        if not new_name or new_name == old_name: return
        if new_name in self.sheets:
            QMessageBox.warning(self, "Name in use",
                                "That tab name already exists."); return
        self.push_undo()
        sd = self.sheets.pop(old_name)
        sd.name = new_name
        self.sheets[new_name] = sd
        idx = self.sheet_order.index(old_name)
        self.sheet_order[idx] = new_name
        if old_name in self.models:
            self.models[new_name] = self.models.pop(old_name)
            self.models[new_name].sheet = sd
        if old_name in self.proxies:
            self.proxies[new_name] = self.proxies.pop(old_name)
        # migrate tab color key
        old_k = self._tab_color_key(old_name)
        new_k = self._tab_color_key(new_name)
        if old_k and new_k:
            for _dict_name in ("tab_colors", "tab_bg_colors", "tab_accents"):
                d = self.config.get(_dict_name, {})
                if old_k in d:
                    d[new_k] = d.pop(old_k)
            save_config(self.config)
        if self.workbook and old_name in self.workbook.sheetnames:
            try: self.workbook[old_name].title = new_name
            except Exception: log_exc()
        self.current_sheet = new_name
        self.mark_dirty()
        self._rebuild_tabbar()
        self._toast.show_msg("Renamed")

    def _duplicate_sheet(self, name):
        if name not in self.sheets or not self.workbook: return
        new_name, ok = QInputDialog.getText(
            self, "Duplicate tab", "New tab name:", text=f"{name} Copy")
        if not ok: return
        new_name = new_name.strip()
        if not new_name or new_name in self.sheets: return
        self.push_undo()
        src = self.sheets[name]
        nd = SheetData(new_name)
        nd.rows = [list(r) for r in src.rows]
        nd.styles = [_copy_style_row(r) for r in src.styles]
        nd.hidden_cols = set(src.hidden_cols)
        nd.tab_color = src.tab_color
        nd.tab_bg_color = src.tab_bg_color
        nd.tab_accent = src.tab_accent
        nd.overrides = dict(src.overrides)
        self.sheets[new_name] = nd
        self.sheet_order.append(new_name)
        try:
            new_ws = self.workbook.copy_worksheet(self.workbook[name])
            new_ws.title = new_name
        except Exception:
            new_ws = self.workbook.create_sheet(new_name)
            for r_i, row in enumerate(nd.rows, start=1):
                for c_i, v in enumerate(row, start=1):
                    new_ws.cell(row=r_i, column=c_i).value = v
        # copy tab color entry
        if src.tab_color:
            self._store_tab_color(new_name, src.tab_color)
        if src.tab_bg_color:
            self._store_tab_bg_color(new_name, src.tab_bg_color)
        if src.tab_accent:
            self._store_tab_accent_color(new_name, src.tab_accent)
        self.mark_dirty()
        self._rebuild_tabbar()
        self._toast.show_msg("Duplicated")

    def _delete_sheet(self, name):
        if name not in self.sheet_order: return
        if len(self.sheet_order) <= 1:
            self._toast.show_msg("Cannot delete the only tab", color="#a33"); return
        r = QMessageBox.question(
            self, "Delete tab",
            f"Delete tab '{name}'?",
            QMessageBox.Yes | QMessageBox.No)
        if r != QMessageBox.Yes: return
        self.push_undo()
        self.sheet_order.remove(name)
        self.sheets.pop(name, None)
        self.models.pop(name, None)
        self.proxies.pop(name, None)
        self._store_tab_color(name, None)
        self._store_tab_bg_color(name, None)
        self._store_tab_accent_color(name, None)
        if self.workbook and name in self.workbook.sheetnames:
            try: del self.workbook[name]
            except Exception: log_exc()
        self.mark_dirty()
        if self.current_sheet == name:
            self.current_sheet = self.sheet_order[0] if self.sheet_order else None
        self._rebuild_tabbar()
        self._toast.show_msg("Tab deleted")

    def _new_sheet(self):
        if not self.workbook: return
        name, ok = QInputDialog.getText(self, "New tab", "Tab name:", text="Tab")
        if not ok: return
        name = name.strip()
        if not name or name in self.sheets: return
        self.push_undo()
        try:
            ws = self.workbook.create_sheet(name)
            self.sheets[name] = SheetData(name)
            self.sheet_order.append(name)
            self.mark_dirty()
            self._rebuild_tabbar()
            idx = self.sheet_order.index(name)
            self.tabbar.setCurrentIndex(idx)
            self._toast.show_msg("Tab created")
        except Exception as e:
            QMessageBox.critical(self, "Could not create tab", str(e))

    def _set_tab_color(self, name):
        if name not in self.sheets: return
        sd = self.sheets[name]
        dlg = QDialog(self)
        dlg.setWindowTitle(f"Tab colors — {name}")
        dlg.setMinimumWidth(440)
        form = QFormLayout(dlg)

        def make_row(label, initial):
            edit = QLineEdit(initial or "")
            edit.setPlaceholderText("(default)")
            pick_btn = QPushButton("Pick…")
            clear_btn = QPushButton("Clear")

            def pick():
                cur = QColor(edit.text().strip() or "#3b82f6")
                c = QColorDialog.getColor(cur, dlg, label)
                if c.isValid():
                    edit.setText(c.name())

            pick_btn.clicked.connect(pick)
            clear_btn.clicked.connect(lambda: edit.setText(""))
            row = QHBoxLayout()
            row.setContentsMargins(0, 0, 0, 0)
            row.addWidget(edit, 1)
            row.addWidget(pick_btn)
            row.addWidget(clear_btn)
            form.addRow(label + ":", row)
            return edit

        text_edit = make_row("Text color", sd.tab_color)
        bg_edit = make_row("Background tint",
                           self._get_tab_bg_color(name))
        accent_edit = make_row("Accent bar",
                               self._get_tab_accent_color(name))

        hint = QLabel(
            "<i>Background tint is a semi-transparent overlay so text "
            "stays readable.<br>Accent bar is the underline on the "
            "currently-selected tab.</i>")
        hint.setWordWrap(True)
        form.addRow(hint)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        form.addRow(bb)

        if dlg.exec() != QDialog.Accepted:
            return
        self.push_undo()
        sd.tab_color = text_edit.text().strip() or None
        sd.tab_bg_color = bg_edit.text().strip() or None
        sd.tab_accent = accent_edit.text().strip() or None
        self._store_tab_color(name, sd.tab_color)
        self._store_tab_bg_color(name, sd.tab_bg_color)
        self._store_tab_accent_color(name, sd.tab_accent)
        self.mark_dirty()
        self._rebuild_tabbar()
        self._toast.show_msg("Tab colors updated")

    def _clear_tab_color(self, name):
        if name not in self.sheets: return
        sd = self.sheets[name]
        if not (sd.tab_color or sd.tab_bg_color or sd.tab_accent):
            return
        self.push_undo()
        sd.tab_color = None
        sd.tab_bg_color = None
        sd.tab_accent = None
        self._store_tab_color(name, None)
        self._store_tab_bg_color(name, None)
        self._store_tab_accent_color(name, None)
        self.mark_dirty()
        self._rebuild_tabbar()
        self._toast.show_msg("Tab colors cleared")

    # ---------------------------------------------------------- row actions
    def _current_source_row(self):
        idx = self.view.currentIndex()
        if not idx.isValid() and self.frozen_view.isVisible():
            idx = self.frozen_view.currentIndex()
        if not idx.isValid(): return None
        proxy = self.view.model()
        return proxy.mapToSource(idx).row() if proxy else None

    def _selected_source_rows(self):
        proxy = self.view.model()
        if not proxy:
            return []
        rows = set()
        for view in (self.view, self.frozen_view):
            if not view.isVisible() and view is self.frozen_view:
                continue
            sm = view.selectionModel()
            if sm:
                for idx in sm.selectedIndexes():
                    if idx.isValid():
                        rows.add(proxy.mapToSource(idx).row())
        if not rows:
            cur = self._current_source_row()
            if cur is not None:
                rows.add(cur)
        return sorted(rows)

    def _add_row_at_end(self):
        proxy = self.view.model()
        if not proxy: return
        m = proxy.sourceModel()
        m.add_row()
        idx = proxy.index(proxy.rowCount() - 1, 0)
        self.view.setCurrentIndex(idx)
        self.view.edit(idx)
        self._update_status()

    def _add_col_at_end(self):
        proxy = self.view.model()
        if not proxy: return
        m = proxy.sourceModel()
        m.add_column()
        idx = proxy.index(0, proxy.columnCount() - 1)
        self.view.setCurrentIndex(idx)
        self.view.edit(idx)
        self._update_status()

    def _insert_col(self, col):
        proxy = self.view.model()
        if not proxy: return
        src_idx = proxy.mapToSource(proxy.index(0, col))
        proxy.sourceModel().insert_column(src_idx.column())
        self._apply_column_visibility()
        self._update_status()

    def _duplicate_col(self, col):
        proxy = self.view.model()
        if not proxy: return
        src_idx = proxy.mapToSource(proxy.index(0, col))
        proxy.sourceModel().duplicate_column(src_idx.column())
        self._apply_column_visibility()
        self._update_status()

    def _delete_col(self, col):
        proxy = self.view.model()
        if not proxy: return
        src_idx = proxy.mapToSource(proxy.index(0, col))
        proxy.sourceModel().delete_column(src_idx.column())
        self._apply_column_visibility()
        self._update_status()

    def _autofit_col(self, col):
        proxy = self.view.model()
        if not proxy: return
        fm = self.view.fontMetrics()
        max_w = self.config.get("max_col_width", 420)
        min_w = self.config.get("min_col_width", 70)
        nrows = min(proxy.rowCount(), 100)
        widest = min_w
        for r in range(nrows):
            txt = proxy.data(proxy.index(r, col), Qt.DisplayRole) or ""
            w = fm.horizontalAdvance(str(txt)) + 28
            if w > widest: widest = w
        hdr = fm.horizontalAdvance(get_column_letter(col + 1)) + 34
        widest = min(max(widest, hdr), max_w)
        self.view.setColumnWidth(col, widest)
        self._save_col_width(col, widest)

    def _set_col_width(self, col):
        cur_w = self.view.columnWidth(col)
        w, ok = QInputDialog.getInt(self, "Column Width", "Enter width in pixels:", cur_w, 20, 2000)
        if ok:
            self.view.setColumnWidth(col, w)
            self._save_col_width(col, w)

    def _focus_and_edit_new_row(self, src_row, preferred_col=None):
        proxy = self.view.model()
        if not proxy or src_row < 0:
            return
        m = proxy.sourceModel()
        if src_row >= m.rowCount():
            src_row = m.rowCount() - 1
        if src_row < 0:
            return
        col = preferred_col
        if col is None or col < 0 or col >= m.columnCount() or self.view.isColumnHidden(col):
            col = 0
            for c in range(m.columnCount()):
                if not self.view.isColumnHidden(c):
                    col = c
                    break
        src_idx = m.index(src_row, col)
        proxy_idx = proxy.mapFromSource(src_idx)
        if not proxy_idx.isValid() and proxy.rowCount() > 0:
            proxy_idx = proxy.index(proxy.rowCount() - 1, col)
        if proxy_idx.isValid():
            self.view.setFocus(Qt.OtherFocusReason)
            self.view.setCurrentIndex(proxy_idx)
            self.view.scrollTo(proxy_idx)
            QTimer.singleShot(0, lambda idx=proxy_idx: self.view.edit(idx))

    def _smart_add_or_insert_row(self):
        proxy = self.view.model()
        if not proxy:
            return
        m = proxy.sourceModel()
        rows = [r for r in self._selected_source_rows() if not m._is_header_row(r)]
        if not rows or rows[-1] >= m.rowCount() - 1:
            self._add_row()
        else:
            self._insert_row_below()

    def _insert_col_current_left(self):
        proxy = self.view.model()
        if not proxy:
            return
        cur = self.view.currentIndex()
        col = cur.column() if cur.isValid() else 0
        self._insert_col(col)

    def _insert_col_current_right(self):
        proxy = self.view.model()
        if not proxy:
            return
        cur = self.view.currentIndex()
        col = (cur.column() + 1) if cur.isValid() else proxy.columnCount()
        self._insert_col(col)

    def _delete_current_col(self):
        proxy = self.view.model()
        if not proxy:
            return
        if proxy.columnCount() <= 1:
            self._toast.show_msg("Cannot remove the only column", color="#a33")
            return
        cur = self.view.currentIndex()
        if not cur.isValid():
            self._toast.show_msg("No column selected", color="#a33")
            return
        self._delete_col(cur.column())

    def _toggle_wrap_from_ribbon(self, checked):
        self.config["wrap_text"] = bool(checked)
        save_config(self.config)
        self._apply_wrap()
        self._toast.show_msg(
            f"Wrap text {'on' if checked else 'off'}", color="#555")

    def _insert_row_at(self, row):
        proxy = self.view.model()
        if not proxy: return
        m = proxy.sourceModel()
        m.add_row(at=row)
        self._apply_wrap()
        self._update_status()
        self._focus_and_edit_new_row(row)

    def _duplicate_row_at(self, row):
        proxy = self.view.model()
        if not proxy: return
        proxy.sourceModel().duplicate_row(row)
        self._update_status()

    def _delete_row_at(self, row):
        proxy = self.view.model()
        if not proxy: return
        proxy.sourceModel().delete_row(row)
        self._update_status()

    def _add_row(self):
        proxy = self.view.model()
        if not proxy: return
        m = proxy.sourceModel()
        m.add_row()
        self._apply_wrap()
        self._update_status()
        self._focus_and_edit_new_row(m.rowCount() - 1)

    def _on_cell_enter_commit(self, proxy_index):
        proxy = self.view.model()
        if not proxy or not proxy_index.isValid():
            return
        r = proxy_index.row()
        c = proxy_index.column()
        if r + 1 < proxy.rowCount():
            nxt = proxy.index(r + 1, c)
            self.view.setCurrentIndex(nxt)
            self.view.scrollTo(nxt)
        elif self.config.get("enter_appends_row", True):
            m = proxy.sourceModel()
            m.add_row()
            self._apply_wrap()
            self._update_status()
            self._focus_and_edit_new_row(m.rowCount() - 1, preferred_col=c)

    def _insert_row(self):
        proxy = self.view.model()
        if not proxy:
            return
        rows = self._selected_source_rows()
        m = proxy.sourceModel()
        if not rows:
            m.add_row()
            target = m.rowCount() - 1
        else:
            at = rows[0]
            if m._is_header_row(at):
                at = 1
            for _ in range(len(rows)):
                m.add_row(at=at)
            target = at
        self._apply_wrap()
        self._update_status()
        self._focus_and_edit_new_row(target)

    def _insert_row_below(self):
        proxy = self.view.model()
        if not proxy:
            return
        rows = self._selected_source_rows()
        m = proxy.sourceModel()
        if not rows:
            m.add_row()
            target = m.rowCount() - 1
        else:
            at = rows[-1] + 1
            for _ in range(len(rows)):
                m.add_row(at=at)
            target = at
        self._apply_wrap()
        self._update_status()
        self._focus_and_edit_new_row(target)

    def _duplicate_row(self):
        proxy = self.view.model()
        if not proxy: return
        m = proxy.sourceModel()
        rows = [r for r in self._selected_source_rows() if not m._is_header_row(r)]
        if not rows:
            self._toast.show_msg("No data row selected", color="#a33"); return
        for r in reversed(rows):
            m.duplicate_row(r)
        self._apply_wrap()
        self._update_status()

    def _delete_row(self):
        proxy = self.view.model()
        if not proxy: return
        m = proxy.sourceModel()
        rows = [r for r in self._selected_source_rows() if not m._is_header_row(r)]
        if not rows:
            self._toast.show_msg("No data row selected", color="#a33"); return
        if self.config.get("confirm_delete", False):
            msg = (f"Delete row {rows[0] + 1}?" if len(rows) == 1
                   else f"Delete {len(rows)} selected rows?")
            reply = QMessageBox.question(
                self, "Delete row", msg,
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reply != QMessageBox.Yes:
                return
        for r in reversed(rows):
            m.delete_row(r)
        self._apply_wrap()
        label = "Row deleted" if len(rows) == 1 else f"{len(rows)} rows deleted"
        self._toast.show_msg(f"{label}  ·  Ctrl+Z to undo", color="#555")
        self._update_status()

    def _cycle_row_coloring(self):
        order = ["cycle", "alternate", "pastel", "oceanic", "earth", "mono", "off"]
        cur = self.config.get("row_coloring", "cycle")
        if cur not in order:
            cur = "cycle"
        nxt = order[(order.index(cur) + 1) % len(order)]
        self.config["row_coloring"] = nxt
        if hasattr(self.color_btn, "_text_lbl") and self.color_btn._text_lbl is not None:
            self.color_btn._text_lbl.setText(f"Colors: {nxt.title()}")
            fm = self.color_btn._text_lbl.fontMetrics()
            self.color_btn.setMinimumWidth(fm.horizontalAdvance(f"Colors: {nxt.title()}") + 52)
        else:
            self.color_btn.setText(f"Colors: {nxt.title()}")
        for m in self.models.values(): m.refresh_style()
        save_config(self.config)
        self._toast.show_msg(f"Row coloring: {nxt}", color="#555")

    def _toggle_ribbon(self, checked):
        self.config["show_toolbar"] = bool(checked)
        save_config(self.config)
        self._apply_headers_visibility()
        # Keep the View-menu action in sync if toggled from context menu
        if hasattr(self, "_act_show_ribbon"):
            self._act_show_ribbon.blockSignals(True)
            self._act_show_ribbon.setChecked(bool(checked))
            self._act_show_ribbon.blockSignals(False)
        self._toast.show_msg(
            f"Ribbon {'shown' if checked else 'hidden'}", color="#555")

    def _toggle_statusbar(self, checked):
        self.config["show_statusbar"] = bool(checked)
        save_config(self.config)
        self._apply_headers_visibility()
        if hasattr(self, "_act_show_statusbar"):
            self._act_show_statusbar.blockSignals(True)
            self._act_show_statusbar.setChecked(bool(checked))
            self._act_show_statusbar.blockSignals(False)
        self._toast.show_msg(
            f"Status bar {'shown' if checked else 'hidden'}", color="#555")

    def _global_context_menu(self, pos):
        menu = QMenu(self)
        
        r_label = "Hide Ribbon" if self._toolbar.isVisible() else "Show Ribbon"
        menu.addAction(r_label, lambda: self._toggle_ribbon(not self._toolbar.isVisible()))
        
        m_label = "Hide Menu Bar" if self.menuBar().isVisible() else "Show Menu Bar"
        menu.addAction(m_label, lambda: self._toggle_menubar(not self.menuBar().isVisible()))
        
        menu.addSeparator()
        menu.addAction("⚙ Settings…", self._open_settings)
        
        if isinstance(self.sender(), QMenuBar):
            global_pos = self.menuBar().mapToGlobal(pos)
        elif isinstance(self.sender(), QToolBar):
            global_pos = self._toolbar.mapToGlobal(pos)
        else:
            global_pos = self.sender().mapToGlobal(pos)
            
        menu.exec(global_pos)

    def _toggle_menubar(self, checked):
        self.menuBar().setVisible(bool(checked))
        if hasattr(self, "_act_show_menubar"):
            self._act_show_menubar.blockSignals(True)
            self._act_show_menubar.setChecked(bool(checked))
            self._act_show_menubar.blockSignals(False)
        self._toast.show_msg(f"Menu Bar {'shown' if checked else 'hidden'}", color="#555")

    # ---------------------------------------------------------- clipboard
    def _on_copy(self):
        sel = self.view.selectionModel().selectedIndexes()
        if not sel:
            cur = self.view.currentIndex()
            if not cur.isValid(): return
            sel = [cur]
        rows = sorted({i.row() for i in sel})
        cols = sorted({i.column() for i in sel})
        proxy = self.view.model()
        lines = []
        for r in rows:
            line = []
            for c in cols:
                idx = proxy.index(r, c)
                line.append(str(proxy.data(idx, Qt.DisplayRole) or ""))
            lines.append("\t".join(line))
        QApplication.clipboard().setText("\n".join(lines))
        self._toast.show_msg(f"Copied {len(rows)}×{len(cols)}")

    def _on_cut(self):
        proxy = self.view.model()
        if not proxy: return
        sel = self.view.selectionModel().selectedIndexes()
        if not sel:
            cur = self.view.currentIndex()
            if not cur.isValid(): return
            sel = [cur]
        self._on_copy()
        self.push_undo()
        m = proxy.sourceModel()
        changed_any = False
        for idx in sel:
            src = proxy.mapToSource(idx)
            r, c = src.row(), src.column()
            if m._is_header_row(r): continue
            if r < len(m.sheet.rows) and c < len(m.sheet.rows[r]):
                if m.sheet.rows[r][c] is not None:
                    m.sheet.rows[r][c] = None
                    changed_any = True
        if changed_any:
            self.mark_dirty()
            for idx in sel:
                src = proxy.mapToSource(idx)
                m.dataChanged.emit(src, src)
            self._toast.show_msg("Cut")

    def _on_paste(self):
        proxy = self.view.model()
        if not proxy: return
        text = QApplication.clipboard().text()
        if not text: return
        cur = self.view.currentIndex()
        if not cur.isValid(): return
        m = proxy.sourceModel()
        start_src = proxy.mapToSource(cur)
        start_r, start_c = start_src.row(), start_src.column()
        lines = text.splitlines()
        if not lines: return
        self.push_undo()
        self._restoring = True
        m.beginResetModel()
        for dr, line in enumerate(lines):
            cells = line.split("\t")
            for dc, val in enumerate(cells):
                r = start_r + dr; c = start_c + dc
                while len(m.sheet.rows) <= r:
                    m.sheet.rows.append([]); m.sheet.styles.append([])
                row = m.sheet.rows[r]
                while len(row) <= c: row.append(None)
                row[c] = m._parse(val, row[c], c)
        m.endResetModel()
        self._restoring = False
        if self.config.get("auto_remove_empty_rows", True):
            m.remove_empty_rows()
        self.mark_dirty()
        self._apply_wrap()
        self._toast.show_msg(f"Pasted {len(lines)} row(s)")

    def _cleanup_empty_rows(self):
        proxy = self.view.model()
        if not proxy:
            return
        m = proxy.sourceModel()
        removed = m.remove_empty_rows()
        if removed:
            self._apply_wrap()
            self._update_status()
            label = "1 empty row removed" if removed == 1 else f"{removed} empty rows removed"
            self._toast.show_msg(label, color="#555")

    def _clear_selection(self):
        proxy = self.view.model()
        if not proxy: return
        sel = self.view.selectionModel().selectedIndexes()
        if not sel and self.frozen_view.isVisible():
            sel = self.frozen_view.selectionModel().selectedIndexes()
        if not sel:
            cur = self.view.currentIndex()
            if cur.isValid(): sel = [cur]
        if not sel: return
        m = proxy.sourceModel()
        self.push_undo()
        self._restoring = True
        src_coords = []
        for idx in sel:
            src = proxy.mapToSource(idx)
            r, c = src.row(), src.column()
            if m._is_header_row(r): continue
            if r < len(m.sheet.rows) and c < len(m.sheet.rows[r]):
                m.sheet.rows[r][c] = None
                src_coords.append((r, c))
        self._restoring = False
        removed = 0
        if self.config.get("auto_remove_empty_rows", True):
            removed = m.remove_empty_rows()
        if not removed:
            for r, c in src_coords:
                sidx = m.index(r, c)
                m.dataChanged.emit(sidx, sidx)
        self.mark_dirty()
        self._apply_wrap()
        self._update_status()
        if removed:
            label = "Cleared · 1 empty row removed" if removed == 1 else f"Cleared · {removed} empty rows removed"
            self._toast.show_msg(label, color="#555")
        else:
            self._toast.show_msg("Cleared")

    def _go_first_cell(self):
        proxy = self.view.model()
        if proxy and proxy.rowCount() > 0:
            self.view.setCurrentIndex(proxy.index(0, 0))
            self.view.scrollToTop()

    def _go_last_cell(self):
        proxy = self.view.model()
        if proxy and proxy.rowCount() > 0 and proxy.columnCount() > 0:
            self.view.setCurrentIndex(
                proxy.index(proxy.rowCount() - 1, proxy.columnCount() - 1))
            self.view.scrollToBottom()

    # ---------------------------------------------------------- zoom
    def _apply_zoom(self):
        for m in self.models.values(): m.refresh_style()
        self._apply_row_height()
        self._apply_wrap()
        self.view.viewport().update(); self.frozen_view.viewport().update()
        self.frozen_view.viewport().update()
        if hasattr(self, "zoom_slider"):
            self.zoom_slider.blockSignals(True)
            self.zoom_slider.setValue(int(round(self._zoom * 100)))
            self.zoom_slider.blockSignals(False)
        if hasattr(self, "zoom_label"):
            self.zoom_label.setText(f"{int(round(self._zoom * 100))}%")

    def _persist_zoom(self):
        if not self.config.get("save_zoom", True):
            return
        self.config["zoom"] = self._zoom
        save_config(self.config)
    def _on_zoom_slider(self, v):
        self._zoom = v / 100.0
        # Update the % label immediately (cheap) so the slider feels live
        if hasattr(self, "zoom_label"):
            self.zoom_label.setText(f"{int(round(self._zoom * 100))}%")
        # Debounce the expensive repaint + the disk write. Previously
        # every single pixel of the drag fired a full model refresh
        # AND a JSON disk write (~200 each per drag) which contributed
        # to Windows shutdown failures.
        self._zoom_apply_timer.start(30)   # repaint after 30 ms idle
        self._zoom_save_timer.start(400)   # persist after 400 ms idle
    def zoom_in(self):
        self._zoom = min(self._zoom * 1.15, 2.5)
        self._apply_zoom(); self._persist_zoom()
        self._toast.show_msg(f"Zoom {int(round(self._zoom*100))}%", color="#555")
    def zoom_out(self):
        self._zoom = max(self._zoom / 1.15, 0.5)
        self._apply_zoom(); self._persist_zoom()
        self._toast.show_msg(f"Zoom {int(round(self._zoom*100))}%", color="#555")
    def zoom_reset(self):
        self._zoom = 1.0
        self._apply_zoom(); self._persist_zoom()
        self._toast.show_msg("Zoom 100%", color="#555")
        
    # ---------------------------------------------------------- window events
    def resizeEvent(self, ev):
        super().resizeEvent(ev)
        self._sync_corner_button_geometry()

    def paintEvent(self, ev):
        super().paintEvent(ev)

    # ---------------------------------------------------------- search toggle
    def _toggle_search(self):
        if not hasattr(self, "_search_wrap"): return
        if self._search_wrap.isVisible():
            self.search.setFocus()
            self.search.selectAll()
        else:
            self._search_wrap.setVisible(True)
            self.search.setFocus()
            self.search.selectAll()

    def _hide_search(self):
        if not hasattr(self, "_search_wrap"): return
        if self.search.text():
            self.search.clear()   # triggers _on_search → clears filter
        self._search_wrap.setVisible(False)    


    
    # ---------------------------------------------------------- undo / redo
    def _snapshot(self):
        cur = self.current_sheet
        snap = {
            "current": cur,
            "sheet_order": list(self.sheet_order),
            "sheet_hidden": {n: sd.hidden for n, sd in self.sheets.items()},
            "sheet_tab_colors": {n: sd.tab_color for n, sd in self.sheets.items()},
            "sheet_tab_bg_colors": {n: sd.tab_bg_color for n, sd in self.sheets.items()},
            "sheet_tab_accents": {n: sd.tab_accent for n, sd in self.sheets.items()},
            "sheet_overrides": {n: dict(sd.overrides) for n, sd in self.sheets.items()},
            "current_sheet_data": None,
        }
        if cur and cur in self.sheets:
            sd = self.sheets[cur]
            snap["current_sheet_data"] = {
                "rows": [list(r) for r in sd.rows],
                "styles": [_copy_style_row(r) for r in sd.styles],
                "hidden_cols": set(sd.hidden_cols),
            }
        return snap

    def push_undo(self):
        if self._restoring: return
        if not self.view.model(): return
        self.undo_stack.append(self._snapshot())
        if len(self.undo_stack) > self.max_undo:
            self.undo_stack.pop(0)
        self.redo_stack.clear()

    def _restore(self, snap):
        self._restoring = True
        try:
            self.sheet_order = list(snap["sheet_order"])
            for n, sd in self.sheets.items():
                if n in snap["sheet_hidden"]:
                    sd.hidden = snap["sheet_hidden"][n]
                if n in snap["sheet_tab_colors"]:
                    sd.tab_color = snap["sheet_tab_colors"][n]
                if n in snap.get("sheet_tab_bg_colors", {}):
                    sd.tab_bg_color = snap["sheet_tab_bg_colors"][n]
                if n in snap.get("sheet_tab_accents", {}):
                    sd.tab_accent = snap["sheet_tab_accents"][n]
                if n in snap["sheet_overrides"]:
                    sd.overrides = dict(snap["sheet_overrides"][n])
            cur = snap.get("current")
            data = snap.get("current_sheet_data")
            if cur and data and cur in self.sheets:
                sd = self.sheets[cur]
                m = self.models.get(cur)
                if m:
                    m.beginResetModel()
                    sd.rows = [list(r) for r in data["rows"]]
                    sd.styles = [_copy_style_row(r) for r in data["styles"]]
                    sd.hidden_cols = set(data["hidden_cols"])
                    m.endResetModel()
                else:
                    sd.rows = [list(r) for r in data["rows"]]
                    sd.styles = [_copy_style_row(r) for r in data["styles"]]
                    sd.hidden_cols = set(data["hidden_cols"])
        finally:
            self._restoring = False

    def undo(self):
        if not self.undo_stack:
            self._toast.show_msg("Nothing to undo", color="#555"); return
        snap = self.undo_stack.pop()
        self.redo_stack.append(self._snapshot())
        self._restore(snap)
        self.mark_dirty()
        self._rebuild_tabbar()
        self._apply_row_height(); self._apply_wrap(); self._apply_column_visibility()
        self._toast.show_msg("Undone", color="#555")

    def redo(self):
        if not self.redo_stack:
            self._toast.show_msg("Nothing to redo", color="#555"); return
        snap = self.redo_stack.pop()
        self.undo_stack.append(self._snapshot())
        self._restore(snap)
        self.mark_dirty()
        self._rebuild_tabbar()
        self._apply_row_height(); self._apply_wrap(); self._apply_column_visibility()
        self._toast.show_msg("Redone", color="#555")

    # ---------------------------------------------------------- settings
    def _open_settings(self):
        dlg = SettingsDialog(self, self.config)
        if dlg.exec() == QDialog.Accepted:
            if getattr(dlg, "_reset_requested", False):
                self._reset_all_settings()
                return
            vals = dlg.values()
            apply_all = vals.get("apply_to_all_sheets", True)
            self.config.update(vals)
            if not apply_all and self.current_sheet:
                sd = self.sheets.get(self.current_sheet)
                if sd:
                    sd.overrides["font_size"] = vals["font_size"]
                    sd.overrides["row_height"] = vals["row_height"]
                    sd.overrides["font_family"] = vals["font_family"]
            save_config(self.config)
            # Sync the View-menu checkable actions with the new config
            if hasattr(self, "_act_show_ribbon"):
                self._act_show_ribbon.blockSignals(True)
                self._act_show_ribbon.setChecked(
                    self.config.get("show_toolbar", True))
                self._act_show_ribbon.blockSignals(False)
            if hasattr(self, "_act_show_statusbar"):
                self._act_show_statusbar.blockSignals(True)
                self._act_show_statusbar.setChecked(
                    self.config.get("show_statusbar", True))
                self._act_show_statusbar.blockSignals(False)
            if hasattr(self, "wrap_btn"):
                self.wrap_btn.blockSignals(True)
                self.wrap_btn.setChecked(bool(self.config.get("wrap_text", False)))
                self.wrap_btn.blockSignals(False)
            if hasattr(self, "_spell_engine") and self._spell_engine is not None:
                self._spell_engine.set_language(self.config.get("spell_language", "en"))
                self._spell_engine.sync_custom_words(self.config.get("custom_dictionary", []))
            self._apply_shortcuts()
            self._apply_theme()
            self._apply_row_height()
            self._apply_wrap()
            self._apply_column_visibility()
            self._apply_headers_visibility()
            self._apply_col_widths()
            for m in self.models.values(): m.refresh_style()
            if hasattr(self, "view"):
                self.view.viewport().update()
                self.frozen_view.viewport().update()
            self._toast.show_msg("Settings applied")
            new_path = self.config.get("file_path")
            if new_path and new_path != self.file_path and Path(new_path).exists():
                r = QMessageBox.question(
                    self, "Open new default file?",
                    f"Open the new default file now?\n{new_path}",
                    QMessageBox.Yes | QMessageBox.No)
                if r == QMessageBox.Yes: self._open_file(new_path)

    def _reset_all_settings(self):
        """Wipe the config file, reload pure defaults, and re-apply."""
        try:
            if CONFIG_FILE.exists():
                CONFIG_FILE.unlink()
        except Exception:
            log_exc()
        self.config.clear()
        self.config.update(copy.deepcopy(CONFIG))
        save_config(self.config)
        # Re-apply everything the config affects
        if hasattr(self, "wrap_btn"):
            self.wrap_btn.blockSignals(True)
            self.wrap_btn.setChecked(bool(self.config.get("wrap_text", False)))
            self.wrap_btn.blockSignals(False)
        if hasattr(self, "_spell_engine") and self._spell_engine is not None:
            self._spell_engine.set_language(self.config.get("spell_language", "en"))
            self._spell_engine.sync_custom_words(self.config.get("custom_dictionary", []))
        self._apply_shortcuts()
        self._apply_theme()
        self._apply_row_height()
        self._apply_wrap()
        self._apply_column_visibility()
        self._apply_headers_visibility()
        self._apply_col_widths()
        for m in self.models.values():
            m.refresh_style()
        self._update_tab_text_colors()
        self._update_sort_indicator()
        if hasattr(self, "view"):
            self.view.viewport().update()
            self.frozen_view.viewport().update()
        self._toast.show_msg("All settings reset to defaults")

    def _reset_all_settings_and_apply(self):
        """Compatibility alias for direct call from the dialog."""
        self._reset_all_settings()


    # ---------------------------------------------------------- status / title
    def mark_dirty(self):
        if not self.dirty:
            self.dirty = True
            self._update_title(); self._update_status()

    def _update_title(self):
        name = Path(self.file_path).name if self.file_path else ""
        mark = " •" if self.dirty else ""
        self.setWindowTitle(f"FlickerView — {name}{mark}"
                            if name else "FlickerView")

    def _update_status(self):
        proxy = self.view.model()
        if not proxy:
            self.status_label.setText("No file loaded")
            if hasattr(self, "save_label"): self.save_label.setText("")
            return
        cur = self.view.currentIndex()
        r = cur.row() + 1 if cur.isValid() else 0
        total = proxy.rowCount()
        sn = self.tabbar.currentIndex() + 1
        st = self.tabbar.count()
        self.status_label.setText(f"Row {r} of {total}  ·  Tab {sn}/{st}")
        if self.dirty:
            self.save_label.setText("● Unsaved changes")
        elif self.file_path:
            self.save_label.setText(f"✓ Saved {self._last_save}")


# ============================================================
def _qt_msg_handler(mode, context, message):
    try:
        lvl = {
            QtMsgType.QtDebugMsg: "QT_DEBUG",
            QtMsgType.QtInfoMsg: "QT_INFO",
            QtMsgType.QtWarningMsg: "QT_WARN",
            QtMsgType.QtCriticalMsg: "QT_CRIT",
            QtMsgType.QtFatalMsg: "QT_FATAL",
        }.get(mode, "QT_MSG")
        loc = f"{context.file}:{context.line}" if getattr(context, "file", None) else ""
        log_msg(f"{lvl} {loc}: {message}")
    except Exception:
        pass


def main():
    try:
        qInstallMessageHandler(_qt_msg_handler)
        app = QApplication(sys.argv)
        app.setApplicationName("FlickerView")
        try:
            app.setWindowIcon(QIcon("FlickerView.ico"))
        except Exception:
            pass
        cfg = load_config()
        w = ExcelViewer(cfg)
        w.show()
        return app.exec()
    except Exception:
        log_exc()
        try:
            from PySide6.QtWidgets import QApplication as QA, QMessageBox as QMB
            if not QA.instance(): QA(sys.argv)
            QMB.critical(None, "Startup error",
                f"The app failed to start.\n\nSee log:\n{LOG}")
        except Exception: pass
        raise


if __name__ == "__main__":
    sys.exit(main())