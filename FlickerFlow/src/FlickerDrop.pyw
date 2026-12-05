# ============================================================
#  FlickerDrop
#  A fast-capture thought log built with CustomTkinter that
#  appends entries to Excel (.xlsx) workbooks using openpyxl.
#
#  Features: Multi-sheet tabs, recent entries preview with
#  click-to-copy, undo, single-instance lock, and themes.
#
#  Requirements: customtkinter, openpyxl
# ============================================================



import sys
import os
import re
import html
import html.parser
import json
import queue
import socket
import threading
import time
import traceback
import atexit
import shutil
import subprocess
from datetime import datetime
from pathlib import Path


CONFIG = {
    # ---------- EXCEL ENGINE ----------
    "engine": {
        "display_alerts":    False,
        "screen_updating":   False,
        "open_timeout_s":    30,
    },

    # ---------- FILE ----------
    "file": {
        # Overridden at startup: uses FlickerView's saved path when
        # present, otherwise falls back to Sample_Thoughts.xlsx next
        # to this script (see DYNAMIC FILE PATH RESOLUTION below).
        "path":               "Sample_Thoughts.xlsx",
        "template_sheet":     "Template",
        "default_sheet":      None,
        "index_column":       "A",
        "entry_column":       "B",
        "timestamp_column":   "C",
    },

    # ---------- KEY BINDINGS ----------
    "keys": {
        "submit":  ["<Return>", "<KP_Enter>"],
        "newline": ["<Control-Return>", "<Shift-Return>"],
    },

    # ---------- SAFE EDIT ----------
    "safe_edit": {
        "dry_run":              False,
        "verify_after_save":    True,
        "refuse_if_locked":     True,
        "check_file_lock":      True,
        "stale_lock_minutes":   5,
        "work_on_copy":         False,
        "copy_verify":          True,
        "copy_suffix":          "_working",
        "log_operations":       False,
        "log_file":             None,
    },

    # ---------- BACKUP ----------
    "backup": {
        "enabled":      False,
        "suffix":       "_backup",
        "keep_last_n":  20,
        "backup_dir":   None,
    },

    # ---------- INSERT BEHAVIOR ----------
    "insert": {
        "trim_whitespace":   True,
        "skip_empty":        True,
        "add_timestamp":     True,
        "timestamp_format":  "%Y-%m-%d %H:%M:%S",
        "mark_cells":        False,
        "mark_color":        "FFF9C4",
    },

    # ---------- TRANSFORM ----------
    "transform": {
        "case":         "none",     # none / lower / upper / title / capitalize
        "prefix":       "",
        "suffix":       "",
        "trim_chars":   None,
        "max_length":   0,
    },

    # ---------- SHEET TABS ----------
    "tabs": {
        "enabled":            True,
        "show_add_button":    True,
        "add_button_text":    "＋",
        "add_button_width":   34,
        "add_button_tooltip": "Create a new sheet from Template",
        "hide_template":      True,
        "tab_height":         25,
        "tab_width":          0,     # 0 = auto
        "tab_font_size":      14,
        "tab_corner_radius":  6,
        "selected_color":         ("#144870", "#0d3a6b"),   # light/dark tuple
        "selected_hover_color":   ("#144870", "#0d3a6b"),
        "unselected_color":       ("#3B8ED0", "#1F6AA5"),
        "unselected_hover_color": ("#5aa9e6", "#3B8ED0"),
        "new_sheet_dialog_title": "New Sheet",
        "new_sheet_dialog_text":  "Enter a name for the new sheet:",
    },

    # ---------- RECENT ENTRIES (shown below textbox) ----------
    "recent_entries": {
        "enabled":              True,
        "count":                20,       # read last N from the sheet
        "show_timestamp":       False,
        "show_index":           False,
        "separator":            "  ·  ",
        "max_chars_per_entry":  220,
        "font_size":            14,
        "label_text":           "Recent",
        "text_color":           "gray75",
        "label_color":          "gray50",
        "loading_text":         "Loading recent entries…",
        "empty_text":           "(no entries yet)",
        "refresh_button":       True,
        "wrap_width":           720,   # fallback only — labels auto-wrap to window width

        # --- Fixed-height scrollable container ---
        "height":               120,               # px — fixed section height
        "entry_gap":            4,                 # px gap between cards
        "card_bg":              ("gray92", "gray15"),  # light / dark tuple
        "card_radius":          6,
        "card_pad_x":           10,
        "card_pad_y":           6,
        "scrollbar_color":      ("gray72", "gray35"),
        "scrollbar_hover":      ("gray60", "gray45"),

        # --- hover / click-to-copy ---
        "card_hover_bg":        ("#dbe7ff", "#1f2b3d"),  # clearly visible tint
        "card_copied_bg":       ("#c8e6c9", "#1e4620"),  # brief green flash
        "card_click_copies":    True,                    # click → clipboard
        "card_cursor":          "hand2",                 # pointer cursor
    },

    # ---------- OPEN EXCEL BUTTON ----------
    "open_excel": {
        "enabled":                True,
        "button_text":            "📂  Open Excel",
        "activate_current_sheet": True,  # best-effort after open
    },

    # ---------- VIEW ENTRIES WINDOW ----------
    "view_entries": {
        "enabled":          True,
        "button_text":      "📋  Open FlickerView",
        "window_title":     "FlickerView",
        "window_size":      "820x600",
        "read_fresh":       True,
        "search_enabled":   True,
        "search_placeholder": "Search entries or timestamps…",
        "refresh_button":   True,
        "close_button":     True,
        "show_index":       True,
        "show_timestamp":   True,
        "font_size":        18,
        "empty_message":    "No entries yet.",
        "index_prefix":     "#",
        # --- where to open ---
        #   "internal" = built-in EntriesViewer popup (customtkinter)
        #   "external" = launch Entry_Viewer.pyw (PySide6 app)
        "target":           "external",
        "external_path":    None,   # None = sibling Entry_Viewer.pyw
        "external_wait":    False,  # block until external app closes?
    },

    # ---------- UNDO ----------
    "undo": {
        "enabled":        True,
        "show_button":    True,
        "button_text":    "↩  Undo",
        "stack_size":     50,
        "shortcut":       "<Control-z>",
    },

    # ---------- UI ----------
    "ui": {
        "appearance":            "dark",
        "color_theme":           "blue",
        "window_title":          "FlickerDrop",
        "window_size":           "780x790",
        "always_on_top":         False,

        "header_text":           "✨  FlickerDrop",
        "header_font_size":      24,
        "subtitle_text":         "Enter submits  •  Ctrl+Enter for a new line inside the entry",
        "subtitle_font_size":    12,

        "button_text":           "＋  Save Thought",
        "button_height":         42,
        "button_font_size":      16,

        "textbox_height":        320,
        "textbox_font_size":     28,
        "font_family":           None,

        "accent_color":          None,
        "show_status_bar":       True,
        "status_font_size":      14,
        "show_hint_bar":         True,
        "hint_font_size":        12,
        "hint_color":            "gray50",

        "autofocus_textbox":     True,
        "autofocus_delay_ms":    80,
        "select_all_on_focus":   False,

        "theme_toggle_shortcut": "<F2>",
    },

    # ---------- WINDOW MEMORY ----------
    "window": {
        "remember_position":    False,
        "position_file":        None,
        "center_on_screen":     True,
    },

    # ---------- NOTIFICATIONS ----------
    "notifications": {
        "use_popups":           False,
        "success_color":        "#6EE787",
        "error_color":          "#FF6B6B",
        "warning_color":        "orange",
        "info_color":           "gray60",
        "auto_clear_status_ms": 2500,   # ms before reverting to "Ready" (0 = off)
        "status_wraplength":    700,
        "popup_on_success":     False,
        "popup_on_error":       False,
    },

    # ---------- SOUND ----------
    "sound": {
        "enabled":          False,
        "success_sound":    "default",
        "error_sound":      "default",
        "warning_sound":    "default",
    },

    # ---------- HISTORY ----------
    "history": {
        "enabled":          False,
        "size":             10,
        "recall_shortcut":  "<Control-Up>",
    },

    # ---------- BEHAVIOR ----------
    "behavior": {
        "clear_after_add":           True,
        "refocus_after_add":         True,
        "cursor_to_start_after_add": True,
        "escape_closes":             True,
        "auto_close_enabled":        False,
        "auto_close_delay_ms":       1500,
        "auto_close_on_error":       False,
        "confirm_large_inserts":     False,
        "large_insert_threshold":    100,
    },

    # ---------- SINGLE INSTANCE ----------
    "instance": {
        "single_instance": True,
        "port":            51789,
        "focus_poll_ms":   300,
    },
}

# ============================================================
#  DYNAMIC FILE PATH RESOLUTION
# ============================================================

# Determine if running as .exe or .py
if getattr(sys, 'frozen', False):
    _BASE_DIR = Path(sys.executable).resolve().parent
else:
    _BASE_DIR = Path(__file__).resolve().parent

# 1. Check if FlickerView has saved a custom file path
_viewer_config = _BASE_DIR / ".entry_viewer_config.json"
_custom_path = None
if _viewer_config.exists():
    try:
        cfg_data = json.loads(_viewer_config.read_text(encoding="utf-8"))
        _custom_path = cfg_data.get("file_path")
    except Exception:
        pass

# 2. Set the path: User's choice -> Sample file fallback
if _custom_path and Path(_custom_path).exists():
    CONFIG["file"]["path"] = _custom_path
else:
    CONFIG["file"]["path"] = str(_BASE_DIR / "Sample_Thoughts.xlsx")

_DROP_CONFIG_FILE = _BASE_DIR / ".flickerdrop_config.json"


def _deep_merge_dict(dst, src):
    for k, v in src.items():
        if isinstance(v, dict) and isinstance(dst.get(k), dict):
            _deep_merge_dict(dst[k], v)
        else:
            dst[k] = v


def _load_drop_settings():
    if _DROP_CONFIG_FILE.exists():
        try:
            saved = json.loads(_DROP_CONFIG_FILE.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                _deep_merge_dict(CONFIG, saved)
        except Exception:
            pass


def _save_drop_settings():
    try:
        _DROP_CONFIG_FILE.write_text(
            json.dumps(CONFIG, indent=2, default=str),
            encoding="utf-8",
        )
    except Exception:
        pass


import copy as _copy
_DEFAULT_CONFIG_SNAPSHOT = _copy.deepcopy(CONFIG)
_load_drop_settings()

# ============================================================
#  IMPORTS & DEPENDENCY CHECK
# ============================================================

try:
    from PySide6.QtCore import (
        Qt, QTimer, QEvent, QRect, QRectF, QPointF, QByteArray, QSize,
        QVariantAnimation, QEasingCurve, Signal,
    )
    from PySide6.QtGui import (
        QFont, QColor, QBrush, QShortcut, QKeySequence, QAction, QPen,
        QPainter, QPainterPath, QIcon, QPalette, QFontMetricsF, QPixmap,
        QTextDocument, QTextCursor, QTextCharFormat, QTextBlockFormat,
        QTextOption, QFontDatabase,
    )
    from PySide6.QtSvg import QSvgRenderer
    from PySide6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
        QLineEdit, QPushButton, QLabel, QMessageBox, QColorDialog,
        QInputDialog, QScrollArea, QFrame, QTextEdit, QToolButton,
        QWidgetAction, QMenu, QSizePolicy, QDialog, QTabWidget,
        QFormLayout, QSpinBox, QCheckBox, QComboBox, QFileDialog,
    )
except ImportError:
    msg = ("PySide6 is not installed.\n\n"
           "Install with:  pip install PySide6")
    sys.stderr.write(f"\n[FATAL] {msg}\n")
    raise SystemExit(1)

try:
    import openpyxl
    from openpyxl.styles import PatternFill
    from openpyxl.utils import get_column_letter, column_index_from_string
except ImportError:
    msg = ("openpyxl is not installed.\n\n"
           "Install with:  pip install openpyxl")
    sys.stderr.write(f"\n[FATAL] {msg}\n")
    raise SystemExit(1)


# ============================================================
#  THEMES, SVG ICONS & MARKDOWN ENGINE
# ============================================================
DROP_THEME_NAMES = [
    "midnight", "darker", "amoled", "slate", "nord",
    "gruvbox", "ocean", "forest", "sunset", "rose", "light",
]

DROP_THEMES = {
    "midnight": {
        "bg": "#0f1115", "bg_alt": "#161a21", "panel": "#1a1f27",
        "card": "#181d25", "card_hover": "#1f2b3d", "card_copied": "#1e4620",
        "border": "#2a3038", "text": "#e6e8eb", "text_dim": "#8a9199",
        "header_bg": "#1f242d", "select_bg": "#26406b", "accent": "#3b82f6",
        "tab_sel": "#0d3a6b", "tab_unsel": "#1F6AA5", "tab_unsel_hover": "#3B8ED0",
    },
    "darker": {
        "bg": "#08090c", "bg_alt": "#0e1014", "panel": "#12151a",
        "card": "#101318", "card_hover": "#192334", "card_copied": "#183b1b",
        "border": "#1e232a", "text": "#dfe2e6", "text_dim": "#6d747c",
        "header_bg": "#141820", "select_bg": "#1f3557", "accent": "#3b82f6",
        "tab_sel": "#162947", "tab_unsel": "#1d3557", "tab_unsel_hover": "#2b4c7e",
    },
    "amoled": {
        "bg": "#000000", "bg_alt": "#0a0a0a", "panel": "#111111",
        "card": "#0d0d0d", "card_hover": "#16243b", "card_copied": "#143618",
        "border": "#1f1f1f", "text": "#e8e8e8", "text_dim": "#808080",
        "header_bg": "#141414", "select_bg": "#1a2f52", "accent": "#3b82f6",
        "tab_sel": "#132644", "tab_unsel": "#1b3661", "tab_unsel_hover": "#284d8a",
    },
    "slate": {
        "bg": "#151821", "bg_alt": "#1b1f2a", "panel": "#202634",
        "card": "#1d222f", "card_hover": "#263654", "card_copied": "#1e4620",
        "border": "#2b3240", "text": "#e8ebef", "text_dim": "#8f97a3",
        "header_bg": "#242b3a", "select_bg": "#2e4a7a", "accent": "#3b82f6",
        "tab_sel": "#223961", "tab_unsel": "#2e4a7a", "tab_unsel_hover": "#3d619e",
    },
    "nord": {
        "bg": "#2e3440", "bg_alt": "#3b4252", "panel": "#434c5e",
        "card": "#3b4252", "card_hover": "#4c566a", "card_copied": "#2e4b3c",
        "border": "#4c566a", "text": "#eceff4", "text_dim": "#8893a3",
        "header_bg": "#434c5e", "select_bg": "#5e81ac", "accent": "#88c0d0",
        "tab_sel": "#4c6a92", "tab_unsel": "#5e81ac", "tab_unsel_hover": "#7296c2",
    },
    "gruvbox": {
        "bg": "#282828", "bg_alt": "#32302f", "panel": "#3c3836",
        "card": "#32302f", "card_hover": "#45403d", "card_copied": "#34462a",
        "border": "#504945", "text": "#ebdbb2", "text_dim": "#a89984",
        "header_bg": "#3c3836", "select_bg": "#458588", "accent": "#83a598",
        "tab_sel": "#356669", "tab_unsel": "#458588", "tab_unsel_hover": "#589ea1",
    },
    "ocean": {
        "bg": "#0a1929", "bg_alt": "#0f2233", "panel": "#12263a",
        "card": "#0f2233", "card_hover": "#173754", "card_copied": "#16422c",
        "border": "#1c3b57", "text": "#d9e6f2", "text_dim": "#7a91a8",
        "header_bg": "#142c46", "select_bg": "#1f5278", "accent": "#38bdf8",
        "tab_sel": "#173e5c", "tab_unsel": "#1f5278", "tab_unsel_hover": "#2b6c9c",
    },
    "forest": {
        "bg": "#0f1a14", "bg_alt": "#14221a", "panel": "#18291f",
        "card": "#14221a", "card_hover": "#1e3628", "card_copied": "#1d4a2b",
        "border": "#22392b", "text": "#dcead9", "text_dim": "#7d9880",
        "header_bg": "#1a2f22", "select_bg": "#2e5a3c", "accent": "#4ade80",
        "tab_sel": "#22452d", "tab_unsel": "#2e5a3c", "tab_unsel_hover": "#3c754e",
    },
    "sunset": {
        "bg": "#1a100c", "bg_alt": "#241710", "panel": "#2d1e15",
        "card": "#241710", "card_hover": "#382419", "card_copied": "#2a421e",
        "border": "#3d2b1e", "text": "#f2e4d5", "text_dim": "#a08a75",
        "header_bg": "#2f1f15", "select_bg": "#7a4a1f", "accent": "#f59e0b",
        "tab_sel": "#5e3816", "tab_unsel": "#7a4a1f", "tab_unsel_hover": "#9c602a",
    },
    "rose": {
        "bg": "#170e14", "bg_alt": "#1e141c", "panel": "#251a23",
        "card": "#1e141c", "card_hover": "#30202d", "card_copied": "#24422a",
        "border": "#342432", "text": "#ecdee8", "text_dim": "#9d8894",
        "header_bg": "#261b24", "select_bg": "#5c2e4d", "accent": "#f472b6",
        "tab_sel": "#47223b", "tab_unsel": "#5c2e4d", "tab_unsel_hover": "#7a3e66",
    },
    "light": {
        "bg": "#ffffff", "bg_alt": "#f5f6f8", "panel": "#eef0f3",
        "card": "#f5f6f8", "card_hover": "#dbe7ff", "card_copied": "#c8e6c9",
        "border": "#d1d5db", "text": "#1f2328", "text_dim": "#57606a",
        "header_bg": "#e8ebf0", "select_bg": "#c7dbff", "accent": "#2563eb",
        "tab_sel": "#144870", "tab_unsel": "#3B8ED0", "tab_unsel_hover": "#5aa9e6",
    },
}
DROP_THEMES["dark"] = DROP_THEMES["midnight"]

LUCIDE_ICONS = {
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
    "save": (
        '<path d="M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/>'
        '<path d="M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7"/><path d="M7 3v4a1 1 0 0 0 1 1h7"/>'
    ),
    "open": (
        '<path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>'
    ),
    "table_view": (
        '<rect width="18" height="18" x="3" y="3" rx="2"/><path d="M3 9h18"/>'
        '<path d="M3 15h18"/><path d="M9 9v12"/>'
    ),
    "undo": (
        '<path d="M9 14 4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5a5.5 5.5 0 0 1-5.5 5.5H11"/>'
    ),
    "settings": (
        '<path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z"/>'
        '<circle cx="12" cy="12" r="3"/>'
    ),
    "check_circle": (
        '<circle cx="12" cy="12" r="10"/><path d="m9 12 2 2 4-4"/>'
    ),
    "alert_circle": (
        '<circle cx="12" cy="12" r="10"/><line x1="12" x2="12" y1="8" y2="12"/>'
        '<line x1="12" x2="12.01" y1="16" y2="16"/>'
    ),
    "alert_triangle": (
        '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/>'
        '<path d="M12 9v4"/><path d="M12 17h.01"/>'
    ),
    "info": (
        '<circle cx="12" cy="12" r="10"/><path d="M12 16v-4"/><path d="M12 8h.01"/>'
    ),
}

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

_RTL_CHAR_RE = re.compile(r'[\u0590-\u08FF\uFB1D-\uFEFF]')
_MD_SYNTAX_RE = re.compile(
    r'(\*\*[^*\n]+\*\*|\*[^*\n]+\*|~~[^~\n]+~~|==[^=\n]+==|`[^`\n]+`|'
    r'<u>.*?</u>|<span\s+style="[^"]*">.*?</span>|^\s*-\s+\[[ xX]\]\s+|^\s*[-*]\s+)',
    re.MULTILINE | re.DOTALL,
)


def is_rtl_text(text) -> bool:
    if not text or not isinstance(text, str):
        return False
    return bool(_RTL_CHAR_RE.search(text))


def has_markdown_formatting(text) -> bool:
    if not text or not isinstance(text, str):
        return False
    return bool(_MD_SYNTAX_RE.search(text))


def make_lucide_icon(name, color="#e6e8eb", size=15):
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


def md_to_html(text, default_fg="#e6e8eb", code_bg="rgba(128,128,128,0.18)",
               hl_bg="#fde047", hl_fg="#111827"):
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
            fg = (
                "#111827"
                if (qc.isValid() and (0.299 * qc.red() + 0.587 * qc.green() + 0.114 * qc.blue()) > 145)
                else "#ffffff"
            )
            return f'<span style="background-color:{bg};color:{fg};">{body}</span>'

        c = re.sub(r'==(?:\[(#[0-9a-fA-F]{3,8})\])?([^=\n]+)==', _repl_hl, c)
        c = re.sub(r'\*\*([^*\n]+)\*\*', r'<b>\1</b>', c)
        c = re.sub(r'(?<!\*)\*([^*\n]+)\*(?!\*)', r'<i>\1</i>', c)
        c = re.sub(r'~~([^~\n]+)~~', r'<s>\1</s>', c)
        return c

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
        if st["code"] and not (st["b"] or st["i"] or st["u"] or st["s"] or st["fg"]):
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
            if st["bg"] and not st["code"]:
                seg = f"==[{st['bg']}]{seg}=="
            if st["fg"] and (not st["bg"] or st["code"]):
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


def _draw_modern_doc(painter, doc, default_fg, clip_rect):
    """Render smooth rounded-pill highlights and typographically centered underline/strikethrough."""
    painter.save()
    painter.setClipRect(clip_rect)
    fmf = QFontMetricsF(doc.defaultFont())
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
            line_c = (
                fg_b.color()
                if (fg_b.style() != Qt.NoBrush and fg_b.color().isValid() and fg_b.color().alpha() > 0)
                else default_fg
            )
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

    painter.restore()


# Reserved for a future Excel-COM / xlwings integration. Currently
# unused — openpyxl performs all reads and writes directly against the
# .xlsx file, so no serialization lock is needed today.
_EXCEL_LOCK = threading.RLock()


def _run_excel(func, path=None):
    """Future hook for Excel-COM operations; not implemented yet."""
    raise NotImplementedError("_run_excel is not implemented yet.")


# ============================================================
#  Helpers
# ============================================================
def _to_int(value, default=0):
    try:
        if value is None:
            return default
        return int(float(value))
    except (ValueError, TypeError):
        return default


def _is_file_locked_by_excel(path, retries=2, delay=0.15):
    """Return True only if there's an active write-lock (ignores stale ~$ files)."""
    p = Path(path)
    if not p.exists():
        return False
    for i in range(retries):
        try:
            with open(path, "r+b"):
                pass
            return False
        except PermissionError:
            if i < retries - 1:
                time.sleep(delay); continue
            return True
        except OSError as e:
            if getattr(e, "winerror", None) == 32:
                if i < retries - 1:
                    time.sleep(delay); continue
                return True
            return False
        except Exception:
            return False
    return False


def _play_sound(kind):
    s = CONFIG["sound"]
    if not s["enabled"]:
        return
    try:
        if os.name == "nt":
            import winsound
            name = s.get(f"{kind}_sound", "default")
            if name == "default":
                freq = {"success": 880, "error": 300, "warning": 600}.get(kind, 600)
                winsound.Beep(freq, 120)
            elif isinstance(name, str) and name.endswith(".wav"):
                winsound.PlaySound(name, winsound.SND_FILENAME | winsound.SND_ASYNC)
        else:
            sys.stdout.write("\a"); sys.stdout.flush()
    except Exception:
        pass


def _acquire_listener(port):
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        if os.name == "nt":
            s.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        else:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        s.bind(("127.0.0.1", port))
        s.listen(1)
        s.setblocking(False)
        return s
    except OSError:
        s.close()
        return None


def _ping_existing(port):
    try:
        with socket.create_connection(("127.0.0.1", port), timeout=0.8) as c:
            c.sendall(b"focus")
        return True
    except Exception:
        return False


def _log(msg):
    if not CONFIG["safe_edit"].get("log_operations"):
        return
    lf = CONFIG["safe_edit"].get("log_file") or str(
        Path(__file__).with_name("thoughts_log.txt")
    )
    try:
        with open(lf, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now().isoformat(timespec='seconds')}] {msg}\n")
    except Exception:
        pass


def _as_list(x):
    if isinstance(x, (list, tuple)):
        return list(x)
    return [x]


def _transform(value):
    t = CONFIG["transform"]
    s = str(value)

    case = t.get("case", "none")
    if case == "lower":
        s = s.lower()
    elif case == "upper":
        s = s.upper()
    elif case == "title":
        s = s.title()
    elif case == "capitalize":
        s = s.capitalize()

    tc = t.get("trim_chars")
    if tc:
        s = s.strip(tc)

    if t.get("prefix"):
        s = t["prefix"] + s
    if t.get("suffix"):
        s = s + t["suffix"]

    ml = _to_int(t.get("max_length", 0), 0)
    if ml > 0 and len(s) > ml:
        s = s[:ml]

    return s


# ============================================================
#  openpyxl Helpers
# ============================================================
def _find_last_row(ws, col_letter):
    col_idx = column_index_from_string(col_letter)
    for row in range(ws.max_row, 0, -1):
        if ws.cell(row=row, column=col_idx).value not in (None, ""):
            return row
    return 0

def _sheet_names(path=None):
    if path is None:
        path = CONFIG["file"]["path"]
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
        return names
    except Exception:
        return []


# ============================================================
#  Markdown Floating Pill Toolbar
# ============================================================
class MarkdownFormatBar(QFrame):
    """Theme-matched floating pill toolbar for WYSIWYG Markdown formatting."""

    def __init__(self, parent, get_theme, on_action):
        super().__init__(parent, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowDoesNotAcceptFocus)
        self.setAttribute(Qt.WA_TranslucentBackground, False)
        self._get_theme = get_theme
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
        acc = CONFIG["ui"].get("accent_color") or t["accent"]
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
#  WYSIWYG Rich Thought Editor
# ============================================================
class RichThoughtEditor(QTextEdit):
    """Full WYSIWYG rich-text editor with Markdown shortcuts, auto-RTL,
    and smooth animated auto-resize."""

    submitRequested = Signal()

    def __init__(self, parent=None, on_show_toolbar=None, on_hide_toolbar=None,
                 on_context_menu=None, on_content_resized=None):
        super().__init__(parent)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setAcceptRichText(True)
        self._on_show_toolbar = on_show_toolbar
        self._on_hide_toolbar = on_hide_toolbar
        self._on_context_menu = on_context_menu
        self._on_content_resized = on_content_resized
        self._default_fg = "#e6e8eb"
        self.document().contentsChanged.connect(self._notify_content_resized)

    def _sync_text_direction(self):
        doc = self.document()
        block = doc.begin()
        while block.isValid():
            txt = block.text()
            want_rtl = is_rtl_text(txt)
            bfmt = block.blockFormat()
            want_dir = Qt.RightToLeft if want_rtl else Qt.LeftToRight
            want_align = Qt.AlignRight if want_rtl else Qt.AlignLeft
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
            fmt.setBackground(QBrush(Qt.NoBrush))
            fmt.clearProperty(QTextCharFormat.UserProperty + 1)
        else:
            fmt.setFontFamily("Consolas")
            fmt.setBackground(QColor(128, 128, 128, 45))
            fmt.setProperty(QTextCharFormat.UserProperty + 1, True)
        self._apply_format_smart(fmt)

    def apply_text_color(self, hex_color):
        fmt = QTextCharFormat()
        if hex_color:
            fmt.setForeground(QColor(hex_color))
            fmt.setProperty(QTextCharFormat.UserProperty + 2, hex_color)
        else:
            fmt.setForeground(QBrush(Qt.NoBrush))
            fmt.clearProperty(QTextCharFormat.UserProperty + 2)
        self._apply_format_smart(fmt)

    def apply_highlight(self, hex_color):
        fmt = QTextCharFormat()
        if hex_color:
            qc = QColor(hex_color)
            fmt.setBackground(qc)
            fg = (
                "#111827"
                if (0.299 * qc.red() + 0.587 * qc.green() + 0.114 * qc.blue()) > 145
                else "#ffffff"
            )
            fmt.setForeground(QColor(fg))
        else:
            fmt.setBackground(QBrush(Qt.NoBrush))
            fmt.setForeground(QBrush(Qt.NoBrush))
        self._apply_format_smart(fmt)

    def toggle_highlight_default(self):
        cur_bg = self.currentCharFormat().background()
        if cur_bg.style() != Qt.NoBrush and cur_bg.color().isValid() and cur_bg.color().alpha() > 0:
            self.apply_highlight(None)
        else:
            self.apply_highlight("#fde047")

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
        fmt.setBackground(QBrush(Qt.NoBrush))
        fmt.setForeground(QBrush(Qt.NoBrush))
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

        if key in (Qt.Key_Return, Qt.Key_Enter):
            if mods & (Qt.ControlModifier | Qt.ShiftModifier):
                self.insertPlainText("\n")
                return
            if not (mods & (Qt.ControlModifier | Qt.AltModifier | Qt.ShiftModifier)):
                self.submitRequested.emit()
                return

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

        super().keyPressEvent(ev)
        if not self.textCursor().hasSelection() and self._on_hide_toolbar:
            self._on_hide_toolbar()

    def mouseReleaseEvent(self, ev):
        super().mouseReleaseEvent(ev)
        if ev.button() == Qt.LeftButton and self.textCursor().hasSelection():
            if self._on_show_toolbar:
                self._on_show_toolbar(self)
        elif not self.textCursor().hasSelection() and self._on_hide_toolbar:
            self._on_hide_toolbar()

    def contextMenuEvent(self, ev):
        if self._on_context_menu:
            self._on_context_menu(self, ev.globalPos())
            return
        super().contextMenuEvent(ev)


# ============================================================
#  Entries Viewer (read-only popup)
# ============================================================
class EntriesViewer(QDialog):
    def __init__(self, parent, sheet_name, get_theme):
        super().__init__(parent)
        cfg = CONFIG["view_entries"]
        self._get_theme = get_theme
        self.setWindowTitle(cfg["window_title"])
        w, h = 820, 600
        try:
            parts = cfg["window_size"].lower().split("x")
            w, h = _to_int(parts[0], 820), _to_int(parts[1], 600)
        except Exception:
            pass
        self.resize(w, h)
        self.sheet_name = sheet_name
        self._rows = []

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(8)

        top = QHBoxLayout()
        self.search_entry = QLineEdit()
        self.search_entry.setPlaceholderText(cfg["search_placeholder"])
        if cfg["search_enabled"]:
            self.search_entry.textChanged.connect(self.render)
            top.addWidget(self.search_entry, 1)
        else:
            self.search_entry.hide()

        if cfg["refresh_button"]:
            ref_btn = QPushButton("↻")
            ref_btn.setFixedWidth(40)
            ref_btn.clicked.connect(self.load)
            top.addWidget(ref_btn)

        if cfg["close_button"]:
            cls_btn = QPushButton("Close")
            cls_btn.setFixedWidth(74)
            cls_btn.clicked.connect(self.close)
            top.addWidget(cls_btn)

        root.addLayout(top)

        self.sheet_label = QLabel(f"Sheet: {sheet_name}")
        root.addWidget(self.sheet_label)

        self.textbox = QTextEdit()
        self.textbox.setReadOnly(True)
        f = QFont(CONFIG["ui"].get("font_family") or "Segoe UI")
        f.setPixelSize(cfg["font_size"])
        self.textbox.setFont(f)
        root.addWidget(self.textbox, 1)

        QTimer.singleShot(40, self.load)

    def load(self):
        fcfg = CONFIG["file"]
        path = fcfg["path"]
        self._rows = []

        if not Path(path).exists():
            self.render(); return

        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            if self.sheet_name not in wb.sheetnames:
                wb.close()
                self.render(); return

            ws = wb[self.sheet_name]
            last = _find_last_row(ws, fcfg["index_column"])
            if last <= 0:
                wb.close()
                self.render(); return

            out = []
            c_idx = column_index_from_string(fcfg["index_column"])
            c_ent = column_index_from_string(fcfg["entry_column"])
            c_ts = column_index_from_string(fcfg["timestamp_column"])

            for r in range(1, last + 1):
                out.append((
                    ws.cell(row=r, column=c_idx).value,
                    ws.cell(row=r, column=c_ent).value,
                    ws.cell(row=r, column=c_ts).value,
                ))
            wb.close()
            self._rows = out
        except Exception as e:
            _log(f"viewer load failed: {e}")
            self._rows = []

        self.render()

    def render(self):
        cfg = CONFIG["view_entries"]
        q = self.search_entry.text().strip().lower() if cfg["search_enabled"] else ""
        t = self._get_theme()
        fg = t["text"]
        dim = t["text_dim"]

        blocks = []
        for idx, entry, ts in self._rows:
            entry_s = "" if entry is None else str(entry)
            ts_s = "" if ts is None else str(ts)
            idx_s = "" if idx is None else str(idx)

            if q and (q not in entry_s.lower() and q not in ts_s.lower()):
                continue

            header_bits = []
            if cfg["show_index"] and idx_s:
                header_bits.append(f"{cfg['index_prefix']}{idx_s}")
            if cfg["show_timestamp"] and ts_s:
                header_bits.append(ts_s)

            hdr_html = ""
            if header_bits:
                hdr_html = f'<div style="color:{dim};font-size:80%;margin-bottom:2px;">{html.escape("   ".join(header_bits))}</div>'
            body_html = md_to_html(entry_s, default_fg=fg) if has_markdown_formatting(entry_s) else html.escape(entry_s).replace("\n", "<br/>")
            dir_attr = ' dir="rtl" align="right"' if is_rtl_text(entry_s) else ""
            blocks.append(f'<div{dir_attr} style="margin-bottom:14px;">{hdr_html}<div>{body_html}</div></div>')

        if not blocks:
            self.textbox.setPlainText(cfg["empty_message"])
        else:
            self.textbox.setHtml(f'<div style="color:{fg};">{"".join(blocks)}</div>')

    def refresh(self):
        self.load()


# ============================================================
#  Recent Entries strip (below the textbox)
# ============================================================
class RichEntryCard(QFrame):
    """Clickable, hoverable card rendering formatted Markdown via _draw_modern_doc."""

    def __init__(self, display_text, raw_text, is_error, get_theme, on_copy=None):
        super().__init__()
        self._display_text = display_text
        self._raw_text = raw_text
        self._is_error = is_error
        self._get_theme = get_theme
        self._on_copy = on_copy
        self._hovering = False
        self._copied_flash = False
        self.setObjectName("recentCard")
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Minimum)
        if raw_text is not None and CONFIG["recent_entries"].get("card_click_copies", True):
            self.setCursor(Qt.PointingHandCursor)

    def _font(self):
        cfg = CONFIG["recent_entries"]
        f = QFont(CONFIG["ui"].get("font_family") or "Segoe UI")
        f.setPixelSize(cfg["font_size"])
        return f

    def _doc_for_width(self, width):
        t = self._get_theme()
        fg = CONFIG["notifications"]["error_color"] if self._is_error else t["text"]
        doc = QTextDocument()
        doc.setDefaultFont(self._font())
        doc.setDocumentMargin(0)
        topt = QTextOption()
        rtl = is_rtl_text(self._display_text)
        if rtl:
            topt.setTextDirection(Qt.RightToLeft)
            topt.setAlignment(Qt.AlignRight)
        topt.setWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        doc.setDefaultTextOption(topt)
        doc.setTextWidth(max(80, width))
        is_md = has_markdown_formatting(self._display_text)
        body = (
            md_to_html(self._display_text, default_fg=fg)
            if is_md
            else html.escape(self._display_text).replace("\n", "<br/>")
        )
        dir_attr = ' dir="rtl" align="right"' if rtl else ""
        doc.setHtml(f'<div{dir_attr} style="color:{fg};">{body}</div>')
        return doc, QColor(fg)

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, w):
        cfg = CONFIG["recent_entries"]
        px = cfg["card_pad_x"]
        py = cfg["card_pad_y"]
        doc, _ = self._doc_for_width(w - px * 2)
        return max(26, int(doc.size().height()) + py * 2)

    def sizeHint(self):
        w = max(220, self.width() or CONFIG["recent_entries"].get("wrap_width", 680))
        return QSize(w, self.heightForWidth(w))

    def enterEvent(self, ev):
        self._hovering = True
        self.update()
        super().enterEvent(ev)

    def leaveEvent(self, ev):
        self._hovering = False
        self.update()
        super().leaveEvent(ev)

    def mousePressEvent(self, ev):
        if ev.button() == Qt.LeftButton and self._raw_text is not None:
            if CONFIG["recent_entries"].get("card_click_copies", True):
                QApplication.clipboard().setText(self._raw_text)
                self._copied_flash = True
                self.update()
                QTimer.singleShot(180, self._end_flash)
                if self._on_copy:
                    self._on_copy(self._raw_text)
                ev.accept()
                return
        super().mousePressEvent(ev)

    def _end_flash(self):
        self._copied_flash = False
        self.update()

    def paintEvent(self, ev):
        cfg = CONFIG["recent_entries"]
        t = self._get_theme()
        if self._copied_flash:
            bg = QColor(t["card_copied"])
        elif self._hovering and self._raw_text is not None:
            bg = QColor(t["card_hover"])
        else:
            bg = QColor(t["card"])

        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setPen(Qt.NoPen)
        painter.setBrush(bg)
        painter.drawRoundedRect(QRectF(self.rect()), cfg["card_radius"], cfg["card_radius"])

        px = cfg["card_pad_x"]
        py = cfg["card_pad_y"]
        inner = self.rect().adjusted(px, py, -px, -py)
        doc, fg = self._doc_for_width(inner.width())
        painter.translate(inner.left(), inner.top())
        _draw_modern_doc(
            painter, doc, fg,
            QRect(-3, 0, inner.width() + 6, inner.height()),
        )
        painter.end()


class RecentEntriesWidget(QWidget):
    """Fixed-height, scrollable preview of the last N formatted entries."""

    def __init__(self, parent, get_theme, on_refresh=None, on_copy=None):
        super().__init__(parent)
        cfg = CONFIG["recent_entries"]
        self.cfg = cfg
        self._get_theme = get_theme
        self._on_copy = on_copy

        HEADER_H = 24
        GAP = 4
        self.setFixedHeight(HEADER_H + GAP + cfg["height"])

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(GAP)

        header = QWidget()
        header.setFixedHeight(HEADER_H)
        hl = QHBoxLayout(header)
        hl.setContentsMargins(0, 0, 0, 0)

        self.title_lbl = QLabel(cfg["label_text"])
        f = QFont(CONFIG["ui"].get("font_family") or "Segoe UI")
        f.setPixelSize(cfg["font_size"])
        f.setBold(True)
        self.title_lbl.setFont(f)
        hl.addWidget(self.title_lbl)
        hl.addStretch(1)

        if cfg.get("refresh_button") and on_refresh:
            ref_btn = QToolButton()
            ref_btn.setText("↻")
            ref_btn.setFixedSize(26, 20)
            ref_btn.setCursor(Qt.PointingHandCursor)
            ref_btn.setObjectName("recentRefreshBtn")
            ref_btn.clicked.connect(on_refresh)
            hl.addWidget(ref_btn)

        outer.addWidget(header)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.scroll.setFixedHeight(cfg["height"])

        self._container = QWidget()
        self._cards_lay = QVBoxLayout(self._container)
        self._cards_lay.setContentsMargins(0, 0, 4, 0)
        self._cards_lay.setSpacing(cfg["entry_gap"])
        self._cards_lay.addStretch(1)
        self.scroll.setWidget(self._container)
        outer.addWidget(self.scroll)

        self.set_loading()

    def _clear(self):
        old = self.scroll.takeWidget()
        if old is not None:
            old.deleteLater()
        self._container = QWidget()
        self._container.setStyleSheet("background: transparent;")
        self._cards_lay = QVBoxLayout(self._container)
        self._cards_lay.setContentsMargins(0, 0, 4, 0)
        self._cards_lay.setSpacing(self.cfg["entry_gap"])
        self._cards_lay.addStretch(1)
        self.scroll.setWidget(self._container)

    def _make_row(self, text, is_error=False, raw_text=None):
        card = RichEntryCard(
            text, raw_text=raw_text, is_error=is_error,
            get_theme=self._get_theme, on_copy=self._on_copy,
        )
        self._cards_lay.insertWidget(self._cards_lay.count() - 1, card)
        return card

    def set_loading(self):
        self._clear()
        self._make_row(self.cfg["loading_text"])

    def set_error(self, message):
        self._clear()
        self._make_row(f"⚠  {message}", is_error=True)

    def set_entries(self, rows):
        """rows = list of (idx, text, ts) tuples, oldest-first (sheet order)."""
        self._clear()
        avail_w = max(260, self.scroll.viewport().width() - 12)
        if not rows:
            c = self._make_row(self.cfg["empty_text"])
            c.setFixedHeight(c.heightForWidth(avail_w))
            self._container.adjustSize()
            return

        cfg = self.cfg
        rows = rows[-cfg["count"]:][::-1]

        for idx, text, ts in rows:
            raw_text = "" if text is None else str(text)
            body = raw_text.replace("\n", " ").replace("\r", " ").strip()
            if len(body) > cfg["max_chars_per_entry"]:
                body = body[: cfg["max_chars_per_entry"] - 1] + "…"

            bits = []
            if cfg.get("show_index") and idx not in (None, ""):
                bits.append(f"#{idx}")
            if cfg.get("show_timestamp") and ts not in (None, ""):
                ts_s = str(ts)
                if " " in ts_s:
                    ts_s = ts_s.split(" ", 1)[1]
                bits.append(ts_s)
            bits.append(body)
            line = cfg["separator"].join(b for b in bits if b)
            card = self._make_row(line, raw_text=raw_text)
            card.setFixedHeight(card.heightForWidth(avail_w))

        self._container.adjustSize()
        self.scroll.verticalScrollBar().setValue(0)


# ============================================================
#  SETTINGS DIALOG
# ============================================================
class DropSettingsDialog(QDialog):
    """Refined, live-previewing Settings dialog for FlickerDrop."""

    def __init__(self, parent, get_theme):
        super().__init__(parent)
        self._get_theme = get_theme
        self.setWindowTitle("FlickerDrop Settings")
        self.setMinimumSize(660, 560)
        self._reset_requested = False

        outer = QVBoxLayout(self)
        outer.setContentsMargins(14, 14, 14, 14)
        outer.setSpacing(12)

        self.tabs = QTabWidget()
        outer.addWidget(self.tabs, 1)

        self._build_appearance_tab()
        self._build_editor_insert_tab()
        self._build_recent_tab()
        self._build_tabs_file_tab()
        self._build_behavior_tab()

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.reset_btn = QPushButton("Reset Defaults")
        self.reset_btn.setCursor(Qt.PointingHandCursor)
        self.reset_btn.clicked.connect(self._on_reset)
        btn_row.addWidget(self.reset_btn)
        btn_row.addStretch(1)

        self.cancel_btn = QPushButton("Cancel")
        self.cancel_btn.setCursor(Qt.PointingHandCursor)
        self.cancel_btn.clicked.connect(self.reject)

        self.save_btn = QPushButton("Save")
        self.save_btn.setObjectName("primaryDialogBtn")
        self.save_btn.setCursor(Qt.PointingHandCursor)
        self.save_btn.setDefault(True)
        self.save_btn.clicked.connect(self.accept)

        btn_row.addWidget(self.cancel_btn)
        btn_row.addWidget(self.save_btn)
        outer.addLayout(btn_row)

        self._apply_dialog_theme()

    def _preview_theme(self):
        mode = self.appearance_cb.currentText().strip().lower() if hasattr(self, "appearance_cb") else ""
        if mode == "system":
            try:
                scheme = QApplication.instance().styleHints().colorScheme()
                mode = "light" if scheme == Qt.ColorScheme.Light else "midnight"
            except Exception:
                mode = "midnight"
        return DROP_THEMES.get(mode, self._get_theme())

    def _apply_dialog_theme(self):
        t = self._preview_theme()
        custom_acc = self.accent_edit.text().strip() if hasattr(self, "accent_edit") else ""
        acc = custom_acc or CONFIG["ui"].get("accent_color") or t["accent"]
        save_fg = "#111827" if (custom_acc or CONFIG["ui"].get("accent_color")) else "#ffffff"

        chk_path = (_BASE_DIR / ".drop_chk_icon.png").as_posix()
        try:
            pm = QPixmap(24, 24)
            pm.fill(Qt.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.Antialiasing)
            pen = QPen(QColor("#ffffff"))
            pen.setWidthF(3.2)
            pen.setCapStyle(Qt.RoundCap)
            pen.setJoinStyle(Qt.RoundJoin)
            p.setPen(pen)
            p.drawLine(5, 13, 10, 18)
            p.drawLine(10, 18, 19, 7)
            p.end()
            pm.save(str(_BASE_DIR / ".drop_chk_icon.png"), "PNG")
        except Exception:
            chk_path = ""
        chk_rule = f'image: url("{chk_path}");' if chk_path else ""

        self.setStyleSheet(f"""
            QDialog, QWidget {{ background:{t['bg']}; color:{t['text']}; }}
            QTabWidget::tab-bar {{ alignment: center; }}
            QTabWidget::pane {{ border:1px solid {t['border']}; border-radius:10px; background:{t['panel']}; }}
            QTabBar::tab {{
                background:{t['bg_alt']}; color:{t['text_dim']};
                padding:8px 14px; border-top-left-radius:8px; border-top-right-radius:8px;
                margin:0px 2px; border:1px solid transparent;
            }}
            QTabBar::tab:selected {{
                background:{t['panel']}; color:{t['text']}; font-weight:600;
                border-color:{t['border']}; border-bottom-color:{t['panel']};
            }}
            QTabBar::tab:hover:!selected {{ background:{t['header_bg']}; color:{t['text']}; }}
            QLabel#secHeading {{
                color:{acc}; font-weight:700; font-size:13px;
                background:transparent; margin-top:8px; margin-bottom:2px;
            }}
            QLineEdit, QSpinBox, QComboBox {{
                background:{t['bg_alt']}; color:{t['text']};
                border:1px solid {t['border']}; border-radius:7px; padding:6px 10px;
            }}
            QLineEdit:focus, QSpinBox:focus, QComboBox:focus {{ border-color:{acc}; }}
            QCheckBox {{ spacing:8px; background:transparent; }}
            QCheckBox::indicator {{
                width:17px; height:17px; border-radius:5px;
                border:1.5px solid {t['text_dim']}; background:{t['bg_alt']};
            }}
            QCheckBox::indicator:hover {{ border-color:{acc}; }}
            QCheckBox::indicator:checked {{
                background:{acc}; border:1.5px solid {acc}; {chk_rule}
            }}
            QPushButton {{
                background:{t['bg_alt']}; color:{t['text']};
                border:1px solid {t['border']}; border-radius:8px; padding:7px 15px;
            }}
            QPushButton:hover {{ border-color:{acc}; background:{t['header_bg']}; }}
            QPushButton#primaryDialogBtn {{
                background:{acc}; color:{save_fg}; border:none; font-weight:600; padding:7px 22px;
            }}
            QPushButton#primaryDialogBtn:hover {{ background:{t['tab_unsel_hover']}; }}
        """)

    def _add_tab(self, title):
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        w = QWidget()
        w.setStyleSheet("background: transparent;")
        form = QFormLayout(w)
        form.setContentsMargins(20, 16, 20, 20)
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)
        scroll.setWidget(w)
        self.tabs.addTab(scroll, title)
        return form

    def _section(self, form, title):
        lbl = QLabel(title)
        lbl.setObjectName("secHeading")
        form.addRow(lbl)

    def _build_appearance_tab(self):
        ui = CONFIG["ui"]
        form = self._add_tab("Appearance")

        self._section(form, "Theme & Colors")
        self.appearance_cb = QComboBox()
        self.appearance_cb.addItems(DROP_THEME_NAMES + ["system"])
        cur_app = str(ui.get("appearance", "midnight")).lower()
        if cur_app == "dark":
            cur_app = "midnight"
        self.appearance_cb.setCurrentText(cur_app)
        self.appearance_cb.currentTextChanged.connect(lambda _: self._apply_dialog_theme())
        form.addRow("Theme:", self.appearance_cb)

        self.accent_edit = QLineEdit(ui.get("accent_color") or "")
        self.accent_edit.setPlaceholderText("(theme default)")
        self.accent_edit.textChanged.connect(lambda _: self._apply_dialog_theme())
        pick_btn = QPushButton("Pick…")
        pick_btn.setCursor(Qt.PointingHandCursor)
        pick_btn.clicked.connect(self._pick_accent)
        clr_btn = QPushButton("Clear")
        clr_btn.setCursor(Qt.PointingHandCursor)
        clr_btn.clicked.connect(lambda: self.accent_edit.setText(""))
        acc_row = QHBoxLayout()
        acc_row.setSpacing(6)
        acc_row.addWidget(self.accent_edit, 1)
        acc_row.addWidget(pick_btn)
        acc_row.addWidget(clr_btn)
        form.addRow("Accent color:", acc_row)

        self._section(form, "Typography & Editor")
        self.font_family_cb = QComboBox()
        self.font_family_cb.setEditable(True)
        self.font_family_cb.addItem("(Default — Segoe UI)", "")
        for fam in sorted(QFontDatabase.families()):
            self.font_family_cb.addItem(fam, fam)
        cur_fam = (ui.get("font_family") or "").strip()
        if cur_fam:
            idx = self.font_family_cb.findData(cur_fam)
            if idx >= 0:
                self.font_family_cb.setCurrentIndex(idx)
            else:
                self.font_family_cb.setEditText(cur_fam)
        form.addRow("Font family:", self.font_family_cb)

        self.textbox_font_spin = QSpinBox()
        self.textbox_font_spin.setRange(10, 48)
        self.textbox_font_spin.setSuffix(" px")
        self.textbox_font_spin.setValue(_to_int(ui.get("textbox_font_size"), 28))
        form.addRow("Editor font size:", self.textbox_font_spin)

        self.textbox_height_spin = QSpinBox()
        self.textbox_height_spin.setRange(80, 600)
        self.textbox_height_spin.setSuffix(" px")
        self.textbox_height_spin.setValue(_to_int(ui.get("textbox_height"), 320))
        form.addRow("Editor min height:", self.textbox_height_spin)

        self._section(form, "Labels & Chrome")
        self.header_text_edit = QLineEdit(ui.get("header_text", "✨  FlickerDrop"))
        form.addRow("Header title:", self.header_text_edit)

        self.subtitle_text_edit = QLineEdit(ui.get("subtitle_text", ""))
        form.addRow("Subtitle text:", self.subtitle_text_edit)

        self.button_text_edit = QLineEdit(ui.get("button_text", "＋  Save Thought"))
        form.addRow("Save button text:", self.button_text_edit)

        self.always_on_top_cb = QCheckBox("Keep FlickerDrop above other windows")
        self.always_on_top_cb.setChecked(bool(ui.get("always_on_top", False)))
        form.addRow("Always on top:", self.always_on_top_cb)

        self.show_hint_cb = QCheckBox("Show live line & character counter")
        self.show_hint_cb.setChecked(bool(ui.get("show_hint_bar", True)))
        form.addRow("Hint bar:", self.show_hint_cb)

        self.show_status_cb = QCheckBox("Show bottom status pill")
        self.show_status_cb.setChecked(bool(ui.get("show_status_bar", True)))
        form.addRow("Status bar:", self.show_status_cb)

    def _pick_accent(self):
        cur = QColor(self.accent_edit.text().strip() or "#3b82f6")
        c = QColorDialog.getColor(cur, self, "Pick Accent Color")
        if c.isValid():
            self.accent_edit.setText(c.name())

    def _build_editor_insert_tab(self):
        ins = CONFIG["insert"]
        tr = CONFIG["transform"]
        form = self._add_tab("Insert & Transform")

        self._section(form, "Cleanup & Timestamps")
        self.trim_ws_cb = QCheckBox("Strip leading and trailing whitespace")
        self.trim_ws_cb.setChecked(bool(ins.get("trim_whitespace", True)))
        form.addRow("Trim whitespace:", self.trim_ws_cb)

        self.skip_empty_cb = QCheckBox("Prevent saving blank thoughts")
        self.skip_empty_cb.setChecked(bool(ins.get("skip_empty", True)))
        form.addRow("Skip empty:", self.skip_empty_cb)

        self.add_ts_cb = QCheckBox("Write timestamp into timestamp column")
        self.add_ts_cb.setChecked(bool(ins.get("add_timestamp", True)))
        form.addRow("Record timestamp:", self.add_ts_cb)

        self.ts_fmt_edit = QLineEdit(ins.get("timestamp_format", "%Y-%m-%d %H:%M:%S"))
        form.addRow("Timestamp format:", self.ts_fmt_edit)

        self._section(form, "Excel Cell Styling")
        self.mark_cells_cb = QCheckBox("Fill newly added Excel row with background color")
        self.mark_cells_cb.setChecked(bool(ins.get("mark_cells", False)))
        form.addRow("Highlight saved row:", self.mark_cells_cb)

        self.mark_color_edit = QLineEdit(ins.get("mark_color", "FFF9C4"))
        mark_pick_btn = QPushButton("Pick…")
        mark_pick_btn.setCursor(Qt.PointingHandCursor)
        mark_pick_btn.clicked.connect(self._pick_mark_color)
        mark_row = QHBoxLayout()
        mark_row.setSpacing(6)
        mark_row.addWidget(self.mark_color_edit, 1)
        mark_row.addWidget(mark_pick_btn)
        form.addRow("Row fill hex:", mark_row)

        self._section(form, "Text Transformations")
        self.case_cb = QComboBox()
        self.case_cb.addItems(["none", "lower", "upper", "title", "capitalize"])
        self.case_cb.setCurrentText(tr.get("case", "none"))
        form.addRow("Case transform:", self.case_cb)

        self.prefix_edit = QLineEdit(tr.get("prefix", ""))
        self.prefix_edit.setPlaceholderText("(none)")
        form.addRow("Auto prefix:", self.prefix_edit)

        self.suffix_edit = QLineEdit(tr.get("suffix", ""))
        self.suffix_edit.setPlaceholderText("(none)")
        form.addRow("Auto suffix:", self.suffix_edit)

        self.max_len_spin = QSpinBox()
        self.max_len_spin.setRange(0, 100000)
        self.max_len_spin.setSpecialValueText("(unlimited)")
        self.max_len_spin.setSuffix(" chars")
        self.max_len_spin.setValue(_to_int(tr.get("max_length"), 0))
        form.addRow("Max entry length:", self.max_len_spin)

    def _pick_mark_color(self):
        raw = self.mark_color_edit.text().strip().lstrip("#") or "FFF9C4"
        c = QColorDialog.getColor(QColor("#" + raw), self, "Pick Row Highlight Color")
        if c.isValid():
            self.mark_color_edit.setText(c.name().lstrip("#").upper())

    def _build_recent_tab(self):
        rc = CONFIG["recent_entries"]
        form = self._add_tab("Recent Entries")

        self._section(form, "Display & Layout")
        self.recent_enabled_cb = QCheckBox("Show Recent Entries preview strip")
        self.recent_enabled_cb.setChecked(bool(rc.get("enabled", True)))
        form.addRow("Enabled:", self.recent_enabled_cb)

        self.recent_count_spin = QSpinBox()
        self.recent_count_spin.setRange(1, 200)
        self.recent_count_spin.setSuffix(" entries")
        self.recent_count_spin.setValue(_to_int(rc.get("count"), 20))
        form.addRow("Entries loaded:", self.recent_count_spin)

        self.recent_height_spin = QSpinBox()
        self.recent_height_spin.setRange(60, 500)
        self.recent_height_spin.setSuffix(" px")
        self.recent_height_spin.setValue(_to_int(rc.get("height"), 120))
        form.addRow("Strip height:", self.recent_height_spin)

        self.recent_font_spin = QSpinBox()
        self.recent_font_spin.setRange(10, 32)
        self.recent_font_spin.setSuffix(" px")
        self.recent_font_spin.setValue(_to_int(rc.get("font_size"), 14))
        form.addRow("Card font size:", self.recent_font_spin)

        self.recent_max_chars_spin = QSpinBox()
        self.recent_max_chars_spin.setRange(30, 2000)
        self.recent_max_chars_spin.setSuffix(" chars")
        self.recent_max_chars_spin.setValue(_to_int(rc.get("max_chars_per_entry"), 220))
        form.addRow("Preview truncation:", self.recent_max_chars_spin)

        self._section(form, "Card Metadata & Interaction")
        self.recent_show_idx_cb = QCheckBox("Prefix cards with row number (#1, #2…)")
        self.recent_show_idx_cb.setChecked(bool(rc.get("show_index", False)))
        form.addRow("Show row # index:", self.recent_show_idx_cb)

        self.recent_show_ts_cb = QCheckBox("Show entry timestamp on cards")
        self.recent_show_ts_cb.setChecked(bool(rc.get("show_timestamp", False)))
        form.addRow("Show timestamp:", self.recent_show_ts_cb)

        self.recent_click_copy_cb = QCheckBox("Copy full entry text to clipboard on click")
        self.recent_click_copy_cb.setChecked(bool(rc.get("card_click_copies", True)))
        form.addRow("Click to copy:", self.recent_click_copy_cb)

    def _browse_workbook(self):
        cur = self.file_path_edit.text().strip() or str(_BASE_DIR)
        p, _ = QFileDialog.getOpenFileName(
            self, "Select Excel Workbook", cur, "Excel Files (*.xlsx *.xlsm)"
        )
        if p:
            self.file_path_edit.setText(p)

    def _build_tabs_file_tab(self):
        fcfg = CONFIG["file"]
        tcfg = CONFIG["tabs"]
        vcfg = CONFIG["view_entries"]
        form = self._add_tab("Workbook & Tabs")

        self._section(form, "Excel Workbook & Columns")
        self.file_path_edit = QLineEdit(fcfg.get("path", ""))
        browse_btn = QPushButton("Browse…")
        browse_btn.setCursor(Qt.PointingHandCursor)
        browse_btn.clicked.connect(self._browse_workbook)
        path_row = QHBoxLayout()
        path_row.setSpacing(6)
        path_row.addWidget(self.file_path_edit, 1)
        path_row.addWidget(browse_btn)
        form.addRow("Workbook path:", path_row)

        self.default_sheet_edit = QLineEdit(fcfg.get("default_sheet") or "")
        self.default_sheet_edit.setPlaceholderText("(first visible sheet)")
        form.addRow("Default startup sheet:", self.default_sheet_edit)

        self.template_sheet_edit = QLineEdit(fcfg.get("template_sheet", "Template"))
        form.addRow("Template sheet:", self.template_sheet_edit)

        self.idx_col_edit = QLineEdit(fcfg.get("index_column", "A"))
        form.addRow("Index column:", self.idx_col_edit)

        self.ent_col_edit = QLineEdit(fcfg.get("entry_column", "B"))
        form.addRow("Entry column:", self.ent_col_edit)

        self.ts_col_edit = QLineEdit(fcfg.get("timestamp_column", "C"))
        form.addRow("Timestamp column:", self.ts_col_edit)

        self._section(form, "Sheet Tabs & Viewer")
        self.tabs_enabled_cb = QCheckBox("Display sheet selector tabs above editor")
        self.tabs_enabled_cb.setChecked(bool(tcfg.get("enabled", True)))
        form.addRow("Show sheet tabs:", self.tabs_enabled_cb)

        self.hide_tpl_cb = QCheckBox("Hide Template sheet from the tab bar")
        self.hide_tpl_cb.setChecked(bool(tcfg.get("hide_template", True)))
        form.addRow("Hide Template tab:", self.hide_tpl_cb)

        self.show_add_tab_cb = QCheckBox("Show '+' button to create new sheets")
        self.show_add_tab_cb.setChecked(bool(tcfg.get("show_add_button", True)))
        form.addRow("New sheet button:", self.show_add_tab_cb)

        self.viewer_target_cb = QComboBox()
        self.viewer_target_cb.addItems(["external", "internal"])
        self.viewer_target_cb.setCurrentText(vcfg.get("target", "external"))
        form.addRow("FlickerView target:", self.viewer_target_cb)

    def _build_behavior_tab(self):
        beh = CONFIG["behavior"]
        undo = CONFIG["undo"]
        hist = CONFIG["history"]
        bk = CONFIG["backup"]
        snd = CONFIG["sound"]
        win = CONFIG["window"]
        form = self._add_tab("Behavior")

        self._section(form, "Editor & Window Behavior")
        self.clear_after_cb = QCheckBox("Clear editor box after saving an entry")
        self.clear_after_cb.setChecked(bool(beh.get("clear_after_add", True)))
        form.addRow("Clear after save:", self.clear_after_cb)

        self.refocus_after_cb = QCheckBox("Keep cursor focused in editor after saving")
        self.refocus_after_cb.setChecked(bool(beh.get("refocus_after_add", True)))
        form.addRow("Refocus after save:", self.refocus_after_cb)

        self.esc_closes_cb = QCheckBox("Pressing Esc closes FlickerDrop")
        self.esc_closes_cb.setChecked(bool(beh.get("escape_closes", True)))
        form.addRow("Esc closes window:", self.esc_closes_cb)

        self.auto_close_cb = QCheckBox("Automatically close window after saving")
        self.auto_close_cb.setChecked(bool(beh.get("auto_close_enabled", False)))
        form.addRow("Auto-close:", self.auto_close_cb)

        self.remember_pos_cb = QCheckBox("Restore window screen position on launch")
        self.remember_pos_cb.setChecked(bool(win.get("remember_position", False)))
        form.addRow("Window memory:", self.remember_pos_cb)

        self._section(form, "Safety, Backup & Feedback")
        self.confirm_large_cb = QCheckBox("Ask before saving unusually long entries")
        self.confirm_large_cb.setChecked(bool(beh.get("confirm_large_inserts", False)))
        form.addRow("Confirm large entry:", self.confirm_large_cb)

        self.large_thresh_spin = QSpinBox()
        self.large_thresh_spin.setRange(20, 50000)
        self.large_thresh_spin.setSuffix(" chars")
        self.large_thresh_spin.setValue(_to_int(beh.get("large_insert_threshold"), 100))
        form.addRow("Large threshold:", self.large_thresh_spin)

        self.undo_enabled_cb = QCheckBox("Allow undoing the most recently saved entry")
        self.undo_enabled_cb.setChecked(bool(undo.get("enabled", True)))
        form.addRow("Enable Undo:", self.undo_enabled_cb)

        self.history_enabled_cb = QCheckBox("Recall previous entries with Ctrl+Up")
        self.history_enabled_cb.setChecked(bool(hist.get("enabled", False)))
        form.addRow("Recall history:", self.history_enabled_cb)

        self.backup_enabled_cb = QCheckBox("Create timestamped workbook backup before saving")
        self.backup_enabled_cb.setChecked(bool(bk.get("enabled", False)))
        form.addRow("Auto-backup:", self.backup_enabled_cb)

        self.sound_enabled_cb = QCheckBox("Play subtle audio cues on save or error")
        self.sound_enabled_cb.setChecked(bool(snd.get("enabled", False)))
        form.addRow("Sound feedback:", self.sound_enabled_cb)

    def _on_reset(self):
        ans = QMessageBox.question(
            self, "Reset Settings",
            "Reset all FlickerDrop settings back to defaults?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        )
        if ans == QMessageBox.Yes:
            self._reset_requested = True
            self.accept()

    def apply_to_config(self):
        ui = CONFIG["ui"]
        ui["appearance"] = self.appearance_cb.currentText()
        ui["accent_color"] = self.accent_edit.text().strip() or None
        ui["header_text"] = self.header_text_edit.text()
        ui["subtitle_text"] = self.subtitle_text_edit.text()
        ui["button_text"] = self.button_text_edit.text()
        fam_data = (
            self.font_family_cb.currentData()
            if self.font_family_cb.currentIndex() >= 0
            and self.font_family_cb.currentText() == self.font_family_cb.itemText(self.font_family_cb.currentIndex())
            else self.font_family_cb.currentText().strip()
        )
        ui["font_family"] = fam_data or None
        ui["textbox_font_size"] = self.textbox_font_spin.value()
        ui["textbox_height"] = self.textbox_height_spin.value()
        ui["always_on_top"] = self.always_on_top_cb.isChecked()
        ui["show_hint_bar"] = self.show_hint_cb.isChecked()
        ui["show_status_bar"] = self.show_status_cb.isChecked()

        ins = CONFIG["insert"]
        ins["trim_whitespace"] = self.trim_ws_cb.isChecked()
        ins["skip_empty"] = self.skip_empty_cb.isChecked()
        ins["add_timestamp"] = self.add_ts_cb.isChecked()
        ins["timestamp_format"] = self.ts_fmt_edit.text().strip() or "%Y-%m-%d %H:%M:%S"
        ins["mark_cells"] = self.mark_cells_cb.isChecked()
        ins["mark_color"] = self.mark_color_edit.text().strip() or "FFF9C4"

        tr = CONFIG["transform"]
        tr["case"] = self.case_cb.currentText()
        tr["prefix"] = self.prefix_edit.text()
        tr["suffix"] = self.suffix_edit.text()
        tr["max_length"] = self.max_len_spin.value()

        rc = CONFIG["recent_entries"]
        rc["enabled"] = self.recent_enabled_cb.isChecked()
        rc["count"] = self.recent_count_spin.value()
        rc["height"] = self.recent_height_spin.value()
        rc["font_size"] = self.recent_font_spin.value()
        rc["max_chars_per_entry"] = self.recent_max_chars_spin.value()
        rc["show_index"] = self.recent_show_idx_cb.isChecked()
        rc["show_timestamp"] = self.recent_show_ts_cb.isChecked()
        rc["card_click_copies"] = self.recent_click_copy_cb.isChecked()

        fcfg = CONFIG["file"]
        fcfg["path"] = self.file_path_edit.text().strip() or fcfg["path"]
        fcfg["default_sheet"] = self.default_sheet_edit.text().strip() or None
        fcfg["template_sheet"] = self.template_sheet_edit.text().strip() or "Template"
        fcfg["index_column"] = self.idx_col_edit.text().strip().upper() or "A"
        fcfg["entry_column"] = self.ent_col_edit.text().strip().upper() or "B"
        fcfg["timestamp_column"] = self.ts_col_edit.text().strip().upper() or "C"

        tcfg = CONFIG["tabs"]
        tcfg["enabled"] = self.tabs_enabled_cb.isChecked()
        tcfg["hide_template"] = self.hide_tpl_cb.isChecked()
        tcfg["show_add_button"] = self.show_add_tab_cb.isChecked()
        CONFIG["view_entries"]["target"] = self.viewer_target_cb.currentText()

        beh = CONFIG["behavior"]
        beh["clear_after_add"] = self.clear_after_cb.isChecked()
        beh["refocus_after_add"] = self.refocus_after_cb.isChecked()
        beh["escape_closes"] = self.esc_closes_cb.isChecked()
        beh["auto_close_enabled"] = self.auto_close_cb.isChecked()
        beh["confirm_large_inserts"] = self.confirm_large_cb.isChecked()
        beh["large_insert_threshold"] = self.large_thresh_spin.value()

        CONFIG["undo"]["enabled"] = self.undo_enabled_cb.isChecked()
        CONFIG["history"]["enabled"] = self.history_enabled_cb.isChecked()
        CONFIG["backup"]["enabled"] = self.backup_enabled_cb.isChecked()
        CONFIG["sound"]["enabled"] = self.sound_enabled_cb.isChecked()
        CONFIG["window"]["remember_position"] = self.remember_pos_cb.isChecked()


# ============================================================
#  APP
# ============================================================
def _tk_seq_to_qt(seq):
    if not seq:
        return None
    s = str(seq).strip()
    if s.startswith("<") and s.endswith(">"):
        s = s[1:-1]
    parts = s.split("-")
    mods = []
    key = parts[-1]
    for p in parts[:-1]:
        pl = p.lower()
        if pl in ("control", "ctrl"):
            mods.append("Ctrl")
        elif pl == "shift":
            mods.append("Shift")
        elif pl == "alt":
            mods.append("Alt")
    key_map = {"return": "Return", "enter": "Enter", "escape": "Escape", "esc": "Escape", "up": "Up", "down": "Down"}
    k_norm = key_map.get(key.lower(), key.upper() if len(key) == 1 else key)
    return "+".join(mods + [k_norm])


class ThoughtsApp(QMainWindow):
    _sheetsLoaded = Signal(object, object)
    _recentLoaded = Signal(object, object, int)

    def __init__(self, listener_socket=None):
        super().__init__()
        ui = CONFIG["ui"]
        self._theme_mode = self._resolve_theme_mode(ui["appearance"])

        f_name = Path(CONFIG["file"]["path"]).name
        self.setWindowTitle(f"{ui['window_title']} — {f_name}")
        self._pos_file = None
        self._base_window_height = 660
        self._apply_window_geometry()
        self._apply_hd_window_icon()

        if ui["always_on_top"]:
            self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(20, 16, 20, 12)
        root.setSpacing(6)

        # --- Header ---
        self.header_lbl = QLabel(ui["header_text"])
        self.header_lbl.setAlignment(Qt.AlignCenter)
        self.header_lbl.setFont(self._make_font(ui["header_font_size"], bold=True))
        root.addWidget(self.header_lbl)

        self.subtitle_lbl = QLabel(ui["subtitle_text"])
        self.subtitle_lbl.setObjectName("subtitleLbl")
        self.subtitle_lbl.setAlignment(Qt.AlignCenter)
        self.subtitle_lbl.setFont(self._make_font(ui["subtitle_font_size"]))
        root.addWidget(self.subtitle_lbl)

        self.divider = QFrame()
        self.divider.setObjectName("headerDivider")
        self.divider.setFixedHeight(1)
        root.addWidget(self.divider)

        # --- Sheet tabs ---
        self.tab_scroll = QScrollArea()
        self.tab_scroll.setWidgetResizable(True)
        self.tab_scroll.setFrameShape(QFrame.NoFrame)
        self.tab_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.tab_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.tab_scroll.setFixedHeight(CONFIG["tabs"]["tab_height"] + 6)
        self.tab_container = QWidget()
        self.tab_lay = QHBoxLayout(self.tab_container)
        self.tab_lay.setContentsMargins(0, 0, 0, 0)
        self.tab_lay.setSpacing(4)
        self.tab_lay.addStretch(1)
        self.tab_scroll.setWidget(self.tab_container)
        if CONFIG["tabs"]["enabled"]:
            root.addWidget(self.tab_scroll)
        else:
            self.tab_scroll.hide()

        self.tab_buttons = {}
        self.sheet_names = []
        self.current_sheet = None

        # --- WYSIWYG Rich Textbox + Floating Pill Toolbar ---
        self.fmt_bar = MarkdownFormatBar(self, self._theme, self._on_format_action)

        self.textbox_card = QFrame()
        self.textbox_card.setObjectName("textboxCard")
        card_lay = QVBoxLayout(self.textbox_card)
        card_lay.setContentsMargins(6, 6, 6, 6)
        card_lay.setSpacing(0)

        self._min_textbox_h = ui["textbox_height"]
        self._max_textbox_h = max(self._min_textbox_h + 180, 320)
        self._height_anim = QVariantAnimation(self)
        self._height_anim.setDuration(150)
        self._height_anim.setEasingCurve(QEasingCurve.OutCubic)
        self._height_anim.valueChanged.connect(self._apply_animated_box_height)

        self.textbox = RichThoughtEditor(
            self.textbox_card,
            on_show_toolbar=self._show_format_toolbar,
            on_hide_toolbar=self._hide_format_toolbar,
            on_context_menu=self._open_editor_context_menu,
            on_content_resized=self._on_editor_content_changed,
        )
        self.textbox.setObjectName("thoughtEditor")
        self.textbox.setFont(self._make_font(ui["textbox_font_size"], family=ui["font_family"]))
        self.textbox.setFixedHeight(self._min_textbox_h)
        self.textbox.submitRequested.connect(self.add_values)
        self.textbox.textChanged.connect(self._on_text_modified)
        card_lay.addWidget(self.textbox)
        root.addWidget(self.textbox_card)

        # --- Recent entries strip ---
        if CONFIG["recent_entries"]["enabled"]:
            self.recent_widget = RecentEntriesWidget(
                self, get_theme=self._theme,
                on_refresh=self._reload_recent,
                on_copy=self._on_recent_copy,
            )
            root.addWidget(self.recent_widget)
        else:
            self.recent_widget = None

        # --- Hint bar ---
        if ui["show_hint_bar"]:
            self.hint = QLabel("")
            self.hint.setObjectName("hintLbl")
            self.hint.setAlignment(Qt.AlignCenter)
            self.hint.setFont(self._make_font(ui["hint_font_size"]))
            root.addWidget(self.hint)
        else:
            self.hint = None

        def _strip_leading_emoji(txt):
            return re.sub(r'^[^\w\s]+\s*', '', str(txt or "")).strip() or str(txt or "")

        def _attach_btn_content(btn, label_text, icon_key, font_obj, icon_px=15):
            lay = QHBoxLayout(btn)
            lay.setContentsMargins(10, 0, 10, 0)
            lay.setSpacing(7)
            lay.setAlignment(Qt.AlignCenter)
            ic_lbl = QLabel()
            ic_lbl.setAttribute(Qt.WA_TransparentForMouseEvents)
            ic_lbl.setAlignment(Qt.AlignCenter)
            ic_lbl.setFixedSize(icon_px, icon_px)
            ic_lbl.setStyleSheet("background: transparent; border: none;")
            tx_lbl = QLabel(label_text)
            tx_lbl.setAttribute(Qt.WA_TransparentForMouseEvents)
            tx_lbl.setAlignment(Qt.AlignCenter)
            tx_lbl.setFont(font_obj)
            tx_lbl.setStyleSheet("background: transparent; border: none;")
            lay.addWidget(ic_lbl, 0, Qt.AlignVCenter)
            lay.addWidget(tx_lbl, 0, Qt.AlignVCenter)
            btn._icon_lbl = ic_lbl
            btn._text_lbl = tx_lbl
            btn._icon_key = icon_key
            btn._icon_px = icon_px

        # --- Add button ---
        self.add_btn = QPushButton("")
        self.add_btn.setObjectName("addBtn")
        self.add_btn.setCursor(Qt.PointingHandCursor)
        self.add_btn.setFixedHeight(ui["button_height"])
        _attach_btn_content(
            self.add_btn,
            _strip_leading_emoji(ui["button_text"]),
            "save",
            self._make_font(ui["button_font_size"], bold=True),
            icon_px=17,
        )
        self.add_btn.clicked.connect(self.add_values)
        root.addWidget(self.add_btn)

        # --- Action row ---
        action_row = QHBoxLayout()
        action_row.setContentsMargins(0, 0, 0, 0)
        action_row.setSpacing(8)
        action_font = self._make_font(13, bold=False)

        self.btn_view = None
        if CONFIG["view_entries"]["enabled"]:
            self.btn_view = QPushButton("")
            self.btn_view.setObjectName("ghostBtn")
            self.btn_view.setCursor(Qt.PointingHandCursor)
            self.btn_view.setFixedHeight(34)
            _attach_btn_content(self.btn_view, _strip_leading_emoji(CONFIG["view_entries"]["button_text"]), "table_view", action_font)
            self.btn_view.clicked.connect(self.view_entries)
            action_row.addWidget(self.btn_view, 1)

        self.btn_undo = None
        if CONFIG["undo"]["enabled"] and CONFIG["undo"]["show_button"]:
            self.btn_undo = QPushButton("")
            self.btn_undo.setObjectName("ghostBtn")
            self.btn_undo.setCursor(Qt.PointingHandCursor)
            self.btn_undo.setFixedHeight(34)
            _attach_btn_content(self.btn_undo, _strip_leading_emoji(CONFIG["undo"]["button_text"]), "undo", action_font)
            self.btn_undo.clicked.connect(self.undo_last)
            action_row.addWidget(self.btn_undo, 1)

        self.btn_settings = QPushButton("")
        self.btn_settings.setObjectName("ghostBtn")
        self.btn_settings.setCursor(Qt.PointingHandCursor)
        self.btn_settings.setFixedHeight(34)
        _attach_btn_content(self.btn_settings, "Settings", "settings", action_font)
        self.btn_settings.setToolTip("Open Settings (Ctrl+,)")
        self.btn_settings.clicked.connect(self.open_settings)
        action_row.addWidget(self.btn_settings, 1)

        root.addLayout(action_row)

        # --- Status ---
        if ui["show_status_bar"]:
            self.status_pill = QFrame()
            self.status_pill.setObjectName("statusPill")
            self.status_pill.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            self.status_pill.setMinimumHeight(30)
            st_lay = QHBoxLayout(self.status_pill)
            st_lay.setContentsMargins(14, 5, 14, 5)
            st_lay.setSpacing(7)
            st_lay.setAlignment(Qt.AlignCenter)

            self.status_icon = QLabel()
            self.status_icon.setFixedSize(15, 15)
            self.status_icon.setAlignment(Qt.AlignCenter)
            self.status_icon.setStyleSheet("background: transparent; border: none;")

            self.status = QLabel("Ready")
            self.status.setObjectName("statusLbl")
            self.status.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            self.status.setWordWrap(False)
            self.status.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Preferred)
            self.status.setFont(self._make_font(ui["status_font_size"]))

            st_lay.addStretch(1)
            st_lay.addWidget(self.status_icon, 0, Qt.AlignVCenter)
            st_lay.addWidget(self.status, 0, Qt.AlignVCenter)
            st_lay.addStretch(1)
            root.addWidget(self.status_pill)
        else:
            self.status_pill = None
            self.status_icon = None
            self.status = None

        # --- State ---
        self._undo_stack = []
        self._history = []
        self._viewer = None
        self._busy = False
        self._recent_load_gen = 0

        self._recent_timer = QTimer(self)
        self._recent_timer.setSingleShot(True)
        self._recent_timer.timeout.connect(self._fire_recent_load)

        self._status_timer = QTimer(self)
        self._status_timer.setSingleShot(True)
        self._status_timer.timeout.connect(self._reset_status)

        self._sheetsLoaded.connect(self._on_sheets_loaded)
        self._recentLoaded.connect(self._on_recent_loaded)

        # --- Key bindings ---
        if CONFIG["behavior"]["escape_closes"]:
            QShortcut(QKeySequence(Qt.Key_Escape), self, activated=self.close)
        if CONFIG["undo"]["enabled"] and CONFIG["undo"]["shortcut"]:
            qt_u = _tk_seq_to_qt(CONFIG["undo"]["shortcut"])
            if qt_u:
                QShortcut(QKeySequence(qt_u), self, activated=self.undo_last)
        if ui["theme_toggle_shortcut"]:
            qt_t = _tk_seq_to_qt(ui["theme_toggle_shortcut"])
            if qt_t:
                QShortcut(QKeySequence(qt_t), self, activated=self.toggle_theme)
        if CONFIG["history"]["enabled"] and CONFIG["history"]["recall_shortcut"]:
            qt_h = _tk_seq_to_qt(CONFIG["history"]["recall_shortcut"])
            if qt_h:
                QShortcut(QKeySequence(qt_h), self, activated=self._recall_history)

        QShortcut(QKeySequence("Ctrl+,"), self, activated=self.open_settings)

        self._apply_theme_stylesheet()

        if ui["autofocus_textbox"]:
            QTimer.singleShot(ui["autofocus_delay_ms"], self._initial_focus)

        # --- Single instance ---
        self._focus_queue = queue.Queue()
        if listener_socket is not None:
            self._start_listener(listener_socket)
            self._focus_timer = QTimer(self)
            self._focus_timer.timeout.connect(self._poll_focus_queue)
            self._focus_timer.start(CONFIG["instance"]["focus_poll_ms"])

        if CONFIG["tabs"]["enabled"]:
            QTimer.singleShot(10, self._load_sheets_initial)
        else:
            self.current_sheet = CONFIG["file"].get("default_sheet") or None
            if CONFIG["recent_entries"]["enabled"]:
                self._schedule_recent_load(delay_ms=20)

    # ---------- HD App Icon ----------
    def _apply_hd_window_icon(self):
        try:
            ico = _BASE_DIR / "FlickerDrop.ico"
            if ico.exists():
                icon = QIcon(str(ico))
                self.setWindowIcon(icon)
                app = QApplication.instance()
                if app is not None:
                    app.setWindowIcon(icon)
        except Exception:
            pass

    # ---------- theme & styling ----------
    def _resolve_theme_mode(self, mode):
        m = str(mode or "midnight").strip().lower()
        if m == "dark":
            return "midnight"
        if m == "system":
            try:
                scheme = QApplication.instance().styleHints().colorScheme()
                return "light" if scheme == Qt.ColorScheme.Light else "midnight"
            except Exception:
                return "midnight"
        if m in DROP_THEMES:
            return m
        return "midnight"

    def _theme(self):
        return DROP_THEMES[self._theme_mode]

    def _make_font(self, size, bold=False, family=None):
        f = QFont(family or CONFIG["ui"].get("font_family") or "Segoe UI")
        f.setPixelSize(_to_int(size, 14))
        f.setBold(bold)
        return f

    def _apply_theme_stylesheet(self):
        t = self._theme()
        ui = CONFIG["ui"]
        acc = ui.get("accent_color") or t["accent"]
        add_fg = "#111827" if ui.get("accent_color") else "#ffffff"
        self.textbox._default_fg = t["text"]
        self.fmt_bar.apply_theme()

        def _tint_btn(btn, color_hex):
            if btn is None:
                return
            if hasattr(btn, "_icon_lbl") and hasattr(btn, "_icon_key"):
                pm = make_lucide_icon(btn._icon_key, color_hex, btn._icon_px).pixmap(btn._icon_px, btn._icon_px)
                btn._icon_lbl.setPixmap(pm)
            if hasattr(btn, "_text_lbl"):
                btn._text_lbl.setStyleSheet(f"color: {color_hex}; background: transparent; border: none;")

        _tint_btn(getattr(self, "add_btn", None), add_fg)
        for b in (
            getattr(self, "btn_view", None),
            getattr(self, "btn_undo", None),
            getattr(self, "btn_settings", None),
        ):
            _tint_btn(b, t["text"])

        if getattr(self, "status_pill", None) is not None:
            self.status_pill.setStyleSheet(
                f"QFrame#statusPill {{ background: {t['panel']}; "
                f"border: 1px solid {t['border']}; border-radius: 9px; }}"
            )
        if getattr(self, "status_icon", None) is not None:
            self.status_icon.setPixmap(make_lucide_icon("info", t["text_dim"], 15).pixmap(15, 15))
        if self.status is not None:
            self.status.setStyleSheet(f"color: {t['text_dim']}; background: transparent; border: none;")

        self.setStyleSheet(f"""
            QMainWindow, QWidget {{
                background: {t['bg']};
                color: {t['text']};
            }}
            QLabel#subtitleLbl {{
                color: {t['text_dim']};
                background: transparent;
            }}
            QLabel#hintLbl {{
                color: {ui.get('hint_color') or t['text_dim']};
                background: transparent;
            }}
            QFrame#statusPill {{
                background: {t['panel']};
                border: 1px solid {t['border']};
                border-radius: 9px;
            }}
            QLabel#statusLbl {{
                color: {t['text_dim']};
                background: transparent;
                border: none;
            }}
            QFrame#headerDivider {{
                background: {t['border']};
            }}
            QFrame#textboxCard {{
                background: {t['bg_alt']};
                border: 1px solid {t['border']};
                border-radius: 12px;
            }}
            QTextEdit#thoughtEditor {{
                background: {t['panel']};
                color: {t['text']};
                border: none;
                border-radius: 8px;
                padding: 6px 8px;
                selection-background-color: {t['select_bg']};
                selection-color: #ffffff;
            }}
            QPushButton#addBtn {{
                background: {acc};
                color: {add_fg};
                border: none;
                border-radius: 10px;
            }}
            QPushButton#addBtn:hover {{
                background: {t['tab_unsel_hover']};
            }}
            QPushButton#ghostBtn {{
                background: transparent;
                color: {t['text']};
                border: 1px solid {t['border']};
                border-radius: 8px;
            }}
            QPushButton#ghostBtn:hover {{
                background: {t['header_bg']};
            }}
            QToolButton#recentRefreshBtn {{
                background: transparent;
                color: {t['text_dim']};
                border: none;
                border-radius: 6px;
            }}
            QToolButton#recentRefreshBtn:hover {{
                background: {t['header_bg']};
                color: {t['text']};
            }}
            QScrollArea {{
                background: transparent;
                border: none;
            }}
            QScrollBar:vertical {{
                background: transparent;
                width: 8px;
                margin: 2px 0;
            }}
            QScrollBar::handle:vertical {{
                background: {t['border']};
                min-height: 22px;
                border-radius: 4px;
            }}
            QScrollBar::handle:vertical:hover {{
                background: {acc};
            }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical,
            QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{
                height: 0px;
                background: none;
            }}
            QScrollBar:horizontal {{
                background: transparent;
                height: 6px;
                margin: 0 2px;
            }}
            QScrollBar::handle:horizontal {{
                background: {t['border']};
                min-width: 22px;
                border-radius: 3px;
            }}
            QScrollBar::handle:horizontal:hover {{
                background: {acc};
            }}
            QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal,
            QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{
                width: 0px;
                background: none;
            }}
        """)
        self._refresh_tab_styles()

    # ---------- WYSIWYG formatting & animated auto-expand ----------
    def _on_format_action(self, action, value):
        ed = self.textbox
        if action == "bold":
            ed.toggle_bold()
        elif action == "italic":
            ed.toggle_italic()
        elif action == "underline":
            ed.toggle_underline()
        elif action == "strikethrough":
            ed.toggle_strike()
        elif action == "code":
            ed.toggle_code()
        elif action == "list_checks":
            ed.toggle_checklist()
        elif action == "text_color":
            ed.apply_text_color(value)
        elif action == "highlight":
            ed.apply_highlight(value)
        elif action == "remove_format":
            ed.clear_formatting()
        ed.setFocus()

    def _show_format_toolbar(self, editor):
        cursor = editor.textCursor()
        if not cursor.hasSelection():
            self.fmt_bar.hide()
            return
        rect = editor.cursorRect(cursor)
        gpos = editor.viewport().mapToGlobal(rect.topLeft())
        self.fmt_bar.adjustSize()
        bar_w = self.fmt_bar.width()
        bar_h = self.fmt_bar.height()
        x = max(8, gpos.x() - bar_w // 2)
        y = max(8, gpos.y() - bar_h - 8)
        self.fmt_bar.move(x, y)
        self.fmt_bar.show()
        self.fmt_bar.raise_()

    def _hide_format_toolbar(self):
        if hasattr(self, "fmt_bar") and self.fmt_bar.isVisible():
            self.fmt_bar.hide()

    def _open_editor_context_menu(self, editor, global_pos):
        t = self._theme()
        acc = CONFIG["ui"].get("accent_color") or t["accent"]
        menu = editor.createStandardContextMenu()
        menu.setStyleSheet(f"""
            QMenu {{ background:{t['panel']}; color:{t['text']}; border:1px solid {t['border']}; padding:6px; border-radius:10px; }}
            QMenu::item {{ padding:6px 18px; border-radius:6px; }}
            QMenu::item:selected {{ background:{t['select_bg']}; color:#ffffff; }}
            QMenu::separator {{ height:1px; background:{t['border']}; margin:4px 8px; }}
        """)

        strip = QWidget(menu)
        lay = QHBoxLayout(strip)
        lay.setContentsMargins(6, 4, 6, 4)
        lay.setSpacing(3)
        for key, tip in [
            ("bold", "Bold (Ctrl+B)"),
            ("italic", "Italic (Ctrl+I)"),
            ("underline", "Underline (Ctrl+U)"),
            ("strikethrough", "Strikethrough (Ctrl+Shift+X)"),
            ("code", "Inline Code (Ctrl+E)"),
            ("list_checks", "Toggle Checklist (Ctrl+Shift+L)"),
            ("highlighter", "Toggle Highlight (Ctrl+Shift+H)"),
            ("remove_format", "Clear Formatting"),
        ]:
            b = QToolButton(strip)
            b.setToolTip(tip)
            b.setCursor(Qt.PointingHandCursor)
            b.setFixedSize(26, 26)
            b.setIcon(make_lucide_icon(key, t["text"], 14))
            b.setStyleSheet(
                f"QToolButton {{ background:transparent; border:1px solid transparent; border-radius:7px; }}"
                f"QToolButton:hover {{ background:{t['header_bg']}; border-color:{acc}; }}"
            )
            if key == "highlighter":
                b.clicked.connect(lambda checked=False, m=menu: (m.close(), editor.toggle_highlight_default()))
            else:
                b.clicked.connect(lambda checked=False, k=key, m=menu: (m.close(), self._on_format_action(k, None)))
            lay.addWidget(b)

        wa = QWidgetAction(menu)
        wa.setDefaultWidget(strip)
        first = menu.actions()[0] if menu.actions() else None
        if first:
            menu.insertAction(first, wa)
            menu.insertSeparator(first)
        else:
            menu.addAction(wa)
        menu.exec(global_pos)

    def _on_editor_content_changed(self, editor):
        doc_h = int(editor.document().size().height()) + 16
        target_h = max(self._min_textbox_h, min(self._max_textbox_h, doc_h))
        if target_h > self._min_textbox_h:
            editor.setVerticalScrollBarPolicy(
                Qt.ScrollBarAsNeeded if doc_h > self._max_textbox_h else Qt.ScrollBarAlwaysOff
            )
        else:
            editor.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)

        cur_h = editor.height()
        if abs(target_h - cur_h) > 1:
            self._height_anim.stop()
            self._height_anim.setStartValue(cur_h)
            self._height_anim.setEndValue(target_h)
            self._height_anim.start()

    def _apply_animated_box_height(self, val):
        h = int(val)
        delta = h - self._min_textbox_h
        self.textbox.setFixedHeight(h)
        self.setFixedHeight(self._base_window_height + delta)

    # ---------- lifecycle ----------
    def closeEvent(self, event):
        self.fmt_bar.hide()
        super().closeEvent(event)

    def _on_close(self):
        self.close()

    # ---------- window geometry ----------
    def _apply_window_geometry(self):
        ui = CONFIG["ui"]
        w_cfg = CONFIG["window"]
        w, h = 780, 660
        try:
            parts = ui["window_size"].lower().split("x")
            w, h = _to_int(parts[0], 780), _to_int(parts[1], 660)
        except Exception:
            pass
        self._base_window_height = h
        self.setFixedSize(w, h)

        if not w_cfg["remember_position"]:
            if w_cfg["center_on_screen"]:
                screen = QApplication.primaryScreen()
                if screen:
                    geo = screen.availableGeometry()
                    x = geo.x() + max(0, (geo.width() - w) // 2)
                    y = geo.y() + max(0, (geo.height() - h) // 3)
                    self.move(x, y)
            return

        pf = w_cfg["position_file"]
        if pf is None:
            base = os.getenv("LOCALAPPDATA") or str(Path.home())
            pf = str(Path(base) / "ThoughtsBuilder" / "pos.json")
        self._pos_file = pf
        try:
            with open(pf, "r", encoding="utf-8") as f:
                pos = json.load(f)
            self.move(_to_int(pos.get("x")), _to_int(pos.get("y")))
        except Exception:
            pass

    def moveEvent(self, event):
        super().moveEvent(event)
        if self._pos_file:
            try:
                Path(self._pos_file).parent.mkdir(parents=True, exist_ok=True)
                with open(self._pos_file, "w", encoding="utf-8") as f:
                    json.dump({"x": self.x(), "y": self.y()}, f)
            except Exception:
                pass

    # ---------- theme & settings ----------
    def toggle_theme(self):
        self._theme_mode = "light" if self._theme_mode != "light" else "midnight"
        CONFIG["ui"]["appearance"] = self._theme_mode
        _save_drop_settings()
        self._apply_theme_stylesheet()
        if self.recent_widget is not None:
            self._reload_recent()

    def open_settings(self):
        dlg = DropSettingsDialog(self, self._theme)
        if dlg.exec() != QDialog.Accepted:
            return
        if getattr(dlg, "_reset_requested", False):
            CONFIG.clear()
            CONFIG.update(_copy.deepcopy(_DEFAULT_CONFIG_SNAPSHOT))
            try:
                if _DROP_CONFIG_FILE.exists():
                    _DROP_CONFIG_FILE.unlink()
            except Exception:
                pass
        else:
            dlg.apply_to_config()
            _save_drop_settings()

        ui = CONFIG["ui"]
        self._theme_mode = self._resolve_theme_mode(ui["appearance"])
        f_name = Path(CONFIG["file"]["path"]).name
        self.setWindowTitle(f"{ui['window_title']} — {f_name}")
        self.header_lbl.setText(ui["header_text"])
        self.subtitle_lbl.setText(ui["subtitle_text"])
        clean_save_lbl = re.sub(r'^[^\w\s]+\s*', '', str(ui["button_text"] or "")).strip() or str(ui["button_text"] or "")
        if hasattr(self.add_btn, "_text_lbl"):
            self.add_btn._text_lbl.setText(clean_save_lbl)
        else:
            self.add_btn.setText(clean_save_lbl)

        self._min_textbox_h = ui["textbox_height"]
        self._max_textbox_h = max(self._min_textbox_h + 180, 320)
        self.textbox.setFont(self._make_font(ui["textbox_font_size"], family=ui["font_family"]))
        self.textbox.setFixedHeight(self._min_textbox_h)

        if self.hint is not None:
            self.hint.setVisible(bool(ui.get("show_hint_bar", True)))
        if getattr(self, "status_pill", None) is not None:
            self.status_pill.setVisible(bool(ui.get("show_status_bar", True)))

        self.setWindowFlag(Qt.WindowStaysOnTopHint, bool(ui.get("always_on_top", False)))
        self.show()

        self._apply_theme_stylesheet()
        self.tab_scroll.setVisible(bool(CONFIG["tabs"].get("enabled", True)))
        if CONFIG["tabs"].get("enabled", True):
            self._load_sheets_initial()

        if self.recent_widget is not None:
            rc_on = bool(CONFIG["recent_entries"].get("enabled", True))
            self.recent_widget.setVisible(rc_on)
            rc_h = _to_int(CONFIG["recent_entries"].get("height"), 120)
            self.recent_widget.scroll.setFixedHeight(rc_h)
            self.recent_widget.setFixedHeight(28 + rc_h)
            if rc_on:
                self._reload_recent()

        self._notify("⚙  Settings saved & applied.", "success")

    # ---------- focus ----------
    def _initial_focus(self):
        try:
            self.showNormal()
            self.raise_()
            self.activateWindow()
            self.textbox.setFocus()
            cursor = self.textbox.textCursor()
            if CONFIG["ui"]["select_all_on_focus"]:
                cursor.select(QTextCursor.Document)
            else:
                cursor.movePosition(QTextCursor.End)
            self.textbox.setTextCursor(cursor)
        except Exception:
            pass

    # ---------- single instance ----------
    def _start_listener(self, sock):
        def loop():
            while True:
                try:
                    conn, _ = sock.accept()
                except BlockingIOError:
                    threading.Event().wait(0.15); continue
                except OSError:
                    break
                try:
                    with conn:
                        conn.settimeout(0.5)
                        try: conn.recv(32)
                        except Exception: pass
                        self._focus_queue.put(True)
                except Exception:
                    pass
        threading.Thread(target=loop, daemon=True).start()

    def _poll_focus_queue(self):
        try:
            while True:
                self._focus_queue.get_nowait()
                self._bring_to_front()
        except queue.Empty:
            pass
        self.after(CONFIG["instance"]["focus_poll_ms"], self._poll_focus_queue)

    def _bring_to_front(self):
        try:
            self.deiconify(); self.lift()
            self.attributes("-topmost", True)
            self.after(180, lambda: self.attributes(
                "-topmost", CONFIG["ui"]["always_on_top"]
            ))
            self.focus_force()
            if CONFIG["ui"]["autofocus_textbox"]:
                self.after(50, lambda: self.textbox.focus_force())
        except Exception:
            pass

    # ---------- notifications ----------
    def _notify(self, text, kind="info"):
        n = CONFIG["notifications"]
        t = self._theme()
        clean_text = re.sub(r'^[^\w\s]+\s*', '', str(text or "")).strip() or str(text or "")
        is_light = (self._theme_mode == "light")
        color = {
            "success": "#16a34a" if is_light else "#4ade80",
            "error":   "#dc2626" if is_light else "#f87171",
            "warning": "#d97706" if is_light else "#fbbf24",
            "info":    t["text_dim"],
        }.get(kind, t["text_dim"])
        icon_name = {
            "success": "check_circle",
            "error":   "alert_circle",
            "warning": "alert_triangle",
            "info":    "info",
        }.get(kind, "info")

        if getattr(self, "status_pill", None) is not None:
            self.status_pill.setStyleSheet(
                f"QFrame#statusPill {{ background: {t['panel']}; "
                f"border: 1px solid {t['border']}; border-radius: 9px; }}"
            )
        if getattr(self, "status_icon", None) is not None:
            self.status_icon.setPixmap(make_lucide_icon(icon_name, color, 15).pixmap(15, 15))
        if self.status is not None:
            self.status.setText(clean_text)
            self.status.setStyleSheet(f"color: {color}; background: transparent; border: none;")

        if n["use_popups"]:
            if kind == "error" and n["popup_on_error"]:
                QMessageBox.critical(self, "Error", clean_text)
            elif kind == "success" and n["popup_on_success"]:
                QMessageBox.information(self, "Success", clean_text)

        if kind in ("success", "error", "warning"):
            _play_sound(kind)

        self._status_timer.stop()
        delay = n.get("auto_clear_status_ms", 0)
        if delay > 0 and kind != "error" and clean_text != "Ready":
            self._status_timer.start(delay)

    def _reset_status(self):
        t = self._theme()
        if getattr(self, "status_pill", None) is not None:
            self.status_pill.setStyleSheet(
                f"QFrame#statusPill {{ background: {t['panel']}; "
                f"border: 1px solid {t['border']}; border-radius: 9px; }}"
            )
        if getattr(self, "status_icon", None) is not None:
            self.status_icon.setPixmap(make_lucide_icon("info", t["text_dim"], 15).pixmap(15, 15))
        if self.status is not None:
            self.status.setText("Ready")
            self.status.setStyleSheet(f"color: {t['text_dim']}; background: transparent; border: none;")

    def _maybe_auto_close(self, error=False):
        b = CONFIG["behavior"]
        if not b["auto_close_enabled"]:
            return
        if error and not b["auto_close_on_error"]:
            return
        self.after(b["auto_close_delay_ms"], self._on_close)

    # ---------- hint bar ----------
    def _on_text_modified(self, event=None):
        try:
            if self.textbox.edit_modified():
                self.textbox.edit_modified(False)
        except Exception:
            pass
        self._update_hint()

    def _update_hint(self):
        if self.hint is None:
            return
        raw = self.textbox.get("1.0", "end")
        if raw.endswith("\n"):
            raw = raw[:-1]
        if not raw.strip():
            self.hint.configure(text="")
            return
        n_chars = len(raw)
        n_lines = raw.count("\n") + 1
        self.hint.configure(
            text=f"{n_lines} line{'s' if n_lines != 1 else ''}  •  {n_chars} chars"
        )

    # ---------- history ----------
    def _recall_history(self):
        if not CONFIG["history"]["enabled"]:
            return
        if not self._history:
            self._notify("↺  No history yet.", "info"); return
        last = self._history[-1]
        self.textbox.delete("1.0", "end")
        self.textbox.insert("1.0", last)
        self._notify("↺  Recalled last entry.", "info")

    # ---------- recent entries ----------
    def _reload_recent(self):
        """Refresh button handler — force immediate reload."""
        if self.recent_widget is not None:
            self.recent_widget.set_loading()
            self._load_recent_async()

    def _on_recent_copy(self, text):
        """Called by RecentEntriesWidget after copying to clipboard."""
        preview = text.replace("\n", " ").strip()
        if len(preview) > 60:
            preview = preview[:57] + "…"
        self._notify(f"📋  Copied:  {preview}", "success")

    def _schedule_recent_load(self, delay_ms=60):
        if self.recent_widget is None:
            return
        self._recent_timer.start(delay_ms)

    def _fire_recent_load(self):
        self._load_recent_async()

    def _load_recent_async(self):
        if self.recent_widget is None:
            return
        if not self.current_sheet:
            self.recent_widget.set_entries([])
            return

        self._recent_load_gen += 1
        my_gen = self._recent_load_gen
        sheet_name = self.current_sheet
        try:
            rows = self._read_recent(sheet_name)
            self._on_recent_loaded(rows, None, my_gen)
        except Exception as e:
            self._on_recent_loaded(None, str(e), my_gen)

    def _read_recent(self, sheet_name):
        fcfg = CONFIG["file"]
        path = fcfg["path"]
        if not Path(path).exists():
            return []
        count = _to_int(CONFIG["recent_entries"]["count"], 3)
        if count <= 0:
            return []

        wb = None
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            if sheet_name not in wb.sheetnames:
                return []
            ws = wb[sheet_name]
            c_idx = column_index_from_string(fcfg["index_column"]) - 1
            c_ent = column_index_from_string(fcfg["entry_column"]) - 1
            c_ts = column_index_from_string(fcfg["timestamp_column"]) - 1
            max_col = max(c_idx, c_ent, c_ts) + 1

            tail = []
            for r_num, row_vals in enumerate(
                ws.iter_rows(min_row=1, max_col=max_col, values_only=True), start=1
            ):
                idx_v = row_vals[c_idx] if c_idx < len(row_vals) else None
                ent_v = row_vals[c_ent] if c_ent < len(row_vals) else None
                ts_v = row_vals[c_ts] if c_ts < len(row_vals) else None
                if r_num == 1 and isinstance(idx_v, str) and not idx_v.strip().isdigit():
                    continue
                if idx_v is not None or ent_v is not None:
                    tail.append((idx_v, ent_v, ts_v))
                    if len(tail) > count:
                        tail.pop(0)
            return tail
        except Exception:
            return []
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    def _on_recent_loaded(self, rows, error, gen=None):
        if self.recent_widget is None:
            return
        # Discard stale results — user has switched sheets since we fired.
        if gen is not None and gen != self._recent_load_gen:
            return
        if error:
            msg = str(error)
            low = msg.lower()
            if (
                "remote procedure call" in low
                or "0x800706be" in low
                or "call was rejected" in low
            ):
                # Transient COM error — retry after a short delay.
                self._schedule_recent_load(delay_ms=400)
                return
            self.recent_widget.set_error(msg)
        else:
            self.recent_widget.set_entries(rows or [])

    # ---------- sheets / tabs ----------
    def _fast_sheet_names(self):
        path = CONFIG["file"]["path"]
        if not Path(path).exists():
            return []
        wb = None
        try:
            wb = openpyxl.load_workbook(path, read_only=True)
            return list(wb.sheetnames)
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    def _load_sheets_initial(self):
        try:
            names = self._fast_sheet_names()
            self._on_sheets_loaded(names, None)
        except Exception:
            self._load_sheets_async()

    def _load_sheets_async(self):
        def worker():
            try:
                names = self._fast_sheet_names()
                self._sheetsLoaded.emit(names, None)
            except Exception as e:
                self._sheetsLoaded.emit(None, str(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_sheets_loaded(self, names, error):
        if error:
            self._notify(f"❌  Could not load sheets: {error}", "error")
            return
        self.sheet_names = list(names)
        self._build_tab_strip()

        template = CONFIG["file"]["template_sheet"]
        hide_tpl = CONFIG["tabs"]["hide_template"]
        default_cfg = CONFIG["file"]["default_sheet"]

        choice = None
        if default_cfg and default_cfg in self.sheet_names:
            choice = default_cfg
        else:
            for n in self.sheet_names:
                if hide_tpl and n == template:
                    continue
                choice = n
                break
            if choice is None and self.sheet_names:
                choice = self.sheet_names[0]

        self.current_sheet = choice
        self._refresh_tab_styles()
        if self.recent_widget is not None and CONFIG["recent_entries"]["enabled"]:
            self.recent_widget.title_lbl.setText(CONFIG["recent_entries"].get("label_text", "Recent"))
            self._load_recent_async()

    def _build_tab_strip(self):
        while self.tab_lay.count() > 1:
            item = self.tab_lay.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()
        self.tab_buttons.clear()

        tabs = CONFIG["tabs"]
        template = CONFIG["file"]["template_sheet"]

        for name in self.sheet_names:
            if tabs["hide_template"] and name == template:
                continue
            btn = QPushButton(name)
            btn.setCursor(Qt.PointingHandCursor)
            btn.setFixedHeight(tabs["tab_height"])
            btn.setFont(self._make_font(tabs["tab_font_size"]))
            if tabs["tab_width"] > 0:
                btn.setFixedWidth(tabs["tab_width"])
            btn.clicked.connect(lambda checked=False, n=name: self._select_sheet(n))
            self.tab_lay.insertWidget(self.tab_lay.count() - 1, btn)
            self.tab_buttons[name] = btn

        if tabs["show_add_button"]:
            add_btn = QPushButton(tabs["add_button_text"])
            add_btn.setCursor(Qt.PointingHandCursor)
            add_btn.setFixedSize(tabs["add_button_width"], tabs["tab_height"])
            add_btn.setFont(self._make_font(tabs["tab_font_size"], bold=True))
            t = self._theme()
            rad = tabs["tab_corner_radius"]
            add_btn.setStyleSheet(
                f"QPushButton {{ background:{t['tab_unsel']}; color:#ffffff; border:none; border-radius:{rad}px; }}"
                f"QPushButton:hover {{ background:{t['tab_unsel_hover']}; }}"
            )
            add_btn.clicked.connect(self.add_sheet)
            self.tab_lay.insertWidget(self.tab_lay.count() - 1, add_btn)

        self._refresh_tab_styles()

    def _pick_theme_color(self, val, fallback):
        if isinstance(val, (list, tuple)) and len(val) >= 2:
            return val[0] if self._theme_mode == "light" else val[1]
        if isinstance(val, str) and val.strip():
            return val.strip()
        return fallback

    def _refresh_tab_styles(self):
        tabs = CONFIG["tabs"]
        t = self._theme()
        acc = CONFIG["ui"].get("accent_color") or t["accent"]
        rad = tabs["tab_corner_radius"]
        pad_rule = "" if tabs["tab_width"] > 0 else "padding: 0 12px;"
        sel = t["tab_sel"]
        unsel = t["tab_unsel"]
        unsel_hover = t["tab_unsel_hover"]
        sel_fg = "#ffffff" if self._theme_mode != "light" else "#ffffff"
        unsel_fg = "#ffffff" if self._theme_mode != "light" else "#ffffff"

        if hasattr(self, "tab_container"):
            self.tab_container.setStyleSheet("background: transparent;")

        for name, btn in self.tab_buttons.items():
            if name == self.current_sheet:
                btn.setStyleSheet(
                    f"QPushButton {{ background:{sel}; color:{sel_fg}; border:1px solid {acc}; "
                    f"border-radius:{rad}px; font-weight:600; {pad_rule} }}"
                    f"QPushButton:hover {{ background:{sel}; }}"
                )
            else:
                btn.setStyleSheet(
                    f"QPushButton {{ background:{unsel}; color:{unsel_fg}; border:1px solid transparent; "
                    f"border-radius:{rad}px; {pad_rule} }}"
                    f"QPushButton:hover {{ background:{unsel_hover}; }}"
                )

        if hasattr(self, "tab_lay"):
            for i in range(self.tab_lay.count()):
                w = self.tab_lay.itemAt(i).widget()
                if isinstance(w, QPushButton) and w not in self.tab_buttons.values():
                    w.setStyleSheet(
                        f"QPushButton {{ background:{unsel}; color:{unsel_fg}; border:1px solid transparent; "
                        f"border-radius:{rad}px; }}"
                        f"QPushButton:hover {{ background:{unsel_hover}; }}"
                    )

    def _select_sheet(self, name):
        self.current_sheet = name
        self._refresh_tab_styles()
        self._notify(f"Sheet: {name}", "info")
        if self.recent_widget is not None and CONFIG["recent_entries"]["enabled"]:
            self.recent_widget.title_lbl.setText(CONFIG["recent_entries"].get("label_text", "Recent"))
            self._load_recent_async()

    def add_sheet(self):
        if self._busy:
            self._notify("⏳  Busy — please wait…", "info"); return

        tabs = CONFIG["tabs"]
        name, ok = QInputDialog.getText(
            self,
            tabs["new_sheet_dialog_title"],
            tabs["new_sheet_dialog_text"],
        )
        if not ok or not name:
            return
        name = name.strip()
        if not name:
            return

        invalid = set(r'\/?*[]:')
        if any(ch in invalid for ch in name):
            self._notify("❌  Sheet name contains invalid characters.", "error"); return
        if len(name) > 31:
            self._notify("❌  Sheet name too long (max 31 characters).", "error"); return

        path = CONFIG["file"]["path"]
        template = CONFIG["file"]["template_sheet"]

        self._busy = True
        self._notify(f"⏳  Creating sheet '{name}'…", "info")
        QApplication.processEvents()
        try:
            wb = openpyxl.load_workbook(path)
            if name in wb.sheetnames:
                raise ValueError(f"Sheet '{name}' already exists.")

            ws = wb.create_sheet(name)
            if template in wb.sheetnames:
                tpl = wb[template]
                for col in range(1, tpl.max_column + 1):
                    ws.cell(row=1, column=col).value = tpl.cell(row=1, column=col).value

            wb.save(path)
            wb.close()
            self._notify(f"✅  Sheet '{name}' created.", "success")
            self._load_sheets_async()
            QTimer.singleShot(450, lambda n=name: self._select_sheet(n))
        except Exception as e:
            self._notify(f"❌  {e}", "error")
        finally:
            self._busy = False

    # ---------- open Excel ----------
    def open_excel(self):
        path = CONFIG["file"]["path"]
        if not Path(path).exists():
            self._notify(f"❌  File not found: {path}", "error"); return
        try:
            # Give the current sheet a chance to be selected
            if (CONFIG["open_excel"]["activate_current_sheet"]
                    and self.current_sheet):
                try:
                    def do(wb):
                        names = [s.name for s in wb.sheets]
                        if self.current_sheet in names:
                            wb.sheets[self.current_sheet].activate()
                    # Sheet activation is a future hook — not currently
                    # wired up. The workbook is opened via the OS handler.
                except Exception:
                    pass

            if os.name == "nt":
                os.startfile(path)   # opens with default app (Excel)
            else:
                import subprocess
                opener = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.Popen([opener, path])

            self._notify(
                "📂  Excel opened — close it before adding again.",
                "info",
            )
        except Exception as e:
            self._notify(f"❌  Could not open Excel: {e}", "error")

    # ---------- view entries ----------
    def view_entries(self):
        cfg = CONFIG["view_entries"]
        target = cfg.get("target", "internal")

        if target == "external":
            self._open_external_viewer(cfg)
            return

        # internal (existing behavior)
        if self._viewer is not None and self._viewer.isVisible():
            self._viewer.raise_()
            self._viewer.activateWindow()
            self._viewer.refresh()
            return
        if not self.current_sheet:
            self._notify("⚠  No sheet selected.", "warning"); return
        self._viewer = EntriesViewer(self, self.current_sheet, self._theme)
        self._viewer.show()

    def _open_external_viewer(self, cfg):
        path = cfg.get("external_path")
        if not path:
            path = str(Path(__file__).with_name("FlickerView.exe"))
        if not Path(path).exists():
            self._notify(f"❌  External viewer not found: {path}", "error")
            return
        try:
            import subprocess
            if path.lower().endswith(".exe"):
                cmd = [path]
                flags = 0
            else:
                exe = sys.executable
                if os.name == "nt":
                    cand = str(Path(exe).with_name("pythonw.exe"))
                    if Path(cand).exists():
                        exe = cand
                cmd = [exe, path]
                flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) \
                    if os.name == "nt" else 0
            proc = subprocess.Popen(cmd, creationflags=flags)

            if cfg.get("external_wait"):
                proc.wait()
                self._notify("📋  Viewer closed.", "info")
            else:
                self._notify("📋  Opened external viewer.", "info")
        except Exception as e:
            self._notify(f"❌  Could not launch viewer: {e}", "error")

    # ---------- undo ----------
    def undo_last(self):
        if not CONFIG["undo"]["enabled"]:
            return
        if self._busy:
            self._notify("⏳  Busy — please wait…", "info"); return
        if not self._undo_stack:
            self._notify("↩  Nothing to undo.", "info"); return

        item = self._undo_stack[-1]
        sheet_name = item["sheet"]
        row = item["row"]
        fcfg = CONFIG["file"]

        self._busy = True
        try:
            wb = openpyxl.load_workbook(fcfg["path"])
            if sheet_name not in wb.sheetnames:
                raise ValueError(f"Sheet '{sheet_name}' no longer exists.")
            ws = wb[sheet_name]
            for col in (fcfg["index_column"], fcfg["entry_column"], fcfg["timestamp_column"]):
                ws[f"{col}{row}"].value = None
            wb.save(fcfg["path"])
            wb.close()
            self._undo_stack.pop()
            if CONFIG["recent_entries"]["enabled"]:
                self._schedule_recent_load(delay_ms=80)
            self._notify(
                f"↩  Undid entry from '{sheet_name}' (row {row}).", "info"
            )
        except Exception as e:
            self._notify(f"❌  Undo failed: {e}", "error")
        finally:
            self._busy = False

    # ---------- main logic ----------
    def add_values(self):
        if self._busy:
            self._notify("⏳  Busy — please wait…", "info"); return

        plain_check = self.textbox.toPlainText()
        raw = html_to_md(self.textbox.document(), default_fg=self._theme()["text"])

        ins = CONFIG["insert"]
        if ins["trim_whitespace"]:
            raw = raw.strip()

        if (not plain_check.strip()) or (ins["skip_empty"] and not raw.strip()):
            self._notify("⚠  Nothing to add.", "warning"); return

        if not self.current_sheet:
            self._notify("❌  No sheet selected.", "error"); return

        beh = CONFIG["behavior"]
        if beh.get("confirm_large_inserts"):
            thresh = _to_int(beh.get("large_insert_threshold", 100), 100)
            if len(raw) > thresh:
                ans = QMessageBox.question(
                    self,
                    "Confirm Large Entry",
                    f"Entry is {len(raw)} characters (threshold: {thresh}). Save anyway?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )
                if ans != QMessageBox.Yes:
                    self._notify("⚠  Insert cancelled.", "warning"); return

        # Transform
        t = CONFIG["transform"]
        if any((t.get("case") and t["case"] != "none", t.get("prefix"),
                t.get("suffix"), t.get("trim_chars"), t.get("max_length"))):
            raw = _transform(raw)

        fcfg = CONFIG["file"]
        safety = CONFIG["safe_edit"]
        path = fcfg["path"]

        if not Path(path).exists():
            self._notify(f"❌  File not found: {path}", "error")
            self._maybe_auto_close(error=True); return

        if safety["refuse_if_locked"] and safety.get("check_file_lock", True):
            if _is_file_locked_by_excel(path):
                self._notify(
                    "❌  File is locked. Close Excel (or restart the app).",
                    "error",
                )
                self._maybe_auto_close(error=True); return

        # Work-on-copy
        working_path = path
        if safety["work_on_copy"]:
            try:
                src = Path(path)
                work = src.with_name(f"{src.stem}{safety['copy_suffix']}{src.suffix}")
                shutil.copy2(path, work)
                working_path = str(work)
            except Exception as e:
                self._notify(f"❌  Copy failed: {e}", "error")
                self._maybe_auto_close(error=True); return

        # Backup
        if CONFIG["backup"]["enabled"]:
            try:
                b = Path(path)
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                bdir = CONFIG["backup"]["backup_dir"]
                target_dir = Path(bdir) if bdir else b.parent
                target_dir.mkdir(parents=True, exist_ok=True)
                bk = target_dir / f"{b.stem}_{ts}{b.suffix}"
                shutil.copy2(path, bk)
                keep = _to_int(CONFIG["backup"]["keep_last_n"], 20)
                pattern = f"{b.stem}_*{b.suffix}"
                olds = sorted(target_dir.glob(pattern),
                              key=lambda x: x.stat().st_mtime, reverse=True)
                for old in olds[keep:]:
                    try: old.unlink()
                    except Exception: pass
            except Exception as e:
                _log(f"backup failed: {e}")

        sheet_name = self.current_sheet
        ts_str = datetime.now().strftime(ins["timestamp_format"])
        idx_col = fcfg["index_column"]
        ent_col = fcfg["entry_column"]
        ts_col  = fcfg["timestamp_column"]
        result = {"row": 0}

        def do():
            wb = openpyxl.load_workbook(working_path)
            if sheet_name not in wb.sheetnames:
                raise ValueError(f"Sheet '{sheet_name}' not found.")
            ws = wb[sheet_name]

            last = _find_last_row(ws, idx_col)
            next_row = last + 1
            result["row"] = next_row

            ws[f"{idx_col}{next_row}"].value = next_row
            
            entry_cell = ws[f"{ent_col}{next_row}"]
            if isinstance(raw, str) and raw[:1] in ("=", "+", "-", "@"):
                entry_cell.number_format = "@"
                entry_cell.data_type = "s"
            entry_cell.value = raw
                
            if ins["add_timestamp"]:
                ws[f"{ts_col}{next_row}"].value = ts_str

            if ins["mark_cells"]:
                fill = PatternFill(
                    fill_type="solid",
                    start_color=ins["mark_color"],
                    end_color=ins["mark_color"],
                )
                for c in (idx_col, ent_col, ts_col):
                    try:
                        ws[f"{c}{next_row}"].fill = fill
                    except Exception:
                        pass

            if not safety["dry_run"]:
                wb.save(working_path)
            wb.close()

        textbox_snapshot = self.textbox.toPlainText()

        self._busy = True
        self.add_btn.setEnabled(False)
        self._notify("⏳  Saving…", "info")
        QApplication.processEvents()
        try:
            do()
        except Exception as e:
            self._notify(f"❌  Excel error: {e}", "error")
            _log(traceback.format_exc())
            self._maybe_auto_close(error=True); return
        finally:
            self._busy = False
            self.add_btn.setEnabled(True)

        next_row = result["row"]

        # Work-on-copy swap
        if safety["work_on_copy"] and not safety["dry_run"] and working_path != path:
            ok = True
            if safety["copy_verify"]:
                try:
                    wb_chk = openpyxl.load_workbook(working_path, read_only=True)
                    wb_chk.close()
                except Exception as e:
                    ok = False
                    _log(f"copy verify failed: {e}")
            if ok:
                try:
                    shutil.copy2(working_path, path)
                except Exception as e:
                    self._notify(f"❌  Swap failed: {e}", "error")
                    self._maybe_auto_close(error=True); return
            try:
                os.remove(working_path)
            except Exception:
                pass

        # Verify
        if (safety["verify_after_save"] and not safety["dry_run"] and next_row > 0):
            try:
                wb_v = openpyxl.load_workbook(path, data_only=True)
                ws_v = wb_v[sheet_name]
                v = ws_v[f"{ent_col}{next_row}"].value
                wb_v.close()
                if v is None or str(v).strip() == "":
                    self._notify(
                        "⚠  Saved but verification could not find the value.",
                        "warning",
                    )
            except Exception as e:
                _log(f"verify failed: {e}")

        # Undo / history
        if CONFIG["undo"]["enabled"] and not safety["dry_run"] and next_row > 0:
            self._undo_stack.append({"sheet": sheet_name, "row": next_row})
            if len(self._undo_stack) > _to_int(CONFIG["undo"]["stack_size"], 50):
                self._undo_stack.pop(0)

        if CONFIG["history"]["enabled"]:
            self._history.append(raw)
            if len(self._history) > _to_int(CONFIG["history"]["size"], 10):
                self._history.pop(0)

        # UI update
        if beh["clear_after_add"]:
            current = self.textbox.toPlainText()
            if current == textbox_snapshot:
                self.textbox.clear()
                self.textbox.clear_formatting()
        if beh["refocus_after_add"]:
            self.textbox.setFocus()
            try:
                cursor = self.textbox.textCursor()
                if beh.get("cursor_to_start_after_add", True):
                    cursor.movePosition(QTextCursor.Start)
                else:
                    cursor.movePosition(QTextCursor.End)
                self.textbox.setTextCursor(cursor)
            except Exception:
                pass
        if self.hint is not None:
            self.hint.setText("")

        # Refresh recent entries strip so the new entry appears immediately
        if CONFIG["recent_entries"]["enabled"] and not safety["dry_run"]:
            self._schedule_recent_load(delay_ms=80)

        prefix = "🧪 [DRY RUN] " if safety["dry_run"] else "✅  "
        msg = f"{prefix}Added 1 entry to '{sheet_name}' at row {next_row}."
        self._notify(msg, "success")
        _log(msg)
        self._maybe_auto_close(error=False)


# ============================================================
#  ENTRY POINT
# ============================================================
if __name__ == "__main__":
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "FlickerDrop.QuickCapture.1"
            )
        except Exception:
            pass

    inst = CONFIG["instance"]
    listener = None
    if inst["single_instance"]:
        listener = _acquire_listener(inst["port"])
        if listener is None:
            _ping_existing(inst["port"])
            sys.exit(0)

    qt_app = QApplication(sys.argv)
    qt_app.setApplicationName("FlickerDrop")
    try:
        ico = _BASE_DIR / "FlickerDrop.ico"
        if ico.exists():
            qt_app.setWindowIcon(QIcon(str(ico)))
    except Exception:
        pass
    app = ThoughtsApp(listener_socket=listener)
    app.show()
    try:
        sys.exit(qt_app.exec())
    finally:
        if listener is not None:
            try: listener.close()
            except Exception: pass