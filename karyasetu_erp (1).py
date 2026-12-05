#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
KARYASETU — Enterprise ERP, POS, Repair Workshop & Online Services Suite
Tagline: "Your Business, Connected. Your Work, Simplified."
Version: 2.0.0 Enterprise (Offline Multi-Store SQLite Edition)
================================================================================
Requirements:
    pip install PySide6 reportlab openpyxl pillow matplotlib pypdf
Optional:
    pip install qrcode python-barcode SpeechRecognition pyttsx3

Run:
    python karyasetu_erp.py
================================================================================
"""

from __future__ import annotations

import base64
import csv
import datetime
import hashlib
import hmac
import json
import math
import os
import platform
import random
import re
import secrets
import shutil
import sqlite3
import subprocess
import sys
import traceback
import urllib.parse
import webbrowser
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# ---------------------------------------------------------------------------
# PySide6 Core UI Imports
# ---------------------------------------------------------------------------
try:
    from PySide6.QtCore import (
        QEasingCurve,
        QDate,
        QPoint,
        QPointF,
        QPropertyAnimation,
        QRect,
        QRectF,
        QSize,
        Qt,
        QTime,
        QTimer,
        QUrl,
        Signal,
    )
    from PySide6.QtGui import (
        QAction,
        QBrush,
        QColor,
        QCursor,
        QFont,
        QFontMetrics,
        QIcon,
        QKeySequence,
        QLinearGradient,
        QPainter,
        QPainterPath,
        QPen,
        QPixmap,
        QRadialGradient,
        QShortcut,
    )
    from PySide6.QtWidgets import (
        QAbstractItemView,
        QApplication,
        QCheckBox,
        QComboBox,
        QDateEdit,
        QDialog,
        QDialogButtonBox,
        QDoubleSpinBox,
        QFileDialog,
        QFormLayout,
        QFrame,
        QGraphicsDropShadowEffect,
        QGridLayout,
        QGroupBox,
        QHBoxLayout,
        QHeaderView,
        QInputDialog,
        QLabel,
        QLineEdit,
        QListWidget,
        QListWidgetItem,
        QMainWindow,
        QMenu,
        QMessageBox,
        QPlainTextEdit,
        QProgressBar,
        QPushButton,
        QRadioButton,
        QScrollArea,
        QSizePolicy,
        QSpinBox,
        QSplitter,
        QStackedWidget,
        QStatusBar,
        QTableWidget,
        QTableWidgetItem,
        QTabWidget,
        QTextEdit,
        QTimeEdit,
        QToolButton,
        QVBoxLayout,
        QWidget,
    )
    PYSIDE6_AVAILABLE = True
except ImportError:
    PYSIDE6_AVAILABLE = False

# ---------------------------------------------------------------------------
# Optional Ecosystem Imports (Graceful Fallbacks)
# ---------------------------------------------------------------------------
try:
    from reportlab.lib import colors as rl_colors
    from reportlab.lib.pagesizes import A4, mm
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import inch
    from reportlab.platypus import (
        Image as RLImage,
        Paragraph,
        SimpleDocTemplate,
        Spacer,
        Table as RLTable,
        TableStyle,
    )
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False

try:
    import openpyxl
    from openpyxl.styles import Alignment as XLAlignment
    from openpyxl.styles import Font as XLFont
    from openpyxl.styles import PatternFill as XLPatternFill
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

try:
    from PIL import Image as PILImage
    from PIL import ImageDraw as PILImageDraw
    from PIL import ImageFont as PILImageFont
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

try:
    import qrcode as qrcode_lib
    QRCODE_AVAILABLE = True
except ImportError:
    QRCODE_AVAILABLE = False

try:
    import pypdf
    PYPDF_AVAILABLE = True
except ImportError:
    try:
        import PyPDF2 as pypdf  # type: ignore
        PYPDF_AVAILABLE = True
    except ImportError:
        PYPDF_AVAILABLE = False

MATPLOTLIB_AVAILABLE = False
if PYSIDE6_AVAILABLE:
    try:
        import matplotlib
        matplotlib.use("QtAgg")
        from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
        from matplotlib.figure import Figure
        MATPLOTLIB_AVAILABLE = True
    except Exception:
        MATPLOTLIB_AVAILABLE = False

try:
    import speech_recognition as sr_lib
    SPEECH_AVAILABLE = True
except ImportError:
    SPEECH_AVAILABLE = False


# ===========================================================================
# APPLICATION CONSTANTS & PATHS
# ===========================================================================
APP_NAME = "KARYASETU"
APP_TAGLINE = "Your Business, Connected. Your Work, Simplified."
APP_VERSION = "2.0.0 Enterprise"
APP_COPYRIGHT = "© 2026 KaryaSetu Systems. All Rights Reserved."

BASE_DATA_DIR = Path.home() / "KaryaSetu_Data"
BASE_DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = BASE_DATA_DIR / "karyasetu_enterprise.db"
PREFS_PATH = BASE_DATA_DIR / "karyasetu_prefs.json"
DOCS_DIR = BASE_DATA_DIR / "documents"
DOCS_DIR.mkdir(parents=True, exist_ok=True)
EXPORTS_DIR = BASE_DATA_DIR / "exports"
EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
BACKUPS_DIR = BASE_DATA_DIR / "backups"
BACKUPS_DIR.mkdir(parents=True, exist_ok=True)
ASSETS_DIR = BASE_DATA_DIR / "assets"
ASSETS_DIR.mkdir(parents=True, exist_ok=True)

REPAIR_STATUSES = [
    "Received",
    "Under Inspection",
    "Diagnosis Completed",
    "Waiting for Customer Approval",
    "Parts Required",
    "Under Repair",
    "Testing",
    "Ready for Delivery",
    "Delivered",
    "Cancelled",
]

STATUS_COLORS = {
    "Received": ("#E0F2FE", "#0369A1"),
    "Under Inspection": ("#FEF3C7", "#B45309"),
    "Diagnosis Completed": ("#E0E7FF", "#4338CA"),
    "Waiting for Customer Approval": ("#FCE7F3", "#BE185D"),
    "Parts Required": ("#FFEDD5", "#C2410C"),
    "Under Repair": ("#DBEAFE", "#1D4ED8"),
    "Testing": ("#F3E8FF", "#7E22CE"),
    "Ready for Delivery": ("#DCFCE7", "#15803D"),
    "Delivered": ("#D1FAE5", "#065F46"),
    "Cancelled": ("#FEE2E2", "#B91C1C"),
    "Paid": ("#D1FAE5", "#065F46"),
    "Partial": ("#FEF3C7", "#B45309"),
    "Due": ("#FEE2E2", "#B91C1C"),
    "Pending": ("#FEF3C7", "#B45309"),
    "In Progress": ("#DBEAFE", "#1D4ED8"),
    "Completed": ("#D1FAE5", "#065F46"),
    "Scheduled": ("#E0F2FE", "#0369A1"),
    "Confirmed": ("#DCFCE7", "#15803D"),
    "Rescheduled": ("#FFEDD5", "#C2410C"),
    "Active": ("#D1FAE5", "#065F46"),
    "Expired": ("#FEE2E2", "#B91C1C"),
}

BUSINESS_TYPES = [
    "Computer / Printer / Workshop / Online Services",
    "Computer & Laptop Sales + Repair",
    "Printer Sales, Refilling & Servicing",
    "Online Cyber Cafe & Digital Services",
    "Hardware & Spare Parts Wholesale/Retail",
]

COMPUTER_CATEGORIES = [
    "Desktop Computer",
    "Laptop",
    "All-in-One PC",
    "Monitor",
    "Keyboard & Mouse",
    "Motherboard",
    "RAM & SSD",
    "HDD",
    "Graphics Card",
    "SMPS",
    "Cabinet",
    "Processor",
    "UPS",
    "Webcam & Microphone",
    "Networking Equipment",
    "Prebuilt PC",
    "Custom PC",
    "Computer Accessories",
    "Spare Parts",
]

PRINTER_CATEGORIES = [
    "Inkjet Printer",
    "Laser Printer",
    "Ink Tank Printer",
    "Colour Printer",
    "Monochrome Printer",
    "Multifunction Printer",
    "Scanner",
    "Photocopier",
    "Barcode Printer",
    "Thermal Printer",
    "Printer Accessories",
    "Toner & Cartridge",
]

ALL_PRODUCT_CATEGORIES = COMPUTER_CATEGORIES + PRINTER_CATEGORIES

PRINTER_PROBLEMS = [
    "Paper Jam Problem",
    "Ink Leakage Problem",
    "Print Quality Problem",
    "Cartridge Problem",
    "Printhead Problem",
    "Roller Replacement",
    "Printer Motherboard Repair",
    "Printer Cleaning",
    "Printer Servicing",
    "Ink Refilling",
    "Toner Refilling",
    "Cartridge Replacement",
    "Printer Installation",
    "Printer Driver Installation",
    "Printer Connectivity Setup",
]

DEFAULT_ONLINE_SERVICES = [
    ("Online Form Filling", "Government & Portal", 80.0),
    ("Government Application Assistance", "Government & Portal", 100.0),
    ("Exam Form Filling", "Education", 120.0),
    ("Admit Card Downloading & Print", "Education", 30.0),
    ("Result Downloading & Print", "Education", 30.0),
    ("Resume / CV Creation", "Documentation", 150.0),
    ("CV Printing (Premium)", "Documentation", 40.0),
    ("Document Typing (Per Page)", "Documentation", 40.0),
    ("Application / Letter Writing", "Documentation", 60.0),
    ("PDF Editing / Conversion", "PDF & Digital", 50.0),
    ("PDF Merging / Splitting", "PDF & Digital", 40.0),
    ("Document Scanning (Per Page)", "Scanning", 15.0),
    ("Image Resizing / Optimization", "Photo & Image", 30.0),
    ("Passport-Size Photo Set (8 pcs)", "Photo & Image", 60.0),
    ("Online Registration Assistance", "Government & Portal", 100.0),
    ("Email Assistance & Setup", "Digital", 50.0),
    ("Document Uploading", "Digital", 40.0),
    ("Internet Browsing (Per Hour)", "Cyber Cafe", 40.0),
    ("Lamination (A4)", "Finishing", 30.0),
    ("Spiral Binding", "Finishing", 60.0),
]

EXPENSE_CATEGORIES = [
    "Shop Rent",
    "Electricity Bills",
    "Internet Bills",
    "Employee Salaries",
    "Transportation Expenses",
    "Repair Expenses",
    "Office Supplies",
    "Maintenance Expenses",
    "Paper & Ink Consumables",
    "Marketing & Ads",
    "Other Expenses",
]

INCOME_CATEGORIES = [
    "Daily Sales Income",
    "Repair Service Income",
    "Online Service Income",
    "Printing & Photocopy Income",
    "AMC / Contract Income",
    "Commission / Misc Income",
    "Additional Income",
]


# ===========================================================================
# THEME PALETTE & STYLESHEETS (Deep Forest Green, Emerald, Soft White, Gold)
# ===========================================================================
PALETTE = {
    "forest": "#102B2A",
    "forest_dark": "#0A1D1C",
    "forest_hover": "#183D3B",
    "emerald": "#16866E",
    "emerald_hover": "#126E5A",
    "emerald_light": "#E6F4F1",
    "soft_white": "#F5F7F6",
    "card_white": "#FFFFFF",
    "gold": "#D7AE62",
    "gold_hover": "#C3994B",
    "text_dark": "#142423",
    "text_muted": "#5C6F6E",
    "border_light": "#DCE5E3",
    "danger": "#DC2626",
    "warning": "#D97706",
    "info": "#0284C7",
}


def build_stylesheet(dark_mode: bool = False) -> str:
    if not dark_mode:
        bg = "#F5F7F6"
        surface = "#FFFFFF"
        surface_alt = "#EEF3F2"
        text = "#142423"
        muted = "#5C6F6E"
        border = "#D5E0DE"
        input_bg = "#FFFFFF"
        table_alt = "#F8FBFA"
        header_bg = "#EBF2F0"
    else:
        bg = "#0C1918"
        surface = "#132625"
        surface_alt = "#1A3331"
        text = "#ECF3F2"
        muted = "#9BB2B0"
        border = "#244442"
        input_bg = "#0F201F"
        table_alt = "#172E2C"
        header_bg = "#1C3836"

    return f"""
    QMainWindow, QDialog, QWidget {{
        background-color: {bg};
        color: {text};
        font-family: "Segoe UI", "Inter", "Roboto", "Helvetica Neue", Arial, sans-serif;
        font-size: 13px;
    }}
    QFrame#Sidebar {{
        background-color: #102B2A;
        border-right: 1px solid #1B3E3C;
    }}
    QFrame#TopBar {{
        background-color: {surface};
        border-bottom: 1px solid {border};
    }}
    QFrame#Card, QGroupBox {{
        background-color: {surface};
        border: 1px solid {border};
        border-radius: 12px;
    }}
    QGroupBox {{
        font-weight: 600;
        margin-top: 12px;
        padding-top: 14px;
    }}
    QGroupBox::title {{
        subcontrol-origin: margin;
        left: 14px;
        padding: 0 6px;
        color: #16866E;
    }}
    QLabel {{
        background: transparent;
        color: {text};
    }}
    QLabel#Muted {{
        color: {muted};
    }}
    QLabel#SectionTitle {{
        font-size: 19px;
        font-weight: 700;
        color: {text};
    }}
    QLabel#GoldBadge {{
        background-color: #D7AE62;
        color: #102B2A;
        font-weight: 700;
        padding: 3px 10px;
        border-radius: 10px;
        font-size: 11px;
    }}
    QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit, QTimeEdit, QTextEdit, QPlainTextEdit {{
        background-color: {input_bg};
        color: {text};
        border: 1px solid {border};
        border-radius: 8px;
        padding: 7px 11px;
        min-height: 22px;
        selection-background-color: #16866E;
        selection-color: #FFFFFF;
    }}
    QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus,
    QDateEdit:focus, QTimeEdit:focus, QTextEdit:focus, QPlainTextEdit:focus {{
        border: 2px solid #16866E;
    }}
    QComboBox::drop-down {{
        border: none;
        width: 24px;
    }}
    QComboBox QAbstractItemView {{
        background-color: {surface};
        color: {text};
        border: 1px solid {border};
        selection-background-color: #16866E;
        selection-color: #FFFFFF;
    }}
    QPushButton {{
        background-color: {surface_alt};
        color: {text};
        border: 1px solid {border};
        border-radius: 8px;
        padding: 8px 16px;
        font-weight: 600;
        min-height: 22px;
    }}
    QPushButton:hover {{
        background-color: {border};
    }}
    QPushButton#PrimaryBtn {{
        background-color: #16866E;
        color: #FFFFFF;
        border: none;
    }}
    QPushButton#PrimaryBtn:hover {{
        background-color: #126E5A;
    }}
    QPushButton#PrimaryBtn:pressed {{
        background-color: #0E5848;
    }}
    QPushButton#GoldBtn {{
        background-color: #D7AE62;
        color: #102B2A;
        border: none;
        font-weight: 700;
    }}
    QPushButton#GoldBtn:hover {{
        background-color: #C3994B;
    }}
    QPushButton#DangerBtn {{
        background-color: #DC2626;
        color: #FFFFFF;
        border: none;
    }}
    QPushButton#DangerBtn:hover {{
        background-color: #B91C1C;
    }}
    QPushButton#SidebarBtn {{
        background-color: transparent;
        color: #CFE3DF;
        border: none;
        border-radius: 8px;
        text-align: left;
        padding: 10px 14px;
        font-size: 13px;
        font-weight: 500;
    }}
    QPushButton#SidebarBtn:hover {{
        background-color: #183D3B;
        color: #FFFFFF;
    }}
    QPushButton#SidebarBtn[active="true"] {{
        background-color: #16866E;
        color: #FFFFFF;
        font-weight: 700;
        border-left: 4px solid #D7AE62;
    }}
    QTableWidget {{
        background-color: {surface};
        alternate-background-color: {table_alt};
        color: {text};
        border: 1px solid {border};
        border-radius: 10px;
        gridline-color: {border};
        selection-background-color: #16866E;
        selection-color: #FFFFFF;
    }}
    QHeaderView::section {{
        background-color: {header_bg};
        color: {text};
        font-weight: 700;
        padding: 8px 10px;
        border: none;
        border-bottom: 2px solid #16866E;
        border-right: 1px solid {border};
    }}
    QTabWidget::pane {{
        border: 1px solid {border};
        border-radius: 10px;
        background-color: {surface};
        padding: 6px;
    }}
    QTabBar::tab {{
        background-color: {surface_alt};
        color: {muted};
        padding: 9px 18px;
        margin-right: 4px;
        border-top-left-radius: 8px;
        border-top-right-radius: 8px;
        font-weight: 600;
    }}
    QTabBar::tab:selected {{
        background-color: #16866E;
        color: #FFFFFF;
    }}
    QScrollBar:vertical {{
        background: transparent;
        width: 9px;
        margin: 2px;
    }}
    QScrollBar::handle:vertical {{
        background: #6D8B87;
        border-radius: 4px;
        min-height: 24px;
    }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
        height: 0px;
    }}
    QScrollBar:horizontal {{
        background: transparent;
        height: 9px;
        margin: 2px;
    }}
    QScrollBar::handle:horizontal {{
        background: #6D8B87;
        border-radius: 4px;
        min-width: 24px;
    }}
    QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
        width: 0px;
    }}
    QProgressBar {{
        background-color: {surface_alt};
        border: none;
        border-radius: 6px;
        text-align: center;
        color: {text};
        font-weight: 600;
    }}
    QProgressBar::chunk {{
        background-color: #16866E;
        border-radius: 6px;
    }}
    QCheckBox {{
        spacing: 8px;
        background: transparent;
    }}
    """


# ===========================================================================
# CRYPTOGRAPHIC PASSWORD SECURITY (Zero-Dependency, Bulletproof PBKDF2-SHA256)
# ===========================================================================
class PasswordSecurity:
    """
    Bulletproof password hashing & verification using PBKDF2-HMAC-SHA256.
    Format: pbkdf2_sha256$<iterations>$<salt_hex>$<digest_hex>
    Works 100% identically across Windows, Linux, and macOS with zero
    bytes/str or external C-extension mismatches.
    """

    ITERATIONS = 200_000

    @classmethod
    def hash_password(cls, password: str) -> str:
        if not isinstance(password, str) or len(password) == 0:
            raise ValueError("Password must be a non-empty string.")
        salt = secrets.token_bytes(16)
        dk = hashlib.pbkdf2_hmac(
            "sha256",
            password.encode("utf-8"),
            salt,
            cls.ITERATIONS,
        )
        return f"pbkdf2_sha256${cls.ITERATIONS}${salt.hex()}${dk.hex()}"

    @classmethod
    def verify_password(cls, password: str, stored_hash: str) -> bool:
        try:
            if not password or not stored_hash:
                return False
            parts = str(stored_hash).strip().split("$")
            if len(parts) != 4 or parts[0] != "pbkdf2_sha256":
                return False
            iterations = int(parts[1])
            salt = bytes.fromhex(parts[2])
            expected_hex = parts[3]
            computed = hashlib.pbkdf2_hmac(
                "sha256",
                password.encode("utf-8"),
                salt,
                iterations,
            ).hex()
            return hmac.compare_digest(computed, expected_hex)
        except Exception:
            return False

    @staticmethod
    def evaluate_strength(password: str) -> Tuple[int, str, str]:
        """Return (score_0_100, label, hex_color)."""
        score = 0
        if len(password) >= 6:
            score += 25
        if len(password) >= 10:
            score += 15
        if re.search(r"[a-z]", password):
            score += 15
        if re.search(r"[A-Z]", password):
            score += 15
        if re.search(r"\d", password):
            score += 15
        if re.search(r"[^A-Za-z0-9]", password):
            score += 15
        score = min(100, score)
        if score < 40:
            return score, "Weak", "#DC2626"
        if score < 65:
            return score, "Fair", "#D97706"
        if score < 85:
            return score, "Good", "#0284C7"
        return score, "Strong", "#16866E"


# ===========================================================================
# LOCAL PREFERENCES (Remember Username, Theme)
# ===========================================================================
def load_prefs() -> Dict[str, Any]:
    if PREFS_PATH.exists():
        try:
            return json.loads(PREFS_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"remember_username": False, "last_username": "", "dark_mode": False}


def save_prefs(prefs: Dict[str, Any]) -> None:
    try:
        PREFS_PATH.write_text(json.dumps(prefs, indent=2), encoding="utf-8")
    except Exception:
        pass


# ===========================================================================
# UTILITY HELPERS (Currency, Dates, WhatsApp, OS Print, Barcode & QR Images)
# ===========================================================================
def fmt_inr(val: Any) -> str:
    try:
        v = float(val or 0.0)
    except (TypeError, ValueError):
        v = 0.0
    return f"₹{v:,.2f}"


def today_str() -> str:
    return datetime.date.today().isoformat()


def now_str() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def open_whatsapp(mobile: str, message: str) -> bool:
    digits = re.sub(r"\D", "", str(mobile or ""))
    if len(digits) == 10:
        digits = "91" + digits
    encoded = urllib.parse.quote(message)
    url = f"https://wa.me/{digits}?text={encoded}" if digits else f"https://wa.me/?text={encoded}"
    try:
        webbrowser.open(url)
        return True
    except Exception:
        return False


def print_or_open_file(filepath: str) -> Tuple[bool, str]:
    """Send file to OS printer on Windows or open in default viewer."""
    path = Path(filepath)
    if not path.exists():
        return False, "File not found."
    try:
        sys_name = platform.system()
        if sys_name == "Windows":
            os.startfile(str(path), "print")  # type: ignore[attr-defined]
            return True, "Sent to default Windows printer."
        elif sys_name == "Darwin":
            subprocess.Popen(["open", str(path)])
            return True, "Opened file for printing."
        else:
            subprocess.Popen(["xdg-open", str(path)])
            return True, "Opened file in default viewer."
    except Exception as exc:
        try:
            webbrowser.open(path.as_uri())
            return True, "Opened file in browser."
        except Exception:
            return False, str(exc)


def generate_qr_image(data: str, out_path: Path, size: int = 240) -> Optional[Path]:
    """Generate a QR code PNG (uses qrcode library if installed, else deterministic visual matrix)."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if QRCODE_AVAILABLE:
        try:
            qr = qrcode_lib.QRCode(version=1, box_size=8, border=2)
            qr.add_data(data)
            qr.make(fit=True)
            img = qr.make_image(fill_color="#102B2A", back_color="white")
            img.save(str(out_path))
            return out_path
        except Exception:
            pass
    if PIL_AVAILABLE:
        # Clean deterministic QR-style visual fallback with finder patterns
        grid = 21
        cell = max(4, size // (grid + 4))
        dim = cell * (grid + 4)
        img = PILImage.new("RGB", (dim, dim), "white")
        draw = PILImageDraw.Draw(img)
        digest = hashlib.sha256(data.encode("utf-8")).digest()

        def draw_finder(gx: int, gy: int) -> None:
            for r in range(7):
                for c in range(7):
                    if r in (0, 6) or c in (0, 6) or (2 <= r <= 4 and 2 <= c <= 4):
                        x0 = (gx + c + 2) * cell
                        y0 = (gy + r + 2) * cell
                        draw.rectangle([x0, y0, x0 + cell - 1, y0 + cell - 1], fill="#102B2A")

        draw_finder(0, 0)
        draw_finder(grid - 7, 0)
        draw_finder(0, grid - 7)
        idx = 0
        for r in range(grid):
            for c in range(grid):
                in_tl = r < 8 and c < 8
                in_tr = r < 8 and c >= grid - 8
                in_bl = r >= grid - 8 and c < 8
                if in_tl or in_tr or in_bl:
                    continue
                bit = (digest[idx % len(digest)] >> (idx % 8)) & 1
                idx += 1
                if bit:
                    x0 = (c + 2) * cell
                    y0 = (r + 2) * cell
                    draw.rectangle([x0, y0, x0 + cell - 1, y0 + cell - 1], fill="#102B2A")
        img.save(str(out_path))
        return out_path
    return None


def generate_barcode_image(code_text: str, out_path: Path, width: int = 360, height: int = 110) -> Optional[Path]:
    """Generate a crisp barcode PNG using Pillow (zero external dependency required)."""
    if not PIL_AVAILABLE:
        return None
    out_path.parent.mkdir(parents=True, exist_ok=True)
    img = PILImage.new("RGB", (width, height), "white")
    draw = PILImageDraw.Draw(img)
    text = str(code_text or "KS000000").strip()
    # Deterministic binary bar pattern from text
    bits = "10101"
    for ch in text:
        b = format(ord(ch) % 128, "07b")
        bits += b + "0"
    bits += "10101"
    margin_x = 20
    usable_w = max(60, width - 2 * margin_x)
    bar_w = max(1, usable_w // max(1, len(bits)))
    x = margin_x
    for bit in bits:
        if bit == "1":
            draw.rectangle([x, 12, x + bar_w - 1, height - 30], fill="#102B2A")
        x += bar_w
        if x >= width - margin_x:
            break
    draw.text((width // 2 - len(text) * 3, height - 22), text, fill="#102B2A")
    img.save(str(out_path))
    return out_path


def capture_voice_text(timeout: int = 5) -> Tuple[bool, str]:
    """Optional microphone voice-to-text helper."""
    if not SPEECH_AVAILABLE:
        return False, "Install 'SpeechRecognition' and 'pyaudio' for live voice input."
    try:
        recognizer = sr_lib.Recognizer()
        with sr_lib.Microphone() as source:
            recognizer.adjust_for_ambient_noise(source, duration=0.4)
            audio = recognizer.listen(source, timeout=timeout, phrase_time_limit=6)
        text = recognizer.recognize_google(audio)
        return True, text
    except Exception as exc:
        return False, f"Voice capture unavailable: {exc}"


# ===========================================================================
# PART 2: MULTI-STORE ISOLATED SQLITE DATABASE ENGINE
# ===========================================================================
class DatabaseManager:
    """
    Offline SQLite database with strict multi-store data isolation.
    Every business table carries store_id so each registered store account
    maintains completely separate products, customers, repairs, invoices,
    accounts, employees, and settings.
    """

    def __init__(self, db_path: Path = DB_PATH) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self.conn.execute("PRAGMA foreign_keys=ON;")
        self._init_schema()
        self._ensure_demo_store()

    def close(self) -> None:
        try:
            self.conn.close()
        except Exception:
            pass

    def _init_schema(self) -> None:
        cur = self.conn.cursor()
        cur.executescript(
            """
            CREATE TABLE IF NOT EXISTS stores (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_name TEXT NOT NULL,
                owner_name TEXT NOT NULL,
                username TEXT NOT NULL UNIQUE COLLATE NOCASE,
                password_hash TEXT NOT NULL,
                mobile TEXT NOT NULL,
                email TEXT DEFAULT '',
                address TEXT DEFAULT '',
                business_type TEXT DEFAULT 'Computer / Printer / Workshop / Online Services',
                recovery_pin TEXT DEFAULT '1234',
                gstin TEXT DEFAULT '',
                logo_path TEXT DEFAULT '',
                invoice_prefix TEXT DEFAULT 'KS',
                invoice_counter INTEGER DEFAULT 1001,
                currency_symbol TEXT DEFAULT '₹',
                default_gst REAL DEFAULT 18.0,
                default_printer TEXT DEFAULT 'System Default',
                paper_size TEXT DEFAULT 'A4',
                backup_dir TEXT DEFAULT '',
                auto_backup_enabled INTEGER DEFAULT 1,
                theme_mode TEXT DEFAULT 'Light',
                notifications_enabled INTEGER DEFAULT 1,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS products (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                product_code TEXT NOT NULL,
                barcode TEXT DEFAULT '',
                name TEXT NOT NULL,
                category TEXT NOT NULL,
                brand TEXT DEFAULT '',
                model_number TEXT DEFAULT '',
                serial_number TEXT DEFAULT '',
                specs TEXT DEFAULT '',
                warranty_months INTEGER DEFAULT 12,
                expiry_date TEXT DEFAULT '',
                stock_qty INTEGER DEFAULT 0,
                min_stock INTEGER DEFAULT 3,
                damaged_qty INTEGER DEFAULT 0,
                purchase_price REAL DEFAULT 0,
                wholesale_price REAL DEFAULT 0,
                selling_price REAL DEFAULT 0,
                discount_pct REAL DEFAULT 0,
                gst_pct REAL DEFAULT 18.0,
                supplier_name TEXT DEFAULT '',
                photo_path TEXT DEFAULT '',
                is_active INTEGER DEFAULT 1,
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS stock_movements (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                product_id INTEGER NOT NULL,
                product_name TEXT NOT NULL,
                movement_type TEXT NOT NULL,
                qty_change INTEGER NOT NULL,
                reference TEXT DEFAULT '',
                notes TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS customers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                customer_code TEXT NOT NULL,
                name TEXT NOT NULL,
                mobile TEXT NOT NULL,
                email TEXT DEFAULT '',
                address TEXT DEFAULT '',
                discount_pct REAL DEFAULT 0,
                loyalty_points INTEGER DEFAULT 0,
                due_balance REAL DEFAULT 0,
                notes TEXT DEFAULT '',
                feedback TEXT DEFAULT '',
                complaint TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS repairs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                job_id TEXT NOT NULL,
                repair_category TEXT NOT NULL DEFAULT 'Computer/Laptop',
                customer_id INTEGER,
                customer_name TEXT NOT NULL,
                customer_mobile TEXT DEFAULT '',
                device_type TEXT NOT NULL,
                brand_model TEXT NOT NULL,
                serial_number TEXT DEFAULT '',
                reported_problem TEXT NOT NULL,
                diagnosis TEXT DEFAULT '',
                repair_description TEXT DEFAULT '',
                parts_used TEXT DEFAULT '',
                parts_cost REAL DEFAULT 0,
                labour_charges REAL DEFAULT 0,
                estimated_cost REAL DEFAULT 0,
                advance_payment REAL DEFAULT 0,
                remaining_payment REAL DEFAULT 0,
                status TEXT NOT NULL DEFAULT 'Received',
                technician_name TEXT DEFAULT '',
                expected_delivery TEXT DEFAULT '',
                actual_delivery TEXT DEFAULT '',
                customer_approved INTEGER DEFAULT 0,
                warranty_months INTEGER DEFAULT 3,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS online_service_catalog (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                service_name TEXT NOT NULL,
                category TEXT DEFAULT 'General',
                price REAL DEFAULT 0,
                is_active INTEGER DEFAULT 1,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS online_service_orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                order_code TEXT NOT NULL,
                customer_name TEXT NOT NULL,
                customer_mobile TEXT DEFAULT '',
                service_name TEXT NOT NULL,
                quantity INTEGER DEFAULT 1,
                unit_price REAL DEFAULT 0,
                total_amount REAL DEFAULT 0,
                advance_paid REAL DEFAULT 0,
                due_amount REAL DEFAULT 0,
                status TEXT DEFAULT 'Pending',
                details TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS print_rate_card (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                job_type TEXT NOT NULL,
                paper_size TEXT NOT NULL,
                rate_per_unit REAL NOT NULL,
                cost_per_unit REAL DEFAULT 0,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS print_jobs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                customer_name TEXT DEFAULT 'Walk-in Customer',
                customer_mobile TEXT DEFAULT '',
                job_type TEXT NOT NULL,
                color_mode TEXT NOT NULL,
                side_mode TEXT NOT NULL,
                paper_size TEXT NOT NULL,
                pages INTEGER DEFAULT 1,
                copies INTEGER DEFAULT 1,
                sheets_used INTEGER DEFAULT 1,
                lamination_charge REAL DEFAULT 0,
                binding_charge REAL DEFAULT 0,
                unit_rate REAL DEFAULT 0,
                total_amount REAL DEFAULT 0,
                est_cost REAL DEFAULT 0,
                payment_status TEXT DEFAULT 'Paid',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS invoices (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                invoice_no TEXT NOT NULL,
                customer_id INTEGER,
                customer_name TEXT NOT NULL,
                customer_mobile TEXT DEFAULT '',
                subtotal REAL DEFAULT 0,
                discount_amount REAL DEFAULT 0,
                coupon_code TEXT DEFAULT '',
                gst_amount REAL DEFAULT 0,
                grand_total REAL DEFAULT 0,
                paid_amount REAL DEFAULT 0,
                due_amount REAL DEFAULT 0,
                payment_mode TEXT DEFAULT 'Cash',
                split_details TEXT DEFAULT '',
                status TEXT DEFAULT 'Paid',
                notes TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS invoice_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                invoice_id INTEGER NOT NULL,
                item_type TEXT DEFAULT 'Product',
                product_id INTEGER,
                item_name TEXT NOT NULL,
                quantity REAL DEFAULT 1,
                unit_price REAL DEFAULT 0,
                discount_pct REAL DEFAULT 0,
                gst_pct REAL DEFAULT 0,
                line_total REAL DEFAULT 0,
                FOREIGN KEY (invoice_id) REFERENCES invoices(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS suppliers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                contact_person TEXT DEFAULT '',
                mobile TEXT DEFAULT '',
                email TEXT DEFAULT '',
                address TEXT DEFAULT '',
                gstin TEXT DEFAULT '',
                outstanding_balance REAL DEFAULT 0,
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS purchases (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                purchase_no TEXT NOT NULL,
                supplier_id INTEGER,
                supplier_name TEXT NOT NULL,
                product_id INTEGER,
                product_name TEXT NOT NULL,
                quantity INTEGER DEFAULT 1,
                unit_cost REAL DEFAULT 0,
                total_cost REAL DEFAULT 0,
                paid_amount REAL DEFAULT 0,
                due_amount REAL DEFAULT 0,
                status TEXT DEFAULT 'Received',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS cashbook (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                entry_type TEXT NOT NULL,
                category TEXT NOT NULL,
                description TEXT DEFAULT '',
                amount REAL NOT NULL,
                payment_mode TEXT DEFAULT 'Cash',
                entry_date TEXT NOT NULL,
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS employees (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                emp_code TEXT NOT NULL,
                name TEXT NOT NULL,
                mobile TEXT DEFAULT '',
                designation TEXT DEFAULT 'Technician',
                role_permission TEXT DEFAULT 'Staff',
                monthly_salary REAL DEFAULT 0,
                joining_date TEXT DEFAULT '',
                is_active INTEGER DEFAULT 1,
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS employee_attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                employee_id INTEGER NOT NULL,
                employee_name TEXT NOT NULL,
                att_date TEXT NOT NULL,
                status TEXT DEFAULT 'Present',
                salary_paid REAL DEFAULT 0,
                notes TEXT DEFAULT '',
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS appointments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                customer_name TEXT NOT NULL,
                customer_mobile TEXT DEFAULT '',
                service_type TEXT NOT NULL,
                appt_date TEXT NOT NULL,
                appt_time TEXT NOT NULL,
                technician TEXT DEFAULT '',
                status TEXT DEFAULT 'Scheduled',
                notes TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS offers_coupons (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                title TEXT NOT NULL,
                offer_type TEXT NOT NULL,
                code TEXT DEFAULT '',
                discount_pct REAL DEFAULT 0,
                min_amount REAL DEFAULT 0,
                valid_until TEXT DEFAULT '',
                is_active INTEGER DEFAULT 1,
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS amc_contracts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                contract_no TEXT NOT NULL,
                customer_name TEXT NOT NULL,
                customer_mobile TEXT DEFAULT '',
                plan_name TEXT NOT NULL,
                devices_covered TEXT DEFAULT '',
                amount REAL DEFAULT 0,
                start_date TEXT NOT NULL,
                end_date TEXT NOT NULL,
                status TEXT DEFAULT 'Active',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS documents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                customer_name TEXT DEFAULT '',
                doc_title TEXT NOT NULL,
                category TEXT DEFAULT 'General',
                file_path TEXT NOT NULL,
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS notifications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                category TEXT NOT NULL,
                title TEXT NOT NULL,
                message TEXT NOT NULL,
                is_read INTEGER DEFAULT 0,
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS audit_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id INTEGER NOT NULL,
                actor TEXT NOT NULL,
                action TEXT NOT NULL,
                details TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
            );
            """
        )
        self.conn.commit()
        init_coaching_schema(self.conn)

    # ------------------------------------------------------------------
    # Authentication & Store Account Management
    # ------------------------------------------------------------------
    def check_username_available(self, username: str) -> bool:
        uname = str(username or "").strip().lower()
        if len(uname) < 3:
            return False
        row = self.conn.execute(
            "SELECT id FROM stores WHERE LOWER(username) = ?", (uname,)
        ).fetchone()
        return row is None

    def register_store(
        self,
        store_name: str,
        owner_name: str,
        username: str,
        password: str,
        mobile: str,
        email: str = "",
        address: str = "",
        business_type: str = BUSINESS_TYPES[0],
        recovery_pin: str = "1234",
    ) -> Tuple[bool, str, Optional[int]]:
        store_name = store_name.strip()
        owner_name = owner_name.strip()
        uname = username.strip()
        mobile = mobile.strip()
        if not store_name or not owner_name or not uname or not password or not mobile:
            return False, "Please fill in all required fields.", None
        if len(uname) < 3 or " " in uname:
            return False, "Username must be at least 3 characters without spaces.", None
        if len(password) < 6:
            return False, "Password must be at least 6 characters long.", None
        if not self.check_username_available(uname):
            return False, f"Username '{uname}' is already taken. Choose another.", None

        pw_hash = PasswordSecurity.hash_password(password)
        now = now_str()
        try:
            cur = self.conn.execute(
                """
                INSERT INTO stores (
                    store_name, owner_name, username, password_hash, mobile,
                    email, address, business_type, recovery_pin, backup_dir, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    store_name,
                    owner_name,
                    uname,
                    pw_hash,
                    mobile,
                    email.strip(),
                    address.strip(),
                    business_type,
                    (recovery_pin or "1234").strip(),
                    str(BACKUPS_DIR),
                    now,
                ),
            )
            store_id = int(cur.lastrowid)
            self._seed_store_defaults(store_id)
            self.log_audit(store_id, uname, "Store Registered", f"Created account for {store_name}")
            self.conn.commit()
            return True, "Store account created successfully!", store_id
        except sqlite3.IntegrityError:
            return False, "Username already exists.", None
        except Exception as exc:
            return False, f"Registration error: {exc}", None

    def authenticate_user(self, username: str, password: str) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
        uname = str(username or "").strip()
        pwd = str(password or "")
        if not uname or not pwd:
            return False, "Please enter both username and password.", None
        row = self.conn.execute(
            "SELECT * FROM stores WHERE LOWER(username) = LOWER(?)", (uname,)
        ).fetchone()
        if row is None:
            return False, "Account not found. Please check your username or create a new store account.", None
        if not PasswordSecurity.verify_password(pwd, row["password_hash"]):
            return False, "Incorrect password. Please try again or use Forgot Password.", None
        store_dict = dict(row)
        seed_coaching_defaults_for_store(self.conn, int(store_dict["id"]))
        self.log_audit(store_dict["id"], store_dict["username"], "User Login", "Successful login")
        self.conn.commit()
        return True, "Login successful!", store_dict

    def reset_password(self, username: str, mobile: str, recovery_pin: str, new_password: str) -> Tuple[bool, str]:
        uname = username.strip()
        mob = re.sub(r"\D", "", mobile or "")
        pin = recovery_pin.strip()
        if len(new_password) < 6:
            return False, "New password must be at least 6 characters."
        row = self.conn.execute(
            "SELECT * FROM stores WHERE LOWER(username) = LOWER(?)", (uname,)
        ).fetchone()
        if not row:
            return False, "No store account found with that username."
        stored_mob = re.sub(r"\D", "", row["mobile"] or "")
        if mob != stored_mob or pin != str(row["recovery_pin"]).strip():
            return False, "Mobile number or Recovery PIN did not match our records."
        new_hash = PasswordSecurity.hash_password(new_password)
        self.conn.execute(
            "UPDATE stores SET password_hash = ? WHERE id = ?", (new_hash, row["id"])
        )
        self.log_audit(row["id"], uname, "Password Reset", "Password updated via recovery verification")
        self.conn.commit()
        return True, "Password reset successfully! You can now log in with your new password."

    def change_password(self, store_id: int, current_password: str, new_password: str) -> Tuple[bool, str]:
        if len(new_password) < 6:
            return False, "New password must be at least 6 characters."
        row = self.conn.execute("SELECT * FROM stores WHERE id = ?", (store_id,)).fetchone()
        if not row:
            return False, "Store not found."
        if not PasswordSecurity.verify_password(current_password, row["password_hash"]):
            return False, "Current password is incorrect."
        new_hash = PasswordSecurity.hash_password(new_password)
        self.conn.execute("UPDATE stores SET password_hash = ? WHERE id = ?", (new_hash, store_id))
        self.log_audit(store_id, row["username"], "Password Changed", "Updated via Settings")
        self.conn.commit()
        return True, "Password updated successfully."

    def change_username(self, store_id: int, new_username: str, current_password: str) -> Tuple[bool, str]:
        uname = new_username.strip()
        if len(uname) < 3 or " " in uname:
            return False, "Username must be at least 3 characters with no spaces."
        row = self.conn.execute("SELECT * FROM stores WHERE id = ?", (store_id,)).fetchone()
        if not row:
            return False, "Store not found."
        if not PasswordSecurity.verify_password(current_password, row["password_hash"]):
            return False, "Password verification failed."
        if uname.lower() != row["username"].lower() and not self.check_username_available(uname):
            return False, "That username is already in use."
        self.conn.execute("UPDATE stores SET username = ? WHERE id = ?", (uname, store_id))
        self.log_audit(store_id, uname, "Username Changed", f"Changed from {row['username']} to {uname}")
        self.conn.commit()
        return True, "Username updated successfully."

    def get_store(self, store_id: int) -> Dict[str, Any]:
        row = self.conn.execute("SELECT * FROM stores WHERE id = ?", (store_id,)).fetchone()
        return dict(row) if row else {}

    def update_store_profile(self, store_id: int, data: Dict[str, Any]) -> None:
        fields = [
            "store_name", "owner_name", "mobile", "email", "address", "business_type",
            "gstin", "logo_path", "invoice_prefix", "invoice_counter", "currency_symbol",
            "default_gst", "default_printer", "paper_size", "backup_dir",
            "auto_backup_enabled", "theme_mode", "notifications_enabled", "recovery_pin",
        ]
        updates = []
        values = []
        for f in fields:
            if f in data:
                updates.append(f"{f} = ?")
                values.append(data[f])
        if not updates:
            return
        values.append(store_id)
        self.conn.execute(f"UPDATE stores SET {', '.join(updates)} WHERE id = ?", values)
        self.conn.commit()

    def _seed_store_defaults(self, store_id: int) -> None:
        """Seed default online services and print rate card for every new store."""
        for svc_name, cat, price in DEFAULT_ONLINE_SERVICES:
            self.conn.execute(
                "INSERT INTO online_service_catalog (store_id, service_name, category, price) VALUES (?, ?, ?, ?)",
                (store_id, svc_name, cat, price),
            )
        default_rates = [
            ("B&W Print (Single)", "A4", 3.0, 0.70),
            ("B&W Print (Double)", "A4", 5.0, 1.10),
            ("Colour Print (Single)", "A4", 12.0, 4.00),
            ("Colour Print (Double)", "A4", 20.0, 7.00),
            ("Photocopy (B&W)", "A4", 2.0, 0.50),
            ("Photocopy (Colour)", "A4", 10.0, 3.50),
            ("B&W Print (Single)", "A3", 8.0, 2.00),
            ("Colour Print (Single)", "A3", 25.0, 9.00),
            ("Photo Print (4x6)", "Custom", 20.0, 6.00),
            ("Document Scanning", "A4", 10.0, 0.20),
        ]
        for jt, ps, rate, cost in default_rates:
            self.conn.execute(
                "INSERT INTO print_rate_card (store_id, job_type, paper_size, rate_per_unit, cost_per_unit) VALUES (?, ?, ?, ?, ?)",
                (store_id, jt, ps, rate, cost),
            )
        seed_coaching_defaults_for_store(self.conn, store_id)

    def _ensure_demo_store(self) -> None:
        """Create a rich demo store (admin / Admin@123) on first run if database is empty."""
        cnt = self.conn.execute("SELECT COUNT(*) FROM stores").fetchone()[0]
        if cnt > 0:
            return
        ok, _, store_id = self.register_store(
            store_name="KaryaSetu Tech Hub & Digital Workshop",
            owner_name="Arjun Sen",
            username="admin",
            password="Admin@123",
            mobile="9876543210",
            email="support@karyasetu.in",
            address="City Centre, Durgapur, West Bengal 713216",
            business_type=BUSINESS_TYPES[0],
            recovery_pin="2026",
        )
        if not ok or not store_id:
            return
        self.update_store_profile(store_id, {"gstin": "19AABCK9876M1Z5", "invoice_prefix": "KS"})

        now = now_str()
        today = today_str()

        # Seed Demo Products
        demo_products = [
            ("PC-101", "8901001001", "HP Pavilion 15 Laptop (i5 13th Gen, 16GB, 512GB SSD)", "Laptop", "HP", "15-eg3027TU", "HP-SN-8821", "Intel i5-1335U, 16GB DDR4, 512GB NVMe, Win11", 12, 8, 2, 48500, 52000, 56990, 2, 18, "Redington India"),
            ("PC-102", "8901001002", "Dell OptiPlex 7010 Desktop PC", "Desktop Computer", "Dell", "OPT-7010", "DL-SN-4410", "Core i5-13500, 8GB, 512GB SSD, 22\" Monitor", 36, 5, 2, 39000, 42500, 46500, 0, 18, "Ingram Micro"),
            ("PR-201", "8901002001", "Epson EcoTank L3250 Wi-Fi All-in-One Printer", "Ink Tank Printer", "Epson", "L3250", "EP-SN-9912", "Print/Scan/Copy, Wi-Fi Direct, High Yield Ink Tank", 12, 11, 3, 12800, 13800, 15499, 0, 18, "Epson Distributor"),
            ("PR-202", "8901002002", "HP LaserJet Pro MFP M126nw", "Laser Printer", "HP", "M126nw", "HP-LJ-3321", "Monochrome Laser Multifunction, Network & Wi-Fi", 12, 2, 3, 16500, 17800, 19990, 0, 18, "Redington India"),
            ("SP-301", "8901003001", "Crucial P3 500GB NVMe M.2 SSD", "RAM & SSD", "Crucial", "CT500P3SSD8", "CR-500-221", "PCIe 3.0 NVMe 3500MB/s", 60, 18, 5, 2450, 2750, 3299, 0, 18, "Supertron Electronics"),
            ("SP-302", "8901003002", "Epson 003 Original Black Ink Bottle (65ml)", "Toner & Cartridge", "Epson", "T00V1", "EP-INK-003", "Genuine EcoTank Black Ink", 12, 2, 10, 340, 390, 480, 0, 18, "Epson Distributor"),
            ("AC-401", "8901004001", "Logitech MK270r Wireless Keyboard & Mouse Combo", "Keyboard & Mouse", "Logitech", "MK270r", "LG-KB-774", "2.4GHz Wireless, Spill-Resistant", 36, 14, 4, 1180, 1350, 1695, 0, 18, "Ingram Micro"),
            ("PC-103", "8901001003", "APC Back-UPS BX600C-IN 600VA", "UPS", "APC", "BX600C-IN", "APC-600-91", "600VA / 360W Backup UPS", 24, 9, 3, 2650, 2900, 3450, 0, 18, "Supertron Electronics"),
        ]
        for p in demo_products:
            self.conn.execute(
                """
                INSERT INTO products (
                    store_id, product_code, barcode, name, category, brand, model_number,
                    serial_number, specs, warranty_months, stock_qty, min_stock,
                    purchase_price, wholesale_price, selling_price, discount_pct, gst_pct,
                    supplier_name, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (store_id, *p, now),
            )

        # Seed Demo Customers
        demo_customers = [
            ("CUST-1001", "Subhajit Mukherjee", "9830011223", "subhajit@example.com", "Benachity, Durgapur", 5.0, 240, 1250.0, "Regular corporate buyer"),
            ("CUST-1002", "Ananya Chatterjee", "9434022334", "ananya.c@example.com", "Bidhannagar, Durgapur", 0.0, 110, 0.0, "School teacher — frequent print & forms"),
            ("CUST-1003", "Rohan Ghosh", "9007033445", "rohan.g@example.com", "Steel Township, Durgapur", 2.0, 85, 650.0, "Gaming PC customer"),
        ]
        for c in demo_customers:
            self.conn.execute(
                """
                INSERT INTO customers (
                    store_id, customer_code, name, mobile, email, address,
                    discount_pct, loyalty_points, due_balance, notes, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (store_id, *c, now),
            )

        # Seed Demo Employees
        demo_emps = [
            ("EMP-01", "Souvik Das", "9832112233", "Senior Laptop Technician", "Technician", 18000, "2024-04-01"),
            ("EMP-02", "Priya Roy", "9832445566", "Online Services & Billing Executive", "Billing", 14500, "2024-07-15"),
            ("EMP-03", "Debasis Mondal", "9832778899", "Printer Service Engineer", "Technician", 16500, "2025-01-10"),
        ]
        for e in demo_emps:
            self.conn.execute(
                """
                INSERT INTO employees (
                    store_id, emp_code, name, mobile, designation, role_permission,
                    monthly_salary, joining_date, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (store_id, *e, now),
            )

        # Seed Demo Suppliers
        self.conn.execute(
            "INSERT INTO suppliers (store_id, name, contact_person, mobile, email, address, gstin, outstanding_balance, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (store_id, "Redington India Ltd", "Kunal Sen", "9831099887", "sales@redington.example", "Kolkata Tech Park", "19AABCR1234K1Z2", 14500.0, now),
        )
        self.conn.execute(
            "INSERT INTO suppliers (store_id, name, contact_person, mobile, email, address, gstin, outstanding_balance, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (store_id, "Supertron Electronics", "Ritesh Agarwala", "9831077665", "orders@supertron.example", "Chandni Chowk, Kolkata", "19AABCS5678L1Z9", 0.0, now),
        )

        # Seed Demo Repairs (Computer + Printer)
        self.conn.execute(
            """
            INSERT INTO repairs (
                store_id, job_id, repair_category, customer_name, customer_mobile,
                device_type, brand_model, serial_number, reported_problem, diagnosis,
                repair_description, parts_used, parts_cost, labour_charges, estimated_cost,
                advance_payment, remaining_payment, status, technician_name,
                expected_delivery, customer_approved, warranty_months, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                store_id, "REP-20261205-1001", "Computer/Laptop", "Subhajit Mukherjee", "9830011223",
                "Laptop", "Dell Inspiron 15 3520", "DL-INSP-5512", "Slow boot & blue screen error",
                "Failing HDD detected", "Upgrade to 500GB NVMe SSD + fresh OS install",
                "Crucial P3 500GB NVMe SSD", 3200, 600, 3800, 1000, 2800,
                "Under Repair", "Souvik Das", today, 1, 6, now, now,
            ),
        )
        self.conn.execute(
            """
            INSERT INTO repairs (
                store_id, job_id, repair_category, customer_name, customer_mobile,
                device_type, brand_model, serial_number, reported_problem, diagnosis,
                repair_description, parts_used, parts_cost, labour_charges, estimated_cost,
                advance_payment, remaining_payment, status, technician_name,
                expected_delivery, customer_approved, warranty_months, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                store_id, "PRT-20261205-2001", "Printer Service", "Ananya Chatterjee", "9434022334",
                "Ink Tank Printer", "Epson L3110", "EP-L3110-442", "Paper Jam Problem & Ink Leakage Problem",
                "Worn pickup roller & full waste ink pad", "Roller replacement + head cleaning + ink pad reset",
                "Pickup Roller Kit", 450, 400, 850, 300, 550,
                "Ready for Delivery", "Debasis Mondal", today, 1, 3, now, now,
            ),
        )

        # Seed Demo Online Service Order & Appointment & Invoices & Cashbook for rich charts
        self.conn.execute(
            """
            INSERT INTO online_service_orders (
                store_id, order_code, customer_name, customer_mobile, service_name,
                quantity, unit_price, total_amount, advance_paid, due_amount, status, details, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (store_id, "OSV-1001", "Ananya Chatterjee", "9434022334", "Exam Form Filling", 1, 120, 120, 120, 0, "Completed", "WBSSC Portal Application", now),
        )
        self.conn.execute(
            """
            INSERT INTO appointments (
                store_id, customer_name, customer_mobile, service_type, appt_date, appt_time, technician, status, notes, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (store_id, "Rohan Ghosh", "9007033445", "Computer Repair Appointment", today, "16:30", "Souvik Das", "Confirmed", "Custom PC GPU upgrade", now),
        )
        # Seed sample invoices across last 6 days so weekly/monthly charts look great immediately
        for offset, amt, mode, cname in [
            (5, 18499, "UPI", "Subhajit Mukherjee"),
            (4, 3450, "Cash", "Walk-in Customer"),
            (3, 15499, "Card", "Ananya Chatterjee"),
            (2, 6598, "UPI", "Rohan Ghosh"),
            (1, 21450, "Bank Transfer", "Subhajit Mukherjee"),
            (0, 19990, "UPI", "Rohan Ghosh"),
        ]:
            d = (datetime.date.today() - datetime.timedelta(days=offset)).isoformat()
            inv_no = f"KS-{1001 + (5 - offset)}"
            sub = round(amt / 1.18, 2)
            gst = round(amt - sub, 2)
            cur = self.conn.execute(
                """
                INSERT INTO invoices (
                    store_id, invoice_no, customer_name, subtotal, discount_amount,
                    gst_amount, grand_total, paid_amount, due_amount, payment_mode, status, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (store_id, inv_no, cname, sub, 0, gst, amt, amt, 0, mode, "Paid", f"{d} 11:30:00"),
            )
            inv_id = int(cur.lastrowid)
            self.conn.execute(
                "INSERT INTO invoice_items (store_id, invoice_id, item_type, item_name, quantity, unit_price, gst_pct, line_total) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (store_id, inv_id, "Product", "Epson EcoTank L3250 / Hardware Item", 1, sub, 18.0, amt),
            )
        self.update_store_profile(store_id, {"invoice_counter": 1007})

        # Seed Cashbook Entries
        self.conn.execute(
            "INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (store_id, "Expense", "Shop Rent", "Monthly showroom rent", 12000, "Bank Transfer", today, now),
        )
        self.conn.execute(
            "INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (store_id, "Expense", "Electricity Bills", "WBSEDCL commercial bill", 3200, "UPI", today, now),
        )
        self.conn.execute(
            "INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (store_id, "Income", "Printing & Photocopy Income", "Daily counter print collection", 1450, "Cash", today, now),
        )
        # Seed Offer & AMC
        self.conn.execute(
            "INSERT INTO offers_coupons (store_id, title, offer_type, code, discount_pct, min_amount, valid_until, is_active, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (store_id, "Festive Tech Saver 10%", "Festival Discount", "KARYA10", 10.0, 1000.0, "2027-03-31", 1, now),
        )
        self.conn.execute(
            "INSERT INTO amc_contracts (store_id, contract_no, customer_name, customer_mobile, plan_name, devices_covered, amount, start_date, end_date, status, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (store_id, "AMC-2026-01", "Subhajit Mukherjee", "9830011223", "Annual Office IT AMC (5 PCs + 2 Printers)", "5 Desktops, 2 Epson Printers", 12000.0, today, (datetime.date.today() + datetime.timedelta(days=365)).isoformat(), "Active", now),
        )
        seed_coaching_demo_data(self.conn, store_id)
        self.conn.commit()

    # ------------------------------------------------------------------
    # Audit, Backup & Restore
    # ------------------------------------------------------------------
    def log_audit(self, store_id: int, actor: str, action: str, details: str = "") -> None:
        self.conn.execute(
            "INSERT INTO audit_logs (store_id, actor, action, details, created_at) VALUES (?, ?, ?, ?, ?)",
            (store_id, actor, action, details, now_str()),
        )

    def backup_database(self, dest_dir: Path) -> Path:
        dest_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        dest_file = dest_dir / f"karyasetu_backup_{stamp}.db"
        bconn = sqlite3.connect(str(dest_file))
        try:
            self.conn.backup(bconn)
        finally:
            bconn.close()
        return dest_file

    def restore_database(self, backup_file: Path) -> Tuple[bool, str]:
        if not backup_file.exists():
            return False, "Backup file does not exist."
        try:
            src_conn = sqlite3.connect(str(backup_file))
            try:
                src_conn.backup(self.conn)
            finally:
                src_conn.close()
            self.conn.commit()
            return True, "Database restored successfully."
        except Exception as exc:
            return False, f"Restore failed: {exc}"

    # ------------------------------------------------------------------
    # Dashboard KPI Aggregation
    # ------------------------------------------------------------------
    def get_dashboard_metrics(self, store_id: int) -> Dict[str, Any]:
        today = today_str()
        sales_today = self.conn.execute(
            "SELECT COALESCE(SUM(grand_total), 0) FROM invoices WHERE store_id = ? AND status != 'Cancelled' AND substr(created_at, 1, 10) = ?",
            (store_id, today),
        ).fetchone()[0]
        total_invoice_income = self.conn.execute(
            "SELECT COALESCE(SUM(paid_amount), 0) FROM invoices WHERE store_id = ? AND status != 'Cancelled'",
            (store_id,),
        ).fetchone()[0]
        extra_income = self.conn.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM cashbook WHERE store_id = ? AND entry_type = 'Income'",
            (store_id,),
        ).fetchone()[0]
        total_expenses = self.conn.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM cashbook WHERE store_id = ? AND entry_type = 'Expense'",
            (store_id,),
        ).fetchone()[0]
        pending_payments = self.conn.execute(
            "SELECT COALESCE(SUM(due_amount), 0) FROM invoices WHERE store_id = ? AND status != 'Cancelled'",
            (store_id,),
        ).fetchone()[0] + self.conn.execute(
            "SELECT COALESCE(SUM(due_balance), 0) FROM customers WHERE store_id = ?",
            (store_id,),
        ).fetchone()[0]
        total_customers = self.conn.execute(
            "SELECT COUNT(*) FROM customers WHERE store_id = ?", (store_id,)
        ).fetchone()[0]
        total_products = self.conn.execute(
            "SELECT COUNT(*) FROM products WHERE store_id = ? AND is_active = 1", (store_id,)
        ).fetchone()[0]
        low_stock = self.conn.execute(
            "SELECT COUNT(*) FROM products WHERE store_id = ? AND is_active = 1 AND stock_qty <= min_stock",
            (store_id,),
        ).fetchone()[0]
        total_repairs = self.conn.execute(
            "SELECT COUNT(*) FROM repairs WHERE store_id = ?", (store_id,)
        ).fetchone()[0]
        pending_repairs = self.conn.execute(
            "SELECT COUNT(*) FROM repairs WHERE store_id = ? AND status NOT IN ('Delivered', 'Cancelled')",
            (store_id,),
        ).fetchone()[0]
        completed_repairs = self.conn.execute(
            "SELECT COUNT(*) FROM repairs WHERE store_id = ? AND status IN ('Ready for Delivery', 'Delivered')",
            (store_id,),
        ).fetchone()[0]
        today_appts = self.conn.execute(
            "SELECT COUNT(*) FROM appointments WHERE store_id = ? AND appt_date = ? AND status != 'Cancelled'",
            (store_id, today),
        ).fetchone()[0]
        today_online = self.conn.execute(
            "SELECT COUNT(*) FROM online_service_orders WHERE store_id = ? AND substr(created_at, 1, 10) = ?",
            (store_id, today),
        ).fetchone()[0]

        total_income = float(total_invoice_income) + float(extra_income)
        total_profit = total_income - float(total_expenses)
        return {
            "sales_today": float(sales_today),
            "total_income": total_income,
            "total_expenses": float(total_expenses),
            "total_profit": total_profit,
            "pending_payments": float(pending_payments),
            "total_customers": int(total_customers),
            "total_products": int(total_products),
            "low_stock": int(low_stock),
            "total_repairs": int(total_repairs),
            "pending_repairs": int(pending_repairs),
            "completed_repairs": int(completed_repairs),
            "today_appts": int(today_appts),
            "today_online": int(today_online),
        }

    def get_weekly_revenue_series(self, store_id: int) -> Tuple[List[str], List[float]]:
        labels, values = [], []
        for offset in range(6, -1, -1):
            d = datetime.date.today() - datetime.timedelta(days=offset)
            d_str = d.isoformat()
            val = self.conn.execute(
                "SELECT COALESCE(SUM(grand_total), 0) FROM invoices WHERE store_id = ? AND status != 'Cancelled' AND substr(created_at, 1, 10) = ?",
                (store_id, d_str),
            ).fetchone()[0]
            labels.append(d.strftime("%d %b"))
            values.append(float(val))
        return labels, values

    def get_monthly_sales_series(self, store_id: int) -> Tuple[List[str], List[float]]:
        rows = self.conn.execute(
            """
            SELECT substr(created_at, 1, 7) AS ym, COALESCE(SUM(grand_total), 0) AS total
            FROM invoices
            WHERE store_id = ? AND status != 'Cancelled'
            GROUP BY ym
            ORDER BY ym ASC
            LIMIT 12
            """,
            (store_id,),
        ).fetchall()
        if not rows:
            return [datetime.date.today().strftime("%Y-%m")], [0.0]
        return [r["ym"] for r in rows], [float(r["total"]) for r in rows]

    def next_invoice_number(self, store_id: int) -> str:
        store = self.get_store(store_id)
        prefix = store.get("invoice_prefix") or "KS"
        counter = int(store.get("invoice_counter") or 1001)
        self.conn.execute(
            "UPDATE stores SET invoice_counter = ? WHERE id = ?", (counter + 1, store_id)
        )
        return f"{prefix}-{counter}"

    def generate_job_id(self, store_id: int, prefix: str = "REP") -> str:
        cnt = self.conn.execute(
            "SELECT COUNT(*) FROM repairs WHERE store_id = ?", (store_id,)
        ).fetchone()[0]
        stamp = datetime.date.today().strftime("%Y%m%d")
        return f"{prefix}-{stamp}-{1001 + cnt}"

    def generate_customer_code(self, store_id: int) -> str:
        cnt = self.conn.execute(
            "SELECT COUNT(*) FROM customers WHERE store_id = ?", (store_id,)
        ).fetchone()[0]
        return f"CUST-{1001 + cnt}"

    def global_search(self, store_id: int, query: str) -> List[Dict[str, str]]:
        q = f"%{query.strip()}%"
        results: List[Dict[str, str]] = []
        for r in self.conn.execute(
            "SELECT name, category, selling_price, stock_qty FROM products WHERE store_id = ? AND (name LIKE ? OR product_code LIKE ? OR barcode LIKE ? OR brand LIKE ?) LIMIT 8",
            (store_id, q, q, q, q),
        ).fetchall():
            results.append({"module": "Inventory", "title": r["name"], "detail": f"{r['category']} | {fmt_inr(r['selling_price'])} | Stock: {r['stock_qty']}"})
        for r in self.conn.execute(
            "SELECT customer_code, name, mobile FROM customers WHERE store_id = ? AND (name LIKE ? OR mobile LIKE ? OR customer_code LIKE ?) LIMIT 8",
            (store_id, q, q, q),
        ).fetchall():
            results.append({"module": "Customers", "title": f"{r['name']} ({r['customer_code']})", "detail": f"Mobile: {r['mobile']}"})
        for r in self.conn.execute(
            "SELECT job_id, customer_name, brand_model, status, repair_category FROM repairs WHERE store_id = ? AND (job_id LIKE ? OR customer_name LIKE ? OR brand_model LIKE ? OR serial_number LIKE ?) LIMIT 8",
            (store_id, q, q, q, q),
        ).fetchall():
            mod = "Printer Service" if r["repair_category"] == "Printer Service" else "Computer Repairs"
            results.append({"module": mod, "title": f"{r['job_id']} — {r['brand_model']}", "detail": f"{r['customer_name']} | Status: {r['status']}"})
        for r in self.conn.execute(
            "SELECT invoice_no, customer_name, grand_total, status FROM invoices WHERE store_id = ? AND (invoice_no LIKE ? OR customer_name LIKE ?) LIMIT 8",
            (store_id, q, q),
        ).fetchall():
            results.append({"module": "Billing & POS", "title": f"Invoice {r['invoice_no']} — {r['customer_name']}", "detail": f"{fmt_inr(r['grand_total'])} | {r['status']}"})
        for r in self.conn.execute(
            "SELECT student_id, full_name, course_name, batch_name FROM coaching_students WHERE store_id = ? AND (student_id LIKE ? OR full_name LIKE ? OR mobile LIKE ? OR course_name LIKE ?) LIMIT 8",
            (store_id, q, q, q, q),
        ).fetchall():
            results.append({"module": "Coaching Admissions", "title": f"{r['full_name']} ({r['student_id']})", "detail": f"Coaching: {r['course_name']} | {r['batch_name']}"})
        return results

    def generate_live_alerts(self, store_id: int) -> List[Dict[str, str]]:
        alerts: List[Dict[str, str]] = []
        today = today_str()
        for r in self.conn.execute(
            "SELECT name, stock_qty, min_stock FROM products WHERE store_id = ? AND is_active = 1 AND stock_qty <= min_stock",
            (store_id,),
        ).fetchall():
            alerts.append({"category": "Low Stock", "title": f"Low Stock: {r['name']}", "message": f"Only {r['stock_qty']} left (Min threshold: {r['min_stock']})."})
        for r in self.conn.execute(
            "SELECT job_id, customer_name, brand_model FROM repairs WHERE store_id = ? AND status = 'Ready for Delivery'",
            (store_id,),
        ).fetchall():
            alerts.append({"category": "Pending Delivery", "title": f"Ready for Delivery: {r['job_id']}", "message": f"{r['brand_model']} for {r['customer_name']} is ready for pickup."})
        for r in self.conn.execute(
            "SELECT name, due_balance FROM customers WHERE store_id = ? AND due_balance > 0",
            (store_id,),
        ).fetchall():
            alerts.append({"category": "Payment Due", "title": f"Due Payment: {r['name']}", "message": f"Outstanding customer balance: {fmt_inr(r['due_balance'])}."})
        for r in self.conn.execute(
            "SELECT customer_name, service_type, appt_time FROM appointments WHERE store_id = ? AND appt_date = ? AND status NOT IN ('Cancelled', 'Completed')",
            (store_id, today),
        ).fetchall():
            alerts.append({"category": "Appointment", "title": f"Today's Appointment ({r['appt_time']})", "message": f"{r['customer_name']} — {r['service_type']}."})
        soon = (datetime.date.today() + datetime.timedelta(days=30)).isoformat()
        for r in self.conn.execute(
            "SELECT contract_no, customer_name, end_date FROM amc_contracts WHERE store_id = ? AND status = 'Active' AND end_date <= ?",
            (store_id, soon),
        ).fetchall():
            alerts.append({"category": "AMC / Warranty", "title": f"AMC Expiring Soon: {r['contract_no']}", "message": f"{r['customer_name']} contract ends on {r['end_date']}."})
        return alerts


# ===========================================================================
# PART 3: PDF / EXCEL / IMAGE / PDF-TOOLS ENGINE
# ===========================================================================
class DocumentEngine:
    """Generates A4 & Thermal PDF invoices, Repair receipts, Reports, Excel sheets, and runs PDF/Image tools."""

    @staticmethod
    def generate_invoice_pdf(
        store: Dict[str, Any],
        invoice: Dict[str, Any],
        items: List[Dict[str, Any]],
        out_path: Path,
        thermal: bool = False,
    ) -> Tuple[bool, str]:
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab is not installed. Run: pip install reportlab"
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            pagesize = (80 * mm, 240 * mm) if thermal else A4
            margin = 4 * mm if thermal else 14 * mm
            doc = SimpleDocTemplate(
                str(out_path),
                pagesize=pagesize,
                leftMargin=margin,
                rightMargin=margin,
                topMargin=margin,
                bottomMargin=margin,
            )
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle(
                "KSTitle",
                parent=styles["Heading1"],
                fontSize=12 if thermal else 18,
                textColor=rl_colors.HexColor("#102B2A"),
                alignment=1 if thermal else 0,
                spaceAfter=3,
            )
            sub_style = ParagraphStyle(
                "KSSub",
                parent=styles["Normal"],
                fontSize=7.5 if thermal else 9.5,
                textColor=rl_colors.HexColor("#475569"),
                alignment=1 if thermal else 0,
                leading=10 if thermal else 13,
            )
            cell_style = ParagraphStyle(
                "KSCell",
                parent=styles["Normal"],
                fontSize=7 if thermal else 9,
                leading=9 if thermal else 12,
            )
            story: List[Any] = []
            story.append(Paragraph(f"<b>{store.get('store_name', APP_NAME)}</b>", title_style))
            meta_lines = [
                store.get("address", ""),
                f"Ph: {store.get('mobile', '')}" + (f" | Email: {store.get('email', '')}" if store.get("email") else ""),
            ]
            if store.get("gstin"):
                meta_lines.append(f"GSTIN: {store.get('gstin')}")
            story.append(Paragraph("<br/>".join([x for x in meta_lines if x]), sub_style))
            story.append(Spacer(1, 6))

            inv_info = (
                f"<b>Invoice No:</b> {invoice['invoice_no']}<br/>"
                f"<b>Date:</b> {invoice['created_at']}<br/>"
                f"<b>Customer:</b> {invoice['customer_name']} ({invoice.get('customer_mobile', '')})<br/>"
                f"<b>Payment:</b> {invoice['payment_mode']} | <b>Status:</b> {invoice['status']}"
            )
            story.append(Paragraph(inv_info, cell_style))
            story.append(Spacer(1, 8))

            if thermal:
                table_data = [[Paragraph("<b>Item</b>", cell_style), Paragraph("<b>Qty</b>", cell_style), Paragraph("<b>Amt</b>", cell_style)]]
                for it in items:
                    table_data.append([
                        Paragraph(str(it["item_name"]), cell_style),
                        Paragraph(f"{it['quantity']:g}", cell_style),
                        Paragraph(f"{float(it['line_total']):.2f}", cell_style),
                    ])
                col_w = [38 * mm, 12 * mm, 20 * mm]
            else:
                table_data = [[
                    Paragraph("<b>#</b>", cell_style),
                    Paragraph("<b>Description</b>", cell_style),
                    Paragraph("<b>Qty</b>", cell_style),
                    Paragraph("<b>Rate (Rs.)</b>", cell_style),
                    Paragraph("<b>GST %</b>", cell_style),
                    Paragraph("<b>Total (Rs.)</b>", cell_style),
                ]]
                for idx, it in enumerate(items, 1):
                    table_data.append([
                        Paragraph(str(idx), cell_style),
                        Paragraph(str(it["item_name"]), cell_style),
                        Paragraph(f"{it['quantity']:g}", cell_style),
                        Paragraph(f"{float(it['unit_price']):,.2f}", cell_style),
                        Paragraph(f"{float(it.get('gst_pct', 0)):g}%", cell_style),
                        Paragraph(f"{float(it['line_total']):,.2f}", cell_style),
                    ])
                col_w = [10 * mm, 82 * mm, 16 * mm, 26 * mm, 18 * mm, 30 * mm]

            tbl = RLTable(table_data, colWidths=col_w)
            tbl.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#102B2A")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
                        ("GRID", (0, 0), (-1, -1), 0.4, rl_colors.HexColor("#CBD5E1")),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [rl_colors.white, rl_colors.HexColor("#F5F7F6")]),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("TOPPADDING", (0, 0), (-1, -1), 4),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ]
                )
            )
            story.append(tbl)
            story.append(Spacer(1, 8))

            totals_html = (
                f"<b>Subtotal:</b> Rs. {float(invoice['subtotal']):,.2f}<br/>"
                f"<b>Discount:</b> Rs. {float(invoice['discount_amount']):,.2f}<br/>"
                f"<b>GST:</b> Rs. {float(invoice['gst_amount']):,.2f}<br/>"
                f"<b>GRAND TOTAL:</b> Rs. {float(invoice['grand_total']):,.2f}<br/>"
                f"<b>Paid:</b> Rs. {float(invoice['paid_amount']):,.2f} | "
                f"<b>Due:</b> Rs. {float(invoice['due_amount']):,.2f}"
            )
            story.append(Paragraph(totals_html, cell_style))
            story.append(Spacer(1, 8))

            qr_path = ASSETS_DIR / f"qr_{invoice['invoice_no']}.png"
            qr_data = f"{store.get('store_name', APP_NAME)} | INV:{invoice['invoice_no']} | AMT:{invoice['grand_total']} | STATUS:{invoice['status']}"
            if generate_qr_image(qr_data, qr_path):
                qsize = 24 * mm if thermal else 28 * mm
                story.append(RLImage(str(qr_path), width=qsize, height=qsize))
                story.append(Spacer(1, 4))

            story.append(
                Paragraph(
                    f"Thank you for choosing {store.get('store_name', APP_NAME)}!<br/>Powered by {APP_NAME} — {APP_TAGLINE}",
                    sub_style,
                )
            )
            doc.build(story)
            return True, str(out_path)
        except Exception as exc:
            return False, f"PDF generation failed: {exc}"

    @staticmethod
    def generate_repair_receipt_pdf(
        store: Dict[str, Any],
        job: Dict[str, Any],
        out_path: Path,
    ) -> Tuple[bool, str]:
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab is not installed. Run: pip install reportlab"
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            doc = SimpleDocTemplate(str(out_path), pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=15 * mm, bottomMargin=15 * mm)
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle("RepTitle", parent=styles["Heading1"], fontSize=17, textColor=rl_colors.HexColor("#102B2A"))
            body_style = ParagraphStyle("RepBody", parent=styles["Normal"], fontSize=9.5, leading=14)
            story: List[Any] = [
                Paragraph(f"<b>{store.get('store_name', APP_NAME)} — REPAIR JOB SHEET</b>", title_style),
                Paragraph(f"{store.get('address', '')} | Ph: {store.get('mobile', '')}", body_style),
                Spacer(1, 10),
            ]
            rows = [
                ["Job ID", job["job_id"], "Category", job["repair_category"]],
                ["Customer", job["customer_name"], "Mobile", job.get("customer_mobile", "")],
                ["Device Type", job["device_type"], "Brand / Model", job["brand_model"]],
                ["Serial No.", job.get("serial_number", "-"), "Status", job["status"]],
                ["Technician", job.get("technician_name", "-"), "Expected Delivery", job.get("expected_delivery", "-")],
                ["Reported Problem", job["reported_problem"], "Warranty", f"{job.get('warranty_months', 0)} Months"],
                ["Diagnosis", job.get("diagnosis", "-"), "Parts Used", job.get("parts_used", "-")],
                ["Estimated Cost", f"Rs. {float(job.get('estimated_cost', 0)):,.2f}", "Advance Paid", f"Rs. {float(job.get('advance_payment', 0)):,.2f}"],
                ["Remaining Due", f"Rs. {float(job.get('remaining_payment', 0)):,.2f}", "Customer Approved", "Yes" if job.get("customer_approved") else "Pending"],
            ]
            tbl = RLTable(rows, colWidths=[34 * mm, 56 * mm, 36 * mm, 54 * mm])
            tbl.setStyle(
                TableStyle(
                    [
                        ("GRID", (0, 0), (-1, -1), 0.5, rl_colors.HexColor("#CBD5E1")),
                        ("BACKGROUND", (0, 0), (0, -1), rl_colors.HexColor("#EBF2F0")),
                        ("BACKGROUND", (2, 0), (2, -1), rl_colors.HexColor("#EBF2F0")),
                        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                        ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
                        ("FONTSIZE", (0, 0), (-1, -1), 9),
                        ("TOPPADDING", (0, 0), (-1, -1), 6),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                    ]
                )
            )
            story.append(tbl)
            story.append(Spacer(1, 12))
            qr_path = ASSETS_DIR / f"qr_{job['job_id']}.png"
            if generate_qr_image(f"JOB:{job['job_id']}|STATUS:{job['status']}|DUE:{job.get('remaining_payment', 0)}", qr_path):
                story.append(RLImage(str(qr_path), width=30 * mm, height=30 * mm))
                story.append(Spacer(1, 6))
            story.append(Paragraph("Please present this Job Sheet at the time of delivery. Devices not collected within 45 days are not covered under storage guarantee.", body_style))
            doc.build(story)
            return True, str(out_path)
        except Exception as exc:
            return False, f"Repair PDF failed: {exc}"

    @staticmethod
    def export_table_to_pdf(title: str, headers: List[str], rows: List[List[Any]], out_path: Path) -> Tuple[bool, str]:
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab is not installed."
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            doc = SimpleDocTemplate(str(out_path), pagesize=A4, leftMargin=12 * mm, rightMargin=12 * mm, topMargin=14 * mm, bottomMargin=14 * mm)
            styles = getSampleStyleSheet()
            cell_s = ParagraphStyle("RptCell", parent=styles["Normal"], fontSize=8, leading=10)
            story: List[Any] = [
                Paragraph(f"<b>{APP_NAME} — {title}</b>", styles["Heading2"]),
                Paragraph(f"Generated on: {now_str()}", styles["Normal"]),
                Spacer(1, 8),
            ]
            data = [[Paragraph(f"<b>{h}</b>", cell_s) for h in headers]]
            for r in rows:
                data.append([Paragraph(str(x), cell_s) for x in r])
            usable_w = 186 * mm
            col_w = [usable_w / max(1, len(headers))] * len(headers)
            tbl = RLTable(data, colWidths=col_w, repeatRows=1)
            tbl.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#102B2A")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
                        ("GRID", (0, 0), (-1, -1), 0.35, rl_colors.HexColor("#CBD5E1")),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [rl_colors.white, rl_colors.HexColor("#F5F7F6")]),
                        ("TOPPADDING", (0, 0), (-1, -1), 4),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ]
                )
            )
            story.append(tbl)
            doc.build(story)
            return True, str(out_path)
        except Exception as exc:
            return False, f"PDF export failed: {exc}"

    @staticmethod
    def export_table_to_excel(title: str, headers: List[str], rows: List[List[Any]], out_path: Path) -> Tuple[bool, str]:
        if not OPENPYXL_AVAILABLE:
            return False, "OpenPyXL is not installed. Run: pip install openpyxl"
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = re.sub(r"[\\/*?:\[\]]", "", title)[:30] or "Report"
            header_fill = XLPatternFill(start_color="102B2A", end_color="102B2A", fill_type="solid")
            header_font = XLFont(color="FFFFFF", bold=True, size=11)
            ws.append(headers)
            for col_idx in range(1, len(headers) + 1):
                c = ws.cell(row=1, column=col_idx)
                c.fill = header_fill
                c.font = header_font
                c.alignment = XLAlignment(horizontal="center", vertical="center")
            for r in rows:
                ws.append([str(v) if not isinstance(v, (int, float)) else v for v in r])
            for col in ws.columns:
                max_len = max((len(str(cell.value or "")) for cell in col), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(42, max(12, max_len + 4))
            wb.save(str(out_path))
            return True, str(out_path)
        except Exception as exc:
            return False, f"Excel export failed: {exc}"

    # ------------------------------------------------------------------
    # PDF Utility Tools (Merge, Split, Images -> PDF)
    # ------------------------------------------------------------------
    @staticmethod
    def merge_pdfs(pdf_paths: List[str], out_path: Path) -> Tuple[bool, str]:
        if not PYPDF_AVAILABLE:
            return False, "pypdf is not installed. Run: pip install pypdf"
        try:
            writer = pypdf.PdfWriter()
            for p in pdf_paths:
                reader = pypdf.PdfReader(p)
                for page in reader.pages:
                    writer.add_page(page)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            with open(out_path, "wb") as f:
                writer.write(f)
            return True, str(out_path)
        except Exception as exc:
            return False, f"Merge failed: {exc}"

    @staticmethod
    def split_pdf(pdf_path: str, start_page: int, end_page: int, out_path: Path) -> Tuple[bool, str]:
        if not PYPDF_AVAILABLE:
            return False, "pypdf is not installed. Run: pip install pypdf"
        try:
            reader = pypdf.PdfReader(pdf_path)
            total = len(reader.pages)
            s = max(1, min(start_page, total))
            e = max(s, min(end_page, total))
            writer = pypdf.PdfWriter()
            for idx in range(s - 1, e):
                writer.add_page(reader.pages[idx])
            out_path.parent.mkdir(parents=True, exist_ok=True)
            with open(out_path, "wb") as f:
                writer.write(f)
            return True, f"Saved pages {s}–{e} to {out_path}"
        except Exception as exc:
            return False, f"Split failed: {exc}"

    @staticmethod
    def images_to_pdf(image_paths: List[str], out_path: Path) -> Tuple[bool, str]:
        if not PIL_AVAILABLE:
            return False, "Pillow is not installed. Run: pip install pillow"
        try:
            imgs = [PILImage.open(p).convert("RGB") for p in image_paths]
            if not imgs:
                return False, "No images selected."
            out_path.parent.mkdir(parents=True, exist_ok=True)
            imgs[0].save(str(out_path), save_all=True, append_images=imgs[1:])
            return True, str(out_path)
        except Exception as exc:
            return False, f"Image to PDF failed: {exc}"

    # ------------------------------------------------------------------
    # Image Utility Tools (Resize, Compress, Passport Photo Sheet)
    # ------------------------------------------------------------------
    @staticmethod
    def resize_compress_image(
        src_path: str,
        out_path: Path,
        width: int,
        height: int,
        quality: int = 85,
    ) -> Tuple[bool, str]:
        if not PIL_AVAILABLE:
            return False, "Pillow is not installed."
        try:
            img = PILImage.open(src_path)
            if width > 0 and height > 0:
                img = img.resize((width, height), PILImage.Resampling.LANCZOS)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            if out_path.suffix.lower() in (".jpg", ".jpeg"):
                img = img.convert("RGB")
                img.save(str(out_path), "JPEG", quality=quality, optimize=True)
            else:
                img.save(str(out_path), optimize=True)
            return True, str(out_path)
        except Exception as exc:
            return False, f"Image processing failed: {exc}"

    @staticmethod
    def make_passport_sheet(src_path: str, out_path: Path, copies: int = 8) -> Tuple[bool, str]:
        """Creates a print-ready 300-DPI 4x6 inch passport photo sheet (3.5x4.5 cm photos)."""
        if not PIL_AVAILABLE:
            return False, "Pillow is not installed."
        try:
            # 4x6 inch @ 300 DPI -> 1800 x 1200 px landscape sheet
            sheet_w, sheet_h = 1800, 1200
            pw, ph = 413, 531  # ~35mm x 45mm at 300 DPI
            src = PILImage.open(src_path).convert("RGB")
            # Center crop to aspect ratio
            target_ratio = pw / ph
            sw, sh = src.size
            if sw / sh > target_ratio:
                new_w = int(sh * target_ratio)
                left = (sw - new_w) // 2
                src = src.crop((left, 0, left + new_w, sh))
            else:
                new_h = int(sw / target_ratio)
                top = (sh - new_h) // 2
                src = src.crop((0, top, sw, top + new_h))
            photo = src.resize((pw, ph), PILImage.Resampling.LANCZOS)

            sheet = PILImage.new("RGB", (sheet_w, sheet_h), "white")
            draw = PILImageDraw.Draw(sheet)
            cols = 4
            rows = 2
            gap_x = (sheet_w - cols * pw) // (cols + 1)
            gap_y = (sheet_h - rows * ph) // (rows + 1)
            placed = 0
            for r in range(rows):
                for c in range(cols):
                    if placed >= copies:
                        break
                    x = gap_x + c * (pw + gap_x)
                    y = gap_y + r * (ph + gap_y)
                    sheet.paste(photo, (x, y))
                    draw.rectangle([x - 2, y - 2, x + pw + 1, y + ph + 1], outline="#94A3B8", width=2)
                    placed += 1
            out_path.parent.mkdir(parents=True, exist_ok=True)
            sheet.save(str(out_path), "JPEG", quality=95)
            return True, str(out_path)
        except Exception as exc:
            return False, f"Passport sheet failed: {exc}"



# ===========================================================================
# COACHING & COMPUTER ACADEMY ERP EXTENSION — CONSTANTS, DATABASE & PDF ENGINE
# ===========================================================================
DEFAULT_COACHING_COURSES = [
    ("CRS-01", "Basic Computer", "Foundation", "Computer fundamentals, Windows, typing", "3 Months", 1800.0, 36, 12, 24, "None"),
    ("CRS-02", "MS Office", "Office Productivity", "Word, Excel, PowerPoint", "3 Months", 2500.0, 40, 14, 26, "Basic Computer"),
    ("CRS-03", "Advanced Excel", "Data & Analytics", "Formulas, charts, data analysis, Pivot Tables", "2 Months", 3000.0, 28, 8, 20, "MS Office"),
    ("CRS-04", "Tally", "Accounting", "Accounting, TallyPrime, and GST basics", "4 Months", 4500.0, 50, 18, 32, "Basic Computer"),
    ("CRS-05", "DTP", "Design & Publishing", "PageMaker, Photoshop, CorelDRAW", "4 Months", 4200.0, 48, 12, 36, "Basic Computer"),
    ("CRS-06", "Graphic Design", "Creative Design", "Image editing, branding, and layout design", "4 Months", 5000.0, 48, 12, 36, "Basic Computer"),
    ("CRS-07", "Python", "Programming", "Programming fundamentals, data structures, projects", "4 Months", 5500.0, 52, 20, 32, "Basic Computer"),
    ("CRS-08", "C Programming", "Programming", "C language fundamentals, pointers, file handling", "3 Months", 3500.0, 36, 16, 20, "Basic Computer"),
    ("CRS-09", "C++", "Programming", "Object-oriented programming, STL, classes", "3 Months", 3800.0, 36, 16, 20, "C Programming"),
    ("CRS-10", "HTML & CSS", "Web Design", "Website development, responsive layouts", "2 Months", 2800.0, 28, 10, 18, "Basic Computer"),
    ("CRS-11", "JavaScript", "Web Programming", "Web programming, DOM, interactive apps", "3 Months", 4200.0, 40, 14, 26, "HTML & CSS"),
    ("CRS-12", "Web Development", "Full Frontend", "Frontend development, HTML/CSS/JS projects", "6 Months", 8500.0, 72, 24, 48, "Basic Computer"),
    ("CRS-13", "Internet", "Digital Literacy", "Browsing, email, online government services", "1 Month", 1000.0, 16, 6, 10, "None"),
    ("CRS-14", "Hardware", "Repair & Tech", "PC assembly, diagnostics, and troubleshooting", "4 Months", 6000.0, 48, 16, 32, "Basic Computer"),
    ("CRS-15", "Networking", "IT Infrastructure", "LAN, Wi-Fi, routers, and networking setup", "3 Months", 5200.0, 36, 14, 22, "Hardware"),
    ("CRS-16", "Cyber Safety", "Security", "Online safety, privacy, and digital awareness", "1 Month", 1200.0, 14, 10, 4, "Internet"),
    ("CRS-17", "Typing", "Speed & Accuracy", "English and Bengali typing (WPM mastery)", "2 Months", 1500.0, 40, 4, 36, "None"),
    ("CRS-18", "Windows", "Operating System", "Operating system training, settings, security", "1 Month", 1200.0, 16, 6, 10, "None"),
    ("CRS-19", "AI Basics", "Emerging Tech", "Introduction to artificial intelligence & prompting", "2 Months", 3500.0, 24, 10, 14, "Internet"),
]

COACHING_STATUS_COLORS = {
    "Present": ("#D1FAE5", "#065F46"),
    "Absent": ("#FEE2E2", "#B91C1C"),
    "Late": ("#FEF3C7", "#B45309"),
    "Leave": ("#E0E7FF", "#4338CA"),
    "Pass": ("#D1FAE5", "#065F46"),
    "Fail": ("#FEE2E2", "#B91C1C"),
    "Working": ("#D1FAE5", "#065F46"),
    "Faulty": ("#FEE2E2", "#B91C1C"),
    "Under Repair": ("#FEF3C7", "#B45309"),
    "Dropped": ("#FEE2E2", "#B91C1C"),
}
STATUS_COLORS.update(COACHING_STATUS_COLORS)


def init_coaching_schema(conn: sqlite3.Connection) -> None:
    """Create all 16 multi-store isolated SQLite tables for the Coaching & Computer Academy module."""
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS coaching_courses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            course_code TEXT NOT NULL,
            name TEXT NOT NULL,
            category TEXT DEFAULT 'General',
            topics TEXT DEFAULT '',
            description TEXT DEFAULT '',
            syllabus TEXT DEFAULT '',
            photo_path TEXT DEFAULT '',
            duration TEXT DEFAULT '3 Months',
            fees REAL DEFAULT 0,
            total_classes INTEGER DEFAULT 36,
            theory_classes INTEGER DEFAULT 12,
            practical_classes INTEGER DEFAULT 24,
            prerequisites TEXT DEFAULT 'None',
            is_active INTEGER DEFAULT 1,
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_teachers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            teacher_code TEXT NOT NULL,
            name TEXT NOT NULL,
            mobile TEXT DEFAULT '',
            email TEXT DEFAULT '',
            qualification TEXT DEFAULT '',
            specialization TEXT DEFAULT '',
            assigned_courses TEXT DEFAULT '',
            assigned_batches TEXT DEFAULT '',
            photo_path TEXT DEFAULT '',
            monthly_salary REAL DEFAULT 0,
            permissions TEXT DEFAULT 'Teacher',
            remarks TEXT DEFAULT '',
            is_active INTEGER DEFAULT 1,
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_teacher_attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            teacher_id INTEGER NOT NULL,
            teacher_name TEXT NOT NULL,
            att_date TEXT NOT NULL,
            status TEXT DEFAULT 'Present',
            classes_taken INTEGER DEFAULT 0,
            salary_paid REAL DEFAULT 0,
            notes TEXT DEFAULT '',
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_batches (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            batch_code TEXT NOT NULL,
            name TEXT NOT NULL,
            course_id INTEGER,
            course_name TEXT NOT NULL,
            teacher_name TEXT DEFAULT '',
            slot_type TEXT DEFAULT 'Morning',
            timings TEXT DEFAULT '09:00 AM - 10:30 AM',
            weekly_timetable TEXT DEFAULT 'Mon, Wed, Fri',
            start_date TEXT NOT NULL,
            end_date TEXT DEFAULT '',
            capacity INTEGER DEFAULT 25,
            status TEXT DEFAULT 'Active',
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_holidays (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            holiday_date TEXT NOT NULL,
            title TEXT NOT NULL,
            description TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            student_id TEXT NOT NULL,
            photo_path TEXT DEFAULT '',
            full_name TEXT NOT NULL,
            father_name TEXT DEFAULT '',
            mother_name TEXT DEFAULT '',
            dob TEXT DEFAULT '',
            gender TEXT DEFAULT 'Male',
            mobile TEXT NOT NULL,
            whatsapp TEXT DEFAULT '',
            email TEXT DEFAULT '',
            address TEXT DEFAULT '',
            school_college TEXT DEFAULT '',
            qualification TEXT DEFAULT '',
            prev_computer_knowledge TEXT DEFAULT 'Beginner',
            course_id INTEGER,
            course_name TEXT NOT NULL,
            admission_date TEXT NOT NULL,
            batch_id INTEGER,
            batch_name TEXT DEFAULT '',
            course_duration TEXT DEFAULT '3 Months',
            course_fees REAL DEFAULT 0,
            discount REAL DEFAULT 0,
            scholarship REAL DEFAULT 0,
            registration_fee REAL DEFAULT 0,
            total_payable REAL DEFAULT 0,
            advance_paid REAL DEFAULT 0,
            remaining_fees REAL DEFAULT 0,
            emergency_contact TEXT DEFAULT '',
            doc_notes TEXT DEFAULT '',
            doc_verified INTEGER DEFAULT 0,
            completion_pct INTEGER DEFAULT 0,
            chapter_progress TEXT DEFAULT '',
            practical_score REAL DEFAULT 0,
            assignment_score REAL DEFAULT 0,
            teacher_remarks TEXT DEFAULT '',
            strengths_weaknesses TEXT DEFAULT '',
            status TEXT DEFAULT 'Active',
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            student_pk INTEGER NOT NULL,
            student_id TEXT NOT NULL,
            student_name TEXT NOT NULL,
            batch_name TEXT DEFAULT '',
            att_date TEXT NOT NULL,
            status TEXT DEFAULT 'Present',
            via_qr INTEGER DEFAULT 0,
            notes TEXT DEFAULT '',
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_fee_payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            receipt_no TEXT NOT NULL,
            student_pk INTEGER NOT NULL,
            student_id TEXT NOT NULL,
            student_name TEXT NOT NULL,
            fee_type TEXT DEFAULT 'Monthly Fee',
            amount REAL NOT NULL,
            payment_mode TEXT DEFAULT 'Cash',
            due_date TEXT DEFAULT '',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_exams (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            exam_code TEXT NOT NULL,
            title TEXT NOT NULL,
            course_name TEXT NOT NULL,
            batch_name TEXT DEFAULT 'All Batches',
            exam_type TEXT DEFAULT 'Theory',
            exam_date TEXT NOT NULL,
            exam_time TEXT DEFAULT '10:00 AM',
            max_marks REAL DEFAULT 100,
            passing_marks REAL DEFAULT 40,
            status TEXT DEFAULT 'Scheduled',
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_exam_results (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            exam_id INTEGER NOT NULL,
            exam_title TEXT NOT NULL,
            student_pk INTEGER NOT NULL,
            student_id TEXT NOT NULL,
            student_name TEXT NOT NULL,
            course_name TEXT DEFAULT '',
            batch_name TEXT DEFAULT '',
            marks_obtained REAL DEFAULT 0,
            max_marks REAL DEFAULT 100,
            passing_marks REAL DEFAULT 40,
            percentage REAL DEFAULT 0,
            grade TEXT DEFAULT 'C',
            pass_status TEXT DEFAULT 'Pass',
            is_reexam INTEGER DEFAULT 0,
            remarks TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_question_bank (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            course_name TEXT NOT NULL,
            q_type TEXT DEFAULT 'MCQ',
            question_text TEXT NOT NULL,
            option_a TEXT DEFAULT '',
            option_b TEXT DEFAULT '',
            option_c TEXT DEFAULT '',
            option_d TEXT DEFAULT '',
            correct_answer TEXT DEFAULT '',
            marks REAL DEFAULT 2,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_materials (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            title TEXT NOT NULL,
            course_name TEXT NOT NULL,
            chapter TEXT DEFAULT '',
            material_type TEXT DEFAULT 'PDF Notes',
            file_path TEXT DEFAULT '',
            deadline TEXT DEFAULT '',
            is_assignment INTEGER DEFAULT 0,
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_assignment_submissions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            material_id INTEGER NOT NULL,
            material_title TEXT NOT NULL,
            student_id TEXT NOT NULL,
            student_name TEXT NOT NULL,
            submitted_date TEXT NOT NULL,
            marks REAL DEFAULT 0,
            evaluation_remarks TEXT DEFAULT '',
            status TEXT DEFAULT 'Submitted',
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_certificates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            cert_no TEXT NOT NULL,
            student_pk INTEGER NOT NULL,
            student_id TEXT NOT NULL,
            student_name TEXT NOT NULL,
            course_name TEXT NOT NULL,
            course_duration TEXT DEFAULT '',
            completion_date TEXT NOT NULL,
            exam_marks TEXT DEFAULT '',
            grade TEXT DEFAULT 'A',
            template_name TEXT DEFAULT 'Classic Forest & Gold',
            is_duplicate INTEGER DEFAULT 0,
            issued_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_lab_pcs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            pc_code TEXT NOT NULL,
            lab_name TEXT DEFAULT 'Lab-1',
            status TEXT DEFAULT 'Working',
            specs TEXT DEFAULT '',
            windows_version TEXT DEFAULT 'Windows 11 Pro',
            installed_software TEXT DEFAULT 'MS Office, TallyPrime, Python, VS Code, Photoshop',
            keyboard_mouse_status TEXT DEFAULT 'OK',
            monitor_status TEXT DEFAULT 'OK',
            internet_status TEXT DEFAULT 'Connected',
            last_maintenance TEXT DEFAULT '',
            repair_notes TEXT DEFAULT '',
            allocated_batch TEXT DEFAULT '',
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS coaching_notices (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            store_id INTEGER NOT NULL,
            title TEXT NOT NULL,
            category TEXT DEFAULT 'Announcement',
            message TEXT NOT NULL,
            notice_date TEXT NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY (store_id) REFERENCES stores(id) ON DELETE CASCADE
        );
        """
    )
    conn.commit()


def seed_coaching_defaults_for_store(conn: sqlite3.Connection, store_id: int) -> None:
    """Pre-load the 19 standard computer coaching courses for every store if not already present."""
    cnt = conn.execute("SELECT COUNT(*) FROM coaching_courses WHERE store_id=?", (store_id,)).fetchone()[0]
    if cnt > 0:
        return
    now = now_str()
    for code, name, cat, topics, dur, fees, tot_c, th_c, pr_c, prereq in DEFAULT_COACHING_COURSES:
        conn.execute(
            """
            INSERT INTO coaching_courses (
                store_id, course_code, name, category, topics, description, syllabus,
                duration, fees, total_classes, theory_classes, practical_classes, prerequisites, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (store_id, code, name, cat, topics, f"Comprehensive hands-on training in {name}.", topics, dur, fees, tot_c, th_c, pr_c, prereq, now),
        )
    # Starter CBT Question Bank
    starter_qs = [
        ("Basic Computer", "MCQ", "Which unit is known as the brain of the computer?", "RAM", "CPU", "Hard Disk", "Monitor", "B", 2),
        ("MS Office", "MCQ", "Which Excel function calculates the arithmetic mean of a range?", "SUM()", "COUNT()", "AVERAGE()", "MAX()", "C", 2),
        ("Python", "MCQ", "What is the output of print(2 ** 3) in Python?", "6", "8", "9", "5", "B", 2),
        ("Tally", "MCQ", "Which shortcut key is used to record a Sales Voucher in TallyPrime?", "F5", "F6", "F8", "F9", "C", 2),
        ("HTML & CSS", "MCQ", "Which HTML tag is used to create a hyperlink?", "<link>", "<a>", "<href>", "<url>", "B", 2),
    ]
    for q in starter_qs:
        conn.execute(
            "INSERT INTO coaching_question_bank (store_id, course_name, q_type, question_text, option_a, option_b, option_c, option_d, correct_answer, marks) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (store_id, *q),
        )
    conn.commit()


def seed_coaching_demo_data(conn: sqlite3.Connection, store_id: int) -> None:
    """Seed realistic coaching demo records for the demo store (admin) so Coaching Dashboard looks rich."""
    cnt = conn.execute("SELECT COUNT(*) FROM coaching_students WHERE store_id=?", (store_id,)).fetchone()[0]
    if cnt > 0:
        return
    now = now_str()
    today = today_str()
    # Demo Teachers
    conn.execute(
        "INSERT INTO coaching_teachers (store_id, teacher_code, name, mobile, email, qualification, specialization, assigned_courses, assigned_batches, monthly_salary, created_at) VALUES (?, 'TCH-01', 'Suman Banerjee', '9832100101', 'suman@karyasetu.in', 'MCA', 'Python, Web Dev & AI', 'Python, Web Development, AI Basics', 'Morning Python-A', 22000, ?)",
        (store_id, now),
    )
    conn.execute(
        "INSERT INTO coaching_teachers (store_id, teacher_code, name, mobile, email, qualification, specialization, assigned_courses, assigned_batches, monthly_salary, created_at) VALUES (?, 'TCH-02', 'Rituparna Paul', '9832100102', 'ritu@karyasetu.in', 'M.Com, PGDCA', 'TallyPrime, GST & MS Office', 'Tally, MS Office, Advanced Excel', 'Evening Tally-B', 18500, ?)",
        (store_id, now),
    )
    # Demo Batches
    c_py = conn.execute("SELECT id FROM coaching_courses WHERE store_id=? AND name='Python'", (store_id,)).fetchone()
    c_tl = conn.execute("SELECT id FROM coaching_courses WHERE store_id=? AND name='Tally'", (store_id,)).fetchone()
    b1_id = int(conn.execute(
        "INSERT INTO coaching_batches (store_id, batch_code, name, course_id, course_name, teacher_name, slot_type, timings, weekly_timetable, start_date, end_date, capacity, status, created_at) VALUES (?, 'BAT-101', 'Morning Python-A', ?, 'Python', 'Suman Banerjee', 'Morning', '08:30 AM - 10:00 AM', 'Mon, Wed, Fri', ?, '2027-04-05', 20, 'Active', ?)",
        (store_id, c_py["id"] if c_py else None, today, now),
    ).lastrowid)
    b2_id = int(conn.execute(
        "INSERT INTO coaching_batches (store_id, batch_code, name, course_id, course_name, teacher_name, slot_type, timings, weekly_timetable, start_date, end_date, capacity, status, created_at) VALUES (?, 'BAT-102', 'Evening Tally-B', ?, 'Tally', 'Rituparna Paul', 'Evening', '05:00 PM - 06:30 PM', 'Tue, Thu, Sat', ?, '2027-04-05', 25, 'Active', ?)",
        (store_id, c_tl["id"] if c_tl else None, today, now),
    ).lastrowid)
    # Demo Students
    s1_pk = int(conn.execute(
        """
        INSERT INTO coaching_students (
            store_id, student_id, full_name, father_name, mother_name, dob, gender,
            mobile, whatsapp, email, address, school_college, qualification,
            prev_computer_knowledge, course_id, course_name, admission_date,
            batch_id, batch_name, course_duration, course_fees, discount, scholarship,
            registration_fee, total_payable, advance_paid, remaining_fees,
            emergency_contact, doc_verified, completion_pct, practical_score, assignment_score,
            teacher_remarks, status, created_at
        ) VALUES (?, 'STU-2026-1001', 'Aritra Dey', 'Tapas Dey', 'Mita Dey', '2006-05-14', 'Male',
                  '9832551100', '9832551100', 'aritra@example.com', 'City Centre, Durgapur', 'DAV Model School', 'HS (Class 12)',
                  'Intermediate', ?, 'Python', ?, ?, 'Morning Python-A', '4 Months', 5500, 300, 0, 200, 5400, 3000, 2400,
                  '9832551199', 1, 68, 88, 90, 'Strong logic and neat code.', 'Active', ?)
        """,
        (store_id, c_py["id"] if c_py else None, today, b1_id, now),
    ).lastrowid)
    s2_pk = int(conn.execute(
        """
        INSERT INTO coaching_students (
            store_id, student_id, full_name, father_name, mother_name, dob, gender,
            mobile, whatsapp, email, address, school_college, qualification,
            prev_computer_knowledge, course_id, course_name, admission_date,
            batch_id, batch_name, course_duration, course_fees, discount, scholarship,
            registration_fee, total_payable, advance_paid, remaining_fees,
            emergency_contact, doc_verified, completion_pct, practical_score, assignment_score,
            teacher_remarks, status, created_at
        ) VALUES (?, 'STU-2026-1002', 'Sneha Mondal', 'Biplab Mondal', 'Ruma Mondal', '2004-09-22', 'Female',
                  '9434662211', '9434662211', 'sneha@example.com', 'Bidhannagar, Durgapur', 'Durgapur Govt College', 'B.Com 2nd Year',
                  'Basic', ?, 'Tally', ?, ?, 'Evening Tally-B', '4 Months', 4500, 0, 500, 200, 4200, 4200, 0,
                  '9434662200', 1, 100, 94, 92, 'Completed TallyPrime + GST with distinction.', 'Completed', ?)
        """,
        (store_id, c_tl["id"] if c_tl else None, today, b2_id, now),
    ).lastrowid)
    # Attendance today
    conn.execute("INSERT INTO coaching_attendance (store_id, student_pk, student_id, student_name, batch_name, att_date, status, via_qr) VALUES (?, ?, 'STU-2026-1001', 'Aritra Dey', 'Morning Python-A', ?, 'Present', 1)", (store_id, s1_pk, today))
    conn.execute("INSERT INTO coaching_attendance (store_id, student_pk, student_id, student_name, batch_name, att_date, status, via_qr) VALUES (?, ?, 'STU-2026-1002', 'Sneha Mondal', 'Evening Tally-B', ?, 'Present', 0)", (store_id, s2_pk, today))
    # Fee Receipts today
    conn.execute("INSERT INTO coaching_fee_payments (store_id, receipt_no, student_pk, student_id, student_name, fee_type, amount, payment_mode, due_date, notes, created_at) VALUES (?, 'FEE-1001', ?, 'STU-2026-1001', 'Aritra Dey', 'Admission Fee', 3000, 'UPI', '', 'Initial installment', ?)", (store_id, s1_pk, now))
    conn.execute("INSERT INTO coaching_fee_payments (store_id, receipt_no, student_pk, student_id, student_name, fee_type, amount, payment_mode, due_date, notes, created_at) VALUES (?, 'FEE-1002', ?, 'STU-2026-1002', 'Sneha Mondal', 'One-Time Payment', 4200, 'Cash', '', 'Full course fee', ?)", (store_id, s2_pk, now))
    # Upcoming Exam & Result
    ex_id = int(conn.execute("INSERT INTO coaching_exams (store_id, exam_code, title, course_name, batch_name, exam_type, exam_date, exam_time, max_marks, passing_marks, status, created_at) VALUES (?, 'EXM-101', 'Python Mid-Term Practical & CBT', 'Python', 'Morning Python-A', 'Computer-Based Test', ?, '10:00 AM', 100, 40, 'Scheduled', ?)", (store_id, (datetime.date.today() + datetime.timedelta(days=5)).isoformat(), now)).lastrowid)
    conn.execute("INSERT INTO coaching_exam_results (store_id, exam_id, exam_title, student_pk, student_id, student_name, course_name, batch_name, marks_obtained, max_marks, passing_marks, percentage, grade, pass_status, created_at) VALUES (?, ?, 'Tally Final Practical Exam', ?, 'STU-2026-1002', 'Sneha Mondal', 'Tally', 'Evening Tally-B', 92, 100, 40, 92.0, 'A+', 'Pass', ?)", (store_id, ex_id, s2_pk, now))
    # Certificate
    conn.execute("INSERT INTO coaching_certificates (store_id, cert_no, student_pk, student_id, student_name, course_name, course_duration, completion_date, exam_marks, grade, template_name, issued_at) VALUES (?, 'CERT-2026-1001', ?, 'STU-2026-1002', 'Sneha Mondal', 'Tally', '4 Months', ?, '92/100 (92%)', 'A+', 'Classic Forest & Gold', ?)", (store_id, s2_pk, today, now))
    # Computer Lab PCs
    for i in range(1, 7):
        st = "Faulty" if i == 6 else "Working"
        conn.execute(
            "INSERT INTO coaching_lab_pcs (store_id, pc_code, lab_name, status, specs, windows_version, installed_software, keyboard_mouse_status, monitor_status, internet_status, last_maintenance, repair_notes, allocated_batch) VALUES (?, ?, 'Main Lab-1', ?, 'Intel i5, 8GB RAM, 256GB SSD', 'Windows 11 Pro', 'MS Office, TallyPrime, Python 3.11, VS Code, Photoshop', 'OK', 'OK', 'Connected', ?, ?, 'Morning Python-A')",
            (store_id, f"LAB1-PC0{i}", st, today, "SMPS fan noise — scheduled replacement" if st == "Faulty" else "All systems healthy"),
        )
    # Notice Board
    conn.execute("INSERT INTO coaching_notices (store_id, title, category, message, notice_date, created_at) VALUES (?, 'Certificate Distribution Ceremony', 'Certificate', 'All completed Tally & MS Office students can collect their QR-verified certificates this Saturday at 11:00 AM.', ?, ?)", (store_id, today, now))
    conn.commit()


def compute_grade(percentage: float, passed: bool) -> str:
    if not passed:
        return "F"
    if percentage >= 90:
        return "A+"
    if percentage >= 80:
        return "A"
    if percentage >= 70:
        return "B+"
    if percentage >= 60:
        return "B"
    if percentage >= 50:
        return "C"
    return "D"


class CoachingDocumentEngine:
    """Generates Coaching Admission Forms, Student ID Cards, Fee Receipts, Result Cards, Attendance Sheets, Certificates & Bulk Excel Imports."""

    @staticmethod
    def generate_admission_pdf(store: Dict[str, Any], student: Dict[str, Any], out_path: Path) -> Tuple[bool, str]:
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab is not installed."
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            doc = SimpleDocTemplate(str(out_path), pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=14 * mm, bottomMargin=14 * mm)
            styles = getSampleStyleSheet()
            title_s = ParagraphStyle("AdmT", parent=styles["Heading1"], fontSize=17, textColor=rl_colors.HexColor("#102B2A"))
            body_s = ParagraphStyle("AdmB", parent=styles["Normal"], fontSize=9.5, leading=13)
            story: List[Any] = [
                Paragraph(f"<b>{store.get('store_name', APP_NAME)} — STUDENT ADMISSION FORM & RECEIPT</b>", title_s),
                Paragraph(f"{store.get('address', '')} | Ph: {store.get('mobile', '')}", body_s),
                Spacer(1, 10),
            ]
            rows = [
                ["Student ID", student["student_id"], "Admission Date", student["admission_date"]],
                ["Full Name", student["full_name"], "Gender / DOB", f"{student['gender']} / {student['dob']}"],
                ["Father's Name", student["father_name"], "Mother's Name", student["mother_name"]],
                ["Mobile", student["mobile"], "WhatsApp", student["whatsapp"]],
                ["Email", student["email"], "Emergency Contact", student["emergency_contact"]],
                ["School / College", student["school_college"], "Qualification", student["qualification"]],
                ["Course", student["course_name"], "Batch", student["batch_name"]],
                ["Duration", student["course_duration"], "Course Fees", f"Rs. {float(student['course_fees']):,.2f}"],
                ["Discount / Scholarship", f"Rs. {float(student['discount']) + float(student['scholarship']):,.2f}", "Reg. Fee", f"Rs. {float(student['registration_fee']):,.2f}"],
                ["Total Payable", f"Rs. {float(student['total_payable']):,.2f}", "Advance Paid", f"Rs. {float(student['advance_paid']):,.2f}"],
                ["Remaining Balance", f"Rs. {float(student['remaining_fees']):,.2f}", "Address", student["address"]],
            ]
            tbl = RLTable(rows, colWidths=[34 * mm, 56 * mm, 34 * mm, 56 * mm])
            tbl.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, rl_colors.HexColor("#CBD5E1")),
                ("BACKGROUND", (0, 0), (0, -1), rl_colors.HexColor("#EBF2F0")),
                ("BACKGROUND", (2, 0), (2, -1), rl_colors.HexColor("#EBF2F0")),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]))
            story.append(tbl)
            story.append(Spacer(1, 12))
            qr_p = ASSETS_DIR / f"qr_{student['student_id']}.png"
            if generate_qr_image(f"STU:{student['student_id']}|{student['full_name']}|{student['course_name']}", qr_p):
                story.append(RLImage(str(qr_p), width=28 * mm, height=28 * mm))
            story.append(Spacer(1, 14))
            story.append(Paragraph("Student Signature: ________________________        Authorized Signatory: ________________________", body_s))
            doc.build(story)
            return True, str(out_path)
        except Exception as exc:
            return False, str(exc)

    @staticmethod
    def generate_student_id_card_pdf(store: Dict[str, Any], student: Dict[str, Any], out_path: Path) -> Tuple[bool, str]:
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab is not installed."
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            card_size = (86 * mm, 54 * mm)
            doc = SimpleDocTemplate(str(out_path), pagesize=card_size, leftMargin=4 * mm, rightMargin=4 * mm, topMargin=3 * mm, bottomMargin=3 * mm)
            styles = getSampleStyleSheet()
            hdr_s = ParagraphStyle("IDH", parent=styles["Normal"], fontSize=8.5, textColor=rl_colors.white, alignment=1, leading=10)
            txt_s = ParagraphStyle("IDT", parent=styles["Normal"], fontSize=6.8, leading=9)
            story: List[Any] = []
            banner = RLTable([[Paragraph(f"<b>{store.get('store_name', APP_NAME)}</b><br/>STUDENT IDENTITY CARD", hdr_s)]], colWidths=[78 * mm])
            banner.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), rl_colors.HexColor("#102B2A")), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
            story.append(banner)
            story.append(Spacer(1, 3))

            valid_until = (datetime.date.today() + datetime.timedelta(days=365)).isoformat()
            info_html = (
                f"<b>Name:</b> {student['full_name']}<br/>"
                f"<b>ID:</b> {student['student_id']}<br/>"
                f"<b>Course:</b> {student['course_name']}<br/>"
                f"<b>Batch:</b> {student['batch_name']}<br/>"
                f"<b>Adm:</b> {student['admission_date']} | <b>Valid:</b> {valid_until}<br/>"
                f"<b>Ph:</b> {store.get('mobile', '')}"
            )
            qr_p = ASSETS_DIR / f"qr_id_{student['student_id']}.png"
            qr_cell: Any = ""
            if generate_qr_image(student["student_id"], qr_p):
                qr_cell = RLImage(str(qr_p), width=19 * mm, height=19 * mm)
            body_tbl = RLTable([[Paragraph(info_html, txt_s), qr_cell]], colWidths=[56 * mm, 22 * mm])
            body_tbl.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
            story.append(body_tbl)
            doc.build(story)
            return True, str(out_path)
        except Exception as exc:
            return False, str(exc)

    @staticmethod
    def generate_fee_receipt_pdf(store: Dict[str, Any], payment: Dict[str, Any], remaining: float, out_path: Path) -> Tuple[bool, str]:
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab is not installed."
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            doc = SimpleDocTemplate(str(out_path), pagesize=A4, leftMargin=16 * mm, rightMargin=16 * mm, topMargin=16 * mm, bottomMargin=16 * mm)
            styles = getSampleStyleSheet()
            story: List[Any] = [
                Paragraph(f"<b>{store.get('store_name', APP_NAME)} — COACHING FEE RECEIPT</b>", styles["Heading1"]),
                Paragraph(f"{store.get('address', '')} | Ph: {store.get('mobile', '')}", styles["Normal"]),
                Spacer(1, 10),
            ]
            rows = [
                ["Receipt No", payment["receipt_no"], "Date", payment["created_at"][:16]],
                ["Student ID", payment["student_id"], "Student Name", payment["student_name"]],
                ["Fee Type", payment["fee_type"], "Payment Mode", payment["payment_mode"]],
                ["Amount Paid", f"Rs. {float(payment['amount']):,.2f}", "Remaining Balance", f"Rs. {remaining:,.2f}"],
                ["Notes", payment.get("notes", "-"), "Status", "PAID"],
            ]
            tbl = RLTable(rows, colWidths=[34 * mm, 56 * mm, 36 * mm, 52 * mm])
            tbl.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, rl_colors.HexColor("#CBD5E1")),
                ("BACKGROUND", (0, 0), (0, -1), rl_colors.HexColor("#EBF2F0")),
                ("BACKGROUND", (2, 0), (2, -1), rl_colors.HexColor("#EBF2F0")),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            story.append(tbl)
            story.append(Spacer(1, 12))
            qr_p = ASSETS_DIR / f"qr_{payment['receipt_no']}.png"
            if generate_qr_image(f"FEE:{payment['receipt_no']}|STU:{payment['student_id']}|AMT:{payment['amount']}", qr_p):
                story.append(RLImage(str(qr_p), width=26 * mm, height=26 * mm))
            doc.build(story)
            return True, str(out_path)
        except Exception as exc:
            return False, str(exc)

    @staticmethod
    def generate_result_card_pdf(store: Dict[str, Any], result: Dict[str, Any], out_path: Path) -> Tuple[bool, str]:
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab is not installed."
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            doc = SimpleDocTemplate(str(out_path), pagesize=A4, leftMargin=16 * mm, rightMargin=16 * mm, topMargin=16 * mm, bottomMargin=16 * mm)
            styles = getSampleStyleSheet()
            story: List[Any] = [
                Paragraph(f"<b>{store.get('store_name', APP_NAME)} — EXAMINATION RESULT CARD</b>", styles["Heading1"]),
                Paragraph(f"{store.get('address', '')} | Ph: {store.get('mobile', '')}", styles["Normal"]),
                Spacer(1, 10),
            ]
            rows = [
                ["Student ID", result["student_id"], "Student Name", result["student_name"]],
                ["Course", result["course_name"], "Batch", result["batch_name"]],
                ["Examination", result["exam_title"], "Date", result["created_at"][:10]],
                ["Marks Obtained", f"{result['marks_obtained']} / {result['max_marks']}", "Passing Marks", str(result["passing_marks"])],
                ["Percentage", f"{float(result['percentage']):.2f}%", "Grade", result["grade"]],
                ["Result Status", result["pass_status"].upper(), "Remarks", result.get("remarks", "-")],
            ]
            tbl = RLTable(rows, colWidths=[34 * mm, 56 * mm, 34 * mm, 54 * mm])
            tbl.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, rl_colors.HexColor("#CBD5E1")),
                ("BACKGROUND", (0, 0), (0, -1), rl_colors.HexColor("#EBF2F0")),
                ("BACKGROUND", (2, 0), (2, -1), rl_colors.HexColor("#EBF2F0")),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            story.append(tbl)
            doc.build(story)
            return True, str(out_path)
        except Exception as exc:
            return False, str(exc)

    @staticmethod
    def generate_certificate_pdf(store: Dict[str, Any], cert: Dict[str, Any], out_path: Path) -> Tuple[bool, str]:
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab is not installed."
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            landscape_a4 = (A4[1], A4[0])
            doc = SimpleDocTemplate(str(out_path), pagesize=landscape_a4, leftMargin=20 * mm, rightMargin=20 * mm, topMargin=18 * mm, bottomMargin=18 * mm)
            styles = getSampleStyleSheet()
            accent = "#102B2A" if "Forest" in cert.get("template_name", "") else ("#16866E" if "Emerald" in cert.get("template_name", "") else "#1E3A8A")
            c_title = ParagraphStyle("CT", parent=styles["Heading1"], fontSize=26, alignment=1, textColor=rl_colors.HexColor(accent), spaceAfter=6)
            c_sub = ParagraphStyle("CS", parent=styles["Normal"], fontSize=13, alignment=1, textColor=rl_colors.HexColor("#D7AE62"), spaceAfter=12)
            c_name = ParagraphStyle("CN", parent=styles["Heading1"], fontSize=24, alignment=1, textColor=rl_colors.HexColor("#16866E"), spaceAfter=10)
            c_body = ParagraphStyle("CB", parent=styles["Normal"], fontSize=12, alignment=1, leading=18)

            dup_tag = " (DUPLICATE COPY)" if cert.get("is_duplicate") else ""
            story: List[Any] = [
                Paragraph(f"<b>{store.get('store_name', APP_NAME).upper()}</b>", c_title),
                Paragraph(f"CERTIFICATE OF COURSE COMPLETION{dup_tag}", c_sub),
                Paragraph("This is proudly presented to", c_body),
                Spacer(1, 6),
                Paragraph(f"<b>{cert['student_name']}</b>", c_name),
                Paragraph(
                    f"bearing Student ID <b>{cert['student_id']}</b> for successfully completing the course<br/>"
                    f"<b>{cert['course_name']}</b> (Duration: {cert['course_duration']})<br/>"
                    f"on <b>{cert['completion_date']}</b> with Marks: <b>{cert['exam_marks']}</b> and Grade: <b>{cert['grade']}</b>.",
                    c_body,
                ),
                Spacer(1, 14),
            ]
            qr_p = ASSETS_DIR / f"qr_{cert['cert_no']}.png"
            qr_el: Any = ""
            if generate_qr_image(f"CERT:{cert['cert_no']}|STU:{cert['student_id']}|COURSE:{cert['course_name']}|GRADE:{cert['grade']}", qr_p):
                qr_el = RLImage(str(qr_p), width=26 * mm, height=26 * mm)

            foot = RLTable(
                [[
                    Paragraph(f"<b>Certificate No:</b> {cert['cert_no']}<br/><b>Issued:</b> {cert['issued_at'][:10]}", styles["Normal"]),
                    qr_el,
                    Paragraph(f"____________________________<br/><b>{store.get('owner_name', 'Director')}</b><br/>Director / CEO, {store.get('store_name', APP_NAME)}", ParagraphStyle("Sig", parent=styles["Normal"], alignment=1)),
                ]],
                colWidths=[85 * mm, 80 * mm, 85 * mm],
            )
            foot.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (1, 0), (1, 0), "CENTER")]))
            story.append(foot)
            doc.build(story)
            return True, str(out_path)
        except Exception as exc:
            return False, str(exc)

    @staticmethod
    def import_students_from_excel(conn: sqlite3.Connection, store_id: int, xlsx_path: str) -> Tuple[bool, str, int]:
        if not OPENPYXL_AVAILABLE:
            return False, "OpenPyXL is not installed.", 0
        try:
            wb = openpyxl.load_workbook(xlsx_path, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            if len(rows) < 2:
                return False, "Excel file has no student data rows.", 0
            headers = [str(h or "").strip().lower() for h in rows[0]]
            count = 0
            now = now_str()
            today = today_str()
            base_cnt = conn.execute("SELECT COUNT(*) FROM coaching_students WHERE store_id=?", (store_id,)).fetchone()[0]
            for r in rows[1:]:
                if not r or not r[0]:
                    continue
                rmap = {headers[i]: (r[i] if i < len(r) else "") for i in range(len(headers))}
                name = str(rmap.get("full_name") or rmap.get("name") or r[0]).strip()
                mobile = str(rmap.get("mobile") or (r[1] if len(r) > 1 else "")).strip()
                course = str(rmap.get("course") or rmap.get("course_name") or (r[2] if len(r) > 2 else "Basic Computer")).strip()
                batch = str(rmap.get("batch") or rmap.get("batch_name") or (r[3] if len(r) > 3 else "General Batch")).strip()
                fees = float(rmap.get("fees") or rmap.get("course_fees") or (r[4] if len(r) > 4 and r[4] else 2000))
                sid_code = f"STU-{datetime.date.today().year}-{1001 + base_cnt + count}"
                conn.execute(
                    """
                    INSERT INTO coaching_students (
                        store_id, student_id, full_name, mobile, whatsapp, course_name,
                        admission_date, batch_name, course_fees, total_payable, remaining_fees, status, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Active', ?)
                    """,
                    (store_id, sid_code, name, mobile, mobile, course, today, batch, fees, fees, fees, now),
                )
                count += 1
            conn.commit()
            return True, f"Successfully imported {count} students from Excel.", count
        except Exception as exc:
            return False, f"Import failed: {exc}", 0


# ===========================================================================
# PART 4: UI HELPERS, 30-SECOND ANIMATED SPLASH SCREEN & AUTHENTICATION SYSTEM
# ===========================================================================
if PYSIDE6_AVAILABLE:

    def style_table(table: QTableWidget, headers: List[str], stretch_col: int = -1) -> None:
        table.setColumnCount(len(headers))
        table.setHorizontalHeaderLabels(headers)
        table.setAlternatingRowColors(True)
        table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        table.verticalHeader().setVisible(False)
        table.verticalHeader().setDefaultSectionSize(38)
        table.setSortingEnabled(True)
        hdr = table.horizontalHeader()
        hdr.setHighlightSections(False)
        hdr.setStretchLastSection(stretch_col < 0)
        for i in range(len(headers)):
            mode = QHeaderView.ResizeMode.Stretch if i == stretch_col else QHeaderView.ResizeMode.ResizeToContents
            hdr.setSectionResizeMode(i, mode)

    def make_status_badge(status: str) -> QLabel:
        bg, fg = STATUS_COLORS.get(status, ("#E2E8F0", "#334155"))
        lbl = QLabel(status)
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl.setStyleSheet(
            f"background-color: {bg}; color: {fg}; font-weight: 700; "
            f"font-size: 11px; border-radius: 10px; padding: 3px 10px; margin: 4px;"
        )
        return lbl

    def set_row_id(table: QTableWidget, row: int, record_id: Any) -> None:
        item = table.item(row, 0)
        if item is not None:
            item.setData(Qt.ItemDataRole.UserRole, record_id)

    def get_selected_row_id(table: QTableWidget) -> Optional[Any]:
        row = table.currentRow()
        if row < 0:
            return None
        item = table.item(row, 0)
        return item.data(Qt.ItemDataRole.UserRole) if item else None

    class ToastBanner(QFrame):
        """Smooth floating toast notification inside the main window."""

        def __init__(self, parent: QWidget) -> None:
            super().__init__(parent)
            self.setWindowFlags(Qt.WindowType.FramelessWindowHint)
            self.setStyleSheet(
                "QFrame { background-color: #102B2A; border: 1px solid #D7AE62; border-radius: 10px; }"
                "QLabel { color: #FFFFFF; font-weight: 600; font-size: 13px; background: transparent; }"
            )
            lay = QHBoxLayout(self)
            lay.setContentsMargins(16, 10, 16, 10)
            self.lbl = QLabel("")
            lay.addWidget(self.lbl)
            self.hide()
            self._timer = QTimer(self)
            self._timer.setSingleShot(True)
            self._timer.timeout.connect(self.hide)

        def show_toast(self, message: str, duration_ms: int = 3200) -> None:
            self.lbl.setText(message)
            self.adjustSize()
            p = self.parentWidget()
            if p:
                x = max(20, p.width() - self.width() - 28)
                y = max(20, p.height() - self.height() - 36)
                self.move(x, y)
            self.raise_()
            self.show()
            self._timer.start(duration_ms)

    # -----------------------------------------------------------------------
    # 30-SECOND ANIMATED SPLASH SCREEN
    # -----------------------------------------------------------------------
    class SplashScreen(QWidget):
        """
        Beautiful 30-second animated module-loading splash screen with custom
        QPainter orbital brand emblem, animated progress bar, live module
        download status messages, and clean transition into AuthWindow.
        """

        finished = Signal()

        DURATION_MS = 30_000  # Exact 30 seconds as requested
        TICK_MS = 60

        STAGES = [
            (0, "Initializing KaryaSetu Enterprise Core Engine..."),
            (8, "Downloading & verifying local SQLite WAL database engine..."),
            (16, "Loading cryptographic PBKDF2-SHA256 multi-store security..."),
            (25, "Configuring Computer, Laptop & Custom PC inventory modules..."),
            (35, "Loading Printer Sales, Refilling & Servicing diagnostics..."),
            (45, "Initializing 10-Stage Repair Workshop & Job ID tracker..."),
            (55, "Preparing Online Digital Services & Printing Rate Matrix..."),
            (65, "Loading High-Speed Billing POS, GST & Thermal/A4 Engine..."),
            (75, "Mounting CRM Khata Ledger, Suppliers & Cashbook Analytics..."),
            (84, "Integrating PDF Merge/Split, Passport Photo & QR/Barcode Suite..."),
            (92, "Applying Deep Forest Green & Gold Premium UI Theme..."),
            (98, "Finalizing workspace & launching Secure Login Portal..."),
        ]

        def __init__(self) -> None:
            super().__init__()
            self.setWindowFlags(
                Qt.WindowType.FramelessWindowHint | Qt.WindowType.WindowStaysOnTopHint
            )
            self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
            self.setFixedSize(760, 460)
            self._elapsed_ms = 0
            self._angle = 0.0
            self._pulse = 0.0
            self._particles = [
                [random.uniform(40, 720), random.uniform(40, 420), random.uniform(0.4, 1.4), random.uniform(1.5, 3.8)]
                for _ in range(28)
            ]

            self._timer = QTimer(self)
            self._timer.timeout.connect(self._on_tick)

            # Center on primary screen
            screen = QApplication.primaryScreen()
            if screen:
                geo = screen.availableGeometry()
                self.move((geo.width() - self.width()) // 2, (geo.height() - self.height()) // 2)

        def start(self) -> None:
            self.show()
            self._timer.start(self.TICK_MS)

        def _current_stage_text(self, pct: float) -> str:
            msg = self.STAGES[0][1]
            for threshold, text in self.STAGES:
                if pct >= threshold:
                    msg = text
            return msg

        def _on_tick(self) -> None:
            self._elapsed_ms += self.TICK_MS
            self._angle = (self._angle + 3.2) % 360.0
            self._pulse = (self._pulse + 0.08) % (2 * math.pi)
            for p in self._particles:
                p[1] -= p[2]
                if p[1] < 24:
                    p[1] = 436
                    p[0] = random.uniform(40, 720)
            self.update()
            if self._elapsed_ms >= self.DURATION_MS:
                self._timer.stop()
                self.close()
                self.finished.emit()

        def paintEvent(self, event: Any) -> None:
            painter = QPainter(self)
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)

            rect = QRectF(10, 10, self.width() - 20, self.height() - 20)
            path = QPainterPath()
            path.addRoundedRect(rect, 22, 22)

            # Rich Deep Forest Green background gradient
            grad = QLinearGradient(rect.topLeft(), rect.bottomRight())
            grad.setColorAt(0.0, QColor("#0B201F"))
            grad.setColorAt(0.55, QColor("#102B2A"))
            grad.setColorAt(1.0, QColor("#15453E"))
            painter.fillPath(path, grad)

            # Gold outer border
            painter.setPen(QPen(QColor("#D7AE62"), 2))
            painter.drawPath(path)

            # Animated floating ambient particles
            painter.setPen(Qt.PenStyle.NoPen)
            for px, py, _, radius in self._particles:
                painter.setBrush(QColor(215, 174, 98, 55))
                painter.drawEllipse(QPointF(px, py), radius, radius)

            # Animated orbital logo emblem in upper center
            cx, cy = self.width() / 2.0, 148.0
            pulse_r = 56 + 5 * math.sin(self._pulse)
            glow = QRadialGradient(QPointF(cx, cy), pulse_r + 22)
            glow.setColorAt(0.0, QColor(22, 134, 110, 110))
            glow.setColorAt(1.0, QColor(22, 134, 110, 0))
            painter.setBrush(glow)
            painter.drawEllipse(QPointF(cx, cy), pulse_r + 22, pulse_r + 22)

            # Rotating emerald & gold arcs
            painter.save()
            painter.translate(cx, cy)
            painter.rotate(self._angle)
            painter.setPen(QPen(QColor("#D7AE62"), 3.5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            painter.drawArc(QRectF(-52, -52, 104, 104), 0, 110 * 16)
            painter.drawArc(QRectF(-52, -52, 104, 104), 180 * 16, 110 * 16)
            painter.rotate(-self._angle * 1.7)
            painter.setPen(QPen(QColor("#16866E"), 4.0, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            painter.drawArc(QRectF(-40, -40, 80, 80), 40 * 16, 140 * 16)
            painter.restore()

            # Inner emblem circle + KS monogram
            painter.setBrush(QColor("#102B2A"))
            painter.setPen(QPen(QColor("#D7AE62"), 2))
            painter.drawEllipse(QPointF(cx, cy), 32, 32)
            painter.setPen(QColor("#FFFFFF"))
            painter.setFont(QFont("Segoe UI", 20, QFont.Weight.Bold))
            painter.drawText(QRectF(cx - 32, cy - 32, 64, 64), Qt.AlignmentFlag.AlignCenter, "KS")

            # Brand Name & Tagline
            painter.setPen(QColor("#FFFFFF"))
            painter.setFont(QFont("Segoe UI", 28, QFont.Weight.Bold))
            painter.drawText(QRectF(40, 214, self.width() - 80, 44), Qt.AlignmentFlag.AlignCenter, APP_NAME)

            painter.setPen(QColor("#D7AE62"))
            painter.setFont(QFont("Segoe UI", 12, QFont.Weight.DemiBold))
            painter.drawText(QRectF(40, 258, self.width() - 80, 28), Qt.AlignmentFlag.AlignCenter, APP_TAGLINE)

            # Progress Bar
            pct = min(100.0, (self._elapsed_ms / self.DURATION_MS) * 100.0)
            rem_sec = max(0, int(math.ceil((self.DURATION_MS - self._elapsed_ms) / 1000.0)))
            bar_x, bar_y, bar_w, bar_h = 80, 322, self.width() - 160, 14

            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor("#1C3E3C"))
            painter.drawRoundedRect(QRectF(bar_x, bar_y, bar_w, bar_h), 7, 7)

            fill_w = max(14.0, bar_w * (pct / 100.0))
            bar_grad = QLinearGradient(bar_x, bar_y, bar_x + fill_w, bar_y)
            bar_grad.setColorAt(0.0, QColor("#16866E"))
            bar_grad.setColorAt(1.0, QColor("#D7AE62"))
            painter.setBrush(bar_grad)
            painter.drawRoundedRect(QRectF(bar_x, bar_y, fill_w, bar_h), 7, 7)

            # Live Status Message & Percentage / Remaining Time
            painter.setPen(QColor("#D6ECE8"))
            painter.setFont(QFont("Segoe UI", 10))
            painter.drawText(QRectF(bar_x, 344, bar_w - 130, 24), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, self._current_stage_text(pct))

            painter.setPen(QColor("#D7AE62"))
            painter.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
            painter.drawText(QRectF(bar_x + bar_w - 140, 344, 140, 24), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, f"{int(pct)}%  ({rem_sec}s)")

            # Footer Version & Copyright
            painter.setPen(QColor("#82A5A1"))
            painter.setFont(QFont("Segoe UI", 9))
            painter.drawText(QRectF(40, 405, self.width() - 80, 26), Qt.AlignmentFlag.AlignCenter, f"Version {APP_VERSION}  |  {APP_COPYRIGHT}")

    # -----------------------------------------------------------------------
    # FORGOT PASSWORD DIALOG
    # -----------------------------------------------------------------------
    class ForgotPasswordDialog(QDialog):
        def __init__(self, db: DatabaseManager, prefill_user: str = "", parent: Optional[QWidget] = None) -> None:
            super().__init__(parent)
            self.db = db
            self.setWindowTitle(f"{APP_NAME} — Password Recovery")
            self.setMinimumWidth(440)
            lay = QVBoxLayout(self)
            lay.setSpacing(12)
            lay.setContentsMargins(24, 24, 24, 24)

            title = QLabel("Reset Your Store Password")
            title.setObjectName("SectionTitle")
            lay.addWidget(title)

            info = QLabel("Verify your Username, registered Mobile Number, and Recovery PIN to set a new password.")
            info.setObjectName("Muted")
            info.setWordWrap(True)
            lay.addWidget(info)

            form = QFormLayout()
            form.setSpacing(10)
            self.txt_user = QLineEdit(prefill_user)
            self.txt_user.setPlaceholderText("Enter store username")
            self.txt_mobile = QLineEdit()
            self.txt_mobile.setPlaceholderText("Registered 10-digit mobile number")
            self.txt_pin = QLineEdit()
            self.txt_pin.setPlaceholderText("4–6 digit Recovery PIN (demo: 2026)")
            self.txt_pin.setEchoMode(QLineEdit.EchoMode.Password)
            self.txt_new_pw = QLineEdit()
            self.txt_new_pw.setPlaceholderText("New password (min 6 characters)")
            self.txt_new_pw.setEchoMode(QLineEdit.EchoMode.Password)
            self.txt_confirm_pw = QLineEdit()
            self.txt_confirm_pw.setPlaceholderText("Confirm new password")
            self.txt_confirm_pw.setEchoMode(QLineEdit.EchoMode.Password)

            form.addRow("Username:", self.txt_user)
            form.addRow("Mobile Number:", self.txt_mobile)
            form.addRow("Recovery PIN:", self.txt_pin)
            form.addRow("New Password:", self.txt_new_pw)
            form.addRow("Confirm Password:", self.txt_confirm_pw)
            lay.addLayout(form)

            self.lbl_err = QLabel("")
            self.lbl_err.setStyleSheet("color: #DC2626; font-weight: 600;")
            self.lbl_err.setWordWrap(True)
            lay.addWidget(self.lbl_err)

            btns = QHBoxLayout()
            btn_cancel = QPushButton("Cancel")
            btn_cancel.clicked.connect(self.reject)
            btn_reset = QPushButton("Reset Password")
            btn_reset.setObjectName("PrimaryBtn")
            btn_reset.clicked.connect(self._do_reset)
            btns.addStretch()
            btns.addWidget(btn_cancel)
            btns.addWidget(btn_reset)
            lay.addLayout(btns)

        def _do_reset(self) -> None:
            pw1 = self.txt_new_pw.text()
            pw2 = self.txt_confirm_pw.text()
            if pw1 != pw2:
                self.lbl_err.setText("New password and confirmation do not match.")
                return
            ok, msg = self.db.reset_password(
                self.txt_user.text(),
                self.txt_mobile.text(),
                self.txt_pin.text(),
                pw1,
            )
            if not ok:
                self.lbl_err.setText(msg)
                return
            QMessageBox.information(self, "Password Reset", msg)
            self.accept()

    # -----------------------------------------------------------------------
    # WELCOME / LOGIN / REGISTRATION WINDOW
    # -----------------------------------------------------------------------
    class AuthWindow(QWidget):
        """
        Modern two-column Welcome, Existing User Login, New User Store Account
        Registration, and Registration Success window.
        """

        login_successful = Signal(dict)

        def __init__(self, db: DatabaseManager) -> None:
            super().__init__()
            self.db = db
            self.prefs = load_prefs()
            self.setWindowTitle(f"{APP_NAME} — {APP_TAGLINE}")
            self.setMinimumSize(1040, 680)
            self._build_ui()
            self._load_remembered_user()

        def _build_ui(self) -> None:
            root = QHBoxLayout(self)
            root.setContentsMargins(0, 0, 0, 0)
            root.setSpacing(0)

            # LEFT BRAND PANEL
            brand = QFrame()
            brand.setFixedWidth(410)
            brand.setStyleSheet(
                """
                QFrame {
                    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                        stop:0 #0A1D1C, stop:0.55 #102B2A, stop:1 #15453E);
                    border: none;
                }
                """
            )
            bl = QVBoxLayout(brand)
            bl.setContentsMargins(36, 44, 36, 32)
            bl.setSpacing(14)

            badge = QLabel("ENTERPRISE ERP & WORKSHOP SUITE")
            badge.setObjectName("GoldBadge")
            badge.setFixedWidth(230)
            badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
            bl.addWidget(badge)

            logo_lbl = QLabel(APP_NAME)
            logo_lbl.setStyleSheet("color: #FFFFFF; font-size: 36px; font-weight: 800; letter-spacing: 2px;")
            bl.addWidget(logo_lbl)

            tag_lbl = QLabel(APP_TAGLINE)
            tag_lbl.setStyleSheet("color: #D7AE62; font-size: 15px; font-weight: 600;")
            tag_lbl.setWordWrap(True)
            bl.addWidget(tag_lbl)

            bl.addSpacing(18)

            highlights = [
                "✓  Multi-Store Isolated SQLite Architecture",
                "✓  Computer, Laptop & Printer Sales + Custom PC Builder",
                "✓  10-Stage Repair Workshop & Printer Servicing",
                "✓  Online Digital Services, Printing & Photocopy POS",
                "✓  Fast GST Billing, Thermal/A4 PDF & QR Tracking",
                "✓  Built-in PDF Merge/Split & Passport Photo Studio",
                "✓  100% Offline, Fast & PBKDF2-SHA256 Secured",
            ]
            for h in highlights:
                hl = QLabel(h)
                hl.setStyleSheet("color: #D6ECE8; font-size: 13px; padding: 3px 0;")
                hl.setWordWrap(True)
                bl.addWidget(hl)

            bl.addStretch()

            demo_box = QFrame()
            demo_box.setStyleSheet("background-color: rgba(255,255,255,0.07); border: 1px solid rgba(215,174,98,0.45); border-radius: 10px;")
            dbl = QVBoxLayout(demo_box)
            dbl.setContentsMargins(14, 10, 14, 10)
            d1 = QLabel("Quick Demo Access")
            d1.setStyleSheet("color: #D7AE62; font-weight: 700; font-size: 12px;")
            d2 = QLabel("Username: admin   |   Password: Admin@123\nOr create your own separate store account!")
            d2.setStyleSheet("color: #E2F1EE; font-size: 12px;")
            dbl.addWidget(d1)
            dbl.addWidget(d2)
            bl.addWidget(demo_box)

            ver_lbl = QLabel(f"Version {APP_VERSION}\n{APP_COPYRIGHT}")
            ver_lbl.setStyleSheet("color: #82A5A1; font-size: 11px; margin-top: 8px;")
            bl.addWidget(ver_lbl)

            root.addWidget(brand)

            # RIGHT STACKED AUTH PANEL
            right_wrap = QWidget()
            rl = QVBoxLayout(right_wrap)
            rl.setContentsMargins(42, 30, 42, 30)

            # Top Switcher Pills
            sw_row = QHBoxLayout()
            self.btn_tab_login = QPushButton("Existing User — Login")
            self.btn_tab_login.setMinimumHeight(40)
            self.btn_tab_login.clicked.connect(lambda: self._switch_page(0))
            self.btn_tab_reg = QPushButton("New User — Create Store Account")
            self.btn_tab_reg.setMinimumHeight(40)
            self.btn_tab_reg.clicked.connect(lambda: self._switch_page(1))
            sw_row.addWidget(self.btn_tab_login)
            sw_row.addWidget(self.btn_tab_reg)
            rl.addLayout(sw_row)
            rl.addSpacing(12)

            self.stack = QStackedWidget()
            self.stack.addWidget(self._build_login_page())
            self.stack.addWidget(self._build_register_page())
            self.stack.addWidget(self._build_success_page())
            rl.addWidget(self.stack)

            root.addWidget(right_wrap, 1)
            self._switch_page(0)

        def _switch_page(self, idx: int) -> None:
            self.stack.setCurrentIndex(idx)
            if idx == 0:
                self.btn_tab_login.setObjectName("PrimaryBtn")
                self.btn_tab_reg.setObjectName("")
            elif idx == 1:
                self.btn_tab_login.setObjectName("")
                self.btn_tab_reg.setObjectName("PrimaryBtn")
            self.btn_tab_login.style().unpolish(self.btn_tab_login)
            self.btn_tab_login.style().polish(self.btn_tab_login)
            self.btn_tab_reg.style().unpolish(self.btn_tab_reg)
            self.btn_tab_reg.style().polish(self.btn_tab_reg)

        def _build_login_page(self) -> QWidget:
            page = QWidget()
            lay = QVBoxLayout(page)
            lay.setContentsMargins(16, 20, 16, 20)
            lay.setSpacing(14)

            title = QLabel("Welcome Back to KaryaSetu")
            title.setStyleSheet("font-size: 24px; font-weight: 800;")
            lay.addWidget(title)

            sub = QLabel("Sign in with your store credentials to access your isolated business dashboard.")
            sub.setObjectName("Muted")
            sub.setWordWrap(True)
            lay.addWidget(sub)
            lay.addSpacing(8)

            lay.addWidget(QLabel("Username"))
            self.login_user = QLineEdit()
            self.login_user.setMinimumHeight(42)
            self.login_user.setPlaceholderText("Enter your store username (e.g. admin)")
            lay.addWidget(self.login_user)

            lay.addWidget(QLabel("Password"))
            pw_row = QHBoxLayout()
            self.login_pass = QLineEdit()
            self.login_pass.setMinimumHeight(42)
            self.login_pass.setEchoMode(QLineEdit.EchoMode.Password)
            self.login_pass.setPlaceholderText("Enter your password")
            self.login_pass.returnPressed.connect(self._handle_login)
            self.btn_toggle_login_pw = QPushButton("Show")
            self.btn_toggle_login_pw.setFixedSize(72, 42)
            self.btn_toggle_login_pw.clicked.connect(
                lambda: self._toggle_pw_visibility(self.login_pass, self.btn_toggle_login_pw)
            )
            pw_row.addWidget(self.login_pass)
            pw_row.addWidget(self.btn_toggle_login_pw)
            lay.addLayout(pw_row)

            opt_row = QHBoxLayout()
            self.chk_remember = QCheckBox("Remember username")
            opt_row.addWidget(self.chk_remember)
            opt_row.addStretch()
            btn_forgot = QPushButton("Forgot Password?")
            btn_forgot.setFlat(True)
            btn_forgot.setStyleSheet("color: #16866E; font-weight: 700; border: none; background: transparent;")
            btn_forgot.setCursor(QCursor(Qt.CursorShape.PointingHandCursor))
            btn_forgot.clicked.connect(self._open_forgot_password)
            opt_row.addWidget(btn_forgot)
            lay.addLayout(opt_row)

            self.login_error = QLabel("")
            self.login_error.setStyleSheet(
                "background-color: #FEE2E2; color: #B91C1C; border-radius: 8px; padding: 10px; font-weight: 600;"
            )
            self.login_error.setWordWrap(True)
            self.login_error.hide()
            lay.addWidget(self.login_error)

            btn_login = QPushButton("Login to Store Dashboard  →")
            btn_login.setObjectName("PrimaryBtn")
            btn_login.setMinimumHeight(46)
            btn_login.setStyleSheet("font-size: 15px; font-weight: 700;")
            btn_login.clicked.connect(self._handle_login)
            lay.addWidget(btn_login)

            helper_row = QHBoxLayout()
            btn_demo = QPushButton("Fill Demo Credentials")
            btn_demo.setObjectName("GoldBtn")
            btn_demo.setMinimumHeight(38)
            btn_demo.clicked.connect(self._fill_demo)
            btn_to_reg = QPushButton("New User? Create Store Account")
            btn_to_reg.setMinimumHeight(38)
            btn_to_reg.clicked.connect(lambda: self._switch_page(1))
            helper_row.addWidget(btn_demo)
            helper_row.addWidget(btn_to_reg)
            lay.addLayout(helper_row)

            lay.addStretch()
            return page

        def _build_register_page(self) -> QWidget:
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)

            container = QWidget()
            lay = QVBoxLayout(container)
            lay.setContentsMargins(12, 6, 16, 16)
            lay.setSpacing(10)

            title = QLabel("Create Your Store Account")
            title.setStyleSheet("font-size: 22px; font-weight: 800;")
            lay.addWidget(title)

            sub = QLabel("Each store gets its own private, offline SQLite business workspace.")
            sub.setObjectName("Muted")
            lay.addWidget(sub)

            grid = QGridLayout()
            grid.setSpacing(10)

            self.reg_store = QLineEdit()
            self.reg_store.setPlaceholderText("Full business / shop name")
            self.reg_owner = QLineEdit()
            self.reg_owner.setPlaceholderText("CEO / Owner full name")

            self.reg_user = QLineEdit()
            self.reg_user.setPlaceholderText("Unique login username (no spaces)")
            self.btn_check_user = QPushButton("Check")
            self.btn_check_user.setFixedWidth(74)
            self.btn_check_user.clicked.connect(self._check_username)
            self.lbl_user_avail = QLabel("")
            self.lbl_user_avail.setStyleSheet("font-size: 12px; font-weight: 600;")

            user_row = QHBoxLayout()
            user_row.addWidget(self.reg_user)
            user_row.addWidget(self.btn_check_user)

            self.reg_pw = QLineEdit()
            self.reg_pw.setEchoMode(QLineEdit.EchoMode.Password)
            self.reg_pw.setPlaceholderText("Create a strong password (min 6 chars)")
            self.reg_pw.textChanged.connect(self._update_pw_strength)
            self.btn_toggle_reg_pw = QPushButton("Show")
            self.btn_toggle_reg_pw.setFixedWidth(64)
            self.btn_toggle_reg_pw.clicked.connect(
                lambda: self._toggle_pw_visibility(self.reg_pw, self.btn_toggle_reg_pw)
            )
            pw1_row = QHBoxLayout()
            pw1_row.addWidget(self.reg_pw)
            pw1_row.addWidget(self.btn_toggle_reg_pw)

            self.pw_strength_bar = QProgressBar()
            self.pw_strength_bar.setRange(0, 100)
            self.pw_strength_bar.setFixedHeight(8)
            self.pw_strength_bar.setTextVisible(False)
            self.lbl_pw_strength = QLabel("Password strength: —")
            self.lbl_pw_strength.setStyleSheet("font-size: 11px; color: #5C6F6E;")

            self.reg_pw2 = QLineEdit()
            self.reg_pw2.setEchoMode(QLineEdit.EchoMode.Password)
            self.reg_pw2.setPlaceholderText("Re-enter password")
            self.btn_toggle_reg_pw2 = QPushButton("Show")
            self.btn_toggle_reg_pw2.setFixedWidth(64)
            self.btn_toggle_reg_pw2.clicked.connect(
                lambda: self._toggle_pw_visibility(self.reg_pw2, self.btn_toggle_reg_pw2)
            )
            pw2_row = QHBoxLayout()
            pw2_row.addWidget(self.reg_pw2)
            pw2_row.addWidget(self.btn_toggle_reg_pw2)

            self.reg_mobile = QLineEdit()
            self.reg_mobile.setPlaceholderText("10-digit business mobile number")
            self.reg_email = QLineEdit()
            self.reg_email.setPlaceholderText("Optional email address")
            self.reg_address = QLineEdit()
            self.reg_address.setPlaceholderText("Complete shop address")
            self.reg_btype = QComboBox()
            self.reg_btype.addItems(BUSINESS_TYPES)
            self.reg_pin = QLineEdit("1234")
            self.reg_pin.setPlaceholderText("4–6 digit PIN for password recovery")

            grid.addWidget(QLabel("Store Name *"), 0, 0)
            grid.addWidget(self.reg_store, 0, 1)
            grid.addWidget(QLabel("CEO / Owner Name *"), 1, 0)
            grid.addWidget(self.reg_owner, 1, 1)
            grid.addWidget(QLabel("Username *"), 2, 0)
            grid.addLayout(user_row, 2, 1)
            grid.addWidget(self.lbl_user_avail, 3, 1)
            grid.addWidget(QLabel("Password *"), 4, 0)
            grid.addLayout(pw1_row, 4, 1)
            grid.addWidget(self.pw_strength_bar, 5, 1)
            grid.addWidget(self.lbl_pw_strength, 6, 1)
            grid.addWidget(QLabel("Confirm Password *"), 7, 0)
            grid.addLayout(pw2_row, 7, 1)
            grid.addWidget(QLabel("Mobile Number *"), 8, 0)
            grid.addWidget(self.reg_mobile, 8, 1)
            grid.addWidget(QLabel("Email Address"), 9, 0)
            grid.addWidget(self.reg_email, 9, 1)
            grid.addWidget(QLabel("Store Address"), 10, 0)
            grid.addWidget(self.reg_address, 10, 1)
            grid.addWidget(QLabel("Business Type"), 11, 0)
            grid.addWidget(self.reg_btype, 11, 1)
            grid.addWidget(QLabel("Recovery PIN *"), 12, 0)
            grid.addWidget(self.reg_pin, 12, 1)
            lay.addLayout(grid)

            self.chk_terms = QCheckBox("I accept the KaryaSetu Local Software Terms & Privacy Policy.")
            lay.addWidget(self.chk_terms)

            self.reg_error = QLabel("")
            self.reg_error.setStyleSheet(
                "background-color: #FEE2E2; color: #B91C1C; border-radius: 8px; padding: 8px; font-weight: 600;"
            )
            self.reg_error.setWordWrap(True)
            self.reg_error.hide()
            lay.addWidget(self.reg_error)

            btn_row = QHBoxLayout()
            btn_back = QPushButton("← Back to Login")
            btn_back.setMinimumHeight(42)
            btn_back.clicked.connect(lambda: self._switch_page(0))
            btn_create = QPushButton("Create Store Account")
            btn_create.setObjectName("PrimaryBtn")
            btn_create.setMinimumHeight(42)
            btn_create.clicked.connect(self._handle_register)
            btn_row.addWidget(btn_back)
            btn_row.addWidget(btn_create, 1)
            lay.addLayout(btn_row)

            scroll.setWidget(container)
            return scroll

        def _build_success_page(self) -> QWidget:
            page = QWidget()
            lay = QVBoxLayout(page)
            lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lay.setSpacing(16)

            icon_lbl = QLabel("✓")
            icon_lbl.setFixedSize(78, 78)
            icon_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            icon_lbl.setStyleSheet(
                "background-color: #16866E; color: #FFFFFF; font-size: 38px; "
                "font-weight: 800; border-radius: 39px; border: 4px solid #D7AE62;"
            )
            lay.addWidget(icon_lbl, alignment=Qt.AlignmentFlag.AlignCenter)

            title = QLabel("Store Account Created Successfully!")
            title.setStyleSheet("font-size: 24px; font-weight: 800; color: #16866E;")
            lay.addWidget(title, alignment=Qt.AlignmentFlag.AlignCenter)

            self.lbl_success_details = QLabel("")
            self.lbl_success_details.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.lbl_success_details.setWordWrap(True)
            self.lbl_success_details.setStyleSheet("font-size: 14px;")
            lay.addWidget(self.lbl_success_details)

            btn_go = QPushButton("Open Login Screen Now →")
            btn_go.setObjectName("PrimaryBtn")
            btn_go.setMinimumSize(240, 44)
            btn_go.clicked.connect(lambda: self._switch_page(0))
            lay.addWidget(btn_go, alignment=Qt.AlignmentFlag.AlignCenter)
            return page

        def _toggle_pw_visibility(self, line_edit: QLineEdit, btn: QPushButton) -> None:
            if line_edit.echoMode() == QLineEdit.EchoMode.Password:
                line_edit.setEchoMode(QLineEdit.EchoMode.Normal)
                btn.setText("Hide")
            else:
                line_edit.setEchoMode(QLineEdit.EchoMode.Password)
                btn.setText("Show")

        def _check_username(self) -> None:
            uname = self.reg_user.text().strip()
            if len(uname) < 3 or " " in uname:
                self.lbl_user_avail.setText("✗ Must be 3+ characters without spaces.")
                self.lbl_user_avail.setStyleSheet("color: #DC2626; font-size: 12px; font-weight: 600;")
                return
            if self.db.check_username_available(uname):
                self.lbl_user_avail.setText(f"✓ '{uname}' is available!")
                self.lbl_user_avail.setStyleSheet("color: #16866E; font-size: 12px; font-weight: 600;")
            else:
                self.lbl_user_avail.setText(f"✗ '{uname}' is already taken.")
                self.lbl_user_avail.setStyleSheet("color: #DC2626; font-size: 12px; font-weight: 600;")

        def _update_pw_strength(self, text: str) -> None:
            score, label, color = PasswordSecurity.evaluate_strength(text)
            self.pw_strength_bar.setValue(score)
            self.pw_strength_bar.setStyleSheet(
                f"QProgressBar::chunk {{ background-color: {color}; border-radius: 4px; }}"
            )
            self.lbl_pw_strength.setText(f"Password strength: {label}")
            self.lbl_pw_strength.setStyleSheet(f"font-size: 11px; font-weight: 700; color: {color};")

        def _load_remembered_user(self) -> None:
            if self.prefs.get("remember_username") and self.prefs.get("last_username"):
                self.login_user.setText(self.prefs["last_username"])
                self.chk_remember.setChecked(True)
                self.login_pass.setFocus()

        def _fill_demo(self) -> None:
            self.login_user.setText("admin")
            self.login_pass.setText("Admin@123")
            self.login_error.hide()

        def _open_forgot_password(self) -> None:
            dlg = ForgotPasswordDialog(self.db, self.login_user.text().strip(), self)
            dlg.exec()

        def _handle_register(self) -> None:
            self.reg_error.hide()
            if not self.chk_terms.isChecked():
                self.reg_error.setText("Please accept the Terms & Conditions to continue.")
                self.reg_error.show()
                return
            if self.reg_pw.text() != self.reg_pw2.text():
                self.reg_error.setText("Password and Confirm Password do not match.")
                self.reg_error.show()
                return
            ok, msg, _ = self.db.register_store(
                store_name=self.reg_store.text(),
                owner_name=self.reg_owner.text(),
                username=self.reg_user.text(),
                password=self.reg_pw.text(),
                mobile=self.reg_mobile.text(),
                email=self.reg_email.text(),
                address=self.reg_address.text(),
                business_type=self.reg_btype.currentText(),
                recovery_pin=self.reg_pin.text(),
            )
            if not ok:
                self.reg_error.setText(msg)
                self.reg_error.show()
                return
            created_user = self.reg_user.text().strip()
            created_store = self.reg_store.text().strip()
            self.lbl_success_details.setText(
                f"<b>{created_store}</b> has been registered securely.\n"
                f"Login Username: <b>{created_user}</b>\n\n"
                f"Redirecting to the Login screen..."
            )
            self.login_user.setText(created_user)
            self.login_pass.clear()
            self.login_error.hide()
            # Clear registration form
            for fld in (self.reg_store, self.reg_owner, self.reg_user, self.reg_pw, self.reg_pw2, self.reg_mobile, self.reg_email, self.reg_address):
                fld.clear()
            self.chk_terms.setChecked(False)
            self._switch_page(2)
            QTimer.singleShot(2500, lambda: self._switch_page(0) if self.stack.currentIndex() == 2 else None)

        def _handle_login(self) -> None:
            self.login_error.hide()
            uname = self.login_user.text().strip()
            pwd = self.login_pass.text()
            ok, msg, store = self.db.authenticate_user(uname, pwd)
            if not ok or not store:
                self.login_error.setText(msg)
                self.login_error.show()
                return
            self.prefs["remember_username"] = self.chk_remember.isChecked()
            self.prefs["last_username"] = uname if self.chk_remember.isChecked() else ""
            save_prefs(self.prefs)
            self.login_successful.emit(store)


    # =======================================================================
    # PART 5: DASHBOARD, CHARTS, KPI CARDS & GLOBAL COMMAND CENTRE
    # =======================================================================
    class SimpleChartWidget(QFrame):
        """Matplotlib bar/line chart wrapper with graceful fallback."""

        def __init__(self, title: str, parent: Optional[QWidget] = None) -> None:
            super().__init__(parent)
            self.setObjectName("Card")
            self.title = title
            lay = QVBoxLayout(self)
            lay.setContentsMargins(14, 12, 14, 12)
            self.lbl_title = QLabel(title)
            self.lbl_title.setStyleSheet("font-size: 14px; font-weight: 700;")
            lay.addWidget(self.lbl_title)
            if MATPLOTLIB_AVAILABLE:
                self.fig = Figure(figsize=(5, 2.6), dpi=96)
                self.canvas = FigureCanvas(self.fig)
                self.canvas.setMinimumHeight(210)
                lay.addWidget(self.canvas)
            else:
                self.fallback_lbl = QLabel("Install 'matplotlib' to view interactive charts.")
                self.fallback_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
                self.fallback_lbl.setMinimumHeight(180)
                lay.addWidget(self.fallback_lbl)

        def plot_series(self, labels: List[str], values: List[float], kind: str = "bar", dark: bool = False) -> None:
            if not MATPLOTLIB_AVAILABLE:
                return
            self.fig.clear()
            bg = "#132625" if dark else "#FFFFFF"
            fg = "#ECF3F2" if dark else "#142423"
            grid_c = "#244442" if dark else "#E2E8F0"
            self.fig.patch.set_facecolor(bg)
            ax = self.fig.add_subplot(111)
            ax.set_facecolor(bg)
            if kind == "bar":
                bars = ax.bar(labels, values, color="#16866E", edgecolor="#D7AE62", linewidth=0.8)
                for b in bars:
                    h = b.get_height()
                    if h > 0:
                        ax.text(b.get_x() + b.get_width() / 2, h, f"₹{int(h):,}", ha="center", va="bottom", fontsize=7.5, color=fg)
            else:
                ax.plot(labels, values, color="#16866E", marker="o", linewidth=2.4, markerfacecolor="#D7AE62")
                ax.fill_between(range(len(values)), values, color="#16866E", alpha=0.14)
            ax.tick_params(colors=fg, labelsize=8)
            for spine in ("top", "right"):
                ax.spines[spine].set_visible(False)
            for spine in ("bottom", "left"):
                ax.spines[spine].set_color(grid_c)
            ax.grid(axis="y", linestyle="--", alpha=0.5, color=grid_c)
            self.fig.tight_layout()
            self.canvas.draw_idle()

    class KPICard(QFrame):
        def __init__(self, title: str, value: str = "0", accent: str = "#16866E", subtitle: str = "") -> None:
            super().__init__()
            self.setObjectName("Card")
            self.setMinimumHeight(96)
            lay = QVBoxLayout(self)
            lay.setContentsMargins(16, 12, 16, 12)
            lay.setSpacing(4)

            top = QHBoxLayout()
            self.lbl_title = QLabel(title)
            self.lbl_title.setObjectName("Muted")
            self.lbl_title.setStyleSheet("font-size: 12px; font-weight: 600;")
            dot = QLabel("●")
            dot.setStyleSheet(f"color: {accent}; font-size: 14px;")
            top.addWidget(self.lbl_title)
            top.addStretch()
            top.addWidget(dot)
            lay.addLayout(top)

            self.lbl_val = QLabel(value)
            self.lbl_val.setStyleSheet(f"font-size: 21px; font-weight: 800; color: {accent};")
            lay.addWidget(self.lbl_val)

            self.lbl_sub = QLabel(subtitle)
            self.lbl_sub.setObjectName("Muted")
            self.lbl_sub.setStyleSheet("font-size: 11px;")
            if not subtitle:
                self.lbl_sub.hide()
            lay.addWidget(self.lbl_sub)

        def set_value(self, value: str, subtitle: str = "") -> None:
            self.lbl_val.setText(value)
            if subtitle:
                self.lbl_sub.setText(subtitle)
                self.lbl_sub.show()

    class CommandCentreDialog(QDialog):
        """Global Command Centre (Ctrl+K) to jump to any module or quick action."""

        def __init__(self, commands: List[Tuple[str, str, Any]], parent: Optional[QWidget] = None) -> None:
            super().__init__(parent)
            self.commands = commands
            self.setWindowTitle(f"{APP_NAME} — Global Command Centre (Ctrl+K)")
            self.setMinimumSize(520, 400)
            lay = QVBoxLayout(self)
            lay.setContentsMargins(16, 16, 16, 16)
            lay.setSpacing(10)

            self.search = QLineEdit()
            self.search.setMinimumHeight(40)
            self.search.setPlaceholderText("Type any module or action (e.g. 'POS', 'Repair', 'PDF', 'Backup')...")
            self.search.textChanged.connect(self._filter)
            lay.addWidget(self.search)

            self.list_w = QListWidget()
            self.list_w.itemActivated.connect(self._run_selected)
            lay.addWidget(self.list_w)

            self._filtered: List[Tuple[str, str, Any]] = []
            self._filter("")

        def _filter(self, text: str) -> None:
            q = text.strip().lower()
            self.list_w.clear()
            self._filtered = []
            for label, desc, cb in self.commands:
                if not q or q in label.lower() or q in desc.lower():
                    self._filtered.append((label, desc, cb))
                    item = QListWidgetItem(f"{label}   —   {desc}")
                    self.list_w.addItem(item)
            if self.list_w.count() > 0:
                self.list_w.setCurrentRow(0)

        def _run_selected(self) -> None:
            row = self.list_w.currentRow()
            if 0 <= row < len(self._filtered):
                cb = self._filtered[row][2]
                self.accept()
                cb()

    class DashboardPage(QWidget):
        """Executive Dashboard with 13 KPI metrics, 8 Quick Actions, 2 Interactive Charts, and 4 Live Activity Tables."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            outer = QVBoxLayout(self)
            outer.setContentsMargins(0, 0, 0, 0)

            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            content = QWidget()
            lay = QVBoxLayout(content)
            lay.setContentsMargins(20, 18, 20, 24)
            lay.setSpacing(16)

            # Greeting Banner
            banner = QFrame()
            banner.setStyleSheet(
                "QFrame { background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #102B2A, stop:1 #16866E); "
                "border-radius: 14px; border: 1px solid #D7AE62; }"
            )
            bl = QHBoxLayout(banner)
            bl.setContentsMargins(22, 16, 22, 16)
            bt = QVBoxLayout()
            self.lbl_welcome = QLabel(f"Welcome to {APP_NAME}")
            self.lbl_welcome.setStyleSheet("color: #FFFFFF; font-size: 20px; font-weight: 800;")
            self.lbl_store_sub = QLabel(APP_TAGLINE)
            self.lbl_store_sub.setStyleSheet("color: #D7AE62; font-size: 13px; font-weight: 600;")
            bt.addWidget(self.lbl_welcome)
            bt.addWidget(self.lbl_store_sub)
            bl.addLayout(bt)
            bl.addStretch()
            btn_refresh = QPushButton("↻ Refresh Dashboard")
            btn_refresh.setObjectName("GoldBtn")
            btn_refresh.clicked.connect(self.refresh_data)
            bl.addWidget(btn_refresh)
            lay.addWidget(banner)

            # Quick Action Buttons (All 8 Requested)
            qa_box = QGroupBox("Quick Actions")
            qa_grid = QGridLayout(qa_box)
            qa_grid.setSpacing(10)
            quick_actions = [
                ("🧾 New Sale", "PrimaryBtn", lambda: self.main_win.navigate_to("Billing & POS")),
                ("🔧 New Repair Job", "PrimaryBtn", lambda: self.main_win.navigate_to("Computer Repairs")),
                ("👤 New Customer", "", lambda: self.main_win.navigate_to("Customers")),
                ("📄 Create Invoice", "GoldBtn", lambda: self.main_win.navigate_to("Billing & POS")),
                ("📦 Add Product", "", lambda: self.main_win.navigate_to("Inventory")),
                ("🖨️ Print Document", "", lambda: self.main_win.navigate_to("Printing & Photocopy")),
                ("🌐 New Service Order", "", lambda: self.main_win.navigate_to("Online Services")),
                ("💸 Record Expense", "", lambda: self.main_win.navigate_to("Cashbook & Finance")),
            ]
            for idx, (label, obj_name, cb) in enumerate(quick_actions):
                b = QPushButton(label)
                if obj_name:
                    b.setObjectName(obj_name)
                b.setMinimumHeight(40)
                b.clicked.connect(cb)
                qa_grid.addWidget(b, idx // 4, idx % 4)
            lay.addWidget(qa_box)

            # KPI Cards Grid (All 13 Requested Metrics)
            kpi_grid = QGridLayout()
            kpi_grid.setSpacing(12)
            self.kpi_sales_today = KPICard("Total Sales Today", "₹0.00", "#16866E")
            self.kpi_income = KPICard("Total Income", "₹0.00", "#059669")
            self.kpi_expenses = KPICard("Total Expenses", "₹0.00", "#DC2626")
            self.kpi_profit = KPICard("Net Profit", "₹0.00", "#D7AE62")
            self.kpi_pending_pay = KPICard("Pending Payments", "₹0.00", "#D97706")
            self.kpi_customers = KPICard("Total Customers", "0", "#0284C7")
            self.kpi_products = KPICard("Total Products", "0", "#16866E")
            self.kpi_low_stock = KPICard("Low-Stock Alerts", "0", "#DC2626")
            self.kpi_total_rep = KPICard("Total Repair Jobs", "0", "#102B2A")
            self.kpi_pending_rep = KPICard("Pending Repairs", "0", "#D97706")
            self.kpi_done_rep = KPICard("Completed Repairs", "0", "#059669")
            self.kpi_appts = KPICard("Today's Appointments", "0", "#7C3AED")
            self.kpi_online = KPICard("Today's Online Orders", "0", "#0284C7")

            cards = [
                self.kpi_sales_today, self.kpi_income, self.kpi_expenses, self.kpi_profit,
                self.kpi_pending_pay, self.kpi_customers, self.kpi_products, self.kpi_low_stock,
                self.kpi_total_rep, self.kpi_pending_rep, self.kpi_done_rep, self.kpi_appts,
                self.kpi_online,
            ]
            for i, card in enumerate(cards):
                kpi_grid.addWidget(card, i // 4, i % 4)
            lay.addLayout(kpi_grid)

            # Charts Row
            chart_row = QHBoxLayout()
            chart_row.setSpacing(14)
            self.chart_weekly = SimpleChartWidget("Weekly Revenue (Last 7 Days)")
            self.chart_monthly = SimpleChartWidget("Monthly Sales Overview")
            chart_row.addWidget(self.chart_weekly, 1)
            chart_row.addWidget(self.chart_monthly, 1)
            lay.addLayout(chart_row)

            # Lower Live Activity Tables (Top-Selling, Recent Txns, Recent Repairs, Pending Deliveries)
            bot_grid = QGridLayout()
            bot_grid.setSpacing(14)

            self.tbl_top_prod = QTableWidget()
            style_table(self.tbl_top_prod, ["Product / Item", "Qty Sold", "Revenue"], stretch_col=0)
            self.tbl_top_prod.setMinimumHeight(200)
            g1 = QGroupBox("Top-Selling Products")
            QVBoxLayout(g1).addWidget(self.tbl_top_prod)

            self.tbl_recent_txn = QTableWidget()
            style_table(self.tbl_recent_txn, ["Invoice", "Customer", "Amount", "Mode", "Status"], stretch_col=1)
            self.tbl_recent_txn.setMinimumHeight(200)
            g2 = QGroupBox("Recent Transactions")
            QVBoxLayout(g2).addWidget(self.tbl_recent_txn)

            self.tbl_recent_rep = QTableWidget()
            style_table(self.tbl_recent_rep, ["Job ID", "Device", "Customer", "Status"], stretch_col=1)
            self.tbl_recent_rep.setMinimumHeight(200)
            g3 = QGroupBox("Recent Repair Activities")
            QVBoxLayout(g3).addWidget(self.tbl_recent_rep)

            self.tbl_pending_del = QTableWidget()
            style_table(self.tbl_pending_del, ["Job ID", "Customer", "Device", "Due"], stretch_col=2)
            self.tbl_pending_del.setMinimumHeight(200)
            g4 = QGroupBox("Pending Customer Deliveries")
            QVBoxLayout(g4).addWidget(self.tbl_pending_del)

            bot_grid.addWidget(g1, 0, 0)
            bot_grid.addWidget(g2, 0, 1)
            bot_grid.addWidget(g3, 1, 0)
            bot_grid.addWidget(g4, 1, 1)
            lay.addLayout(bot_grid)

            scroll.setWidget(content)
            outer.addWidget(scroll)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            store = self.db.get_store(sid)
            self.lbl_welcome.setText(f"{store.get('store_name', APP_NAME)} — Executive Dashboard")
            self.lbl_store_sub.setText(f"Owner: {store.get('owner_name', '')}  |  {APP_TAGLINE}")

            m = self.db.get_dashboard_metrics(sid)
            self.kpi_sales_today.set_value(fmt_inr(m["sales_today"]))
            self.kpi_income.set_value(fmt_inr(m["total_income"]))
            self.kpi_expenses.set_value(fmt_inr(m["total_expenses"]))
            self.kpi_profit.set_value(fmt_inr(m["total_profit"]))
            self.kpi_pending_pay.set_value(fmt_inr(m["pending_payments"]))
            self.kpi_customers.set_value(str(m["total_customers"]))
            self.kpi_products.set_value(str(m["total_products"]))
            self.kpi_low_stock.set_value(str(m["low_stock"]))
            self.kpi_total_rep.set_value(str(m["total_repairs"]))
            self.kpi_pending_rep.set_value(str(m["pending_repairs"]))
            self.kpi_done_rep.set_value(str(m["completed_repairs"]))
            self.kpi_appts.set_value(str(m["today_appts"]))
            self.kpi_online.set_value(str(m["today_online"]))

            dark = self.main_win.dark_mode
            wl, wv = self.db.get_weekly_revenue_series(sid)
            self.chart_weekly.plot_series(wl, wv, kind="bar", dark=dark)
            ml, mv = self.db.get_monthly_sales_series(sid)
            self.chart_monthly.plot_series(ml, mv, kind="line", dark=dark)

            # Top-selling products
            top_rows = self.db.conn.execute(
                """
                SELECT item_name, SUM(quantity) AS q, SUM(line_total) AS rev
                FROM invoice_items WHERE store_id = ?
                GROUP BY item_name ORDER BY rev DESC LIMIT 6
                """,
                (sid,),
            ).fetchall()
            self.tbl_top_prod.setSortingEnabled(False)
            self.tbl_top_prod.setRowCount(len(top_rows))
            for r, row in enumerate(top_rows):
                self.tbl_top_prod.setItem(r, 0, QTableWidgetItem(str(row["item_name"])))
                self.tbl_top_prod.setItem(r, 1, QTableWidgetItem(f"{row['q']:g}"))
                self.tbl_top_prod.setItem(r, 2, QTableWidgetItem(fmt_inr(row["rev"])))
            self.tbl_top_prod.setSortingEnabled(True)

            # Recent Transactions
            txn_rows = self.db.conn.execute(
                "SELECT invoice_no, customer_name, grand_total, payment_mode, status FROM invoices WHERE store_id = ? ORDER BY id DESC LIMIT 6",
                (sid,),
            ).fetchall()
            self.tbl_recent_txn.setSortingEnabled(False)
            self.tbl_recent_txn.setRowCount(len(txn_rows))
            for r, row in enumerate(txn_rows):
                self.tbl_recent_txn.setItem(r, 0, QTableWidgetItem(row["invoice_no"]))
                self.tbl_recent_txn.setItem(r, 1, QTableWidgetItem(row["customer_name"]))
                self.tbl_recent_txn.setItem(r, 2, QTableWidgetItem(fmt_inr(row["grand_total"])))
                self.tbl_recent_txn.setItem(r, 3, QTableWidgetItem(row["payment_mode"]))
                self.tbl_recent_txn.setCellWidget(r, 4, make_status_badge(row["status"]))
            self.tbl_recent_txn.setSortingEnabled(True)

            # Recent Repairs
            rep_rows = self.db.conn.execute(
                "SELECT job_id, brand_model, customer_name, status FROM repairs WHERE store_id = ? ORDER BY id DESC LIMIT 6",
                (sid,),
            ).fetchall()
            self.tbl_recent_rep.setSortingEnabled(False)
            self.tbl_recent_rep.setRowCount(len(rep_rows))
            for r, row in enumerate(rep_rows):
                self.tbl_recent_rep.setItem(r, 0, QTableWidgetItem(row["job_id"]))
                self.tbl_recent_rep.setItem(r, 1, QTableWidgetItem(row["brand_model"]))
                self.tbl_recent_rep.setItem(r, 2, QTableWidgetItem(row["customer_name"]))
                self.tbl_recent_rep.setCellWidget(r, 3, make_status_badge(row["status"]))
            self.tbl_recent_rep.setSortingEnabled(True)

            # Pending Deliveries
            del_rows = self.db.conn.execute(
                "SELECT job_id, customer_name, brand_model, remaining_payment FROM repairs WHERE store_id = ? AND status IN ('Ready for Delivery', 'Testing', 'Under Repair') ORDER BY id DESC LIMIT 6",
                (sid,),
            ).fetchall()
            self.tbl_pending_del.setSortingEnabled(False)
            self.tbl_pending_del.setRowCount(len(del_rows))
            for r, row in enumerate(del_rows):
                self.tbl_pending_del.setItem(r, 0, QTableWidgetItem(row["job_id"]))
                self.tbl_pending_del.setItem(r, 1, QTableWidgetItem(row["customer_name"]))
                self.tbl_pending_del.setItem(r, 2, QTableWidgetItem(row["brand_model"]))
                self.tbl_pending_del.setItem(r, 3, QTableWidgetItem(fmt_inr(row["remaining_payment"])))
            self.tbl_pending_del.setSortingEnabled(True)


    # =======================================================================
    # PART 6: INVENTORY (COMPUTERS, PRINTERS, SPARE PARTS, CUSTOM PC) & REPAIRS
    # =======================================================================
    class ProductFormDialog(QDialog):
        def __init__(self, db: DatabaseManager, store_id: int, product: Optional[Dict[str, Any]] = None, parent: Optional[QWidget] = None) -> None:
            super().__init__(parent)
            self.db = db
            self.store_id = store_id
            self.product = product
            self.setWindowTitle("Edit Product" if product else "Add New Product / Spare Part")
            self.setMinimumSize(620, 620)
            outer = QVBoxLayout(self)
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            w = QWidget()
            form = QFormLayout(w)
            form.setSpacing(10)

            self.txt_code = QLineEdit(product["product_code"] if product else f"PRD-{random.randint(1000,9999)}")
            self.txt_barcode = QLineEdit(product["barcode"] if product else f"890{random.randint(1000000,9999999)}")
            self.txt_name = QLineEdit(product["name"] if product else "")
            self.cmb_cat = QComboBox()
            self.cmb_cat.addItems(ALL_PRODUCT_CATEGORIES)
            if product and product["category"] in ALL_PRODUCT_CATEGORIES:
                self.cmb_cat.setCurrentText(product["category"])
            self.txt_brand = QLineEdit(product["brand"] if product else "")
            self.txt_model = QLineEdit(product["model_number"] if product else "")
            self.txt_serial = QLineEdit(product["serial_number"] if product else "")
            self.txt_specs = QLineEdit(product["specs"] if product else "")
            self.spn_warranty = QSpinBox()
            self.spn_warranty.setRange(0, 120)
            self.spn_warranty.setValue(int(product["warranty_months"]) if product else 12)
            self.txt_expiry = QLineEdit(product["expiry_date"] if product else "")
            self.txt_expiry.setPlaceholderText("YYYY-MM-DD (optional, e.g. ink/cartridge)")
            self.spn_qty = QSpinBox()
            self.spn_qty.setRange(0, 100000)
            self.spn_qty.setValue(int(product["stock_qty"]) if product else 5)
            self.spn_min = QSpinBox()
            self.spn_min.setRange(0, 10000)
            self.spn_min.setValue(int(product["min_stock"]) if product else 3)
            self.spn_buy = QDoubleSpinBox()
            self.spn_buy.setRange(0, 10000000)
            self.spn_buy.setValue(float(product["purchase_price"]) if product else 0.0)
            self.spn_whole = QDoubleSpinBox()
            self.spn_whole.setRange(0, 10000000)
            self.spn_whole.setValue(float(product["wholesale_price"]) if product else 0.0)
            self.spn_sell = QDoubleSpinBox()
            self.spn_sell.setRange(0, 10000000)
            self.spn_sell.setValue(float(product["selling_price"]) if product else 0.0)
            self.spn_disc = QDoubleSpinBox()
            self.spn_disc.setRange(0, 100)
            self.spn_disc.setValue(float(product["discount_pct"]) if product else 0.0)
            self.spn_gst = QDoubleSpinBox()
            self.spn_gst.setRange(0, 28)
            self.spn_gst.setValue(float(product["gst_pct"]) if product else 18.0)
            self.txt_supplier = QLineEdit(product["supplier_name"] if product else "")

            photo_row = QHBoxLayout()
            self.txt_photo = QLineEdit(product["photo_path"] if product else "")
            btn_photo = QPushButton("Browse Photo")
            btn_photo.clicked.connect(self._pick_photo)
            photo_row.addWidget(self.txt_photo)
            photo_row.addWidget(btn_photo)

            form.addRow("Product Code *:", self.txt_code)
            form.addRow("Barcode:", self.txt_barcode)
            form.addRow("Product Name *:", self.txt_name)
            form.addRow("Category:", self.cmb_cat)
            form.addRow("Brand:", self.txt_brand)
            form.addRow("Model Number:", self.txt_model)
            form.addRow("Serial Number:", self.txt_serial)
            form.addRow("Specifications:", self.txt_specs)
            form.addRow("Warranty (Months):", self.spn_warranty)
            form.addRow("Expiry Date:", self.txt_expiry)
            form.addRow("Stock Quantity:", self.spn_qty)
            form.addRow("Min Stock Alert:", self.spn_min)
            form.addRow("Purchase Price (₹):", self.spn_buy)
            form.addRow("Wholesale Price (₹):", self.spn_whole)
            form.addRow("Retail / Selling Price (₹):", self.spn_sell)
            form.addRow("Discount (%):", self.spn_disc)
            form.addRow("GST (%):", self.spn_gst)
            form.addRow("Supplier Name:", self.txt_supplier)
            form.addRow("Product Photo:", photo_row)

            scroll.setWidget(w)
            outer.addWidget(scroll)

            btns = QHBoxLayout()
            b_cancel = QPushButton("Cancel")
            b_cancel.clicked.connect(self.reject)
            b_save = QPushButton("Save Product")
            b_save.setObjectName("PrimaryBtn")
            b_save.clicked.connect(self._save)
            btns.addStretch()
            btns.addWidget(b_cancel)
            btns.addWidget(b_save)
            outer.addLayout(btns)

        def _pick_photo(self) -> None:
            path, _ = QFileDialog.getOpenFileName(self, "Select Product Image", "", "Images (*.png *.jpg *.jpeg *.webp)")
            if path:
                self.txt_photo.setText(path)

        def _save(self) -> None:
            if not self.txt_name.text().strip():
                QMessageBox.warning(self, "Validation", "Product Name is required.")
                return
            vals = (
                self.txt_code.text().strip(),
                self.txt_barcode.text().strip(),
                self.txt_name.text().strip(),
                self.cmb_cat.currentText(),
                self.txt_brand.text().strip(),
                self.txt_model.text().strip(),
                self.txt_serial.text().strip(),
                self.txt_specs.text().strip(),
                self.spn_warranty.value(),
                self.txt_expiry.text().strip(),
                self.spn_qty.value(),
                self.spn_min.value(),
                self.spn_buy.value(),
                self.spn_whole.value(),
                self.spn_sell.value(),
                self.spn_disc.value(),
                self.spn_gst.value(),
                self.txt_supplier.text().strip(),
                self.txt_photo.text().strip(),
            )
            if self.product:
                self.db.conn.execute(
                    """
                    UPDATE products SET
                        product_code=?, barcode=?, name=?, category=?, brand=?, model_number=?,
                        serial_number=?, specs=?, warranty_months=?, expiry_date=?, stock_qty=?,
                        min_stock=?, purchase_price=?, wholesale_price=?, selling_price=?,
                        discount_pct=?, gst_pct=?, supplier_name=?, photo_path=?
                    WHERE id=? AND store_id=?
                    """,
                    (*vals, self.product["id"], self.store_id),
                )
            else:
                self.db.conn.execute(
                    """
                    INSERT INTO products (
                        store_id, product_code, barcode, name, category, brand, model_number,
                        serial_number, specs, warranty_months, expiry_date, stock_qty, min_stock,
                        purchase_price, wholesale_price, selling_price, discount_pct, gst_pct,
                        supplier_name, photo_path, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (self.store_id, *vals, now_str()),
                )
            self.db.conn.commit()
            self.accept()

    class CustomPCBuilderDialog(QDialog):
        """Interactive Custom PC Configurator that calculates total build price and sends to POS."""

        def __init__(self, db: DatabaseManager, store_id: int, parent: Optional[QWidget] = None) -> None:
            super().__init__(parent)
            self.db = db
            self.store_id = store_id
            self.built_item: Optional[Tuple[str, float]] = None
            self.setWindowTitle("Custom PC Configuration Builder")
            self.setMinimumSize(580, 480)
            lay = QVBoxLayout(self)

            info = QLabel("Select components or enter custom specs & prices to configure a Custom PC build:")
            info.setObjectName("Muted")
            lay.addWidget(info)

            form = QFormLayout()
            self.slots: Dict[str, Tuple[QLineEdit, QDoubleSpinBox]] = {}
            parts = [
                ("Processor (CPU)", "Intel Core i5-13400", 18500),
                ("Motherboard", "MSI PRO B760M-E DDR4", 8900),
                ("RAM", "16GB DDR4 3200MHz", 3200),
                ("SSD / Storage", "500GB NVMe M.2 SSD", 3300),
                ("Graphics Card (GPU)", "Integrated / Optional", 0),
                ("SMPS Power Supply", "550W 80+ Bronze", 3400),
                ("Cabinet", "Mid-Tower Mesh RGB", 3100),
                ("Monitor / Peripherals", "22-inch IPS Full HD", 7800),
            ]
            for label, default_spec, default_price in parts:
                row = QHBoxLayout()
                txt = QLineEdit(default_spec)
                spn = QDoubleSpinBox()
                spn.setRange(0, 1000000)
                spn.setValue(default_price)
                spn.setPrefix("₹ ")
                spn.valueChanged.connect(self._recalc)
                row.addWidget(txt, 2)
                row.addWidget(spn, 1)
                form.addRow(label + ":", row)
                self.slots[label] = (txt, spn)
            lay.addLayout(form)

            self.lbl_total = QLabel("")
            self.lbl_total.setStyleSheet("font-size: 16px; font-weight: 800; color: #16866E; padding: 8px 0;")
            lay.addWidget(self.lbl_total)
            self._recalc()

            btns = QHBoxLayout()
            b_cancel = QPushButton("Close")
            b_cancel.clicked.connect(self.reject)
            b_send = QPushButton("Add Custom PC to POS Cart →")
            b_send.setObjectName("PrimaryBtn")
            b_send.clicked.connect(self._confirm)
            btns.addStretch()
            btns.addWidget(b_cancel)
            btns.addWidget(b_send)
            lay.addLayout(btns)

        def _recalc(self) -> None:
            total = sum(spn.value() for _, spn in self.slots.values())
            self.lbl_total.setText(f"Estimated Custom PC Total (Excl. GST): {fmt_inr(total)}  |  Incl. 18% GST: {fmt_inr(total * 1.18)}")

        def _confirm(self) -> None:
            total = sum(spn.value() for _, spn in self.slots.values())
            specs = ", ".join(f"{k.split()[0]}: {txt.text().strip()}" for k, (txt, spn) in self.slots.items() if spn.value() > 0 or txt.text().strip())
            self.built_item = (f"Custom PC Build ({specs[:95]})", total)
            self.accept()

    class InventoryPage(QWidget):
        """Modules A, B & G: Computers, Laptops, Printers, Accessories, Spare Parts, Stock Movements & Valuation."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)

            hdr = QHBoxLayout()
            t = QLabel("Inventory — Computers, Printers & Spare Parts")
            t.setObjectName("SectionTitle")
            hdr.addWidget(t)
            hdr.addStretch()
            self.lbl_valuation = QLabel("Inventory Value: ₹0.00")
            self.lbl_valuation.setObjectName("GoldBadge")
            hdr.addWidget(self.lbl_valuation)
            lay.addLayout(hdr)

            # Filter & Action Bar
            bar = QHBoxLayout()
            self.txt_search = QLineEdit()
            self.txt_search.setPlaceholderText("Search by name, code, barcode, brand, model, or serial...")
            self.txt_search.textChanged.connect(self.refresh_data)
            self.cmb_filter = QComboBox()
            self.cmb_filter.addItems(["All Products", "Computers & Laptops", "Printers & Consumables", "Low Stock Only"])
            self.cmb_filter.currentIndexChanged.connect(self.refresh_data)

            btn_add = QPushButton("+ Add Product")
            btn_add.setObjectName("PrimaryBtn")
            btn_add.clicked.connect(self._add_product)
            btn_edit = QPushButton("Edit")
            btn_edit.clicked.connect(self._edit_product)
            btn_adj = QPushButton("Stock Adjust / Damaged")
            btn_adj.clicked.connect(self._adjust_stock)
            btn_pc = QPushButton("Custom PC Builder")
            btn_pc.setObjectName("GoldBtn")
            btn_pc.clicked.connect(self._open_pc_builder)
            btn_bar = QPushButton("Barcode PNG")
            btn_bar.clicked.connect(self._save_barcode)
            btn_del = QPushButton("Delete")
            btn_del.setObjectName("DangerBtn")
            btn_del.clicked.connect(self._delete_product)

            for w in (self.txt_search, self.cmb_filter, btn_add, btn_edit, btn_adj, btn_pc, btn_bar, btn_del):
                bar.addWidget(w)
            lay.addLayout(bar)

            tabs = QTabWidget()
            self.tbl_products = QTableWidget()
            style_table(
                self.tbl_products,
                ["Code", "Product Name", "Category", "Brand / Model", "Serial", "Stock", "Buy ₹", "Sell ₹", "Profit ₹", "GST%", "Warranty", "Status"],
                stretch_col=1,
            )
            tabs.addTab(self.tbl_products, "All Products & Stock")

            self.tbl_movements = QTableWidget()
            style_table(self.tbl_movements, ["Date & Time", "Product", "Movement Type", "Qty Change", "Reference", "Notes"], stretch_col=1)
            tabs.addTab(self.tbl_movements, "Stock Movement History")
            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            q = self.txt_search.text().strip().lower()
            flt = self.cmb_filter.currentText()
            rows = self.db.conn.execute(
                "SELECT * FROM products WHERE store_id = ? AND is_active = 1 ORDER BY id DESC", (sid,)
            ).fetchall()

            filtered = []
            total_val = 0.0
            for r in rows:
                total_val += float(r["purchase_price"]) * int(r["stock_qty"])
                if flt == "Computers & Laptops" and r["category"] not in COMPUTER_CATEGORIES:
                    continue
                if flt == "Printers & Consumables" and r["category"] not in PRINTER_CATEGORIES:
                    continue
                if flt == "Low Stock Only" and int(r["stock_qty"]) > int(r["min_stock"]):
                    continue
                blob = f"{r['product_code']} {r['barcode']} {r['name']} {r['brand']} {r['model_number']} {r['serial_number']}".lower()
                if q and q not in blob:
                    continue
                filtered.append(r)

            self.lbl_valuation.setText(f"Inventory Valuation: {fmt_inr(total_val)}")
            self.tbl_products.setSortingEnabled(False)
            self.tbl_products.setRowCount(len(filtered))
            for idx, r in enumerate(filtered):
                profit = float(r["selling_price"]) - float(r["purchase_price"])
                st = "Low Stock" if int(r["stock_qty"]) <= int(r["min_stock"]) else "Active"
                vals = [
                    r["product_code"],
                    r["name"],
                    r["category"],
                    f"{r['brand']} {r['model_number']}".strip(),
                    r["serial_number"] or "-",
                    str(r["stock_qty"]),
                    fmt_inr(r["purchase_price"]),
                    fmt_inr(r["selling_price"]),
                    fmt_inr(profit),
                    f"{r['gst_pct']:g}%",
                    f"{r['warranty_months']}m",
                ]
                for c, v in enumerate(vals):
                    self.tbl_products.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl_products, idx, r["id"])
                self.tbl_products.setCellWidget(idx, 11, make_status_badge("Due" if st == "Low Stock" else "Active"))
            self.tbl_products.setSortingEnabled(True)

            # Movements
            mrows = self.db.conn.execute(
                "SELECT * FROM stock_movements WHERE store_id = ? ORDER BY id DESC LIMIT 100", (sid,)
            ).fetchall()
            self.tbl_movements.setSortingEnabled(False)
            self.tbl_movements.setRowCount(len(mrows))
            for idx, r in enumerate(mrows):
                for c, v in enumerate([r["created_at"], r["product_name"], r["movement_type"], f"{r['qty_change']:+d}", r["reference"], r["notes"]]):
                    self.tbl_movements.setItem(idx, c, QTableWidgetItem(str(v)))
            self.tbl_movements.setSortingEnabled(True)

        def _add_product(self) -> None:
            dlg = ProductFormDialog(self.db, self.main_win.store_id, None, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.refresh_data()
                self.main_win.toast("Product added to inventory.")

        def _edit_product(self) -> None:
            pid = get_selected_row_id(self.tbl_products)
            if not pid:
                QMessageBox.information(self, "Select Product", "Please select a product row first.")
                return
            row = self.db.conn.execute("SELECT * FROM products WHERE id=? AND store_id=?", (pid, self.main_win.store_id)).fetchone()
            if not row:
                return
            dlg = ProductFormDialog(self.db, self.main_win.store_id, dict(row), self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.refresh_data()
                self.main_win.toast("Product updated.")

        def _adjust_stock(self) -> None:
            pid = get_selected_row_id(self.tbl_products)
            if not pid:
                QMessageBox.information(self, "Select Product", "Select a product to adjust stock.")
                return
            row = self.db.conn.execute("SELECT * FROM products WHERE id=? AND store_id=?", (pid, self.main_win.store_id)).fetchone()
            if not row:
                return
            mtype, ok1 = QInputDialog.getItem(self, "Stock Adjustment", "Adjustment Type:", ["Stock Addition (+)", "Damaged Stock (-)", "Returned Product (+)", "Stock Transfer (-)"], 0, False)
            if not ok1:
                return
            qty, ok2 = QInputDialog.getInt(self, "Quantity", f"Enter quantity for '{row['name']}':", 1, 1, 10000)
            if not ok2:
                return
            delta = qty if "(+)" in mtype else -qty
            new_qty = max(0, int(row["stock_qty"]) + delta)
            dmg = int(row["damaged_qty"]) + (qty if "Damaged" in mtype else 0)
            self.db.conn.execute("UPDATE products SET stock_qty=?, damaged_qty=? WHERE id=?", (new_qty, dmg, pid))
            self.db.conn.execute(
                "INSERT INTO stock_movements (store_id, product_id, product_name, movement_type, qty_change, reference, notes, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (self.main_win.store_id, pid, row["name"], mtype, delta, "Manual Adjust", f"New stock: {new_qty}", now_str()),
            )
            self.db.conn.commit()
            self.refresh_data()
            self.main_win.toast(f"Stock adjusted: {row['name']} -> {new_qty}")

        def _open_pc_builder(self) -> None:
            dlg = CustomPCBuilderDialog(self.db, self.main_win.store_id, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.built_item:
                name, price = dlg.built_item
                self.main_win.send_custom_item_to_pos(name, price, 18.0, "Custom PC")

        def _save_barcode(self) -> None:
            pid = get_selected_row_id(self.tbl_products)
            if not pid:
                QMessageBox.information(self, "Select Product", "Select a product first.")
                return
            row = self.db.conn.execute("SELECT product_code, barcode, name FROM products WHERE id=?", (pid,)).fetchone()
            if not row:
                return
            code = row["barcode"] or row["product_code"]
            out = EXPORTS_DIR / f"barcode_{code}.png"
            p = generate_barcode_image(code, out)
            if p:
                QMessageBox.information(self, "Barcode Generated", f"Barcode saved to:\n{p}")
            else:
                QMessageBox.warning(self, "Pillow Missing", "Install 'pillow' to generate barcode images.")

        def _delete_product(self) -> None:
            pid = get_selected_row_id(self.tbl_products)
            if not pid:
                return
            if QMessageBox.question(self, "Confirm Delete", "Archive/remove this product from active inventory?") == QMessageBox.StandardButton.Yes:
                self.db.conn.execute("UPDATE products SET is_active = 0 WHERE id=? AND store_id=?", (pid, self.main_win.store_id))
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Product removed.")

    # -----------------------------------------------------------------------
    # MODULES C & D: COMPUTER/LAPTOP REPAIR & PRINTER SERVICING WORKSHOP
    # -----------------------------------------------------------------------
    class RepairJobDialog(QDialog):
        def __init__(
            self,
            db: DatabaseManager,
            store_id: int,
            category: str = "Computer/Laptop",
            job: Optional[Dict[str, Any]] = None,
            parent: Optional[QWidget] = None,
        ) -> None:
            super().__init__(parent)
            self.db = db
            self.store_id = store_id
            self.category = category
            self.job = job
            self.setWindowTitle(f"{'Edit' if job else 'New'} {category} Repair Job")
            self.setMinimumSize(640, 640)

            outer = QVBoxLayout(self)
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            w = QWidget()
            form = QFormLayout(w)
            form.setSpacing(10)

            prefix = "PRT" if category == "Printer Service" else "REP"
            self.txt_job_id = QLineEdit(job["job_id"] if job else db.generate_job_id(store_id, prefix))
            self.txt_job_id.setReadOnly(True)
            self.txt_cust = QLineEdit(job["customer_name"] if job else "")
            self.txt_mobile = QLineEdit(job["customer_mobile"] if job else "")

            self.cmb_device = QComboBox()
            self.cmb_device.setEditable(True)
            if category == "Printer Service":
                self.cmb_device.addItems(["Ink Tank Printer", "Laser Printer", "Inkjet Printer", "Multifunction Printer", "Thermal/Barcode Printer", "Photocopier", "Scanner"])
            else:
                self.cmb_device.addItems(["Laptop", "Desktop PC", "All-in-One PC", "MacBook", "Monitor", "UPS", "Motherboard / GPU"])
            if job:
                self.cmb_device.setCurrentText(job["device_type"])

            self.txt_model = QLineEdit(job["brand_model"] if job else "")
            self.txt_serial = QLineEdit(job["serial_number"] if job else "")

            self.txt_problem = QLineEdit(job["reported_problem"] if job else "")
            if category == "Printer Service":
                self.cmb_quick_prob = QComboBox()
                self.cmb_quick_prob.addItem("-- Quick-Add Printer Service / Fault --")
                self.cmb_quick_prob.addItems(PRINTER_PROBLEMS)
                self.cmb_quick_prob.currentTextChanged.connect(self._append_printer_prob)
                form.addRow("Quick Fault Preset:", self.cmb_quick_prob)

            self.txt_diag = QLineEdit(job["diagnosis"] if job else "")
            self.txt_desc = QLineEdit(job["repair_description"] if job else "")
            self.txt_parts = QLineEdit(job["parts_used"] if job else "")

            self.spn_parts = QDoubleSpinBox()
            self.spn_parts.setRange(0, 500000)
            self.spn_parts.setValue(float(job["parts_cost"]) if job else 0.0)
            self.spn_labour = QDoubleSpinBox()
            self.spn_labour.setRange(0, 500000)
            self.spn_labour.setValue(float(job["labour_charges"]) if job else 350.0)
            self.spn_est = QDoubleSpinBox()
            self.spn_est.setRange(0, 1000000)
            self.spn_est.setValue(float(job["estimated_cost"]) if job else 350.0)
            self.spn_adv = QDoubleSpinBox()
            self.spn_adv.setRange(0, 1000000)
            self.spn_adv.setValue(float(job["advance_payment"]) if job else 0.0)

            self.spn_parts.valueChanged.connect(self._auto_est)
            self.spn_labour.valueChanged.connect(self._auto_est)

            self.cmb_status = QComboBox()
            self.cmb_status.addItems(REPAIR_STATUSES)
            if job and job["status"] in REPAIR_STATUSES:
                self.cmb_status.setCurrentText(job["status"])

            emps = [r["name"] for r in db.conn.execute("SELECT name FROM employees WHERE store_id=? AND is_active=1", (store_id,)).fetchall()]
            self.cmb_tech = QComboBox()
            self.cmb_tech.setEditable(True)
            self.cmb_tech.addItems(["Unassigned"] + emps)
            if job and job["technician_name"]:
                self.cmb_tech.setCurrentText(job["technician_name"])

            self.txt_exp_del = QLineEdit(job["expected_delivery"] if job else (datetime.date.today() + datetime.timedelta(days=2)).isoformat())
            self.spn_warranty = QSpinBox()
            self.spn_warranty.setRange(0, 36)
            self.spn_warranty.setValue(int(job["warranty_months"]) if job else 3)
            self.chk_approved = QCheckBox("Customer Approved Repair Estimate")
            self.chk_approved.setChecked(bool(job["customer_approved"]) if job else False)

            form.addRow("Auto Job ID:", self.txt_job_id)
            form.addRow("Customer Name *:", self.txt_cust)
            form.addRow("Customer Mobile:", self.txt_mobile)
            form.addRow("Device Type:", self.cmb_device)
            form.addRow("Brand & Model *:", self.txt_model)
            form.addRow("Serial Number:", self.txt_serial)
            form.addRow("Reported Problem *:", self.txt_problem)
            form.addRow("Technician Diagnosis:", self.txt_diag)
            form.addRow("Repair Description:", self.txt_desc)
            form.addRow("Parts Used:", self.txt_parts)
            form.addRow("Parts Cost (₹):", self.spn_parts)
            form.addRow("Labour Charges (₹):", self.spn_labour)
            form.addRow("Estimated Total (₹):", self.spn_est)
            form.addRow("Advance Paid (₹):", self.spn_adv)
            form.addRow("Repair Status:", self.cmb_status)
            form.addRow("Assigned Technician:", self.cmb_tech)
            form.addRow("Expected Delivery:", self.txt_exp_del)
            form.addRow("Repair Warranty (Months):", self.spn_warranty)
            form.addRow("", self.chk_approved)

            scroll.setWidget(w)
            outer.addWidget(scroll)

            btns = QHBoxLayout()
            b_cancel = QPushButton("Cancel")
            b_cancel.clicked.connect(self.reject)
            b_save = QPushButton("Save Repair Job")
            b_save.setObjectName("PrimaryBtn")
            b_save.clicked.connect(self._save)
            btns.addStretch()
            btns.addWidget(b_cancel)
            btns.addWidget(b_save)
            outer.addLayout(btns)

        def _append_printer_prob(self, text: str) -> None:
            if text.startswith("--"):
                return
            cur = self.txt_problem.text().strip()
            self.txt_problem.setText(f"{cur}, {text}" if cur else text)

        def _auto_est(self) -> None:
            self.spn_est.setValue(self.spn_parts.value() + self.spn_labour.value())

        def _save(self) -> None:
            if not self.txt_cust.text().strip() or not self.txt_model.text().strip() or not self.txt_problem.text().strip():
                QMessageBox.warning(self, "Missing Info", "Customer Name, Brand/Model, and Reported Problem are required.")
                return
            est = self.spn_est.value()
            adv = self.spn_adv.value()
            rem = max(0.0, est - adv)
            status = self.cmb_status.currentText()
            act_del = today_str() if status == "Delivered" else (self.job["actual_delivery"] if self.job else "")
            now = now_str()
            if self.job:
                self.db.conn.execute(
                    """
                    UPDATE repairs SET
                        customer_name=?, customer_mobile=?, device_type=?, brand_model=?,
                        serial_number=?, reported_problem=?, diagnosis=?, repair_description=?,
                        parts_used=?, parts_cost=?, labour_charges=?, estimated_cost=?,
                        advance_payment=?, remaining_payment=?, status=?, technician_name=?,
                        expected_delivery=?, actual_delivery=?, customer_approved=?,
                        warranty_months=?, updated_at=?
                    WHERE id=? AND store_id=?
                    """,
                    (
                        self.txt_cust.text().strip(), self.txt_mobile.text().strip(),
                        self.cmb_device.currentText(), self.txt_model.text().strip(),
                        self.txt_serial.text().strip(), self.txt_problem.text().strip(),
                        self.txt_diag.text().strip(), self.txt_desc.text().strip(),
                        self.txt_parts.text().strip(), self.spn_parts.value(),
                        self.spn_labour.value(), est, adv, rem, status,
                        self.cmb_tech.currentText(), self.txt_exp_del.text().strip(),
                        act_del, 1 if self.chk_approved.isChecked() else 0,
                        self.spn_warranty.value(), now, self.job["id"], self.store_id,
                    ),
                )
            else:
                self.db.conn.execute(
                    """
                    INSERT INTO repairs (
                        store_id, job_id, repair_category, customer_name, customer_mobile,
                        device_type, brand_model, serial_number, reported_problem, diagnosis,
                        repair_description, parts_used, parts_cost, labour_charges, estimated_cost,
                        advance_payment, remaining_payment, status, technician_name,
                        expected_delivery, actual_delivery, customer_approved, warranty_months,
                        created_at, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        self.store_id, self.txt_job_id.text(), self.category,
                        self.txt_cust.text().strip(), self.txt_mobile.text().strip(),
                        self.cmb_device.currentText(), self.txt_model.text().strip(),
                        self.txt_serial.text().strip(), self.txt_problem.text().strip(),
                        self.txt_diag.text().strip(), self.txt_desc.text().strip(),
                        self.txt_parts.text().strip(), self.spn_parts.value(),
                        self.spn_labour.value(), est, adv, rem, status,
                        self.cmb_tech.currentText(), self.txt_exp_del.text().strip(),
                        act_del, 1 if self.chk_approved.isChecked() else 0,
                        self.spn_warranty.value(), now, now,
                    ),
                )
            self.db.conn.commit()
            self.accept()

    class RepairWorkshopPage(QWidget):
        """Reusable full-featured Workshop Page for Module C (Computer/Laptop) and Module D (Printer Servicing)."""

        def __init__(self, main_win: Any, category: str = "Computer/Laptop") -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self.category = category
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)

            title = "Computer & Laptop Repair Workshop" if self.category == "Computer/Laptop" else "Printer Repair, Refilling & Servicing"
            lbl = QLabel(title)
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            bar = QHBoxLayout()
            self.txt_search = QLineEdit()
            self.txt_search.setPlaceholderText("Search by Job ID, customer, mobile, model, serial...")
            self.txt_search.textChanged.connect(self.refresh_data)
            self.cmb_status = QComboBox()
            self.cmb_status.addItems(["All Statuses"] + REPAIR_STATUSES)
            self.cmb_status.currentIndexChanged.connect(self.refresh_data)

            btn_new = QPushButton("+ New Repair Job")
            btn_new.setObjectName("PrimaryBtn")
            btn_new.clicked.connect(self._new_job)
            btn_edit = QPushButton("Edit / Update Status")
            btn_edit.clicked.connect(self._edit_job)
            btn_pdf = QPushButton("Print Job Sheet PDF")
            btn_pdf.setObjectName("GoldBtn")
            btn_pdf.clicked.connect(self._print_job_pdf)
            btn_bill = QPushButton("Send to POS Billing")
            btn_bill.clicked.connect(self._send_to_pos)
            btn_wa = QPushButton("WhatsApp Update")
            btn_wa.clicked.connect(self._whatsapp_update)

            for w in (self.txt_search, self.cmb_status, btn_new, btn_edit, btn_pdf, btn_bill, btn_wa):
                bar.addWidget(w)
            lay.addLayout(bar)

            self.tbl = QTableWidget()
            style_table(
                self.tbl,
                ["Job ID", "Customer", "Mobile", "Device / Model", "Problem", "Technician", "Est. Cost", "Advance", "Due", "Delivery", "Status"],
                stretch_col=4,
            )
            lay.addWidget(self.tbl)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            q = self.txt_search.text().strip().lower()
            st_flt = self.cmb_status.currentText()
            rows = self.db.conn.execute(
                "SELECT * FROM repairs WHERE store_id = ? AND repair_category = ? ORDER BY id DESC",
                (sid, self.category),
            ).fetchall()
            filtered = []
            for r in rows:
                if st_flt != "All Statuses" and r["status"] != st_flt:
                    continue
                blob = f"{r['job_id']} {r['customer_name']} {r['customer_mobile']} {r['brand_model']} {r['serial_number']} {r['reported_problem']}".lower()
                if q and q not in blob:
                    continue
                filtered.append(r)

            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(filtered))
            for idx, r in enumerate(filtered):
                vals = [
                    r["job_id"], r["customer_name"], r["customer_mobile"],
                    f"{r['device_type']} — {r['brand_model']}", r["reported_problem"],
                    r["technician_name"] or "-", fmt_inr(r["estimated_cost"]),
                    fmt_inr(r["advance_payment"]), fmt_inr(r["remaining_payment"]),
                    r["expected_delivery"] or "-",
                ]
                for c, v in enumerate(vals):
                    self.tbl.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl, idx, r["id"])
                self.tbl.setCellWidget(idx, 10, make_status_badge(r["status"]))
            self.tbl.setSortingEnabled(True)

        def _get_selected_job(self) -> Optional[Dict[str, Any]]:
            jid = get_selected_row_id(self.tbl)
            if not jid:
                QMessageBox.information(self, "Select Job", "Please select a repair job row first.")
                return None
            row = self.db.conn.execute("SELECT * FROM repairs WHERE id=? AND store_id=?", (jid, self.main_win.store_id)).fetchone()
            return dict(row) if row else None

        def _new_job(self) -> None:
            dlg = RepairJobDialog(self.db, self.main_win.store_id, self.category, None, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.refresh_data()
                self.main_win.toast("Repair job registered.")

        def _edit_job(self) -> None:
            job = self._get_selected_job()
            if not job:
                return
            dlg = RepairJobDialog(self.db, self.main_win.store_id, self.category, job, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.refresh_data()
                self.main_win.toast(f"Updated job {job['job_id']}.")

        def _print_job_pdf(self) -> None:
            job = self._get_selected_job()
            if not job:
                return
            store = self.db.get_store(self.main_win.store_id)
            out = EXPORTS_DIR / f"Repair_{job['job_id']}.pdf"
            ok, res = DocumentEngine.generate_repair_receipt_pdf(store, job, out)
            if ok:
                print_or_open_file(res)
                self.main_win.toast(f"Job sheet saved: {out.name}")
            else:
                QMessageBox.warning(self, "PDF Error", res)

        def _send_to_pos(self) -> None:
            job = self._get_selected_job()
            if not job:
                return
            amt = float(job["remaining_payment"]) if float(job["remaining_payment"]) > 0 else float(job["estimated_cost"])
            self.main_win.send_custom_item_to_pos(
                f"Repair {job['job_id']} ({job['brand_model']})", amt, 18.0, "Repair Service", job["customer_name"], job["customer_mobile"]
            )

        def _whatsapp_update(self) -> None:
            job = self._get_selected_job()
            if not job:
                return
            store = self.db.get_store(self.main_win.store_id)
            msg = (
                f"Hello {job['customer_name']}, update from {store.get('store_name', APP_NAME)}:\n"
                f"Repair Job ID: {job['job_id']}\nDevice: {job['brand_model']}\n"
                f"Current Status: {job['status']}\nBalance Due: {fmt_inr(job['remaining_payment'])}\n"
                f"Thank you!"
            )
            open_whatsapp(job["customer_mobile"], msg)
            self.main_win.toast("Opened WhatsApp update message.")


    # =======================================================================
    # PART 7: ONLINE SERVICES, PRINTING/PHOTOCOPY, CRM & BILLING/POS
    # =======================================================================
    class OnlineServicesPage(QWidget):
        """Module E: Configurable Online Service Price List & Customer Service Order Tracker."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)

            lbl = QLabel("Online Computer & Digital Services")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()

            # Tab 1: Customer Service Orders
            t1 = QWidget()
            l1 = QVBoxLayout(t1)
            form_box = QGroupBox("Create New Online Service Order")
            fg = QGridLayout(form_box)
            self.txt_ocust = QLineEdit()
            self.txt_ocust.setPlaceholderText("Customer Name *")
            self.txt_omob = QLineEdit()
            self.txt_omob.setPlaceholderText("Mobile Number")
            self.cmb_osvc = QComboBox()
            self.cmb_osvc.currentIndexChanged.connect(self._on_service_selected)
            self.spn_oqty = QSpinBox()
            self.spn_oqty.setRange(1, 500)
            self.spn_oqty.setValue(1)
            self.spn_orate = QDoubleSpinBox()
            self.spn_orate.setRange(0, 100000)
            self.spn_orate.setPrefix("₹ ")
            self.spn_oadv = QDoubleSpinBox()
            self.spn_oadv.setRange(0, 100000)
            self.spn_oadv.setPrefix("₹ ")
            self.txt_odet = QLineEdit()
            self.txt_odet.setPlaceholderText("Application ID / Exam / Notes...")
            btn_add_ord = QPushButton("+ Add Service Order")
            btn_add_ord.setObjectName("PrimaryBtn")
            btn_add_ord.clicked.connect(self._create_order)

            fg.addWidget(QLabel("Customer:"), 0, 0)
            fg.addWidget(self.txt_ocust, 0, 1)
            fg.addWidget(QLabel("Mobile:"), 0, 2)
            fg.addWidget(self.txt_omob, 0, 3)
            fg.addWidget(QLabel("Service:"), 1, 0)
            fg.addWidget(self.cmb_osvc, 1, 1)
            fg.addWidget(QLabel("Qty:"), 1, 2)
            fg.addWidget(self.spn_oqty, 1, 3)
            fg.addWidget(QLabel("Unit Rate:"), 2, 0)
            fg.addWidget(self.spn_orate, 2, 1)
            fg.addWidget(QLabel("Advance Paid:"), 2, 2)
            fg.addWidget(self.spn_oadv, 2, 3)
            fg.addWidget(QLabel("Notes:"), 3, 0)
            fg.addWidget(self.txt_odet, 3, 1, 1, 2)
            fg.addWidget(btn_add_ord, 3, 3)
            l1.addWidget(form_box)

            act_row = QHBoxLayout()
            btn_done = QPushButton("Mark Completed")
            btn_done.setObjectName("PrimaryBtn")
            btn_done.clicked.connect(lambda: self._update_order_status("Completed"))
            btn_deliv = QPushButton("Mark Delivered")
            btn_deliv.clicked.connect(lambda: self._update_order_status("Delivered"))
            btn_bill = QPushButton("Send to POS Billing")
            btn_bill.setObjectName("GoldBtn")
            btn_bill.clicked.connect(self._send_order_to_pos)
            act_row.addWidget(btn_done)
            act_row.addWidget(btn_deliv)
            act_row.addWidget(btn_bill)
            act_row.addStretch()
            l1.addLayout(act_row)

            self.tbl_orders = QTableWidget()
            style_table(self.tbl_orders, ["Order ID", "Customer", "Mobile", "Service", "Qty", "Total", "Advance", "Due", "Details", "Status"], stretch_col=3)
            l1.addWidget(self.tbl_orders)
            tabs.addTab(t1, "Customer Service Orders")

            # Tab 2: Configurable Service Price List
            t2 = QWidget()
            l2 = QVBoxLayout(t2)
            sbar = QHBoxLayout()
            self.txt_new_svc = QLineEdit()
            self.txt_new_svc.setPlaceholderText("New Service Name")
            self.txt_new_cat = QLineEdit("Digital Services")
            self.spn_new_price = QDoubleSpinBox()
            self.spn_new_price.setRange(0, 100000)
            self.spn_new_price.setPrefix("₹ ")
            self.spn_new_price.setValue(50.0)
            btn_add_svc = QPushButton("+ Add Service")
            btn_add_svc.setObjectName("PrimaryBtn")
            btn_add_svc.clicked.connect(self._add_catalog_service)
            btn_upd_price = QPushButton("Edit Selected Price")
            btn_upd_price.clicked.connect(self._edit_catalog_price)
            for w in (self.txt_new_svc, self.txt_new_cat, self.spn_new_price, btn_add_svc, btn_upd_price):
                sbar.addWidget(w)
            l2.addLayout(sbar)

            self.tbl_catalog = QTableWidget()
            style_table(self.tbl_catalog, ["Service Name", "Category", "Standard Rate (₹)"], stretch_col=0)
            l2.addWidget(self.tbl_catalog)
            tabs.addTab(t2, "Configurable Service Price List")

            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            cat_rows = self.db.conn.execute(
                "SELECT * FROM online_service_catalog WHERE store_id=? AND is_active=1 ORDER BY service_name", (sid,)
            ).fetchall()
            self.cmb_osvc.blockSignals(True)
            self.cmb_osvc.clear()
            for r in cat_rows:
                self.cmb_osvc.addItem(f"{r['service_name']} ({fmt_inr(r['price'])})", (r["service_name"], float(r["price"])))
            self.cmb_osvc.blockSignals(False)
            self._on_service_selected()

            self.tbl_catalog.setSortingEnabled(False)
            self.tbl_catalog.setRowCount(len(cat_rows))
            for idx, r in enumerate(cat_rows):
                self.tbl_catalog.setItem(idx, 0, QTableWidgetItem(r["service_name"]))
                self.tbl_catalog.setItem(idx, 1, QTableWidgetItem(r["category"]))
                self.tbl_catalog.setItem(idx, 2, QTableWidgetItem(fmt_inr(r["price"])))
                set_row_id(self.tbl_catalog, idx, r["id"])
            self.tbl_catalog.setSortingEnabled(True)

            ord_rows = self.db.conn.execute(
                "SELECT * FROM online_service_orders WHERE store_id=? ORDER BY id DESC", (sid,)
            ).fetchall()
            self.tbl_orders.setSortingEnabled(False)
            self.tbl_orders.setRowCount(len(ord_rows))
            for idx, r in enumerate(ord_rows):
                vals = [
                    r["order_code"], r["customer_name"], r["customer_mobile"], r["service_name"],
                    str(r["quantity"]), fmt_inr(r["total_amount"]), fmt_inr(r["advance_paid"]),
                    fmt_inr(r["due_amount"]), r["details"],
                ]
                for c, v in enumerate(vals):
                    self.tbl_orders.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl_orders, idx, r["id"])
                self.tbl_orders.setCellWidget(idx, 9, make_status_badge(r["status"]))
            self.tbl_orders.setSortingEnabled(True)

        def _on_service_selected(self) -> None:
            data = self.cmb_osvc.currentData()
            if data:
                self.spn_orate.setValue(float(data[1]))

        def _create_order(self) -> None:
            cname = self.txt_ocust.text().strip()
            if not cname:
                QMessageBox.warning(self, "Required", "Enter customer name.")
                return
            data = self.cmb_osvc.currentData()
            svc_name = data[0] if data else "Online Service"
            qty = self.spn_oqty.value()
            rate = self.spn_orate.value()
            total = qty * rate
            adv = self.spn_oadv.value()
            due = max(0.0, total - adv)
            cnt = self.db.conn.execute("SELECT COUNT(*) FROM online_service_orders WHERE store_id=?", (self.main_win.store_id,)).fetchone()[0]
            code = f"OSV-{1001 + cnt}"
            self.db.conn.execute(
                """
                INSERT INTO online_service_orders (
                    store_id, order_code, customer_name, customer_mobile, service_name,
                    quantity, unit_price, total_amount, advance_paid, due_amount, status, details, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (self.main_win.store_id, code, cname, self.txt_omob.text().strip(), svc_name, qty, rate, total, adv, due, "Pending", self.txt_odet.text().strip(), now_str()),
            )
            self.db.conn.commit()
            self.txt_ocust.clear()
            self.txt_omob.clear()
            self.txt_odet.clear()
            self.refresh_data()
            self.main_win.toast(f"Created service order {code}.")

        def _update_order_status(self, status: str) -> None:
            oid = get_selected_row_id(self.tbl_orders)
            if not oid:
                return
            self.db.conn.execute("UPDATE online_service_orders SET status=? WHERE id=? AND store_id=?", (status, oid, self.main_win.store_id))
            self.db.conn.commit()
            self.refresh_data()
            self.main_win.toast(f"Order marked {status}.")

        def _send_order_to_pos(self) -> None:
            oid = get_selected_row_id(self.tbl_orders)
            if not oid:
                return
            r = self.db.conn.execute("SELECT * FROM online_service_orders WHERE id=?", (oid,)).fetchone()
            if not r:
                return
            amt = float(r["due_amount"]) if float(r["due_amount"]) > 0 else float(r["total_amount"])
            self.main_win.send_custom_item_to_pos(
                f"{r['service_name']} ({r['order_code']})", amt, 0.0, "Online Service", r["customer_name"], r["customer_mobile"]
            )

        def _add_catalog_service(self) -> None:
            name = self.txt_new_svc.text().strip()
            if not name:
                return
            self.db.conn.execute(
                "INSERT INTO online_service_catalog (store_id, service_name, category, price) VALUES (?, ?, ?, ?)",
                (self.main_win.store_id, name, self.txt_new_cat.text().strip() or "General", self.spn_new_price.value()),
            )
            self.db.conn.commit()
            self.txt_new_svc.clear()
            self.refresh_data()
            self.main_win.toast("Added service to price list.")

        def _edit_catalog_price(self) -> None:
            cid = get_selected_row_id(self.tbl_catalog)
            if not cid:
                return
            r = self.db.conn.execute("SELECT service_name, price FROM online_service_catalog WHERE id=?", (cid,)).fetchone()
            if not r:
                return
            val, ok = QInputDialog.getDouble(self, "Edit Price", f"New price (₹) for '{r['service_name']}':", float(r["price"]), 0, 100000, 2)
            if ok:
                self.db.conn.execute("UPDATE online_service_catalog SET price=? WHERE id=?", (val, cid))
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Service price updated.")

    # -----------------------------------------------------------------------
    # MODULE F: PRINTING & PHOTOCOPY MANAGEMENT
    # -----------------------------------------------------------------------
    class PrintingPage(QWidget):
        """Module F: B&W/Colour, Single/Double, A4/A3/A5/Custom, Lamination, Binding, Paper Consumption & Daily Report."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)

            hdr = QHBoxLayout()
            t = QLabel("Printing, Photocopy, Lamination & Binding Counter")
            t.setObjectName("SectionTitle")
            hdr.addWidget(t)
            hdr.addStretch()
            self.lbl_daily_summary = QLabel("Today: 0 Sheets | ₹0.00")
            self.lbl_daily_summary.setObjectName("GoldBadge")
            hdr.addWidget(self.lbl_daily_summary)
            lay.addLayout(hdr)

            box = QGroupBox("Log Print / Photocopy Job")
            g = QGridLayout(box)
            self.txt_pcust = QLineEdit("Walk-in Customer")
            self.txt_pmob = QLineEdit()
            self.txt_pmob.setPlaceholderText("Optional mobile")
            self.cmb_jtype = QComboBox()
            self.cmb_jtype.addItems(["Document Print", "Photocopy", "Bulk Printing", "Photo Printing", "Document Scanning"])
            self.cmb_color = QComboBox()
            self.cmb_color.addItems(["Black & White", "Colour"])
            self.cmb_side = QComboBox()
            self.cmb_side.addItems(["Single-Side", "Double-Side"])
            self.cmb_paper = QComboBox()
            self.cmb_paper.addItems(["A4", "A3", "A5", "Legal", "4x6 Photo", "Custom"])
            self.spn_pages = QSpinBox()
            self.spn_pages.setRange(1, 50000)
            self.spn_pages.setValue(1)
            self.spn_copies = QSpinBox()
            self.spn_copies.setRange(1, 5000)
            self.spn_copies.setValue(1)
            self.spn_rate = QDoubleSpinBox()
            self.spn_rate.setRange(0, 5000)
            self.spn_rate.setValue(3.0)
            self.spn_rate.setPrefix("₹ ")
            self.spn_lam = QDoubleSpinBox()
            self.spn_lam.setRange(0, 5000)
            self.spn_lam.setPrefix("₹ ")
            self.spn_bind = QDoubleSpinBox()
            self.spn_bind.setRange(0, 5000)
            self.spn_bind.setPrefix("₹ ")

            for w in (self.cmb_color, self.cmb_side, self.cmb_paper):
                w.currentIndexChanged.connect(self._auto_rate)
            for w in (self.spn_pages, self.spn_copies, self.spn_rate, self.spn_lam, self.spn_bind):
                w.valueChanged.connect(self._recalc)

            self.lbl_calc = QLabel("Total: ₹3.00 | Sheets Used: 1")
            self.lbl_calc.setStyleSheet("font-size: 14px; font-weight: 800; color: #16866E;")

            btn_log = QPushButton("+ Save Print Job")
            btn_log.setObjectName("PrimaryBtn")
            btn_log.clicked.connect(self._save_job)
            btn_pos = QPushButton("Save & Send to POS")
            btn_pos.setObjectName("GoldBtn")
            btn_pos.clicked.connect(lambda: self._save_job(send_pos=True))

            g.addWidget(QLabel("Customer:"), 0, 0)
            g.addWidget(self.txt_pcust, 0, 1)
            g.addWidget(QLabel("Mobile:"), 0, 2)
            g.addWidget(self.txt_pmob, 0, 3)
            g.addWidget(QLabel("Job Type:"), 1, 0)
            g.addWidget(self.cmb_jtype, 1, 1)
            g.addWidget(QLabel("Colour Mode:"), 1, 2)
            g.addWidget(self.cmb_color, 1, 3)
            g.addWidget(QLabel("Side Mode:"), 2, 0)
            g.addWidget(self.cmb_side, 2, 1)
            g.addWidget(QLabel("Paper Size:"), 2, 2)
            g.addWidget(self.cmb_paper, 2, 3)
            g.addWidget(QLabel("Pages:"), 3, 0)
            g.addWidget(self.spn_pages, 3, 1)
            g.addWidget(QLabel("Copies:"), 3, 2)
            g.addWidget(self.spn_copies, 3, 3)
            g.addWidget(QLabel("Rate / Page:"), 4, 0)
            g.addWidget(self.spn_rate, 4, 1)
            g.addWidget(QLabel("Lamination ₹:"), 4, 2)
            g.addWidget(self.spn_lam, 4, 3)
            g.addWidget(QLabel("Binding ₹:"), 5, 0)
            g.addWidget(self.spn_bind, 5, 1)
            g.addWidget(self.lbl_calc, 5, 2, 1, 2)
            g.addWidget(btn_log, 6, 2)
            g.addWidget(btn_pos, 6, 3)
            lay.addWidget(box)

            self.tbl_jobs = QTableWidget()
            style_table(
                self.tbl_jobs,
                ["Date & Time", "Customer", "Job Type", "Mode", "Paper", "Pages×Copies", "Sheets", "Lam/Bind", "Total", "Est. Profit"],
                stretch_col=1,
            )
            lay.addWidget(self.tbl_jobs)
            self._recalc()

        def _auto_rate(self) -> None:
            is_col = self.cmb_color.currentText() == "Colour"
            is_a3 = self.cmb_paper.currentText() == "A3"
            is_dup = self.cmb_side.currentText() == "Double-Side"
            base = 12.0 if is_col else 3.0
            if is_a3:
                base *= 2.2
            if is_dup:
                base *= 0.85
            self.spn_rate.setValue(round(base, 2))
            self._recalc()

        def _recalc(self) -> Tuple[int, float, float]:
            pages = self.spn_pages.value()
            copies = self.spn_copies.value()
            total_pages = pages * copies
            sheets = math.ceil(total_pages / 2) if self.cmb_side.currentText() == "Double-Side" else total_pages
            total = total_pages * self.spn_rate.value() + self.spn_lam.value() + self.spn_bind.value()
            unit_cost = 3.5 if self.cmb_color.currentText() == "Colour" else 0.7
            est_cost = total_pages * unit_cost + (self.spn_lam.value() + self.spn_bind.value()) * 0.4
            self.lbl_calc.setText(f"Total: {fmt_inr(total)}  |  Sheets Used: {sheets}  |  Est. Profit: {fmt_inr(total - est_cost)}")
            return sheets, total, est_cost

        def _save_job(self, send_pos: bool = False) -> None:
            sheets, total, est_cost = self._recalc()
            cust = self.txt_pcust.text().strip() or "Walk-in Customer"
            self.db.conn.execute(
                """
                INSERT INTO print_jobs (
                    store_id, customer_name, customer_mobile, job_type, color_mode, side_mode,
                    paper_size, pages, copies, sheets_used, lamination_charge, binding_charge,
                    unit_rate, total_amount, est_cost, payment_status, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    self.main_win.store_id, cust, self.txt_pmob.text().strip(),
                    self.cmb_jtype.currentText(), self.cmb_color.currentText(), self.cmb_side.currentText(),
                    self.cmb_paper.currentText(), self.spn_pages.value(), self.spn_copies.value(),
                    sheets, self.spn_lam.value(), self.spn_bind.value(), self.spn_rate.value(),
                    total, est_cost, "Paid", now_str(),
                ),
            )
            self.db.conn.execute(
                "INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, 'Income', 'Printing & Photocopy Income', ?, ?, 'Cash', ?, ?)",
                (self.main_win.store_id, f"{self.cmb_jtype.currentText()} ({sheets} sheets) — {cust}", total, today_str(), now_str()),
            )
            self.db.conn.commit()
            self.refresh_data()
            self.main_win.toast(f"Print job saved ({fmt_inr(total)}).")
            if send_pos:
                self.main_win.send_custom_item_to_pos(
                    f"{self.cmb_jtype.currentText()} ({self.cmb_color.currentText()}, {self.cmb_paper.currentText()}, {sheets} sheets)",
                    total, 0.0, "Printing", cust, self.txt_pmob.text().strip(),
                )

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            today = today_str()
            agg = self.db.conn.execute(
                "SELECT COALESCE(SUM(sheets_used),0), COALESCE(SUM(total_amount),0) FROM print_jobs WHERE store_id=? AND substr(created_at,1,10)=?",
                (sid, today),
            ).fetchone()
            self.lbl_daily_summary.setText(f"Today: {int(agg[0])} Sheets Used  |  {fmt_inr(agg[1])}")

            rows = self.db.conn.execute(
                "SELECT * FROM print_jobs WHERE store_id=? ORDER BY id DESC LIMIT 120", (sid,)
            ).fetchall()
            self.tbl_jobs.setSortingEnabled(False)
            self.tbl_jobs.setRowCount(len(rows))
            for idx, r in enumerate(rows):
                vals = [
                    r["created_at"], r["customer_name"], r["job_type"],
                    f"{r['color_mode']} / {r['side_mode']}", r["paper_size"],
                    f"{r['pages']}×{r['copies']}", str(r["sheets_used"]),
                    fmt_inr(float(r["lamination_charge"]) + float(r["binding_charge"])),
                    fmt_inr(r["total_amount"]), fmt_inr(float(r["total_amount"]) - float(r["est_cost"])),
                ]
                for c, v in enumerate(vals):
                    self.tbl_jobs.setItem(idx, c, QTableWidgetItem(v))
            self.tbl_jobs.setSortingEnabled(True)

    # -----------------------------------------------------------------------
    # MODULE H: CUSTOMER MANAGEMENT (CRM & KHATA LEDGER)
    # -----------------------------------------------------------------------
    class CustomersPage(QWidget):
        """Module H: Customer Registration, Search, Voice Input, Due Ledger, Feedback & Complaints."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)

            lbl = QLabel("Customer Management — CRM & Khata Ledger")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            bar = QHBoxLayout()
            self.txt_search = QLineEdit()
            self.txt_search.setPlaceholderText("Search customer by name, mobile, ID, email...")
            self.txt_search.textChanged.connect(self.refresh_data)
            btn_add = QPushButton("+ Add Customer")
            btn_add.setObjectName("PrimaryBtn")
            btn_add.clicked.connect(self._add_customer)
            btn_voice = QPushButton("🎤 Voice Input")
            btn_voice.clicked.connect(self._voice_search)
            btn_pay = QPushButton("Record Due Payment")
            btn_pay.setObjectName("GoldBtn")
            btn_pay.clicked.connect(self._record_due_payment)
            btn_hist = QPushButton("View 360° History")
            btn_hist.clicked.connect(self._view_history)
            btn_fb = QPushButton("Feedback / Complaint")
            btn_fb.clicked.connect(self._edit_feedback)
            for w in (self.txt_search, btn_add, btn_voice, btn_pay, btn_hist, btn_fb):
                bar.addWidget(w)
            lay.addLayout(bar)

            self.tbl = QTableWidget()
            style_table(
                self.tbl,
                ["Customer ID", "Name", "Mobile", "Email", "Address", "Discount%", "Loyalty Pts", "Pending Due", "Feedback / Notes"],
                stretch_col=1,
            )
            lay.addWidget(self.tbl)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            q = self.txt_search.text().strip().lower()
            rows = self.db.conn.execute("SELECT * FROM customers WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            filtered = [
                r for r in rows
                if not q or q in f"{r['customer_code']} {r['name']} {r['mobile']} {r['email']} {r['address']}".lower()
            ]
            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(filtered))
            for idx, r in enumerate(filtered):
                fb = " | ".join(x for x in [r["notes"], r["feedback"], r["complaint"]] if x)
                vals = [
                    r["customer_code"], r["name"], r["mobile"], r["email"], r["address"],
                    f"{r['discount_pct']:g}%", str(r["loyalty_points"]), fmt_inr(r["due_balance"]), fb,
                ]
                for c, v in enumerate(vals):
                    self.tbl.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl, idx, r["id"])
            self.tbl.setSortingEnabled(True)

        def _add_customer(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Register New Customer")
            dlg.setMinimumWidth(440)
            f = QFormLayout(dlg)
            t_name = QLineEdit()
            t_mob = QLineEdit()
            t_email = QLineEdit()
            t_addr = QLineEdit()
            s_disc = QDoubleSpinBox()
            s_disc.setRange(0, 50)
            t_notes = QLineEdit()
            f.addRow("Customer Name *:", t_name)
            f.addRow("Mobile Number *:", t_mob)
            f.addRow("Email:", t_email)
            f.addRow("Address:", t_addr)
            f.addRow("Customer Discount (%):", s_disc)
            f.addRow("Notes:", t_notes)
            btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            btns.accepted.connect(dlg.accept)
            btns.rejected.connect(dlg.reject)
            f.addRow(btns)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                if not t_name.text().strip() or not t_mob.text().strip():
                    QMessageBox.warning(self, "Required", "Name and Mobile Number are required.")
                    return
                code = self.db.generate_customer_code(self.main_win.store_id)
                self.db.conn.execute(
                    "INSERT INTO customers (store_id, customer_code, name, mobile, email, address, discount_pct, notes, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (self.main_win.store_id, code, t_name.text().strip(), t_mob.text().strip(), t_email.text().strip(), t_addr.text().strip(), s_disc.value(), t_notes.text().strip(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Registered customer {code}.")

        def _voice_search(self) -> None:
            ok, text = capture_voice_text()
            if ok:
                self.txt_search.setText(text)
                self.main_win.toast(f"Voice captured: {text}")
            else:
                QMessageBox.information(self, "Voice Input", text)

        def _record_due_payment(self) -> None:
            cid = get_selected_row_id(self.tbl)
            if not cid:
                return
            r = self.db.conn.execute("SELECT name, due_balance FROM customers WHERE id=?", (cid,)).fetchone()
            if not r:
                return
            amt, ok = QInputDialog.getDouble(self, "Receive Due Payment", f"Customer: {r['name']}\nCurrent Due: {fmt_inr(r['due_balance'])}\nEnter amount received (₹):", float(r["due_balance"]), 0, 1000000, 2)
            if ok and amt > 0:
                new_due = max(0.0, float(r["due_balance"]) - amt)
                self.db.conn.execute("UPDATE customers SET due_balance=? WHERE id=?", (new_due, cid))
                self.db.conn.execute(
                    "INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, 'Income', 'Daily Sales Income', ?, ?, 'Cash', ?, ?)",
                    (self.main_win.store_id, f"Khata due received from {r['name']}", amt, today_str(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Recorded {fmt_inr(amt)} payment from {r['name']}.")

        def _view_history(self) -> None:
            cid = get_selected_row_id(self.tbl)
            if not cid:
                return
            r = self.db.conn.execute("SELECT * FROM customers WHERE id=?", (cid,)).fetchone()
            if not r:
                return
            sid = self.main_win.store_id
            invs = self.db.conn.execute("SELECT invoice_no, grand_total, status, created_at FROM invoices WHERE store_id=? AND customer_name=? ORDER BY id DESC LIMIT 10", (sid, r["name"])).fetchall()
            reps = self.db.conn.execute("SELECT job_id, brand_model, status, estimated_cost FROM repairs WHERE store_id=? AND customer_name=? ORDER BY id DESC LIMIT 10", (sid, r["name"])).fetchall()
            svcs = self.db.conn.execute("SELECT order_code, service_name, total_amount, status FROM online_service_orders WHERE store_id=? AND customer_name=? ORDER BY id DESC LIMIT 10", (sid, r["name"])).fetchall()
            lines = [f"Customer: {r['name']} ({r['customer_code']}) | Mobile: {r['mobile']} | Due: {fmt_inr(r['due_balance'])}\n"]
            lines.append(f"--- Invoices ({len(invs)}) ---")
            for x in invs:
                lines.append(f"  {x['invoice_no']} | {fmt_inr(x['grand_total'])} | {x['status']} | {x['created_at'][:10]}")
            lines.append(f"\n--- Repair Jobs ({len(reps)}) ---")
            for x in reps:
                lines.append(f"  {x['job_id']} | {x['brand_model']} | {fmt_inr(x['estimated_cost'])} | {x['status']}")
            lines.append(f"\n--- Online Services ({len(svcs)}) ---")
            for x in svcs:
                lines.append(f"  {x['order_code']} | {x['service_name']} | {fmt_inr(x['total_amount'])} | {x['status']}")
            QMessageBox.information(self, f"360° Customer Profile — {r['name']}", "\n".join(lines))

        def _edit_feedback(self) -> None:
            cid = get_selected_row_id(self.tbl)
            if not cid:
                return
            r = self.db.conn.execute("SELECT name, feedback, complaint FROM customers WHERE id=?", (cid,)).fetchone()
            if not r:
                return
            txt, ok = QInputDialog.getText(self, "Feedback / Complaint", f"Log feedback or complaint for {r['name']}:", QLineEdit.EchoMode.Normal, r["feedback"] or r["complaint"] or "")
            if ok:
                self.db.conn.execute("UPDATE customers SET feedback=? WHERE id=?", (txt.strip(), cid))
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Customer feedback saved.")

    # -----------------------------------------------------------------------
    # MODULE I: HIGH-SPEED BILLING & POS SYSTEM
    # -----------------------------------------------------------------------
    class BillingPOSPage(QWidget):
        """Module I: Fast POS Billing, Barcode Search, Coupons, GST, Split/Credit Payment, A4/Thermal PDF, WhatsApp & Returns."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self.cart: List[Dict[str, Any]] = []
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 14, 20, 14)
            lay.setSpacing(10)

            lbl = QLabel("Billing & Point of Sale (POS) — GST & Thermal/A4 Invoicing")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()

            # TAB 1: NEW INVOICE / POS TERMINAL
            pos_tab = QWidget()
            pos_lay = QVBoxLayout(pos_tab)
            pos_lay.setSpacing(10)

            # Customer & Product Picker Row
            top_row = QHBoxLayout()
            self.txt_cust_name = QLineEdit("Walk-in Customer")
            self.txt_cust_name.setMinimumHeight(38)
            self.txt_cust_name.setPlaceholderText("Customer Name")
            self.txt_cust_mob = QLineEdit()
            self.txt_cust_mob.setMinimumHeight(38)
            self.txt_cust_mob.setPlaceholderText("Customer Mobile (for WhatsApp)")
            self.cmb_existing_cust = QComboBox()
            self.cmb_existing_cust.setMinimumHeight(38)
            self.cmb_existing_cust.currentIndexChanged.connect(self._pick_customer)
            top_row.addWidget(QLabel("Customer:"))
            top_row.addWidget(self.cmb_existing_cust, 1)
            top_row.addWidget(self.txt_cust_name, 1)
            top_row.addWidget(self.txt_cust_mob, 1)
            pos_lay.addLayout(top_row)

            # Add Item Row (Product / Barcode / Custom Service)
            add_row = QHBoxLayout()
            self.txt_barcode_scan = QLineEdit()
            self.txt_barcode_scan.setMinimumHeight(38)
            self.txt_barcode_scan.setPlaceholderText("Scan Barcode or Product Code & press Enter...")
            self.txt_barcode_scan.returnPressed.connect(self._scan_barcode)
            self.cmb_prod = QComboBox()
            self.cmb_prod.setMinimumHeight(38)
            self.spn_qty = QSpinBox()
            self.spn_qty.setRange(1, 500)
            self.spn_qty.setValue(1)
            self.spn_qty.setMinimumHeight(38)
            btn_add_prod = QPushButton("+ Add Product")
            btn_add_prod.setObjectName("PrimaryBtn")
            btn_add_prod.setMinimumHeight(38)
            btn_add_prod.clicked.connect(self._add_selected_product)
            btn_add_custom = QPushButton("+ Add Custom Service / Labour")
            btn_add_custom.setMinimumHeight(38)
            btn_add_custom.clicked.connect(self._add_custom_line)

            add_row.addWidget(self.txt_barcode_scan, 2)
            add_row.addWidget(self.cmb_prod, 3)
            add_row.addWidget(self.spn_qty)
            add_row.addWidget(btn_add_prod)
            add_row.addWidget(btn_add_custom)
            pos_lay.addLayout(add_row)

            # Cart Table
            self.tbl_cart = QTableWidget()
            style_table(self.tbl_cart, ["Item / Description", "Type", "Qty", "Rate (₹)", "GST%", "Line Total", "Remove"], stretch_col=0)
            self.tbl_cart.setMinimumHeight(210)
            pos_lay.addWidget(self.tbl_cart, 1)

            # Checkout Summary & Payment Panel
            chk_box = QFrame()
            chk_box.setObjectName("Card")
            cg = QGridLayout(chk_box)
            cg.setContentsMargins(16, 12, 16, 12)
            cg.setSpacing(10)

            self.txt_coupon = QLineEdit()
            self.txt_coupon.setPlaceholderText("Coupon code (e.g. KARYA10)")
            btn_apply_c = QPushButton("Apply")
            btn_apply_c.clicked.connect(self._apply_coupon)
            c_row = QHBoxLayout()
            c_row.addWidget(self.txt_coupon)
            c_row.addWidget(btn_apply_c)

            self.spn_disc = QDoubleSpinBox()
            self.spn_disc.setRange(0, 1000000)
            self.spn_disc.setPrefix("₹ ")
            self.spn_disc.valueChanged.connect(self._recalc_totals)

            self.cmb_pay_mode = QComboBox()
            self.cmb_pay_mode.addItems(["Cash", "UPI", "Card", "Bank Transfer", "Split Payment", "Credit Sale (Khata)"])
            self.spn_paid = QDoubleSpinBox()
            self.spn_paid.setRange(0, 10000000)
            self.spn_paid.setPrefix("₹ ")
            self.spn_paid.valueChanged.connect(self._update_due_preview)

            self.txt_split_note = QLineEdit()
            self.txt_split_note.setPlaceholderText("Split/UPI Ref or Invoice Notes...")

            self.lbl_totals = QLabel("Subtotal: ₹0.00  |  GST: ₹0.00  |  GRAND TOTAL: ₹0.00")
            self.lbl_totals.setStyleSheet("font-size: 16px; font-weight: 800; color: #16866E;")
            self.lbl_due = QLabel("Balance Due: ₹0.00")
            self.lbl_due.setStyleSheet("font-size: 13px; font-weight: 700; color: #D97706;")

            btn_clear = QPushButton("Clear Cart")
            btn_clear.setMinimumHeight(42)
            btn_clear.clicked.connect(self._clear_cart)
            btn_save_a4 = QPushButton("Generate A4 PDF Invoice")
            btn_save_a4.setObjectName("PrimaryBtn")
            btn_save_a4.setMinimumHeight(42)
            btn_save_a4.clicked.connect(lambda: self._finalize_invoice(thermal=False))
            btn_save_th = QPushButton("Thermal 80mm Receipt")
            btn_save_th.setObjectName("GoldBtn")
            btn_save_th.setMinimumHeight(42)
            btn_save_th.clicked.connect(lambda: self._finalize_invoice(thermal=True))

            cg.addWidget(QLabel("Coupon Code:"), 0, 0)
            cg.addLayout(c_row, 0, 1)
            cg.addWidget(QLabel("Extra Discount:"), 0, 2)
            cg.addWidget(self.spn_disc, 0, 3)
            cg.addWidget(QLabel("Payment Mode:"), 1, 0)
            cg.addWidget(self.cmb_pay_mode, 1, 1)
            cg.addWidget(QLabel("Amount Paid:"), 1, 2)
            cg.addWidget(self.spn_paid, 1, 3)
            cg.addWidget(QLabel("Payment Ref / Notes:"), 2, 0)
            cg.addWidget(self.txt_split_note, 2, 1, 1, 3)
            cg.addWidget(self.lbl_totals, 3, 0, 1, 3)
            cg.addWidget(self.lbl_due, 3, 3)
            cg.addWidget(btn_clear, 4, 1)
            cg.addWidget(btn_save_th, 4, 2)
            cg.addWidget(btn_save_a4, 4, 3)
            pos_lay.addWidget(chk_box)
            tabs.addTab(pos_tab, "POS Terminal")

            # TAB 2: INVOICE HISTORY, DUPLICATE, CANCEL & REFUNDS
            hist_tab = QWidget()
            hl = QVBoxLayout(hist_tab)
            hbar = QHBoxLayout()
            btn_reprint_a4 = QPushButton("Open / Print A4 PDF")
            btn_reprint_a4.setObjectName("PrimaryBtn")
            btn_reprint_a4.clicked.connect(lambda: self._reprint_selected(False))
            btn_reprint_th = QPushButton("Thermal 80mm PDF")
            btn_reprint_th.clicked.connect(lambda: self._reprint_selected(True))
            btn_wa = QPushButton("Share on WhatsApp")
            btn_wa.setObjectName("GoldBtn")
            btn_wa.clicked.connect(self._share_invoice_whatsapp)
            btn_dup = QPushButton("Duplicate to Cart")
            btn_dup.clicked.connect(self._duplicate_invoice)
            btn_cancel = QPushButton("Cancel / Refund Invoice")
            btn_cancel.setObjectName("DangerBtn")
            btn_cancel.clicked.connect(self._cancel_invoice)
            for w in (btn_reprint_a4, btn_reprint_th, btn_wa, btn_dup, btn_cancel):
                hbar.addWidget(w)
            hbar.addStretch()
            hl.addLayout(hbar)

            self.tbl_inv = QTableWidget()
            style_table(
                self.tbl_inv,
                ["Invoice No", "Date", "Customer", "Subtotal", "GST", "Grand Total", "Paid", "Due", "Mode", "Status"],
                stretch_col=2,
            )
            hl.addWidget(self.tbl_inv)
            tabs.addTab(hist_tab, "Invoice History & Returns")

            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            # Populate customers dropdown
            self.cmb_existing_cust.blockSignals(True)
            self.cmb_existing_cust.clear()
            self.cmb_existing_cust.addItem("-- Walk-in / Manual Customer --", None)
            for c in self.db.conn.execute("SELECT id, name, mobile, discount_pct FROM customers WHERE store_id=? ORDER BY name", (sid,)).fetchall():
                self.cmb_existing_cust.addItem(f"{c['name']} ({c['mobile']})", dict(c))
            self.cmb_existing_cust.blockSignals(False)

            # Populate products dropdown
            self.cmb_prod.clear()
            for p in self.db.conn.execute("SELECT * FROM products WHERE store_id=? AND is_active=1 ORDER BY name", (sid,)).fetchall():
                self.cmb_prod.addItem(f"{p['name']} [{p['product_code']}] — {fmt_inr(p['selling_price'])} (Qty: {p['stock_qty']})", dict(p))

            # Populate invoice history
            invs = self.db.conn.execute("SELECT * FROM invoices WHERE store_id=? ORDER BY id DESC LIMIT 150", (sid,)).fetchall()
            self.tbl_inv.setSortingEnabled(False)
            self.tbl_inv.setRowCount(len(invs))
            for idx, r in enumerate(invs):
                vals = [
                    r["invoice_no"], r["created_at"][:16], r["customer_name"],
                    fmt_inr(r["subtotal"]), fmt_inr(r["gst_amount"]), fmt_inr(r["grand_total"]),
                    fmt_inr(r["paid_amount"]), fmt_inr(r["due_amount"]), r["payment_mode"],
                ]
                for c, v in enumerate(vals):
                    self.tbl_inv.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl_inv, idx, r["id"])
                self.tbl_inv.setCellWidget(idx, 9, make_status_badge(r["status"]))
            self.tbl_inv.setSortingEnabled(True)

        def _pick_customer(self) -> None:
            data = self.cmb_existing_cust.currentData()
            if data:
                self.txt_cust_name.setText(data["name"])
                self.txt_cust_mob.setText(data["mobile"])

        def _scan_barcode(self) -> None:
            code = self.txt_barcode_scan.text().strip()
            if not code:
                return
            r = self.db.conn.execute(
                "SELECT * FROM products WHERE store_id=? AND is_active=1 AND (barcode=? OR product_code=?)",
                (self.main_win.store_id, code, code),
            ).fetchone()
            if not r:
                QMessageBox.warning(self, "Not Found", f"No product found with barcode/code '{code}'.")
                return
            self.add_item_to_cart(dict(r)["name"], "Product", 1, float(r["selling_price"]), float(r["gst_pct"]), int(r["id"]))
            self.txt_barcode_scan.clear()

        def _add_selected_product(self) -> None:
            p = self.cmb_prod.currentData()
            if not p:
                return
            self.add_item_to_cart(p["name"], "Product", self.spn_qty.value(), float(p["selling_price"]), float(p["gst_pct"]), int(p["id"]))

        def _add_custom_line(self) -> None:
            name, ok1 = QInputDialog.getText(self, "Custom Service / Labour", "Enter service, repair, or spare part description:")
            if not ok1 or not name.strip():
                return
            rate, ok2 = QInputDialog.getDouble(self, "Rate", "Unit price (₹):", 250.0, 0, 1000000, 2)
            if not ok2:
                return
            gst, ok3 = QInputDialog.getDouble(self, "GST %", "GST % (0 for exempt):", 18.0, 0, 28, 1)
            if not ok3:
                return
            self.add_item_to_cart(name.strip(), "Service", 1, rate, gst, None)

        def add_item_to_cart(
            self,
            name: str,
            item_type: str,
            qty: float,
            unit_price: float,
            gst_pct: float,
            product_id: Optional[int] = None,
            customer_name: str = "",
            customer_mobile: str = "",
        ) -> None:
            if customer_name:
                self.txt_cust_name.setText(customer_name)
            if customer_mobile:
                self.txt_cust_mob.setText(customer_mobile)
            self.cart.append(
                {
                    "uid": secrets.token_hex(4),
                    "product_id": product_id,
                    "item_name": name,
                    "item_type": item_type,
                    "quantity": float(qty),
                    "unit_price": float(unit_price),
                    "gst_pct": float(gst_pct),
                }
            )
            self._render_cart()

        def _remove_cart_uid(self, uid: str) -> None:
            self.cart = [x for x in self.cart if x["uid"] != uid]
            self._render_cart()

        def _render_cart(self) -> None:
            self.tbl_cart.setSortingEnabled(False)
            self.tbl_cart.setRowCount(len(self.cart))
            for idx, it in enumerate(self.cart):
                base = it["quantity"] * it["unit_price"]
                gst = base * (it["gst_pct"] / 100.0)
                line_total = base + gst
                it["line_total"] = line_total
                self.tbl_cart.setItem(idx, 0, QTableWidgetItem(it["item_name"]))
                self.tbl_cart.setItem(idx, 1, QTableWidgetItem(it["item_type"]))
                self.tbl_cart.setItem(idx, 2, QTableWidgetItem(f"{it['quantity']:g}"))
                self.tbl_cart.setItem(idx, 3, QTableWidgetItem(fmt_inr(it["unit_price"])))
                self.tbl_cart.setItem(idx, 4, QTableWidgetItem(f"{it['gst_pct']:g}%"))
                self.tbl_cart.setItem(idx, 5, QTableWidgetItem(fmt_inr(line_total)))

                # DPI-safe remove button bound by unique item uid
                btn_rm = QPushButton("✕")
                btn_rm.setObjectName("DangerBtn")
                btn_rm.setFixedSize(36, 28)
                uid = it["uid"]
                btn_rm.clicked.connect(lambda _checked=False, u=uid: self._remove_cart_uid(u))
                wrap = QWidget()
                wl = QHBoxLayout(wrap)
                wl.setContentsMargins(2, 2, 2, 2)
                wl.setAlignment(Qt.AlignmentFlag.AlignCenter)
                wl.addWidget(btn_rm)
                self.tbl_cart.setCellWidget(idx, 6, wrap)
            self._recalc_totals()

        def _apply_coupon(self) -> None:
            code = self.txt_coupon.text().strip().upper()
            if not code:
                return
            r = self.db.conn.execute(
                "SELECT * FROM offers_coupons WHERE store_id=? AND UPPER(code)=? AND is_active=1",
                (self.main_win.store_id, code),
            ).fetchone()
            if not r:
                QMessageBox.warning(self, "Invalid Coupon", f"Coupon '{code}' not found or inactive.")
                return
            sub = sum(it["quantity"] * it["unit_price"] for it in self.cart)
            if sub < float(r["min_amount"]):
                QMessageBox.warning(self, "Minimum Amount", f"Coupon requires minimum subtotal of {fmt_inr(r['min_amount'])}.")
                return
            disc = round(sub * (float(r["discount_pct"]) / 100.0), 2)
            self.spn_disc.setValue(disc)
            self.main_win.toast(f"Applied coupon {code} ({r['discount_pct']:g}% off = {fmt_inr(disc)}).")

        def _recalc_totals(self) -> Tuple[float, float, float, float]:
            sub = sum(it["quantity"] * it["unit_price"] for it in self.cart)
            gst = sum((it["quantity"] * it["unit_price"]) * (it["gst_pct"] / 100.0) for it in self.cart)
            disc = min(sub + gst, self.spn_disc.value())
            grand = max(0.0, sub + gst - disc)
            self.lbl_totals.setText(f"Subtotal: {fmt_inr(sub)}  |  Discount: {fmt_inr(disc)}  |  GST: {fmt_inr(gst)}  |  GRAND TOTAL: {fmt_inr(grand)}")
            self.spn_paid.blockSignals(True)
            if self.cmb_pay_mode.currentText() == "Credit Sale (Khata)":
                self.spn_paid.setValue(0.0)
            else:
                self.spn_paid.setValue(round(grand, 2))
            self.spn_paid.blockSignals(False)
            self._update_due_preview()
            return sub, disc, gst, grand

        def _update_due_preview(self) -> None:
            sub = sum(it["quantity"] * it["unit_price"] for it in self.cart)
            gst = sum((it["quantity"] * it["unit_price"]) * (it["gst_pct"] / 100.0) for it in self.cart)
            grand = max(0.0, sub + gst - self.spn_disc.value())
            due = max(0.0, grand - self.spn_paid.value())
            self.lbl_due.setText(f"Balance Due: {fmt_inr(due)}")

        def _clear_cart(self) -> None:
            self.cart.clear()
            self.spn_disc.setValue(0.0)
            self.txt_coupon.clear()
            self._render_cart()

        def _finalize_invoice(self, thermal: bool = False) -> None:
            if not self.cart:
                QMessageBox.warning(self, "Empty Cart", "Add at least one product or service before creating an invoice.")
                return
            sid = self.main_win.store_id
            sub, disc, gst, grand = self._recalc_totals()
            paid = self.spn_paid.value()
            due = max(0.0, round(grand - paid, 2))
            status = "Paid" if due <= 0.01 else ("Partial" if paid > 0 else "Due")
            inv_no = self.db.next_invoice_number(sid)
            cust_data = self.cmb_existing_cust.currentData()
            cust_id = cust_data["id"] if cust_data else None
            cname = self.txt_cust_name.text().strip() or "Walk-in Customer"
            cmob = self.txt_cust_mob.text().strip()
            now = now_str()

            cur = self.db.conn.execute(
                """
                INSERT INTO invoices (
                    store_id, invoice_no, customer_id, customer_name, customer_mobile,
                    subtotal, discount_amount, coupon_code, gst_amount, grand_total,
                    paid_amount, due_amount, payment_mode, split_details, status, notes, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    sid, inv_no, cust_id, cname, cmob, sub, disc, self.txt_coupon.text().strip().upper(),
                    gst, grand, paid, due, self.cmb_pay_mode.currentText(),
                    self.txt_split_note.text().strip(), status, self.txt_split_note.text().strip(), now,
                ),
            )
            inv_id = int(cur.lastrowid)
            for it in self.cart:
                self.db.conn.execute(
                    """
                    INSERT INTO invoice_items (
                        store_id, invoice_id, item_type, product_id, item_name,
                        quantity, unit_price, gst_pct, line_total
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (sid, inv_id, it["item_type"], it["product_id"], it["item_name"], it["quantity"], it["unit_price"], it["gst_pct"], it["line_total"]),
                )
                if it["product_id"]:
                    self.db.conn.execute(
                        "UPDATE products SET stock_qty = MAX(0, stock_qty - ?) WHERE id=? AND store_id=?",
                        (int(it["quantity"]), it["product_id"], sid),
                    )
                    self.db.conn.execute(
                        "INSERT INTO stock_movements (store_id, product_id, product_name, movement_type, qty_change, reference, notes, created_at) VALUES (?, ?, ?, 'POS Sale', ?, ?, ?, ?)",
                        (sid, it["product_id"], it["item_name"], -int(it["quantity"]), inv_no, f"Sold to {cname}", now),
                    )
            if cust_id:
                pts = int(grand // 100)
                self.db.conn.execute(
                    "UPDATE customers SET due_balance = due_balance + ?, loyalty_points = loyalty_points + ? WHERE id=?",
                    (due, pts, cust_id),
                )
            self.db.log_audit(sid, self.main_win.store["username"], "Invoice Created", f"{inv_no} — {fmt_inr(grand)} ({status})")
            self.db.conn.commit()

            store = self.db.get_store(sid)
            inv_row = dict(self.db.conn.execute("SELECT * FROM invoices WHERE id=?", (inv_id,)).fetchone())
            items_rows = [dict(r) for r in self.db.conn.execute("SELECT * FROM invoice_items WHERE invoice_id=?", (inv_id,)).fetchall()]
            suffix = "Thermal" if thermal else "A4"
            pdf_path = EXPORTS_DIR / f"Invoice_{inv_no}_{suffix}.pdf"
            ok, res = DocumentEngine.generate_invoice_pdf(store, inv_row, items_rows, pdf_path, thermal=thermal)
            self._clear_cart()
            self.refresh_data()
            if ok:
                print_or_open_file(res)
                self.main_win.toast(f"Invoice {inv_no} generated & opened!")
            else:
                QMessageBox.information(self, "Invoice Saved", f"Invoice {inv_no} saved to database.\n({res})")

        def _reprint_selected(self, thermal: bool) -> None:
            iid = get_selected_row_id(self.tbl_inv)
            if not iid:
                return
            inv = dict(self.db.conn.execute("SELECT * FROM invoices WHERE id=?", (iid,)).fetchone())
            items = [dict(r) for r in self.db.conn.execute("SELECT * FROM invoice_items WHERE invoice_id=?", (iid,)).fetchall()]
            store = self.db.get_store(self.main_win.store_id)
            out = EXPORTS_DIR / f"Invoice_{inv['invoice_no']}_{'Thermal' if thermal else 'A4'}.pdf"
            ok, res = DocumentEngine.generate_invoice_pdf(store, inv, items, out, thermal=thermal)
            if ok:
                print_or_open_file(res)
                self.main_win.toast(f"Opened {out.name}")
            else:
                QMessageBox.warning(self, "PDF Error", res)

        def _share_invoice_whatsapp(self) -> None:
            iid = get_selected_row_id(self.tbl_inv)
            if not iid:
                return
            inv = self.db.conn.execute("SELECT * FROM invoices WHERE id=?", (iid,)).fetchone()
            store = self.db.get_store(self.main_win.store_id)
            msg = (
                f"Invoice from {store.get('store_name', APP_NAME)}\n"
                f"Invoice No: {inv['invoice_no']}\nCustomer: {inv['customer_name']}\n"
                f"Grand Total: {fmt_inr(inv['grand_total'])}\nPaid: {fmt_inr(inv['paid_amount'])} | Due: {fmt_inr(inv['due_amount'])}\n"
                f"Thank you for your business!"
            )
            open_whatsapp(inv["customer_mobile"], msg)
            self.main_win.toast("Opened WhatsApp bill summary.")

        def _duplicate_invoice(self) -> None:
            iid = get_selected_row_id(self.tbl_inv)
            if not iid:
                return
            inv = self.db.conn.execute("SELECT * FROM invoices WHERE id=?", (iid,)).fetchone()
            items = self.db.conn.execute("SELECT * FROM invoice_items WHERE invoice_id=?", (iid,)).fetchall()
            self._clear_cart()
            for it in items:
                self.add_item_to_cart(it["item_name"], it["item_type"], it["quantity"], it["unit_price"], it["gst_pct"], it["product_id"], inv["customer_name"], inv["customer_mobile"])
            self.main_win.toast(f"Duplicated {inv['invoice_no']} into POS cart.")

        def _cancel_invoice(self) -> None:
            iid = get_selected_row_id(self.tbl_inv)
            if not iid:
                return
            inv = self.db.conn.execute("SELECT * FROM invoices WHERE id=?", (iid,)).fetchone()
            if inv["status"] == "Cancelled":
                return
            if QMessageBox.question(self, "Cancel / Refund", f"Cancel & refund invoice {inv['invoice_no']} and restore product stock?") == QMessageBox.StandardButton.Yes:
                items = self.db.conn.execute("SELECT * FROM invoice_items WHERE invoice_id=?", (iid,)).fetchall()
                for it in items:
                    if it["product_id"]:
                        self.db.conn.execute("UPDATE products SET stock_qty = stock_qty + ? WHERE id=?", (int(it["quantity"]), it["product_id"]))
                self.db.conn.execute("UPDATE invoices SET status='Cancelled', due_amount=0 WHERE id=?", (iid,))
                self.db.log_audit(self.main_win.store_id, self.main_win.store["username"], "Invoice Cancelled", f"Refunded {inv['invoice_no']}")
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Invoice {inv['invoice_no']} cancelled & stock restored.")


    # =======================================================================
    # PART 8: PURCHASES/SUPPLIERS, CASHBOOK, EMPLOYEES, APPOINTMENTS & OFFERS/AMC
    # =======================================================================
    class PurchasesSuppliersPage(QWidget):
        """Module J: Suppliers, Purchase Orders/Invoices, Automatic Stock Addition, Purchase Returns & Ledger."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Purchase & Supplier Management")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()

            # Tab 1: Purchases
            t1 = QWidget()
            l1 = QVBoxLayout(t1)
            pbar = QHBoxLayout()
            btn_new_po = QPushButton("+ New Purchase Invoice (Auto Stock Add)")
            btn_new_po.setObjectName("PrimaryBtn")
            btn_new_po.clicked.connect(self._new_purchase)
            btn_ret = QPushButton("Mark Purchase Return")
            btn_ret.setObjectName("DangerBtn")
            btn_ret.clicked.connect(self._return_purchase)
            pbar.addWidget(btn_new_po)
            pbar.addWidget(btn_ret)
            pbar.addStretch()
            l1.addLayout(pbar)
            self.tbl_po = QTableWidget()
            style_table(self.tbl_po, ["Purchase No", "Date", "Supplier", "Product", "Qty", "Unit Cost", "Total Cost", "Paid", "Due", "Status"], stretch_col=3)
            l1.addWidget(self.tbl_po)
            tabs.addTab(t1, "Purchase Invoices & Orders")

            # Tab 2: Suppliers
            t2 = QWidget()
            l2 = QVBoxLayout(t2)
            sbar = QHBoxLayout()
            btn_add_sup = QPushButton("+ Add Supplier")
            btn_add_sup.setObjectName("PrimaryBtn")
            btn_add_sup.clicked.connect(self._add_supplier)
            btn_pay_sup = QPushButton("Record Supplier Payment")
            btn_pay_sup.setObjectName("GoldBtn")
            btn_pay_sup.clicked.connect(self._pay_supplier)
            sbar.addWidget(btn_add_sup)
            sbar.addWidget(btn_pay_sup)
            sbar.addStretch()
            l2.addLayout(sbar)
            self.tbl_sup = QTableWidget()
            style_table(self.tbl_sup, ["Supplier Name", "Contact Person", "Mobile", "Email", "GSTIN", "Address", "Outstanding Balance"], stretch_col=0)
            l2.addWidget(self.tbl_sup)
            tabs.addTab(t2, "Suppliers & Ledger")

            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            pos = self.db.conn.execute("SELECT * FROM purchases WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_po.setSortingEnabled(False)
            self.tbl_po.setRowCount(len(pos))
            for idx, r in enumerate(pos):
                vals = [r["purchase_no"], r["created_at"][:10], r["supplier_name"], r["product_name"], str(r["quantity"]), fmt_inr(r["unit_cost"]), fmt_inr(r["total_cost"]), fmt_inr(r["paid_amount"]), fmt_inr(r["due_amount"])]
                for c, v in enumerate(vals):
                    self.tbl_po.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl_po, idx, r["id"])
                self.tbl_po.setCellWidget(idx, 9, make_status_badge(r["status"]))
            self.tbl_po.setSortingEnabled(True)

            sups = self.db.conn.execute("SELECT * FROM suppliers WHERE store_id=? ORDER BY name", (sid,)).fetchall()
            self.tbl_sup.setSortingEnabled(False)
            self.tbl_sup.setRowCount(len(sups))
            for idx, r in enumerate(sups):
                vals = [r["name"], r["contact_person"], r["mobile"], r["email"], r["gstin"], r["address"], fmt_inr(r["outstanding_balance"])]
                for c, v in enumerate(vals):
                    self.tbl_sup.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl_sup, idx, r["id"])
            self.tbl_sup.setSortingEnabled(True)

        def _add_supplier(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Register Supplier")
            dlg.setMinimumWidth(420)
            f = QFormLayout(dlg)
            t_name, t_cp, t_mob, t_em, t_gst, t_addr = QLineEdit(), QLineEdit(), QLineEdit(), QLineEdit(), QLineEdit(), QLineEdit()
            f.addRow("Supplier Name *:", t_name)
            f.addRow("Contact Person:", t_cp)
            f.addRow("Mobile:", t_mob)
            f.addRow("Email:", t_em)
            f.addRow("GSTIN:", t_gst)
            f.addRow("Address:", t_addr)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_name.text().strip():
                self.db.conn.execute(
                    "INSERT INTO suppliers (store_id, name, contact_person, mobile, email, address, gstin, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                    (self.main_win.store_id, t_name.text().strip(), t_cp.text().strip(), t_mob.text().strip(), t_em.text().strip(), t_addr.text().strip(), t_gst.text().strip(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Supplier registered.")

        def _new_purchase(self) -> None:
            sid = self.main_win.store_id
            sups = self.db.conn.execute("SELECT id, name FROM suppliers WHERE store_id=? ORDER BY name", (sid,)).fetchall()
            prods = self.db.conn.execute("SELECT id, name, purchase_price FROM products WHERE store_id=? AND is_active=1 ORDER BY name", (sid,)).fetchall()
            dlg = QDialog(self)
            dlg.setWindowTitle("New Purchase Invoice Entry")
            dlg.setMinimumWidth(460)
            f = QFormLayout(dlg)
            cmb_s = QComboBox()
            cmb_s.setEditable(True)
            for s in sups:
                cmb_s.addItem(s["name"], s["id"])
            cmb_p = QComboBox()
            cmb_p.setEditable(True)
            for p in prods:
                cmb_p.addItem(p["name"], (p["id"], float(p["purchase_price"])))
            s_qty = QSpinBox()
            s_qty.setRange(1, 50000)
            s_qty.setValue(5)
            s_cost = QDoubleSpinBox()
            s_cost.setRange(0, 10000000)
            s_cost.setValue(1000.0)
            s_paid = QDoubleSpinBox()
            s_paid.setRange(0, 10000000)
            s_paid.setValue(5000.0)
            f.addRow("Supplier *:", cmb_s)
            f.addRow("Product *:", cmb_p)
            f.addRow("Quantity:", s_qty)
            f.addRow("Unit Purchase Cost (₹):", s_cost)
            f.addRow("Amount Paid Now (₹):", s_paid)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                sname = cmb_s.currentText().strip() or "General Supplier"
                sup_id = cmb_s.currentData()
                pdata = cmb_p.currentData()
                pid = pdata[0] if isinstance(pdata, tuple) else None
                pname = cmb_p.currentText().strip() or "Purchased Stock"
                qty = s_qty.value()
                total = qty * s_cost.value()
                paid = s_paid.value()
                due = max(0.0, total - paid)
                cnt = self.db.conn.execute("SELECT COUNT(*) FROM purchases WHERE store_id=?", (sid,)).fetchone()[0]
                po_no = f"PO-{1001 + cnt}"
                self.db.conn.execute(
                    "INSERT INTO purchases (store_id, purchase_no, supplier_id, supplier_name, product_id, product_name, quantity, unit_cost, total_cost, paid_amount, due_amount, status, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Received', ?)",
                    (sid, po_no, sup_id, sname, pid, pname, qty, s_cost.value(), total, paid, due, now_str()),
                )
                if pid:
                    self.db.conn.execute("UPDATE products SET stock_qty = stock_qty + ?, purchase_price = ? WHERE id=?", (qty, s_cost.value(), pid))
                    self.db.conn.execute(
                        "INSERT INTO stock_movements (store_id, product_id, product_name, movement_type, qty_change, reference, notes, created_at) VALUES (?, ?, ?, 'Purchase In', ?, ?, ?, ?)",
                        (sid, pid, pname, qty, po_no, f"From {sname}", now_str()),
                    )
                if sup_id and due > 0:
                    self.db.conn.execute("UPDATE suppliers SET outstanding_balance = outstanding_balance + ? WHERE id=?", (due, sup_id))
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Purchase {po_no} saved & stock updated (+{qty}).")

        def _return_purchase(self) -> None:
            poid = get_selected_row_id(self.tbl_po)
            if not poid:
                return
            r = self.db.conn.execute("SELECT * FROM purchases WHERE id=?", (poid,)).fetchone()
            if not r or r["status"] == "Cancelled":
                return
            if QMessageBox.question(self, "Purchase Return", f"Return {r['purchase_no']} ({r['quantity']} × {r['product_name']})?") == QMessageBox.StandardButton.Yes:
                self.db.conn.execute("UPDATE purchases SET status='Cancelled', due_amount=0 WHERE id=?", (poid,))
                if r["product_id"]:
                    self.db.conn.execute("UPDATE products SET stock_qty = MAX(0, stock_qty - ?) WHERE id=?", (r["quantity"], r["product_id"]))
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Purchase return recorded & stock deducted.")

        def _pay_supplier(self) -> None:
            sup_id = get_selected_row_id(self.tbl_sup)
            if not sup_id:
                return
            r = self.db.conn.execute("SELECT name, outstanding_balance FROM suppliers WHERE id=?", (sup_id,)).fetchone()
            amt, ok = QInputDialog.getDouble(self, "Supplier Payment", f"Pay {r['name']} (Due: {fmt_inr(r['outstanding_balance'])}):", float(r["outstanding_balance"]), 0, 10000000, 2)
            if ok and amt > 0:
                self.db.conn.execute("UPDATE suppliers SET outstanding_balance = MAX(0, outstanding_balance - ?) WHERE id=?", (amt, sup_id))
                self.db.conn.execute(
                    "INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, 'Expense', 'Other Expenses', ?, ?, 'Bank Transfer', ?, ?)",
                    (self.main_win.store_id, f"Supplier payment to {r['name']}", amt, today_str(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Paid {fmt_inr(amt)} to {r['name']}.")

    # -----------------------------------------------------------------------
    # MODULE K: EXPENSE & INCOME CASHBOOK
    # -----------------------------------------------------------------------
    class CashbookPage(QWidget):
        """Module K: Daily Cashbook, Expenses, Additional Income & Profit/Loss Overview."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)

            hdr = QHBoxLayout()
            t = QLabel("Expense, Income & Daily Cashbook")
            t.setObjectName("SectionTitle")
            hdr.addWidget(t)
            hdr.addStretch()
            self.lbl_summary = QLabel("Income: ₹0 | Expense: ₹0 | Net: ₹0")
            self.lbl_summary.setObjectName("GoldBadge")
            hdr.addWidget(self.lbl_summary)
            lay.addLayout(hdr)

            box = QGroupBox("Record Cashbook Entry")
            g = QGridLayout(box)
            self.cmb_type = QComboBox()
            self.cmb_type.addItems(["Expense", "Income"])
            self.cmb_type.currentTextChanged.connect(self._sync_cats)
            self.cmb_cat = QComboBox()
            self.spn_amt = QDoubleSpinBox()
            self.spn_amt.setRange(0, 10000000)
            self.spn_amt.setPrefix("₹ ")
            self.cmb_mode = QComboBox()
            self.cmb_mode.addItems(["Cash", "UPI", "Bank Transfer", "Card"])
            self.txt_date = QLineEdit(today_str())
            self.txt_desc = QLineEdit()
            self.txt_desc.setPlaceholderText("Description (e.g. Shop rent, electricity bill, misc income)")
            btn_add = QPushButton("+ Add Entry")
            btn_add.setObjectName("PrimaryBtn")
            btn_add.clicked.connect(self._add_entry)

            g.addWidget(QLabel("Type:"), 0, 0)
            g.addWidget(self.cmb_type, 0, 1)
            g.addWidget(QLabel("Category:"), 0, 2)
            g.addWidget(self.cmb_cat, 0, 3)
            g.addWidget(QLabel("Amount:"), 1, 0)
            g.addWidget(self.spn_amt, 1, 1)
            g.addWidget(QLabel("Mode:"), 1, 2)
            g.addWidget(self.cmb_mode, 1, 3)
            g.addWidget(QLabel("Date:"), 2, 0)
            g.addWidget(self.txt_date, 2, 1)
            g.addWidget(QLabel("Notes:"), 2, 2)
            g.addWidget(self.txt_desc, 2, 3)
            g.addWidget(btn_add, 3, 3)
            lay.addWidget(box)

            self.tbl = QTableWidget()
            style_table(self.tbl, ["Date", "Type", "Category", "Description", "Mode", "Amount"], stretch_col=3)
            lay.addWidget(self.tbl)
            self._sync_cats("Expense")

        def _sync_cats(self, etype: str) -> None:
            self.cmb_cat.clear()
            self.cmb_cat.addItems(EXPENSE_CATEGORIES if etype == "Expense" else INCOME_CATEGORIES)

        def _add_entry(self) -> None:
            amt = self.spn_amt.value()
            if amt <= 0:
                QMessageBox.warning(self, "Amount", "Enter an amount greater than 0.")
                return
            self.db.conn.execute(
                "INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (self.main_win.store_id, self.cmb_type.currentText(), self.cmb_cat.currentText(), self.txt_desc.text().strip(), amt, self.cmb_mode.currentText(), self.txt_date.text().strip() or today_str(), now_str()),
            )
            self.db.conn.commit()
            self.spn_amt.setValue(0.0)
            self.txt_desc.clear()
            self.refresh_data()
            self.main_win.toast("Cashbook entry saved.")

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            rows = self.db.conn.execute("SELECT * FROM cashbook WHERE store_id=? ORDER BY id DESC LIMIT 200", (sid,)).fetchall()
            inc = sum(float(r["amount"]) for r in rows if r["entry_type"] == "Income")
            exp = sum(float(r["amount"]) for r in rows if r["entry_type"] == "Expense")
            self.lbl_summary.setText(f"Cashbook Income: {fmt_inr(inc)}  |  Expenses: {fmt_inr(exp)}  |  Net: {fmt_inr(inc - exp)}")
            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(rows))
            for idx, r in enumerate(rows):
                self.tbl.setItem(idx, 0, QTableWidgetItem(r["entry_date"]))
                self.tbl.setCellWidget(idx, 1, make_status_badge("Paid" if r["entry_type"] == "Income" else "Due"))
                self.tbl.setItem(idx, 2, QTableWidgetItem(r["category"]))
                self.tbl.setItem(idx, 3, QTableWidgetItem(r["description"]))
                self.tbl.setItem(idx, 4, QTableWidgetItem(r["payment_mode"]))
                self.tbl.setItem(idx, 5, QTableWidgetItem(fmt_inr(r["amount"])))
            self.tbl.setSortingEnabled(True)

    # -----------------------------------------------------------------------
    # MODULE L: EMPLOYEE & TECHNICIAN MANAGEMENT
    # -----------------------------------------------------------------------
    class EmployeesPage(QWidget):
        """Module L: Employees, Technicians, Attendance, Salaries & Repair Performance Stats."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Employee & Technician Management")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            bar = QHBoxLayout()
            btn_add = QPushButton("+ Add Employee / Technician")
            btn_add.setObjectName("PrimaryBtn")
            btn_add.clicked.connect(self._add_emp)
            btn_att = QPushButton("Mark Today's Attendance")
            btn_att.setObjectName("GoldBtn")
            btn_att.clicked.connect(self._mark_attendance)
            btn_sal = QPushButton("Pay Salary (Log to Cashbook)")
            btn_sal.clicked.connect(self._pay_salary)
            for w in (btn_add, btn_att, btn_sal):
                bar.addWidget(w)
            bar.addStretch()
            lay.addLayout(bar)

            tabs = QTabWidget()
            self.tbl_emp = QTableWidget()
            style_table(self.tbl_emp, ["Emp ID", "Name", "Mobile", "Designation", "Role/Access", "Monthly Salary", "Jobs Done", "Active Jobs"], stretch_col=1)
            tabs.addTab(self.tbl_emp, "Staff & Technician Performance")

            self.tbl_att = QTableWidget()
            style_table(self.tbl_att, ["Date", "Employee", "Status", "Salary Paid", "Notes"], stretch_col=1)
            tabs.addTab(self.tbl_att, "Attendance & Payroll Log")
            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            emps = self.db.conn.execute("SELECT * FROM employees WHERE store_id=? AND is_active=1 ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_emp.setSortingEnabled(False)
            self.tbl_emp.setRowCount(len(emps))
            for idx, e in enumerate(emps):
                done = self.db.conn.execute("SELECT COUNT(*) FROM repairs WHERE store_id=? AND technician_name=? AND status IN ('Ready for Delivery','Delivered')", (sid, e["name"])).fetchone()[0]
                act = self.db.conn.execute("SELECT COUNT(*) FROM repairs WHERE store_id=? AND technician_name=? AND status NOT IN ('Ready for Delivery','Delivered','Cancelled')", (sid, e["name"])).fetchone()[0]
                vals = [e["emp_code"], e["name"], e["mobile"], e["designation"], e["role_permission"], fmt_inr(e["monthly_salary"]), str(done), str(act)]
                for c, v in enumerate(vals):
                    self.tbl_emp.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl_emp, idx, e["id"])
            self.tbl_emp.setSortingEnabled(True)

            atts = self.db.conn.execute("SELECT * FROM employee_attendance WHERE store_id=? ORDER BY id DESC LIMIT 100", (sid,)).fetchall()
            self.tbl_att.setSortingEnabled(False)
            self.tbl_att.setRowCount(len(atts))
            for idx, a in enumerate(atts):
                vals = [a["att_date"], a["employee_name"], a["status"], fmt_inr(a["salary_paid"]), a["notes"]]
                for c, v in enumerate(vals):
                    self.tbl_att.setItem(idx, c, QTableWidgetItem(v))
            self.tbl_att.setSortingEnabled(True)

        def _add_emp(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Add Employee / Technician")
            dlg.setMinimumWidth(400)
            f = QFormLayout(dlg)
            t_name, t_mob, t_desig = QLineEdit(), QLineEdit(), QLineEdit("Technician")
            cmb_role = QComboBox()
            cmb_role.addItems(["Admin", "Manager", "Technician", "Billing", "Staff"])
            s_sal = QDoubleSpinBox()
            s_sal.setRange(0, 500000)
            s_sal.setValue(15000)
            f.addRow("Full Name *:", t_name)
            f.addRow("Mobile:", t_mob)
            f.addRow("Designation:", t_desig)
            f.addRow("Access Permission:", cmb_role)
            f.addRow("Monthly Salary (₹):", s_sal)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_name.text().strip():
                cnt = self.db.conn.execute("SELECT COUNT(*) FROM employees WHERE store_id=?", (self.main_win.store_id,)).fetchone()[0]
                code = f"EMP-{cnt + 1:02d}"
                self.db.conn.execute(
                    "INSERT INTO employees (store_id, emp_code, name, mobile, designation, role_permission, monthly_salary, joining_date, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (self.main_win.store_id, code, t_name.text().strip(), t_mob.text().strip(), t_desig.text().strip(), cmb_role.currentText(), s_sal.value(), today_str(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Added employee {code}.")

        def _mark_attendance(self) -> None:
            eid = get_selected_row_id(self.tbl_emp)
            if not eid:
                return
            e = self.db.conn.execute("SELECT name FROM employees WHERE id=?", (eid,)).fetchone()
            st, ok = QInputDialog.getItem(self, "Attendance", f"Status for {e['name']} ({today_str()}):", ["Present", "Half-Day", "Absent", "Leave"], 0, False)
            if ok:
                self.db.conn.execute(
                    "INSERT INTO employee_attendance (store_id, employee_id, employee_name, att_date, status, notes) VALUES (?, ?, ?, ?, ?, 'Daily attendance')",
                    (self.main_win.store_id, eid, e["name"], today_str(), st),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Marked {e['name']} as {st}.")

        def _pay_salary(self) -> None:
            eid = get_selected_row_id(self.tbl_emp)
            if not eid:
                return
            e = self.db.conn.execute("SELECT name, monthly_salary FROM employees WHERE id=?", (eid,)).fetchone()
            amt, ok = QInputDialog.getDouble(self, "Pay Salary", f"Salary amount to pay {e['name']} (₹):", float(e["monthly_salary"]), 0, 500000, 2)
            if ok and amt > 0:
                self.db.conn.execute(
                    "INSERT INTO employee_attendance (store_id, employee_id, employee_name, att_date, status, salary_paid, notes) VALUES (?, ?, ?, ?, 'Salary Paid', ?, 'Monthly payroll')",
                    (self.main_win.store_id, eid, e["name"], today_str(), amt),
                )
                self.db.conn.execute(
                    "INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, 'Expense', 'Employee Salaries', ?, ?, 'Bank Transfer', ?, ?)",
                    (self.main_win.store_id, f"Salary paid to {e['name']}", amt, today_str(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Recorded salary payment ({fmt_inr(amt)}) for {e['name']}.")

    # -----------------------------------------------------------------------
    # MODULE M: APPOINTMENT & SERVICE BOOKING
    # -----------------------------------------------------------------------
    class AppointmentsPage(QWidget):
        """Module M: Customer Repair, Printer Servicing & Installation Appointment Scheduler."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Appointment & Service Booking Calendar")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            box = QGroupBox("Book Customer Appointment")
            g = QGridLayout(box)
            self.txt_acust = QLineEdit()
            self.txt_acust.setPlaceholderText("Customer Name *")
            self.txt_amob = QLineEdit()
            self.txt_amob.setPlaceholderText("Mobile Number")
            self.cmb_asvc = QComboBox()
            self.cmb_asvc.addItems(["Computer Repair Appointment", "Printer Servicing Appointment", "Printer / PC Installation", "Custom PC Consultation", "Online Service Slot"])
            self.dt_date = QDateEdit(QDate.currentDate())
            self.dt_date.setCalendarPopup(True)
            self.tm_time = QTimeEdit(QTime(11, 0))
            self.txt_atech = QLineEdit("Souvik Das")
            self.txt_anote = QLineEdit()
            self.txt_anote.setPlaceholderText("Notes / device details")
            btn_book = QPushButton("+ Book Appointment")
            btn_book.setObjectName("PrimaryBtn")
            btn_book.clicked.connect(self._book)

            g.addWidget(QLabel("Customer:"), 0, 0)
            g.addWidget(self.txt_acust, 0, 1)
            g.addWidget(QLabel("Mobile:"), 0, 2)
            g.addWidget(self.txt_amob, 0, 3)
            g.addWidget(QLabel("Service:"), 1, 0)
            g.addWidget(self.cmb_asvc, 1, 1)
            g.addWidget(QLabel("Date:"), 1, 2)
            g.addWidget(self.dt_date, 1, 3)
            g.addWidget(QLabel("Time:"), 2, 0)
            g.addWidget(self.tm_time, 2, 1)
            g.addWidget(QLabel("Technician:"), 2, 2)
            g.addWidget(self.txt_atech, 2, 3)
            g.addWidget(QLabel("Notes:"), 3, 0)
            g.addWidget(self.txt_anote, 3, 1, 1, 2)
            g.addWidget(btn_book, 3, 3)
            lay.addWidget(box)

            abar = QHBoxLayout()
            for label, st in [("Confirm", "Confirmed"), ("Complete", "Completed"), ("Reschedule", "Rescheduled"), ("Cancel", "Cancelled")]:
                b = QPushButton(label)
                b.clicked.connect(lambda _c=False, s=st: self._set_status(s))
                abar.addWidget(b)
            abar.addStretch()
            lay.addLayout(abar)

            self.tbl = QTableWidget()
            style_table(self.tbl, ["Date", "Time", "Customer", "Mobile", "Service Type", "Technician", "Notes", "Status"], stretch_col=4)
            lay.addWidget(self.tbl)

        def _book(self) -> None:
            if not self.txt_acust.text().strip():
                QMessageBox.warning(self, "Required", "Enter customer name.")
                return
            self.db.conn.execute(
                "INSERT INTO appointments (store_id, customer_name, customer_mobile, service_type, appt_date, appt_time, technician, status, notes, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, 'Scheduled', ?, ?)",
                (self.main_win.store_id, self.txt_acust.text().strip(), self.txt_amob.text().strip(), self.cmb_asvc.currentText(), self.dt_date.date().toString("yyyy-MM-dd"), self.tm_time.time().toString("HH:mm"), self.txt_atech.text().strip(), self.txt_anote.text().strip(), now_str()),
            )
            self.db.conn.commit()
            self.txt_acust.clear()
            self.txt_amob.clear()
            self.txt_anote.clear()
            self.refresh_data()
            self.main_win.toast("Appointment booked.")

        def _set_status(self, st: str) -> None:
            aid = get_selected_row_id(self.tbl)
            if not aid:
                return
            self.db.conn.execute("UPDATE appointments SET status=? WHERE id=? AND store_id=?", (st, aid, self.main_win.store_id))
            self.db.conn.commit()
            self.refresh_data()
            self.main_win.toast(f"Appointment marked {st}.")

        def refresh_data(self) -> None:
            rows = self.db.conn.execute("SELECT * FROM appointments WHERE store_id=? ORDER BY appt_date DESC, appt_time DESC", (self.main_win.store_id,)).fetchall()
            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(rows))
            for idx, r in enumerate(rows):
                for c, v in enumerate([r["appt_date"], r["appt_time"], r["customer_name"], r["customer_mobile"], r["service_type"], r["technician"], r["notes"]]):
                    self.tbl.setItem(idx, c, QTableWidgetItem(str(v)))
                set_row_id(self.tbl, idx, r["id"])
                self.tbl.setCellWidget(idx, 7, make_status_badge(r["status"]))
            self.tbl.setSortingEnabled(True)

    # -----------------------------------------------------------------------
    # MODULE N: OFFERS, COUPONS, AMC & WARRANTY MANAGER
    # -----------------------------------------------------------------------
    class OffersAMCPage(QWidget):
        """Module N + Premium AMC & Warranty Manager."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Offers, Coupons, Loyalty, AMC & Warranty Manager")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()

            # Tab 1: Offers & Coupons
            t1 = QWidget()
            l1 = QVBoxLayout(t1)
            b1 = QHBoxLayout()
            btn_add_off = QPushButton("+ Create Offer / Coupon Code")
            btn_add_off.setObjectName("PrimaryBtn")
            btn_add_off.clicked.connect(self._add_offer)
            b1.addWidget(btn_add_off)
            b1.addStretch()
            l1.addLayout(b1)
            self.tbl_off = QTableWidget()
            style_table(self.tbl_off, ["Offer Title", "Type", "Coupon Code", "Discount %", "Min Bill ₹", "Valid Until", "Status"], stretch_col=0)
            l1.addWidget(self.tbl_off)
            tabs.addTab(t1, "Festival Offers & Coupons")

            # Tab 2: AMC Contracts
            t2 = QWidget()
            l2 = QVBoxLayout(t2)
            b2 = QHBoxLayout()
            btn_add_amc = QPushButton("+ New AMC Contract")
            btn_add_amc.setObjectName("PrimaryBtn")
            btn_add_amc.clicked.connect(self._add_amc)
            b2.addWidget(btn_add_amc)
            b2.addStretch()
            l2.addLayout(b2)
            self.tbl_amc = QTableWidget()
            style_table(self.tbl_amc, ["Contract No", "Customer", "Mobile", "Plan Name", "Devices Covered", "Amount", "Start", "End", "Status"], stretch_col=3)
            l2.addWidget(self.tbl_amc)
            tabs.addTab(t2, "Annual Maintenance Contracts (AMC)")

            # Tab 3: Warranty Tracker (Products & Repairs)
            t3 = QWidget()
            l3 = QVBoxLayout(t3)
            self.tbl_war = QTableWidget()
            style_table(self.tbl_war, ["Source", "Reference / Serial", "Item / Device", "Customer / Brand", "Warranty (Months)", "Start Date"], stretch_col=2)
            l3.addWidget(self.tbl_war)
            tabs.addTab(t3, "Product & Repair Warranty Manager")

            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            offs = self.db.conn.execute("SELECT * FROM offers_coupons WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_off.setSortingEnabled(False)
            self.tbl_off.setRowCount(len(offs))
            for idx, r in enumerate(offs):
                for c, v in enumerate([r["title"], r["offer_type"], r["code"], f"{r['discount_pct']:g}%", fmt_inr(r["min_amount"]), r["valid_until"]]):
                    self.tbl_off.setItem(idx, c, QTableWidgetItem(str(v)))
                self.tbl_off.setCellWidget(idx, 6, make_status_badge("Active" if r["is_active"] else "Expired"))
            self.tbl_off.setSortingEnabled(True)

            amcs = self.db.conn.execute("SELECT * FROM amc_contracts WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_amc.setSortingEnabled(False)
            self.tbl_amc.setRowCount(len(amcs))
            for idx, r in enumerate(amcs):
                for c, v in enumerate([r["contract_no"], r["customer_name"], r["customer_mobile"], r["plan_name"], r["devices_covered"], fmt_inr(r["amount"]), r["start_date"], r["end_date"]]):
                    self.tbl_amc.setItem(idx, c, QTableWidgetItem(str(v)))
                self.tbl_amc.setCellWidget(idx, 8, make_status_badge(r["status"]))
            self.tbl_amc.setSortingEnabled(True)

            # Warranty combined list
            w_rows: List[Tuple[str, str, str, str, str, str]] = []
            for p in self.db.conn.execute("SELECT product_code, serial_number, name, brand, warranty_months, created_at FROM products WHERE store_id=? AND warranty_months > 0", (sid,)).fetchall():
                w_rows.append(("Product", p["serial_number"] or p["product_code"], p["name"], p["brand"], f"{p['warranty_months']}m", p["created_at"][:10]))
            for rep in self.db.conn.execute("SELECT job_id, brand_model, customer_name, warranty_months, updated_at FROM repairs WHERE store_id=? AND warranty_months > 0", (sid,)).fetchall():
                w_rows.append(("Repair", rep["job_id"], rep["brand_model"], rep["customer_name"], f"{rep['warranty_months']}m", rep["updated_at"][:10]))
            self.tbl_war.setSortingEnabled(False)
            self.tbl_war.setRowCount(len(w_rows))
            for idx, tup in enumerate(w_rows):
                for c, v in enumerate(tup):
                    self.tbl_war.setItem(idx, c, QTableWidgetItem(v))
            self.tbl_war.setSortingEnabled(True)

        def _add_offer(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Create Offer / Coupon")
            dlg.setMinimumWidth(420)
            f = QFormLayout(dlg)
            t_title = QLineEdit()
            cmb_t = QComboBox()
            cmb_t.addItems(["Festival Discount", "Seasonal Offer", "Bulk Purchase Discount", "Service Package", "Membership Plan", "Coupon Code"])
            t_code = QLineEdit(f"KS{random.randint(10,99)}")
            s_pct = QDoubleSpinBox()
            s_pct.setRange(1, 80)
            s_pct.setValue(10)
            s_min = QDoubleSpinBox()
            s_min.setRange(0, 500000)
            s_min.setValue(500)
            t_val = QLineEdit((datetime.date.today() + datetime.timedelta(days=60)).isoformat())
            f.addRow("Title *:", t_title)
            f.addRow("Offer Type:", cmb_t)
            f.addRow("Coupon Code:", t_code)
            f.addRow("Discount %:", s_pct)
            f.addRow("Min Bill (₹):", s_min)
            f.addRow("Valid Until:", t_val)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_title.text().strip():
                self.db.conn.execute(
                    "INSERT INTO offers_coupons (store_id, title, offer_type, code, discount_pct, min_amount, valid_until, is_active, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?)",
                    (self.main_win.store_id, t_title.text().strip(), cmb_t.currentText(), t_code.text().strip().upper(), s_pct.value(), s_min.value(), t_val.text().strip(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Offer / Coupon created.")

        def _add_amc(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Create Annual Maintenance Contract (AMC)")
            dlg.setMinimumWidth(440)
            f = QFormLayout(dlg)
            t_cust, t_mob, t_plan, t_dev = QLineEdit(), QLineEdit(), QLineEdit("Annual Office IT AMC"), QLineEdit()
            s_amt = QDoubleSpinBox()
            s_amt.setRange(0, 1000000)
            s_amt.setValue(10000)
            t_st = QLineEdit(today_str())
            t_en = QLineEdit((datetime.date.today() + datetime.timedelta(days=365)).isoformat())
            f.addRow("Customer Name *:", t_cust)
            f.addRow("Mobile:", t_mob)
            f.addRow("Plan Name *:", t_plan)
            f.addRow("Devices Covered:", t_dev)
            f.addRow("Contract Amount (₹):", s_amt)
            f.addRow("Start Date:", t_st)
            f.addRow("End Date:", t_en)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_cust.text().strip():
                cnt = self.db.conn.execute("SELECT COUNT(*) FROM amc_contracts WHERE store_id=?", (self.main_win.store_id,)).fetchone()[0]
                cno = f"AMC-{datetime.date.today().year}-{cnt + 1:02d}"
                self.db.conn.execute(
                    "INSERT INTO amc_contracts (store_id, contract_no, customer_name, customer_mobile, plan_name, devices_covered, amount, start_date, end_date, status, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'Active', ?)",
                    (self.main_win.store_id, cno, t_cust.text().strip(), t_mob.text().strip(), t_plan.text().strip(), t_dev.text().strip(), s_amt.value(), t_st.text().strip(), t_en.text().strip(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"AMC Contract {cno} created.")


    # =======================================================================
    # PART 9: REPORTS, NOTIFICATIONS, PREMIUM TOOLS, SETTINGS & MAIN WINDOW
    # =======================================================================
    class ReportsPage(QWidget):
        """Module O: Comprehensive Business Analytics with PDF & Excel Export."""

        REPORT_TYPES = [
            "Sales Report (All Invoices)",
            "GST Tax Summary Report",
            "Profit & Loss Statement",
            "Inventory & Low-Stock Report",
            "Computer & Printer Repair Report",
            "Purchase & Supplier Report",
            "Customer Outstanding Dues",
            "Expense & Income Cashbook Report",
            "Best-Selling Products Report",
            "Employee & Technician Performance",
        ]

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._current_headers: List[str] = []
            self._current_rows: List[List[Any]] = []
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)

            lbl = QLabel("Reports & Business Analytics")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            bar = QHBoxLayout()
            self.cmb_rep = QComboBox()
            self.cmb_rep.addItems(self.REPORT_TYPES)
            self.cmb_rep.setMinimumHeight(38)
            self.cmb_rep.currentIndexChanged.connect(self.refresh_data)
            btn_pdf = QPushButton("Export PDF")
            btn_pdf.setObjectName("PrimaryBtn")
            btn_pdf.setMinimumHeight(38)
            btn_pdf.clicked.connect(self._export_pdf)
            btn_xl = QPushButton("Export Excel (.xlsx)")
            btn_xl.setObjectName("GoldBtn")
            btn_xl.setMinimumHeight(38)
            btn_xl.clicked.connect(self._export_excel)
            bar.addWidget(QLabel("Select Report:"))
            bar.addWidget(self.cmb_rep, 2)
            bar.addWidget(btn_pdf)
            bar.addWidget(btn_xl)
            lay.addLayout(bar)

            self.lbl_meta = QLabel("")
            self.lbl_meta.setStyleSheet("font-weight: 700; color: #16866E;")
            lay.addWidget(self.lbl_meta)

            self.tbl = QTableWidget()
            lay.addWidget(self.tbl, 1)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            rtype = self.cmb_rep.currentText()
            headers: List[str] = []
            rows: List[List[Any]] = []
            summary = ""

            if rtype == "Sales Report (All Invoices)":
                headers = ["Invoice No", "Date", "Customer", "Subtotal", "Discount", "GST", "Grand Total", "Paid", "Due", "Mode", "Status"]
                recs = self.db.conn.execute("SELECT * FROM invoices WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
                tot = sum(float(r["grand_total"]) for r in recs if r["status"] != "Cancelled")
                rows = [[r["invoice_no"], r["created_at"][:10], r["customer_name"], fmt_inr(r["subtotal"]), fmt_inr(r["discount_amount"]), fmt_inr(r["gst_amount"]), fmt_inr(r["grand_total"]), fmt_inr(r["paid_amount"]), fmt_inr(r["due_amount"]), r["payment_mode"], r["status"]] for r in recs]
                summary = f"Total Valid Sales: {fmt_inr(tot)} across {len(recs)} invoices"

            elif rtype == "GST Tax Summary Report":
                headers = ["Invoice No", "Date", "Customer", "Taxable Value", "CGST (50%)", "SGST (50%)", "Total GST", "Invoice Total"]
                recs = self.db.conn.execute("SELECT * FROM invoices WHERE store_id=? AND status!='Cancelled' ORDER BY id DESC", (sid,)).fetchall()
                tot_gst = sum(float(r["gst_amount"]) for r in recs)
                rows = [[r["invoice_no"], r["created_at"][:10], r["customer_name"], fmt_inr(r["subtotal"]), fmt_inr(float(r["gst_amount"]) / 2), fmt_inr(float(r["gst_amount"]) / 2), fmt_inr(r["gst_amount"]), fmt_inr(r["grand_total"])] for r in recs]
                summary = f"Total GST Collected: {fmt_inr(tot_gst)}"

            elif rtype == "Profit & Loss Statement":
                m = self.db.get_dashboard_metrics(sid)
                headers = ["Financial Metric", "Amount (₹)"]
                rows = [
                    ["Total Sales & Service Income Collected", fmt_inr(m["total_income"])],
                    ["Total Operating Expenses", fmt_inr(m["total_expenses"])],
                    ["Net Profit / (Loss)", fmt_inr(m["total_profit"])],
                    ["Pending Customer Receivables", fmt_inr(m["pending_payments"])],
                ]
                summary = f"Net Profit: {fmt_inr(m['total_profit'])}"

            elif rtype == "Inventory & Low-Stock Report":
                headers = ["Code", "Product Name", "Category", "Stock Qty", "Min Alert", "Buy Price", "Sell Price", "Stock Value"]
                recs = self.db.conn.execute("SELECT * FROM products WHERE store_id=? AND is_active=1 ORDER BY stock_qty ASC", (sid,)).fetchall()
                val = sum(int(r["stock_qty"]) * float(r["purchase_price"]) for r in recs)
                rows = [[r["product_code"], r["name"], r["category"], r["stock_qty"], r["min_stock"], fmt_inr(r["purchase_price"]), fmt_inr(r["selling_price"]), fmt_inr(int(r["stock_qty"]) * float(r["purchase_price"]))] for r in recs]
                summary = f"Total Inventory Valuation: {fmt_inr(val)} ({len(recs)} products)"

            elif rtype == "Computer & Printer Repair Report":
                headers = ["Job ID", "Category", "Customer", "Device / Model", "Technician", "Est. Cost", "Advance", "Due", "Status"]
                recs = self.db.conn.execute("SELECT * FROM repairs WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
                tot = sum(float(r["estimated_cost"]) for r in recs if r["status"] != "Cancelled")
                rows = [[r["job_id"], r["repair_category"], r["customer_name"], r["brand_model"], r["technician_name"], fmt_inr(r["estimated_cost"]), fmt_inr(r["advance_payment"]), fmt_inr(r["remaining_payment"]), r["status"]] for r in recs]
                summary = f"Total Repair Billing Potential: {fmt_inr(tot)} ({len(recs)} jobs)"

            elif rtype == "Purchase & Supplier Report":
                headers = ["Purchase No", "Date", "Supplier", "Product", "Qty", "Total Cost", "Paid", "Due", "Status"]
                recs = self.db.conn.execute("SELECT * FROM purchases WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
                rows = [[r["purchase_no"], r["created_at"][:10], r["supplier_name"], r["product_name"], r["quantity"], fmt_inr(r["total_cost"]), fmt_inr(r["paid_amount"]), fmt_inr(r["due_amount"]), r["status"]] for r in recs]
                summary = f"Total Purchase Records: {len(recs)}"

            elif rtype == "Customer Outstanding Dues":
                headers = ["Customer ID", "Name", "Mobile", "Address", "Loyalty Pts", "Pending Due"]
                recs = self.db.conn.execute("SELECT * FROM customers WHERE store_id=? AND due_balance > 0 ORDER BY due_balance DESC", (sid,)).fetchall()
                tot = sum(float(r["due_balance"]) for r in recs)
                rows = [[r["customer_code"], r["name"], r["mobile"], r["address"], r["loyalty_points"], fmt_inr(r["due_balance"])] for r in recs]
                summary = f"Total Customer Dues: {fmt_inr(tot)}"

            elif rtype == "Expense & Income Cashbook Report":
                headers = ["Date", "Type", "Category", "Description", "Mode", "Amount"]
                recs = self.db.conn.execute("SELECT * FROM cashbook WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
                rows = [[r["entry_date"], r["entry_type"], r["category"], r["description"], r["payment_mode"], fmt_inr(r["amount"])] for r in recs]
                summary = f"Total Cashbook Entries: {len(recs)}"

            elif rtype == "Best-Selling Products Report":
                headers = ["Item / Service Name", "Total Qty Sold", "Total Revenue"]
                recs = self.db.conn.execute("SELECT item_name, SUM(quantity) AS q, SUM(line_total) AS rev FROM invoice_items WHERE store_id=? GROUP BY item_name ORDER BY rev DESC", (sid,)).fetchall()
                rows = [[r["item_name"], f"{r['q']:g}", fmt_inr(r["rev"])] for r in recs]
                summary = f"Tracked {len(recs)} unique sold items"

            else:  # Employee Performance
                headers = ["Emp ID", "Name", "Designation", "Monthly Salary", "Completed Repairs", "Active Repairs"]
                emps = self.db.conn.execute("SELECT * FROM employees WHERE store_id=? AND is_active=1", (sid,)).fetchall()
                for e in emps:
                    done = self.db.conn.execute("SELECT COUNT(*) FROM repairs WHERE store_id=? AND technician_name=? AND status IN ('Ready for Delivery','Delivered')", (sid, e["name"])).fetchone()[0]
                    act = self.db.conn.execute("SELECT COUNT(*) FROM repairs WHERE store_id=? AND technician_name=? AND status NOT IN ('Ready for Delivery','Delivered','Cancelled')", (sid, e["name"])).fetchone()[0]
                    rows.append([e["emp_code"], e["name"], e["designation"], fmt_inr(e["monthly_salary"]), done, act])
                summary = f"Active Team Members: {len(emps)}"

            self._current_headers = headers
            self._current_rows = rows
            self.lbl_meta.setText(summary)
            style_table(self.tbl, headers, stretch_col=1 if len(headers) > 2 else 0)
            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(rows))
            for r_i, row in enumerate(rows):
                for c_i, val in enumerate(row):
                    self.tbl.setItem(r_i, c_i, QTableWidgetItem(str(val)))
            self.tbl.setSortingEnabled(True)

        def _export_pdf(self) -> None:
            title = self.cmb_rep.currentText()
            safe = re.sub(r"[^A-Za-z0-9]+", "_", title).strip("_")
            out = EXPORTS_DIR / f"{safe}_{today_str()}.pdf"
            ok, res = DocumentEngine.export_table_to_pdf(title, self._current_headers, self._current_rows, out)
            if ok:
                print_or_open_file(res)
                self.main_win.toast(f"PDF Report saved: {out.name}")
            else:
                QMessageBox.warning(self, "Export Failed", res)

        def _export_excel(self) -> None:
            title = self.cmb_rep.currentText()
            safe = re.sub(r"[^A-Za-z0-9]+", "_", title).strip("_")
            out = EXPORTS_DIR / f"{safe}_{today_str()}.xlsx"
            ok, res = DocumentEngine.export_table_to_excel(title, self._current_headers, self._current_rows, out)
            if ok:
                QMessageBox.information(self, "Excel Exported", f"Excel report saved successfully to:\n{res}")
                self.main_win.toast(f"Excel saved: {out.name}")
            else:
                QMessageBox.warning(self, "Export Failed", res)

    # -----------------------------------------------------------------------
    # MODULE P: NOTIFICATION CENTRE
    # -----------------------------------------------------------------------
    class NotificationsPage(QWidget):
        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            hdr = QHBoxLayout()
            t = QLabel("Notification Centre & Daily Business Alerts")
            t.setObjectName("SectionTitle")
            hdr.addWidget(t)
            hdr.addStretch()
            btn_ref = QPushButton("↻ Scan Alerts Now")
            btn_ref.setObjectName("PrimaryBtn")
            btn_ref.clicked.connect(self.refresh_data)
            hdr.addWidget(btn_ref)
            lay.addLayout(hdr)

            self.lbl_daily = QLabel("")
            self.lbl_daily.setObjectName("Card")
            self.lbl_daily.setStyleSheet("padding: 14px; font-weight: 600;")
            self.lbl_daily.setWordWrap(True)
            lay.addWidget(self.lbl_daily)

            self.tbl = QTableWidget()
            style_table(self.tbl, ["Category", "Alert Title", "Details"], stretch_col=2)
            lay.addWidget(self.tbl)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            m = self.db.get_dashboard_metrics(sid)
            self.lbl_daily.setText(
                f"Daily Business Summary ({today_str()}):   Sales Today: {fmt_inr(m['sales_today'])}   |   "
                f"Pending Repairs: {m['pending_repairs']}   |   Low-Stock Items: {m['low_stock']}   |   "
                f"Today's Appointments: {m['today_appts']}   |   Pending Dues: {fmt_inr(m['pending_payments'])}"
            )
            alerts = self.db.generate_live_alerts(sid)
            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(alerts))
            for idx, a in enumerate(alerts):
                self.tbl.setCellWidget(idx, 0, make_status_badge(a["category"]))
                self.tbl.setItem(idx, 1, QTableWidgetItem(a["title"]))
                self.tbl.setItem(idx, 2, QTableWidgetItem(a["message"]))
            self.tbl.setSortingEnabled(True)
            self.main_win.update_alert_badge(len(alerts))

    # -----------------------------------------------------------------------
    # PREMIUM UTILITY SUITE (PDF Tools, Image/Passport Studio, QR/Barcode, Docs, Audit, Portal)
    # -----------------------------------------------------------------------
    class PremiumToolsPage(QWidget):
        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Premium Digital Workshop Tools — PDF, Image, QR/Barcode, Docs & Audit")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()
            tabs.addTab(self._build_pdf_tab(), "PDF Tools")
            tabs.addTab(self._build_image_tab(), "Image & Passport Photo")
            tabs.addTab(self._build_qr_tab(), "QR & Barcode Studio")
            tabs.addTab(self._build_docs_tab(), "Document Manager")
            tabs.addTab(self._build_portal_tab(), "Customer Status Tracker")
            tabs.addTab(self._build_audit_tab(), "Audit Trail")
            lay.addWidget(tabs)

        def _build_pdf_tab(self) -> QWidget:
            w = QWidget()
            l = QVBoxLayout(w)
            l.setSpacing(12)
            g1 = QGroupBox("Merge Multiple PDFs / Convert Images to PDF")
            h1 = QHBoxLayout(g1)
            b_merge = QPushButton("Select PDFs & Merge →")
            b_merge.setObjectName("PrimaryBtn")
            b_merge.clicked.connect(self._merge_pdfs)
            b_img2pdf = QPushButton("Select Images → Single PDF")
            b_img2pdf.setObjectName("GoldBtn")
            b_img2pdf.clicked.connect(self._imgs_to_pdf)
            h1.addWidget(b_merge)
            h1.addWidget(b_img2pdf)
            h1.addStretch()
            l.addWidget(g1)

            g2 = QGroupBox("Split PDF Page Range")
            h2 = QHBoxLayout(g2)
            self.spn_pstart = QSpinBox()
            self.spn_pstart.setRange(1, 9999)
            self.spn_pstart.setValue(1)
            self.spn_pend = QSpinBox()
            self.spn_pend.setRange(1, 9999)
            self.spn_pend.setValue(1)
            b_split = QPushButton("Select PDF & Extract Pages")
            b_split.setObjectName("PrimaryBtn")
            b_split.clicked.connect(self._split_pdf)
            h2.addWidget(QLabel("From Page:"))
            h2.addWidget(self.spn_pstart)
            h2.addWidget(QLabel("To Page:"))
            h2.addWidget(self.spn_pend)
            h2.addWidget(b_split)
            h2.addStretch()
            l.addWidget(g2)
            l.addStretch()
            return w

        def _build_image_tab(self) -> QWidget:
            w = QWidget()
            l = QVBoxLayout(w)
            l.setSpacing(12)
            g1 = QGroupBox("Resize & Compress Image (Ideal for Online Exam / Govt Portals)")
            h1 = QHBoxLayout(g1)
            self.spn_iw = QSpinBox()
            self.spn_iw.setRange(50, 8000)
            self.spn_iw.setValue(400)
            self.spn_ih = QSpinBox()
            self.spn_ih.setRange(50, 8000)
            self.spn_ih.setValue(500)
            self.spn_iq = QSpinBox()
            self.spn_iq.setRange(10, 100)
            self.spn_iq.setValue(80)
            b_res = QPushButton("Select Image & Save Resized")
            b_res.setObjectName("PrimaryBtn")
            b_res.clicked.connect(self._resize_img)
            h1.addWidget(QLabel("Width:"))
            h1.addWidget(self.spn_iw)
            h1.addWidget(QLabel("Height:"))
            h1.addWidget(self.spn_ih)
            h1.addWidget(QLabel("Quality %:"))
            h1.addWidget(self.spn_iq)
            h1.addWidget(b_res)
            l.addWidget(g1)

            g2 = QGroupBox("Instant Passport-Size Photo Sheet Maker (4×6 Inch, 300 DPI)")
            h2 = QHBoxLayout(g2)
            self.spn_pp_copies = QSpinBox()
            self.spn_pp_copies.setRange(1, 8)
            self.spn_pp_copies.setValue(8)
            b_pp = QPushButton("Select Portrait Photo → Generate 4×6 Passport Sheet")
            b_pp.setObjectName("GoldBtn")
            b_pp.clicked.connect(self._make_passport)
            h2.addWidget(QLabel("Copies (1–8):"))
            h2.addWidget(self.spn_pp_copies)
            h2.addWidget(b_pp)
            h2.addStretch()
            l.addWidget(g2)
            l.addStretch()
            return w

        def _build_qr_tab(self) -> QWidget:
            w = QWidget()
            l = QVBoxLayout(w)
            row = QHBoxLayout()
            self.txt_qr_in = QLineEdit()
            self.txt_qr_in.setPlaceholderText("Enter UPI link, Invoice No, Job ID, or Product Code...")
            b_qr = QPushButton("Generate QR Code")
            b_qr.setObjectName("PrimaryBtn")
            b_qr.clicked.connect(self._gen_qr)
            b_bc = QPushButton("Generate Barcode")
            b_bc.setObjectName("GoldBtn")
            b_bc.clicked.connect(self._gen_bc)
            row.addWidget(self.txt_qr_in, 2)
            row.addWidget(b_qr)
            row.addWidget(b_bc)
            l.addLayout(row)

            self.lbl_code_preview = QLabel("Generated QR / Barcode preview will appear here.")
            self.lbl_code_preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.lbl_code_preview.setMinimumHeight(260)
            self.lbl_code_preview.setObjectName("Card")
            l.addWidget(self.lbl_code_preview)
            return w

        def _build_docs_tab(self) -> QWidget:
            w = QWidget()
            l = QVBoxLayout(w)
            bar = QHBoxLayout()
            self.txt_doc_cust = QLineEdit()
            self.txt_doc_cust.setPlaceholderText("Customer Name")
            self.txt_doc_title = QLineEdit()
            self.txt_doc_title.setPlaceholderText("Document Title (e.g. Resume, Aadhaar Copy, Admit Card)")
            b_up = QPushButton("+ Upload Customer Document")
            b_up.setObjectName("PrimaryBtn")
            b_up.clicked.connect(self._upload_doc)
            b_open = QPushButton("Open Selected File")
            b_open.clicked.connect(self._open_doc)
            for x in (self.txt_doc_cust, self.txt_doc_title, b_up, b_open):
                bar.addWidget(x)
            l.addLayout(bar)
            self.tbl_docs = QTableWidget()
            style_table(self.tbl_docs, ["Date", "Customer", "Document Title", "Stored File"], stretch_col=2)
            l.addWidget(self.tbl_docs)
            return w

        def _build_portal_tab(self) -> QWidget:
            w = QWidget()
            l = QVBoxLayout(w)
            row = QHBoxLayout()
            self.txt_track = QLineEdit()
            self.txt_track.setPlaceholderText("Enter Repair Job ID (e.g. REP-...) or Invoice No (e.g. KS-1001) or Mobile...")
            b_trk = QPushButton("Track Status")
            b_trk.setObjectName("PrimaryBtn")
            b_trk.clicked.connect(self._track_status)
            row.addWidget(self.txt_track, 2)
            row.addWidget(b_trk)
            l.addLayout(row)
            self.txt_track_out = QPlainTextEdit()
            self.txt_track_out.setReadOnly(True)
            l.addWidget(self.txt_track_out)
            return w

        def _build_audit_tab(self) -> QWidget:
            w = QWidget()
            l = QVBoxLayout(w)
            self.tbl_audit = QTableWidget()
            style_table(self.tbl_audit, ["Timestamp", "User", "Action", "Details"], stretch_col=3)
            l.addWidget(self.tbl_audit)
            return w

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            docs = self.db.conn.execute("SELECT * FROM documents WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_docs.setSortingEnabled(False)
            self.tbl_docs.setRowCount(len(docs))
            for idx, d in enumerate(docs):
                for c, v in enumerate([d["created_at"][:16], d["customer_name"], d["doc_title"], Path(d["file_path"]).name]):
                    self.tbl_docs.setItem(idx, c, QTableWidgetItem(v))
                set_row_id(self.tbl_docs, idx, d["file_path"])
            self.tbl_docs.setSortingEnabled(True)

            logs = self.db.conn.execute("SELECT * FROM audit_logs WHERE store_id=? ORDER BY id DESC LIMIT 150", (sid,)).fetchall()
            self.tbl_audit.setSortingEnabled(False)
            self.tbl_audit.setRowCount(len(logs))
            for idx, r in enumerate(logs):
                for c, v in enumerate([r["created_at"], r["actor"], r["action"], r["details"]]):
                    self.tbl_audit.setItem(idx, c, QTableWidgetItem(v))
            self.tbl_audit.setSortingEnabled(True)

        def _merge_pdfs(self) -> None:
            files, _ = QFileDialog.getOpenFileNames(self, "Select PDF Files to Merge", "", "PDF Files (*.pdf)")
            if len(files) < 2:
                return
            out = EXPORTS_DIR / f"Merged_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            ok, msg = DocumentEngine.merge_pdfs(files, out)
            QMessageBox.information(self, "PDF Merge", f"Saved to:\n{msg}" if ok else msg)

        def _imgs_to_pdf(self) -> None:
            files, _ = QFileDialog.getOpenFileNames(self, "Select Images", "", "Images (*.png *.jpg *.jpeg *.bmp)")
            if not files:
                return
            out = EXPORTS_DIR / f"ImagesToPDF_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            ok, msg = DocumentEngine.images_to_pdf(files, out)
            QMessageBox.information(self, "Images to PDF", f"Saved to:\n{msg}" if ok else msg)

        def _split_pdf(self) -> None:
            path, _ = QFileDialog.getOpenFileName(self, "Select PDF to Split", "", "PDF Files (*.pdf)")
            if not path:
                return
            out = EXPORTS_DIR / f"Split_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            ok, msg = DocumentEngine.split_pdf(path, self.spn_pstart.value(), self.spn_pend.value(), out)
            QMessageBox.information(self, "PDF Split", msg)

        def _resize_img(self) -> None:
            path, _ = QFileDialog.getOpenFileName(self, "Select Image", "", "Images (*.png *.jpg *.jpeg *.webp)")
            if not path:
                return
            out = EXPORTS_DIR / f"Resized_{Path(path).stem}.jpg"
            ok, msg = DocumentEngine.resize_compress_image(path, out, self.spn_iw.value(), self.spn_ih.value(), self.spn_iq.value())
            QMessageBox.information(self, "Image Resized", f"Saved to:\n{msg}" if ok else msg)

        def _make_passport(self) -> None:
            path, _ = QFileDialog.getOpenFileName(self, "Select Portrait Photo", "", "Images (*.png *.jpg *.jpeg)")
            if not path:
                return
            out = EXPORTS_DIR / f"PassportSheet_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg"
            ok, msg = DocumentEngine.make_passport_sheet(path, out, self.spn_pp_copies.value())
            if ok:
                print_or_open_file(msg)
                self.main_win.toast("Passport photo sheet generated!")
            else:
                QMessageBox.warning(self, "Error", msg)

        def _gen_qr(self) -> None:
            txt = self.txt_qr_in.text().strip() or APP_NAME
            out = EXPORTS_DIR / f"QR_{datetime.datetime.now().strftime('%H%M%S')}.png"
            p = generate_qr_image(txt, out)
            if p:
                self.lbl_code_preview.setPixmap(QPixmap(str(p)).scaled(230, 230, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
                self.main_win.toast(f"QR saved: {out.name}")

        def _gen_bc(self) -> None:
            txt = self.txt_qr_in.text().strip() or "KS2026001"
            out = EXPORTS_DIR / f"Barcode_{datetime.datetime.now().strftime('%H%M%S')}.png"
            p = generate_barcode_image(txt, out)
            if p:
                self.lbl_code_preview.setPixmap(QPixmap(str(p)).scaled(360, 120, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
                self.main_win.toast(f"Barcode saved: {out.name}")

        def _upload_doc(self) -> None:
            path, _ = QFileDialog.getOpenFileName(self, "Select Customer Document", "", "All Files (*.*)")
            if not path:
                return
            store_doc_dir = DOCS_DIR / f"store_{self.main_win.store_id}"
            store_doc_dir.mkdir(parents=True, exist_ok=True)
            dest = store_doc_dir / f"{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}_{Path(path).name}"
            shutil.copy2(path, dest)
            self.db.conn.execute(
                "INSERT INTO documents (store_id, customer_name, doc_title, file_path, created_at) VALUES (?, ?, ?, ?, ?)",
                (self.main_win.store_id, self.txt_doc_cust.text().strip() or "General", self.txt_doc_title.text().strip() or Path(path).name, str(dest), now_str()),
            )
            self.db.conn.commit()
            self.txt_doc_title.clear()
            self.refresh_data()
            self.main_win.toast("Document stored securely.")

        def _open_doc(self) -> None:
            fpath = get_selected_row_id(self.tbl_docs)
            if fpath:
                print_or_open_file(str(fpath))

        def _track_status(self) -> None:
            q = self.txt_track.text().strip()
            if not q:
                return
            sid = self.main_win.store_id
            lines = [f"=== Customer Service Status Lookup: '{q}' ===\n"]
            reps = self.db.conn.execute(
                "SELECT * FROM repairs WHERE store_id=? AND (job_id LIKE ? OR customer_mobile LIKE ? OR customer_name LIKE ?)",
                (sid, f"%{q}%", f"%{q}%", f"%{q}%"),
            ).fetchall()
            for r in reps:
                lines.append(
                    f"[REPAIR] {r['job_id']} | {r['brand_model']}\n"
                    f"  Customer: {r['customer_name']} ({r['customer_mobile']})\n"
                    f"  Status: {r['status']} | Expected Delivery: {r['expected_delivery']}\n"
                    f"  Estimated: {fmt_inr(r['estimated_cost'])} | Advance: {fmt_inr(r['advance_payment'])} | Due: {fmt_inr(r['remaining_payment'])}\n"
                )
            invs = self.db.conn.execute(
                "SELECT * FROM invoices WHERE store_id=? AND (invoice_no LIKE ? OR customer_mobile LIKE ? OR customer_name LIKE ?)",
                (sid, f"%{q}%", f"%{q}%", f"%{q}%"),
            ).fetchall()
            for inv in invs:
                lines.append(
                    f"[INVOICE] {inv['invoice_no']} | Date: {inv['created_at'][:10]}\n"
                    f"  Customer: {inv['customer_name']} | Grand Total: {fmt_inr(inv['grand_total'])} | Status: {inv['status']} | Due: {fmt_inr(inv['due_amount'])}\n"
                )
            if len(lines) == 1:
                lines.append("No matching repair jobs or invoices found.")
            self.txt_track_out.setPlainText("\n".join(lines))

    # -----------------------------------------------------------------------
    # SECTION 7: SETTINGS & SOFTWARE CUSTOMISATION
    # -----------------------------------------------------------------------
    class SettingsPage(QWidget):
        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            outer = QVBoxLayout(self)
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            w = QWidget()
            lay = QVBoxLayout(w)
            lay.setContentsMargins(20, 16, 20, 24)
            lay.setSpacing(14)

            lbl = QLabel("Settings, Store Profile, Security & Backup")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            # Store Profile Group
            g1 = QGroupBox("Store Profile, Tax & Invoice Configuration")
            f1 = QFormLayout(g1)
            self.txt_sname = QLineEdit()
            self.txt_owner = QLineEdit()
            self.txt_mob = QLineEdit()
            self.txt_email = QLineEdit()
            self.txt_addr = QLineEdit()
            self.txt_gstin = QLineEdit()
            self.txt_prefix = QLineEdit()
            self.spn_counter = QSpinBox()
            self.spn_counter.setRange(1, 9999999)
            self.spn_gst = QDoubleSpinBox()
            self.spn_gst.setRange(0, 28)
            self.cmb_paper = QComboBox()
            self.cmb_paper.addItems(["A4", "80mm Thermal", "58mm Thermal"])
            self.txt_pin = QLineEdit()
            self.txt_logo = QLineEdit()
            btn_logo = QPushButton("Upload Logo")
            btn_logo.clicked.connect(self._pick_logo)
            lrow = QHBoxLayout()
            lrow.addWidget(self.txt_logo)
            lrow.addWidget(btn_logo)

            f1.addRow("Store Name:", self.txt_sname)
            f1.addRow("CEO / Owner Name:", self.txt_owner)
            f1.addRow("Mobile Number:", self.txt_mob)
            f1.addRow("Email Address:", self.txt_email)
            f1.addRow("Store Address:", self.txt_addr)
            f1.addRow("GSTIN:", self.txt_gstin)
            f1.addRow("Invoice Prefix:", self.txt_prefix)
            f1.addRow("Next Invoice Number:", self.spn_counter)
            f1.addRow("Default GST (%):", self.spn_gst)
            f1.addRow("Default Paper Size:", self.cmb_paper)
            f1.addRow("Password Recovery PIN:", self.txt_pin)
            f1.addRow("Store Logo:", lrow)

            btn_save_prof = QPushButton("Save Store Settings")
            btn_save_prof.setObjectName("PrimaryBtn")
            btn_save_prof.clicked.connect(self._save_profile)
            f1.addRow("", btn_save_prof)
            lay.addWidget(g1)

            # Security Group (Change Username & Change Password)
            g2 = QGroupBox("Account Security — Change Username or Password")
            h2 = QHBoxLayout(g2)
            btn_chg_user = QPushButton("Change Login Username")
            btn_chg_user.clicked.connect(self._change_username)
            btn_chg_pw = QPushButton("Change Login Password")
            btn_chg_pw.setObjectName("GoldBtn")
            btn_chg_pw.clicked.connect(self._change_password)
            h2.addWidget(btn_chg_user)
            h2.addWidget(btn_chg_pw)
            h2.addStretch()
            lay.addWidget(g2)

            # Backup & Restore Group
            g3 = QGroupBox("Database Backup, Restore & Theme")
            h3 = QHBoxLayout(g3)
            btn_bk = QPushButton("Create SQLite Backup Now")
            btn_bk.setObjectName("PrimaryBtn")
            btn_bk.clicked.connect(self._backup_now)
            btn_rst = QPushButton("Restore From Backup...")
            btn_rst.setObjectName("DangerBtn")
            btn_rst.clicked.connect(self._restore_backup)
            btn_theme = QPushButton("Toggle Light / Dark Mode")
            btn_theme.clicked.connect(self.main_win.toggle_theme)
            h3.addWidget(btn_bk)
            h3.addWidget(btn_rst)
            h3.addWidget(btn_theme)
            h3.addStretch()
            lay.addWidget(g3)

            # Software Info
            info_lbl = QLabel(
                f"<b>{APP_NAME}</b> — {APP_TAGLINE}<br/>"
                f"Version: {APP_VERSION} | Database: {DB_PATH}<br/>"
                f"Shortcuts: <b>Ctrl+K</b> Global Command Centre | <b>F11</b> Full-Screen | <b>F5</b> Refresh<br/>"
                f"{APP_COPYRIGHT}"
            )
            info_lbl.setObjectName("Muted")
            lay.addWidget(info_lbl)
            lay.addStretch()

            scroll.setWidget(w)
            outer.addWidget(scroll)

        def refresh_data(self) -> None:
            s = self.db.get_store(self.main_win.store_id)
            self.txt_sname.setText(s.get("store_name", ""))
            self.txt_owner.setText(s.get("owner_name", ""))
            self.txt_mob.setText(s.get("mobile", ""))
            self.txt_email.setText(s.get("email", ""))
            self.txt_addr.setText(s.get("address", ""))
            self.txt_gstin.setText(s.get("gstin", ""))
            self.txt_prefix.setText(s.get("invoice_prefix", "KS"))
            self.spn_counter.setValue(int(s.get("invoice_counter", 1001)))
            self.spn_gst.setValue(float(s.get("default_gst", 18.0)))
            self.cmb_paper.setCurrentText(s.get("paper_size", "A4"))
            self.txt_pin.setText(s.get("recovery_pin", "1234"))
            self.txt_logo.setText(s.get("logo_path", ""))

        def _pick_logo(self) -> None:
            p, _ = QFileDialog.getOpenFileName(self, "Select Store Logo", "", "Images (*.png *.jpg *.jpeg)")
            if p:
                self.txt_logo.setText(p)

        def _save_profile(self) -> None:
            self.db.update_store_profile(
                self.main_win.store_id,
                {
                    "store_name": self.txt_sname.text().strip(),
                    "owner_name": self.txt_owner.text().strip(),
                    "mobile": self.txt_mob.text().strip(),
                    "email": self.txt_email.text().strip(),
                    "address": self.txt_addr.text().strip(),
                    "gstin": self.txt_gstin.text().strip(),
                    "invoice_prefix": self.txt_prefix.text().strip() or "KS",
                    "invoice_counter": self.spn_counter.value(),
                    "default_gst": self.spn_gst.value(),
                    "paper_size": self.cmb_paper.currentText(),
                    "recovery_pin": self.txt_pin.text().strip() or "1234",
                    "logo_path": self.txt_logo.text().strip(),
                },
            )
            self.main_win.store = self.db.get_store(self.main_win.store_id)
            self.main_win.update_store_header()
            self.main_win.toast("Store settings saved successfully!")

        def _change_username(self) -> None:
            new_u, ok1 = QInputDialog.getText(self, "Change Username", "Enter new username:")
            if not ok1 or not new_u.strip():
                return
            pw, ok2 = QInputDialog.getText(self, "Verify Password", "Enter current password:", QLineEdit.EchoMode.Password)
            if not ok2:
                return
            ok, msg = self.db.change_username(self.main_win.store_id, new_u, pw)
            if ok:
                self.main_win.store = self.db.get_store(self.main_win.store_id)
                QMessageBox.information(self, "Success", msg)
            else:
                QMessageBox.warning(self, "Error", msg)

        def _change_password(self) -> None:
            cur_pw, ok1 = QInputDialog.getText(self, "Change Password", "Enter current password:", QLineEdit.EchoMode.Password)
            if not ok1:
                return
            new_pw, ok2 = QInputDialog.getText(self, "New Password", "Enter new password (min 6 chars):", QLineEdit.EchoMode.Password)
            if not ok2:
                return
            ok, msg = self.db.change_password(self.main_win.store_id, cur_pw, new_pw)
            if ok:
                QMessageBox.information(self, "Success", msg)
            else:
                QMessageBox.warning(self, "Error", msg)

        def _backup_now(self) -> None:
            dest = self.db.backup_database(BACKUPS_DIR)
            self.db.log_audit(self.main_win.store_id, self.main_win.store["username"], "Database Backup", str(dest))
            self.db.conn.commit()
            QMessageBox.information(self, "Backup Completed", f"SQLite backup created safely at:\n{dest}")
            self.main_win.toast("Database backup created!")

        def _restore_backup(self) -> None:
            p, _ = QFileDialog.getOpenFileName(self, "Select SQLite Backup File", str(BACKUPS_DIR), "SQLite DB (*.db)")
            if not p:
                return
            if QMessageBox.question(self, "Confirm Restore", "Restore database from this backup? Current unsaved changes will be replaced.") == QMessageBox.StandardButton.Yes:
                ok, msg = self.db.restore_database(Path(p))
                QMessageBox.information(self, "Restore", msg)
                if ok:
                    self.main_win.refresh_current_page()


    # =======================================================================
    # COACHING & COMPUTER ACADEMY ERP — UI MODULES (1 to 16)
    # =======================================================================
    class CoachingDashboardPage(QWidget):
        """Coaching Executive Dashboard with all 17 requested metrics, Course Stats chart, Certificate queue & Quick Actions."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            outer = QVBoxLayout(self)
            outer.setContentsMargins(0, 0, 0, 0)
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            w = QWidget()
            lay = QVBoxLayout(w)
            lay.setContentsMargins(20, 18, 20, 24)
            lay.setSpacing(14)

            banner = QFrame()
            banner.setStyleSheet(
                "QFrame { background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #102B2A, stop:1 #16866E); "
                "border-radius: 14px; border: 1px solid #D7AE62; }"
            )
            bl = QHBoxLayout(banner)
            bl.setContentsMargins(22, 14, 22, 14)
            bt = QVBoxLayout()
            t1 = QLabel("KaryaSetu Computer Coaching & Academy Dashboard")
            t1.setStyleSheet("color: #FFFFFF; font-size: 20px; font-weight: 800;")
            t2 = QLabel("Admissions, Courses, Batches, QR Attendance, Fees, CBT Exams, Computer Lab & QR Certificates")
            t2.setStyleSheet("color: #D7AE62; font-size: 12px; font-weight: 600;")
            bt.addWidget(t1)
            bt.addWidget(t2)
            bl.addLayout(bt)
            bl.addStretch()
            btn_ref = QPushButton("↻ Refresh")
            btn_ref.setObjectName("GoldBtn")
            btn_ref.clicked.connect(self.refresh_data)
            bl.addWidget(btn_ref)
            lay.addWidget(banner)

            # Quick Actions
            qa = QGroupBox("Coaching Quick Actions")
            qg = QGridLayout(qa)
            actions = [
                ("📝 New Student Admission", "PrimaryBtn", lambda: self.main_win.navigate_to("Coaching Admissions")),
                ("✅ Mark / QR Attendance", "PrimaryBtn", lambda: self.main_win.navigate_to("Coaching Attendance")),
                ("💳 Collect Student Fee", "GoldBtn", lambda: self.main_win.navigate_to("Coaching Fees")),
                ("📚 Manage Courses & Batches", "", lambda: self.main_win.navigate_to("Coaching Courses")),
                ("🧪 Exams & Typing Test", "", lambda: self.main_win.navigate_to("Coaching Exams")),
                ("🖥️ Computer Lab Status", "", lambda: self.main_win.navigate_to("Coaching Ops & Lab")),
                ("🏆 Issue QR Certificate", "GoldBtn", lambda: self.main_win.navigate_to("Coaching Certs & Reports")),
                ("📊 Coaching Reports", "", lambda: self.main_win.navigate_to("Coaching Certs & Reports")),
            ]
            for i, (lbl_t, obj, cb) in enumerate(actions):
                b = QPushButton(lbl_t)
                if obj:
                    b.setObjectName(obj)
                b.setMinimumHeight(38)
                b.clicked.connect(cb)
                qg.addWidget(b, i // 4, i % 4)
            lay.addWidget(qa)

            # All 13 Numeric KPIs
            kg = QGridLayout()
            kg.setSpacing(10)
            self.k_total_stu = KPICard("Total Registered Students", "0", "#16866E")
            self.k_active_stu = KPICard("Active Students", "0", "#059669")
            self.k_new_month = KPICard("New Admissions (Month)", "0", "#0284C7")
            self.k_completed = KPICard("Completed Courses", "0", "#D7AE62")
            self.k_teachers = KPICard("Total Teachers", "0", "#7C3AED")
            self.k_today_cls = KPICard("Today's Active Batches", "0", "#102B2A")
            self.k_att_pct = KPICard("Today's Attendance %", "0%", "#16866E")
            self.k_present = KPICard("Present Students Today", "0", "#059669")
            self.k_absent = KPICard("Absent Students Today", "0", "#DC2626")
            self.k_exams = KPICard("Upcoming Examinations", "0", "#D97706")
            self.k_pending_fee = KPICard("Pending Fees", "₹0.00", "#DC2626")
            self.k_fee_today = KPICard("Fees Collected Today", "₹0.00", "#059669")
            self.k_month_inc = KPICard("Monthly Coaching Income", "₹0.00", "#16866E")
            for idx, card in enumerate([
                self.k_total_stu, self.k_active_stu, self.k_new_month, self.k_completed,
                self.k_teachers, self.k_today_cls, self.k_att_pct, self.k_present,
                self.k_absent, self.k_exams, self.k_pending_fee, self.k_fee_today,
                self.k_month_inc,
            ]):
                kg.addWidget(card, idx // 4, idx % 4)
            lay.addLayout(kg)

            # Course-wise Chart + Tables
            self.chart_courses = SimpleChartWidget("Course-Wise Student Statistics")
            lay.addWidget(self.chart_courses)

            row_tbls = QHBoxLayout()
            self.tbl_recent_adm = QTableWidget()
            style_table(self.tbl_recent_adm, ["Student ID", "Student Name", "Course", "Batch", "Pending Fee"], stretch_col=1)
            self.tbl_recent_adm.setMinimumHeight(200)
            g_adm = QGroupBox("Recent Admissions")
            QVBoxLayout(g_adm).addWidget(self.tbl_recent_adm)

            self.tbl_cert_dist = QTableWidget()
            style_table(self.tbl_cert_dist, ["Student ID", "Student Name", "Course", "Progress / Status"], stretch_col=1)
            self.tbl_cert_dist.setMinimumHeight(200)
            g_cert = QGroupBox("Upcoming Certificate Distribution")
            QVBoxLayout(g_cert).addWidget(self.tbl_cert_dist)

            row_tbls.addWidget(g_adm, 1)
            row_tbls.addWidget(g_cert, 1)
            lay.addLayout(row_tbls)

            scroll.setWidget(w)
            outer.addWidget(scroll)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            today = today_str()
            ym = today[:7]
            c = self.db.conn

            tot_s = c.execute("SELECT COUNT(*) FROM coaching_students WHERE store_id=?", (sid,)).fetchone()[0]
            act_s = c.execute("SELECT COUNT(*) FROM coaching_students WHERE store_id=? AND status='Active'", (sid,)).fetchone()[0]
            new_m = c.execute("SELECT COUNT(*) FROM coaching_students WHERE store_id=? AND substr(admission_date,1,7)=?", (sid, ym)).fetchone()[0]
            comp_s = c.execute("SELECT COUNT(*) FROM coaching_students WHERE store_id=? AND status='Completed'", (sid,)).fetchone()[0]
            t_cnt = c.execute("SELECT COUNT(*) FROM coaching_teachers WHERE store_id=? AND is_active=1", (sid,)).fetchone()[0]
            b_cnt = c.execute("SELECT COUNT(*) FROM coaching_batches WHERE store_id=? AND status='Active'", (sid,)).fetchone()[0]
            pres = c.execute("SELECT COUNT(*) FROM coaching_attendance WHERE store_id=? AND att_date=? AND status IN ('Present','Late')", (sid, today)).fetchone()[0]
            abse = c.execute("SELECT COUNT(*) FROM coaching_attendance WHERE store_id=? AND att_date=? AND status='Absent'", (sid, today)).fetchone()[0]
            att_pct = (pres / (pres + abse) * 100.0) if (pres + abse) > 0 else 0.0
            up_ex = c.execute("SELECT COUNT(*) FROM coaching_exams WHERE store_id=? AND exam_date >= ? AND status='Scheduled'", (sid, today)).fetchone()[0]
            pend_f = c.execute("SELECT COALESCE(SUM(remaining_fees),0) FROM coaching_students WHERE store_id=?", (sid,)).fetchone()[0]
            fee_td = c.execute("SELECT COALESCE(SUM(amount),0) FROM coaching_fee_payments WHERE store_id=? AND substr(created_at,1,10)=? AND fee_type!='Refund'", (sid, today)).fetchone()[0]
            fee_mo = c.execute("SELECT COALESCE(SUM(amount),0) FROM coaching_fee_payments WHERE store_id=? AND substr(created_at,1,7)=? AND fee_type!='Refund'", (sid, ym)).fetchone()[0]

            self.k_total_stu.set_value(str(tot_s))
            self.k_active_stu.set_value(str(act_s))
            self.k_new_month.set_value(str(new_m))
            self.k_completed.set_value(str(comp_s))
            self.k_teachers.set_value(str(t_cnt))
            self.k_today_cls.set_value(str(b_cnt))
            self.k_att_pct.set_value(f"{att_pct:.1f}%")
            self.k_present.set_value(str(pres))
            self.k_absent.set_value(str(abse))
            self.k_exams.set_value(str(up_ex))
            self.k_pending_fee.set_value(fmt_inr(pend_f))
            self.k_fee_today.set_value(fmt_inr(fee_td))
            self.k_month_inc.set_value(fmt_inr(fee_mo))

            cstats = c.execute("SELECT course_name, COUNT(*) AS cnt FROM coaching_students WHERE store_id=? GROUP BY course_name ORDER BY cnt DESC LIMIT 8", (sid,)).fetchall()
            if cstats:
                self.chart_courses.plot_series([r["course_name"][:14] for r in cstats], [float(r["cnt"]) for r in cstats], kind="bar", dark=self.main_win.dark_mode)
            else:
                self.chart_courses.plot_series(["No Admissions Yet"], [0.0], kind="bar", dark=self.main_win.dark_mode)

            rec = c.execute("SELECT student_id, full_name, course_name, batch_name, remaining_fees FROM coaching_students WHERE store_id=? ORDER BY id DESC LIMIT 8", (sid,)).fetchall()
            self.tbl_recent_adm.setSortingEnabled(False)
            self.tbl_recent_adm.setRowCount(len(rec))
            for i, r in enumerate(rec):
                for col, v in enumerate([r["student_id"], r["full_name"], r["course_name"], r["batch_name"], fmt_inr(r["remaining_fees"])]):
                    self.tbl_recent_adm.setItem(i, col, QTableWidgetItem(v))
            self.tbl_recent_adm.setSortingEnabled(True)

            elig = c.execute("SELECT student_id, full_name, course_name, completion_pct, status FROM coaching_students WHERE store_id=? AND (status='Completed' OR completion_pct >= 80) ORDER BY completion_pct DESC LIMIT 8", (sid,)).fetchall()
            self.tbl_cert_dist.setSortingEnabled(False)
            self.tbl_cert_dist.setRowCount(len(elig))
            for i, r in enumerate(elig):
                for col, v in enumerate([r["student_id"], r["full_name"], r["course_name"], f"{r['completion_pct']}% ({r['status']})"]):
                    self.tbl_cert_dist.setItem(i, col, QTableWidgetItem(v))
            self.tbl_cert_dist.setSortingEnabled(True)

    # -----------------------------------------------------------------------
    # MODULE 2 & 13: STUDENT ADMISSION, REGISTRATION, ID CARDS & BULK IMPORT
    # -----------------------------------------------------------------------
    class StudentAdmissionDialog(QDialog):
        def __init__(self, db: DatabaseManager, store_id: int, student: Optional[Dict[str, Any]] = None, parent: Optional[QWidget] = None) -> None:
            super().__init__(parent)
            self.db = db
            self.store_id = store_id
            self.student = student
            self.setWindowTitle("Edit Student Record" if student else "New Student Admission & Registration")
            self.setMinimumSize(680, 660)

            outer = QVBoxLayout(self)
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            w = QWidget()
            form = QFormLayout(w)
            form.setSpacing(9)

            cnt = db.conn.execute("SELECT COUNT(*) FROM coaching_students WHERE store_id=?", (store_id,)).fetchone()[0]
            auto_id = student["student_id"] if student else f"STU-{datetime.date.today().year}-{1001 + cnt}"
            self.txt_sid = QLineEdit(auto_id)
            self.txt_sid.setReadOnly(True)
            self.txt_name = QLineEdit(student["full_name"] if student else "")
            self.txt_father = QLineEdit(student["father_name"] if student else "")
            self.txt_mother = QLineEdit(student["mother_name"] if student else "")
            self.txt_dob = QLineEdit(student["dob"] if student else "2006-01-01")
            self.cmb_gender = QComboBox()
            self.cmb_gender.addItems(["Male", "Female", "Other"])
            if student:
                self.cmb_gender.setCurrentText(student["gender"])
            self.txt_mob = QLineEdit(student["mobile"] if student else "")
            self.txt_wa = QLineEdit(student["whatsapp"] if student else "")
            self.txt_email = QLineEdit(student["email"] if student else "")
            self.txt_addr = QLineEdit(student["address"] if student else "")
            self.txt_school = QLineEdit(student["school_college"] if student else "")
            self.txt_qual = QLineEdit(student["qualification"] if student else "")
            self.cmb_prev = QComboBox()
            self.cmb_prev.addItems(["Beginner (None)", "Basic", "Intermediate", "Advanced"])
            if student and student["prev_computer_knowledge"]:
                self.cmb_prev.setCurrentText(student["prev_computer_knowledge"])

            self.cmb_course = QComboBox()
            courses = db.conn.execute("SELECT id, name, duration, fees FROM coaching_courses WHERE store_id=? AND is_active=1 ORDER BY name", (store_id,)).fetchall()
            for cr in courses:
                self.cmb_course.addItem(f"{cr['name']} ({cr['duration']} — {fmt_inr(cr['fees'])})", dict(cr))
            if student:
                for i in range(self.cmb_course.count()):
                    if self.cmb_course.itemData(i)["name"] == student["course_name"]:
                        self.cmb_course.setCurrentIndex(i)
                        break

            self.cmb_batch = QComboBox()
            self.cmb_batch.setEditable(True)
            batches = db.conn.execute("SELECT id, name FROM coaching_batches WHERE store_id=? AND status='Active' ORDER BY name", (store_id,)).fetchall()
            for bt in batches:
                self.cmb_batch.addItem(bt["name"], bt["id"])
            if student and student["batch_name"]:
                self.cmb_batch.setCurrentText(student["batch_name"])

            self.txt_adm_date = QLineEdit(student["admission_date"] if student else today_str())
            self.txt_dur = QLineEdit(student["course_duration"] if student else "3 Months")
            self.spn_fee = QDoubleSpinBox()
            self.spn_fee.setRange(0, 500000)
            self.spn_fee.setValue(float(student["course_fees"]) if student else 2500.0)
            self.spn_disc = QDoubleSpinBox()
            self.spn_disc.setRange(0, 200000)
            self.spn_disc.setValue(float(student["discount"]) if student else 0.0)
            self.spn_schol = QDoubleSpinBox()
            self.spn_schol.setRange(0, 200000)
            self.spn_schol.setValue(float(student["scholarship"]) if student else 0.0)
            self.spn_reg = QDoubleSpinBox()
            self.spn_reg.setRange(0, 50000)
            self.spn_reg.setValue(float(student["registration_fee"]) if student else 200.0)
            self.spn_adv = QDoubleSpinBox()
            self.spn_adv.setRange(0, 500000)
            self.spn_adv.setValue(float(student["advance_paid"]) if student else 500.0)
            self.lbl_rem = QLabel("Remaining Fees: ₹0.00")
            self.lbl_rem.setStyleSheet("font-weight: 800; color: #16866E;")

            self.txt_emerg = QLineEdit(student["emergency_contact"] if student else "")
            self.txt_docs = QLineEdit(student["doc_notes"] if student else "Aadhaar + Photo Submitted")
            self.chk_ver = QCheckBox("Student Documents Verified")
            self.chk_ver.setChecked(bool(student["doc_verified"]) if student else False)
            self.cmb_status = QComboBox()
            self.cmb_status.addItems(["Active", "Completed", "Dropped"])
            if student:
                self.cmb_status.setCurrentText(student["status"])

            photo_row = QHBoxLayout()
            self.txt_photo = QLineEdit(student["photo_path"] if student else "")
            btn_ph = QPushButton("Browse Photo")
            btn_ph.clicked.connect(self._pick_photo)
            photo_row.addWidget(self.txt_photo)
            photo_row.addWidget(btn_ph)

            self.cmb_course.currentIndexChanged.connect(self._on_course_change)
            for sp in (self.spn_fee, self.spn_disc, self.spn_schol, self.spn_reg, self.spn_adv):
                sp.valueChanged.connect(self._recalc)
            if not student:
                self._on_course_change()
            else:
                self._recalc()

            fields = [
                ("Auto Student ID:", self.txt_sid), ("Student Full Name *:", self.txt_name),
                ("Student Photograph:", photo_row), ("Father's Name:", self.txt_father),
                ("Mother's Name:", self.txt_mother), ("Date of Birth (YYYY-MM-DD):", self.txt_dob),
                ("Gender:", self.cmb_gender), ("Mobile Number *:", self.txt_mob),
                ("WhatsApp Number:", self.txt_wa), ("Email Address:", self.txt_email),
                ("Residential Address:", self.txt_addr), ("School / College:", self.txt_school),
                ("Educational Qualification:", self.txt_qual), ("Prev. Computer Knowledge:", self.cmb_prev),
                ("Course Selection:", self.cmb_course), ("Batch Selection:", self.cmb_batch),
                ("Admission Date:", self.txt_adm_date), ("Course Duration:", self.txt_dur),
                ("Course Fees (₹):", self.spn_fee), ("Discount (₹):", self.spn_disc),
                ("Scholarship (₹):", self.spn_schol), ("Registration Fee (₹):", self.spn_reg),
                ("Advance Paid (₹):", self.spn_adv), ("Fee Summary:", self.lbl_rem),
                ("Emergency Contact:", self.txt_emerg), ("Submitted Documents:", self.txt_docs),
                ("Verification:", self.chk_ver), ("Enrollment Status:", self.cmb_status),
            ]
            for lbl_t, widget in fields:
                form.addRow(lbl_t, widget)

            scroll.setWidget(w)
            outer.addWidget(scroll)

            btns = QHBoxLayout()
            b_cancel = QPushButton("Cancel")
            b_cancel.clicked.connect(self.reject)
            b_save = QPushButton("Save Student Admission")
            b_save.setObjectName("PrimaryBtn")
            b_save.clicked.connect(self._save)
            btns.addStretch()
            btns.addWidget(b_cancel)
            btns.addWidget(b_save)
            outer.addLayout(btns)

        def _pick_photo(self) -> None:
            p, _ = QFileDialog.getOpenFileName(self, "Select Student Photograph", "", "Images (*.png *.jpg *.jpeg)")
            if p:
                self.txt_photo.setText(p)

        def _on_course_change(self) -> None:
            d = self.cmb_course.currentData()
            if d:
                self.txt_dur.setText(d["duration"])
                self.spn_fee.setValue(float(d["fees"]))
                self._recalc()

        def _recalc(self) -> Tuple[float, float]:
            tot = max(0.0, self.spn_fee.value() + self.spn_reg.value() - self.spn_disc.value() - self.spn_schol.value())
            rem = max(0.0, tot - self.spn_adv.value())
            self.lbl_rem.setText(f"Total Payable: {fmt_inr(tot)}  |  Remaining Fees: {fmt_inr(rem)}")
            return tot, rem

        def _save(self) -> None:
            if not self.txt_name.text().strip() or not self.txt_mob.text().strip():
                QMessageBox.warning(self, "Required", "Student Full Name and Mobile Number are required.")
                return
            tot, rem = self._recalc()
            cd = self.cmb_course.currentData()
            cid = cd["id"] if cd else None
            cname = cd["name"] if cd else self.cmb_course.currentText()
            bid = self.cmb_batch.currentData()
            bname = self.cmb_batch.currentText().strip()
            now = now_str()
            vals = (
                self.txt_photo.text().strip(), self.txt_name.text().strip(), self.txt_father.text().strip(),
                self.txt_mother.text().strip(), self.txt_dob.text().strip(), self.cmb_gender.currentText(),
                self.txt_mob.text().strip(), self.txt_wa.text().strip() or self.txt_mob.text().strip(),
                self.txt_email.text().strip(), self.txt_addr.text().strip(), self.txt_school.text().strip(),
                self.txt_qual.text().strip(), self.cmb_prev.currentText(), cid, cname,
                self.txt_adm_date.text().strip() or today_str(), bid, bname, self.txt_dur.text().strip(),
                self.spn_fee.value(), self.spn_disc.value(), self.spn_schol.value(), self.spn_reg.value(),
                tot, self.spn_adv.value(), rem, self.txt_emerg.text().strip(), self.txt_docs.text().strip(),
                1 if self.chk_ver.isChecked() else 0, self.cmb_status.currentText(),
            )
            if self.student:
                self.db.conn.execute(
                    """
                    UPDATE coaching_students SET
                        photo_path=?, full_name=?, father_name=?, mother_name=?, dob=?, gender=?,
                        mobile=?, whatsapp=?, email=?, address=?, school_college=?, qualification=?,
                        prev_computer_knowledge=?, course_id=?, course_name=?, admission_date=?,
                        batch_id=?, batch_name=?, course_duration=?, course_fees=?, discount=?,
                        scholarship=?, registration_fee=?, total_payable=?, advance_paid=?,
                        remaining_fees=?, emergency_contact=?, doc_notes=?, doc_verified=?, status=?
                    WHERE id=? AND store_id=?
                    """,
                    (*vals, self.student["id"], self.store_id),
                )
            else:
                cur = self.db.conn.execute(
                    """
                    INSERT INTO coaching_students (
                        store_id, student_id, photo_path, full_name, father_name, mother_name, dob, gender,
                        mobile, whatsapp, email, address, school_college, qualification,
                        prev_computer_knowledge, course_id, course_name, admission_date,
                        batch_id, batch_name, course_duration, course_fees, discount,
                        scholarship, registration_fee, total_payable, advance_paid,
                        remaining_fees, emergency_contact, doc_notes, doc_verified, status, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (self.store_id, self.txt_sid.text(), *vals, now),
                )
                spk = int(cur.lastrowid)
                if self.spn_adv.value() > 0:
                    fcnt = self.db.conn.execute("SELECT COUNT(*) FROM coaching_fee_payments WHERE store_id=?", (self.store_id,)).fetchone()[0]
                    rno = f"FEE-{1001 + fcnt}"
                    self.db.conn.execute(
                        "INSERT INTO coaching_fee_payments (store_id, receipt_no, student_pk, student_id, student_name, fee_type, amount, payment_mode, notes, created_at) VALUES (?, ?, ?, ?, ?, 'Admission Fee', ?, 'Cash', 'Admission advance', ?)",
                        (self.store_id, rno, spk, self.txt_sid.text(), self.txt_name.text().strip(), self.spn_adv.value(), now),
                    )
            self.db.conn.commit()
            self.accept()

    class CoachingAdmissionsPage(QWidget):
        """Modules 2, 13 & Bulk Import: Student Admissions, Search, Admission Form PDF, Student ID Card PDF & Excel Import."""

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Student Admission, Registration & ID Card Centre")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            bar = QHBoxLayout()
            self.txt_search = QLineEdit()
            self.txt_search.setPlaceholderText("Instant Student Search (ID, name, mobile, course, batch)...")
            self.txt_search.textChanged.connect(self.refresh_data)
            btn_add = QPushButton("+ New Admission")
            btn_add.setObjectName("PrimaryBtn")
            btn_add.clicked.connect(self._new_student)
            btn_edit = QPushButton("Edit")
            btn_edit.clicked.connect(self._edit_student)
            btn_form = QPushButton("Admission Form PDF")
            btn_form.clicked.connect(self._print_form)
            btn_id = QPushButton("Generate ID Card PDF")
            btn_id.setObjectName("GoldBtn")
            btn_id.clicked.connect(self._print_id_card)
            btn_imp = QPushButton("Bulk Excel Import")
            btn_imp.clicked.connect(self._bulk_import)
            btn_wa = QPushButton("WhatsApp Welcome")
            btn_wa.clicked.connect(self._wa_welcome)
            for w in (self.txt_search, btn_add, btn_edit, btn_form, btn_id, btn_imp, btn_wa):
                bar.addWidget(w)
            lay.addLayout(bar)

            self.tbl = QTableWidget()
            style_table(
                self.tbl,
                ["Student ID", "Full Name", "Mobile", "Course", "Batch", "Adm. Date", "Payable", "Paid", "Pending", "Docs", "Status"],
                stretch_col=1,
            )
            lay.addWidget(self.tbl)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            q = self.txt_search.text().strip().lower()
            rows = self.db.conn.execute("SELECT * FROM coaching_students WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            filtered = [r for r in rows if not q or q in f"{r['student_id']} {r['full_name']} {r['mobile']} {r['course_name']} {r['batch_name']}".lower()]
            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(filtered))
            for i, r in enumerate(filtered):
                vals = [
                    r["student_id"], r["full_name"], r["mobile"], r["course_name"], r["batch_name"],
                    r["admission_date"], fmt_inr(r["total_payable"]), fmt_inr(r["advance_paid"]),
                    fmt_inr(r["remaining_fees"]), "Verified" if r["doc_verified"] else "Pending",
                ]
                for c, v in enumerate(vals):
                    self.tbl.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl, i, r["id"])
                self.tbl.setCellWidget(i, 10, make_status_badge(r["status"]))
            self.tbl.setSortingEnabled(True)

        def _get_selected(self) -> Optional[Dict[str, Any]]:
            spk = get_selected_row_id(self.tbl)
            if not spk:
                QMessageBox.information(self, "Select Student", "Please select a student row first.")
                return None
            r = self.db.conn.execute("SELECT * FROM coaching_students WHERE id=? AND store_id=?", (spk, self.main_win.store_id)).fetchone()
            return dict(r) if r else None

        def _new_student(self) -> None:
            dlg = StudentAdmissionDialog(self.db, self.main_win.store_id, None, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.refresh_data()
                self.main_win.toast("Student admitted successfully!")

        def _edit_student(self) -> None:
            st = self._get_selected()
            if not st:
                return
            dlg = StudentAdmissionDialog(self.db, self.main_win.store_id, st, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.refresh_data()
                self.main_win.toast("Student record updated.")

        def _print_form(self) -> None:
            st = self._get_selected()
            if not st:
                return
            out = EXPORTS_DIR / f"Admission_{st['student_id']}.pdf"
            ok, res = CoachingDocumentEngine.generate_admission_pdf(self.db.get_store(self.main_win.store_id), st, out)
            if ok:
                print_or_open_file(res)
                self.main_win.toast(f"Admission PDF generated: {out.name}")
            else:
                QMessageBox.warning(self, "Error", res)

        def _print_id_card(self) -> None:
            st = self._get_selected()
            if not st:
                return
            out = EXPORTS_DIR / f"IDCard_{st['student_id']}.pdf"
            ok, res = CoachingDocumentEngine.generate_student_id_card_pdf(self.db.get_store(self.main_win.store_id), st, out)
            if ok:
                print_or_open_file(res)
                self.main_win.toast(f"Student ID Card saved: {out.name}")
            else:
                QMessageBox.warning(self, "Error", res)

        def _bulk_import(self) -> None:
            path, _ = QFileDialog.getOpenFileName(self, "Select Excel Student List (.xlsx)", "", "Excel Files (*.xlsx)")
            if not path:
                return
            ok, msg, _ = CoachingDocumentEngine.import_students_from_excel(self.db.conn, self.main_win.store_id, path)
            QMessageBox.information(self, "Bulk Import", msg)
            if ok:
                self.refresh_data()

        def _wa_welcome(self) -> None:
            st = self._get_selected()
            if not st:
                return
            store = self.db.get_store(self.main_win.store_id)
            msg = (
                f"Welcome to {store.get('store_name', APP_NAME)}!\n"
                f"Admission Confirmed for {st['full_name']} (ID: {st['student_id']}).\n"
                f"Course: {st['course_name']} | Batch: {st['batch_name']}\n"
                f"Paid: {fmt_inr(st['advance_paid'])} | Balance: {fmt_inr(st['remaining_fees'])}"
            )
            open_whatsapp(st["whatsapp"] or st["mobile"], msg)
            self.main_win.toast("Opened WhatsApp admission confirmation.")

    # -----------------------------------------------------------------------
    # MODULE 3 & 4: COURSES, BATCHES, SMART TIMETABLE, HOLIDAYS & NOTICE BOARD
    # -----------------------------------------------------------------------
    class CoachingCoursesBatchesPage(QWidget):
        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Computer Courses, Batches, Timetable, Holidays & Notice Board")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()
            # Tab 1: Courses
            t1 = QWidget()
            l1 = QVBoxLayout(t1)
            b1 = QHBoxLayout()
            btn_add_c = QPushButton("+ Add Custom Course")
            btn_add_c.setObjectName("PrimaryBtn")
            btn_add_c.clicked.connect(self._add_course)
            btn_del_c = QPushButton("Delete Selected Course")
            btn_del_c.setObjectName("DangerBtn")
            btn_del_c.clicked.connect(self._del_course)
            b1.addWidget(btn_add_c)
            b1.addWidget(btn_del_c)
            b1.addStretch()
            l1.addLayout(b1)
            self.tbl_courses = QTableWidget()
            style_table(self.tbl_courses, ["Code", "Course Name", "Category", "Topics / Syllabus", "Duration", "Fees", "Classes (Th/Pr)", "Prerequisites"], stretch_col=3)
            l1.addWidget(self.tbl_courses)
            tabs.addTab(t1, "Computer Courses (19+ Pre-Loaded)")

            # Tab 2: Batches & Smart Timetable
            t2 = QWidget()
            l2 = QVBoxLayout(t2)
            b2 = QHBoxLayout()
            btn_add_b = QPushButton("+ Create Batch")
            btn_add_b.setObjectName("PrimaryBtn")
            btn_add_b.clicked.connect(self._add_batch)
            btn_cancel_b = QPushButton("Cancel Batch")
            btn_cancel_b.setObjectName("DangerBtn")
            btn_cancel_b.clicked.connect(self._cancel_batch)
            b2.addWidget(btn_add_b)
            b2.addWidget(btn_cancel_b)
            b2.addStretch()
            l2.addLayout(b2)
            self.tbl_batches = QTableWidget()
            style_table(self.tbl_batches, ["Batch ID", "Batch Name", "Course", "Teacher", "Slot", "Timings", "Weekly Timetable", "Capacity", "Status"], stretch_col=1)
            l2.addWidget(self.tbl_batches)
            tabs.addTab(t2, "Batches & Smart Timetable")

            # Tab 3: Holidays & Digital Notice Board
            t3 = QWidget()
            l3 = QVBoxLayout(t3)
            b3 = QHBoxLayout()
            btn_add_hol = QPushButton("+ Add Holiday")
            btn_add_hol.clicked.connect(self._add_holiday)
            btn_add_not = QPushButton("+ Post Digital Notice")
            btn_add_not.setObjectName("PrimaryBtn")
            btn_add_not.clicked.connect(self._add_notice)
            b3.addWidget(btn_add_hol)
            b3.addWidget(btn_add_not)
            b3.addStretch()
            l3.addLayout(b3)
            self.tbl_notices = QTableWidget()
            style_table(self.tbl_notices, ["Date", "Type", "Title", "Message / Details"], stretch_col=3)
            l3.addWidget(self.tbl_notices)
            tabs.addTab(t3, "Holidays & Digital Notice Board")

            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            crs = self.db.conn.execute("SELECT * FROM coaching_courses WHERE store_id=? AND is_active=1 ORDER BY id", (sid,)).fetchall()
            self.tbl_courses.setSortingEnabled(False)
            self.tbl_courses.setRowCount(len(crs))
            for i, r in enumerate(crs):
                vals = [r["course_code"], r["name"], r["category"], r["topics"], r["duration"], fmt_inr(r["fees"]), f"{r['total_classes']} ({r['theory_classes']}T/{r['practical_classes']}P)", r["prerequisites"]]
                for c, v in enumerate(vals):
                    self.tbl_courses.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_courses, i, r["id"])
            self.tbl_courses.setSortingEnabled(True)

            bts = self.db.conn.execute("SELECT * FROM coaching_batches WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_batches.setSortingEnabled(False)
            self.tbl_batches.setRowCount(len(bts))
            for i, r in enumerate(bts):
                vals = [r["batch_code"], r["name"], r["course_name"], r["teacher_name"], r["slot_type"], r["timings"], r["weekly_timetable"], str(r["capacity"])]
                for c, v in enumerate(vals):
                    self.tbl_batches.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_batches, i, r["id"])
                self.tbl_batches.setCellWidget(i, 8, make_status_badge(r["status"]))
            self.tbl_batches.setSortingEnabled(True)

            n_rows = []
            for h in self.db.conn.execute("SELECT holiday_date, title, description FROM coaching_holidays WHERE store_id=? ORDER BY holiday_date DESC", (sid,)).fetchall():
                n_rows.append((h["holiday_date"], "Holiday", h["title"], h["description"]))
            for n in self.db.conn.execute("SELECT notice_date, category, title, message FROM coaching_notices WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall():
                n_rows.append((n["notice_date"], n["category"], n["title"], n["message"]))
            self.tbl_notices.setSortingEnabled(False)
            self.tbl_notices.setRowCount(len(n_rows))
            for i, tup in enumerate(n_rows):
                for c, v in enumerate(tup):
                    self.tbl_notices.setItem(i, c, QTableWidgetItem(str(v)))
            self.tbl_notices.setSortingEnabled(True)

        def _add_course(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Add Computer Course")
            dlg.setMinimumWidth(460)
            f = QFormLayout(dlg)
            t_name, t_cat, t_top, t_dur, t_pre = QLineEdit(), QLineEdit("Programming"), QLineEdit(), QLineEdit("3 Months"), QLineEdit("Basic Computer")
            s_fee = QDoubleSpinBox()
            s_fee.setRange(0, 500000)
            s_fee.setValue(3500)
            s_th, s_pr = QSpinBox(), QSpinBox()
            s_th.setValue(12)
            s_pr.setValue(24)
            f.addRow("Course Name *:", t_name)
            f.addRow("Category:", t_cat)
            f.addRow("Topics / Syllabus:", t_top)
            f.addRow("Duration:", t_dur)
            f.addRow("Course Fees (₹):", s_fee)
            f.addRow("Theory Classes:", s_th)
            f.addRow("Practical Classes:", s_pr)
            f.addRow("Prerequisites:", t_pre)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_name.text().strip():
                cnt = self.db.conn.execute("SELECT COUNT(*) FROM coaching_courses WHERE store_id=?", (self.main_win.store_id,)).fetchone()[0]
                code = f"CRS-{cnt + 1:02d}"
                tot = s_th.value() + s_pr.value()
                self.db.conn.execute(
                    "INSERT INTO coaching_courses (store_id, course_code, name, category, topics, description, syllabus, duration, fees, total_classes, theory_classes, practical_classes, prerequisites, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (self.main_win.store_id, code, t_name.text().strip(), t_cat.text().strip(), t_top.text().strip(), t_top.text().strip(), t_top.text().strip(), t_dur.text().strip(), s_fee.value(), tot, s_th.value(), s_pr.value(), t_pre.text().strip(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Course {code} created.")

        def _del_course(self) -> None:
            cid = get_selected_row_id(self.tbl_courses)
            if cid and QMessageBox.question(self, "Delete Course", "Remove selected course?") == QMessageBox.StandardButton.Yes:
                self.db.conn.execute("UPDATE coaching_courses SET is_active=0 WHERE id=?", (cid,))
                self.db.conn.commit()
                self.refresh_data()

        def _add_batch(self) -> None:
            sid = self.main_win.store_id
            dlg = QDialog(self)
            dlg.setWindowTitle("Create New Batch & Timetable")
            dlg.setMinimumWidth(460)
            f = QFormLayout(dlg)
            t_name = QLineEdit()
            cmb_c = QComboBox()
            for r in self.db.conn.execute("SELECT id, name FROM coaching_courses WHERE store_id=? AND is_active=1", (sid,)).fetchall():
                cmb_c.addItem(r["name"], r["id"])
            cmb_t = QComboBox()
            cmb_t.setEditable(True)
            for r in self.db.conn.execute("SELECT name FROM coaching_teachers WHERE store_id=? AND is_active=1", (sid,)).fetchall():
                cmb_t.addItem(r["name"])
            cmb_slot = QComboBox()
            cmb_slot.addItems(["Morning", "Afternoon", "Evening", "Weekend"])
            t_time = QLineEdit("10:00 AM - 11:30 AM")
            t_days = QLineEdit("Mon, Wed, Fri")
            t_start = QLineEdit(today_str())
            s_cap = QSpinBox()
            s_cap.setRange(1, 200)
            s_cap.setValue(25)
            f.addRow("Batch Name *:", t_name)
            f.addRow("Course:", cmb_c)
            f.addRow("Teacher:", cmb_t)
            f.addRow("Batch Slot:", cmb_slot)
            f.addRow("Class Timings:", t_time)
            f.addRow("Weekly Timetable:", t_days)
            f.addRow("Start Date:", t_start)
            f.addRow("Capacity:", s_cap)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_name.text().strip():
                cnt = self.db.conn.execute("SELECT COUNT(*) FROM coaching_batches WHERE store_id=?", (sid,)).fetchone()[0]
                bcode = f"BAT-{101 + cnt}"
                self.db.conn.execute(
                    "INSERT INTO coaching_batches (store_id, batch_code, name, course_id, course_name, teacher_name, slot_type, timings, weekly_timetable, start_date, capacity, status, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Active', ?)",
                    (sid, bcode, t_name.text().strip(), cmb_c.currentData(), cmb_c.currentText(), cmb_t.currentText().strip(), cmb_slot.currentText(), t_time.text().strip(), t_days.text().strip(), t_start.text().strip(), s_cap.value(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Batch {bcode} created.")

        def _cancel_batch(self) -> None:
            bid = get_selected_row_id(self.tbl_batches)
            if bid:
                self.db.conn.execute("UPDATE coaching_batches SET status='Cancelled' WHERE id=?", (bid,))
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Batch cancelled.")

        def _add_holiday(self) -> None:
            title, ok = QInputDialog.getText(self, "Add Holiday", "Holiday Title (e.g. Durga Puja / Republic Day):")
            if ok and title.strip():
                hdate, ok2 = QInputDialog.getText(self, "Holiday Date", "Date (YYYY-MM-DD):", QLineEdit.EchoMode.Normal, today_str())
                if ok2:
                    self.db.conn.execute("INSERT INTO coaching_holidays (store_id, holiday_date, title, description, created_at) VALUES (?, ?, ?, 'Institute Holiday', ?)", (self.main_win.store_id, hdate.strip() or today_str(), title.strip(), now_str()))
                    self.db.conn.commit()
                    self.refresh_data()

        def _add_notice(self) -> None:
            title, ok = QInputDialog.getText(self, "Digital Notice Board", "Notice Headline:")
            if ok and title.strip():
                msg, ok2 = QInputDialog.getText(self, "Notice Message", "Details:")
                if ok2:
                    self.db.conn.execute("INSERT INTO coaching_notices (store_id, title, category, message, notice_date, created_at) VALUES (?, ?, 'Notice', ?, ?, ?)", (self.main_win.store_id, title.strip(), msg.strip(), today_str(), now_str()))
                    self.db.conn.commit()
                    self.refresh_data()
                    self.main_win.toast("Published to Digital Notice Board.")

    # -----------------------------------------------------------------------
    # MODULE 5: STUDENT ATTENDANCE & INSTANT QR ATTENDANCE SCANNER
    # -----------------------------------------------------------------------
    class CoachingAttendancePage(QWidget):
        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Student Attendance Management & QR ID Scanner")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            # QR Quick Scan Bar
            qr_row = QHBoxLayout()
            self.txt_qr_stu = QLineEdit()
            self.txt_qr_stu.setMinimumHeight(40)
            self.txt_qr_stu.setPlaceholderText("📷 Scan Student ID QR Code (e.g. STU-2026-1001) & press Enter to mark Present...")
            self.txt_qr_stu.returnPressed.connect(self._mark_qr_present)
            self.dt_att = QDateEdit(QDate.currentDate())
            self.dt_att.setCalendarPopup(True)
            self.dt_att.dateChanged.connect(self.refresh_data)
            btn_qr = QPushButton("Mark QR Present")
            btn_qr.setObjectName("GoldBtn")
            btn_qr.setMinimumHeight(40)
            btn_qr.clicked.connect(self._mark_qr_present)
            btn_pdf = QPushButton("Print Attendance Sheet PDF")
            btn_pdf.setMinimumHeight(40)
            btn_pdf.clicked.connect(self._print_sheet)
            qr_row.addWidget(self.txt_qr_stu, 2)
            qr_row.addWidget(QLabel("Date:"))
            qr_row.addWidget(self.dt_att)
            qr_row.addWidget(btn_qr)
            qr_row.addWidget(btn_pdf)
            lay.addLayout(qr_row)

            # Manual Mark Row
            m_row = QHBoxLayout()
            self.cmb_stu = QComboBox()
            self.cmb_stu.setMinimumHeight(38)
            self.cmb_st = QComboBox()
            self.cmb_st.addItems(["Present", "Absent", "Late", "Leave"])
            self.cmb_st.setMinimumHeight(38)
            self.txt_note = QLineEdit()
            self.txt_note.setPlaceholderText("Leave reason / correction note...")
            btn_mark = QPushButton("+ Save Attendance")
            btn_mark.setObjectName("PrimaryBtn")
            btn_mark.setMinimumHeight(38)
            btn_mark.clicked.connect(self._mark_manual)
            btn_wa = QPushButton("WhatsApp Absent Alert")
            btn_wa.setMinimumHeight(38)
            btn_wa.clicked.connect(self._wa_absent)
            m_row.addWidget(self.cmb_stu, 2)
            m_row.addWidget(self.cmb_st)
            m_row.addWidget(self.txt_note, 1)
            m_row.addWidget(btn_mark)
            m_row.addWidget(btn_wa)
            lay.addLayout(m_row)

            self.tbl = QTableWidget()
            style_table(self.tbl, ["Date", "Student ID", "Student Name", "Batch", "QR Scan", "Overall %", "Notes", "Status"], stretch_col=2)
            lay.addWidget(self.tbl)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            self.cmb_stu.clear()
            for s in self.db.conn.execute("SELECT id, student_id, full_name, batch_name, whatsapp, mobile FROM coaching_students WHERE store_id=? AND status='Active' ORDER BY full_name", (sid,)).fetchall():
                self.cmb_stu.addItem(f"{s['full_name']} ({s['student_id']} — {s['batch_name']})", dict(s))

            dstr = self.dt_att.date().toString("yyyy-MM-dd")
            rows = self.db.conn.execute("SELECT * FROM coaching_attendance WHERE store_id=? AND att_date=? ORDER BY id DESC", (sid, dstr)).fetchall()
            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(rows))
            for i, r in enumerate(rows):
                tot = self.db.conn.execute("SELECT COUNT(*) FROM coaching_attendance WHERE store_id=? AND student_pk=?", (sid, r["student_pk"])).fetchone()[0]
                pr = self.db.conn.execute("SELECT COUNT(*) FROM coaching_attendance WHERE store_id=? AND student_pk=? AND status IN ('Present','Late')", (sid, r["student_pk"])).fetchone()[0]
                pct = f"{(pr / tot * 100):.0f}%" if tot > 0 else "0%"
                vals = [r["att_date"], r["student_id"], r["student_name"], r["batch_name"], "Yes" if r["via_qr"] else "Manual", pct, r["notes"]]
                for c, v in enumerate(vals):
                    self.tbl.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl, i, r["student_pk"])
                self.tbl.setCellWidget(i, 7, make_status_badge(r["status"]))
            self.tbl.setSortingEnabled(True)

        def _save_att(self, student: Dict[str, Any], status: str, via_qr: int = 0, note: str = "") -> None:
            sid = self.main_win.store_id
            dstr = self.dt_att.date().toString("yyyy-MM-dd")
            existing = self.db.conn.execute("SELECT id FROM coaching_attendance WHERE store_id=? AND student_pk=? AND att_date=?", (sid, student["id"], dstr)).fetchone()
            if existing:
                self.db.conn.execute("UPDATE coaching_attendance SET status=?, via_qr=?, notes=? WHERE id=?", (status, via_qr, note, existing["id"]))
            else:
                self.db.conn.execute(
                    "INSERT INTO coaching_attendance (store_id, student_pk, student_id, student_name, batch_name, att_date, status, via_qr, notes) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (sid, student["id"], student["student_id"], student["full_name"], student["batch_name"], dstr, status, via_qr, note),
                )
            self.db.conn.commit()
            self.refresh_data()

        def _mark_qr_present(self) -> None:
            code = self.txt_qr_stu.text().strip()
            if not code:
                return
            r = self.db.conn.execute("SELECT * FROM coaching_students WHERE store_id=? AND UPPER(student_id)=UPPER(?)", (self.main_win.store_id, code)).fetchone()
            if not r:
                QMessageBox.warning(self, "Not Found", f"No student found with ID '{code}'.")
                return
            self._save_att(dict(r), "Present", via_qr=1, note="QR ID Scan")
            self.txt_qr_stu.clear()
            self.main_win.toast(f"QR Attendance marked Present for {r['full_name']}!")

        def _mark_manual(self) -> None:
            st = self.cmb_stu.currentData()
            if not st:
                return
            self._save_att(st, self.cmb_st.currentText(), via_qr=0, note=self.txt_note.text().strip())
            self.txt_note.clear()
            self.main_win.toast(f"Marked {st['full_name']} as {self.cmb_st.currentText()}.")

        def _wa_absent(self) -> None:
            spk = get_selected_row_id(self.tbl)
            if not spk:
                return
            r = self.db.conn.execute("SELECT * FROM coaching_students WHERE id=?", (spk,)).fetchone()
            if not r:
                return
            msg = f"Attendance Alert from {self.main_win.store.get('store_name', APP_NAME)}: {r['full_name']} ({r['student_id']}) was marked Absent on {self.dt_att.date().toString('yyyy-MM-dd')}."
            open_whatsapp(r["whatsapp"] or r["mobile"], msg)

        def _print_sheet(self) -> None:
            dstr = self.dt_att.date().toString("yyyy-MM-dd")
            rows = self.db.conn.execute("SELECT student_id, student_name, batch_name, status, notes FROM coaching_attendance WHERE store_id=? AND att_date=?", (self.main_win.store_id, dstr)).fetchall()
            out = EXPORTS_DIR / f"Attendance_{dstr}.pdf"
            ok, res = DocumentEngine.export_table_to_pdf(f"Student Attendance Sheet ({dstr})", ["Student ID", "Student Name", "Batch", "Status", "Notes"], [list(r) for r in rows], out)
            if ok:
                print_or_open_file(res)
                self.main_win.toast("Attendance sheet PDF generated.")



    # -----------------------------------------------------------------------
    # MODULE 6: COACHING FEES, INSTALLMENTS, RECEIPTS & REFUNDS
    # -----------------------------------------------------------------------
    class CoachingFeesPage(QWidget):
        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Coaching Fees, Installments, Receipts & Ledger")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            box = QGroupBox("Collect Student Fee / Issue Refund")
            g = QGridLayout(box)
            self.cmb_stu = QComboBox()
            self.cmb_stu.currentIndexChanged.connect(self._on_stu_pick)
            self.cmb_ftype = QComboBox()
            self.cmb_ftype.addItems(["Monthly Fee", "Installment", "Admission Fee", "One-Time Payment", "Examination Fee", "Certificate Fee", "Late Fee", "Refund"])
            self.spn_amt = QDoubleSpinBox()
            self.spn_amt.setRange(0, 500000)
            self.spn_amt.setPrefix("₹ ")
            self.cmb_mode = QComboBox()
            self.cmb_mode.addItems(["Cash", "UPI", "Card", "Bank Transfer"])
            self.txt_due = QLineEdit()
            self.txt_due.setPlaceholderText("Next due date (YYYY-MM-DD)")
            self.txt_note = QLineEdit()
            self.txt_note.setPlaceholderText("Transaction ref / remarks")
            self.lbl_bal = QLabel("Pending Balance: ₹0.00")
            self.lbl_bal.setStyleSheet("font-weight: 800; color: #DC2626;")

            btn_pay = QPushButton("Record Payment & Print Receipt PDF")
            btn_pay.setObjectName("PrimaryBtn")
            btn_pay.clicked.connect(self._record_payment)
            btn_wa = QPushButton("WhatsApp Fee Due Reminder")
            btn_wa.setObjectName("GoldBtn")
            btn_wa.clicked.connect(self._wa_reminder)

            g.addWidget(QLabel("Student:"), 0, 0)
            g.addWidget(self.cmb_stu, 0, 1, 1, 2)
            g.addWidget(self.lbl_bal, 0, 3)
            g.addWidget(QLabel("Fee Type:"), 1, 0)
            g.addWidget(self.cmb_ftype, 1, 1)
            g.addWidget(QLabel("Amount:"), 1, 2)
            g.addWidget(self.spn_amt, 1, 3)
            g.addWidget(QLabel("Mode:"), 2, 0)
            g.addWidget(self.cmb_mode, 2, 1)
            g.addWidget(QLabel("Next Due:"), 2, 2)
            g.addWidget(self.txt_due, 2, 3)
            g.addWidget(QLabel("Notes:"), 3, 0)
            g.addWidget(self.txt_note, 3, 1)
            g.addWidget(btn_wa, 3, 2)
            g.addWidget(btn_pay, 3, 3)
            lay.addWidget(box)

            self.tbl = QTableWidget()
            style_table(self.tbl, ["Receipt No", "Date", "Student ID", "Student Name", "Fee Type", "Mode", "Amount", "Notes"], stretch_col=3)
            lay.addWidget(self.tbl)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            self.cmb_stu.blockSignals(True)
            self.cmb_stu.clear()
            for s in self.db.conn.execute("SELECT * FROM coaching_students WHERE store_id=? ORDER BY full_name", (sid,)).fetchall():
                self.cmb_stu.addItem(f"{s['full_name']} ({s['student_id']}) — Due: {fmt_inr(s['remaining_fees'])}", dict(s))
            self.cmb_stu.blockSignals(False)
            self._on_stu_pick()

            rows = self.db.conn.execute("SELECT * FROM coaching_fee_payments WHERE store_id=? ORDER BY id DESC LIMIT 150", (sid,)).fetchall()
            self.tbl.setSortingEnabled(False)
            self.tbl.setRowCount(len(rows))
            for i, r in enumerate(rows):
                for c, v in enumerate([r["receipt_no"], r["created_at"][:16], r["student_id"], r["student_name"], r["fee_type"], r["payment_mode"], fmt_inr(r["amount"]), r["notes"]]):
                    self.tbl.setItem(i, c, QTableWidgetItem(v))
            self.tbl.setSortingEnabled(True)

        def _on_stu_pick(self) -> None:
            st = self.cmb_stu.currentData()
            if st:
                self.lbl_bal.setText(f"Pending Balance: {fmt_inr(st['remaining_fees'])}")
                self.spn_amt.setValue(float(st["remaining_fees"]) if float(st["remaining_fees"]) > 0 else 500.0)

        def _record_payment(self) -> None:
            st = self.cmb_stu.currentData()
            amt = self.spn_amt.value()
            if not st or amt <= 0:
                return
            sid = self.main_win.store_id
            ftype = self.cmb_ftype.currentText()
            cnt = self.db.conn.execute("SELECT COUNT(*) FROM coaching_fee_payments WHERE store_id=?", (sid,)).fetchone()[0]
            rno = f"FEE-{1001 + cnt}"
            now = now_str()
            self.db.conn.execute(
                "INSERT INTO coaching_fee_payments (store_id, receipt_no, student_pk, student_id, student_name, fee_type, amount, payment_mode, due_date, notes, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (sid, rno, st["id"], st["student_id"], st["full_name"], ftype, amt, self.cmb_mode.currentText(), self.txt_due.text().strip(), self.txt_note.text().strip(), now),
            )
            if ftype == "Refund":
                new_rem = float(st["remaining_fees"]) + amt
                self.db.conn.execute("UPDATE coaching_students SET remaining_fees=?, advance_paid=MAX(0, advance_paid - ?) WHERE id=?", (new_rem, amt, st["id"]))
                self.db.conn.execute("INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, 'Expense', 'Other Expenses', ?, ?, ?, ?, ?)", (sid, f"Coaching fee refund {rno} — {st['full_name']}", amt, self.cmb_mode.currentText(), today_str(), now))
            else:
                new_rem = max(0.0, float(st["remaining_fees"]) - amt)
                self.db.conn.execute("UPDATE coaching_students SET remaining_fees=?, advance_paid=advance_paid + ? WHERE id=?", (new_rem, amt, st["id"]))
                self.db.conn.execute("INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, 'Income', 'Additional Income', ?, ?, ?, ?, ?)", (sid, f"Coaching {ftype} {rno} — {st['full_name']}", amt, self.cmb_mode.currentText(), today_str(), now))
            self.db.conn.commit()
            pay_row = dict(self.db.conn.execute("SELECT * FROM coaching_fee_payments WHERE receipt_no=? AND store_id=?", (rno, sid)).fetchone())
            out = EXPORTS_DIR / f"FeeReceipt_{rno}.pdf"
            ok, res = CoachingDocumentEngine.generate_fee_receipt_pdf(self.db.get_store(sid), pay_row, new_rem, out)
            self.txt_note.clear()
            self.refresh_data()
            if ok:
                print_or_open_file(res)
                self.main_win.toast(f"Receipt {rno} generated!")

        def _wa_reminder(self) -> None:
            st = self.cmb_stu.currentData()
            if not st:
                return
            msg = f"Fee Reminder from {self.main_win.store.get('store_name', APP_NAME)}: Dear {st['full_name']} ({st['student_id']}), your pending course fee balance is {fmt_inr(st['remaining_fees'])}. Please submit at your earliest convenience."
            open_whatsapp(st["whatsapp"] or st["mobile"], msg)
            self.main_win.toast("Opened WhatsApp fee reminder.")

    # -----------------------------------------------------------------------
    # MODULE 7, 8 & 16: EXAMS, RESULTS, QUESTION BANK, CBT, TYPING TEST & PROGRESS
    # -----------------------------------------------------------------------
    class CoachingExamsPage(QWidget):
        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._typing_start: Optional[datetime.datetime] = None
            self._cbt_questions: List[Dict[str, Any]] = []
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Examinations, Results, CBT Question Bank, Typing Test & Student Progress")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()

            # Tab 1: Exams & Marks Entry
            t1 = QWidget()
            l1 = QVBoxLayout(t1)
            b1 = QHBoxLayout()
            btn_new_ex = QPushButton("+ Create Examination")
            btn_new_ex.setObjectName("PrimaryBtn")
            btn_new_ex.clicked.connect(self._create_exam)
            btn_marks = QPushButton("+ Enter Student Marks")
            btn_marks.setObjectName("GoldBtn")
            btn_marks.clicked.connect(self._enter_marks)
            btn_rcard = QPushButton("Print Result Card PDF")
            btn_rcard.clicked.connect(self._print_result_card)
            for w in (btn_new_ex, btn_marks, btn_rcard):
                b1.addWidget(w)
            b1.addStretch()
            l1.addLayout(b1)
            self.tbl_exams = QTableWidget()
            style_table(self.tbl_exams, ["Exam Code", "Title", "Course", "Batch", "Type", "Date / Time", "Max/Pass", "Status"], stretch_col=1)
            self.tbl_exams.setMaximumHeight(180)
            l1.addWidget(self.tbl_exams)
            self.tbl_results = QTableWidget()
            style_table(self.tbl_results, ["Student ID", "Student Name", "Examination", "Marks", "Percent", "Grade", "Re-Exam", "Status"], stretch_col=2)
            l1.addWidget(self.tbl_results)
            tabs.addTab(t1, "Exams & Results")

            # Tab 2: Question Bank & Live Computer-Based Test (CBT)
            t2 = QWidget()
            l2 = QVBoxLayout(t2)
            b2 = QHBoxLayout()
            btn_add_q = QPushButton("+ Add Question to Bank")
            btn_add_q.setObjectName("PrimaryBtn")
            btn_add_q.clicked.connect(self._add_question)
            btn_run_cbt = QPushButton("▶ Launch Live CBT MCQ Test")
            btn_run_cbt.setObjectName("GoldBtn")
            btn_run_cbt.clicked.connect(self._launch_cbt)
            b2.addWidget(btn_add_q)
            b2.addWidget(btn_run_cbt)
            b2.addStretch()
            l2.addLayout(b2)
            self.tbl_qbank = QTableWidget()
            style_table(self.tbl_qbank, ["Course", "Type", "Question", "Options (A/B/C/D)", "Answer", "Marks"], stretch_col=2)
            l2.addWidget(self.tbl_qbank)
            tabs.addTab(t2, "Question Bank & CBT")

            # Tab 3: Built-in Typing Speed & Accuracy Test
            t3 = QWidget()
            l3 = QVBoxLayout(t3)
            self.lbl_typ_prompt = QLabel("KaryaSetu empowers computer students with practical skills in Python, TallyPrime, MS Office, web development, and fast accurate typing.")
            self.lbl_typ_prompt.setWordWrap(True)
            self.lbl_typ_prompt.setStyleSheet("font-size: 15px; font-weight: 600; padding: 14px; background: #EBF2F0; color: #102B2A; border-radius: 10px;")
            l3.addWidget(self.lbl_typ_prompt)
            self.txt_typ_in = QPlainTextEdit()
            self.txt_typ_in.setPlaceholderText("Start typing the sentence above here... WPM and Accuracy update live!")
            self.txt_typ_in.textChanged.connect(self._on_typing_change)
            l3.addWidget(self.txt_typ_in)
            th = QHBoxLayout()
            self.lbl_typ_stats = QLabel("Speed: 0 WPM  |  Accuracy: 100%  |  Characters: 0")
            self.lbl_typ_stats.setStyleSheet("font-size: 15px; font-weight: 800; color: #16866E;")
            btn_reset_typ = QPushButton("Reset Typing Test")
            btn_reset_typ.clicked.connect(self._reset_typing)
            th.addWidget(self.lbl_typ_stats)
            th.addStretch()
            th.addWidget(btn_reset_typ)
            l3.addLayout(th)
            tabs.addTab(t3, "Typing Speed Test")

            # Tab 4: Student Progress & Performance Tracker
            t4 = QWidget()
            l4 = QVBoxLayout(t4)
            b4 = QHBoxLayout()
            btn_upd_prog = QPushButton("Update Selected Student Progress & Remarks")
            btn_upd_prog.setObjectName("PrimaryBtn")
            btn_upd_prog.clicked.connect(self._update_progress)
            b4.addWidget(btn_upd_prog)
            b4.addStretch()
            l4.addLayout(b4)
            self.tbl_prog = QTableWidget()
            style_table(self.tbl_prog, ["Student ID", "Student Name", "Course", "Completion %", "Practical", "Assignment", "Teacher Remarks", "Eligibility"], stretch_col=6)
            l4.addWidget(self.tbl_prog)
            tabs.addTab(t4, "Student Progress & Performance")

            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            exs = self.db.conn.execute("SELECT * FROM coaching_exams WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_exams.setSortingEnabled(False)
            self.tbl_exams.setRowCount(len(exs))
            for i, r in enumerate(exs):
                for c, v in enumerate([r["exam_code"], r["title"], r["course_name"], r["batch_name"], r["exam_type"], f"{r['exam_date']} {r['exam_time']}", f"{r['max_marks']:g}/{r['passing_marks']:g}"]):
                    self.tbl_exams.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_exams, i, r["id"])
                self.tbl_exams.setCellWidget(i, 7, make_status_badge(r["status"]))
            self.tbl_exams.setSortingEnabled(True)

            res = self.db.conn.execute("SELECT * FROM coaching_exam_results WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_results.setSortingEnabled(False)
            self.tbl_results.setRowCount(len(res))
            for i, r in enumerate(res):
                for c, v in enumerate([r["student_id"], r["student_name"], r["exam_title"], f"{r['marks_obtained']:g}/{r['max_marks']:g}", f"{float(r['percentage']):.1f}%", r["grade"], "Yes" if r["is_reexam"] else "No"]):
                    self.tbl_results.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_results, i, r["id"])
                self.tbl_results.setCellWidget(i, 7, make_status_badge(r["pass_status"]))
            self.tbl_results.setSortingEnabled(True)

            qs = self.db.conn.execute("SELECT * FROM coaching_question_bank WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_qbank.setSortingEnabled(False)
            self.tbl_qbank.setRowCount(len(qs))
            for i, r in enumerate(qs):
                opts = f"A:{r['option_a']} | B:{r['option_b']} | C:{r['option_c']} | D:{r['option_d']}" if r["q_type"] == "MCQ" else "-"
                for c, v in enumerate([r["course_name"], r["q_type"], r["question_text"], opts, r["correct_answer"], str(r["marks"])]):
                    self.tbl_qbank.setItem(i, c, QTableWidgetItem(v))
            self.tbl_qbank.setSortingEnabled(True)

            stus = self.db.conn.execute("SELECT * FROM coaching_students WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_prog.setSortingEnabled(False)
            self.tbl_prog.setRowCount(len(stus))
            for i, s in enumerate(stus):
                elig = "Eligible" if int(s["completion_pct"]) >= 80 else "In Progress"
                for c, v in enumerate([s["student_id"], s["full_name"], s["course_name"], f"{s['completion_pct']}%", f"{s['practical_score']:g}%", f"{s['assignment_score']:g}%", s["teacher_remarks"] or s["strengths_weaknesses"]]):
                    self.tbl_prog.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_prog, i, s["id"])
                self.tbl_prog.setCellWidget(i, 7, make_status_badge("Completed" if elig == "Eligible" else "In Progress"))
            self.tbl_prog.setSortingEnabled(True)

        def _create_exam(self) -> None:
            sid = self.main_win.store_id
            dlg = QDialog(self)
            dlg.setWindowTitle("Schedule Examination")
            dlg.setMinimumWidth(440)
            f = QFormLayout(dlg)
            t_title, t_course, t_batch = QLineEdit(), QLineEdit("Python"), QLineEdit("All Batches")
            cmb_t = QComboBox()
            cmb_t.addItems(["Theory", "Practical", "Computer-Based Test"])
            t_date, t_time = QLineEdit(today_str()), QLineEdit("10:00 AM")
            s_max, s_pass = QDoubleSpinBox(), QDoubleSpinBox()
            s_max.setRange(10, 500)
            s_max.setValue(100)
            s_pass.setRange(1, 500)
            s_pass.setValue(40)
            f.addRow("Exam Title *:", t_title)
            f.addRow("Course:", t_course)
            f.addRow("Batch:", t_batch)
            f.addRow("Exam Type:", cmb_t)
            f.addRow("Exam Date:", t_date)
            f.addRow("Time:", t_time)
            f.addRow("Max Marks:", s_max)
            f.addRow("Passing Marks:", s_pass)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_title.text().strip():
                cnt = self.db.conn.execute("SELECT COUNT(*) FROM coaching_exams WHERE store_id=?", (sid,)).fetchone()[0]
                code = f"EXM-{101 + cnt}"
                self.db.conn.execute(
                    "INSERT INTO coaching_exams (store_id, exam_code, title, course_name, batch_name, exam_type, exam_date, exam_time, max_marks, passing_marks, status, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Scheduled', ?)",
                    (sid, code, t_title.text().strip(), t_course.text().strip(), t_batch.text().strip(), cmb_t.currentText(), t_date.text().strip(), t_time.text().strip(), s_max.value(), s_pass.value(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Examination {code} scheduled.")

        def _enter_marks(self) -> None:
            sid = self.main_win.store_id
            exs = self.db.conn.execute("SELECT * FROM coaching_exams WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            stus = self.db.conn.execute("SELECT * FROM coaching_students WHERE store_id=? ORDER BY full_name", (sid,)).fetchall()
            if not exs or not stus:
                QMessageBox.information(self, "Need Data", "Create at least one exam and one student first.")
                return
            dlg = QDialog(self)
            dlg.setWindowTitle("Enter Student Examination Marks")
            dlg.setMinimumWidth(440)
            f = QFormLayout(dlg)
            cmb_e = QComboBox()
            for e in exs:
                cmb_e.addItem(f"{e['title']} (Max {e['max_marks']:g})", dict(e))
            cmb_s = QComboBox()
            for s in stus:
                cmb_s.addItem(f"{s['full_name']} ({s['student_id']})", dict(s))
            s_m = QDoubleSpinBox()
            s_m.setRange(0, 500)
            s_m.setValue(78)
            chk_re = QCheckBox("Re-Examination Entry")
            t_rem = QLineEdit("Good performance")
            f.addRow("Examination:", cmb_e)
            f.addRow("Student:", cmb_s)
            f.addRow("Marks Obtained:", s_m)
            f.addRow("", chk_re)
            f.addRow("Remarks:", t_rem)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                ex = cmb_e.currentData()
                st = cmb_s.currentData()
                marks = s_m.value()
                max_m = float(ex["max_marks"]) or 100.0
                pass_m = float(ex["passing_marks"])
                pct = (marks / max_m) * 100.0
                passed = marks >= pass_m
                grade = compute_grade(pct, passed)
                self.db.conn.execute(
                    "INSERT INTO coaching_exam_results (store_id, exam_id, exam_title, student_pk, student_id, student_name, course_name, batch_name, marks_obtained, max_marks, passing_marks, percentage, grade, pass_status, is_reexam, remarks, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (sid, ex["id"], ex["title"], st["id"], st["student_id"], st["full_name"], st["course_name"], st["batch_name"], marks, max_m, pass_m, pct, grade, "Pass" if passed else "Fail", 1 if chk_re.isChecked() else 0, t_rem.text().strip(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Saved result: {st['full_name']} — {pct:.1f}% ({grade})")

        def _print_result_card(self) -> None:
            rid = get_selected_row_id(self.tbl_results)
            if not rid:
                return
            r = dict(self.db.conn.execute("SELECT * FROM coaching_exam_results WHERE id=?", (rid,)).fetchone())
            out = EXPORTS_DIR / f"ResultCard_{r['student_id']}_{rid}.pdf"
            ok, res = CoachingDocumentEngine.generate_result_card_pdf(self.db.get_store(self.main_win.store_id), r, out)
            if ok:
                print_or_open_file(res)
                self.main_win.toast("Result card PDF opened!")

        def _add_question(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Add Question to Bank")
            dlg.setMinimumWidth(460)
            f = QFormLayout(dlg)
            t_cr = QLineEdit("Basic Computer")
            cmb_qt = QComboBox()
            cmb_qt.addItems(["MCQ", "Short Answer", "Long Answer"])
            t_q = QLineEdit()
            t_a, t_b, t_c, t_d = QLineEdit(), QLineEdit(), QLineEdit(), QLineEdit()
            t_ans = QLineEdit("A")
            s_mk = QDoubleSpinBox()
            s_mk.setValue(2.0)
            for lbl_t, w in [("Course:", t_cr), ("Question Type:", cmb_qt), ("Question *:", t_q), ("Option A:", t_a), ("Option B:", t_b), ("Option C:", t_c), ("Option D:", t_d), ("Correct Answer:", t_ans), ("Marks:", s_mk)]:
                f.addRow(lbl_t, w)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_q.text().strip():
                self.db.conn.execute(
                    "INSERT INTO coaching_question_bank (store_id, course_name, q_type, question_text, option_a, option_b, option_c, option_d, correct_answer, marks) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (self.main_win.store_id, t_cr.text().strip(), cmb_qt.currentText(), t_q.text().strip(), t_a.text().strip(), t_b.text().strip(), t_c.text().strip(), t_d.text().strip(), t_ans.text().strip().upper(), s_mk.value()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Question added to bank.")

        def _launch_cbt(self) -> None:
            qs = self.db.conn.execute("SELECT * FROM coaching_question_bank WHERE store_id=? AND q_type='MCQ' LIMIT 10", (self.main_win.store_id,)).fetchall()
            if not qs:
                QMessageBox.information(self, "No MCQ Questions", "Add MCQ questions in the Question Bank first.")
                return
            dlg = QDialog(self)
            dlg.setWindowTitle("KaryaSetu Computer-Based Test (CBT)")
            dlg.setMinimumSize(600, 500)
            l = QVBoxLayout(dlg)
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            w = QWidget()
            wl = QVBoxLayout(w)
            combos: List[Tuple[Dict[str, Any], QComboBox]] = []
            for idx, q in enumerate(qs, 1):
                qd = dict(q)
                wl.addWidget(QLabel(f"<b>Q{idx}. [{qd['course_name']}] {qd['question_text']}</b>"))
                cb = QComboBox()
                cb.addItems([f"A) {qd['option_a']}", f"B) {qd['option_b']}", f"C) {qd['option_c']}", f"D) {qd['option_d']}"])
                wl.addWidget(cb)
                combos.append((qd, cb))
            scroll.setWidget(w)
            l.addWidget(scroll)
            btn_sub = QPushButton("Submit CBT & Calculate Score")
            btn_sub.setObjectName("PrimaryBtn")
            def grade_cbt() -> None:
                got = 0.0
                tot = 0.0
                for qd, cb in combos:
                    tot += float(qd["marks"])
                    picked = cb.currentText()[0].upper()
                    if picked == str(qd["correct_answer"]).strip().upper()[:1]:
                        got += float(qd["marks"])
                pct = (got / tot * 100.0) if tot > 0 else 0.0
                QMessageBox.information(dlg, "CBT Result", f"Score: {got:g} / {tot:g}  ({pct:.1f}%)\nGrade: {compute_grade(pct, pct >= 40)}")
                dlg.accept()
            btn_sub.clicked.connect(grade_cbt)
            l.addWidget(btn_sub)
            dlg.exec()

        def _on_typing_change(self) -> None:
            typed = self.txt_typ_in.toPlainText()
            if not typed:
                self._typing_start = None
                self.lbl_typ_stats.setText("Speed: 0 WPM  |  Accuracy: 100%  |  Characters: 0")
                return
            if self._typing_start is None:
                self._typing_start = datetime.datetime.now()
            elapsed_min = max(1 / 60.0, (datetime.datetime.now() - self._typing_start).total_seconds() / 60.0)
            target = self.lbl_typ_prompt.text()
            correct = sum(1 for a, b in zip(typed, target) if a == b)
            acc = (correct / len(typed) * 100.0) if typed else 100.0
            wpm = (len(typed) / 5.0) / elapsed_min
            self.lbl_typ_stats.setText(f"Speed: {wpm:.1f} WPM  |  Accuracy: {acc:.1f}%  |  Characters: {len(typed)}/{len(target)}")

        def _reset_typing(self) -> None:
            self._typing_start = None
            self.txt_typ_in.clear()

        def _update_progress(self) -> None:
            spk = get_selected_row_id(self.tbl_prog)
            if not spk:
                return
            s = self.db.conn.execute("SELECT * FROM coaching_students WHERE id=?", (spk,)).fetchone()
            dlg = QDialog(self)
            dlg.setWindowTitle(f"Update Progress — {s['full_name']}")
            dlg.setMinimumWidth(420)
            f = QFormLayout(dlg)
            s_comp = QSpinBox()
            s_comp.setRange(0, 100)
            s_comp.setValue(int(s["completion_pct"]))
            s_prac = QDoubleSpinBox()
            s_prac.setRange(0, 100)
            s_prac.setValue(float(s["practical_score"]))
            s_ass = QDoubleSpinBox()
            s_ass.setRange(0, 100)
            s_ass.setValue(float(s["assignment_score"]))
            t_rem = QLineEdit(s["teacher_remarks"])
            t_sw = QLineEdit(s["strengths_weaknesses"])
            f.addRow("Course Completion %:", s_comp)
            f.addRow("Practical Score %:", s_prac)
            f.addRow("Assignment Score %:", s_ass)
            f.addRow("Teacher Remarks:", t_rem)
            f.addRow("Strengths / Weaknesses:", t_sw)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                new_status = "Completed" if s_comp.value() >= 100 else s["status"]
                self.db.conn.execute(
                    "UPDATE coaching_students SET completion_pct=?, practical_score=?, assignment_score=?, teacher_remarks=?, strengths_weaknesses=?, status=? WHERE id=?",
                    (s_comp.value(), s_prac.value(), s_ass.value(), t_rem.text().strip(), t_sw.text().strip(), new_status, spk),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Student progress updated.")

    # -----------------------------------------------------------------------
    # MODULE 9, 10 & 12: STUDY MATERIALS, TEACHERS & COMPUTER LAB MANAGEMENT
    # -----------------------------------------------------------------------
    class CoachingAcademicOpsPage(QWidget):
        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("Study Materials, Assignments, Teachers & Computer Lab Management")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()

            # Tab 1: Study Materials & Assignments
            t1 = QWidget()
            l1 = QVBoxLayout(t1)
            b1 = QHBoxLayout()
            btn_up_m = QPushButton("+ Upload Material / Assign Homework")
            btn_up_m.setObjectName("PrimaryBtn")
            btn_up_m.clicked.connect(self._add_material)
            btn_open_m = QPushButton("Open Selected File")
            btn_open_m.clicked.connect(self._open_material)
            b1.addWidget(btn_up_m)
            b1.addWidget(btn_open_m)
            b1.addStretch()
            l1.addLayout(b1)
            self.tbl_mat = QTableWidget()
            style_table(self.tbl_mat, ["Course", "Chapter", "Title", "Type", "Deadline", "File"], stretch_col=2)
            l1.addWidget(self.tbl_mat)
            tabs.addTab(t1, "Study Materials & Assignments")

            # Tab 2: Teachers & Staff Management
            t2 = QWidget()
            l2 = QVBoxLayout(t2)
            b2 = QHBoxLayout()
            btn_add_t = QPushButton("+ Register Teacher")
            btn_add_t.setObjectName("PrimaryBtn")
            btn_add_t.clicked.connect(self._add_teacher)
            btn_pay_t = QPushButton("Pay Teacher Salary")
            btn_pay_t.setObjectName("GoldBtn")
            btn_pay_t.clicked.connect(self._pay_teacher)
            b2.addWidget(btn_add_t)
            b2.addWidget(btn_pay_t)
            b2.addStretch()
            l2.addLayout(b2)
            self.tbl_tch = QTableWidget()
            style_table(self.tbl_tch, ["Teacher ID", "Name", "Mobile", "Qualification", "Specialization", "Assigned Courses", "Salary"], stretch_col=1)
            l2.addWidget(self.tbl_tch)
            tabs.addTab(t2, "Teachers & Faculty")

            # Tab 3: Computer Lab Management
            t3 = QWidget()
            l3 = QVBoxLayout(t3)
            b3 = QHBoxLayout()
            btn_add_pc = QPushButton("+ Register Lab PC")
            btn_add_pc.setObjectName("PrimaryBtn")
            btn_add_pc.clicked.connect(self._add_pc)
            btn_tog_pc = QPushButton("Update PC Status / Maintenance")
            btn_tog_pc.setObjectName("GoldBtn")
            btn_tog_pc.clicked.connect(self._update_pc_status)
            self.lbl_lab_stats = QLabel("Total: 0 | Working: 0 | Faulty: 0")
            self.lbl_lab_stats.setObjectName("GoldBadge")
            b3.addWidget(btn_add_pc)
            b3.addWidget(btn_tog_pc)
            b3.addStretch()
            b3.addWidget(self.lbl_lab_stats)
            l3.addLayout(b3)
            self.tbl_lab = QTableWidget()
            style_table(self.tbl_lab, ["PC ID", "Lab", "Specs", "Windows", "Installed Software", "Peripherals / Net", "Allocated Batch", "Maintenance Notes", "Status"], stretch_col=4)
            l3.addWidget(self.tbl_lab)
            tabs.addTab(t3, "Computer Lab Management")

            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            mats = self.db.conn.execute("SELECT * FROM coaching_materials WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_mat.setSortingEnabled(False)
            self.tbl_mat.setRowCount(len(mats))
            for i, r in enumerate(mats):
                for c, v in enumerate([r["course_name"], r["chapter"], r["title"], r["material_type"], r["deadline"] or "-", Path(r["file_path"]).name if r["file_path"] else "-"]):
                    self.tbl_mat.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_mat, i, r["file_path"])
            self.tbl_mat.setSortingEnabled(True)

            tchs = self.db.conn.execute("SELECT * FROM coaching_teachers WHERE store_id=? AND is_active=1 ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_tch.setSortingEnabled(False)
            self.tbl_tch.setRowCount(len(tchs))
            for i, r in enumerate(tchs):
                for c, v in enumerate([r["teacher_code"], r["name"], r["mobile"], r["qualification"], r["specialization"], r["assigned_courses"], fmt_inr(r["monthly_salary"])]):
                    self.tbl_tch.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_tch, i, r["id"])
            self.tbl_tch.setSortingEnabled(True)

            pcs = self.db.conn.execute("SELECT * FROM coaching_lab_pcs WHERE store_id=? ORDER BY id", (sid,)).fetchall()
            wk = sum(1 for p in pcs if p["status"] == "Working")
            fl = len(pcs) - wk
            self.lbl_lab_stats.setText(f"Total PCs: {len(pcs)}  |  Working: {wk}  |  Faulty/Repair: {fl}")
            self.tbl_lab.setSortingEnabled(False)
            self.tbl_lab.setRowCount(len(pcs))
            for i, p in enumerate(pcs):
                for c, v in enumerate([p["pc_code"], p["lab_name"], p["specs"], p["windows_version"], p["installed_software"], f"KB/M:{p['keyboard_mouse_status']} | Net:{p['internet_status']}", p["allocated_batch"], p["repair_notes"]]):
                    self.tbl_lab.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_lab, i, p["id"])
                self.tbl_lab.setCellWidget(i, 8, make_status_badge(p["status"]))
            self.tbl_lab.setSortingEnabled(True)

        def _add_material(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Upload Study Material / Homework")
            dlg.setMinimumWidth(440)
            f = QFormLayout(dlg)
            t_title, t_cr, t_ch, t_dl = QLineEdit(), QLineEdit("Python"), QLineEdit("Chapter 1"), QLineEdit("")
            cmb_mt = QComboBox()
            cmb_mt.addItems(["PDF Notes", "Practical File", "Presentation", "Worksheet", "Homework Assignment", "Previous Question Paper", "Sample Paper", "Typing Exercise", "Programming Exercise"])
            t_fp = QLineEdit()
            b_br = QPushButton("Browse")
            b_br.clicked.connect(lambda: t_fp.setText(QFileDialog.getOpenFileName(dlg, "Select File")[0] or t_fp.text()))
            fr = QHBoxLayout()
            fr.addWidget(t_fp)
            fr.addWidget(b_br)
            for lbl_t, w in [("Title *:", t_title), ("Course:", t_cr), ("Chapter:", t_ch), ("Type:", cmb_mt), ("Deadline (opt):", t_dl), ("File:", fr)]:
                f.addRow(lbl_t, w)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_title.text().strip():
                self.db.conn.execute(
                    "INSERT INTO coaching_materials (store_id, title, course_name, chapter, material_type, file_path, deadline, is_assignment, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (self.main_win.store_id, t_title.text().strip(), t_cr.text().strip(), t_ch.text().strip(), cmb_mt.currentText(), t_fp.text().strip(), t_dl.text().strip(), 1 if "Assignment" in cmb_mt.currentText() else 0, now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Study material saved.")

        def _open_material(self) -> None:
            fp = get_selected_row_id(self.tbl_mat)
            if fp:
                print_or_open_file(str(fp))

        def _add_teacher(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Register Teacher / Instructor")
            dlg.setMinimumWidth(440)
            f = QFormLayout(dlg)
            t_name, t_mob, t_qual, t_spec, t_crs = QLineEdit(), QLineEdit(), QLineEdit("MCA / BCA"), QLineEdit("Python & Tally"), QLineEdit("Python, MS Office")
            s_sal = QDoubleSpinBox()
            s_sal.setRange(0, 500000)
            s_sal.setValue(18000)
            for lbl_t, w in [("Teacher Name *:", t_name), ("Mobile:", t_mob), ("Qualification:", t_qual), ("Specialisation:", t_spec), ("Assigned Courses:", t_crs), ("Monthly Salary (₹):", s_sal)]:
                f.addRow(lbl_t, w)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_name.text().strip():
                cnt = self.db.conn.execute("SELECT COUNT(*) FROM coaching_teachers WHERE store_id=?", (self.main_win.store_id,)).fetchone()[0]
                code = f"TCH-{cnt + 1:02d}"
                self.db.conn.execute(
                    "INSERT INTO coaching_teachers (store_id, teacher_code, name, mobile, qualification, specialization, assigned_courses, monthly_salary, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (self.main_win.store_id, code, t_name.text().strip(), t_mob.text().strip(), t_qual.text().strip(), t_spec.text().strip(), t_crs.text().strip(), s_sal.value(), now_str()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"Teacher {code} registered.")

        def _pay_teacher(self) -> None:
            tid = get_selected_row_id(self.tbl_tch)
            if not tid:
                return
            t = self.db.conn.execute("SELECT name, monthly_salary FROM coaching_teachers WHERE id=?", (tid,)).fetchone()
            amt, ok = QInputDialog.getDouble(self, "Pay Teacher Salary", f"Pay salary to {t['name']} (₹):", float(t["monthly_salary"]), 0, 500000, 2)
            if ok and amt > 0:
                self.db.conn.execute("INSERT INTO coaching_teacher_attendance (store_id, teacher_id, teacher_name, att_date, status, salary_paid, notes) VALUES (?, ?, ?, ?, 'Salary Paid', ?, 'Monthly Salary')", (self.main_win.store_id, tid, t["name"], today_str(), amt))
                self.db.conn.execute("INSERT INTO cashbook (store_id, entry_type, category, description, amount, payment_mode, entry_date, created_at) VALUES (?, 'Expense', 'Employee Salaries', ?, ?, 'Bank Transfer', ?, ?)", (self.main_win.store_id, f"Coaching teacher salary — {t['name']}", amt, today_str(), now_str()))
                self.db.conn.commit()
                self.main_win.toast(f"Paid {fmt_inr(amt)} to {t['name']}.")

        def _add_pc(self) -> None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Register Computer Lab PC")
            dlg.setMinimumWidth(440)
            f = QFormLayout(dlg)
            t_code, t_lab, t_spec, t_win, t_sw, t_bat = QLineEdit(f"LAB1-PC{random.randint(10,99)}"), QLineEdit("Main Lab-1"), QLineEdit("Core i5, 8GB RAM, 256GB SSD"), QLineEdit("Windows 11 Pro"), QLineEdit("MS Office, TallyPrime, Python, VS Code"), QLineEdit("Morning Batch")
            for lbl_t, w in [("PC ID *:", t_code), ("Lab Name:", t_lab), ("Specs:", t_spec), ("Windows Version:", t_win), ("Installed Software:", t_sw), ("Allocated Batch:", t_bat)]:
                f.addRow(lbl_t, w)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted and t_code.text().strip():
                self.db.conn.execute(
                    "INSERT INTO coaching_lab_pcs (store_id, pc_code, lab_name, status, specs, windows_version, installed_software, last_maintenance, repair_notes, allocated_batch) VALUES (?, ?, ?, 'Working', ?, ?, ?, ?, 'Healthy', ?)",
                    (self.main_win.store_id, t_code.text().strip(), t_lab.text().strip(), t_spec.text().strip(), t_win.text().strip(), t_sw.text().strip(), today_str(), t_bat.text().strip()),
                )
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast("Lab computer registered.")

        def _update_pc_status(self) -> None:
            pcid = get_selected_row_id(self.tbl_lab)
            if not pcid:
                return
            st, ok = QInputDialog.getItem(self, "Lab PC Status", "Select PC Status:", ["Working", "Faulty", "Under Repair"], 0, False)
            if not ok:
                return
            note, ok2 = QInputDialog.getText(self, "Maintenance / Repair Log", "Enter maintenance or software update note:")
            if ok2:
                self.db.conn.execute("UPDATE coaching_lab_pcs SET status=?, last_maintenance=?, repair_notes=? WHERE id=?", (st, today_str(), note.strip(), pcid))
                self.db.conn.commit()
                self.refresh_data()
                self.main_win.toast(f"PC status updated to {st}.")

    # -----------------------------------------------------------------------
    # MODULE 11, 14, 15 & 16: CERTIFICATES (QR), PORTALS & 14 COACHING REPORTS
    # -----------------------------------------------------------------------
    class CoachingCertsReportsPage(QWidget):
        COACHING_REPORTS = [
            "Daily & Monthly Admission Report",
            "Course-Wise Student Report",
            "Batch-Wise Student Report",
            "Student Attendance Report",
            "Fee Collection Report",
            "Outstanding Pending Fees Report",
            "Examination Result Report",
            "Teacher Performance & Salary Report",
            "Course Completion & Dropout Report",
            "Scholarship & Discount Report",
            "Monthly & Annual Coaching Income Report",
        ]

        def __init__(self, main_win: Any) -> None:
            super().__init__()
            self.main_win = main_win
            self.db: DatabaseManager = main_win.db
            self._r_headers: List[str] = []
            self._r_rows: List[List[Any]] = []
            self._build_ui()

        def _build_ui(self) -> None:
            lay = QVBoxLayout(self)
            lay.setContentsMargins(20, 16, 20, 16)
            lay.setSpacing(12)
            lbl = QLabel("QR Certificates, Verification, Student/Parent Portal & Coaching Reports")
            lbl.setObjectName("SectionTitle")
            lay.addWidget(lbl)

            tabs = QTabWidget()

            # Tab 1: Certificates & QR Verification
            t1 = QWidget()
            l1 = QVBoxLayout(t1)
            b1 = QHBoxLayout()
            btn_issue = QPushButton("+ Issue Course Certificate (PDF + QR)")
            btn_issue.setObjectName("PrimaryBtn")
            btn_issue.clicked.connect(self._issue_cert)
            btn_dup = QPushButton("Generate Duplicate Copy")
            btn_dup.clicked.connect(lambda: self._reprint_cert(duplicate=True))
            btn_reprint = QPushButton("Open Certificate PDF")
            btn_reprint.setObjectName("GoldBtn")
            btn_reprint.clicked.connect(lambda: self._reprint_cert(duplicate=False))
            btn_ver = QPushButton("Verify Certificate No.")
            btn_ver.clicked.connect(self._verify_cert)
            for w in (btn_issue, btn_reprint, btn_dup, btn_ver):
                b1.addWidget(w)
            b1.addStretch()
            l1.addLayout(b1)
            self.tbl_certs = QTableWidget()
            style_table(self.tbl_certs, ["Certificate No", "Student ID", "Student Name", "Course", "Completion Date", "Marks", "Grade", "Template"], stretch_col=2)
            l1.addWidget(self.tbl_certs)
            tabs.addTab(t1, "Certificates & QR Verification")

            # Tab 2: Student / Parent Portal Lookup & WhatsApp Alerts
            t2 = QWidget()
            l2 = QVBoxLayout(t2)
            p_row = QHBoxLayout()
            self.txt_portal_q = QLineEdit()
            self.txt_portal_q.setPlaceholderText("Enter Student ID (e.g. STU-2026-1001) or Mobile Number for Student / Parent Portal view...")
            btn_look = QPushButton("View Student / Parent Portal")
            btn_look.setObjectName("PrimaryBtn")
            btn_look.clicked.connect(self._portal_lookup)
            p_row.addWidget(self.txt_portal_q, 2)
            p_row.addWidget(btn_look)
            l2.addLayout(p_row)
            self.txt_portal_out = QPlainTextEdit()
            self.txt_portal_out.setReadOnly(True)
            l2.addWidget(self.txt_portal_out)
            tabs.addTab(t2, "Student & Parent Portal")

            # Tab 3: All Coaching Reports (PDF & Excel Export)
            t3 = QWidget()
            l3 = QVBoxLayout(t3)
            rbar = QHBoxLayout()
            self.cmb_crep = QComboBox()
            self.cmb_crep.addItems(self.COACHING_REPORTS)
            self.cmb_crep.currentIndexChanged.connect(self._load_report)
            btn_rpdf = QPushButton("Export PDF")
            btn_rpdf.setObjectName("PrimaryBtn")
            btn_rpdf.clicked.connect(self._exp_pdf)
            btn_rxl = QPushButton("Export Excel (.xlsx)")
            btn_rxl.setObjectName("GoldBtn")
            btn_rxl.clicked.connect(self._exp_excel)
            rbar.addWidget(self.cmb_crep, 2)
            rbar.addWidget(btn_rpdf)
            rbar.addWidget(btn_rxl)
            l3.addLayout(rbar)
            self.tbl_crep = QTableWidget()
            l3.addWidget(self.tbl_crep)
            tabs.addTab(t3, "Coaching Reports & Analytics")

            lay.addWidget(tabs)

        def refresh_data(self) -> None:
            sid = self.main_win.store_id
            certs = self.db.conn.execute("SELECT * FROM coaching_certificates WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()
            self.tbl_certs.setSortingEnabled(False)
            self.tbl_certs.setRowCount(len(certs))
            for i, r in enumerate(certs):
                for c, v in enumerate([r["cert_no"], r["student_id"], r["student_name"], r["course_name"], r["completion_date"], r["exam_marks"], r["grade"], r["template_name"]]):
                    self.tbl_certs.setItem(i, c, QTableWidgetItem(v))
                set_row_id(self.tbl_certs, i, r["id"])
            self.tbl_certs.setSortingEnabled(True)
            self._load_report()

        def _issue_cert(self) -> None:
            sid = self.main_win.store_id
            stus = self.db.conn.execute("SELECT * FROM coaching_students WHERE store_id=? ORDER BY full_name", (sid,)).fetchall()
            if not stus:
                return
            dlg = QDialog(self)
            dlg.setWindowTitle("Issue QR-Verified Course Certificate")
            dlg.setMinimumWidth(450)
            f = QFormLayout(dlg)
            cmb_s = QComboBox()
            for s in stus:
                cmb_s.addItem(f"{s['full_name']} ({s['student_id']} — {s['course_name']})", dict(s))
            t_marks = QLineEdit("90/100 (90%)")
            cmb_gr = QComboBox()
            cmb_gr.addItems(["A+", "A", "B+", "B", "C"])
            cmb_tpl = QComboBox()
            cmb_tpl.addItems(["Classic Forest & Gold", "Modern Emerald Border", "Royal Academic Blue"])
            t_cdate = QLineEdit(today_str())
            for lbl_t, w in [("Student:", cmb_s), ("Exam Marks:", t_marks), ("Grade:", cmb_gr), ("Design Template:", cmb_tpl), ("Completion Date:", t_cdate)]:
                f.addRow(lbl_t, w)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                st = cmb_s.currentData()
                cnt = self.db.conn.execute("SELECT COUNT(*) FROM coaching_certificates WHERE store_id=?", (sid,)).fetchone()[0]
                cno = f"CERT-{datetime.date.today().year}-{1001 + cnt}"
                cur = self.db.conn.execute(
                    "INSERT INTO coaching_certificates (store_id, cert_no, student_pk, student_id, student_name, course_name, course_duration, completion_date, exam_marks, grade, template_name, issued_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (sid, cno, st["id"], st["student_id"], st["full_name"], st["course_name"], st["course_duration"], t_cdate.text().strip(), t_marks.text().strip(), cmb_gr.currentText(), cmb_tpl.currentText(), now_str()),
                )
                self.db.conn.execute("UPDATE coaching_students SET status='Completed', completion_pct=100 WHERE id=?", (st["id"],))
                self.db.conn.commit()
                cert_row = dict(self.db.conn.execute("SELECT * FROM coaching_certificates WHERE id=?", (int(cur.lastrowid),)).fetchone())
                out = EXPORTS_DIR / f"Certificate_{cno}.pdf"
                ok, res = CoachingDocumentEngine.generate_certificate_pdf(self.db.get_store(sid), cert_row, out)
                self.refresh_data()
                if ok:
                    print_or_open_file(res)
                    self.main_win.toast(f"Issued Certificate {cno}!")

        def _reprint_cert(self, duplicate: bool = False) -> None:
            cid = get_selected_row_id(self.tbl_certs)
            if not cid:
                return
            cert = dict(self.db.conn.execute("SELECT * FROM coaching_certificates WHERE id=?", (cid,)).fetchone())
            cert["is_duplicate"] = 1 if duplicate else 0
            out = EXPORTS_DIR / f"Certificate_{cert['cert_no']}{'_DUP' if duplicate else ''}.pdf"
            ok, res = CoachingDocumentEngine.generate_certificate_pdf(self.db.get_store(self.main_win.store_id), cert, out)
            if ok:
                print_or_open_file(res)

        def _verify_cert(self) -> None:
            cno, ok = QInputDialog.getText(self, "Verify Certificate", "Enter Certificate No (e.g. CERT-2026-1001):")
            if not ok or not cno.strip():
                return
            r = self.db.conn.execute("SELECT * FROM coaching_certificates WHERE store_id=? AND UPPER(cert_no)=UPPER(?)", (self.main_win.store_id, cno.strip())).fetchone()
            if r:
                QMessageBox.information(self, "Certificate Verified ✓", f"VALID CERTIFICATE\n\nCertificate No: {r['cert_no']}\nStudent: {r['student_name']} ({r['student_id']})\nCourse: {r['course_name']}\nGrade: {r['grade']} ({r['exam_marks']})\nCompleted: {r['completion_date']}")
            else:
                QMessageBox.warning(self, "Not Found", f"No valid certificate found for '{cno}'.")

        def _portal_lookup(self) -> None:
            q = self.txt_portal_q.text().strip()
            if not q:
                return
            sid = self.main_win.store_id
            s = self.db.conn.execute("SELECT * FROM coaching_students WHERE store_id=? AND (UPPER(student_id)=UPPER(?) OR mobile LIKE ? OR full_name LIKE ?)", (sid, q, f"%{q}%", f"%{q}%")).fetchone()
            if not s:
                self.txt_portal_out.setPlainText("No student found matching that Student ID, Name, or Mobile.")
                return
            tot_a = self.db.conn.execute("SELECT COUNT(*) FROM coaching_attendance WHERE store_id=? AND student_pk=?", (sid, s["id"])).fetchone()[0]
            pr_a = self.db.conn.execute("SELECT COUNT(*) FROM coaching_attendance WHERE store_id=? AND student_pk=? AND status IN ('Present','Late')", (sid, s["id"])).fetchone()[0]
            ex_rows = self.db.conn.execute("SELECT exam_title, marks_obtained, max_marks, grade, pass_status FROM coaching_exam_results WHERE store_id=? AND student_pk=?", (sid, s["id"])).fetchall()
            c_rows = self.db.conn.execute("SELECT cert_no, course_name, grade, completion_date FROM coaching_certificates WHERE store_id=? AND student_pk=?", (sid, s["id"])).fetchall()
            lines = [
                f"=== STUDENT / PARENT PORTAL — {s['full_name']} ({s['student_id']}) ===",
                f"Course: {s['course_name']} ({s['course_duration']}) | Batch: {s['batch_name']} | Status: {s['status']}",
                f"Attendance: {pr_a}/{tot_a} classes ({(pr_a/tot_a*100) if tot_a else 0:.1f}%) | Progress: {s['completion_pct']}%",
                f"Fees Paid: {fmt_inr(s['advance_paid'])} | Pending Balance: {fmt_inr(s['remaining_fees'])}",
                f"Teacher Remarks: {s['teacher_remarks'] or 'N/A'}\n",
                "--- Examination Results ---",
            ]
            for x in ex_rows:
                lines.append(f"  {x['exam_title']}: {x['marks_obtained']}/{x['max_marks']} | Grade {x['grade']} ({x['pass_status']})")
            lines.append("\n--- Issued Certificates ---")
            for x in c_rows:
                lines.append(f"  {x['cert_no']} — {x['course_name']} (Grade {x['grade']}, {x['completion_date']})")
            self.txt_portal_out.setPlainText("\n".join(lines))

        def _load_report(self) -> None:
            sid = self.main_win.store_id
            rt = self.cmb_crep.currentText()
            c = self.db.conn
            headers: List[str] = []
            rows: List[List[Any]] = []
            if rt == "Daily & Monthly Admission Report":
                headers = ["Student ID", "Name", "Mobile", "Course", "Batch", "Adm Date", "Total Payable", "Status"]
                rows = [[r["student_id"], r["full_name"], r["mobile"], r["course_name"], r["batch_name"], r["admission_date"], fmt_inr(r["total_payable"]), r["status"]] for r in c.execute("SELECT * FROM coaching_students WHERE store_id=? ORDER BY admission_date DESC", (sid,)).fetchall()]
            elif rt == "Course-Wise Student Report":
                headers = ["Course Name", "Total Students", "Active", "Completed", "Pending Fees"]
                rows = [[r[0], r[1], r[2], r[3], fmt_inr(r[4])] for r in c.execute("SELECT course_name, COUNT(*), SUM(CASE WHEN status='Active' THEN 1 ELSE 0 END), SUM(CASE WHEN status='Completed' THEN 1 ELSE 0 END), COALESCE(SUM(remaining_fees),0) FROM coaching_students WHERE store_id=? GROUP BY course_name", (sid,)).fetchall()]
            elif rt == "Batch-Wise Student Report":
                headers = ["Batch Name", "Students", "Pending Fees"]
                rows = [[r[0], r[1], fmt_inr(r[2])] for r in c.execute("SELECT batch_name, COUNT(*), COALESCE(SUM(remaining_fees),0) FROM coaching_students WHERE store_id=? GROUP BY batch_name", (sid,)).fetchall()]
            elif rt == "Student Attendance Report":
                headers = ["Date", "Student ID", "Student Name", "Batch", "Status", "QR"]
                rows = [[r["att_date"], r["student_id"], r["student_name"], r["batch_name"], r["status"], "Yes" if r["via_qr"] else "No"] for r in c.execute("SELECT * FROM coaching_attendance WHERE store_id=? ORDER BY att_date DESC LIMIT 200", (sid,)).fetchall()]
            elif rt == "Fee Collection Report":
                headers = ["Receipt No", "Date", "Student ID", "Student Name", "Fee Type", "Mode", "Amount"]
                rows = [[r["receipt_no"], r["created_at"][:10], r["student_id"], r["student_name"], r["fee_type"], r["payment_mode"], fmt_inr(r["amount"])] for r in c.execute("SELECT * FROM coaching_fee_payments WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()]
            elif rt == "Outstanding Pending Fees Report":
                headers = ["Student ID", "Name", "Mobile", "Course", "Total Payable", "Paid", "Pending Balance"]
                rows = [[r["student_id"], r["full_name"], r["mobile"], r["course_name"], fmt_inr(r["total_payable"]), fmt_inr(r["advance_paid"]), fmt_inr(r["remaining_fees"])] for r in c.execute("SELECT * FROM coaching_students WHERE store_id=? AND remaining_fees > 0 ORDER BY remaining_fees DESC", (sid,)).fetchall()]
            elif rt == "Examination Result Report":
                headers = ["Student ID", "Name", "Exam", "Marks", "Percent", "Grade", "Result"]
                rows = [[r["student_id"], r["student_name"], r["exam_title"], f"{r['marks_obtained']}/{r['max_marks']}", f"{float(r['percentage']):.1f}%", r["grade"], r["pass_status"]] for r in c.execute("SELECT * FROM coaching_exam_results WHERE store_id=? ORDER BY id DESC", (sid,)).fetchall()]
            elif rt == "Teacher Performance & Salary Report":
                headers = ["Teacher ID", "Name", "Qualification", "Specialization", "Courses", "Monthly Salary"]
                rows = [[r["teacher_code"], r["name"], r["qualification"], r["specialization"], r["assigned_courses"], fmt_inr(r["monthly_salary"])] for r in c.execute("SELECT * FROM coaching_teachers WHERE store_id=?", (sid,)).fetchall()]
            elif rt == "Course Completion & Dropout Report":
                headers = ["Student ID", "Name", "Course", "Progress %", "Status"]
                rows = [[r["student_id"], r["full_name"], r["course_name"], f"{r['completion_pct']}%", r["status"]] for r in c.execute("SELECT * FROM coaching_students WHERE store_id=? AND status IN ('Completed','Dropped')", (sid,)).fetchall()]
            elif rt == "Scholarship & Discount Report":
                headers = ["Student ID", "Name", "Course", "Discount", "Scholarship"]
                rows = [[r["student_id"], r["full_name"], r["course_name"], fmt_inr(r["discount"]), fmt_inr(r["scholarship"])] for r in c.execute("SELECT * FROM coaching_students WHERE store_id=? AND (discount > 0 OR scholarship > 0)", (sid,)).fetchall()]
            else:
                headers = ["Month (YYYY-MM)", "Total Coaching Fees Collected"]
                rows = [[r[0], fmt_inr(r[1])] for r in c.execute("SELECT substr(created_at,1,7) AS ym, COALESCE(SUM(amount),0) FROM coaching_fee_payments WHERE store_id=? AND fee_type!='Refund' GROUP BY ym ORDER BY ym DESC", (sid,)).fetchall()]

            self._r_headers = headers
            self._r_rows = rows
            style_table(self.tbl_crep, headers, stretch_col=1 if len(headers) > 2 else 0)
            self.tbl_crep.setSortingEnabled(False)
            self.tbl_crep.setRowCount(len(rows))
            for ri, row in enumerate(rows):
                for ci, val in enumerate(row):
                    self.tbl_crep.setItem(ri, ci, QTableWidgetItem(str(val)))
            self.tbl_crep.setSortingEnabled(True)

        def _exp_pdf(self) -> None:
            rt = self.cmb_crep.currentText()
            safe = re.sub(r"[^A-Za-z0-9]+", "_", rt).strip("_")
            out = EXPORTS_DIR / f"Coaching_{safe}_{today_str()}.pdf"
            ok, res = DocumentEngine.export_table_to_pdf(rt, self._r_headers, self._r_rows, out)
            if ok:
                print_or_open_file(res)
                self.main_win.toast(f"PDF exported: {out.name}")

        def _exp_excel(self) -> None:
            rt = self.cmb_crep.currentText()
            safe = re.sub(r"[^A-Za-z0-9]+", "_", rt).strip("_")
            out = EXPORTS_DIR / f"Coaching_{safe}_{today_str()}.xlsx"
            ok, res = DocumentEngine.export_table_to_excel(rt, self._r_headers, self._r_rows, out)
            if ok:
                QMessageBox.information(self, "Excel Exported", f"Coaching report saved to:\n{res}")


    # =======================================================================
    # MAIN APPLICATION WINDOW (Collapsible Sidebar, Topbar, Smart Search)
    # =======================================================================
    class MainWindow(QMainWindow):
        logout_requested = Signal()

        def __init__(self, db: DatabaseManager, store: Dict[str, Any]) -> None:
            super().__init__()
            self.db = db
            self.store = store
            self.store_id = int(store["id"])
            self.prefs = load_prefs()
            self.dark_mode = bool(self.prefs.get("dark_mode", False))
            self.sidebar_collapsed = False
            self.nav_buttons: Dict[str, QPushButton] = {}
            self.pages: Dict[str, QWidget] = {}

            self.setWindowTitle(f"{APP_NAME} — {store['store_name']}")
            self.setMinimumSize(1240, 760)
            self._build_ui()
            self._setup_shortcuts()
            self.apply_theme()
            self.navigate_to("Dashboard")
            self.toast_banner = ToastBanner(self)

        def _build_ui(self) -> None:
            central = QWidget()
            self.setCentralWidget(central)
            root = QHBoxLayout(central)
            root.setContentsMargins(0, 0, 0, 0)
            root.setSpacing(0)

            # COLLAPSIBLE SIDEBAR (#102B2A Deep Forest Green)
            self.sidebar = QFrame()
            self.sidebar.setObjectName("Sidebar")
            self.sidebar.setFixedWidth(248)
            sl = QVBoxLayout(self.sidebar)
            sl.setContentsMargins(12, 16, 12, 14)
            sl.setSpacing(6)

            brand_row = QHBoxLayout()
            self.lbl_brand = QLabel(APP_NAME)
            self.lbl_brand.setStyleSheet("color: #FFFFFF; font-size: 20px; font-weight: 800; letter-spacing: 1px;")
            self.btn_collapse = QPushButton("☰")
            self.btn_collapse.setFixedSize(34, 34)
            self.btn_collapse.setStyleSheet("background: #183D3B; color: #D7AE62; border: none; border-radius: 8px; font-size: 16px;")
            self.btn_collapse.clicked.connect(self._toggle_sidebar)
            brand_row.addWidget(self.lbl_brand)
            brand_row.addStretch()
            brand_row.addWidget(self.btn_collapse)
            sl.addLayout(brand_row)

            self.lbl_store_pill = QLabel("")
            self.lbl_store_pill.setStyleSheet("color: #D7AE62; font-size: 11px; font-weight: 600; padding-bottom: 6px;")
            self.lbl_store_pill.setWordWrap(True)
            sl.addWidget(self.lbl_store_pill)

            nav_scroll = QScrollArea()
            nav_scroll.setWidgetResizable(True)
            nav_scroll.setFrameShape(QFrame.Shape.NoFrame)
            nav_scroll.setStyleSheet("background: transparent;")
            nav_w = QWidget()
            nav_w.setStyleSheet("background: transparent;")
            nav_l = QVBoxLayout(nav_w)
            nav_l.setContentsMargins(0, 4, 0, 4)
            nav_l.setSpacing(4)

            nav_items = [
                ("Dashboard", "📊  Dashboard"),
                ("Billing & POS", "🧾  Billing & POS"),
                ("Inventory", "💻  Inventory & Custom PC"),
                ("Computer Repairs", "🔧  Computer & Laptop Repairs"),
                ("Printer Service", "🖨️  Printer Repair & Service"),
                ("Online Services", "🌐  Online Digital Services"),
                ("Printing & Photocopy", "📄  Printing & Photocopy"),
                ("Customers", "👥  Customers (CRM & Khata)"),
                ("Purchases & Suppliers", "🚚  Purchases & Suppliers"),
                ("Cashbook & Finance", "💰  Expenses & Cashbook"),
                ("Employees", "🧑‍🔧  Employees & Technicians"),
                ("Appointments", "📅  Appointments"),
                ("Offers & AMC", "🎁  Offers, AMC & Warranty"),
                ("Reports", "📈  Reports & Analytics"),
                ("Notifications", "🔔  Notification Centre"),
                ("Premium Tools", "🛠️  PDF, Photo & QR Tools"),
                ("Coaching Dashboard", "🎓  Coaching Dashboard"),
                ("Coaching Admissions", "📝  Student Admissions & IDs"),
                ("Coaching Courses", "📚  Courses, Batches & Timetable"),
                ("Coaching Attendance", "✅  Attendance & QR Scan"),
                ("Coaching Fees", "💳  Coaching Fees & Ledger"),
                ("Coaching Exams", "🧪  Exams, CBT & Typing Test"),
                ("Coaching Ops & Lab", "🖥️  Materials, Teachers & Lab"),
                ("Coaching Certs & Reports", "🏆  Certificates & Reports"),
                ("Settings", "⚙️  Settings & Backup"),
            ]
            for key, text in nav_items:
                btn = QPushButton(text)
                btn.setObjectName("SidebarBtn")
                btn.setProperty("full_label", text)
                btn.setProperty("short_label", text.split()[0])
                btn.setCursor(QCursor(Qt.CursorShape.PointingHandCursor))
                btn.clicked.connect(lambda _c=False, k=key: self.navigate_to(k))
                nav_l.addWidget(btn)
                self.nav_buttons[key] = btn
            nav_l.addStretch()
            nav_scroll.setWidget(nav_w)
            sl.addWidget(nav_scroll, 1)

            btn_logout = QPushButton("⎋  Logout / Switch Store")
            btn_logout.setStyleSheet("background: #1B3E3C; color: #FCA5A5; border: none; border-radius: 8px; padding: 10px; font-weight: 700;")
            btn_logout.clicked.connect(self._logout)
            sl.addWidget(btn_logout)
            root.addWidget(self.sidebar)

            # RIGHT CONTENT AREA (TopBar + Stacked Pages)
            right = QWidget()
            rl = QVBoxLayout(right)
            rl.setContentsMargins(0, 0, 0, 0)
            rl.setSpacing(0)

            topbar = QFrame()
            topbar.setObjectName("TopBar")
            topbar.setFixedHeight(60)
            tl = QHBoxLayout(topbar)
            tl.setContentsMargins(18, 8, 18, 8)
            tl.setSpacing(10)

            self.txt_global_search = QLineEdit()
            self.txt_global_search.setPlaceholderText("Smart Search across Products, Customers, Repairs & Invoices... (Enter)")
            self.txt_global_search.setMinimumHeight(38)
            self.txt_global_search.returnPressed.connect(self._run_global_search)
            tl.addWidget(self.txt_global_search, 2)

            btn_cmd = QPushButton("⌘ Command (Ctrl+K)")
            btn_cmd.clicked.connect(self._open_command_centre)
            self.btn_alerts = QPushButton("🔔 Alerts (0)")
            self.btn_alerts.clicked.connect(lambda: self.navigate_to("Notifications"))
            self.btn_theme = QPushButton("🌙 Dark")
            self.btn_theme.clicked.connect(self.toggle_theme)
            btn_fs = QPushButton("⛶ F11")
            btn_fs.clicked.connect(self._toggle_fullscreen)

            for b in (btn_cmd, self.btn_alerts, self.btn_theme, btn_fs):
                b.setMinimumHeight(36)
                tl.addWidget(b)
            rl.addWidget(topbar)

            # Page Stack
            self.stack = QStackedWidget()
            self.pages["Dashboard"] = DashboardPage(self)
            self.pages["Billing & POS"] = BillingPOSPage(self)
            self.pages["Inventory"] = InventoryPage(self)
            self.pages["Computer Repairs"] = RepairWorkshopPage(self, "Computer/Laptop")
            self.pages["Printer Service"] = RepairWorkshopPage(self, "Printer Service")
            self.pages["Online Services"] = OnlineServicesPage(self)
            self.pages["Printing & Photocopy"] = PrintingPage(self)
            self.pages["Customers"] = CustomersPage(self)
            self.pages["Purchases & Suppliers"] = PurchasesSuppliersPage(self)
            self.pages["Cashbook & Finance"] = CashbookPage(self)
            self.pages["Employees"] = EmployeesPage(self)
            self.pages["Appointments"] = AppointmentsPage(self)
            self.pages["Offers & AMC"] = OffersAMCPage(self)
            self.pages["Reports"] = ReportsPage(self)
            self.pages["Notifications"] = NotificationsPage(self)
            self.pages["Premium Tools"] = PremiumToolsPage(self)
            self.pages["Coaching Dashboard"] = CoachingDashboardPage(self)
            self.pages["Coaching Admissions"] = CoachingAdmissionsPage(self)
            self.pages["Coaching Courses"] = CoachingCoursesBatchesPage(self)
            self.pages["Coaching Attendance"] = CoachingAttendancePage(self)
            self.pages["Coaching Fees"] = CoachingFeesPage(self)
            self.pages["Coaching Exams"] = CoachingExamsPage(self)
            self.pages["Coaching Ops & Lab"] = CoachingAcademicOpsPage(self)
            self.pages["Coaching Certs & Reports"] = CoachingCertsReportsPage(self)
            self.pages["Settings"] = SettingsPage(self)

            for page in self.pages.values():
                self.stack.addWidget(page)
            rl.addWidget(self.stack, 1)
            root.addWidget(right, 1)

            self.update_store_header()

        def _setup_shortcuts(self) -> None:
            QShortcut(QKeySequence("Ctrl+K"), self, activated=self._open_command_centre)
            QShortcut(QKeySequence("F11"), self, activated=self._toggle_fullscreen)
            QShortcut(QKeySequence("F5"), self, activated=self.refresh_current_page)
            QShortcut(QKeySequence("Ctrl+B"), self, activated=lambda: self.navigate_to("Billing & POS"))
            QShortcut(QKeySequence("Ctrl+R"), self, activated=lambda: self.navigate_to("Computer Repairs"))

        def update_store_header(self) -> None:
            self.setWindowTitle(f"{APP_NAME} — {self.store.get('store_name', APP_NAME)}")
            self.lbl_store_pill.setText(f"{self.store.get('store_name', '')}\n@{self.store.get('username', '')}")

        def update_alert_badge(self, count: int) -> None:
            self.btn_alerts.setText(f"🔔 Alerts ({count})")

        def toast(self, message: str) -> None:
            if hasattr(self, "toast_banner"):
                self.toast_banner.show_toast(message)

        def navigate_to(self, key: str) -> None:
            if key not in self.pages:
                return
            self.stack.setCurrentWidget(self.pages[key])
            for k, btn in self.nav_buttons.items():
                btn.setProperty("active", "true" if k == key else "false")
                btn.style().unpolish(btn)
                btn.style().polish(btn)
            page = self.pages[key]
            if hasattr(page, "refresh_data"):
                page.refresh_data()
            alerts = self.db.generate_live_alerts(self.store_id)
            self.update_alert_badge(len(alerts))

        def refresh_current_page(self) -> None:
            w = self.stack.currentWidget()
            if w and hasattr(w, "refresh_data"):
                w.refresh_data()
                self.toast("Refreshed current view.")

        def send_custom_item_to_pos(
            self,
            name: str,
            price: float,
            gst_pct: float = 18.0,
            item_type: str = "Service",
            customer_name: str = "",
            customer_mobile: str = "",
        ) -> None:
            pos: BillingPOSPage = self.pages["Billing & POS"]  # type: ignore[assignment]
            self.navigate_to("Billing & POS")
            pos.add_item_to_cart(name, item_type, 1, price, gst_pct, None, customer_name, customer_mobile)
            self.toast(f"Added '{name}' to POS cart.")

        def _toggle_sidebar(self) -> None:
            self.sidebar_collapsed = not self.sidebar_collapsed
            self.sidebar.setFixedWidth(74 if self.sidebar_collapsed else 248)
            self.lbl_brand.setVisible(not self.sidebar_collapsed)
            self.lbl_store_pill.setVisible(not self.sidebar_collapsed)
            for btn in self.nav_buttons.values():
                btn.setText(btn.property("short_label") if self.sidebar_collapsed else btn.property("full_label"))

        def toggle_theme(self) -> None:
            self.dark_mode = not self.dark_mode
            self.prefs["dark_mode"] = self.dark_mode
            save_prefs(self.prefs)
            self.apply_theme()
            self.refresh_current_page()

        def apply_theme(self) -> None:
            app = QApplication.instance()
            if app:
                app.setStyleSheet(build_stylesheet(self.dark_mode))
            self.btn_theme.setText("☀️ Light" if self.dark_mode else "🌙 Dark")

        def _toggle_fullscreen(self) -> None:
            if self.isFullScreen():
                self.showNormal()
            else:
                self.showFullScreen()

        def _run_global_search(self) -> None:
            q = self.txt_global_search.text().strip()
            if not q:
                return
            results = self.db.global_search(self.store_id, q)
            if not results:
                QMessageBox.information(self, "Smart Search", f"No matching records found for '{q}'.")
                return
            dlg = QDialog(self)
            dlg.setWindowTitle(f"Smart Search Results — '{q}'")
            dlg.setMinimumSize(560, 380)
            l = QVBoxLayout(dlg)
            lw = QListWidget()
            for r in results:
                item = QListWidgetItem(f"[{r['module']}]  {r['title']}  —  {r['detail']}")
                item.setData(Qt.ItemDataRole.UserRole, r["module"])
                lw.addItem(item)
            lw.itemActivated.connect(lambda it: (self.navigate_to(it.data(Qt.ItemDataRole.UserRole)), dlg.accept()))
            l.addWidget(QLabel("Double-click any result to open its module:"))
            l.addWidget(lw)
            dlg.exec()

        def _open_command_centre(self) -> None:
            cmds = [(k, f"Open {k} module", (lambda key=k: self.navigate_to(key))) for k in self.pages.keys()]
            cmds.append(("Toggle Theme", "Switch Light / Dark interface", self.toggle_theme))
            cmds.append(("Toggle Full-Screen", "Enter or exit full-screen mode", self._toggle_fullscreen))
            dlg = CommandCentreDialog(cmds, self)
            dlg.exec()

        def _logout(self) -> None:
            if QMessageBox.question(self, "Logout", "Sign out and return to the KaryaSetu Login Screen?") == QMessageBox.StandardButton.Yes:
                self.db.log_audit(self.store_id, self.store["username"], "User Logout", "Returned to Login Screen")
                self.db.conn.commit()
                self.close()
                self.logout_requested.emit()

    # =======================================================================
    # APPLICATION LIFECYCLE CONTROLLER (Splash 30s -> Login -> MainWindow)
    # =======================================================================
    class KaryaSetuApp:
        def __init__(self) -> None:
            self.db = DatabaseManager()
            self.splash: Optional[SplashScreen] = None
            self.auth_win: Optional[AuthWindow] = None
            self.main_win: Optional[MainWindow] = None

        def start(self) -> None:
            self.splash = SplashScreen()
            self.splash.finished.connect(self.show_auth)
            self.splash.start()

        def show_auth(self) -> None:
            self.auth_win = AuthWindow(self.db)
            self.auth_win.login_successful.connect(self.show_main)
            self.auth_win.show()

        def show_main(self, store: Dict[str, Any]) -> None:
            if self.auth_win:
                self.auth_win.close()
            self.main_win = MainWindow(self.db, store)
            self.main_win.logout_requested.connect(self.show_auth)
            self.main_win.showMaximized()


# ===========================================================================
# ENTRYPOINT
# ===========================================================================
def main() -> int:
    if not PYSIDE6_AVAILABLE:
        print("ERROR: PySide6 is required to run the KaryaSetu desktop interface.")
        print("Install dependencies with:")
        print("    pip install PySide6 reportlab openpyxl pillow matplotlib pypdf")
        return 1

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName("KaryaSetu Systems")
    prefs = load_prefs()
    app.setStyleSheet(build_stylesheet(bool(prefs.get("dark_mode", False))))

    controller = KaryaSetuApp()
    controller.start()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())