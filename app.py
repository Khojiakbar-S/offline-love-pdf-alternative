"""
OfflinePDF Studio — 100% Offline Desktop PDF & Image Toolkit
============================================================
A lightweight, fast, standalone Windows desktop application inspired by iLovePDF.
Runs 100% locally with zero internet requests and zero external CLI dependencies.

Core Dependencies:
    pip install PySide6 PyMuPDF Pillow pyinstaller

Optional offline enhancements (auto-detected if installed):
    pip install pywin32 python-docx openpyxl python-pptx pdf2docx "qrcode[pil]"

Compile to a single standalone Windows .exe:
    pyinstaller --noconsole --onefile --name "OfflinePDF" app.py
"""

from __future__ import annotations

import http.server
import importlib.util
import io
import math
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import traceback
import urllib.parse
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Dict, List, Optional, Set, Tuple

import fitz  # PyMuPDF
from PIL import Image, ImageEnhance, ImageOps
from PySide6.QtCore import (
    QMimeData,
    QObject,
    QPoint,
    QRectF,
    QRunnable,
    QSize,
    Qt,
    QThread,
    QThreadPool,
    QTimer,
    QUrl,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QDesktopServices,
    QDrag,
    QFont,
    QImage,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QTransform,
)
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSlider,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

# Optional QtMultimedia support for live webcam/camera document scanning
try:
    from PySide6.QtMultimedia import (
        QCamera,
        QImageCapture,
        QMediaCaptureSession,
        QMediaDevices,
    )
    from PySide6.QtMultimediaWidgets import QVideoWidget

    HAS_QTMULTIMEDIA = True
except Exception:
    HAS_QTMULTIMEDIA = False


# ============================================================================
# 1. CONSTANTS & DATA MODELS
# ============================================================================

APP_NAME = "OfflinePDF Studio"
APP_SUBTITLE = "Fast, private, 100% offline PDF, image & Office tools"

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
PDF_EXTENSIONS = {".pdf"}
OFFICE_EXTENSIONS = {".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".rtf", ".txt"}

CARD_MIME_TYPE = "application/x-offlinepdf-card-index"


@dataclass(frozen=True)
class ToolSpec:
    """Declarative metadata for every tool tile and workspace header."""

    tool_id: str
    title: str
    subtitle: str
    accent_hex: str
    badge_bg_hex: str
    accepts: str  # "images" | "pdf" | "mixed" | "office_or_pdf" | "scan"
    action_label: str


TOOLS: List[ToolSpec] = [
    ToolSpec(
        tool_id="images_to_pdf",
        title="Images to PDF",
        subtitle="Convert JPG, PNG, WebP, BMP & TIFF into PDF",
        accent_hex="#E5322D",
        badge_bg_hex="#FEE2E2",
        accepts="images",
        action_label="Convert & Save PDF",
    ),
    ToolSpec(
        tool_id="pdf_to_images",
        title="PDF to Images",
        subtitle="Extract PDF pages as crisp PNG or JPG files",
        accent_hex="#D97706",
        badge_bg_hex="#FEF3C7",
        accepts="pdf",
        action_label="Export Images",
    ),
    ToolSpec(
        tool_id="merge_pdf",
        title="Merge PDF",
        subtitle="Combine multiple PDFs in the exact order you want",
        accent_hex="#EA580C",
        badge_bg_hex="#FFEDD5",
        accepts="pdf",
        action_label="Merge & Save PDF",
    ),
    ToolSpec(
        tool_id="split_pdf",
        title="Split PDF",
        subtitle="Extract page ranges or burst every page into PDFs",
        accent_hex="#0D9488",
        badge_bg_hex="#CCFBF1",
        accepts="pdf",
        action_label="Split & Save",
    ),
    ToolSpec(
        tool_id="organize_pdf",
        title="Rotate & Delete Pages",
        subtitle="Reorder, rotate or remove individual PDF pages",
        accent_hex="#4F46E5",
        badge_bg_hex="#E0E7FF",
        accepts="pdf",
        action_label="Apply & Save PDF",
    ),
    ToolSpec(
        tool_id="compress_pdf",
        title="Compress PDF",
        subtitle="Shrink PDF file size offline with quality control",
        accent_hex="#16A34A",
        badge_bg_hex="#DCFCE7",
        accepts="pdf",
        action_label="Compress & Save PDF",
    ),
    ToolSpec(
        tool_id="security_pdf",
        title="Protect / Unlock PDF",
        subtitle="Encrypt with password or remove PDF password",
        accent_hex="#2563EB",
        badge_bg_hex="#DBEAFE",
        accepts="pdf",
        action_label="Apply & Save PDF",
    ),
    ToolSpec(
        tool_id="combine_pdf_images",
        title="Combine PDF & Images",
        subtitle="Mix PDF pages and images in any order into one PDF",
        accent_hex="#0891B2",
        badge_bg_hex="#CFFAFE",
        accepts="mixed",
        action_label="Combine & Save PDF",
    ),
    ToolSpec(
        tool_id="office_convert",
        title="Office ↔ PDF",
        subtitle="Convert Word, Excel, PowerPoint & TXT to/from PDF",
        accent_hex="#7C3AED",
        badge_bg_hex="#EDE9FE",
        accepts="office_or_pdf",
        action_label="Convert & Save",
    ),
    ToolSpec(
        tool_id="scan_pdf",
        title="Scan & Share PDF",
        subtitle="Capture via camera/scanner, enhance & share locally",
        accent_hex="#DB2777",
        badge_bg_hex="#FCE7F3",
        accepts="scan",
        action_label="Enhance & Save PDF",
    ),
]

TOOL_MAP: Dict[str, ToolSpec] = {t.tool_id: t for t in TOOLS}


@dataclass
class WorkspaceItem:
    """Represents a single card shown inside the preview thumbnail grid."""

    item_id: str
    kind: str  # "image" | "pdf_page" | "pdf_doc" | "office_doc"
    file_path: str
    page_index: int = 0  # 0-based page index for pdf_page
    total_pages: int = 1  # Total pages in file for pdf_doc
    rotation: int = 0  # Clockwise degrees: 0, 90, 180, 270
    password: str = ""  # Stored password if source PDF was encrypted
    file_size_bytes: int = 0
    dimensions_text: str = ""
    is_encrypted: bool = False
    thumbnail: Optional[QPixmap] = None
    highlighted: bool = False  # Used by Split PDF live range preview
    scan_filter: str = "original"  # "original" | "magic" | "grayscale" | "bw"
    scan_contrast: float = 1.35
    scan_threshold: int = 165

    @property
    def display_title(self) -> str:
        name = os.path.basename(self.file_path)
        if len(name) > 24:
            name = name[:13] + "…" + name[-8:]
        return name

    @property
    def display_meta(self) -> str:
        if self.kind == "image":
            return self.dimensions_text or format_bytes(self.file_size_bytes)
        if self.kind == "pdf_page":
            return f"Page {self.page_index + 1} of {self.total_pages}"
        if self.kind == "pdf_doc":
            pages_lbl = "1 page" if self.total_pages == 1 else f"{self.total_pages} pages"
            return f"{pages_lbl} • {format_bytes(self.file_size_bytes)}"
        if self.kind == "office_doc":
            ext = Path(self.file_path).suffix.upper().lstrip(".") or "OFFICE"
            return f"{ext} • {format_bytes(self.file_size_bytes)}"
        return ""


# ============================================================================
# 2. GENERAL HELPERS, VECTOR ICONS & RANGE PARSING
# ============================================================================


def format_bytes(num_bytes: int) -> str:
    """Formats a byte count into a human-readable string."""
    size = float(max(0, num_bytes))
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024.0 or unit == "GB":
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024.0
    return f"{size:.1f} GB"


def parse_page_ranges(range_text: str, max_pages: int) -> List[List[int]]:
    """
    Parses human-readable page ranges (1-based, e.g. '1-3, 5, 7-9') into
    a list of 0-based page index lists. Raises ValueError on invalid syntax.
    """
    cleaned = (range_text or "").strip()
    if not cleaned:
        raise ValueError("Please enter at least one page or range (for example: 1-3, 5).")
    if max_pages <= 0:
        raise ValueError("No pages are currently loaded.")

    groups: List[List[int]] = []
    tokens = [tok.strip() for tok in cleaned.split(",") if tok.strip()]
    if not tokens:
        raise ValueError("Please enter valid page numbers separated by commas.")

    for tok in tokens:
        if "-" in tok:
            parts = [p.strip() for p in tok.split("-")]
            if len(parts) != 2 or not parts[0].isdigit() or not parts[1].isdigit():
                raise ValueError(f"Invalid page range '{tok}'. Use format like 1-3.")
            start_p, end_p = int(parts[0]), int(parts[1])
            if start_p < 1 or end_p < 1:
                raise ValueError(f"Page numbers must start at 1 (found '{tok}').")
            if start_p > end_p:
                raise ValueError(f"Invalid range '{tok}': start page must be ≤ end page.")
            if end_p > max_pages:
                raise ValueError(
                    f"Page {end_p} is out of bounds (loaded document has {max_pages} pages)."
                )
            groups.append([p - 1 for p in range(start_p, end_p + 1)])
        else:
            if not tok.isdigit():
                raise ValueError(f"Invalid page number '{tok}'. Use digits and hyphens only.")
            page_num = int(tok)
            if page_num < 1 or page_num > max_pages:
                raise ValueError(
                    f"Page {page_num} is out of bounds (loaded document has {max_pages} pages)."
                )
            groups.append([page_num - 1])

    return groups


def render_tool_icon(tool_id: str, accent_hex: str, size: int = 32) -> QPixmap:
    """Renders crisp custom vector icons onto a high-DPI transparent QPixmap."""
    scale = 2
    canvas = size * scale
    pm = QPixmap(canvas, canvas)
    pm.fill(Qt.GlobalColor.transparent)

    painter = QPainter(pm)
    try:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.scale(canvas / 32.0, canvas / 32.0)

        color = QColor(accent_hex)
        pen = QPen(color, 2.2, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        painter.setBrush(Qt.BrushStyle.NoBrush)

        if tool_id == "images_to_pdf":
            painter.drawRoundedRect(QRectF(4, 6, 24, 20), 3.0, 3.0)
            painter.setBrush(color)
            painter.drawEllipse(QRectF(9, 10.5, 3.5, 3.5))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            path = QPainterPath()
            path.moveTo(6.5, 22.5)
            path.lineTo(13, 16)
            path.lineTo(18, 20.5)
            path.lineTo(22.5, 16.5)
            path.lineTo(26, 22.5)
            painter.drawPath(path)

        elif tool_id == "pdf_to_images":
            painter.drawRoundedRect(QRectF(5, 4, 15, 19), 2.5, 2.5)
            painter.drawLine(QPoint(8.5, 9.5), QPoint(16.5, 9.5))
            painter.drawLine(QPoint(8.5, 13.5), QPoint(14.5, 13.5))
            painter.setBrush(QColor("#FFFFFF"))
            painter.drawRoundedRect(QRectF(13, 13, 14, 14), 2.5, 2.5)
            painter.setBrush(color)
            painter.drawEllipse(QRectF(16.2, 16.2, 2.4, 2.4))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            path = QPainterPath()
            path.moveTo(15, 24.5)
            path.lineTo(19, 20.5)
            path.lineTo(22, 23)
            path.lineTo(25, 20)
            painter.drawPath(path)

        elif tool_id == "merge_pdf":
            painter.drawRoundedRect(QRectF(4, 6, 12, 16), 2.2, 2.2)
            painter.drawRoundedRect(QRectF(16, 10, 12, 16), 2.2, 2.2)
            painter.drawLine(QPoint(10, 26), QPoint(16, 26))
            painter.drawLine(QPoint(13.5, 23.5), QPoint(16, 26))
            painter.drawLine(QPoint(13.5, 28.5), QPoint(16, 26))
            painter.drawLine(QPoint(22, 6), QPoint(16, 6))
            painter.drawLine(QPoint(18.5, 3.5), QPoint(16, 6))
            painter.drawLine(QPoint(18.5, 8.5), QPoint(16, 6))

        elif tool_id == "split_pdf":
            painter.drawRoundedRect(QRectF(4, 6, 10, 20), 2.0, 2.0)
            painter.drawRoundedRect(QRectF(18, 6, 10, 20), 2.0, 2.0)
            dash_pen = QPen(color, 2.0, Qt.PenStyle.DashLine, Qt.PenCapStyle.RoundCap)
            painter.setPen(dash_pen)
            painter.drawLine(QPoint(16, 3), QPoint(16, 29))

        elif tool_id == "organize_pdf":
            painter.drawRoundedRect(QRectF(9, 8, 14, 17), 2.5, 2.5)
            painter.drawArc(QRectF(4, 4, 24, 24), 40 * 16, 100 * 16)
            painter.drawLine(QPoint(24.5, 8.5), QPoint(21, 7.5))
            painter.drawLine(QPoint(24.5, 8.5), QPoint(24.2, 12))
            painter.drawLine(QPoint(12.5, 13.5), QPoint(19.5, 13.5))
            painter.drawLine(QPoint(12.5, 17.5), QPoint(17.5, 17.5))

        elif tool_id == "compress_pdf":
            painter.drawRoundedRect(QRectF(9, 9, 14, 14), 2.5, 2.5)
            # Inward arrows on corners
            painter.drawLine(QPoint(3.5, 3.5), QPoint(8.5, 8.5))
            painter.drawLine(QPoint(5, 8.5), QPoint(8.5, 8.5))
            painter.drawLine(QPoint(8.5, 5), QPoint(8.5, 8.5))
            painter.drawLine(QPoint(28.5, 28.5), QPoint(23.5, 23.5))
            painter.drawLine(QPoint(27, 23.5), QPoint(23.5, 23.5))
            painter.drawLine(QPoint(23.5, 27), QPoint(23.5, 23.5))
            painter.drawLine(QPoint(28.5, 3.5), QPoint(23.5, 8.5))
            painter.drawLine(QPoint(27, 8.5), QPoint(23.5, 8.5))
            painter.drawLine(QPoint(23.5, 5), QPoint(23.5, 8.5))
            painter.drawLine(QPoint(3.5, 28.5), QPoint(8.5, 23.5))
            painter.drawLine(QPoint(5, 23.5), QPoint(8.5, 23.5))
            painter.drawLine(QPoint(8.5, 27), QPoint(8.5, 23.5))

        elif tool_id == "security_pdf":
            painter.drawRoundedRect(QRectF(7, 14, 18, 13), 3.0, 3.0)
            painter.drawArc(QRectF(10.5, 6, 11, 14), 0, 180 * 16)
            painter.setBrush(color)
            painter.drawEllipse(QRectF(14.5, 18.5, 3, 3))
            painter.drawLine(QPoint(16, 21), QPoint(16, 23.5))

        elif tool_id == "combine_pdf_images":
            painter.drawRoundedRect(QRectF(4, 4, 14, 18), 2.2, 2.2)
            painter.drawLine(QPoint(7, 9), QPoint(14, 9))
            painter.drawLine(QPoint(7, 13), QPoint(12, 13))
            painter.setBrush(QColor("#FFFFFF"))
            painter.drawRoundedRect(QRectF(12, 12, 16, 14), 2.5, 2.5)
            painter.drawEllipse(QRectF(15.5, 15.2, 2.4, 2.4))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            path = QPainterPath()
            path.moveTo(14, 24)
            path.lineTo(18.5, 19.5)
            path.lineTo(21.5, 22)
            path.lineTo(24, 19.5)
            path.lineTo(26, 24)
            painter.drawPath(path)
            painter.setBrush(color)
            painter.drawEllipse(QRectF(18, 3, 10, 10))
            painter.setPen(QPen(Qt.GlobalColor.white, 1.8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            painter.drawLine(QPoint(23, 5), QPoint(23, 11))
            painter.drawLine(QPoint(20, 8), QPoint(26, 8))

        elif tool_id == "office_convert":
            painter.drawRoundedRect(QRectF(3.5, 6, 11, 14), 2.0, 2.0)
            painter.drawRoundedRect(QRectF(17.5, 12, 11, 14), 2.0, 2.0)
            painter.drawLine(QPoint(16, 8), QPoint(24, 8))
            painter.drawLine(QPoint(21, 5.5), QPoint(24, 8))
            painter.drawLine(QPoint(21, 10.5), QPoint(24, 8))
            painter.drawLine(QPoint(16, 23), QPoint(8, 23))
            painter.drawLine(QPoint(11, 20.5), QPoint(8, 23))
            painter.drawLine(QPoint(11, 25.5), QPoint(8, 23))

        elif tool_id == "scan_pdf":
            painter.drawLine(QPoint(5, 10), QPoint(5, 5))
            painter.drawLine(QPoint(5, 5), QPoint(10, 5))
            painter.drawLine(QPoint(22, 5), QPoint(27, 5))
            painter.drawLine(QPoint(27, 5), QPoint(27, 10))
            painter.drawLine(QPoint(5, 22), QPoint(5, 27))
            painter.drawLine(QPoint(5, 27), QPoint(10, 27))
            painter.drawLine(QPoint(27, 22), QPoint(27, 27))
            painter.drawLine(QPoint(27, 27), QPoint(22, 27))
            painter.drawRoundedRect(QRectF(9, 8.5, 14, 15), 1.8, 1.8)
            painter.setPen(QPen(color, 2.4, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            painter.drawLine(QPoint(4, 16), QPoint(28, 16))

        else:
            painter.drawRoundedRect(QRectF(6, 6, 20, 20), 4, 4)
    finally:
        painter.end()

    pm.setDevicePixelRatio(scale)
    return pm


def _pil_image_to_rgb(im: Image.Image) -> Image.Image:
    """Safely converts any Pillow image mode (RGBA, P, L, CMYK, I;16) to RGB."""
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        return Image.alpha_composite(bg, rgba).convert("RGB")
    if im.mode in ("I;16", "I", "F"):
        # Normalize 16-bit / float grayscale safely instead of saturating to white
        try:
            extrema = im.getextrema()
            lo, hi = (float(extrema[0]), float(extrema[1])) if extrema else (0.0, 255.0)
            span = max(hi - lo, 1.0)
            norm = im.point(lambda p: max(0, min(255, int((p - lo) * 255.0 / span))))
            return norm.convert("L").convert("RGB")
        except Exception:
            return im.convert("L").convert("RGB")
    if im.mode != "RGB":
        return im.convert("RGB")
    return im


def _image_bytes_to_png(img_bytes: bytes) -> Optional[bytes]:
    """Re-encodes exotic embedded PDF image streams (CMYK, JPX, JBIG2) to safe PNG bytes."""
    try:
        with Image.open(io.BytesIO(img_bytes)) as im:
            rgb = _pil_image_to_rgb(im)
            buf = io.BytesIO()
            rgb.save(buf, format="PNG")
            return buf.getvalue()
    except Exception:
        return None


def _sanitize_excel_value(text: str) -> str:
    """Removes illegal XML control characters that crash openpyxl on export."""
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)


def _unique_output_path(out_dir: Path, stem: str, ext: str) -> Path:
    """Returns a non-colliding file path inside out_dir."""
    safe_stem = re.sub(r'[<>:"/\\|?*]+', "_", stem).strip() or "output"
    target = out_dir / f"{safe_stem}{ext}"
    counter = 1
    while target.exists():
        target = out_dir / f"{safe_stem}_{counter}{ext}"
        counter += 1
    return target


# ============================================================================
# 3. SCAN ENHANCEMENT, OFFICE DETECTION & OFFLINE LAN HELPERS
# ============================================================================


def apply_scan_enhancement(
    pil_img: Image.Image,
    filter_mode: str = "original",
    contrast: float = 1.35,
    threshold: int = 165,
) -> Image.Image:
    """
    Enhances photographed/scanned documents completely offline using Pillow:
      - original: unaltered RGB image
      - magic: auto-contrast + white-point brightening + sharpness boost
      - grayscale: clean monochrome document scan
      - bw: crisp high-contrast black-and-white thresholded scan
    """
    img = _pil_image_to_rgb(pil_img)
    if filter_mode == "original":
        return img

    if filter_mode == "magic":
        out = ImageOps.autocontrast(img, cutoff=1.5)
        out = ImageEnhance.Brightness(out).enhance(1.08)
        out = ImageEnhance.Contrast(out).enhance(contrast)
        out = ImageEnhance.Sharpness(out).enhance(1.55)
        return out

    if filter_mode == "grayscale":
        gray = ImageOps.autocontrast(img.convert("L"), cutoff=1.5)
        gray = ImageEnhance.Contrast(gray).enhance(contrast)
        gray = ImageEnhance.Sharpness(gray).enhance(1.4)
        return gray.convert("RGB")

    if filter_mode == "bw":
        gray = ImageOps.autocontrast(img.convert("L"), cutoff=1.0)
        gray = ImageEnhance.Contrast(gray).enhance(max(1.2, contrast))
        t = max(40, min(230, int(threshold)))
        bw = gray.point(lambda p: 255 if p >= t else 0, mode="L")
        return bw.convert("RGB")

    return img


def apply_scan_filter_to_pixmap(
    pm: QPixmap,
    filter_mode: str,
    contrast: float,
    threshold: int,
) -> QPixmap:
    """Applies live scan filter to a cached preview QPixmap without disk I/O."""
    if filter_mode == "original" or pm.isNull():
        return pm
    try:
        qimg = pm.toImage().convertToFormat(QImage.Format.Format_RGB888)
        w, h, stride = qimg.width(), qimg.height(), qimg.bytesPerLine()
        raw = bytes(qimg.constBits())
        if len(raw) < stride * h:
            return pm
        pil_im = Image.frombytes("RGB", (w, h), raw, "raw", "RGB", stride)
        enhanced = apply_scan_enhancement(pil_im, filter_mode, contrast, threshold)
        out_bytes = enhanced.tobytes("raw", "RGB")
        out_qimg = QImage(out_bytes, w, h, w * 3, QImage.Format.Format_RGB888).copy()
        return QPixmap.fromImage(out_qimg)
    except Exception:
        return pm


def _find_libreoffice_exe() -> Optional[str]:
    """Finds LibreOffice soffice executable locally without external downloads."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
    ]
    for path in candidates:
        if os.path.isfile(path):
            return path
    return None


def _is_module_available(module_name: str) -> bool:
    try:
        return importlib.util.find_spec(module_name) is not None
    except Exception:
        return False


def detect_office_engines() -> Dict[str, object]:
    """Checks installed offline Office conversion engines & Python libraries."""
    has_pywin32 = (
        sys.platform == "win32"
        and _is_module_available("win32com.client")
        and _is_module_available("pythoncom")
    )
    return {
        "libreoffice": _find_libreoffice_exe(),
        "ms_office": has_pywin32,
        "python_docx": _is_module_available("docx"),
        "openpyxl": _is_module_available("openpyxl"),
        "python_pptx": _is_module_available("pptx"),
        "pdf2docx": _is_module_available("pdf2docx"),
        "qrcode": _is_module_available("qrcode"),
    }


def _pick_unicode_font_path() -> Optional[str]:
    """Selects a local system TrueType font so Unicode Office/TXT text renders cleanly."""
    candidates = [
        r"C:\Windows\Fonts\segoeui.ttf",
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\calibri.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    return None


def _get_local_lan_ip() -> str:
    """Passively discovers the machine's local private LAN IP (zero internet traffic)."""
    try:
        host_ips = socket.gethostbyname_ex(socket.gethostname())[2]
        for ip in host_ips:
            if ip.startswith(("192.168.", "10.")):
                return ip
            if ip.startswith("172."):
                octets = ip.split(".")
                if len(octets) == 4 and octets[1].isdigit() and 16 <= int(octets[1]) <= 31:
                    return ip
        for ip in host_ips:
            if not ip.startswith("127."):
                return ip
    except Exception:
        pass
    return "127.0.0.1"


def _strip_basic_rtf(rtf_text: str) -> str:
    """
    Pure-Python RTF text extractor that skips header/destination groups
    (fonttbl, colortbl, stylesheet, info, pict, etc.) so font names don't leak.
    """
    skip_groups = {
        "fonttbl",
        "colortbl",
        "stylesheet",
        "info",
        "pict",
        "object",
        "header",
        "footer",
        "footnote",
        "expandedcolortbl",
        "themedata",
        "colorschememapping",
        "datastore",
    }
    out: List[str] = []
    i = 0
    n = len(rtf_text)
    skip_depth = 0
    depth = 0

    while i < n:
        ch = rtf_text[i]
        if ch == "{":
            depth += 1
            if skip_depth == 0:
                m = re.match(r"\{\\\*?\\([a-zA-Z]+)", rtf_text[i : i + 32])
                if m and (m.group(1) in skip_groups or rtf_text[i + 1 : i + 3] == "\\*"):
                    skip_depth = depth
            i += 1
            continue
        if ch == "}":
            if skip_depth == depth:
                skip_depth = 0
            depth = max(0, depth - 1)
            i += 1
            continue
        if skip_depth > 0:
            i += 1
            continue
        if ch == "\\":
            if i + 1 >= n:
                break
            nxt = rtf_text[i + 1]
            if nxt in ("\\", "{", "}"):
                out.append(nxt)
                i += 2
                continue
            if nxt == "'":
                hex_code = rtf_text[i + 2 : i + 4]
                if len(hex_code) == 2 and all(c in "0123456789abcdefABCDEF" for c in hex_code):
                    out.append(bytes.fromhex(hex_code).decode("cp1252", "ignore"))
                    i += 4
                    continue
            m = re.match(r"\\([a-zA-Z]+)(-?\d*) ?", rtf_text[i : i + 40])
            if m:
                word = m.group(1)
                if word in ("par", "pard", "line"):
                    out.append("\n")
                elif word == "tab":
                    out.append("\t")
                i += len(m.group(0))
                continue
            i += 2
            continue
        if ch not in ("\r", "\n"):
            out.append(ch)
        i += 1

    text = "".join(out)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _office_file_to_pdf(
    src_path: str,
    dst_pdf_path: str,
    engine_pref: str = "auto",
) -> None:
    """
    Converts a single Office document (.docx, .doc, .xlsx, .xls, .pptx, .ppt, .rtf, .txt)
    to PDF 100% offline using the selected or best available local engine:
      MS Office COM (Windows) -> LibreOffice headless -> Built-in pure-Python renderer.
    """
    engines = detect_office_engines()
    ext = Path(src_path).suffix.lower()

    if engine_pref == "ms_office":
        if not engines["ms_office"]:
            raise RuntimeError("MS Office COM requires Windows and `pip install pywin32`.")
        _office_to_pdf_ms_com(src_path, dst_pdf_path)
        return

    if engine_pref == "libreoffice":
        lo_exe = engines["libreoffice"]
        if not lo_exe:
            raise RuntimeError(
                "LibreOffice not found locally. Install LibreOffice or choose Auto / Built-in Python."
            )
        _office_to_pdf_libreoffice(src_path, dst_pdf_path, str(lo_exe))
        return

    if engine_pref == "python":
        _office_to_pdf_python_fallback(src_path, dst_pdf_path)
        return

    # Auto mode: MS Office COM -> LibreOffice -> Built-in Pure Python
    errors: List[str] = []
    if engines["ms_office"] and ext in {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".rtf", ".txt"}:
        try:
            _office_to_pdf_ms_com(src_path, dst_pdf_path)
            return
        except Exception as exc:
            errors.append(f"MS Office COM: {exc}")

    if engines["libreoffice"]:
        try:
            _office_to_pdf_libreoffice(src_path, dst_pdf_path, str(engines["libreoffice"]))
            return
        except Exception as exc:
            errors.append(f"LibreOffice: {exc}")

    try:
        _office_to_pdf_python_fallback(src_path, dst_pdf_path)
    except Exception as exc:
        errors.append(f"Built-in Python: {exc}")
        raise RuntimeError(
            f"Could not convert '{os.path.basename(src_path)}' to PDF.\n" + "\n".join(errors)
        )


def _office_to_pdf_ms_com(src_path: str, dst_pdf_path: str) -> None:
    """Converts Office files natively via Windows MS Office COM automation."""
    import pythoncom
    import win32com.client

    abs_src = os.path.abspath(src_path)
    abs_dst = os.path.abspath(dst_pdf_path)
    ext = Path(abs_src).suffix.lower()

    pythoncom.CoInitialize()
    app = None
    doc = None
    try:
        if ext in {".doc", ".docx", ".rtf", ".txt"}:
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            doc = app.Documents.Open(abs_src, ReadOnly=True, ConfirmConversions=False)
            doc.ExportAsFixedFormat(abs_dst, 17)  # wdExportFormatPDF
        elif ext in {".xls", ".xlsx"}:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            doc = app.Workbooks.Open(abs_src, ReadOnly=True)
            doc.ExportAsFixedFormat(0, abs_dst)  # xlTypePDF
        elif ext in {".ppt", ".pptx"}:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            doc = app.Presentations.Open(abs_src, ReadOnly=-1, WithWindow=0)
            doc.SaveAs(abs_dst, 32)  # ppSaveAsPDF
        else:
            raise ValueError(f"Unsupported extension for MS Office COM: {ext}")
    finally:
        try:
            if doc is not None:
                if ext in {".ppt", ".pptx"}:
                    doc.Close()
                else:
                    doc.Close(0)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def _office_to_pdf_libreoffice(src_path: str, dst_pdf_path: str, soffice_exe: str) -> None:
    """Converts Office files using local LibreOffice headless mode."""
    with tempfile.TemporaryDirectory() as tmp_dir:
        kwargs = {"capture_output": True, "text": True, "timeout": 120}
        if sys.platform == "win32":
            kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
        try:
            proc = subprocess.run(
                [
                    soffice_exe,
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    tmp_dir,
                    os.path.abspath(src_path),
                ],
                **kwargs,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError("LibreOffice timed out after 120 seconds.") from exc

        if proc.returncode != 0:
            raise RuntimeError(
                proc.stderr.strip() or proc.stdout.strip() or "LibreOffice returned non-zero status."
            )
        expected = os.path.join(tmp_dir, Path(src_path).stem + ".pdf")
        if not os.path.isfile(expected):
            pdfs = [
                os.path.join(tmp_dir, f)
                for f in os.listdir(tmp_dir)
                if f.lower().endswith(".pdf")
            ]
            if not pdfs:
                raise RuntimeError("LibreOffice finished without producing a PDF file.")
            expected = pdfs[0]
        shutil.copy2(expected, dst_pdf_path)


def _wrap_text_lines(text: str, max_width: float, font: fitz.Font, fontsize: float) -> List[str]:
    """Word-wraps text accurately against the actual PDF font metrics."""
    wrapped: List[str] = []
    for raw_line in text.split("\n"):
        if not raw_line.strip():
            wrapped.append("")
            continue
        words = raw_line.split(" ")
        current = ""
        for word in words:
            candidate = word if not current else f"{current} {word}"
            if font.text_length(candidate, fontsize=fontsize) <= max_width:
                current = candidate
            else:
                if current:
                    wrapped.append(current)
                    current = ""
                # Break very long words/URLs cleanly across lines
                if font.text_length(word, fontsize=fontsize) <= max_width:
                    current = word
                else:
                    chunk = ""
                    for ch in word:
                        if font.text_length(chunk + ch, fontsize=fontsize) <= max_width:
                            chunk += ch
                        else:
                            if chunk:
                                wrapped.append(chunk)
                            chunk = ch
                    current = chunk
        if current:
            wrapped.append(current)
    return wrapped or [""]


def _write_text_blocks_to_pdf(
    doc: fitz.Document,
    blocks: List[Tuple[str, float, bool]],
    font_name: str,
    font_path: Optional[str],
    attach_font_fn: Callable[[fitz.Page], None],
) -> None:
    """Paginates (text, font_size, is_bold) blocks onto clean A4 pages without clipping."""
    page_w, page_h = 595.28, 841.89
    margin_x, margin_y = 48.0, 48.0
    usable_w = page_w - 2 * margin_x
    measure_font = fitz.Font(fontfile=font_path) if font_path else fitz.Font("helv")

    pg = doc.new_page(width=page_w, height=page_h)
    attach_font_fn(pg)
    y = margin_y

    for txt, fsize, is_bold in blocks:
        if not txt:
            y += fsize * 0.9
            if y > page_h - margin_y:
                pg = doc.new_page(width=page_w, height=page_h)
                attach_font_fn(pg)
                y = margin_y
            continue

        line_h = fsize * 1.4
        color = (0.08, 0.1, 0.16) if is_bold else (0.18, 0.21, 0.28)
        lines = _wrap_text_lines(txt, usable_w, measure_font, fsize)

        for line in lines:
            if y + line_h > page_h - margin_y:
                pg = doc.new_page(width=page_w, height=page_h)
                attach_font_fn(pg)
                y = margin_y
            if line:
                pg.insert_text(
                    (margin_x, y + fsize),
                    line,
                    fontname=font_name,
                    fontsize=fsize,
                    color=color,
                )
            y += line_h
        y += 4.0 if is_bold else 2.0


def _office_to_pdf_python_fallback(src_path: str, dst_pdf_path: str) -> None:
    """Pure-Python offline Office-to-PDF renderer using PyMuPDF + python-docx/openpyxl/python-pptx."""
    ext = Path(src_path).suffix.lower()
    font_path = _pick_unicode_font_path()
    font_name = "custom_uni" if font_path else "helv"
    measure_font = fitz.Font(fontfile=font_path) if font_path else fitz.Font("helv")

    def attach_font(page: fitz.Page) -> None:
        if font_path:
            page.insert_font(fontname=font_name, fontfile=font_path)

    doc = fitz.open()
    try:
        if ext in {".txt", ".rtf"}:
            raw = Path(src_path).read_text(encoding="utf-8", errors="replace")
            content = _strip_basic_rtf(raw) if ext == ".rtf" else raw
            _write_text_blocks_to_pdf(
                doc,
                [(p, 10.5, False) for p in content.splitlines()],
                font_name,
                font_path,
                attach_font,
            )

        elif ext == ".docx":
            if not _is_module_available("docx"):
                raise RuntimeError(
                    "Install `python-docx` for built-in DOCX→PDF conversion (`pip install python-docx`)."
                )
            import docx as py_docx

            word_doc = py_docx.Document(src_path)
            blocks: List[Tuple[str, float, bool]] = []
            for p in word_doc.paragraphs:
                txt = p.text.strip()
                if not txt:
                    blocks.append(("", 8.0, False))
                    continue
                style_name = (p.style.name or "").lower() if p.style else ""
                if "heading 1" in style_name or "title" in style_name:
                    blocks.append((txt, 16.5, True))
                elif "heading 2" in style_name:
                    blocks.append((txt, 14.0, True))
                elif "heading" in style_name:
                    blocks.append((txt, 12.0, True))
                else:
                    is_bold = any(r.bold for r in p.runs if r.text.strip())
                    blocks.append((txt, 10.5, is_bold))

            for tbl in word_doc.tables:
                blocks.append(("", 6.0, False))
                for row in tbl.rows:
                    row_text = "  |  ".join(
                        cell.text.replace("\n", " ").strip() for cell in row.cells
                    )
                    blocks.append((row_text, 9.5, False))
                blocks.append(("", 8.0, False))

            _write_text_blocks_to_pdf(doc, blocks, font_name, font_path, attach_font)

            # Append any embedded images found inside the .docx package
            for rel in word_doc.part.rels.values():
                if "image" in getattr(rel, "reltype", ""):
                    try:
                        img_blob = rel.target_part.blob
                        png_blob = _image_bytes_to_png(img_blob) or img_blob
                        with Image.open(io.BytesIO(png_blob)) as im:
                            im_w, im_h = im.size
                        pg = doc.new_page(width=595.28, height=841.89)
                        avail_w, avail_h = 500.0, 740.0
                        sc = min(avail_w / max(im_w, 1), avail_h / max(im_h, 1))
                        dw, dh = im_w * sc, im_h * sc
                        rect = fitz.Rect((595.28 - dw) / 2, 50, (595.28 + dw) / 2, 50 + dh)
                        pg.insert_image(rect, stream=png_blob)
                    except Exception:
                        continue

        elif ext == ".xlsx":
            if not _is_module_available("openpyxl"):
                raise RuntimeError(
                    "Install `openpyxl` for built-in XLSX→PDF conversion (`pip install openpyxl`)."
                )
            import openpyxl

            wb = openpyxl.load_workbook(src_path, data_only=True)
            page_w, page_h = 841.89, 595.28  # A4 Landscape
            margin = 32.0
            fsize = 8.0
            row_h = 18.0
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                rows = list(ws.iter_rows(values_only=True))
                if not rows:
                    continue
                max_cols = max((len(r) for r in rows), default=1)
                visible_cols = max(1, min(max_cols, 12))
                col_w = (page_w - 2 * margin) / visible_cols
                inner_w = max(12.0, col_w - 6.0)
                y = margin
                pg = doc.new_page(width=page_w, height=page_h)
                attach_font(pg)
                pg.insert_text(
                    (margin, y + 12),
                    f"Sheet: {sheet_name}",
                    fontname=font_name,
                    fontsize=13,
                    color=(0.1, 0.15, 0.25),
                )
                y += 24.0

                for r_idx, row in enumerate(rows):
                    if y + row_h > page_h - margin:
                        pg = doc.new_page(width=page_w, height=page_h)
                        attach_font(pg)
                        y = margin
                    for c_idx in range(visible_cols):
                        val = row[c_idx] if c_idx < len(row) else ""
                        txt = "" if val is None else str(val).replace("\n", " ")
                        # Truncate gracefully to guarantee single-line rendering inside the cell
                        if txt and measure_font.text_length(txt, fontsize=fsize) > inner_w:
                            while txt and measure_font.text_length(txt + "…", fontsize=fsize) > inner_w:
                                txt = txt[:-1]
                            txt = txt + "…" if txt else ""

                        cell_rect = fitz.Rect(
                            margin + c_idx * col_w,
                            y,
                            margin + (c_idx + 1) * col_w,
                            y + row_h,
                        )
                        fill = (0.92, 0.94, 0.98) if r_idx == 0 else None
                        pg.draw_rect(cell_rect, color=(0.78, 0.82, 0.88), fill=fill, width=0.5)
                        if txt:
                            pg.insert_text(
                                (cell_rect.x0 + 3, cell_rect.y0 + 12),
                                txt,
                                fontname=font_name,
                                fontsize=fsize,
                                color=(0.12, 0.14, 0.2),
                            )
                    y += row_h

        elif ext == ".pptx":
            if not _is_module_available("pptx"):
                raise RuntimeError(
                    "Install `python-pptx` for built-in PPTX→PDF conversion (`pip install python-pptx`)."
                )
            from pptx import Presentation

            prs = Presentation(src_path)
            sw_pt = prs.slide_width / 12700.0
            sh_pt = prs.slide_height / 12700.0
            for slide in prs.slides:
                pg = doc.new_page(width=max(200.0, sw_pt), height=max(150.0, sh_pt))
                attach_font(pg)
                for shape in slide.shapes:
                    left = (shape.left or 0) / 12700.0
                    top = (shape.top or 0) / 12700.0
                    width = max(12.0, (shape.width or 127000) / 12700.0)
                    height = max(12.0, (shape.height or 127000) / 12700.0)
                    rect = fitz.Rect(left, top, left + width, top + height)
                    if getattr(shape, "shape_type", None) == 13:
                        try:
                            blob = shape.image.blob
                            png_blob = _image_bytes_to_png(blob) or blob
                            pg.insert_image(rect, stream=png_blob)
                        except Exception:
                            pass
                    elif getattr(shape, "has_text_frame", False):
                        text = shape.text_frame.text.strip()
                        if text:
                            rc = pg.insert_textbox(
                                rect,
                                text,
                                fontname=font_name,
                                fontsize=13.0,
                                color=(0.12, 0.15, 0.22),
                            )
                            if rc < 0:
                                # Fallback to smaller font so slide text isn't dropped
                                pg.insert_textbox(
                                    rect,
                                    text,
                                    fontname=font_name,
                                    fontsize=9.0,
                                    color=(0.12, 0.15, 0.22),
                                )
        else:
            raise RuntimeError(
                f"Legacy format '{ext}' requires MS Office or LibreOffice installed locally."
            )

        if len(doc) == 0:
            pg = doc.new_page(width=595.28, height=841.89)
            attach_font(pg)
            pg.insert_text((48, 72), "(Empty document)", fontname=font_name, fontsize=11)

        doc.save(dst_pdf_path, garbage=3, deflate=True)
    finally:
        doc.close()


def _pdf_to_docx_offline(
    src_path: str,
    dst_docx_path: str,
    password: str = "",
    engine_pref: str = "auto",
) -> None:
    """Converts PDF to editable DOCX offline using pdf2docx, MS Word COM, or python-docx fallback."""
    tmp_decrypted = None
    work_pdf = src_path
    try:
        if password:
            tmp_fd, tmp_decrypted = tempfile.mkstemp(suffix=".pdf")
            os.close(tmp_fd)
            d = fitz.open(src_path)
            try:
                if d.is_encrypted:
                    d.authenticate(password)
                d.save(tmp_decrypted, encryption=fitz.PDF_ENCRYPT_NONE)
            finally:
                d.close()
            work_pdf = tmp_decrypted

        engines = detect_office_engines()

        if engine_pref == "ms_office" or (
            engine_pref == "auto" and engines["ms_office"] and not engines["pdf2docx"]
        ):
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            word_app = None
            wdoc = None
            try:
                word_app = win32com.client.DispatchEx("Word.Application")
                word_app.Visible = False
                word_app.DisplayAlerts = 0
                wdoc = word_app.Documents.Open(
                    os.path.abspath(work_pdf), ConfirmConversions=False, ReadOnly=True
                )
                wdoc.SaveAs2(os.path.abspath(dst_docx_path), FileFormat=16)  # wdFormatXMLDocument
                return
            except Exception:
                if engine_pref == "ms_office":
                    raise
            finally:
                try:
                    if wdoc is not None:
                        wdoc.Close(0)
                except Exception:
                    pass
                try:
                    if word_app is not None:
                        word_app.Quit()
                except Exception:
                    pass
                pythoncom.CoUninitialize()

        if engine_pref in ("auto", "python") and engines["pdf2docx"]:
            from pdf2docx import Converter

            cv = Converter(work_pdf)
            try:
                cv.convert(dst_docx_path)
            finally:
                cv.close()
            return

        if not engines["python_docx"]:
            raise RuntimeError(
                "To convert PDF to DOCX offline, install `pdf2docx` or `python-docx`:\n"
                "pip install pdf2docx python-docx"
            )

        import docx as py_docx
        from docx.shared import Inches

        pdf = fitz.open(work_pdf)
        word_out = py_docx.Document()
        try:
            for p_idx, page in enumerate(pdf):
                if p_idx > 0:
                    word_out.add_page_break()
                blocks = page.get_text("dict").get("blocks", [])
                for blk in blocks:
                    btype = blk.get("type", 0)
                    if btype == 0:
                        text_lines: List[str] = []
                        max_font = 0.0
                        for ln in blk.get("lines", []):
                            spans = ln.get("spans", [])
                            line_str = "".join(sp.get("text", "") for sp in spans)
                            for sp in spans:
                                max_font = max(max_font, float(sp.get("size", 10.0)))
                            if line_str.strip():
                                text_lines.append(line_str.strip())
                        joined = _sanitize_excel_value(" ".join(text_lines).strip())
                        if not joined:
                            continue
                        if max_font >= 16.0:
                            word_out.add_heading(joined, level=1)
                        elif max_font >= 13.0:
                            word_out.add_heading(joined, level=2)
                        else:
                            word_out.add_paragraph(joined)
                    elif btype == 1 and blk.get("image"):
                        png_bytes = _image_bytes_to_png(blk["image"])
                        if png_bytes:
                            try:
                                p_img = word_out.add_paragraph()
                                p_img.add_run().add_picture(
                                    io.BytesIO(png_bytes), width=Inches(5.8)
                                )
                            except Exception:
                                continue
            word_out.save(dst_docx_path)
        finally:
            pdf.close()
    finally:
        if tmp_decrypted and os.path.exists(tmp_decrypted):
            try:
                os.remove(tmp_decrypted)
            except Exception:
                pass


def _pdf_to_xlsx_offline(
    src_path: str,
    dst_xlsx_path: str,
    password: str = "",
    one_sheet_per_page: bool = True,
) -> None:
    """Extracts tables (or structured rows) from a PDF into a styled Excel .xlsx workbook."""
    if not _is_module_available("openpyxl"):
        raise RuntimeError("Install `openpyxl` for PDF→Excel conversion (`pip install openpyxl`).")
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    default_ws = wb.active
    sheet_created = False
    single_ws = default_ws
    if not one_sheet_per_page:
        single_ws.title = "Extracted Data"
        sheet_created = True

    doc = fitz.open(src_path)
    try:
        if doc.is_encrypted and password:
            doc.authenticate(password)

        header_font = Font(bold=True, color="1E2433")
        header_fill = PatternFill(start_color="EEF2FF", end_color="EEF2FF", fill_type="solid")

        for p_idx, page in enumerate(doc):
            if one_sheet_per_page:
                ws = wb.create_sheet(title=f"Page_{p_idx + 1}")
                sheet_created = True
            else:
                ws = single_ws
                if ws.max_row > 1:
                    ws.append([f"--- Page {p_idx + 1} ---"])

            tables_found = []
            try:
                tf = page.find_tables()
                if tf and tf.tables:
                    tables_found = tf.tables
            except Exception:
                tables_found = []

            if tables_found:
                for t_idx, tbl in enumerate(tables_found):
                    if t_idx > 0:
                        ws.append([])
                    rows = tbl.extract()
                    for r_i, row in enumerate(rows):
                        clean_row = [
                            "" if c is None else _sanitize_excel_value(str(c).strip())
                            for c in row
                        ]
                        ws.append(clean_row)
                        if r_i == 0 and clean_row:
                            cur_row_num = ws.max_row
                            for c_num in range(1, len(clean_row) + 1):
                                cell = ws.cell(row=cur_row_num, column=c_num)
                                cell.font = header_font
                                cell.fill = header_fill
            else:
                raw_text = _sanitize_excel_value(page.get_text("text") or "")
                for line in raw_text.splitlines():
                    stripped = line.strip()
                    if not stripped:
                        continue
                    cols = [c.strip() for c in re.split(r"\t+|\s{2,}", stripped) if c.strip()]
                    ws.append(cols if cols else [stripped])

            for c_idx in range(1, max(ws.max_column, 1) + 1):
                col_letter = get_column_letter(c_idx)
                max_len = 8
                for r_idx in range(1, min(ws.max_row, 200) + 1):
                    val = ws.cell(row=r_idx, column=c_idx).value
                    if val is not None:
                        max_len = max(max_len, min(len(str(val)) + 2, 48))
                ws.column_dimensions[col_letter].width = max_len

        if (
            one_sheet_per_page
            and sheet_created
            and default_ws in wb.worksheets
            and len(wb.worksheets) > 1
        ):
            wb.remove(default_ws)
        wb.save(dst_xlsx_path)
    finally:
        doc.close()


def _pdf_to_pptx_offline(
    src_path: str,
    dst_pptx_path: str,
    slide_mode: str = "visual",
    dpi: int = 180,
    password: str = "",
) -> None:
    """Converts PDF pages into PowerPoint .pptx slides (Exact Visual or Editable Text/Images)."""
    if not _is_module_available("pptx"):
        raise RuntimeError(
            "Install `python-pptx` for PDF→PowerPoint conversion (`pip install python-pptx`)."
        )
    from pptx import Presentation
    from pptx.util import Inches, Pt

    doc = fitz.open(src_path)
    try:
        if doc.is_encrypted and password:
            doc.authenticate(password)
        if len(doc) == 0:
            raise ValueError("PDF has no pages to convert.")

        first_rect = doc[0].rect
        aspect = first_rect.width / max(first_rect.height, 1.0)
        slide_h_in = 7.5
        slide_w_in = max(5.0, min(16.0, slide_h_in * aspect))

        prs = Presentation()
        prs.slide_width = Inches(slide_w_in)
        prs.slide_height = Inches(slide_h_in)
        blank_layout = prs.slide_layouts[6]

        for page in doc:
            slide = prs.slides.add_slide(blank_layout)
            prect = page.rect
            pw, ph = max(prect.width, 1.0), max(prect.height, 1.0)

            if slide_mode == "visual":
                zoom = dpi / 72.0
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                img_bytes = pix.tobytes("png")
                scale = min(slide_w_in / pw, slide_h_in / ph)
                dw, dh = pw * scale, ph * scale
                left = (slide_w_in - dw) / 2.0
                top = (slide_h_in - dh) / 2.0
                slide.shapes.add_picture(
                    io.BytesIO(img_bytes), Inches(left), Inches(top), Inches(dw), Inches(dh)
                )
            else:
                sx = slide_w_in / pw
                sy = slide_h_in / ph
                blocks = page.get_text("dict").get("blocks", [])
                for blk in blocks:
                    bx0, by0, bx1, by1 = blk.get("bbox", [0, 0, pw, ph])
                    left = Inches(max(0.0, bx0 * sx))
                    top = Inches(max(0.0, by0 * sy))
                    width = Inches(max(0.35, (bx1 - bx0) * sx))
                    height = Inches(max(0.22, (by1 - by0) * sy))

                    if blk.get("type") == 1 and blk.get("image"):
                        png_bytes = _image_bytes_to_png(blk["image"])
                        if png_bytes:
                            try:
                                slide.shapes.add_picture(
                                    io.BytesIO(png_bytes), left, top, width, height
                                )
                            except Exception:
                                pass
                    elif blk.get("type") == 0:
                        lines: List[str] = []
                        font_pt: Optional[float] = None
                        for ln in blk.get("lines", []):
                            spans = ln.get("spans", [])
                            if font_pt is None:
                                for sp in spans:
                                    if sp.get("text", "").strip():
                                        font_pt = max(8.0, min(42.0, float(sp.get("size", 12.0))))
                                        break
                            lines.append("".join(sp.get("text", "") for sp in spans))
                        text = _sanitize_excel_value("\n".join(lines).strip())
                        if text:
                            tb = slide.shapes.add_textbox(left, top, width, height)
                            tf = tb.text_frame
                            tf.word_wrap = True
                            tf.margin_left = 0
                            tf.margin_right = 0
                            tf.margin_top = 0
                            tf.margin_bottom = 0
                            p = tf.paragraphs[0]
                            p.text = text
                            p.font.size = Pt(font_pt or 12.0)

        prs.save(dst_pptx_path)
    finally:
        doc.close()


# ============================================================================
# 4. ASYNCHRONOUS THUMBNAIL RENDERER (QTHREADPOOL + QRUNNABLE)
# ============================================================================


class ThumbnailSignals(QObject):
    """Emits thread-safe QImage thumbnails back to the GUI thread."""

    ready = Signal(str, QImage, str)  # item_id, image, dimensions_text


class ThumbnailTask(QRunnable):
    """Renders a lightweight thumbnail off the GUI thread."""

    def __init__(self, item: WorkspaceItem, max_px: int = 280):
        super().__init__()
        self.item = item
        self.max_px = max_px
        self.signals = ThumbnailSignals()

    def run(self) -> None:
        try:
            if self.item.kind == "image":
                qimg, dims = self._render_image_thumb()
            elif self.item.kind == "office_doc":
                qimg, dims = self._render_office_placeholder()
            else:
                qimg, dims = self._render_pdf_thumb()
            if qimg and not qimg.isNull():
                self.signals.ready.emit(self.item.item_id, qimg, dims)
        except Exception:
            # Broken/unreadable previews fall back cleanly to card placeholder icon
            pass

    def _render_image_thumb(self) -> Tuple[QImage, str]:
        with Image.open(self.item.file_path) as im:
            im = ImageOps.exif_transpose(im)
            orig_w, orig_h = im.size
            dims = f"{orig_w}×{orig_h} px"
            rgb = _pil_image_to_rgb(im)
            rgb.thumbnail((self.max_px, self.max_px), Image.Resampling.LANCZOS)
            raw = rgb.tobytes("raw", "RGB")
            qimg = QImage(raw, rgb.width, rgb.height, rgb.width * 3, QImage.Format.Format_RGB888).copy()
            return qimg, dims

    def _render_pdf_thumb(self) -> Tuple[QImage, str]:
        doc = fitz.open(self.item.file_path)
        try:
            if doc.is_encrypted and self.item.password:
                doc.authenticate(self.item.password)
            idx = max(0, min(self.item.page_index, len(doc) - 1))
            page = doc[idx]
            rect = page.rect
            scale = self.max_px / max(rect.width, rect.height, 1.0)
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            qimg = QImage(
                pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888
            ).copy()
            dims = f"{int(round(rect.width))}×{int(round(rect.height))} pt"
            return qimg, dims
        finally:
            doc.close()

    def _render_office_placeholder(self) -> Tuple[QImage, str]:
        ext = Path(self.item.file_path).suffix.upper().lstrip(".") or "DOC"
        palette = {
            "DOCX": ("#EFF6FF", "#2563EB", "WORD"),
            "DOC": ("#EFF6FF", "#2563EB", "WORD"),
            "RTF": ("#EFF6FF", "#2563EB", "TEXT"),
            "TXT": ("#F1F5F9", "#475569", "TEXT"),
            "XLSX": ("#ECFDF5", "#059669", "EXCEL"),
            "XLS": ("#ECFDF5", "#059669", "EXCEL"),
            "PPTX": ("#FFF7ED", "#EA580C", "SLIDES"),
            "PPT": ("#FFF7ED", "#EA580C", "SLIDES"),
        }
        bg_hex, accent_hex, kind_lbl = palette.get(ext, ("#F5F3FF", "#7C3AED", "OFFICE"))
        img = QImage(240, 300, QImage.Format.Format_RGB888)
        img.fill(QColor(bg_hex))
        painter = QPainter(img)
        try:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(QPen(QColor(accent_hex), 4))
            painter.setBrush(QColor("#FFFFFF"))
            painter.drawRoundedRect(QRectF(42, 34, 156, 226), 14, 14)
            painter.setBrush(QColor(accent_hex))
            painter.setPen(Qt.PenStyle.NoPen)
            painter.drawRoundedRect(QRectF(56, 114, 128, 48), 10, 10)
            painter.setPen(QColor("#FFFFFF"))
            painter.setFont(QFont("Segoe UI", 22, QFont.Weight.Bold))
            painter.drawText(QRectF(56, 114, 128, 48), Qt.AlignmentFlag.AlignCenter, ext)
            painter.setPen(QColor(accent_hex))
            painter.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
            painter.drawText(QRectF(42, 182, 156, 28), Qt.AlignmentFlag.AlignCenter, kind_lbl)
        finally:
            painter.end()
        return img, f"{ext} Document"


# ============================================================================
# 5. OFFLINE PROCESSING WORKER (QTHREAD)
# ============================================================================


class ProcessingWorker(QThread):
    """Runs all PDF, image, Office & scan operations off the main UI thread."""

    progress = Signal(int, str)
    completed = Signal(str, str)  # summary_message, output_path
    failed = Signal(str)

    def __init__(
        self,
        tool_id: str,
        items: List[WorkspaceItem],
        options: dict,
        output_path: str,
    ):
        super().__init__()
        self.tool_id = tool_id
        # Snapshot lightweight item data so UI mutations can't race with worker
        self.items = [
            WorkspaceItem(
                item_id=it.item_id,
                kind=it.kind,
                file_path=it.file_path,
                page_index=it.page_index,
                total_pages=it.total_pages,
                rotation=it.rotation,
                password=it.password,
                file_size_bytes=it.file_size_bytes,
                scan_filter=it.scan_filter,
                scan_contrast=it.scan_contrast,
                scan_threshold=it.scan_threshold,
            )
            for it in items
        ]
        self.options = dict(options)
        self.output_path = output_path

    def run(self) -> None:
        try:
            dispatch = {
                "images_to_pdf": self._run_images_to_pdf,
                "pdf_to_images": self._run_pdf_to_images,
                "merge_pdf": self._run_merge_pdf,
                "split_pdf": self._run_split_pdf,
                "organize_pdf": self._run_organize_pdf,
                "compress_pdf": self._run_compress_pdf,
                "security_pdf": self._run_security_pdf,
                "combine_pdf_images": self._run_combine_pdf_images,
                "office_convert": self._run_office_convert,
                "scan_pdf": self._run_scan_pdf,
            }
            handler = dispatch.get(self.tool_id)
            if handler is None:
                raise ValueError(f"Unsupported tool: {self.tool_id}")
            handler()
        except Exception as exc:
            traceback.print_exc()
            self.failed.emit(str(exc) or "An unexpected error occurred during processing.")

    # ------------------------------------------------------------------------
    # Shared Helpers (Atomic Save + Image Insertion)
    # ------------------------------------------------------------------------
    def _save_temp_next_to(self, target_path: str) -> str:
        """Creates a temporary file path in the target directory for safe atomic replacement."""
        parent = os.path.dirname(os.path.abspath(target_path)) or tempfile.gettempdir()
        os.makedirs(parent, exist_ok=True)
        fd, tmp_path = tempfile.mkstemp(prefix=".offlinepdf_", suffix=".pdf", dir=parent)
        os.close(fd)
        return tmp_path

    def _finalize_atomic_save(self, tmp_path: Optional[str], target_path: str) -> None:
        if tmp_path and os.path.exists(tmp_path):
            os.replace(tmp_path, target_path)

    def _cleanup_temp(self, tmp_path: Optional[str]) -> None:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass

    def _prepare_pil_image_bytes(
        self,
        item: WorkspaceItem,
        scan_filter: str = "original",
        scan_contrast: float = 1.35,
        scan_threshold: int = 165,
        jpeg_quality: int = 92,
    ) -> Tuple[bytes, int, int]:
        with Image.open(item.file_path) as im:
            im = ImageOps.exif_transpose(im)
            if item.rotation % 360 != 0:
                im = im.rotate(-item.rotation, expand=True)
            im = _pil_image_to_rgb(im)

            if scan_filter != "original":
                im = apply_scan_enhancement(im, scan_filter, scan_contrast, scan_threshold)

            w, h = im.size
            buf = io.BytesIO()
            if scan_filter == "bw":
                im.save(buf, format="PNG", optimize=True)
            elif (
                scan_filter == "original"
                and Path(item.file_path).suffix.lower() in {".png", ".bmp", ".tif", ".tiff"}
                and (w * h <= 4_000_000)
            ):
                im.save(buf, format="PNG", optimize=True)
            else:
                im.save(buf, format="JPEG", quality=jpeg_quality, optimize=True)
            return buf.getvalue(), w, h

    def _insert_image_page(
        self,
        doc: fitz.Document,
        img_bytes: bytes,
        img_w: int,
        img_h: int,
        page_size: str,
        orientation: str,
        margin_pt: float,
    ) -> None:
        if page_size == "fit":
            pt_w = max(72.0, img_w * 72.0 / 96.0) + margin_pt * 2
            pt_h = max(72.0, img_h * 72.0 / 96.0) + margin_pt * 2
        else:
            base_w, base_h = (595.28, 841.89) if page_size == "a4" else (612.0, 792.0)
            if orientation == "landscape":
                pt_w, pt_h = max(base_w, base_h), min(base_w, base_h)
            else:
                pt_w, pt_h = min(base_w, base_h), max(base_w, base_h)

        page = doc.new_page(width=pt_w, height=pt_h)
        avail_w = max(10.0, pt_w - 2 * margin_pt)
        avail_h = max(10.0, pt_h - 2 * margin_pt)
        scale = min(avail_w / max(img_w, 1), avail_h / max(img_h, 1))
        draw_w = img_w * scale
        draw_h = img_h * scale
        x0 = (pt_w - draw_w) / 2.0
        y0 = (pt_h - draw_h) / 2.0
        page.insert_image(fitz.Rect(x0, y0, x0 + draw_w, y0 + draw_h), stream=img_bytes)

    # ------------------------------------------------------------------------
    # Tool 1: Images to PDF
    # ------------------------------------------------------------------------
    def _run_images_to_pdf(self) -> None:
        orientation = self.options.get("orientation", "portrait")
        page_size = self.options.get("page_size", "a4")
        margin_mode = self.options.get("margin", "none")
        merge_all = bool(self.options.get("merge_all", True))
        margin_pt = {"none": 0.0, "small": 24.0, "big": 54.0}.get(margin_mode, 0.0)
        total = len(self.items)

        if merge_all:
            out_doc = fitz.open()
            tmp_path: Optional[str] = None
            try:
                for idx, item in enumerate(self.items):
                    pct = int(((idx + 1) / max(total, 1)) * 92)
                    self.progress.emit(pct, f"Adding image {idx + 1} of {total}…")
                    img_bytes, w, h = self._prepare_pil_image_bytes(item)
                    self._insert_image_page(
                        out_doc, img_bytes, w, h, page_size, orientation, margin_pt
                    )
                self.progress.emit(97, "Saving PDF…")
                tmp_path = self._save_temp_next_to(self.output_path)
                out_doc.save(tmp_path, garbage=3, deflate=True)
            finally:
                out_doc.close()

            try:
                self._finalize_atomic_save(tmp_path, self.output_path)
            except Exception:
                self._cleanup_temp(tmp_path)
                raise

            final_size = format_bytes(os.path.getsize(self.output_path))
            self.completed.emit(
                f"Created {total}-page PDF ({final_size}).",
                self.output_path,
            )
        else:
            out_dir = Path(self.output_path)
            out_dir.mkdir(parents=True, exist_ok=True)
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 96)
                self.progress.emit(pct, f"Converting image {idx + 1} of {total}…")
                out_doc = fitz.open()
                try:
                    img_bytes, w, h = self._prepare_pil_image_bytes(item)
                    self._insert_image_page(
                        out_doc, img_bytes, w, h, page_size, orientation, margin_pt
                    )
                    target = _unique_output_path(out_dir, Path(item.file_path).stem, ".pdf")
                    out_doc.save(str(target), garbage=3, deflate=True)
                finally:
                    out_doc.close()
            self.completed.emit(
                f"Saved {total} individual PDF file(s).",
                str(out_dir),
            )

    # ------------------------------------------------------------------------
    # Tool 2: PDF to Images
    # ------------------------------------------------------------------------
    def _run_pdf_to_images(self) -> None:
        img_fmt = self.options.get("image_format", "png").lower()
        dpi = int(self.options.get("dpi", 150))
        jpg_quality = int(self.options.get("jpg_quality", 90))
        out_dir = Path(self.output_path)
        out_dir.mkdir(parents=True, exist_ok=True)

        open_docs: Dict[str, fitz.Document] = {}
        total = len(self.items)
        ext = ".png" if img_fmt == "png" else ".jpg"
        zoom = dpi / 72.0

        try:
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 96)
                self.progress.emit(pct, f"Rendering page {idx + 1} of {total}…")

                if item.file_path not in open_docs:
                    d = fitz.open(item.file_path)
                    if d.is_encrypted and item.password:
                        d.authenticate(item.password)
                    open_docs[item.file_path] = d
                src = open_docs[item.file_path]
                page = src[item.page_index]
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                pil_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                if item.rotation % 360 != 0:
                    pil_img = pil_img.rotate(-item.rotation, expand=True)

                stem = f"{Path(item.file_path).stem}_page_{item.page_index + 1:03d}"
                target = _unique_output_path(out_dir, stem, ext)
                if img_fmt == "png":
                    pil_img.save(str(target), format="PNG", optimize=True)
                else:
                    pil_img.save(str(target), format="JPEG", quality=jpg_quality, optimize=True)
        finally:
            for d in open_docs.values():
                d.close()

        self.completed.emit(
            f"Exported {total} page(s) as {img_fmt.upper()} at {dpi} DPI.",
            str(out_dir),
        )

    # ------------------------------------------------------------------------
    # Tool 3: Merge PDF
    # ------------------------------------------------------------------------
    def _run_merge_pdf(self) -> None:
        keep_bookmarks = bool(self.options.get("keep_bookmarks", True))
        out_doc = fitz.open()
        open_docs: Dict[str, fitz.Document] = {}
        tmp_path: Optional[str] = None
        total = len(self.items)

        try:
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 92)
                self.progress.emit(pct, f"Merging item {idx + 1} of {total}…")

                if item.file_path not in open_docs:
                    d = fitz.open(item.file_path)
                    if d.is_encrypted and item.password:
                        d.authenticate(item.password)
                    open_docs[item.file_path] = d
                src = open_docs[item.file_path]

                if item.kind == "pdf_page":
                    out_doc.insert_pdf(
                        src,
                        from_page=item.page_index,
                        to_page=item.page_index,
                        links=keep_bookmarks,
                    )
                    if item.rotation % 360 != 0:
                        pg = out_doc[-1]
                        pg.set_rotation((pg.rotation + item.rotation) % 360)
                else:
                    start_p = len(out_doc)
                    out_doc.insert_pdf(src, links=keep_bookmarks)
                    if item.rotation % 360 != 0:
                        for p in range(start_p, len(out_doc)):
                            pg = out_doc[p]
                            pg.set_rotation((pg.rotation + item.rotation) % 360)

            self.progress.emit(97, "Saving merged PDF…")
            tmp_path = self._save_temp_next_to(self.output_path)
            out_doc.save(tmp_path, garbage=3, deflate=True)
            total_pages = len(out_doc)
        finally:
            for d in open_docs.values():
                d.close()
            out_doc.close()

        try:
            self._finalize_atomic_save(tmp_path, self.output_path)
        except Exception:
            self._cleanup_temp(tmp_path)
            raise

        final_size = format_bytes(os.path.getsize(self.output_path))
        self.completed.emit(
            f"Merged into a {total_pages}-page PDF ({final_size}).",
            self.output_path,
        )

    # ------------------------------------------------------------------------
    # Tool 4: Split PDF
    # ------------------------------------------------------------------------
    def _run_split_pdf(self) -> None:
        split_mode = self.options.get("split_mode", "ranges")  # "ranges" | "burst"
        range_text = self.options.get("range_text", "")
        merge_ranges = bool(self.options.get("merge_ranges", True))

        open_docs: Dict[str, fitz.Document] = {}
        try:
            def get_doc(item: WorkspaceItem) -> fitz.Document:
                if item.file_path not in open_docs:
                    d = fitz.open(item.file_path)
                    if d.is_encrypted and item.password:
                        d.authenticate(item.password)
                    open_docs[item.file_path] = d
                return open_docs[item.file_path]

            def append_item_page(dst: fitz.Document, item: WorkspaceItem) -> None:
                src = get_doc(item)
                dst.insert_pdf(src, from_page=item.page_index, to_page=item.page_index)
                if item.rotation % 360 != 0:
                    pg = dst[-1]
                    pg.set_rotation((pg.rotation + item.rotation) % 360)

            if split_mode == "burst":
                out_dir = Path(self.output_path)
                out_dir.mkdir(parents=True, exist_ok=True)
                total = len(self.items)
                for idx, item in enumerate(self.items):
                    pct = int(((idx + 1) / max(total, 1)) * 96)
                    self.progress.emit(pct, f"Extracting page {idx + 1} of {total}…")
                    part = fitz.open()
                    try:
                        append_item_page(part, item)
                        stem = f"{Path(item.file_path).stem}_page_{idx + 1:03d}"
                        target = _unique_output_path(out_dir, stem, ".pdf")
                        part.save(str(target), garbage=3, deflate=True)
                    finally:
                        part.close()
                self.completed.emit(
                    f"Burst completed: saved {total} single-page PDF(s).",
                    str(out_dir),
                )
                return

            # Range mode
            groups = parse_page_ranges(range_text, len(self.items))
            if merge_ranges:
                out_doc = fitz.open()
                tmp_path: Optional[str] = None
                try:
                    flat = [i for grp in groups for i in grp]
                    for step, item_idx in enumerate(flat):
                        pct = int(((step + 1) / max(len(flat), 1)) * 94)
                        self.progress.emit(pct, f"Extracting page {step + 1} of {len(flat)}…")
                        append_item_page(out_doc, self.items[item_idx])
                    tmp_path = self._save_temp_next_to(self.output_path)
                    out_doc.save(tmp_path, garbage=3, deflate=True)
                    count_pages = len(out_doc)
                finally:
                    out_doc.close()
                # Close sources before atomic replace
                for d in open_docs.values():
                    d.close()
                open_docs.clear()
                try:
                    self._finalize_atomic_save(tmp_path, self.output_path)
                except Exception:
                    self._cleanup_temp(tmp_path)
                    raise
                final_size = format_bytes(os.path.getsize(self.output_path))
                self.completed.emit(
                    f"Extracted {count_pages} page(s) into PDF ({final_size}).",
                    self.output_path,
                )
            else:
                out_dir = Path(self.output_path)
                out_dir.mkdir(parents=True, exist_ok=True)
                base_stem = Path(self.items[0].file_path).stem
                for g_idx, grp in enumerate(groups):
                    pct = int(((g_idx + 1) / max(len(groups), 1)) * 96)
                    self.progress.emit(pct, f"Saving range {g_idx + 1} of {len(groups)}…")
                    part = fitz.open()
                    try:
                        for item_idx in grp:
                            append_item_page(part, self.items[item_idx])
                        label = (
                            f"{grp[0] + 1}"
                            if len(grp) == 1
                            else f"{grp[0] + 1}-{grp[-1] + 1}"
                        )
                        target = _unique_output_path(out_dir, f"{base_stem}_pages_{label}", ".pdf")
                        part.save(str(target), garbage=3, deflate=True)
                    finally:
                        part.close()
                self.completed.emit(
                    f"Saved {len(groups)} split PDF file(s).",
                    str(out_dir),
                )
        finally:
            for d in open_docs.values():
                d.close()

    # ------------------------------------------------------------------------
    # Tool 5: Rotate & Delete Pages
    # ------------------------------------------------------------------------
    def _run_organize_pdf(self) -> None:
        out_doc = fitz.open()
        open_docs: Dict[str, fitz.Document] = {}
        tmp_path: Optional[str] = None
        total = len(self.items)

        try:
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 93)
                self.progress.emit(pct, f"Building page {idx + 1} of {total}…")
                if item.file_path not in open_docs:
                    d = fitz.open(item.file_path)
                    if d.is_encrypted and item.password:
                        d.authenticate(item.password)
                    open_docs[item.file_path] = d
                src = open_docs[item.file_path]
                out_doc.insert_pdf(src, from_page=item.page_index, to_page=item.page_index)
                if item.rotation % 360 != 0:
                    pg = out_doc[-1]
                    pg.set_rotation((pg.rotation + item.rotation) % 360)

            self.progress.emit(97, "Saving organized PDF…")
            tmp_path = self._save_temp_next_to(self.output_path)
            out_doc.save(tmp_path, garbage=3, deflate=True)
            total_pages = len(out_doc)
        finally:
            for d in open_docs.values():
                d.close()
            out_doc.close()

        try:
            self._finalize_atomic_save(tmp_path, self.output_path)
        except Exception:
            self._cleanup_temp(tmp_path)
            raise

        final_size = format_bytes(os.path.getsize(self.output_path))
        self.completed.emit(
            f"Saved organized {total_pages}-page PDF ({final_size}).",
            self.output_path,
        )

    # ------------------------------------------------------------------------
    # Tool 6: Compress PDF
    # ------------------------------------------------------------------------
    def _run_compress_pdf(self) -> None:
        quality = max(15, min(95, int(self.options.get("quality", 65))))
        target_dpi = int(self.options.get("target_dpi", 150))
        to_grayscale = bool(self.options.get("grayscale", False))

        out_doc = fitz.open()
        open_docs: Dict[str, fitz.Document] = {}
        tmp_path: Optional[str] = None
        orig_bytes_total = sum(
            os.path.getsize(p) for p in {it.file_path for it in self.items} if os.path.isfile(p)
        )

        try:
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(len(self.items), 1)) * 45)
                self.progress.emit(pct, f"Loading {os.path.basename(item.file_path)}…")
                if item.file_path not in open_docs:
                    d = fitz.open(item.file_path)
                    if d.is_encrypted and item.password:
                        d.authenticate(item.password)
                    open_docs[item.file_path] = d
                src = open_docs[item.file_path]
                start_p = len(out_doc)
                out_doc.insert_pdf(src)
                if item.rotation % 360 != 0:
                    for p in range(start_p, len(out_doc)):
                        pg = out_doc[p]
                        pg.set_rotation((pg.rotation + item.rotation) % 360)

            self.progress.emit(60, "Recompressing embedded images…")
            rewritten = False
            if hasattr(out_doc, "rewrite_images"):
                try:
                    out_doc.rewrite_images(
                        dpi_threshold=target_dpi + 20,
                        dpi_target=target_dpi,
                        quality=quality,
                        lossy=True,
                        lossless=False,
                        bitonal=False,
                        color=True,
                        gray=True,
                        set_to_gray=to_grayscale,
                    )
                    rewritten = True
                except Exception:
                    rewritten = False

            if not rewritten:
                # Safe manual xref compression skipping soft-masked images to preserve alpha
                seen_xrefs: Set[int] = set()
                max_dim = max(600, int(target_dpi * 11))
                total_pages = max(len(out_doc), 1)
                for p_idx, page in enumerate(out_doc):
                    pct = 60 + int(((p_idx + 1) / total_pages) * 32)
                    self.progress.emit(pct, f"Optimizing page {p_idx + 1} of {total_pages}…")
                    for img_info in page.get_images(full=True):
                        xref = int(img_info[0])
                        smask = int(img_info[1]) if len(img_info) > 1 else 0
                        if xref in seen_xrefs or smask != 0:
                            continue
                        seen_xrefs.add(xref)
                        try:
                            extracted = out_doc.extract_image(xref)
                            raw_bytes = extracted.get("image")
                            if not raw_bytes or len(raw_bytes) < 2048:
                                continue
                            with Image.open(io.BytesIO(raw_bytes)) as im:
                                rgb = _pil_image_to_rgb(im)
                                if to_grayscale:
                                    rgb = rgb.convert("L")
                                if max(rgb.width, rgb.height) > max_dim:
                                    rgb.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
                                buf = io.BytesIO()
                                rgb.save(buf, format="JPEG", quality=quality, optimize=True)
                                new_bytes = buf.getvalue()
                            if len(new_bytes) < len(raw_bytes) and hasattr(page, "replace_image"):
                                page.replace_image(xref, stream=new_bytes)
                        except Exception:
                            continue

            self.progress.emit(96, "Saving compressed PDF…")
            tmp_path = self._save_temp_next_to(self.output_path)
            out_doc.save(tmp_path, garbage=4, deflate=True, clean=True)
        finally:
            for d in open_docs.values():
                d.close()
            out_doc.close()

        try:
            self._finalize_atomic_save(tmp_path, self.output_path)
        except Exception:
            self._cleanup_temp(tmp_path)
            raise

        new_bytes_total = os.path.getsize(self.output_path)
        if orig_bytes_total > 0:
            saved_pct = ((orig_bytes_total - new_bytes_total) / orig_bytes_total) * 100.0
            delta = (
                f"saved {saved_pct:.1f}%"
                if saved_pct >= 0
                else f"+{abs(saved_pct):.1f}% (already optimized)"
            )
            msg = (
                f"Compressed: {format_bytes(orig_bytes_total)} → "
                f"{format_bytes(new_bytes_total)} ({delta})."
            )
        else:
            msg = f"Saved compressed PDF ({format_bytes(new_bytes_total)})."
        self.completed.emit(msg, self.output_path)

    # ------------------------------------------------------------------------
    # Tool 7: Protect / Unlock PDF
    # ------------------------------------------------------------------------
    def _run_security_pdf(self) -> None:
        sec_mode = self.options.get("security_mode", "protect")  # "protect" | "unlock"
        password = self.options.get("password", "")
        enc_level = self.options.get("encryption", "aes256")
        allow_print = bool(self.options.get("allow_print", True))
        allow_copy = bool(self.options.get("allow_copy", False))
        allow_edit = bool(self.options.get("allow_edit", False))

        item = self.items[0]
        src = fitz.open(item.file_path)
        tmp_path: Optional[str] = None
        try:
            if src.is_encrypted:
                pw_try = item.password or password
                if not src.authenticate(pw_try):
                    raise ValueError("Incorrect password for the locked PDF.")

            self.progress.emit(65, "Applying security settings…")
            tmp_path = self._save_temp_next_to(self.output_path)

            if sec_mode == "protect":
                if not password:
                    raise ValueError("Please enter a password to encrypt the PDF.")
                perm = 0
                if allow_print:
                    perm |= fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ
                if allow_copy:
                    perm |= fitz.PDF_PERM_COPY
                if allow_edit:
                    perm |= fitz.PDF_PERM_MODIFY | fitz.PDF_PERM_ANNOTATE
                enc_method = (
                    fitz.PDF_ENCRYPT_AES_256
                    if enc_level == "aes256"
                    else fitz.PDF_ENCRYPT_AES_128
                )
                src.save(
                    tmp_path,
                    encryption=enc_method,
                    user_pw=password,
                    owner_pw=password,
                    permissions=perm,
                    garbage=3,
                    deflate=True,
                )
                msg = f"Protected PDF with {'AES-256' if enc_level == 'aes256' else 'AES-128'} encryption."
            else:
                src.save(
                    tmp_path,
                    encryption=fitz.PDF_ENCRYPT_NONE,
                    garbage=3,
                    deflate=True,
                )
                msg = "Removed password protection and saved unlocked PDF."
        finally:
            src.close()

        try:
            self._finalize_atomic_save(tmp_path, self.output_path)
        except Exception:
            self._cleanup_temp(tmp_path)
            raise

        self.completed.emit(msg, self.output_path)

    # ------------------------------------------------------------------------
    # Tool 8: Combine PDF & Images (Mixed Order)
    # ------------------------------------------------------------------------
    def _run_combine_pdf_images(self) -> None:
        orientation = self.options.get("orientation", "portrait")
        page_size = self.options.get("page_size", "a4")
        margin_mode = self.options.get("margin", "none")
        keep_bookmarks = bool(self.options.get("keep_bookmarks", True))
        margin_pt = {"none": 0.0, "small": 24.0, "big": 54.0}.get(margin_mode, 0.0)

        out_doc = fitz.open()
        open_docs: Dict[str, fitz.Document] = {}
        tmp_path: Optional[str] = None
        total = len(self.items)

        try:
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 93)
                self.progress.emit(pct, f"Combining item {idx + 1} of {total}…")

                if item.kind == "image":
                    img_bytes, w, h = self._prepare_pil_image_bytes(item)
                    self._insert_image_page(
                        out_doc, img_bytes, w, h, page_size, orientation, margin_pt
                    )
                else:
                    if item.file_path not in open_docs:
                        d = fitz.open(item.file_path)
                        if d.is_encrypted and item.password:
                            d.authenticate(item.password)
                        open_docs[item.file_path] = d
                    src = open_docs[item.file_path]

                    if item.kind == "pdf_page":
                        out_doc.insert_pdf(
                            src,
                            from_page=item.page_index,
                            to_page=item.page_index,
                            links=keep_bookmarks,
                        )
                        if item.rotation % 360 != 0:
                            last_pg = out_doc[-1]
                            last_pg.set_rotation((last_pg.rotation + item.rotation) % 360)
                    else:
                        start_p = len(out_doc)
                        out_doc.insert_pdf(src, links=keep_bookmarks)
                        if item.rotation % 360 != 0:
                            for p in range(start_p, len(out_doc)):
                                pg = out_doc[p]
                                pg.set_rotation((pg.rotation + item.rotation) % 360)

            self.progress.emit(97, "Saving combined PDF…")
            tmp_path = self._save_temp_next_to(self.output_path)
            out_doc.save(tmp_path, garbage=3, deflate=True)
            total_pages = len(out_doc)
        finally:
            for d in open_docs.values():
                d.close()
            out_doc.close()

        try:
            self._finalize_atomic_save(tmp_path, self.output_path)
        except Exception:
            self._cleanup_temp(tmp_path)
            raise

        final_size = format_bytes(os.path.getsize(self.output_path))
        self.completed.emit(
            f"Combined {total} item(s) into a {total_pages}-page PDF ({final_size}).",
            self.output_path,
        )

    # ------------------------------------------------------------------------
    # Tool 9: Office <-> PDF
    # ------------------------------------------------------------------------
    def _run_office_convert(self) -> None:
        direction = self.options.get("direction", "office_to_pdf")
        engine_pref = self.options.get("engine", "auto")
        merge_all = bool(self.options.get("merge_all", False))
        target_fmt = self.options.get("target_format", "docx")
        pptx_mode = self.options.get("pptx_mode", "visual")
        xlsx_sheet_per_page = bool(self.options.get("xlsx_per_page", True))
        pptx_dpi = int(self.options.get("pptx_dpi", 180))

        total = len(self.items)

        if direction == "office_to_pdf":
            if merge_all:
                out_doc = fitz.open()
                tmp_path: Optional[str] = None
                try:
                    with tempfile.TemporaryDirectory() as tmp_dir:
                        for idx, item in enumerate(self.items):
                            pct = int(((idx + 1) / max(total, 1)) * 90)
                            self.progress.emit(
                                pct, f"Converting {os.path.basename(item.file_path)}…"
                            )
                            ext = Path(item.file_path).suffix.lower()
                            if ext == ".pdf":
                                part_pdf = item.file_path
                            else:
                                part_pdf = os.path.join(tmp_dir, f"part_{idx}.pdf")
                                _office_file_to_pdf(item.file_path, part_pdf, engine_pref)
                            src_pdf = fitz.open(part_pdf)
                            try:
                                if src_pdf.is_encrypted and item.password:
                                    src_pdf.authenticate(item.password)
                                out_doc.insert_pdf(src_pdf)
                            finally:
                                src_pdf.close()
                    self.progress.emit(97, "Saving merged PDF…")
                    tmp_path = self._save_temp_next_to(self.output_path)
                    out_doc.save(tmp_path, garbage=3, deflate=True)
                    pages_n = len(out_doc)
                finally:
                    out_doc.close()

                try:
                    self._finalize_atomic_save(tmp_path, self.output_path)
                except Exception:
                    self._cleanup_temp(tmp_path)
                    raise

                final_size = format_bytes(os.path.getsize(self.output_path))
                self.completed.emit(
                    f"Converted & merged {total} file(s) into {pages_n}-page PDF ({final_size}).",
                    self.output_path,
                )
            else:
                out_dir = Path(self.output_path)
                out_dir.mkdir(parents=True, exist_ok=True)
                for idx, item in enumerate(self.items):
                    pct = int(((idx + 1) / max(total, 1)) * 96)
                    self.progress.emit(
                        pct, f"Converting {os.path.basename(item.file_path)} to PDF…"
                    )
                    target = _unique_output_path(out_dir, Path(item.file_path).stem, ".pdf")
                    if Path(item.file_path).suffix.lower() == ".pdf":
                        shutil.copy2(item.file_path, str(target))
                    else:
                        _office_file_to_pdf(item.file_path, str(target), engine_pref)
                self.completed.emit(
                    f"Converted {total} Office file(s) to PDF.",
                    str(out_dir),
                )
        else:
            def convert_one(item: WorkspaceItem, dst_file: str) -> None:
                if target_fmt == "docx":
                    _pdf_to_docx_offline(item.file_path, dst_file, item.password, engine_pref)
                elif target_fmt == "xlsx":
                    _pdf_to_xlsx_offline(
                        item.file_path, dst_file, item.password, xlsx_sheet_per_page
                    )
                elif target_fmt == "pptx":
                    _pdf_to_pptx_offline(
                        item.file_path, dst_file, pptx_mode, pptx_dpi, item.password
                    )
                else:
                    raise ValueError(f"Unsupported Office output format: {target_fmt}")

            if total == 1:
                self.progress.emit(45, f"Converting PDF to {target_fmt.upper()}…")
                convert_one(self.items[0], self.output_path)
                final_size = format_bytes(os.path.getsize(self.output_path))
                self.completed.emit(
                    f"Converted PDF to {target_fmt.upper()} ({final_size}).",
                    self.output_path,
                )
            else:
                out_dir = Path(self.output_path)
                out_dir.mkdir(parents=True, exist_ok=True)
                for idx, item in enumerate(self.items):
                    pct = int(((idx + 1) / max(total, 1)) * 96)
                    self.progress.emit(
                        pct,
                        f"Converting {os.path.basename(item.file_path)} to {target_fmt.upper()}…",
                    )
                    target = _unique_output_path(
                        out_dir, Path(item.file_path).stem, f".{target_fmt}"
                    )
                    convert_one(item, str(target))
                self.completed.emit(
                    f"Converted {total} PDF file(s) to {target_fmt.upper()}.",
                    str(out_dir),
                )

    # ------------------------------------------------------------------------
    # Tool 10: Scan & Share PDF (Filter Enhancement + Compact PDF Build)
    # ------------------------------------------------------------------------
    def _run_scan_pdf(self) -> None:
        scan_filter = self.options.get("scan_filter", "magic")
        contrast = float(self.options.get("scan_contrast", 1.35))
        threshold = int(self.options.get("scan_threshold", 165))
        page_size = self.options.get("page_size", "a4")
        orientation = self.options.get("orientation", "portrait")
        margin_mode = self.options.get("margin", "small")
        compress_out = bool(self.options.get("compress_output", True))
        margin_pt = {"none": 0.0, "small": 18.0, "big": 42.0}.get(margin_mode, 18.0)
        jpg_q = 78 if compress_out else 92

        out_doc = fitz.open()
        open_docs: Dict[str, fitz.Document] = {}
        tmp_path: Optional[str] = None
        total = len(self.items)

        try:
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 93)
                self.progress.emit(pct, f"Enhancing scanned page {idx + 1} of {total}…")

                if item.kind == "image":
                    img_bytes, w, h = self._prepare_pil_image_bytes(
                        item,
                        scan_filter=scan_filter,
                        scan_contrast=contrast,
                        scan_threshold=threshold,
                        jpeg_quality=jpg_q,
                    )
                    self._insert_image_page(
                        out_doc, img_bytes, w, h, page_size, orientation, margin_pt
                    )
                else:
                    if item.file_path not in open_docs:
                        d = fitz.open(item.file_path)
                        if d.is_encrypted and item.password:
                            d.authenticate(item.password)
                        open_docs[item.file_path] = d
                    src = open_docs[item.file_path]
                    pg = src[item.page_index]
                    zoom = 200.0 / 72.0
                    pix = pg.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    if item.rotation % 360 != 0:
                        im = im.rotate(-item.rotation, expand=True)
                    im = apply_scan_enhancement(im, scan_filter, contrast, threshold)
                    buf = io.BytesIO()
                    if scan_filter == "bw":
                        im.save(buf, format="PNG", optimize=True)
                    else:
                        im.save(buf, format="JPEG", quality=jpg_q, optimize=True)
                    self._insert_image_page(
                        out_doc,
                        buf.getvalue(),
                        im.width,
                        im.height,
                        page_size,
                        orientation,
                        margin_pt,
                    )

            self.progress.emit(97, "Saving scanned PDF…")
            tmp_path = self._save_temp_next_to(self.output_path)
            out_doc.save(tmp_path, garbage=4 if compress_out else 3, deflate=True)
        finally:
            for d in open_docs.values():
                d.close()
            out_doc.close()

        try:
            self._finalize_atomic_save(tmp_path, self.output_path)
        except Exception:
            self._cleanup_temp(tmp_path)
            raise

        final_size = format_bytes(os.path.getsize(self.output_path))
        self.completed.emit(
            f"Saved enhanced {total}-page scanned PDF ({final_size}). Ready to share!",
            self.output_path,
        )


# ============================================================================
# 6. CUSTOM REUSABLE UI WIDGETS & DIALOGS
# ============================================================================


class PasswordDialog(QDialog):
    """Clean modal password dialog for encrypted PDFs (no alert/confirm)."""

    def __init__(self, filename: str, retry_msg: str = "", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Encrypted PDF Password")
        self.setModal(True)
        self.setFixedWidth(400)
        self.setStyleSheet(
            """
            QDialog { background-color: #FFFFFF; color: #1E2433; }
            QLabel { color: #334155; font-size: 13px; }
            QLineEdit {
                background-color: #F8FAFC; color: #1E2433;
                border: 1.5px solid #CBD5E1; border-radius: 8px;
                padding: 8px 10px; font-size: 13px;
            }
            QLineEdit:focus { border-color: #2563EB; background-color: #FFFFFF; }
            """
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(10)

        title = QLabel(f"Unlock '{filename}'")
        title.setStyleSheet("font-size: 15px; font-weight: 800; color: #1E2433;")
        layout.addWidget(title)

        desc = QLabel(retry_msg or "This PDF is password-protected. Enter the password to load it.")
        desc.setWordWrap(True)
        if retry_msg:
            desc.setStyleSheet("color: #DC2626; font-weight: 600;")
        layout.addWidget(desc)

        self.pwd_edit = QLineEdit()
        self.pwd_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.pwd_edit.setPlaceholderText("Enter PDF password…")
        layout.addWidget(self.pwd_edit)

        show_chk = QCheckBox("Show password")
        show_chk.toggled.connect(
            lambda checked: self.pwd_edit.setEchoMode(
                QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
            )
        )
        layout.addWidget(show_chk)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        cancel_btn = QPushButton("Cancel")
        cancel_btn.setStyleSheet(
            "background-color: #F1F5F9; color: #475569; border: none; "
            "border-radius: 8px; padding: 8px 16px; font-weight: 700;"
        )
        cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(cancel_btn)

        ok_btn = QPushButton("Unlock")
        ok_btn.setDefault(True)
        ok_btn.setStyleSheet(
            "background-color: #2563EB; color: #FFFFFF; border: none; "
            "border-radius: 8px; padding: 8px 18px; font-weight: 700;"
        )
        ok_btn.clicked.connect(self.accept)
        btn_row.addWidget(ok_btn)
        layout.addLayout(btn_row)

    def password(self) -> str:
        return self.pwd_edit.text()


class CameraScanDialog(QDialog):
    """
    Live offline webcam/camera page capture dialog built with PySide6 QtMultimedia.
    Captures one or more document photos into temp JPG files for immediate PDF enhancement.
    """

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Scan Document with Camera")
        self.setModal(True)
        self.resize(700, 560)
        self.captured_paths: List[str] = []
        self._capture_dir = tempfile.mkdtemp(prefix="offlinepdf_scan_")
        self._camera = None
        self._session = None
        self._image_capture = None
        self._cameras = []

        self.setStyleSheet(
            """
            QDialog { background-color: #111827; color: #F9FAFB; }
            QLabel { color: #E5E7EB; font-size: 13px; }
            QComboBox {
                background-color: #1F2937; color: #F9FAFB; border: 1px solid #374151;
                border-radius: 7px; padding: 6px 10px;
            }
            QPushButton#CaptureBtn {
                background-color: #DB2777; color: #FFFFFF; border: none;
                border-radius: 10px; padding: 10px 22px; font-size: 14px; font-weight: 700;
            }
            QPushButton#CaptureBtn:hover { background-color: #BE185D; }
            QPushButton#DoneBtn {
                background-color: #16A34A; color: #FFFFFF; border: none;
                border-radius: 10px; padding: 10px 20px; font-size: 13.5px; font-weight: 700;
            }
            QPushButton#CancelBtn {
                background-color: #374151; color: #F3F4F6; border: none;
                border-radius: 10px; padding: 10px 18px; font-size: 13px; font-weight: 600;
            }
            """
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(12)

        top_row = QHBoxLayout()
        top_row.addWidget(QLabel("Camera Device:"))
        self.cam_combo = QComboBox()
        top_row.addWidget(self.cam_combo, 1)
        self.count_lbl = QLabel("Captured: 0 page(s)")
        self.count_lbl.setStyleSheet("font-weight: 700; color: #F9A8D4;")
        top_row.addWidget(self.count_lbl)
        layout.addLayout(top_row)

        if not HAS_QTMULTIMEDIA:
            err_lbl = QLabel(
                "PySide6 QtMultimedia is not available in this build.\n"
                "You can still import photos or scan from a Windows WIA scanner."
            )
            err_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            layout.addWidget(err_lbl, 1)
        else:
            self._cameras = QMediaDevices.videoInputs()
            if not self._cameras:
                err_lbl = QLabel(
                    "No camera / webcam was detected on this PC.\n"
                    "Connect a webcam or drop scanned photos/PDFs directly into the workspace."
                )
                err_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
                layout.addWidget(err_lbl, 1)
            else:
                for cam_info in self._cameras:
                    self.cam_combo.addItem(cam_info.description())
                self.video_widget = QVideoWidget()
                self.video_widget.setStyleSheet("background: #000000; border-radius: 10px;")
                layout.addWidget(self.video_widget, 1)
                self.cam_combo.currentIndexChanged.connect(self._start_camera_index)
                self._start_camera_index(0)

        btn_row = QHBoxLayout()
        cancel_btn = QPushButton("Cancel")
        cancel_btn.setObjectName("CancelBtn")
        cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(cancel_btn)
        btn_row.addStretch()

        self.capture_btn = QPushButton("Capture Page")
        self.capture_btn.setObjectName("CaptureBtn")
        self.capture_btn.setEnabled(bool(self._cameras))
        self.capture_btn.clicked.connect(self._capture_frame)
        btn_row.addWidget(self.capture_btn)

        self.done_btn = QPushButton("Done — Add Scans")
        self.done_btn.setObjectName("DoneBtn")
        self.done_btn.setEnabled(False)
        self.done_btn.clicked.connect(self.accept)
        btn_row.addWidget(self.done_btn)
        layout.addLayout(btn_row)

    def _start_camera_index(self, idx: int) -> None:
        self._stop_camera()
        if not HAS_QTMULTIMEDIA or not (0 <= idx < len(self._cameras)):
            return
        try:
            self._camera = QCamera(self._cameras[idx])
            self._image_capture = QImageCapture()
            self._session = QMediaCaptureSession()
            self._session.setCamera(self._camera)
            self._session.setVideoOutput(self.video_widget)
            self._session.setImageCapture(self._image_capture)
            self._image_capture.imageSaved.connect(self._on_image_saved)
            self._camera.start()
            self.capture_btn.setEnabled(True)
        except Exception:
            self.capture_btn.setEnabled(False)

    def _capture_frame(self) -> None:
        if not self._image_capture:
            return
        idx = len(self.captured_paths) + 1
        save_path = os.path.join(
            self._capture_dir, f"scan_page_{idx:03d}_{uuid.uuid4().hex[:6]}.jpg"
        )
        self._image_capture.captureToFile(save_path)

    def _on_image_saved(self, _req_id: int, file_path: str) -> None:
        if file_path and os.path.isfile(file_path):
            self.captured_paths.append(file_path)
            self.count_lbl.setText(f"Captured: {len(self.captured_paths)} page(s)")
            self.done_btn.setEnabled(True)

    def _stop_camera(self) -> None:
        try:
            if self._image_capture is not None:
                try:
                    self._image_capture.imageSaved.disconnect(self._on_image_saved)
                except Exception:
                    pass
            if self._camera is not None:
                self._camera.stop()
            self._session = None
            self._image_capture = None
            self._camera = None
        except Exception:
            pass

    def closeEvent(self, event) -> None:
        self._stop_camera()
        super().closeEvent(event)

    def accept(self) -> None:
        self._stop_camera()
        super().accept()

    def reject(self) -> None:
        self._stop_camera()
        shutil.rmtree(self._capture_dir, ignore_errors=True)
        self.captured_paths.clear()
        super().reject()


class _SingleFileHTTPHandler(http.server.BaseHTTPRequestHandler):
    """Serves strictly ONE local file at /<token> over the local Wi-Fi network."""

    target_file: str = ""
    token: str = ""

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        expected_prefix = f"/{self.token}"
        if not (parsed.path == expected_prefix or parsed.path.startswith(expected_prefix + "/")):
            self.send_response(404)
            self.end_headers()
            return
        if not self.target_file or not os.path.isfile(self.target_file):
            self.send_response(404)
            self.end_headers()
            return

        filename = os.path.basename(self.target_file)
        ascii_name = filename.encode("ascii", "ignore").decode("ascii").replace('"', "_") or "file.pdf"
        utf8_name = urllib.parse.quote(filename)
        file_size = os.path.getsize(self.target_file)

        self.send_response(200)
        self.send_header("Content-Type", "application/octet-stream")
        self.send_header(
            "Content-Disposition",
            f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{utf8_name}",
        )
        self.send_header("Content-Length", str(file_size))
        self.end_headers()
        with open(self.target_file, "rb") as fh:
            shutil.copyfileobj(fh, self.wfile)

    def log_message(self, format: str, *args) -> None:
        return


class ShareFileDialog(QDialog):
    """
    100% offline sharing hub for any saved PDF or output file:
      1. Copy file to clipboard (Ctrl+V directly into WhatsApp/Telegram/Slack/Teams/Outlook)
      2. Reveal in File Explorer
      3. Email (Outlook COM draft with file attached, or mailto fallback)
      4. Local Wi-Fi Phone Transfer (LAN-only ephemeral HTTP link + QR code if `qrcode` installed)
    """

    def __init__(self, target_path: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.target_path = os.path.normpath(os.path.abspath(target_path))
        self._server: Optional[http.server.ThreadingHTTPServer] = None
        self._server_thread: Optional[threading.Thread] = None
        self._lan_url: str = ""

        self.setWindowTitle("Share File (100% Offline)")
        self.setModal(True)
        self.setFixedWidth(480)
        self.setStyleSheet(
            """
            QDialog { background-color: #FFFFFF; color: #1E2433; }
            QLabel#ShareTitle { font-size: 16px; font-weight: 800; color: #1E2433; }
            QLabel#ShareSub { font-size: 12px; color: #647087; }
            QPushButton#ShareActionBtn {
                background-color: #F8FAFC; color: #1E2433; border: 1.5px solid #CBD5E1;
                border-radius: 10px; padding: 10px 14px; font-size: 13px; font-weight: 700;
                text-align: left;
            }
            QPushButton#ShareActionBtn:hover {
                border-color: #E5322D; background-color: #FFF5F5; color: #E5322D;
            }
            QPushButton#LanBtn {
                background-color: #2563EB; color: #FFFFFF; border: none;
                border-radius: 10px; padding: 10px 14px; font-size: 13px; font-weight: 700;
            }
            QPushButton#LanBtn:hover { background-color: #1D4ED8; }
            QPushButton#CloseBtn {
                background-color: #F1F5F9; color: #475569; border: none;
                border-radius: 8px; padding: 8px 18px; font-weight: 700;
            }
            """
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 18)
        layout.setSpacing(12)

        is_dir = os.path.isdir(self.target_path)
        title = QLabel("Share Output Folder" if is_dir else "Share Your File")
        title.setObjectName("ShareTitle")
        layout.addWidget(title)

        info_text = os.path.basename(self.target_path)
        if not is_dir and os.path.isfile(self.target_path):
            info_text += f"  •  {format_bytes(os.path.getsize(self.target_path))}"
        sub = QLabel(info_text)
        sub.setObjectName("ShareSub")
        sub.setToolTip(self.target_path)
        layout.addWidget(sub)

        copy_btn = QPushButton("Copy File to Clipboard  (Ctrl+V into Telegram / WhatsApp / Slack)")
        copy_btn.setObjectName("ShareActionBtn")
        copy_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        copy_btn.clicked.connect(self._copy_to_clipboard)
        layout.addWidget(copy_btn)

        reveal_btn = QPushButton("Show in File Explorer")
        reveal_btn.setObjectName("ShareActionBtn")
        reveal_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        reveal_btn.clicked.connect(self._reveal_in_explorer)
        layout.addWidget(reveal_btn)

        if not is_dir:
            email_btn = QPushButton("Send via Email (Outlook Draft / Mail App)")
            email_btn.setObjectName("ShareActionBtn")
            email_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            email_btn.clicked.connect(self._share_via_email)
            layout.addWidget(email_btn)

            lan_box = QFrame()
            lan_box.setStyleSheet(
                "background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 12px;"
            )
            lan_col = QVBoxLayout(lan_box)
            lan_col.setContentsMargins(14, 12, 14, 12)
            lan_col.setSpacing(8)

            lan_title = QLabel("Local Wi-Fi Phone Transfer (No Internet Used)")
            lan_title.setStyleSheet(
                "font-size: 12.5px; font-weight: 700; color: #1E2433; border: none;"
            )
            lan_col.addWidget(lan_title)

            self.lan_toggle_btn = QPushButton("Start Local Wi-Fi Link / QR Code")
            self.lan_toggle_btn.setObjectName("LanBtn")
            self.lan_toggle_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            self.lan_toggle_btn.clicked.connect(self._toggle_lan_server)
            lan_col.addWidget(self.lan_toggle_btn)

            self.qr_lbl = QLabel()
            self.qr_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.qr_lbl.setStyleSheet("border: none; background: transparent;")
            self.qr_lbl.hide()
            lan_col.addWidget(self.qr_lbl)

            self.lan_url_edit = QLineEdit()
            self.lan_url_edit.setReadOnly(True)
            self.lan_url_edit.hide()
            lan_col.addWidget(self.lan_url_edit)

            self.copy_link_btn = QPushButton("Copy Local URL")
            self.copy_link_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            self.copy_link_btn.clicked.connect(self._copy_lan_url)
            self.copy_link_btn.hide()
            lan_col.addWidget(self.copy_link_btn)

            layout.addWidget(lan_box)

        self.feedback_lbl = QLabel("")
        self.feedback_lbl.setWordWrap(True)
        self.feedback_lbl.setStyleSheet("font-size: 12px; font-weight: 600; color: #15803D;")
        self.feedback_lbl.hide()
        layout.addWidget(self.feedback_lbl)

        close_row = QHBoxLayout()
        close_row.addStretch()
        close_btn = QPushButton("Close")
        close_btn.setObjectName("CloseBtn")
        close_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        close_btn.clicked.connect(self.accept)
        close_row.addWidget(close_btn)
        layout.addLayout(close_row)

    def _set_feedback(self, msg: str, is_error: bool = False) -> None:
        color = "#DC2626" if is_error else "#15803D"
        self.feedback_lbl.setStyleSheet(f"font-size: 12px; font-weight: 600; color: {color};")
        self.feedback_lbl.setText(msg)
        self.feedback_lbl.show()

    def _copy_lan_url(self) -> None:
        if self._lan_url:
            QApplication.clipboard().setText(self._lan_url)
            self._set_feedback("Local URL copied to clipboard.")

    def _copy_to_clipboard(self) -> None:
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(self.target_path)])
        QApplication.clipboard().setMimeData(mime)
        self._set_feedback(
            "Copied! Press Ctrl+V inside WhatsApp, Telegram, Slack, Outlook, or Explorer."
        )

    def _reveal_in_explorer(self) -> None:
        try:
            if sys.platform == "win32":
                if os.path.isfile(self.target_path):
                    subprocess.Popen(["explorer", f"/select,{self.target_path}"])
                else:
                    os.startfile(self.target_path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", "-R", self.target_path])
            else:
                parent = (
                    self.target_path
                    if os.path.isdir(self.target_path)
                    else os.path.dirname(self.target_path)
                )
                subprocess.Popen(["xdg-open", parent])
        except Exception as exc:
            self._set_feedback(f"Could not open Explorer: {exc}", is_error=True)

    def _share_via_email(self) -> None:
        filename = os.path.basename(self.target_path)
        if sys.platform == "win32" and _is_module_available("win32com.client"):
            try:
                import win32com.client

                outlook = win32com.client.Dispatch("Outlook.Application")
                mail = outlook.CreateItem(0)
                mail.Subject = f"Shared PDF: {filename}"
                mail.Body = f"Please find attached {filename}."
                mail.Attachments.Add(self.target_path)
                mail.Display()
                self._set_feedback("Opened Outlook draft with the file attached.")
                return
            except Exception:
                pass

        self._copy_to_clipboard()
        subj = urllib.parse.quote(f"Shared PDF: {filename}")
        body = urllib.parse.quote(
            f"Sharing {filename} (press Ctrl+V in your email app to attach it)."
        )
        QDesktopServices.openUrl(QUrl(f"mailto:?subject={subj}&body={body}"))
        self._set_feedback("Opened mail app and copied file to clipboard (Ctrl+V to attach).")

    def _toggle_lan_server(self) -> None:
        if self._server is not None:
            self._stop_lan_server()
            self.lan_toggle_btn.setText("Start Local Wi-Fi Link / QR Code")
            self.qr_lbl.hide()
            self.lan_url_edit.hide()
            self.copy_link_btn.hide()
            self._set_feedback("Local Wi-Fi server stopped.")
            return

        token = uuid.uuid4().hex[:10]
        handler_cls = type(
            "ScopedSingleFileHandler",
            (_SingleFileHTTPHandler,),
            {"target_file": self.target_path, "token": token},
        )
        try:
            self._server = http.server.ThreadingHTTPServer(("0.0.0.0", 0), handler_cls)
            port = self._server.server_address[1]
            lan_ip = _get_local_lan_ip()
            quoted_name = urllib.parse.quote(os.path.basename(self.target_path))
            self._lan_url = f"http://{lan_ip}:{port}/{token}/{quoted_name}"

            self._server_thread = threading.Thread(
                target=self._server.serve_forever, daemon=True
            )
            self._server_thread.start()

            self.lan_url_edit.setText(self._lan_url)
            self.lan_url_edit.show()
            self.copy_link_btn.show()
            self.lan_toggle_btn.setText("Stop Local Wi-Fi Server")

            if _is_module_available("qrcode"):
                import qrcode

                qr = qrcode.QRCode(border=2, box_size=5)
                qr.add_data(self._lan_url)
                qr.make(fit=True)
                qr_pil = qr.make_image(fill_color="black", back_color="white").convert("RGB")
                data = qr_pil.tobytes("raw", "RGB")
                qimg = QImage(
                    data,
                    qr_pil.width,
                    qr_pil.height,
                    qr_pil.width * 3,
                    QImage.Format.Format_RGB888,
                ).copy()
                self.qr_lbl.setPixmap(
                    QPixmap.fromImage(qimg).scaled(165, 165, Qt.AspectRatioMode.KeepAspectRatio)
                )
                self.qr_lbl.show()
                self._set_feedback(
                    "Scan the QR code from a phone on the same Wi-Fi (close dialog when done)."
                )
            else:
                self._set_feedback(
                    "Local Wi-Fi link active! Open the URL on a phone on the same Wi-Fi "
                    "(install `qrcode[pil]` to also show a scannable QR code)."
                )
        except Exception as exc:
            self._stop_lan_server()
            self._set_feedback(f"Could not start local server: {exc}", is_error=True)

    def _stop_lan_server(self) -> None:
        srv = self._server
        thr = self._server_thread
        self._server = None
        self._server_thread = None
        if srv is not None:
            try:
                srv.shutdown()
                srv.server_close()
            except Exception:
                pass
        if thr is not None and thr.is_alive():
            try:
                thr.join(timeout=1.0)
            except Exception:
                pass

    def closeEvent(self, event) -> None:
        self._stop_lan_server()
        super().closeEvent(event)

    def accept(self) -> None:
        self._stop_lan_server()
        super().accept()

    def reject(self) -> None:
        self._stop_lan_server()
        super().reject()


class VisualToggleGroup(QWidget):
    """Segmented visual toggle button grid inspired by iLovePDF's sidebar controls."""

    changed = Signal(str)

    def __init__(
        self,
        options: List[Tuple[str, str, str]],
        default_key: str,
        columns: int = 2,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self._current = default_key
        self._buttons: Dict[str, QPushButton] = {}

        grid = QGridLayout(self)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(6)

        for idx, (key, title, subtitle) in enumerate(options):
            text = f"{title}\n{subtitle}" if subtitle else title
            btn = QPushButton(text)
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
            btn.setMinimumHeight(46 if subtitle else 36)
            btn.setObjectName("ToggleOptionBtn")
            btn.setChecked(key == default_key)
            btn.clicked.connect(lambda _checked=False, k=key: self._on_btn_clicked(k))
            self._buttons[key] = btn
            grid.addWidget(btn, idx // columns, idx % columns)

    def _on_btn_clicked(self, key: str) -> None:
        self.set_current_key(key)
        self.changed.emit(key)

    def current_key(self) -> str:
        return self._current

    def set_current_key(self, key: str) -> None:
        if key not in self._buttons:
            return
        self._current = key
        for k, btn in self._buttons.items():
            btn.setChecked(k == key)


class HomeToolCard(QFrame):
    """Modern clickable tool launcher card supporting direct drag-and-drop."""

    clicked = Signal(str)
    files_dropped = Signal(str, list)

    def __init__(self, spec: ToolSpec, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.spec = spec
        self.setAcceptDrops(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setObjectName("HomeToolCard")
        self.setMinimumHeight(82)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(14, 10, 14, 10)
        layout.setSpacing(12)

        icon_badge = QLabel()
        icon_badge.setFixedSize(44, 44)
        icon_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon_badge.setStyleSheet(
            f"background-color: {spec.badge_bg_hex}; border-radius: 11px; border: none;"
        )
        icon_badge.setPixmap(render_tool_icon(spec.tool_id, spec.accent_hex, 26))
        layout.addWidget(icon_badge)

        text_col = QVBoxLayout()
        text_col.setSpacing(2)
        title = QLabel(spec.title)
        title.setStyleSheet(
            "font-size: 14px; font-weight: 800; color: #1E2433; background: transparent; border: none;"
        )
        sub = QLabel(spec.subtitle)
        sub.setWordWrap(True)
        sub.setStyleSheet(
            "font-size: 11.5px; color: #647087; background: transparent; border: none;"
        )
        text_col.addWidget(title)
        text_col.addWidget(sub)
        layout.addLayout(text_col, 1)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit(self.spec.tool_id)
        super().mousePressEvent(event)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            self.setProperty("dragHover", True)
            self.style().unpolish(self)
            self.style().polish(self)
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self.setProperty("dragHover", False)
        self.style().unpolish(self)
        self.style().polish(self)
        super().dragLeaveEvent(event)

    def dropEvent(self, event) -> None:
        self.setProperty("dragHover", False)
        self.style().unpolish(self)
        self.style().polish(self)
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths:
            self.files_dropped.emit(self.spec.tool_id, paths)
            event.acceptProposedAction()


class DropZoneWidget(QFrame):
    """Empty-state workspace drop area prompting users to add or drag files."""

    add_clicked = Signal()
    files_dropped = Signal(list)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setObjectName("DropZone")

        col = QVBoxLayout(self)
        col.setAlignment(Qt.AlignmentFlag.AlignCenter)
        col.setSpacing(12)

        self.icon_lbl = QLabel()
        self.icon_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.icon_lbl.setStyleSheet("border: none; background: transparent;")
        col.addWidget(self.icon_lbl)

        self.title_lbl = QLabel("Drop Files Here")
        self.title_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.title_lbl.setStyleSheet(
            "font-size: 18px; font-weight: 800; color: #1E2433; border: none; background: transparent;"
        )
        col.addWidget(self.title_lbl)

        sub = QLabel("or click the button below to browse locally (100% offline)")
        sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        sub.setStyleSheet(
            "font-size: 13px; color: #647087; border: none; background: transparent;"
        )
        col.addWidget(sub)

        btn = QPushButton("Select Files")
        btn.setObjectName("PrimaryBtn")
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setFixedWidth(180)
        btn.clicked.connect(self.add_clicked.emit)
        col.addWidget(btn, 0, Qt.AlignmentFlag.AlignCenter)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths:
            self.files_dropped.emit(paths)
            event.acceptProposedAction()


class ThumbnailCard(QFrame):
    """Draggable preview card with thumbnail, live filter/rotation & quick actions."""

    move_requested = Signal(int, int)  # from_idx, to_idx
    rotate_requested = Signal(int)
    delete_requested = Signal(int)

    def __init__(self, index: int, item: WorkspaceItem, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.index = index
        self.item = item
        self._drag_start_pos: Optional[QPoint] = None
        self.setFixedSize(192, 246)
        self.setObjectName("ThumbCardHighlighted" if item.highlighted else "ThumbCard")
        self.setCursor(Qt.CursorShape.OpenHandCursor)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(9, 8, 9, 8)
        layout.setSpacing(6)

        # Header badge row (#index + optional rotation angle)
        top_row = QHBoxLayout()
        top_row.setContentsMargins(0, 0, 0, 0)
        idx_badge = QLabel(f"#{index + 1}")
        idx_badge.setStyleSheet(
            "background-color: #1E2433; color: #FFFFFF; font-size: 10.5px; "
            "font-weight: 700; padding: 2px 7px; border-radius: 6px; border: none;"
        )
        top_row.addWidget(idx_badge)
        top_row.addStretch()

        if item.rotation % 360 != 0:
            rot_badge = QLabel(f"{item.rotation % 360}°")
            rot_badge.setStyleSheet(
                "background-color: #E0E7FF; color: #4338CA; font-size: 10px; "
                "font-weight: 700; padding: 2px 6px; border-radius: 5px; border: none;"
            )
            top_row.addWidget(rot_badge)
        layout.addLayout(top_row)

        # Thumbnail preview container
        thumb_lbl = QLabel()
        thumb_lbl.setFixedSize(172, 148)
        thumb_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        thumb_lbl.setStyleSheet(
            "background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 8px;"
        )

        if item.thumbnail and not item.thumbnail.isNull():
            pm = item.thumbnail
            if item.scan_filter != "original":
                pm = apply_scan_filter_to_pixmap(
                    pm,
                    item.scan_filter,
                    item.scan_contrast,
                    item.scan_threshold,
                )
            if item.rotation % 360 != 0:
                pm = pm.transformed(
                    QTransform().rotate(item.rotation),
                    Qt.TransformationMode.SmoothTransformation,
                )
            scaled = pm.scaled(
                164,
                140,
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation,
            )
            thumb_lbl.setPixmap(scaled)
        else:
            thumb_lbl.setText("Loading…")
            thumb_lbl.setStyleSheet(
                "background-color: #F8FAFC; border: 1px solid #E2E8F0; "
                "border-radius: 8px; color: #94A3B8; font-size: 11px;"
            )
        layout.addWidget(thumb_lbl, 0, Qt.AlignmentFlag.AlignCenter)

        # Title & Meta
        title_lbl = QLabel(item.display_title)
        title_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_lbl.setToolTip(item.file_path)
        title_lbl.setStyleSheet(
            "font-size: 11.5px; font-weight: 700; color: #1E2433; border: none; background: transparent;"
        )
        layout.addWidget(title_lbl)

        meta_lbl = QLabel(item.display_meta)
        meta_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        meta_lbl.setStyleSheet(
            "font-size: 10px; color: #647087; border: none; background: transparent;"
        )
        layout.addWidget(meta_lbl)

        # Action toolbar
        btn_row = QHBoxLayout()
        btn_row.setSpacing(4)
        btn_row.setContentsMargins(0, 0, 0, 0)

        def make_btn(label: str, tip: str, danger: bool = False) -> QPushButton:
            b = QPushButton(label)
            b.setToolTip(tip)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFixedHeight(25)
            b.setObjectName("CardDangerBtn" if danger else "CardToolBtn")
            return b

        left_btn = make_btn("←", "Move earlier")
        left_btn.clicked.connect(lambda: self.move_requested.emit(self.index, self.index - 1))
        btn_row.addWidget(left_btn)

        right_btn = make_btn("→", "Move later")
        right_btn.clicked.connect(lambda: self.move_requested.emit(self.index, self.index + 1))
        btn_row.addWidget(right_btn)

        if item.kind != "office_doc":
            rot_btn = make_btn("↻", "Rotate 90° clockwise")
            rot_btn.clicked.connect(lambda: self.rotate_requested.emit(self.index))
            btn_row.addWidget(rot_btn)

        del_btn = make_btn("✕", "Remove item", danger=True)
        del_btn.clicked.connect(lambda: self.delete_requested.emit(self.index))
        btn_row.addWidget(del_btn)

        layout.addLayout(btn_row)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_start_pos = event.position().toPoint()
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        if (
            self._drag_start_pos is not None
            and (event.buttons() & Qt.MouseButton.LeftButton)
            and (event.position().toPoint() - self._drag_start_pos).manhattanLength()
            >= QApplication.startDragDistance()
        ):
            drag = QDrag(self)
            mime = QMimeData()
            mime.setData(CARD_MIME_TYPE, str(self.index).encode("utf-8"))
            drag.setMimeData(mime)
            drag.setPixmap(self.grab())
            drag.setHotSpot(event.position().toPoint())
            self._drag_start_pos = None
            drag.exec(Qt.DropAction.MoveAction)
            return
        super().mouseMoveEvent(event)


class AddMoreCard(QFrame):
    """Dashed '+' card placed at the end of the thumbnail grid to quickly add files."""

    clicked = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setFixedSize(192, 246)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setObjectName("AddMoreCard")

        col = QVBoxLayout(self)
        col.setAlignment(Qt.AlignmentFlag.AlignCenter)
        col.setSpacing(6)
        plus = QLabel("+")
        plus.setAlignment(Qt.AlignmentFlag.AlignCenter)
        plus.setStyleSheet(
            "font-size: 40px; font-weight: 300; color: #E5322D; border: none; background: transparent;"
        )
        lbl = QLabel("Add more files")
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl.setStyleSheet(
            "font-size: 12.5px; font-weight: 700; color: #475569; border: none; background: transparent;"
        )
        col.addWidget(plus)
        col.addWidget(lbl)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
        super().mousePressEvent(event)


class ThumbnailGridWidget(QScrollArea):
    """Responsive thumbnail grid supporting external file drops and card drag-reordering."""

    files_dropped = Signal(list)
    card_reordered = Signal(int, int)  # from_idx, to_idx
    add_clicked = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWidgetResizable(True)
        self.setAcceptDrops(True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setObjectName("GridScroll")

        self._host = QWidget()
        self._host.setStyleSheet("background: transparent;")
        self._grid = QGridLayout(self._host)
        self._grid.setContentsMargins(16, 16, 16, 16)
        self._grid.setSpacing(14)
        self._grid.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.setWidget(self._host)

        self._cards: List[ThumbnailCard] = []
        self._add_card: Optional[AddMoreCard] = None
        self._last_cols: int = 0

    def compute_columns(self) -> int:
        avail = max(220, self.viewport().width() - 32)
        return max(1, avail // (192 + 14))

    def set_cards(self, cards: List[ThumbnailCard]) -> None:
        while self._grid.count():
            w = self._grid.takeAt(0).widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()

        self._cards = cards
        cols = self.compute_columns()
        self._last_cols = cols
        for idx, card in enumerate(cards):
            self._grid.addWidget(card, idx // cols, idx % cols)

        self._add_card = AddMoreCard()
        self._add_card.clicked.connect(self.add_clicked.emit)
        pos = len(cards)
        self._grid.addWidget(self._add_card, pos // cols, pos % cols)

    def _relayout_existing(self) -> None:
        if not self._cards and self._add_card is None:
            return
        cols = self.compute_columns()
        if cols == self._last_cols:
            return
        self._last_cols = cols
        while self._grid.count():
            self._grid.takeAt(0)
        for idx, card in enumerate(self._cards):
            self._grid.addWidget(card, idx // cols, idx % cols)
        if self._add_card is not None:
            pos = len(self._cards)
            self._grid.addWidget(self._add_card, pos // cols, pos % cols)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._relayout_existing()

    def dragEnterEvent(self, event) -> None:
        mime = event.mimeData()
        if mime.hasFormat(CARD_MIME_TYPE) or mime.hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event) -> None:
        mime = event.mimeData()
        if mime.hasFormat(CARD_MIME_TYPE) or mime.hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:
        mime = event.mimeData()
        if mime.hasFormat(CARD_MIME_TYPE):
            try:
                src_idx = int(bytes(mime.data(CARD_MIME_TYPE)).decode("utf-8"))
            except Exception:
                event.ignore()
                return
            drop_pos = self._host.mapFromParent(event.position().toPoint())
            # Also account for scrollbars
            drop_pos = self._host.mapFrom(self.viewport(), event.position().toPoint())
            dst_idx = self._nearest_card_index(drop_pos)
            if 0 <= src_idx < len(self._cards) and 0 <= dst_idx < len(self._cards) and src_idx != dst_idx:
                self.card_reordered.emit(src_idx, dst_idx)
            event.acceptProposedAction()
            return

        if mime.hasUrls():
            paths = [u.toLocalFile() for u in mime.urls() if u.isLocalFile()]
            if paths:
                self.files_dropped.emit(paths)
                event.acceptProposedAction()

    def _nearest_card_index(self, pt: QPoint) -> int:
        if not self._cards:
            return 0
        best_idx = 0
        best_dist = float("inf")
        for idx, card in enumerate(self._cards):
            center = card.geometry().center()
            dist = (center.x() - pt.x()) ** 2 + (center.y() - pt.y()) ** 2
            if dist < best_dist:
                best_dist = dist
                best_idx = idx
        return best_idx


# ============================================================================
# 7. MAIN WINDOW (COMPACT HOME LAUNCHER + SPLIT-PANE WORKSPACE)
# ============================================================================


APP_STYLESHEET = """
QMainWindow { background-color: #F4F6FA; }
QWidget { font-family: "Segoe UI", "Inter", Arial, sans-serif; color: #1E2433; }

QFrame#HomeToolCard {
    background-color: #FFFFFF;
    border: 1.5px solid #E2E8F0;
    border-radius: 14px;
}
QFrame#HomeToolCard:hover {
    border-color: #E5322D;
    background-color: #FFFBFB;
}
QFrame#HomeToolCard[dragHover="true"] {
    border: 2px dashed #E5322D;
    background-color: #FFF5F5;
}

QFrame#TopBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #E2E8F0;
}
QFrame#Sidebar {
    background-color: #FFFFFF;
    border-left: 1px solid #E2E8F0;
}
QFrame#DropZone {
    background-color: #FFFFFF;
    border: 2px dashed #CBD5E1;
    border-radius: 16px;
}
QScrollArea#GridScroll {
    background-color: #EEF1F6;
}

QFrame#ThumbCard {
    background-color: #FFFFFF;
    border: 1.5px solid #E2E8F0;
    border-radius: 12px;
}
QFrame#ThumbCard:hover {
    border-color: #94A3B8;
}
QFrame#ThumbCardHighlighted {
    background-color: #FFFBFB;
    border: 2.5px solid #E5322D;
    border-radius: 12px;
}
QFrame#AddMoreCard {
    background-color: #F8FAFC;
    border: 2px dashed #CBD5E1;
    border-radius: 12px;
}
QFrame#AddMoreCard:hover {
    border-color: #E5322D;
    background-color: #FFF5F5;
}

QLabel#SectionHeader {
    font-size: 12px;
    font-weight: 800;
    color: #334155;
}

QPushButton#PrimaryBtn {
    background-color: #E5322D;
    color: #FFFFFF;
    border: none;
    border-radius: 10px;
    padding: 11px 20px;
    font-size: 14px;
    font-weight: 800;
}
QPushButton#PrimaryBtn:hover { background-color: #C8231E; }
QPushButton#PrimaryBtn:disabled { background-color: #CBD5E1; color: #64748B; }

QPushButton#BackBtn {
    background-color: #F1F5F9;
    color: #1E2433;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    padding: 6px 14px;
    font-size: 13px;
    font-weight: 700;
}
QPushButton#BackBtn:hover { background-color: #E2E8F0; }

QPushButton#TopActionBtn {
    background-color: #F8FAFC;
    color: #1E2433;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    padding: 7px 12px;
    font-size: 12.5px;
    font-weight: 700;
}
QPushButton#TopActionBtn:hover {
    border-color: #E5322D;
    color: #E5322D;
    background-color: #FFF5F5;
}

QPushButton#ToggleOptionBtn {
    background-color: #F8FAFC;
    color: #334155;
    border: 1.5px solid #CBD5E1;
    border-radius: 9px;
    padding: 5px 6px;
    font-size: 11.5px;
    font-weight: 700;
}
QPushButton#ToggleOptionBtn:hover {
    border-color: #94A3B8;
}
QPushButton#ToggleOptionBtn:checked {
    background-color: #FFF1F0;
    color: #D92B26;
    border: 2px solid #E5322D;
}

QPushButton#CardToolBtn {
    background-color: #F1F5F9;
    color: #334155;
    border: 1px solid #E2E8F0;
    border-radius: 6px;
    font-size: 12px;
    font-weight: 700;
}
QPushButton#CardToolBtn:hover { background-color: #E2E8F0; }

QPushButton#CardDangerBtn {
    background-color: #FEF2F2;
    color: #DC2626;
    border: 1px solid #FECACA;
    border-radius: 6px;
    font-size: 11.5px;
    font-weight: 700;
}
QPushButton#CardDangerBtn:hover { background-color: #FEE2E2; }

QLineEdit {
    background-color: #F8FAFC;
    border: 1.5px solid #CBD5E1;
    border-radius: 8px;
    padding: 7px 10px;
    font-size: 13px;
}
QLineEdit:focus {
    border-color: #E5322D;
    background-color: #FFFFFF;
}
QCheckBox {
    font-size: 12.5px;
    color: #334155;
    spacing: 7px;
}
"""


class MainWindow(QMainWindow):
    """Main application window hosting the Home Launcher and Split-Pane Workspace."""

    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.setStyleSheet(APP_STYLESHEET)
        self.setAcceptDrops(True)

        self.active_tool: Optional[ToolSpec] = None
        self.items: List[WorkspaceItem] = []
        self.merge_view_mode: str = "doc"  # "doc" | "page"
        self.original_page_count: int = 0
        self.last_output_target: str = ""
        self.office_engines = detect_office_engines()
        self.worker: Optional[ProcessingWorker] = None
        self.thread_pool = QThreadPool.globalInstance()
        self._closing: bool = False

        # Debounce timer for live scan filter slider updates
        self._scan_debounce = QTimer(self)
        self._scan_debounce.setSingleShot(True)
        self._scan_debounce.setInterval(120)
        self._scan_debounce.timeout.connect(self._apply_scan_settings_now)

        self.stack = QStackedWidget()
        self.setCentralWidget(self.stack)

        self.home_page = self._build_home_page()
        self.workspace_page = self._build_workspace_page()
        self.stack.addWidget(self.home_page)
        self.stack.addWidget(self.workspace_page)

        self._enter_home_mode()

    # ------------------------------------------------------------------------
    # Home Screen (Compact Tool Launcher)
    # ------------------------------------------------------------------------
    def _build_home_page(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)
        outer.setContentsMargins(28, 22, 28, 18)
        outer.setSpacing(14)

        header = QVBoxLayout()
        header.setSpacing(4)
        brand = QLabel(APP_NAME)
        brand.setAlignment(Qt.AlignmentFlag.AlignCenter)
        brand.setStyleSheet("font-size: 24px; font-weight: 800; color: #1E2433;")
        sub = QLabel(APP_SUBTITLE)
        sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        sub.setStyleSheet("font-size: 13px; color: #647087;")
        header.addWidget(brand)
        header.addWidget(sub)
        outer.addLayout(header)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setStyleSheet("QScrollArea { background: transparent; }")
        grid_host = QWidget()
        grid_host.setStyleSheet("background: transparent;")
        grid = QGridLayout(grid_host)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(11)
        for idx, spec in enumerate(TOOLS):
            card = HomeToolCard(spec)
            card.clicked.connect(self._on_home_tool_clicked)
            card.files_dropped.connect(self._on_home_tool_dropped)
            grid.addWidget(card, idx // 2, idx % 2)
        scroll.setWidget(grid_host)
        outer.addWidget(scroll, 1)

        footer_lbl = QLabel(
            "Tip: Click any tool to select files, or drag & drop PDFs, images, or Office docs onto a card."
        )
        footer_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        footer_lbl.setStyleSheet("font-size: 12px; color: #7B879E;")
        outer.addWidget(footer_lbl)
        return page

    # ------------------------------------------------------------------------
    # Split-Pane Workspace
    # ------------------------------------------------------------------------
    def _build_workspace_page(self) -> QWidget:
        page = QWidget()
        root = QVBoxLayout(page)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Top Bar
        topbar = QFrame()
        topbar.setObjectName("TopBar")
        topbar.setFixedHeight(56)
        tb = QHBoxLayout(topbar)
        tb.setContentsMargins(16, 0, 16, 0)
        tb.setSpacing(10)

        self.back_btn = QPushButton("← Back")
        self.back_btn.setObjectName("BackBtn")
        self.back_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.back_btn.clicked.connect(self._enter_home_mode)
        tb.addWidget(self.back_btn)

        self.ws_tool_icon = QLabel()
        tb.addWidget(self.ws_tool_icon)

        self.ws_tool_title = QLabel("")
        self.ws_tool_title.setStyleSheet("font-size: 16px; font-weight: 800; color: #1E2433;")
        tb.addWidget(self.ws_tool_title)

        self.item_count_lbl = QLabel("")
        self.item_count_lbl.setStyleSheet(
            "font-size: 12px; font-weight: 600; color: #647087; margin-left: 6px;"
        )
        tb.addWidget(self.item_count_lbl)

        tb.addStretch()

        self.merge_view_btn = QPushButton("Switch to Page View")
        self.merge_view_btn.setObjectName("TopActionBtn")
        self.merge_view_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.merge_view_btn.clicked.connect(self._toggle_merge_view_mode)
        self.merge_view_btn.hide()
        tb.addWidget(self.merge_view_btn)

        add_top_btn = QPushButton("+ Add Files")
        add_top_btn.setObjectName("TopActionBtn")
        add_top_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        add_top_btn.clicked.connect(self._prompt_add_files)
        tb.addWidget(add_top_btn)

        clear_btn = QPushButton("Clear")
        clear_btn.setObjectName("TopActionBtn")
        clear_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        clear_btn.clicked.connect(self._clear_workspace_items)
        tb.addWidget(clear_btn)

        root.addWidget(topbar)

        # Body Split (Left Preview Grid + Right Settings Sidebar)
        body = QHBoxLayout()
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(0)

        self.preview_stack = QStackedWidget()
        drop_host = QWidget()
        drop_host.setStyleSheet("background-color: #EEF1F6;")
        dh_layout = QVBoxLayout(drop_host)
        dh_layout.setContentsMargins(28, 28, 28, 28)
        self.dropzone = DropZoneWidget()
        self.dropzone.add_clicked.connect(self._prompt_add_files)
        self.dropzone.files_dropped.connect(self._ingest_file_paths)
        dh_layout.addWidget(self.dropzone)
        self.dropzone_icon = self.dropzone.icon_lbl
        self.dropzone_title = self.dropzone.title_lbl

        self.thumb_grid = ThumbnailGridWidget()
        self.thumb_grid.files_dropped.connect(self._ingest_file_paths)
        self.thumb_grid.card_reordered.connect(self._move_item)
        self.thumb_grid.add_clicked.connect(self._prompt_add_files)

        self.preview_stack.addWidget(drop_host)
        self.preview_stack.addWidget(self.thumb_grid)
        body.addWidget(self.preview_stack, 1)

        # Right Options Sidebar
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(340)
        sb_layout = QVBoxLayout(sidebar)
        sb_layout.setContentsMargins(18, 16, 18, 16)
        sb_layout.setSpacing(12)

        opts_title = QLabel("Tool Options")
        opts_title.setStyleSheet("font-size: 15px; font-weight: 800; color: #1E2433;")
        sb_layout.addWidget(opts_title)

        opts_scroll = QScrollArea()
        opts_scroll.setWidgetResizable(True)
        opts_scroll.setFrameShape(QFrame.Shape.NoFrame)
        opts_scroll.setStyleSheet("QScrollArea { background: transparent; }")

        self.options_stack = QStackedWidget()
        self.options_stack.setStyleSheet("background: transparent;")
        self.option_panels: Dict[str, QWidget] = {
            "images_to_pdf": self._build_opts_images_to_pdf(),
            "pdf_to_images": self._build_opts_pdf_to_images(),
            "merge_pdf": self._build_opts_merge_pdf(),
            "split_pdf": self._build_opts_split_pdf(),
            "organize_pdf": self._build_opts_organize_pdf(),
            "compress_pdf": self._build_opts_compress_pdf(),
            "security_pdf": self._build_opts_security_pdf(),
            "combine_pdf_images": self._build_opts_combine_pdf_images(),
            "office_convert": self._build_opts_office_convert(),
            "scan_pdf": self._build_opts_scan_pdf(),
        }
        for spec in TOOLS:
            self.options_stack.addWidget(self.option_panels[spec.tool_id])

        opts_scroll.setWidget(self.options_stack)
        sb_layout.addWidget(opts_scroll, 1)

        # Inline Status / Progress Banner
        self.status_banner = QFrame()
        self.status_banner.setStyleSheet(
            "background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 10px;"
        )
        banner_col = QVBoxLayout(self.status_banner)
        banner_col.setContentsMargins(12, 10, 12, 10)
        banner_col.setSpacing(6)

        self.status_lbl = QLabel("")
        self.status_lbl.setWordWrap(True)
        self.status_lbl.setStyleSheet(
            "font-size: 12px; font-weight: 600; color: #334155; border: none;"
        )
        banner_col.addWidget(self.status_lbl)

        out_btn_row = QHBoxLayout()
        out_btn_row.setContentsMargins(0, 0, 0, 0)
        out_btn_row.setSpacing(6)

        self.open_output_btn = QPushButton("Open Output")
        self.open_output_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.open_output_btn.setStyleSheet(
            "background-color: #16A34A; color: #FFFFFF; border: none; border-radius: 7px; "
            "padding: 6px 10px; font-size: 12px; font-weight: 700;"
        )
        self.open_output_btn.clicked.connect(self._open_last_output)
        self.open_output_btn.hide()
        out_btn_row.addWidget(self.open_output_btn, 1)

        self.share_output_btn = QPushButton("Share…")
        self.share_output_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.share_output_btn.setStyleSheet(
            "background-color: #2563EB; color: #FFFFFF; border: none; border-radius: 7px; "
            "padding: 6px 12px; font-size: 12px; font-weight: 700;"
        )
        self.share_output_btn.clicked.connect(self._open_share_dialog)
        self.share_output_btn.hide()
        out_btn_row.addWidget(self.share_output_btn)

        banner_col.addLayout(out_btn_row)
        self.status_banner.hide()
        sb_layout.addWidget(self.status_banner)

        # Prominent Convert / Save Button
        self.convert_btn = QPushButton("Convert & Save")
        self.convert_btn.setObjectName("PrimaryBtn")
        self.convert_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.convert_btn.setMinimumHeight(46)
        self.convert_btn.setEnabled(False)
        self.convert_btn.clicked.connect(self._on_convert_clicked)
        sb_layout.addWidget(self.convert_btn)

        body.addWidget(sidebar)
        root.addLayout(body, 1)
        return page

    # ------------------------------------------------------------------------
    # Per-Tool Option Panels
    # ------------------------------------------------------------------------
    def _build_opts_images_to_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(13)

        l1 = QLabel("Page Orientation")
        l1.setObjectName("SectionHeader")
        col.addWidget(l1)
        self.img_orientation = VisualToggleGroup(
            [("portrait", "Portrait", "Vertical"), ("landscape", "Landscape", "Horizontal")],
            default_key="portrait",
            columns=2,
        )
        col.addWidget(self.img_orientation)

        l2 = QLabel("Page Size")
        l2.setObjectName("SectionHeader")
        col.addWidget(l2)
        self.img_pagesize = VisualToggleGroup(
            [
                ("a4", "A4", "210×297 mm"),
                ("letter", "Letter", "8.5×11 in"),
                ("fit", "Fit Image", "Original size"),
            ],
            default_key="a4",
            columns=3,
        )
        col.addWidget(self.img_pagesize)

        l3 = QLabel("Margin")
        l3.setObjectName("SectionHeader")
        col.addWidget(l3)
        self.img_margin = VisualToggleGroup(
            [("none", "No Margin", "0 mm"), ("small", "Small", "8 mm"), ("big", "Big", "19 mm")],
            default_key="none",
            columns=3,
        )
        col.addWidget(self.img_margin)

        self.img_merge_chk = QCheckBox("Merge all images into one PDF file")
        self.img_merge_chk.setChecked(True)
        col.addWidget(self.img_merge_chk)

        col.addStretch()
        return panel

    def _build_opts_pdf_to_images(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(13)

        l1 = QLabel("Image Format")
        l1.setObjectName("SectionHeader")
        col.addWidget(l1)
        self.pdf2img_fmt = VisualToggleGroup(
            [("png", "PNG", "Lossless crisp"), ("jpg", "JPG", "Compact size")],
            default_key="png",
            columns=2,
        )
        self.pdf2img_fmt.changed.connect(
            lambda fmt: self.pdf2img_jpg_box.setVisible(fmt == "jpg")
        )
        col.addWidget(self.pdf2img_fmt)

        l2 = QLabel("Output Resolution (DPI)")
        l2.setObjectName("SectionHeader")
        col.addWidget(l2)
        self.pdf2img_dpi = VisualToggleGroup(
            [("96", "96 DPI", "Screen"), ("150", "150 DPI", "Balanced"), ("300", "300 DPI", "Print")],
            default_key="150",
            columns=3,
        )
        col.addWidget(self.pdf2img_dpi)

        self.pdf2img_jpg_box = QWidget()
        jb = QVBoxLayout(self.pdf2img_jpg_box)
        jb.setContentsMargins(0, 0, 0, 0)
        jb.setSpacing(4)
        self.pdf2img_q_lbl = QLabel("JPG Quality: 90%")
        self.pdf2img_q_lbl.setObjectName("SectionHeader")
        jb.addWidget(self.pdf2img_q_lbl)
        self.pdf2img_q_slider = QSlider(Qt.Orientation.Horizontal)
        self.pdf2img_q_slider.setRange(30, 100)
        self.pdf2img_q_slider.setValue(90)
        self.pdf2img_q_slider.valueChanged.connect(
            lambda v: self.pdf2img_q_lbl.setText(f"JPG Quality: {v}%")
        )
        jb.addWidget(self.pdf2img_q_slider)
        self.pdf2img_jpg_box.hide()
        col.addWidget(self.pdf2img_jpg_box)

        col.addStretch()
        return panel

    def _build_opts_merge_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(12)

        info = QLabel(
            "Drag cards in the preview grid (or use ← / → buttons) to set the exact order. "
            "Use 'Switch to Page View' in the top bar to interleave individual pages."
        )
        info.setWordWrap(True)
        info.setStyleSheet(
            "background-color: #FFF7ED; color: #9A3412; border: 1px solid #FED7AA; "
            "border-radius: 8px; padding: 10px; font-size: 12px;"
        )
        col.addWidget(info)

        self.merge_bookmarks_chk = QCheckBox("Preserve internal links & outlines")
        self.merge_bookmarks_chk.setChecked(True)
        col.addWidget(self.merge_bookmarks_chk)

        col.addStretch()
        return panel

    def _build_opts_split_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(12)

        l1 = QLabel("Split Mode")
        l1.setObjectName("SectionHeader")
        col.addWidget(l1)
        self.split_mode_toggle = VisualToggleGroup(
            [("ranges", "Page Ranges", "e.g. 1-3, 5"), ("burst", "Burst All", "1 PDF / page")],
            default_key="ranges",
            columns=2,
        )
        self.split_mode_toggle.changed.connect(self._on_split_mode_changed)
        col.addWidget(self.split_mode_toggle)

        self.split_ranges_box = QWidget()
        rb = QVBoxLayout(self.split_ranges_box)
        rb.setContentsMargins(0, 0, 0, 0)
        rb.setSpacing(8)
        rlbl = QLabel("Pages / Ranges to Extract")
        rlbl.setObjectName("SectionHeader")
        rb.addWidget(rlbl)
        self.split_range_edit = QLineEdit()
        self.split_range_edit.setPlaceholderText("e.g. 1-3, 5, 7-9")
        self.split_range_edit.textChanged.connect(self._update_split_highlights)
        rb.addWidget(self.split_range_edit)

        self.split_merge_chk = QCheckBox("Merge extracted ranges into one PDF")
        self.split_merge_chk.setChecked(True)
        rb.addWidget(self.split_merge_chk)

        tip = QLabel("Matched pages are highlighted with a red border in the preview grid.")
        tip.setWordWrap(True)
        tip.setStyleSheet("font-size: 11.5px; color: #647087;")
        rb.addWidget(tip)
        col.addWidget(self.split_ranges_box)

        col.addStretch()
        return panel

    def _on_split_mode_changed(self, mode: str) -> None:
        self.split_ranges_box.setVisible(mode == "ranges")
        self._update_split_highlights()

    def _update_split_highlights(self) -> None:
        if not self.active_tool or self.active_tool.tool_id != "split_pdf":
            return
        matched: Set[int] = set()
        if self.split_mode_toggle.current_key() == "ranges" and self.items:
            try:
                groups = parse_page_ranges(self.split_range_edit.text(), len(self.items))
                for g in groups:
                    matched.update(g)
            except ValueError:
                matched.clear()
        changed = False
        for idx, it in enumerate(self.items):
            should = idx in matched
            if it.highlighted != should:
                it.highlighted = should
                changed = True
        if changed:
            self._rebuild_preview_grid()

    def _build_opts_organize_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(10)

        lbl = QLabel("Batch Actions")
        lbl.setObjectName("SectionHeader")
        col.addWidget(lbl)

        row = QHBoxLayout()
        rot_l = QPushButton("↺ Rotate All Left")
        rot_l.setObjectName("TopActionBtn")
        rot_l.setCursor(Qt.CursorShape.PointingHandCursor)
        rot_l.clicked.connect(lambda: self._rotate_all(-90))
        row.addWidget(rot_l)

        rot_r = QPushButton("↻ Rotate All Right")
        rot_r.setObjectName("TopActionBtn")
        rot_r.setCursor(Qt.CursorShape.PointingHandCursor)
        rot_r.clicked.connect(lambda: self._rotate_all(90))
        row.addWidget(rot_r)
        col.addLayout(row)

        reset_btn = QPushButton("Reset All Rotations")
        reset_btn.setObjectName("TopActionBtn")
        reset_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        reset_btn.clicked.connect(self._reset_all_rotations)
        col.addWidget(reset_btn)

        tip = QLabel(
            "Drag page cards to reorder them, click ↻ on any card to rotate it individually, "
            "or click ✕ to remove unwanted pages."
        )
        tip.setWordWrap(True)
        tip.setStyleSheet(
            "background-color: #EEF2FF; color: #3730A3; border: 1px solid #C7D2FE; "
            "border-radius: 8px; padding: 10px; font-size: 12px;"
        )
        col.addWidget(tip)
        col.addStretch()
        return panel

    def _rotate_all(self, delta_deg: int) -> None:
        if not self.items:
            return
        for it in self.items:
            if it.kind != "office_doc":
                it.rotation = (it.rotation + delta_deg) % 360
        self._rebuild_preview_grid()

    def _reset_all_rotations(self) -> None:
        if not self.items:
            return
        for it in self.items:
            it.rotation = 0
        self._rebuild_preview_grid()

    def _build_opts_compress_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(12)

        self.comp_q_lbl = QLabel("Image Quality: 65% (Balanced)")
        self.comp_q_lbl.setObjectName("SectionHeader")
        col.addWidget(self.comp_q_lbl)
        self.comp_q_slider = QSlider(Qt.Orientation.Horizontal)
        self.comp_q_slider.setRange(15, 95)
        self.comp_q_slider.setValue(65)
        self.comp_q_slider.valueChanged.connect(self._on_compress_slider_changed)
        col.addWidget(self.comp_q_slider)

        l2 = QLabel("Target Image Resolution")
        l2.setObjectName("SectionHeader")
        col.addWidget(l2)
        self.comp_dpi_toggle = VisualToggleGroup(
            [
                ("96", "Small", "96 DPI"),
                ("150", "Balanced", "150 DPI"),
                ("200", "High", "200 DPI"),
            ],
            default_key="150",
            columns=3,
        )
        col.addWidget(self.comp_dpi_toggle)

        self.comp_gray_chk = QCheckBox("Convert embedded images to grayscale")
        self.comp_gray_chk.setChecked(False)
        col.addWidget(self.comp_gray_chk)

        col.addStretch()
        return panel

    def _on_compress_slider_changed(self, value: int) -> None:
        if value <= 35:
            tag = "Extreme compression"
        elif value <= 70:
            tag = "Balanced"
        else:
            tag = "High quality"
        self.comp_q_lbl.setText(f"Image Quality: {value}% ({tag})")

    def _build_opts_security_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(12)

        l1 = QLabel("Action")
        l1.setObjectName("SectionHeader")
        col.addWidget(l1)
        self.sec_mode_toggle = VisualToggleGroup(
            [("protect", "Protect PDF", "Add password"), ("unlock", "Unlock PDF", "Remove lock")],
            default_key="protect",
            columns=2,
        )
        self.sec_mode_toggle.changed.connect(self._on_security_mode_changed)
        col.addWidget(self.sec_mode_toggle)

        self.sec_pwd_lbl = QLabel("Set Document Password")
        self.sec_pwd_lbl.setObjectName("SectionHeader")
        col.addWidget(self.sec_pwd_lbl)
        self.sec_pwd_edit = QLineEdit()
        self.sec_pwd_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.sec_pwd_edit.setPlaceholderText("Enter password…")
        col.addWidget(self.sec_pwd_edit)

        show_pwd_chk = QCheckBox("Show password")
        show_pwd_chk.toggled.connect(
            lambda checked: self.sec_pwd_edit.setEchoMode(
                QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
            )
        )
        col.addWidget(show_pwd_chk)

        self.sec_protect_box = QWidget()
        pb = QVBoxLayout(self.sec_protect_box)
        pb.setContentsMargins(0, 0, 0, 0)
        pb.setSpacing(8)
        elbl = QLabel("Encryption Strength")
        elbl.setObjectName("SectionHeader")
        pb.addWidget(elbl)
        self.sec_enc_toggle = VisualToggleGroup(
            [("aes256", "AES-256", "Strongest"), ("aes128", "AES-128", "Compatible")],
            default_key="aes256",
            columns=2,
        )
        pb.addWidget(self.sec_enc_toggle)

        plbl = QLabel("Permissions")
        plbl.setObjectName("SectionHeader")
        pb.addWidget(plbl)
        self.sec_print_chk = QCheckBox("Allow printing")
        self.sec_print_chk.setChecked(True)
        self.sec_copy_chk = QCheckBox("Allow copying text & images")
        self.sec_copy_chk.setChecked(False)
        self.sec_edit_chk = QCheckBox("Allow editing & annotations")
        self.sec_edit_chk.setChecked(False)
        pb.addWidget(self.sec_print_chk)
        pb.addWidget(self.sec_copy_chk)
        pb.addWidget(self.sec_edit_chk)
        col.addWidget(self.sec_protect_box)

        col.addStretch()
        return panel

    def _on_security_mode_changed(self, mode: str) -> None:
        is_protect = mode == "protect"
        self.sec_protect_box.setVisible(is_protect)
        self.sec_pwd_lbl.setText(
            "Set Document Password" if is_protect else "Current PDF Password (if locked)"
        )

    def _build_opts_combine_pdf_images(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(13)

        l1 = QLabel("Image Page Orientation")
        l1.setObjectName("SectionHeader")
        col.addWidget(l1)
        self.combo_orientation = VisualToggleGroup(
            [("portrait", "Portrait", "Vertical"), ("landscape", "Landscape", "Horizontal")],
            default_key="portrait",
            columns=2,
        )
        col.addWidget(self.combo_orientation)

        l2 = QLabel("Image Page Size")
        l2.setObjectName("SectionHeader")
        col.addWidget(l2)
        self.combo_pagesize = VisualToggleGroup(
            [
                ("a4", "A4", "210×297 mm"),
                ("letter", "Letter", "8.5×11 in"),
                ("fit", "Fit Image", "Original size"),
            ],
            default_key="a4",
            columns=3,
        )
        col.addWidget(self.combo_pagesize)

        l3 = QLabel("Image Page Margin")
        l3.setObjectName("SectionHeader")
        col.addWidget(l3)
        self.combo_margin = VisualToggleGroup(
            [("none", "No Margin", "0 mm"), ("small", "Small", "8 mm"), ("big", "Big", "19 mm")],
            default_key="none",
            columns=3,
        )
        col.addWidget(self.combo_margin)

        self.combo_bookmarks_chk = QCheckBox("Preserve PDF internal links & outlines")
        self.combo_bookmarks_chk.setChecked(True)
        col.addWidget(self.combo_bookmarks_chk)

        tip = QLabel(
            "Tip: Add both PDFs and images, then click 'Switch to Page View' in the top bar "
            "to insert images right between specific PDF pages."
        )
        tip.setWordWrap(True)
        tip.setStyleSheet(
            "background-color: #ECFEFF; color: #0E7490; border: 1px solid #A5F3FC; "
            "border-radius: 8px; padding: 10px; font-size: 12px;"
        )
        col.addWidget(tip)
        col.addStretch()
        return panel

    def _build_opts_office_convert(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(12)

        lbl_dir = QLabel("Conversion Direction")
        lbl_dir.setObjectName("SectionHeader")
        col.addWidget(lbl_dir)
        self.office_dir_toggle = VisualToggleGroup(
            [
                ("office_to_pdf", "Office → PDF", "DOCX/XLSX/PPTX"),
                ("pdf_to_office", "PDF → Office", "Word/Excel/PPT"),
            ],
            default_key="office_to_pdf",
            columns=2,
        )
        self.office_dir_toggle.changed.connect(self._on_office_direction_changed)
        col.addWidget(self.office_dir_toggle)

        lbl_eng = QLabel("Offline Engine")
        lbl_eng.setObjectName("SectionHeader")
        col.addWidget(lbl_eng)
        self.office_engine_toggle = VisualToggleGroup(
            [
                ("auto", "Auto", "Best available"),
                ("ms_office", "MS Office", "COM native"),
                ("libreoffice", "LibreOffice", "Headless"),
                ("python", "Built-in", "Pure Python"),
            ],
            default_key="auto",
            columns=2,
        )
        col.addWidget(self.office_engine_toggle)

        self.office_to_pdf_box = QWidget()
        o2p_col = QVBoxLayout(self.office_to_pdf_box)
        o2p_col.setContentsMargins(0, 0, 0, 0)
        o2p_col.setSpacing(8)
        self.office_merge_chk = QCheckBox("Merge all converted files into one PDF")
        self.office_merge_chk.setChecked(False)
        o2p_col.addWidget(self.office_merge_chk)
        col.addWidget(self.office_to_pdf_box)

        self.pdf_to_office_box = QWidget()
        p2o_col = QVBoxLayout(self.pdf_to_office_box)
        p2o_col.setContentsMargins(0, 0, 0, 0)
        p2o_col.setSpacing(10)

        lbl_fmt = QLabel("Target Office Format")
        lbl_fmt.setObjectName("SectionHeader")
        p2o_col.addWidget(lbl_fmt)
        self.pdf_to_office_fmt = VisualToggleGroup(
            [("docx", "DOCX", "Word"), ("xlsx", "XLSX", "Excel"), ("pptx", "PPTX", "Slides")],
            default_key="docx",
            columns=3,
        )
        self.pdf_to_office_fmt.changed.connect(self._on_office_target_fmt_changed)
        p2o_col.addWidget(self.pdf_to_office_fmt)

        self.office_xlsx_sheet_chk = QCheckBox("Create one worksheet per PDF page")
        self.office_xlsx_sheet_chk.setChecked(True)
        self.office_xlsx_sheet_chk.hide()
        p2o_col.addWidget(self.office_xlsx_sheet_chk)

        self.office_pptx_mode_box = QWidget()
        pm_col = QVBoxLayout(self.office_pptx_mode_box)
        pm_col.setContentsMargins(0, 0, 0, 0)
        pm_col.setSpacing(6)
        pm_lbl = QLabel("Slide Build Mode")
        pm_lbl.setObjectName("SectionHeader")
        pm_col.addWidget(pm_lbl)
        self.office_pptx_mode = VisualToggleGroup(
            [("visual", "Exact Layout", "High-DPI slide"), ("editable", "Editable", "Text & images")],
            default_key="visual",
            columns=2,
        )
        pm_col.addWidget(self.office_pptx_mode)
        self.office_pptx_mode_box.hide()
        p2o_col.addWidget(self.office_pptx_mode_box)

        self.pdf_to_office_box.hide()
        col.addWidget(self.pdf_to_office_box)

        eng = self.office_engines
        summary_lines = [
            f"{'✓' if eng['ms_office'] else '✗'} MS Office COM (pywin32)",
            f"{'✓' if eng['libreoffice'] else '✗'} LibreOffice Headless",
            f"{'✓' if eng['python_docx'] else '✗'} python-docx  •  {'✓' if eng['pdf2docx'] else '✗'} pdf2docx",
            f"{'✓' if eng['openpyxl'] else '✗'} openpyxl  •  {'✓' if eng['python_pptx'] else '✗'} python-pptx",
        ]
        eng_lbl = QLabel("Detected Offline Engines:\n" + "\n".join(summary_lines))
        eng_lbl.setStyleSheet(
            "background-color: #F5F3FF; color: #5B21B6; border: 1px solid #DDD6FE; "
            "border-radius: 8px; padding: 9px; font-size: 11px;"
        )
        col.addWidget(eng_lbl)
        col.addStretch()
        return panel

    def _on_office_direction_changed(self, direction: str) -> None:
        self.office_to_pdf_box.setVisible(direction == "office_to_pdf")
        self.pdf_to_office_box.setVisible(direction == "pdf_to_office")

    def _on_office_target_fmt_changed(self, fmt: str) -> None:
        self.office_xlsx_sheet_chk.setVisible(fmt == "xlsx")
        self.office_pptx_mode_box.setVisible(fmt == "pptx")

    def _build_opts_scan_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(11)

        cap_lbl = QLabel("Capture Source")
        cap_lbl.setObjectName("SectionHeader")
        col.addWidget(cap_lbl)

        cam_btn = QPushButton("Scan from Camera / Webcam")
        cam_btn.setObjectName("TopActionBtn")
        cam_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        cam_btn.clicked.connect(self._open_camera_scanner)
        col.addWidget(cam_btn)

        wia_btn = QPushButton("Scan from Hardware Scanner (WIA)")
        wia_btn.setObjectName("TopActionBtn")
        wia_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        wia_btn.clicked.connect(self._scan_from_wia_scanner)
        col.addWidget(wia_btn)

        flt_lbl = QLabel("Scan Enhancement Filter (Live)")
        flt_lbl.setObjectName("SectionHeader")
        col.addWidget(flt_lbl)
        self.scan_filter_toggle = VisualToggleGroup(
            [
                ("original", "Original", "Unaltered"),
                ("magic", "Magic Color", "Crisp white"),
                ("grayscale", "Grayscale", "Mono doc"),
                ("bw", "B&W Scan", "Sharp text"),
            ],
            default_key="magic",
            columns=2,
        )
        self.scan_filter_toggle.changed.connect(self._on_scan_settings_changed)
        col.addWidget(self.scan_filter_toggle)

        self.scan_contrast_lbl = QLabel("Contrast Boost: 1.35×")
        self.scan_contrast_lbl.setObjectName("SectionHeader")
        col.addWidget(self.scan_contrast_lbl)
        self.scan_contrast_slider = QSlider(Qt.Orientation.Horizontal)
        self.scan_contrast_slider.setRange(100, 220)
        self.scan_contrast_slider.setValue(135)
        self.scan_contrast_slider.valueChanged.connect(self._on_scan_contrast_changed)
        col.addWidget(self.scan_contrast_slider)

        self.scan_thresh_box = QWidget()
        tb_col = QVBoxLayout(self.scan_thresh_box)
        tb_col.setContentsMargins(0, 0, 0, 0)
        tb_col.setSpacing(4)
        self.scan_thresh_lbl = QLabel("B&W Threshold: 165")
        self.scan_thresh_lbl.setObjectName("SectionHeader")
        tb_col.addWidget(self.scan_thresh_lbl)
        self.scan_thresh_slider = QSlider(Qt.Orientation.Horizontal)
        self.scan_thresh_slider.setRange(60, 225)
        self.scan_thresh_slider.setValue(165)
        self.scan_thresh_slider.valueChanged.connect(self._on_scan_thresh_changed)
        tb_col.addWidget(self.scan_thresh_slider)
        self.scan_thresh_box.hide()
        col.addWidget(self.scan_thresh_box)

        sz_lbl = QLabel("Page Size & Margins")
        sz_lbl.setObjectName("SectionHeader")
        col.addWidget(sz_lbl)
        self.scan_pagesize = VisualToggleGroup(
            [("a4", "A4", ""), ("letter", "Letter", ""), ("fit", "Fit Scan", "")],
            default_key="a4",
            columns=3,
        )
        col.addWidget(self.scan_pagesize)

        self.scan_margin = VisualToggleGroup(
            [("none", "No Margin", ""), ("small", "Small", ""), ("big", "Big", "")],
            default_key="small",
            columns=3,
        )
        col.addWidget(self.scan_margin)

        self.scan_compress_chk = QCheckBox("Compress output PDF for fast sharing")
        self.scan_compress_chk.setChecked(True)
        col.addWidget(self.scan_compress_chk)

        col.addStretch()
        return panel

    def _on_scan_contrast_changed(self, value: int) -> None:
        self.scan_contrast_lbl.setText(f"Contrast Boost: {value / 100:.2f}×")
        self._scan_debounce.start()

    def _on_scan_thresh_changed(self, value: int) -> None:
        self.scan_thresh_lbl.setText(f"B&W Threshold: {value}")
        self._scan_debounce.start()

    def _on_scan_settings_changed(self, *_args) -> None:
        self._apply_scan_settings_now()

    def _apply_scan_settings_now(self) -> None:
        flt = self.scan_filter_toggle.current_key()
        contrast = self.scan_contrast_slider.value() / 100.0
        threshold = self.scan_thresh_slider.value()
        self.scan_thresh_box.setVisible(flt == "bw")
        for it in self.items:
            it.scan_filter = flt
            it.scan_contrast = contrast
            it.scan_threshold = threshold
        self._rebuild_preview_grid()

    def _open_camera_scanner(self) -> None:
        dlg = CameraScanDialog(self)
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.captured_paths:
            self._ingest_file_paths(dlg.captured_paths)

    def _scan_from_wia_scanner(self) -> None:
        if sys.platform != "win32":
            self._show_banner("Hardware WIA scanning is supported on Windows only.", is_error=True)
            return
        if not _is_module_available("win32com.client"):
            self._show_banner(
                "Install `pywin32` to use Windows WIA hardware scanners.", is_error=True
            )
            return
        try:
            import win32com.client

            wia_dialog = win32com.client.Dispatch("WIA.CommonDialog")
            img = wia_dialog.ShowAcquireImage(FormatID="{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}")
            if img is None:
                return
            tmp_dir = tempfile.mkdtemp(prefix="offlinepdf_wia_")
            out_path = os.path.join(tmp_dir, f"scanner_{uuid.uuid4().hex[:8]}.jpg")
            img.SaveFile(out_path)
            if os.path.isfile(out_path):
                self._ingest_file_paths([out_path])
        except Exception as exc:
            self._show_banner(f"Scanner error (check scanner connection): {exc}", is_error=True)

    def _open_share_dialog(self) -> None:
        if not self.last_output_target or not os.path.exists(self.last_output_target):
            self._show_banner("Save a file first before sharing.", is_error=True)
            return
        dlg = ShareFileDialog(self.last_output_target, self)
        dlg.exec()

    # ------------------------------------------------------------------------
    # Navigation & Mode Transitions
    # ------------------------------------------------------------------------
    def _center_on_screen(self) -> None:
        screen = QApplication.primaryScreen()
        if not screen:
            return
        geo = screen.availableGeometry()
        frame = self.frameGeometry()
        frame.moveCenter(geo.center())
        self.move(frame.topLeft())

    def _enter_home_mode(self) -> None:
        if self.worker and self.worker.isRunning():
            return
        self.active_tool = None
        self.items.clear()
        self.stack.setCurrentWidget(self.home_page)
        self.setMinimumSize(820, 610)
        self.resize(900, 660)
        self._center_on_screen()

    def _enter_workspace_mode(self, tool_id: str) -> None:
        spec = TOOL_MAP[tool_id]
        self.active_tool = spec
        self.items.clear()
        self.merge_view_mode = "doc"
        self.original_page_count = 0
        self.last_output_target = ""
        self.status_banner.hide()
        self.open_output_btn.hide()
        self.share_output_btn.hide()

        self.ws_tool_icon.setPixmap(render_tool_icon(spec.tool_id, spec.accent_hex, 24))
        self.ws_tool_title.setText(spec.title)
        self.convert_btn.setText(spec.action_label)
        self.dropzone_icon.setPixmap(render_tool_icon(spec.tool_id, spec.accent_hex, 44))

        if spec.accepts == "images":
            self.dropzone_title.setText("Drop Images Here (JPG, PNG, WebP, BMP, TIFF)")
        elif spec.accepts == "mixed":
            self.dropzone_title.setText("Drop PDF Files and/or Images Here")
        elif spec.accepts == "office_or_pdf":
            self.dropzone_title.setText("Drop Office Files (DOCX/XLSX/PPTX/TXT) or PDFs")
        elif spec.accepts == "scan":
            self.dropzone_title.setText("Drop Scanned Photos / PDFs or Use Camera on the Right")
        else:
            self.dropzone_title.setText("Drop PDF File(s) Here")

        self.merge_view_btn.setVisible(tool_id in ("merge_pdf", "combine_pdf_images"))
        self.merge_view_btn.setText("Switch to Page View")

        self.options_stack.setCurrentWidget(self.option_panels[tool_id])
        self.stack.setCurrentWidget(self.workspace_page)
        self.setMinimumSize(980, 660)
        self.resize(1160, 760)
        self._center_on_screen()
        self._refresh_workspace_state()

    def _on_home_tool_clicked(self, tool_id: str) -> None:
        self._enter_workspace_mode(tool_id)
        if tool_id != "scan_pdf":
            self._prompt_add_files()

    def _on_home_tool_dropped(self, tool_id: str, paths: List[str]) -> None:
        self._enter_workspace_mode(tool_id)
        self._ingest_file_paths(paths)

    # ------------------------------------------------------------------------
    # Window-Level Drag & Drop Auto-Routing
    # ------------------------------------------------------------------------
    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if not paths:
            return
        if self.stack.currentWidget() == self.home_page:
            exts = {Path(p).suffix.lower() for p in paths if os.path.isfile(p)}
            if exts and exts.issubset(IMAGE_EXTENSIONS):
                target_tool = "images_to_pdf"
            elif exts and (exts & OFFICE_EXTENSIONS):
                target_tool = "office_convert"
            elif exts and (exts & IMAGE_EXTENSIONS) and (exts & PDF_EXTENSIONS):
                target_tool = "combine_pdf_images"
            else:
                target_tool = "merge_pdf"
            self._enter_workspace_mode(target_tool)
        self._ingest_file_paths(paths)
        event.acceptProposedAction()

    # ------------------------------------------------------------------------
    # File Selection, PDF Loading & Ingestion
    # ------------------------------------------------------------------------
    def _prompt_add_files(self) -> None:
        if not self.active_tool:
            return
        accepts = self.active_tool.accepts
        if accepts == "images":
            filt = "Images (*.jpg *.jpeg *.png *.webp *.bmp *.tif *.tiff)"
        elif accepts == "mixed":
            filt = (
                "PDF & Images (*.pdf *.jpg *.jpeg *.png *.webp *.bmp *.tif *.tiff);;"
                "PDF Documents (*.pdf);;"
                "Images (*.jpg *.jpeg *.png *.webp *.bmp *.tif *.tiff)"
            )
        elif accepts == "office_or_pdf":
            filt = (
                "Office & PDF (*.docx *.doc *.xlsx *.xls *.pptx *.ppt *.rtf *.txt *.pdf);;"
                "Office Files (*.docx *.doc *.xlsx *.xls *.pptx *.ppt *.rtf *.txt);;"
                "PDF Documents (*.pdf)"
            )
        elif accepts == "scan":
            filt = "Images & PDFs (*.jpg *.jpeg *.png *.webp *.bmp *.tif *.tiff *.pdf)"
        else:
            filt = "PDF Documents (*.pdf)"

        paths, _ = QFileDialog.getOpenFileNames(
            self, f"Select Files — {self.active_tool.title}", "", filt
        )
        if paths:
            self._ingest_file_paths(paths)

    def _load_pdf_items(self, path: str) -> List[WorkspaceItem]:
        if not self.active_tool:
            return []
        tool_id = self.active_tool.tool_id
        expand_pages = tool_id in ("pdf_to_images", "split_pdf", "organize_pdf", "scan_pdf") or (
            tool_id in ("merge_pdf", "combine_pdf_images") and self.merge_view_mode == "page"
        )
        filename = os.path.basename(path)
        file_size = os.path.getsize(path)
        password = ""

        try:
            doc = fitz.open(path)
        except Exception as exc:
            self._show_banner(f"Could not open '{filename}': {exc}", is_error=True)
            return []

        try:
            is_enc = bool(doc.is_encrypted)
            if doc.needs_pass:
                retry_msg = ""
                unlocked = False
                while not unlocked:
                    dlg = PasswordDialog(filename, retry_msg, self)
                    if dlg.exec() != QDialog.DialogCode.Accepted:
                        return []
                    pw = dlg.password()
                    if doc.authenticate(pw):
                        password = pw
                        unlocked = True
                    else:
                        retry_msg = "Incorrect password. Please try again."

            page_count = len(doc)
            if page_count == 0:
                self._show_banner(f"'{filename}' contains no pages.", is_error=True)
                return []

            if expand_pages:
                return [
                    WorkspaceItem(
                        item_id=uuid.uuid4().hex,
                        kind="pdf_page",
                        file_path=path,
                        page_index=p_idx,
                        total_pages=page_count,
                        password=password,
                        file_size_bytes=file_size,
                        is_encrypted=is_enc,
                    )
                    for p_idx in range(page_count)
                ]
            return [
                WorkspaceItem(
                    item_id=uuid.uuid4().hex,
                    kind="pdf_doc",
                    file_path=path,
                    page_index=0,
                    total_pages=page_count,
                    password=password,
                    file_size_bytes=file_size,
                    is_encrypted=is_enc,
                )
            ]
        finally:
            doc.close()

    def _ingest_file_paths(self, paths: List[str]) -> None:
        if not self.active_tool:
            return

        expanded: List[str] = []
        for p in paths:
            if os.path.isdir(p):
                for entry in sorted(os.listdir(p)):
                    full = os.path.join(p, entry)
                    if os.path.isfile(full):
                        expanded.append(full)
            elif os.path.isfile(p):
                expanded.append(p)

        new_items: List[WorkspaceItem] = []
        skipped = 0
        accepts = self.active_tool.accepts

        if accepts == "office_or_pdf" and not self.items and expanded:
            first_exts = {Path(p).suffix.lower() for p in expanded}
            if (first_exts & PDF_EXTENSIONS) and not (first_exts & OFFICE_EXTENSIONS):
                self.office_dir_toggle.set_current_key("pdf_to_office")
                self._on_office_direction_changed("pdf_to_office")
            elif first_exts & OFFICE_EXTENSIONS:
                self.office_dir_toggle.set_current_key("office_to_pdf")
                self._on_office_direction_changed("office_to_pdf")

        scan_flt = self.scan_filter_toggle.current_key() if accepts == "scan" else "original"
        scan_con = self.scan_contrast_slider.value() / 100.0 if accepts == "scan" else 1.35
        scan_thr = self.scan_thresh_slider.value() if accepts == "scan" else 165

        for path in expanded:
            ext = Path(path).suffix.lower()
            if accepts == "images":
                if ext not in IMAGE_EXTENSIONS:
                    skipped += 1
                    continue
                new_items.append(
                    WorkspaceItem(
                        item_id=uuid.uuid4().hex,
                        kind="image",
                        file_path=path,
                        file_size_bytes=os.path.getsize(path),
                    )
                )
            elif accepts in ("mixed", "scan"):
                if ext in IMAGE_EXTENSIONS:
                    new_items.append(
                        WorkspaceItem(
                            item_id=uuid.uuid4().hex,
                            kind="image",
                            file_path=path,
                            file_size_bytes=os.path.getsize(path),
                            scan_filter=scan_flt,
                            scan_contrast=scan_con,
                            scan_threshold=scan_thr,
                        )
                    )
                elif ext in PDF_EXTENSIONS:
                    pdf_items = self._load_pdf_items(path)
                    for it in pdf_items:
                        it.scan_filter = scan_flt
                        it.scan_contrast = scan_con
                        it.scan_threshold = scan_thr
                    new_items.extend(pdf_items)
                else:
                    skipped += 1
            elif accepts == "office_or_pdf":
                if ext in OFFICE_EXTENSIONS:
                    new_items.append(
                        WorkspaceItem(
                            item_id=uuid.uuid4().hex,
                            kind="office_doc",
                            file_path=path,
                            file_size_bytes=os.path.getsize(path),
                        )
                    )
                elif ext in PDF_EXTENSIONS:
                    new_items.extend(self._load_pdf_items(path))
                else:
                    skipped += 1
            else:
                if ext not in PDF_EXTENSIONS:
                    skipped += 1
                    continue
                new_items.extend(self._load_pdf_items(path))

        if new_items:
            self.items.extend(new_items)
            self._enqueue_thumbnails(new_items)
            self._refresh_workspace_state()
            if skipped > 0:
                self._show_banner(
                    f"Added {len(new_items)} item(s). Skipped {skipped} unsupported file(s).",
                    is_error=False,
                )
            else:
                self.status_banner.hide()
        elif skipped > 0:
            self._show_banner(
                f"Skipped {skipped} unsupported file(s) for {self.active_tool.title}.",
                is_error=True,
            )

    def _enqueue_thumbnails(self, items: List[WorkspaceItem]) -> None:
        for it in items:
            task = ThumbnailTask(it)
            task.signals.ready.connect(self._on_thumbnail_ready)
            self.thread_pool.start(task)

    def _on_thumbnail_ready(self, item_id: str, qimg: QImage, dims: str) -> None:
        if self._closing:
            return
        pm = QPixmap.fromImage(qimg)
        updated = False
        for it in self.items:
            if it.item_id == item_id:
                it.thumbnail = pm
                if dims:
                    it.dimensions_text = dims
                updated = True
                break
        if updated:
            self._rebuild_preview_grid()

    # ------------------------------------------------------------------------
    # Grid State & Card Mutations
    # ------------------------------------------------------------------------
    def _clear_workspace_items(self) -> None:
        if self.worker and self.worker.isRunning():
            return
        self.items.clear()
        self.status_banner.hide()
        self._refresh_workspace_state()

    def _move_item(self, src_idx: int, dst_idx: int) -> None:
        if not (0 <= src_idx < len(self.items) and 0 <= dst_idx < len(self.items)):
            return
        if src_idx == dst_idx:
            return
        item = self.items.pop(src_idx)
        self.items.insert(dst_idx, item)
        self._refresh_workspace_state()

    def _rotate_item(self, idx: int) -> None:
        if 0 <= idx < len(self.items):
            self.items[idx].rotation = (self.items[idx].rotation + 90) % 360
            self._rebuild_preview_grid()

    def _delete_item(self, idx: int) -> None:
        if 0 <= idx < len(self.items):
            self.items.pop(idx)
            self._refresh_workspace_state()

    def _toggle_merge_view_mode(self) -> None:
        """Toggles Merge PDF / Combine PDF & Images between whole-PDF cards and page cards."""
        if not self.items:
            return
        if self.merge_view_mode == "doc":
            self.merge_view_mode = "page"
            self.merge_view_btn.setText("Switch to File View")
            expanded: List[WorkspaceItem] = []
            for it in self.items:
                if it.kind == "pdf_doc":
                    for p_idx in range(it.total_pages):
                        expanded.append(
                            WorkspaceItem(
                                item_id=uuid.uuid4().hex,
                                kind="pdf_page",
                                file_path=it.file_path,
                                page_index=p_idx,
                                total_pages=it.total_pages,
                                rotation=it.rotation,
                                password=it.password,
                                file_size_bytes=it.file_size_bytes,
                                is_encrypted=it.is_encrypted,
                            )
                        )
                else:
                    expanded.append(it)
            self.items = expanded
            self._enqueue_thumbnails([it for it in self.items if it.thumbnail is None])
        else:
            self.merge_view_mode = "doc"
            self.merge_view_btn.setText("Switch to Page View")
            collapsed: List[WorkspaceItem] = []
            for it in self.items:
                if it.kind == "pdf_page":
                    if (
                        collapsed
                        and collapsed[-1].kind == "pdf_doc"
                        and collapsed[-1].file_path == it.file_path
                    ):
                        continue
                    collapsed.append(
                        WorkspaceItem(
                            item_id=uuid.uuid4().hex,
                            kind="pdf_doc",
                            file_path=it.file_path,
                            page_index=0,
                            total_pages=it.total_pages,
                            rotation=it.rotation,
                            password=it.password,
                            file_size_bytes=it.file_size_bytes,
                            is_encrypted=it.is_encrypted,
                        )
                    )
                else:
                    collapsed.append(it)
            self.items = collapsed
            self._enqueue_thumbnails([it for it in self.items if it.thumbnail is None])

        self._refresh_workspace_state()

    def _rebuild_preview_grid(self) -> None:
        if not self.items:
            return
        cards: List[ThumbnailCard] = []
        for idx, it in enumerate(self.items):
            card = ThumbnailCard(idx, it)
            card.move_requested.connect(self._move_item)
            card.rotate_requested.connect(self._rotate_item)
            card.delete_requested.connect(self._delete_item)
            cards.append(card)
        self.thumb_grid.set_cards(cards)

    def _refresh_workspace_state(self) -> None:
        has_items = len(self.items) > 0
        self.preview_stack.setCurrentIndex(1 if has_items else 0)
        self.convert_btn.setEnabled(has_items)
        if has_items:
            label = "1 item" if len(self.items) == 1 else f"{len(self.items)} items"
            self.item_count_lbl.setText(f"({label})")
            self._update_split_highlights()
            self._rebuild_preview_grid()
        else:
            self.item_count_lbl.setText("")

    # ------------------------------------------------------------------------
    # Options Gathering, Validation & Worker Launch
    # ------------------------------------------------------------------------
    def _collect_tool_options(self) -> dict:
        if not self.active_tool:
            return {}
        tid = self.active_tool.tool_id
        if tid == "images_to_pdf":
            return {
                "orientation": self.img_orientation.current_key(),
                "page_size": self.img_pagesize.current_key(),
                "margin": self.img_margin.current_key(),
                "merge_all": self.img_merge_chk.isChecked(),
            }
        if tid == "pdf_to_images":
            return {
                "image_format": self.pdf2img_fmt.current_key(),
                "dpi": int(self.pdf2img_dpi.current_key()),
                "jpg_quality": self.pdf2img_q_slider.value(),
            }
        if tid == "merge_pdf":
            return {"keep_bookmarks": self.merge_bookmarks_chk.isChecked()}
        if tid == "split_pdf":
            return {
                "split_mode": self.split_mode_toggle.current_key(),
                "range_text": self.split_range_edit.text(),
                "merge_ranges": self.split_merge_chk.isChecked(),
            }
        if tid == "compress_pdf":
            return {
                "quality": self.comp_q_slider.value(),
                "target_dpi": int(self.comp_dpi_toggle.current_key()),
                "grayscale": self.comp_gray_chk.isChecked(),
            }
        if tid == "security_pdf":
            return {
                "security_mode": self.sec_mode_toggle.current_key(),
                "password": self.sec_pwd_edit.text(),
                "encryption": self.sec_enc_toggle.current_key(),
                "allow_print": self.sec_print_chk.isChecked(),
                "allow_copy": self.sec_copy_chk.isChecked(),
                "allow_edit": self.sec_edit_chk.isChecked(),
            }
        if tid == "combine_pdf_images":
            return {
                "orientation": self.combo_orientation.current_key(),
                "page_size": self.combo_pagesize.current_key(),
                "margin": self.combo_margin.current_key(),
                "keep_bookmarks": self.combo_bookmarks_chk.isChecked(),
            }
        if tid == "office_convert":
            return {
                "direction": self.office_dir_toggle.current_key(),
                "engine": self.office_engine_toggle.current_key(),
                "merge_all": self.office_merge_chk.isChecked(),
                "target_format": self.pdf_to_office_fmt.current_key(),
                "pptx_mode": self.office_pptx_mode.current_key(),
                "xlsx_per_page": self.office_xlsx_sheet_chk.isChecked(),
                "pptx_dpi": 180,
            }
        if tid == "scan_pdf":
            return {
                "scan_filter": self.scan_filter_toggle.current_key(),
                "scan_contrast": self.scan_contrast_slider.value() / 100.0,
                "scan_threshold": self.scan_thresh_slider.value(),
                "page_size": self.scan_pagesize.current_key(),
                "orientation": "portrait",
                "margin": self.scan_margin.current_key(),
                "compress_output": self.scan_compress_chk.isChecked(),
            }
        return {}

    def _requires_folder_output(self, options: dict) -> bool:
        assert self.active_tool is not None
        tid = self.active_tool.tool_id
        if tid == "pdf_to_images":
            return True
        if tid == "images_to_pdf" and not options.get("merge_all", True):
            return True
        if tid == "split_pdf":
            if options.get("split_mode") != "ranges" or not options.get("merge_ranges", True):
                return True
        if tid == "office_convert":
            if options.get("direction") == "office_to_pdf" and not options.get("merge_all", False):
                return True
            if options.get("direction") == "pdf_to_office" and len(self.items) > 1:
                return True
        return False

    def _on_convert_clicked(self) -> None:
        if not self.active_tool or not self.items:
            return
        if self.worker and self.worker.isRunning():
            return

        options = self._collect_tool_options()

        if self.active_tool.tool_id == "office_convert":
            if options.get("direction") == "pdf_to_office":
                if any(it.kind == "office_doc" for it in self.items):
                    self._show_banner(
                        "Switch direction to 'Office → PDF' when converting Word/Excel/PowerPoint files.",
                        is_error=True,
                    )
                    return

        if self.active_tool.tool_id == "split_pdf" and options.get("split_mode") == "ranges":
            try:
                parse_page_ranges(options.get("range_text", ""), len(self.items))
            except ValueError as err:
                self._show_banner(str(err), is_error=True)
                return

        if (
            self.active_tool.tool_id == "security_pdf"
            and options.get("security_mode") == "protect"
            and not options.get("password")
        ):
            self._show_banner("Please enter a password in the right panel first.", is_error=True)
            return

        first_stem = Path(self.items[0].file_path).stem
        default_dir = str(Path(self.items[0].file_path).parent)

        if self._requires_folder_output(options):
            out_target = QFileDialog.getExistingDirectory(
                self, "Select Output Folder", default_dir
            )
            if not out_target:
                return
        elif (
            self.active_tool.tool_id == "office_convert"
            and options.get("direction") == "pdf_to_office"
        ):
            fmt = options.get("target_format", "docx")
            filter_map = {
                "docx": "Word Document (*.docx)",
                "xlsx": "Excel Workbook (*.xlsx)",
                "pptx": "PowerPoint Presentation (*.pptx)",
            }
            default_name = os.path.join(default_dir, f"{first_stem}.{fmt}")
            out_target, _ = QFileDialog.getSaveFileName(
                self,
                f"Save {fmt.upper()} File",
                default_name,
                filter_map.get(fmt, "All Files (*.*)"),
            )
            if not out_target:
                return
            if not out_target.lower().endswith(f".{fmt}"):
                out_target += f".{fmt}"
        else:
            suffix_map = {
                "images_to_pdf": f"{first_stem}.pdf",
                "merge_pdf": f"{first_stem}_merged.pdf",
                "split_pdf": f"{first_stem}_extracted.pdf",
                "organize_pdf": f"{first_stem}_organized.pdf",
                "compress_pdf": f"{first_stem}_compressed.pdf",
                "security_pdf": (
                    f"{first_stem}_protected.pdf"
                    if options.get("security_mode") == "protect"
                    else f"{first_stem}_unlocked.pdf"
                ),
                "combine_pdf_images": f"{first_stem}_combined.pdf",
                "office_convert": f"{first_stem}_converted.pdf",
                "scan_pdf": f"{first_stem}_scanned.pdf",
            }
            default_name = os.path.join(
                default_dir, suffix_map.get(self.active_tool.tool_id, "output.pdf")
            )
            out_target, _ = QFileDialog.getSaveFileName(
                self, "Save Output PDF", default_name, "PDF Document (*.pdf)"
            )
            if not out_target:
                return
            if not out_target.lower().endswith(".pdf"):
                out_target += ".pdf"

        self.convert_btn.setEnabled(False)
        self.back_btn.setEnabled(False)
        self.open_output_btn.hide()
        self.share_output_btn.hide()
        self._show_banner("Starting offline processing…", is_error=False)

        self.worker = ProcessingWorker(self.active_tool.tool_id, self.items, options, out_target)
        self.worker.progress.connect(self._on_worker_progress)
        self.worker.completed.connect(self._on_worker_completed)
        self.worker.failed.connect(self._on_worker_failed)
        self.worker.start()

    def _on_worker_progress(self, pct: int, message: str) -> None:
        self._show_banner(f"[{pct}%] {message}", is_error=False)

    def _on_worker_completed(self, summary: str, target_path: str) -> None:
        self.convert_btn.setEnabled(bool(self.items))
        self.back_btn.setEnabled(True)
        self.last_output_target = target_path
        self._show_banner(summary, is_error=False, is_success=True)
        self.open_output_btn.show()
        self.share_output_btn.show()

    def _on_worker_failed(self, error_msg: str) -> None:
        self.convert_btn.setEnabled(bool(self.items))
        self.back_btn.setEnabled(True)
        self.open_output_btn.hide()
        self.share_output_btn.hide()
        self._show_banner(f"Error: {error_msg}", is_error=True)

    def _open_last_output(self) -> None:
        if not self.last_output_target or not os.path.exists(self.last_output_target):
            self._show_banner("Output file/folder could not be found.", is_error=True)
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(self.last_output_target))

    def _show_banner(self, text: str, is_error: bool = False, is_success: bool = False) -> None:
        if is_error:
            bg, border, fg = "#FEF2F2", "#FECACA", "#B91C1C"
        elif is_success:
            bg, border, fg = "#F0FDF4", "#BBF7D0", "#15803D"
        else:
            bg, border, fg = "#F8FAFC", "#E2E8F0", "#334155"
        self.status_banner.setStyleSheet(
            f"background-color: {bg}; border: 1px solid {border}; border-radius: 10px;"
        )
        self.status_lbl.setStyleSheet(
            f"font-size: 12px; font-weight: 600; color: {fg}; border: none;"
        )
        self.status_lbl.setText(text)
        self.status_banner.show()

    def closeEvent(self, event) -> None:
        self._closing = True
        self.thread_pool.clear()
        if self.worker and self.worker.isRunning():
            self.worker.wait(2000)
        super().closeEvent(event)


def main() -> None:
    if hasattr(Qt.HighDpiScaleFactorRoundingPolicy, "PassThrough"):
        QApplication.setHighDpiScaleFactorRoundingPolicy(
            Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
        )
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setStyle("Fusion")
    app.setFont(QFont("Segoe UI", 10))
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
