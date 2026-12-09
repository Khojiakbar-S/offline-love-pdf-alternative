"""
OfflinePDF Studio — 100% Offline Desktop PDF & Image Toolkit
============================================================
A lightweight, fast, standalone Windows desktop application inspired by iLovePDF.
Runs 100% locally with zero internet requests and zero external CLI dependencies.

Dependencies:
    pip install PySide6 PyMuPDF Pillow pyinstaller

Compile to a single standalone Windows .exe:
    pyinstaller --noconsole --onefile --name "OfflinePDF" app.py
"""

from __future__ import annotations

import io
import math
import os
import sys
import traceback
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

import fitz  # PyMuPDF
from PIL import Image, ImageOps
from PySide6.QtCore import (
    QMimeData,
    QObject,
    QPoint,
    QRect,
    QRectF,
    QRunnable,
    QSize,
    Qt,
    QThread,
    QThreadPool,
    Signal,
)
from PySide6.QtGui import (
    QBrush,
    QColor,
    QDrag,
    QFont,
    QFontMetrics,
    QIcon,
    QImage,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
)
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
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
    QSpacerItem,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)


# ============================================================================
# 1. CONSTANTS, TOOL DEFINITIONS & THEME TOKENS
# ============================================================================

APP_NAME = "OfflinePDF Studio"
APP_SUBTITLE = "Fast, private, 100% offline PDF & image tools"

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
PDF_EXTENSIONS = {".pdf"}

CARD_MIME_TYPE = "application/x-offlinepdf-card-index"


@dataclass(frozen=True)
class ToolSpec:
    """Metadata and visual styling definition for each supported PDF/Image tool."""

    tool_id: str
    title: str
    subtitle: str
    accent_hex: str
    badge_bg_hex: str
    accepts: str  # "images", "pdf", or "mixed"
    action_label: str


TOOLS: List[ToolSpec] = [
    ToolSpec(
        tool_id="images_to_pdf",
        title="Images to PDF",
        subtitle="Convert JPG, PNG, WebP, BMP & TIFF to PDF",
        accent_hex="#D97706",
        badge_bg_hex="#FEF3C7",
        accepts="images",
        action_label="Convert to PDF",
    ),
    ToolSpec(
        tool_id="pdf_to_images",
        title="PDF to Images",
        subtitle="Extract PDF pages as high-DPI PNG or JPG",
        accent_hex="#059669",
        badge_bg_hex="#D1FAE5",
        accepts="pdf",
        action_label="Extract Images",
    ),
    ToolSpec(
        tool_id="merge_pdf",
        title="Merge PDF",
        subtitle="Combine multiple PDFs in your exact order",
        accent_hex="#E5322D",
        badge_bg_hex="#FEE2E2",
        accepts="pdf",
        action_label="Merge & Save PDF",
    ),
    ToolSpec(
        tool_id="split_pdf",
        title="Split PDF",
        subtitle="Extract custom page ranges or burst all pages",
        accent_hex="#EA580C",
        badge_bg_hex="#FFEDD5",
        accepts="pdf",
        action_label="Split & Save PDF",
    ),
    ToolSpec(
        tool_id="organize_pdf",
        title="Rotate & Delete Pages",
        subtitle="Rotate, reorder, or remove unwanted PDF pages",
        accent_hex="#4F46E5",
        badge_bg_hex="#E0E7FF",
        accepts="pdf",
        action_label="Save Organized PDF",
    ),
    ToolSpec(
        tool_id="compress_pdf",
        title="Compress PDF",
        subtitle="Shrink PDF file size while keeping clarity",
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
]

TOOL_MAP: Dict[str, ToolSpec] = {t.tool_id: t for t in TOOLS}


# ============================================================================
# 2. DATA MODELS FOR WORKSPACE ITEMS
# ============================================================================


@dataclass
class WorkspaceItem:
    """
    Represents a single visual card in the workspace preview grid.
    Depending on the active tool and view mode, this represents either:
      - An image file ('image')
      - A specific page inside a PDF ('pdf_page')
      - An entire PDF document ('pdf_doc')
    """

    item_id: str
    kind: str  # "image" | "pdf_page" | "pdf_doc"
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
        return ""


def format_bytes(num_bytes: int) -> str:
    """Formats a byte count into human-readable KB/MB/GB strings."""
    if num_bytes <= 0:
        return "0 B"
    units = ["B", "KB", "MB", "GB"]
    idx = min(int(math.log(num_bytes, 1024)), len(units) - 1)
    value = num_bytes / (1024 ** idx)
    if idx == 0:
        return f"{int(value)} B"
    return f"{value:.2f} {units[idx]}"


def parse_page_ranges(range_text: str, max_pages: int) -> List[int]:
    """
    Parses a user string like '1-3, 5, 8-10' into sorted unique 0-based page indices.
    Raises ValueError on malformed tokens or out-of-bounds page numbers.
    """
    cleaned = range_text.strip()
    if not cleaned:
        raise ValueError("Please enter at least one page number or range (e.g., 1-3, 5).")

    indices: List[int] = []
    seen = set()

    for raw_part in cleaned.split(","):
        part = raw_part.strip()
        if not part:
            continue
        if "-" in part:
            bounds = part.split("-")
            if len(bounds) != 2 or not bounds[0].strip().isdigit() or not bounds[1].strip().isdigit():
                raise ValueError(f"Invalid range syntax: '{part}'. Use format like 1-5.")
            start = int(bounds[0].strip())
            end = int(bounds[1].strip())
            if start < 1 or end < 1 or start > max_pages or end > max_pages:
                raise ValueError(f"Page range '{part}' is outside valid pages (1–{max_pages}).")
            step = 1 if end >= start else -1
            for p in range(start, end + step, step):
                idx = p - 1
                if idx not in seen:
                    seen.add(idx)
                    indices.append(idx)
        else:
            if not part.isdigit():
                raise ValueError(f"Invalid page number: '{part}'.")
            p = int(part)
            if p < 1 or p > max_pages:
                raise ValueError(f"Page {p} is outside valid pages (1–{max_pages}).")
            idx = p - 1
            if idx not in seen:
                seen.add(idx)
                indices.append(idx)

    if not indices:
        raise ValueError("No valid pages selected.")
    return indices


def parse_range_groups(range_text: str, max_pages: int) -> List[List[int]]:
    """
    Parses comma-separated range groups like '1-3, 4-6' into separate lists of 0-based indices.
    Used when splitting into separate PDF files per range.
    """
    cleaned = range_text.strip()
    if not cleaned:
        raise ValueError("Please enter at least one page range (e.g., 1-3, 4-6).")

    groups: List[List[int]] = []
    for raw_part in cleaned.split(","):
        part = raw_part.strip()
        if not part:
            continue
        group_indices = parse_page_ranges(part, max_pages)
        groups.append(group_indices)

    if not groups:
        raise ValueError("No valid page ranges entered.")
    return groups


# ============================================================================
# 3. CUSTOM VECTOR ICON GENERATOR (ZERO EXTERNAL ASSETS REQUIRED)
# ============================================================================


def render_tool_icon(tool_id: str, accent_hex: str, size: int = 32) -> QPixmap:
    """
    Draws crisp, high-DPI vector icons using QPainter so the app compiles
    into a single self-contained .exe with zero external image dependencies.
    """
    dpr = 2
    pm = QPixmap(size * dpr, size * dpr)
    pm.setDevicePixelRatio(dpr)
    pm.fill(Qt.GlobalColor.transparent)

    painter = QPainter(pm)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

    color = QColor(accent_hex)
    pen = QPen(color, 2.2, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
    painter.setPen(pen)
    painter.setBrush(Qt.BrushStyle.NoBrush)

    s = float(size)

    if tool_id == "images_to_pdf":
        # Image frame + mountain + sun + arrow
        painter.drawRoundedRect(QRectF(4, 6, 16, 14), 2.5, 2.5)
        painter.drawEllipse(QRectF(7.5, 9, 2.5, 2.5))
        path = QPainterPath()
        path.moveTo(6, 18)
        path.lineTo(10.5, 13.5)
        path.lineTo(13.5, 16.5)
        path.lineTo(16, 14)
        path.lineTo(18.5, 18)
        painter.drawPath(path)
        # Badge document corner
        painter.setBrush(QColor(accent_hex))
        painter.drawRoundedRect(QRectF(17, 15, 11, 12), 2.0, 2.0)
        painter.setPen(QPen(Qt.GlobalColor.white, 1.8))
        painter.drawLine(QPoint(20, 19), QPoint(25, 19))
        painter.drawLine(QPoint(20, 22), QPoint(24, 22))

    elif tool_id == "pdf_to_images":
        # Document + outgoing image frame
        painter.drawRoundedRect(QRectF(4, 4, 14, 18), 2.2, 2.2)
        painter.drawLine(QPoint(7, 9), QPoint(14, 9))
        painter.drawLine(QPoint(7, 13), QPoint(12, 13))
        painter.setBrush(QColor("#FFFFFF"))
        painter.drawRoundedRect(QRectF(13, 13, 15, 14), 2.5, 2.5)
        painter.drawEllipse(QRectF(16.5, 16.5, 2.4, 2.4))
        path = QPainterPath()
        path.moveTo(15, 25)
        path.lineTo(19, 20.5)
        path.lineTo(22, 23)
        path.lineTo(24.5, 20.5)
        path.lineTo(26.5, 25)
        painter.drawPath(path)

    elif tool_id == "merge_pdf":
        # Two arrows merging into one
        painter.drawLine(QPoint(6, 8), QPoint(14, 16))
        painter.drawLine(QPoint(6, 24), QPoint(14, 16))
        painter.drawLine(QPoint(14, 16), QPoint(26, 16))
        painter.drawLine(QPoint(21, 11), QPoint(26, 16))
        painter.drawLine(QPoint(21, 21), QPoint(26, 16))

    elif tool_id == "split_pdf":
        # One line splitting into two arrows
        painter.drawLine(QPoint(5, 16), QPoint(15, 16))
        painter.drawLine(QPoint(15, 16), QPoint(25, 8))
        painter.drawLine(QPoint(15, 16), QPoint(25, 24))
        painter.drawLine(QPoint(20, 7.5), QPoint(25, 8))
        painter.drawLine(QPoint(25, 8), QPoint(24.5, 13))
        painter.drawLine(QPoint(20, 24.5), QPoint(25, 24))
        painter.drawLine(QPoint(25, 24), QPoint(24.5, 19))

    elif tool_id == "organize_pdf":
        # Circular rotate arrow around page
        painter.drawRoundedRect(QRectF(10, 9, 12, 14), 2.0, 2.0)
        painter.drawArc(QRectF(4, 4, 24, 24), 30 * 16, 250 * 16)
        painter.drawLine(QPoint(24, 9), QPoint(27, 12))
        painter.drawLine(QPoint(24, 9), QPoint(21, 12))

    elif tool_id == "compress_pdf":
        # Four inward compression arrows toward center box
        painter.drawRoundedRect(QRectF(11, 11, 10, 10), 2.0, 2.0)
        painter.drawLine(QPoint(4, 4), QPoint(10, 10))
        painter.drawLine(QPoint(6, 10), QPoint(10, 10))
        painter.drawLine(QPoint(10, 6), QPoint(10, 10))
        painter.drawLine(QPoint(28, 28), QPoint(22, 22))
        painter.drawLine(QPoint(26, 22), QPoint(22, 22))
        painter.drawLine(QPoint(22, 26), QPoint(22, 22))

    elif tool_id == "security_pdf":
        # Padlock
        painter.drawRoundedRect(QRectF(7, 14, 18, 13), 3.0, 3.0)
        painter.drawArc(QRectF(10.5, 6, 11, 14), 0, 180 * 16)
        painter.setBrush(color)
        painter.drawEllipse(QRectF(14.5, 18.5, 3, 3))
        painter.drawLine(QPoint(16, 21), QPoint(16, 23.5))

    else:
        painter.drawRoundedRect(QRectF(6, 6, s - 12, s - 12), 4, 4)

    painter.end()
    return pm


# ============================================================================
# 4. ASYNCHRONOUS THUMBNAIL RENDERER (QTHREADPOOL + QRUNNABLE)
# ============================================================================


class ThumbnailSignals(QObject):
    """Qt signals emitted when a background thumbnail finishes rendering."""

    ready = Signal(str, QImage, str)  # item_id, image, dimensions_text


class ThumbnailWorker(QRunnable):
    """
    Renders a single thumbnail off the main GUI thread so importing large
    PDFs or high-resolution photos keeps the interface completely fluid.
    """

    def __init__(self, item: WorkspaceItem, max_w: int = 210, max_h: int = 250):
        super().__init__()
        self.item = item
        self.max_w = max_w
        self.max_h = max_h
        self.signals = ThumbnailSignals()

    def run(self) -> None:
        try:
            if self.item.kind == "image":
                qimg, dims = self._render_image_thumb()
            else:
                qimg, dims = self._render_pdf_thumb()
            if qimg and not qimg.isNull():
                self.signals.ready.emit(self.item.item_id, qimg, dims)
        except Exception:
            # Fail silently for broken thumbnails; card keeps clean fallback icon
            pass

    def _render_image_thumb(self) -> Tuple[QImage, str]:
        with Image.open(self.item.file_path) as im:
            im = ImageOps.exif_transpose(im)
            orig_w, orig_h = im.size
            dims_text = f"{orig_w}×{orig_h}"

            if im.mode not in ("RGB", "RGBA"):
                im = im.convert("RGBA")

            im.thumbnail((self.max_w * 2, self.max_h * 2), Image.Resampling.LANCZOS)
            if im.mode == "RGBA":
                bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
                im = Image.alpha_composite(bg, im).convert("RGB")

            data = im.tobytes("raw", "RGB")
            qimg = QImage(data, im.width, im.height, im.width * 3, QImage.Format.Format_RGB888).copy()
            return qimg, dims_text

    def _render_pdf_thumb(self) -> Tuple[QImage, str]:
        doc = fitz.open(self.item.file_path)
        try:
            if doc.is_encrypted:
                if self.item.password:
                    doc.authenticate(self.item.password)
                if doc.is_encrypted:
                    return self._render_locked_placeholder(), "Encrypted PDF"

            page_idx = min(max(0, self.item.page_index), len(doc) - 1)
            page = doc[page_idx]
            rect = page.rect
            scale_x = (self.max_w * 2) / max(rect.width, 1.0)
            scale_y = (self.max_h * 2) / max(rect.height, 1.0)
            zoom = min(scale_x, scale_y, 2.5)
            mat = fitz.Matrix(zoom, zoom)
            pix = page.get_pixmap(matrix=mat, alpha=False)
            qimg = QImage(
                pix.samples,
                pix.width,
                pix.height,
                pix.stride,
                QImage.Format.Format_RGB888,
            ).copy()
            return qimg, f"{int(rect.width)}×{int(rect.height)} pt"
        finally:
            doc.close()

    def _render_locked_placeholder(self) -> QImage:
        img = QImage(240, 300, QImage.Format.Format_RGB888)
        img.fill(QColor("#EFF6FF"))
        painter = QPainter(img)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(QPen(QColor("#2563EB"), 4))
        painter.drawRoundedRect(QRectF(85, 130, 70, 55), 10, 10)
        painter.drawArc(QRectF(98, 95, 44, 55), 0, 180 * 16)
        painter.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        painter.drawText(QRectF(20, 205, 200, 30), Qt.AlignmentFlag.AlignCenter, "LOCKED PDF")
        painter.end()
        return img


# ============================================================================
# 5. BACKGROUND CONVERSION & PDF ENGINE WORKER (QTHREAD)
# ============================================================================


class ProcessingWorker(QThread):
    """
    Executes all local PDF and Image operations in a background thread using
    PyMuPDF (fitz) and Pillow, emitting progress updates and final status.
    """

    progress = Signal(int, str)  # percent (0-100), status message
    completed = Signal(str, str)  # summary message, target path (file or folder)
    failed = Signal(str)  # error message

    def __init__(
        self,
        tool_id: str,
        items: List[WorkspaceItem],
        options: dict,
        output_path: str,
    ):
        super().__init__()
        self.tool_id = tool_id
        self.items = list(items)
        self.options = dict(options)
        self.output_path = output_path

    def run(self) -> None:
        try:
            if self.tool_id == "images_to_pdf":
                self._run_images_to_pdf()
            elif self.tool_id == "pdf_to_images":
                self._run_pdf_to_images()
            elif self.tool_id == "merge_pdf":
                self._run_merge_pdf()
            elif self.tool_id == "split_pdf":
                self._run_split_pdf()
            elif self.tool_id == "organize_pdf":
                self._run_organize_pdf()
            elif self.tool_id == "compress_pdf":
                self._run_compress_pdf()
            elif self.tool_id == "security_pdf":
                self._run_security_pdf()
            else:
                raise ValueError(f"Unsupported tool: {self.tool_id}")
        except Exception as exc:
            traceback.print_exc()
            self.failed.emit(str(exc) or "An unexpected error occurred during processing.")

    # ------------------------------------------------------------------------
    # Tool 1: Images to PDF
    # ------------------------------------------------------------------------
    def _run_images_to_pdf(self) -> None:
        orientation = self.options.get("orientation", "portrait")  # portrait | landscape
        page_size = self.options.get("page_size", "a4")  # a4 | letter | fit
        margin_mode = self.options.get("margin", "none")  # none | small | big
        merge_one = bool(self.options.get("merge_all", True))

        margin_pt = {"none": 0.0, "small": 24.0, "big": 54.0}.get(margin_mode, 0.0)

        def prepare_pil_image(item: WorkspaceItem) -> Tuple[bytes, int, int]:
            with Image.open(item.file_path) as im:
                im = ImageOps.exif_transpose(im)
                if item.rotation % 360 != 0:
                    # PIL rotate is counter-clockwise, so negate clockwise rotation
                    im = im.rotate(-item.rotation, expand=True)

                if im.mode in ("RGBA", "LA", "P"):
                    rgba = im.convert("RGBA")
                    bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                    im = Image.alpha_composite(bg, rgba).convert("RGB")
                elif im.mode != "RGB":
                    im = im.convert("RGB")

                w, h = im.size
                buf = io.BytesIO()
                # Preserve lossless PNG for crisp graphics, high-quality JPEG for large photos
                if Path(item.file_path).suffix.lower() in {".png", ".bmp", ".tif", ".tiff"} and (w * h <= 4_000_000):
                    im.save(buf, format="PNG", optimize=True)
                else:
                    im.save(buf, format="JPEG", quality=92, optimize=True)
                return buf.getvalue(), w, h

        def insert_image_page(doc: fitz.Document, img_bytes: bytes, img_w: int, img_h: int) -> None:
            if page_size == "fit":
                # Convert pixels at 96 DPI to PDF points (72 pt/in)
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
            target_rect = fitz.Rect(x0, y0, x0 + draw_w, y0 + draw_h)
            page.insert_image(target_rect, stream=img_bytes)

        total = len(self.items)
        if merge_one:
            out_doc = fitz.open()
            try:
                for idx, item in enumerate(self.items):
                    pct = int(((idx + 1) / max(total, 1)) * 95)
                    self.progress.emit(pct, f"Adding image {idx + 1} of {total}…")
                    img_bytes, w, h = prepare_pil_image(item)
                    insert_image_page(out_doc, img_bytes, w, h)
                self.progress.emit(98, "Saving merged PDF…")
                out_doc.save(self.output_path, garbage=3, deflate=True)
            finally:
                out_doc.close()

            final_size = format_bytes(os.path.getsize(self.output_path))
            self.completed.emit(
                f"Created PDF with {total} page(s) ({final_size}).",
                self.output_path,
            )
        else:
            out_dir = Path(self.output_path)
            out_dir.mkdir(parents=True, exist_ok=True)
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 98)
                self.progress.emit(pct, f"Converting {os.path.basename(item.file_path)}…")
                img_bytes, w, h = prepare_pil_image(item)
                single_doc = fitz.open()
                try:
                    insert_image_page(single_doc, img_bytes, w, h)
                    stem = Path(item.file_path).stem
                    candidate = out_dir / f"{stem}.pdf"
                    counter = 1
                    while candidate.exists():
                        candidate = out_dir / f"{stem}_{counter}.pdf"
                        counter += 1
                    single_doc.save(str(candidate), garbage=3, deflate=True)
                finally:
                    single_doc.close()

            self.completed.emit(
                f"Saved {total} individual PDF file(s) to output folder.",
                str(out_dir),
            )

    # ------------------------------------------------------------------------
    # Tool 2: PDF to Images
    # ------------------------------------------------------------------------
    def _run_pdf_to_images(self) -> None:
        img_format = self.options.get("format", "png").lower()  # png | jpg
        dpi = int(self.options.get("dpi", 150))
        color_mode = self.options.get("color_mode", "rgb")  # rgb | gray
        jpg_quality = int(self.options.get("jpg_quality", 90))

        out_dir = Path(self.output_path)
        out_dir.mkdir(parents=True, exist_ok=True)

        zoom = dpi / 72.0
        total = len(self.items)
        open_docs: Dict[str, fitz.Document] = {}

        try:
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 98)
                self.progress.emit(pct, f"Rendering page {idx + 1} of {total} at {dpi} DPI…")

                if item.file_path not in open_docs:
                    doc = fitz.open(item.file_path)
                    if doc.is_encrypted and item.password:
                        doc.authenticate(item.password)
                    open_docs[item.file_path] = doc
                else:
                    doc = open_docs[item.file_path]

                page = doc[item.page_index]
                mat = fitz.Matrix(zoom, zoom).prerotate(item.rotation)
                cs = fitz.csGRAY if color_mode == "gray" else fitz.csRGB
                pix = page.get_pixmap(matrix=mat, colorspace=cs, alpha=False)

                stem = Path(item.file_path).stem
                ext = "jpg" if img_format == "jpg" else "png"
                out_file = out_dir / f"{stem}_page_{item.page_index + 1:03d}.{ext}"
                counter = 1
                while out_file.exists():
                    out_file = out_dir / f"{stem}_page_{item.page_index + 1:03d}_{counter}.{ext}"
                    counter += 1

                if ext == "jpg":
                    mode = "L" if color_mode == "gray" else "RGB"
                    pil_img = Image.frombytes(mode, [pix.width, pix.height], pix.samples)
                    pil_img.save(str(out_file), format="JPEG", quality=jpg_quality, optimize=True)
                else:
                    pix.save(str(out_file))
        finally:
            for doc in open_docs.values():
                doc.close()

        self.completed.emit(
            f"Exported {total} page(s) as {img_format.upper()} ({dpi} DPI).",
            str(out_dir),
        )

    # ------------------------------------------------------------------------
    # Tool 3: Merge PDF
    # ------------------------------------------------------------------------
    def _run_merge_pdf(self) -> None:
        merge_mode = self.options.get("merge_mode", "sequential")  # sequential | interleave
        keep_bookmarks = bool(self.options.get("keep_bookmarks", True))
        pad_even = bool(self.options.get("pad_even", False))

        out_doc = fitz.open()
        opened_docs: List[Tuple[WorkspaceItem, fitz.Document]] = []

        try:
            for idx, item in enumerate(self.items):
                doc = fitz.open(item.file_path)
                if doc.is_encrypted and item.password:
                    doc.authenticate(item.password)
                opened_docs.append((item, doc))

            if merge_mode == "interleave" and all(it.kind == "pdf_doc" for it, _ in opened_docs):
                max_len = max((len(d) for _, d in opened_docs), default=0)
                for p_idx in range(max_len):
                    pct = int(((p_idx + 1) / max(max_len, 1)) * 92)
                    self.progress.emit(pct, f"Interleaving page {p_idx + 1} of {max_len}…")
                    for item, doc in opened_docs:
                        if p_idx < len(doc):
                            out_doc.insert_pdf(doc, from_page=p_idx, to_page=p_idx, links=keep_bookmarks)
                            if item.rotation % 360 != 0:
                                last_pg = out_doc[-1]
                                last_pg.set_rotation((last_pg.rotation + item.rotation) % 360)
            else:
                total = len(opened_docs)
                for idx, (item, doc) in enumerate(opened_docs):
                    pct = int(((idx + 1) / max(total, 1)) * 92)
                    self.progress.emit(pct, f"Merging item {idx + 1} of {total}…")
                    if item.kind == "pdf_page":
                        out_doc.insert_pdf(
                            doc,
                            from_page=item.page_index,
                            to_page=item.page_index,
                            links=keep_bookmarks,
                        )
                        if item.rotation % 360 != 0:
                            last_pg = out_doc[-1]
                            last_pg.set_rotation((last_pg.rotation + item.rotation) % 360)
                    else:
                        start_count = len(out_doc)
                        out_doc.insert_pdf(doc, links=keep_bookmarks)
                        if item.rotation % 360 != 0:
                            for p in range(start_count, len(out_doc)):
                                pg = out_doc[p]
                                pg.set_rotation((pg.rotation + item.rotation) % 360)
                        if pad_even and (len(doc) % 2 == 1) and (idx < total - 1):
                            last_rect = out_doc[-1].rect
                            out_doc.new_page(width=last_rect.width, height=last_rect.height)

            self.progress.emit(96, "Optimizing and saving merged PDF…")
            out_doc.save(self.output_path, garbage=3, deflate=True)
            total_out_pages = len(out_doc)
        finally:
            for _, d in opened_docs:
                d.close()
            out_doc.close()

        final_size = format_bytes(os.path.getsize(self.output_path))
        self.completed.emit(
            f"Merged into a {total_out_pages}-page PDF ({final_size}).",
            self.output_path,
        )

    # ------------------------------------------------------------------------
    # Tool 4: Split PDF
    # ------------------------------------------------------------------------
    def _run_split_pdf(self) -> None:
        split_mode = self.options.get("split_mode", "ranges")  # ranges | burst | interval
        range_text = self.options.get("range_text", "1")
        interval = max(1, int(self.options.get("interval", 1)))
        merge_ranges = bool(self.options.get("merge_ranges", True))

        # Build a virtual ordered page list from workspace items
        total_pages = len(self.items)
        open_docs: Dict[str, fitz.Document] = {}

        def get_doc(item: WorkspaceItem) -> fitz.Document:
            if item.file_path not in open_docs:
                d = fitz.open(item.file_path)
                if d.is_encrypted and item.password:
                    d.authenticate(item.password)
                open_docs[item.file_path] = d
            return open_docs[item.file_path]

        def build_doc_from_indices(indices: List[int]) -> fitz.Document:
            res = fitz.open()
            for idx in indices:
                it = self.items[idx]
                src = get_doc(it)
                res.insert_pdf(src, from_page=it.page_index, to_page=it.page_index)
                if it.rotation % 360 != 0:
                    pg = res[-1]
                    pg.set_rotation((pg.rotation + it.rotation) % 360)
            return res

        try:
            if split_mode == "ranges" and merge_ranges:
                indices = parse_page_ranges(range_text, total_pages)
                self.progress.emit(60, f"Extracting {len(indices)} selected page(s)…")
                out_doc = build_doc_from_indices(indices)
                try:
                    out_doc.save(self.output_path, garbage=3, deflate=True)
                finally:
                    out_doc.close()

                final_size = format_bytes(os.path.getsize(self.output_path))
                self.completed.emit(
                    f"Extracted {len(indices)} page(s) into PDF ({final_size}).",
                    self.output_path,
                )
            else:
                out_dir = Path(self.output_path)
                out_dir.mkdir(parents=True, exist_ok=True)
                base_stem = Path(self.items[0].file_path).stem

                if split_mode == "burst":
                    chunks = [[i] for i in range(total_pages)]
                elif split_mode == "interval":
                    chunks = [list(range(i, min(i + interval, total_pages))) for i in range(0, total_pages, interval)]
                else:
                    chunks = parse_range_groups(range_text, total_pages)

                for c_idx, chunk in enumerate(chunks):
                    pct = int(((c_idx + 1) / max(len(chunks), 1)) * 96)
                    self.progress.emit(pct, f"Writing split file {c_idx + 1} of {len(chunks)}…")
                    part_doc = build_doc_from_indices(chunk)
                    try:
                        if split_mode == "burst":
                            fname = f"{base_stem}_page_{chunk[0] + 1:03d}.pdf"
                        else:
                            fname = f"{base_stem}_part_{c_idx + 1:02d}.pdf"
                        target = out_dir / fname
                        counter = 1
                        while target.exists():
                            target = out_dir / f"{Path(fname).stem}_{counter}.pdf"
                            counter += 1
                        part_doc.save(str(target), garbage=3, deflate=True)
                    finally:
                        part_doc.close()

                self.completed.emit(
                    f"Split into {len(chunks)} separate PDF file(s).",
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
        total = len(self.items)

        try:
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 94)
                self.progress.emit(pct, f"Applying layout to page {idx + 1} of {total}…")

                if item.file_path not in open_docs:
                    d = fitz.open(item.file_path)
                    if d.is_encrypted and item.password:
                        d.authenticate(item.password)
                    open_docs[item.file_path] = d
                else:
                    d = open_docs[item.file_path]

                out_doc.insert_pdf(d, from_page=item.page_index, to_page=item.page_index)
                if item.rotation % 360 != 0:
                    pg = out_doc[-1]
                    pg.set_rotation((pg.rotation + item.rotation) % 360)

            self.progress.emit(97, "Saving organized PDF…")
            out_doc.save(self.output_path, garbage=3, deflate=True)
        finally:
            for d in open_docs.values():
                d.close()
            out_doc.close()

        final_size = format_bytes(os.path.getsize(self.output_path))
        self.completed.emit(
            f"Saved organized PDF with {total} page(s) ({final_size}).",
            self.output_path,
        )

    # ------------------------------------------------------------------------
    # Tool 6: Compress PDF
    # ------------------------------------------------------------------------
    def _run_compress_pdf(self) -> None:
        preset = self.options.get("preset", "recommended")  # extreme | recommended | light
        quality = int(self.options.get("quality", 65))
        optimize_images = bool(self.options.get("optimize_images", True))
        clean_streams = bool(self.options.get("clean_streams", True))
        grayscale = bool(self.options.get("grayscale", False))

        max_dim = {"extreme": 1100, "recommended": 1750, "light": 2500}.get(preset, 1750)

        out_doc = fitz.open()
        orig_total_bytes = 0

        try:
            for idx, item in enumerate(self.items):
                orig_total_bytes += item.file_size_bytes
                src = fitz.open(item.file_path)
                try:
                    if src.is_encrypted and item.password:
                        src.authenticate(item.password)
                    start_p = len(out_doc)
                    out_doc.insert_pdf(src)
                    if item.rotation % 360 != 0:
                        for p in range(start_p, len(out_doc)):
                            pg = out_doc[p]
                            pg.set_rotation((pg.rotation + item.rotation) % 360)
                finally:
                    src.close()

            total_pages = len(out_doc)
            processed_xrefs = set()

            if optimize_images:
                for p_idx in range(total_pages):
                    pct = int(((p_idx + 1) / max(total_pages, 1)) * 88)
                    self.progress.emit(pct, f"Optimizing images on page {p_idx + 1} of {total_pages}…")
                    page = out_doc[p_idx]
                    for img_info in page.get_images(full=True):
                        xref = img_info[0]
                        if xref in processed_xrefs:
                            continue
                        processed_xrefs.add(xref)
                        try:
                            extracted = out_doc.extract_image(xref)
                            if not extracted or "image" not in extracted:
                                continue
                            raw_bytes = extracted["image"]
                            with Image.open(io.BytesIO(raw_bytes)) as im:
                                w, h = im.size
                                if w < 64 or h < 64:
                                    continue

                                has_alpha = im.mode in ("RGBA", "LA") or (
                                    im.mode == "P" and "transparency" in im.info
                                )
                                if max(w, h) > max_dim:
                                    im.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)

                                buf = io.BytesIO()
                                if grayscale:
                                    im = im.convert("L")
                                    im.save(buf, format="JPEG", quality=quality, optimize=True)
                                elif has_alpha and preset == "light":
                                    im.save(buf, format="PNG", optimize=True)
                                else:
                                    if im.mode != "RGB":
                                        rgba = im.convert("RGBA")
                                        bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                                        im = Image.alpha_composite(bg, rgba).convert("RGB")
                                    im.save(buf, format="JPEG", quality=quality, optimize=True)

                                new_bytes = buf.getvalue()
                                if len(new_bytes) < len(raw_bytes):
                                    page.replace_image(xref, stream=new_bytes)
                        except Exception:
                            # Skip exotic color-space / mask XObjects safely
                            continue

            self.progress.emit(94, "Rebuilding cross-reference table & compressing streams…")
            if clean_streams:
                out_doc.save(self.output_path, garbage=4, deflate=True, clean=True)
            else:
                out_doc.save(self.output_path, garbage=2, deflate=True)
        finally:
            out_doc.close()

        new_bytes_size = os.path.getsize(self.output_path)
        if orig_total_bytes > 0:
            saved_pct = max(0.0, (1.0 - (new_bytes_size / orig_total_bytes)) * 100.0)
            summary = (
                f"Compressed from {format_bytes(orig_total_bytes)} to "
                f"{format_bytes(new_bytes_size)} ({saved_pct:.1f}% smaller)."
            )
        else:
            summary = f"Saved compressed PDF ({format_bytes(new_bytes_size)})."

        self.completed.emit(summary, self.output_path)

    # ------------------------------------------------------------------------
    # Tool 7: Protect / Unlock PDF
    # ------------------------------------------------------------------------
    def _run_security_pdf(self) -> None:
        sec_mode = self.options.get("security_mode", "protect")  # protect | unlock
        password = self.options.get("password", "")
        encryption_strength = self.options.get("encryption", "aes256")  # aes256 | aes128
        allow_print = bool(self.options.get("allow_print", True))
        allow_copy = bool(self.options.get("allow_copy", True))
        allow_edit = bool(self.options.get("allow_edit", False))

        if sec_mode == "protect" and not password:
            raise ValueError("Please enter a password to protect the PDF.")

        out_doc = fitz.open()
        try:
            total = len(self.items)
            for idx, item in enumerate(self.items):
                pct = int(((idx + 1) / max(total, 1)) * 88)
                self.progress.emit(pct, f"Processing {os.path.basename(item.file_path)}…")

                src = fitz.open(item.file_path)
                try:
                    if src.is_encrypted:
                        pwd_to_try = item.password or password
                        if not pwd_to_try or not src.authenticate(pwd_to_try):
                            raise ValueError(
                                f"Incorrect or missing password for '{os.path.basename(item.file_path)}'."
                            )
                    start_p = len(out_doc)
                    out_doc.insert_pdf(src)
                    if item.rotation % 360 != 0:
                        for p in range(start_p, len(out_doc)):
                            pg = out_doc[p]
                            pg.set_rotation((pg.rotation + item.rotation) % 360)
                finally:
                    src.close()

            self.progress.emit(95, "Applying security settings…")
            if sec_mode == "protect":
                perms = 0
                if allow_print:
                    perms |= fitz.PDF_PERM_PRINT
                if allow_copy:
                    perms |= fitz.PDF_PERM_COPY
                if allow_edit:
                    perms |= fitz.PDF_PERM_MODIFY | fitz.PDF_PERM_ANNOTATE

                enc_method = (
                    fitz.PDF_ENCRYPT_AES_256
                    if encryption_strength == "aes256"
                    else fitz.PDF_ENCRYPT_AES_128
                )
                out_doc.save(
                    self.output_path,
                    encryption=enc_method,
                    user_pw=password,
                    owner_pw=password,
                    permissions=perms,
                    garbage=3,
                    deflate=True,
                )
                msg = f"Protected PDF saved with {encryption_strength.upper()} encryption."
            else:
                out_doc.save(
                    self.output_path,
                    encryption=fitz.PDF_ENCRYPT_NONE,
                    garbage=3,
                    deflate=True,
                )
                msg = "Unlocked PDF saved without password restrictions."
        finally:
            out_doc.close()

        self.completed.emit(msg, self.output_path)


# ============================================================================
# 6. CUSTOM REUSABLE UI WIDGETS (CARDS, TOGGLES, PASSWORD DIALOG)
# ============================================================================


class PasswordPromptDialog(QDialog):
    """Clean, modern modal dialog to unlock password-protected PDFs on import."""

    def __init__(self, filename: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Encrypted PDF Password")
        self.setModal(True)
        self.setFixedWidth(400)
        self.setStyleSheet(
            """
            QDialog { background-color: #FFFFFF; }
            QLabel#TitleLbl { font-size: 15px; font-weight: 700; color: #1E2433; }
            QLabel#DescLbl { font-size: 12.5px; color: #5A657D; }
            QLineEdit {
                border: 1.5px solid #D5DCEB; border-radius: 8px;
                padding: 9px 12px; font-size: 13px; background: #F8FAFC; color: #1E2433;
            }
            QLineEdit:focus { border-color: #2563EB; background: #FFFFFF; }
            QPushButton#CancelBtn {
                background: #F1F5F9; color: #475569; border: none;
                border-radius: 8px; padding: 8px 16px; font-weight: 600;
            }
            QPushButton#CancelBtn:hover { background: #E2E8F0; }
            QPushButton#OkBtn {
                background: #2563EB; color: #FFFFFF; border: none;
                border-radius: 8px; padding: 8px 18px; font-weight: 600;
            }
            QPushButton#OkBtn:hover { background: #1D4ED8; }
            """
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 20)
        layout.setSpacing(12)

        title = QLabel("Password Required")
        title.setObjectName("TitleLbl")
        layout.addWidget(title)

        desc = QLabel(f"'{filename}' is password-protected.\nEnter its password to open and preview it:")
        desc.setObjectName("DescLbl")
        desc.setWordWrap(True)
        layout.addWidget(desc)

        self.input_edit = QLineEdit()
        self.input_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.input_edit.setPlaceholderText("Enter PDF password…")
        self.input_edit.returnPressed.connect(self.accept)
        layout.addWidget(self.input_edit)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        cancel_btn = QPushButton("Skip File")
        cancel_btn.setObjectName("CancelBtn")
        cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(cancel_btn)

        ok_btn = QPushButton("Unlock")
        ok_btn.setObjectName("OkBtn")
        ok_btn.clicked.connect(self.accept)
        btn_row.addWidget(ok_btn)
        layout.addLayout(btn_row)

    @property
    def password(self) -> str:
        return self.input_edit.text()


class VisualToggleGroup(QWidget):
    """
    A sleek, tactile segmented button group used in the right-hand settings sidebar
    (e.g., Portrait vs Landscape, A4 vs Letter vs Fit, No Margin vs Small vs Big).
    """

    changed = Signal(str)

    def __init__(
        self,
        options: List[Tuple[str, str, str]],  # (key, label, sublabel)
        default_key: str,
        columns: int = 2,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self._group = QButtonGroup(self)
        self._group.setExclusive(True)
        self._buttons: Dict[str, QPushButton] = {}

        grid = QGridLayout(self)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(8)

        for idx, (key, label, sublabel) in enumerate(options):
            btn = QPushButton()
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setMinimumHeight(48 if sublabel else 38)
            text = f"{label}\n{sublabel}" if sublabel else label
            btn.setText(text)
            btn.setObjectName("VisualToggleBtn")

            row = idx // columns
            col = idx % columns
            grid.addWidget(btn, row, col)
            self._group.addButton(btn)
            self._buttons[key] = btn

            if key == default_key:
                btn.setChecked(True)

            btn.clicked.connect(lambda checked, k=key: self.changed.emit(k))

    def current_key(self) -> str:
        for k, btn in self._buttons.items():
            if btn.isChecked():
                return k
        return next(iter(self._buttons.keys()), "")

    def set_current_key(self, key: str) -> None:
        if key in self._buttons:
            self._buttons[key].setChecked(True)


class HomeToolCard(QFrame):
    """
    Interactive iLovePDF-style launcher card on the compact Home Screen.
    Supports clicking to launch OR dropping files directly onto the card.
    """

    clicked = Signal(str)
    files_dropped = Signal(str, list)

    def __init__(self, spec: ToolSpec, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.spec = spec
        self.setAcceptDrops(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setObjectName("HomeToolCard")
        self.setMinimumHeight(112)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(14)

        icon_badge = QLabel()
        icon_badge.setFixedSize(48, 48)
        icon_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon_badge.setStyleSheet(
            f"background-color: {spec.badge_bg_hex}; border-radius: 12px;"
        )
        icon_badge.setPixmap(render_tool_icon(spec.tool_id, spec.accent_hex, 28))
        layout.addWidget(icon_badge)

        text_col = QVBoxLayout()
        text_col.setSpacing(4)
        text_col.setAlignment(Qt.AlignmentFlag.AlignVCenter)

        title_lbl = QLabel(spec.title)
        title_lbl.setStyleSheet("font-size: 14.5px; font-weight: 700; color: #1E2433; background: transparent;")
        text_col.addWidget(title_lbl)

        sub_lbl = QLabel(spec.subtitle)
        sub_lbl.setWordWrap(True)
        sub_lbl.setStyleSheet("font-size: 12px; color: #647087; background: transparent;")
        text_col.addWidget(sub_lbl)

        layout.addLayout(text_col, 1)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self.rect().contains(event.pos()):
            self.clicked.emit(self.spec.tool_id)
        super().mouseReleaseEvent(event)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setProperty("dragHover", True)
            self.style().unpolish(self)
            self.style().polish(self)

    def dragLeaveEvent(self, event) -> None:
        self.setProperty("dragHover", False)
        self.style().unpolish(self)
        self.style().polish(self)

    def dropEvent(self, event) -> None:
        self.setProperty("dragHover", False)
        self.style().unpolish(self)
        self.style().polish(self)
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths:
            event.acceptProposedAction()
            self.files_dropped.emit(self.spec.tool_id, paths)


class PreviewGridCard(QFrame):
    """
    Visual thumbnail card inside the Workspace Left Preview Grid.
    Provides:
      - Crisp preview image (rotated live when user clicks Rotate)
      - Index badge + Split highlight badge
      - Quick action buttons: Move Left, Rotate 90° CW, Move Right, Delete
      - Internal drag-and-drop reordering
    """

    move_requested = Signal(int, int)  # from_index, delta (-1 or +1)
    rotate_requested = Signal(int)  # index
    delete_requested = Signal(int)  # index
    reorder_dropped = Signal(int, int)  # from_index, to_index

    def __init__(self, index: int, total_count: int, item: WorkspaceItem, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.index = index
        self.total_count = total_count
        self.item = item
        self._drag_start_pos: Optional[QPoint] = None

        self.setAcceptDrops(True)
        self.setFixedSize(196, 268)
        self.setObjectName("PreviewCardSelected" if item.highlighted else "PreviewCard")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 8, 10, 10)
        layout.setSpacing(6)

        # Top row: Index pill + Delete button
        top_row = QHBoxLayout()
        top_row.setContentsMargins(0, 0, 0, 0)
        top_row.setSpacing(4)

        idx_badge = QLabel(f"#{index + 1}")
        idx_badge.setStyleSheet(
            "background-color: #1E2433; color: #FFFFFF; font-size: 11px; "
            "font-weight: 700; border-radius: 6px; padding: 2px 7px;"
        )
        top_row.addWidget(idx_badge)

        if item.rotation % 360 != 0:
            rot_badge = QLabel(f"{item.rotation % 360}°")
            rot_badge.setStyleSheet(
                "background-color: #EEF2FF; color: #4F46E5; font-size: 10.5px; "
                "font-weight: 700; border-radius: 6px; padding: 2px 6px;"
            )
            top_row.addWidget(rot_badge)

        if item.highlighted:
            sel_badge = QLabel("EXTRACT")
            sel_badge.setStyleSheet(
                "background-color: #FFEDD5; color: #EA580C; font-size: 10px; "
                "font-weight: 800; border-radius: 6px; padding: 2px 6px;"
            )
            top_row.addWidget(sel_badge)

        top_row.addStretch()

        del_btn = QPushButton("✕")
        del_btn.setToolTip("Remove item")
        del_btn.setFixedSize(24, 24)
        del_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        del_btn.setObjectName("CardDeleteBtn")
        del_btn.clicked.connect(lambda: self.delete_requested.emit(self.index))
        top_row.addWidget(del_btn)
        layout.addLayout(top_row)

        # Thumbnail display box
        thumb_lbl = QLabel()
        thumb_lbl.setFixedSize(174, 164)
        thumb_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        thumb_lbl.setStyleSheet(
            "background-color: #F8FAFC; border: 1px solid #EEF1F7; border-radius: 8px;"
        )
        if item.thumbnail and not item.thumbnail.isNull():
            pm = item.thumbnail
            if item.rotation % 360 != 0:
                from PySide6.QtGui import QTransform

                pm = pm.transformed(QTransform().rotate(item.rotation), Qt.TransformationMode.SmoothTransformation)
            scaled = pm.scaled(
                164,
                154,
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation,
            )
            thumb_lbl.setPixmap(scaled)
        else:
            thumb_lbl.setText("Loading…")
            thumb_lbl.setStyleSheet(
                "background-color: #F8FAFC; border: 1px dashed #CBD5E1; border-radius: 8px; "
                "color: #94A3B8; font-size: 11.5px;"
            )
        layout.addWidget(thumb_lbl)

        # Title & Meta
        title_lbl = QLabel(item.display_title)
        title_lbl.setToolTip(item.file_path)
        title_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_lbl.setStyleSheet("font-size: 12px; font-weight: 600; color: #1E2433; background: transparent;")
        layout.addWidget(title_lbl)

        meta_lbl = QLabel(item.display_meta)
        meta_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        meta_lbl.setStyleSheet("font-size: 11px; color: #647087; background: transparent;")
        layout.addWidget(meta_lbl)

        # Bottom mini action toolbar: Move Left | Rotate 90° | Move Right
        ctrl_row = QHBoxLayout()
        ctrl_row.setContentsMargins(0, 0, 0, 0)
        ctrl_row.setSpacing(6)

        left_btn = QPushButton("←")
        left_btn.setToolTip("Move earlier")
        left_btn.setEnabled(index > 0)
        left_btn.setFixedHeight(25)
        left_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        left_btn.setObjectName("CardMiniBtn")
        left_btn.clicked.connect(lambda: self.move_requested.emit(self.index, -1))
        ctrl_row.addWidget(left_btn)

        rot_btn = QPushButton("↻ 90°")
        rot_btn.setToolTip("Rotate 90° clockwise")
        rot_btn.setFixedHeight(25)
        rot_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        rot_btn.setObjectName("CardMiniBtn")
        rot_btn.clicked.connect(lambda: self.rotate_requested.emit(self.index))
        ctrl_row.addWidget(rot_btn, 1)

        right_btn = QPushButton("→")
        right_btn.setToolTip("Move later")
        right_btn.setEnabled(index < total_count - 1)
        right_btn.setFixedHeight(25)
        right_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        right_btn.setObjectName("CardMiniBtn")
        right_btn.clicked.connect(lambda: self.move_requested.emit(self.index, 1))
        ctrl_row.addWidget(right_btn)

        layout.addLayout(ctrl_row)

    # --- Internal Drag-and-Drop Reordering ---
    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_start_pos = event.pos()
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        if (
            self._drag_start_pos is not None
            and (event.buttons() & Qt.MouseButton.LeftButton)
            and (event.pos() - self._drag_start_pos).manhattanLength() >= 12
        ):
            drag = QDrag(self)
            mime = QMimeData()
            mime.setData(CARD_MIME_TYPE, str(self.index).encode("utf-8"))
            drag.setMimeData(mime)
            drag.setPixmap(self.grab().scaledToWidth(140, Qt.TransformationMode.SmoothTransformation))
            drag.setHotSpot(QPoint(70, 80))
            drag.exec(Qt.DropAction.MoveAction)
            self._drag_start_pos = None
        super().mouseMoveEvent(event)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasFormat(CARD_MIME_TYPE):
            event.acceptProposedAction()
            self.setStyleSheet("border: 2px solid #E5322D; border-radius: 12px; background: #FFF5F5;")
        elif event.mimeData().hasUrls():
            event.ignore()  # Bubble external file drops up to WorkspaceDropArea

    def dragLeaveEvent(self, event) -> None:
        self.setStyleSheet("")
        self.style().unpolish(self)
        self.style().polish(self)

    def dropEvent(self, event) -> None:
        self.setStyleSheet("")
        self.style().unpolish(self)
        self.style().polish(self)
        if event.mimeData().hasFormat(CARD_MIME_TYPE):
            src_idx = int(bytes(event.mimeData().data(CARD_MIME_TYPE)).decode("utf-8"))
            if src_idx != self.index:
                event.acceptProposedAction()
                self.reorder_dropped.emit(src_idx, self.index)


class AddMoreCard(QFrame):
    """Dashed '+' card placed at the end of the thumbnail grid for quick appending."""

    clicked = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setFixedSize(196, 268)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setObjectName("AddMoreCard")

        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(8)

        plus_lbl = QLabel("+")
        plus_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        plus_lbl.setFixedSize(52, 52)
        plus_lbl.setStyleSheet(
            "background-color: #FEE2E2; color: #E5322D; font-size: 28px; "
            "font-weight: 700; border-radius: 26px;"
        )
        layout.addWidget(plus_lbl, 0, Qt.AlignmentFlag.AlignCenter)

        txt_lbl = QLabel("Add More Files")
        txt_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        txt_lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #475569; background: transparent;")
        layout.addWidget(txt_lbl)

        hint_lbl = QLabel("Click or drop files")
        hint_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hint_lbl.setStyleSheet("font-size: 11px; color: #94A3B8; background: transparent;")
        layout.addWidget(hint_lbl)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self.rect().contains(event.pos()):
            self.clicked.emit()
        super().mouseReleaseEvent(event)


class DropScrollArea(QScrollArea):
    """Scrollable preview container that accepts external OS drag-and-drop files."""

    files_dropped = Signal(list)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setObjectName("PreviewScrollArea")

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
            if paths:
                event.acceptProposedAction()
                self.files_dropped.emit(paths)
        else:
            super().dropEvent(event)


# ============================================================================
# 7. MAIN APPLICATION WINDOW (COMPACT HOME LAUNCHER + SPLIT WORKSPACE)
# ============================================================================


class OfflinePDFMainWindow(QMainWindow):
    """
    Main application window managing two clean views:
      Page 0: Compact Home Screen (Launcher) with 7 iLovePDF-style tool cards
      Page 1: Split-Pane Workspace (Left Visual Preview Grid + Right Options Sidebar)
    """

    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.setWindowIcon(QIcon(render_tool_icon("merge_pdf", "#E5322D", 32)))
        self.setAcceptDrops(True)

        self.active_tool: Optional[ToolSpec] = None
        self.items: List[WorkspaceItem] = []
        self.merge_view_mode: str = "doc"  # "doc" | "page" for Merge PDF
        self.original_page_count: int = 0
        self.last_output_target: str = ""
        self.worker: Optional[ProcessingWorker] = None
        self.thread_pool = QThreadPool.globalInstance()

        self._apply_global_stylesheet()
        self._build_ui()
        self._enter_home_mode()

    # ------------------------------------------------------------------------
    # Global QSS Styling
    # ------------------------------------------------------------------------
    def _apply_global_stylesheet(self) -> None:
        self.setStyleSheet(
            """
            QMainWindow, QWidget#RootCentral {
                background-color: #F4F6FA;
                font-family: "Segoe UI", -apple-system, sans-serif;
                color: #1E2433;
            }
            QFrame#HomeToolCard {
                background-color: #FFFFFF;
                border: 1.5px solid #E4E8F2;
                border-radius: 14px;
            }
            QFrame#HomeToolCard:hover {
                border: 1.5px solid #E5322D;
                background-color: #FFFDFD;
            }
            QFrame#HomeToolCard[dragHover="true"] {
                border: 2px dashed #E5322D;
                background-color: #FFF5F5;
            }
            QFrame#WorkspaceTopBar {
                background-color: #FFFFFF;
                border-bottom: 1px solid #E4E8F2;
            }
            QFrame#RightSidebar {
                background-color: #FFFFFF;
                border-left: 1px solid #E4E8F2;
            }
            QScrollArea#PreviewScrollArea {
                background-color: #F4F6FA;
            }
            QWidget#GridContainer {
                background-color: #F4F6FA;
            }
            QFrame#PreviewCard {
                background-color: #FFFFFF;
                border: 1.5px solid #E2E7F2;
                border-radius: 12px;
            }
            QFrame#PreviewCard:hover {
                border: 1.5px solid #94A3B8;
            }
            QFrame#PreviewCardSelected {
                background-color: #FFFBF7;
                border: 2px solid #EA580C;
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
            QPushButton#BackBtn {
                background-color: #F1F5F9;
                color: #334155;
                border: 1px solid #E2E8F0;
                border-radius: 8px;
                padding: 7px 14px;
                font-size: 13px;
                font-weight: 700;
            }
            QPushButton#BackBtn:hover {
                background-color: #E2E8F0;
                color: #0F172A;
            }
            QPushButton#TopActionBtn {
                background-color: #FFFFFF;
                color: #334155;
                border: 1px solid #CBD5E1;
                border-radius: 8px;
                padding: 7px 13px;
                font-size: 12.5px;
                font-weight: 600;
            }
            QPushButton#TopActionBtn:hover {
                border-color: #E5322D;
                color: #E5322D;
                background-color: #FFF5F5;
            }
            QPushButton#CardDeleteBtn {
                background-color: #FEE2E2;
                color: #DC2626;
                border: none;
                border-radius: 12px;
                font-size: 11px;
                font-weight: 800;
            }
            QPushButton#CardDeleteBtn:hover {
                background-color: #DC2626;
                color: #FFFFFF;
            }
            QPushButton#CardMiniBtn {
                background-color: #F1F5F9;
                color: #334155;
                border: 1px solid #E2E8F0;
                border-radius: 6px;
                font-size: 11.5px;
                font-weight: 700;
            }
            QPushButton#CardMiniBtn:hover:enabled {
                background-color: #E2E8F0;
                color: #0F172A;
            }
            QPushButton#CardMiniBtn:disabled {
                color: #CBD5E1;
                background-color: #F8FAFC;
            }
            QPushButton#VisualToggleBtn {
                background-color: #F8FAFC;
                color: #475569;
                border: 1.5px solid #E2E8F0;
                border-radius: 10px;
                padding: 7px 10px;
                font-size: 12px;
                font-weight: 600;
            }
            QPushButton#VisualToggleBtn:hover {
                border-color: #94A3B8;
                background-color: #F1F5F9;
            }
            QPushButton#VisualToggleBtn:checked {
                background-color: #FFF1F2;
                color: #E5322D;
                border: 1.5px solid #E5322D;
                font-weight: 700;
            }
            QPushButton#PrimaryConvertBtn {
                background-color: #E5322D;
                color: #FFFFFF;
                border: none;
                border-radius: 12px;
                padding: 14px 20px;
                font-size: 15px;
                font-weight: 700;
            }
            QPushButton#PrimaryConvertBtn:hover:enabled {
                background-color: #C92622;
            }
            QPushButton#PrimaryConvertBtn:disabled {
                background-color: #CBD5E1;
                color: #F8FAFC;
            }
            QLineEdit {
                background-color: #F8FAFC;
                border: 1.5px solid #CBD5E1;
                border-radius: 8px;
                padding: 8px 11px;
                font-size: 13px;
                color: #1E2433;
            }
            QLineEdit:focus {
                border-color: #E5322D;
                background-color: #FFFFFF;
            }
            QCheckBox {
                font-size: 12.5px;
                color: #334155;
                spacing: 8px;
            }
            QLabel#SectionHeader {
                font-size: 12px;
                font-weight: 700;
                color: #475569;
                text-transform: uppercase;
                letter-spacing: 0.5px;
            }
            """
        )

    # ------------------------------------------------------------------------
    # UI Construction (Home Stack + Workspace Stack)
    # ------------------------------------------------------------------------
    def _build_ui(self) -> None:
        central = QWidget()
        central.setObjectName("RootCentral")
        self.setCentralWidget(central)

        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        self.stack = QStackedWidget()
        root_layout.addWidget(self.stack)

        self.home_page = self._build_home_page()
        self.workspace_page = self._build_workspace_page()

        self.stack.addWidget(self.home_page)
        self.stack.addWidget(self.workspace_page)

    def _build_home_page(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)
        outer.setContentsMargins(28, 24, 28, 22)
        outer.setSpacing(18)

        # Header Row
        header = QHBoxLayout()
        brand_col = QVBoxLayout()
        brand_col.setSpacing(3)

        title_row = QHBoxLayout()
        title_row.setSpacing(10)
        logo_lbl = QLabel()
        logo_lbl.setPixmap(render_tool_icon("merge_pdf", "#E5322D", 28))
        title_row.addWidget(logo_lbl)

        title_lbl = QLabel(APP_NAME)
        title_lbl.setStyleSheet("font-size: 22px; font-weight: 800; color: #1E2433;")
        title_row.addWidget(title_lbl)

        offline_pill = QLabel("100% OFFLINE")
        offline_pill.setStyleSheet(
            "background-color: #DCFCE7; color: #15803D; font-size: 10.5px; "
            "font-weight: 800; padding: 3px 9px; border-radius: 10px;"
        )
        title_row.addWidget(offline_pill)
        title_row.addStretch()
        brand_col.addLayout(title_row)

        sub_lbl = QLabel(APP_SUBTITLE)
        sub_lbl.setStyleSheet("font-size: 13px; color: #647087;")
        brand_col.addWidget(sub_lbl)
        header.addLayout(brand_col)
        outer.addLayout(header)

        # Tool Cards Grid (2 columns x 4 rows)
        grid = QGridLayout()
        grid.setSpacing(14)
        for idx, spec in enumerate(TOOLS):
            card = HomeToolCard(spec)
            card.clicked.connect(self._on_home_tool_clicked)
            card.files_dropped.connect(self._on_home_tool_dropped)
            grid.addWidget(card, idx // 2, idx % 2)
        outer.addLayout(grid, 1)

        # Footer Hint
        footer_lbl = QLabel("Tip: Click any tool to select files, or drag & drop PDFs/images directly onto a tool card.")
        footer_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        footer_lbl.setStyleSheet("font-size: 12px; color: #7B879E;")
        outer.addWidget(footer_lbl)

        return page

    def _build_workspace_page(self) -> QWidget:
        page = QWidget()
        main_col = QVBoxLayout(page)
        main_col.setContentsMargins(0, 0, 0, 0)
        main_col.setSpacing(0)

        # --- Top Navigation & Toolbar ---
        top_bar = QFrame()
        top_bar.setObjectName("WorkspaceTopBar")
        top_bar.setFixedHeight(58)
        top_layout = QHBoxLayout(top_bar)
        top_layout.setContentsMargins(16, 8, 16, 8)
        top_layout.setSpacing(12)

        self.back_btn = QPushButton("← Back")
        self.back_btn.setObjectName("BackBtn")
        self.back_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.back_btn.clicked.connect(self._enter_home_mode)
        top_layout.addWidget(self.back_btn)

        self.ws_tool_icon = QLabel()
        top_layout.addWidget(self.ws_tool_icon)

        self.ws_tool_title = QLabel("Tool Title")
        self.ws_tool_title.setStyleSheet("font-size: 16px; font-weight: 800; color: #1E2433;")
        top_layout.addWidget(self.ws_tool_title)

        self.ws_count_pill = QLabel("0 items")
        self.ws_count_pill.setStyleSheet(
            "background-color: #F1F5F9; color: #475569; font-size: 12px; "
            "font-weight: 700; padding: 3px 10px; border-radius: 10px;"
        )
        top_layout.addWidget(self.ws_count_pill)

        top_layout.addStretch()

        # Merge View Mode switcher (visible only in Merge PDF)
        self.merge_view_btn = QPushButton("Switch to Page View")
        self.merge_view_btn.setObjectName("TopActionBtn")
        self.merge_view_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.merge_view_btn.clicked.connect(self._toggle_merge_view_mode)
        self.merge_view_btn.hide()
        top_layout.addWidget(self.merge_view_btn)

        self.add_files_btn = QPushButton("+ Add Files")
        self.add_files_btn.setObjectName("TopActionBtn")
        self.add_files_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.add_files_btn.clicked.connect(self._prompt_add_files)
        top_layout.addWidget(self.add_files_btn)

        self.clear_btn = QPushButton("Clear All")
        self.clear_btn.setObjectName("TopActionBtn")
        self.clear_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.clear_btn.clicked.connect(self._clear_workspace_items)
        top_layout.addWidget(self.clear_btn)

        main_col.addWidget(top_bar)

        # --- Split-Pane Body (Left Preview Grid + Right Options Sidebar) ---
        split_row = QHBoxLayout()
        split_row.setContentsMargins(0, 0, 0, 0)
        split_row.setSpacing(0)

        # Left Pane: Visual Preview Grid + Empty Dropzone
        self.left_stack = QStackedWidget()
        split_row.addWidget(self.left_stack, 1)

        # Left State 0: Empty Dropzone
        self.empty_dropzone = self._build_empty_dropzone()
        self.left_stack.addWidget(self.empty_dropzone)

        # Left State 1: Scrollable Visual Card Grid
        self.preview_scroll = DropScrollArea()
        self.preview_scroll.files_dropped.connect(self._ingest_file_paths)
        self.grid_container = QWidget()
        self.grid_container.setObjectName("GridContainer")
        self.cards_grid = QGridLayout(self.grid_container)
        self.cards_grid.setContentsMargins(20, 20, 20, 20)
        self.cards_grid.setSpacing(16)
        self.cards_grid.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.preview_scroll.setWidget(self.grid_container)
        self.left_stack.addWidget(self.preview_scroll)

        # Right Pane: Context-Aware Settings Sidebar + Prominent Convert/Save Button
        sidebar = QFrame()
        sidebar.setObjectName("RightSidebar")
        sidebar.setFixedWidth(345)
        sb_layout = QVBoxLayout(sidebar)
        sb_layout.setContentsMargins(20, 18, 20, 18)
        sb_layout.setSpacing(14)

        sb_header = QLabel("Tool Options")
        sb_header.setStyleSheet("font-size: 16px; font-weight: 800; color: #1E2433;")
        sb_layout.addWidget(sb_header)

        line = QFrame()
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #E4E8F2;")
        sb_layout.addWidget(line)

        # Context-aware settings stack (one clean panel per tool)
        self.options_stack = QStackedWidget()
        self.option_panels: Dict[str, QWidget] = {
            "images_to_pdf": self._build_opts_images_to_pdf(),
            "pdf_to_images": self._build_opts_pdf_to_images(),
            "merge_pdf": self._build_opts_merge_pdf(),
            "split_pdf": self._build_opts_split_pdf(),
            "organize_pdf": self._build_opts_organize_pdf(),
            "compress_pdf": self._build_opts_compress_pdf(),
            "security_pdf": self._build_opts_security_pdf(),
        }
        for tid in [t.tool_id for t in TOOLS]:
            self.options_stack.addWidget(self.option_panels[tid])

        sb_layout.addWidget(self.options_stack, 1)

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
        self.status_lbl.setStyleSheet("font-size: 12px; font-weight: 600; color: #334155; border: none;")
        banner_col.addWidget(self.status_lbl)

        self.open_output_btn = QPushButton("Open Output Location")
        self.open_output_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.open_output_btn.setStyleSheet(
            "background-color: #16A34A; color: #FFFFFF; border: none; border-radius: 7px; "
            "padding: 6px 10px; font-size: 12px; font-weight: 700;"
        )
        self.open_output_btn.clicked.connect(self._open_last_output)
        self.open_output_btn.hide()
        banner_col.addWidget(self.open_output_btn)

        self.status_banner.hide()
        sb_layout.addWidget(self.status_banner)

        # Prominent Bottom Action Button
        self.convert_btn = QPushButton("Convert / Save")
        self.convert_btn.setObjectName("PrimaryConvertBtn")
        self.convert_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.convert_btn.clicked.connect(self._on_convert_clicked)
        sb_layout.addWidget(self.convert_btn)

        split_row.addWidget(sidebar)
        main_col.addLayout(split_row, 1)

        return page

    def _build_empty_dropzone(self) -> QWidget:
        wrapper = QWidget()
        layout = QVBoxLayout(wrapper)
        layout.setContentsMargins(36, 36, 36, 36)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)

        box = QFrame()
        box.setFixedSize(440, 270)
        box.setStyleSheet(
            "QFrame { background-color: #FFFFFF; border: 2px dashed #CBD5E1; border-radius: 18px; }"
        )
        box_col = QVBoxLayout(box)
        box_col.setAlignment(Qt.AlignmentFlag.AlignCenter)
        box_col.setSpacing(12)

        self.dropzone_icon = QLabel()
        self.dropzone_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        box_col.addWidget(self.dropzone_icon)

        self.dropzone_title = QLabel("Drop files here to begin")
        self.dropzone_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.dropzone_title.setStyleSheet("font-size: 16px; font-weight: 700; color: #1E2433; border: none;")
        box_col.addWidget(self.dropzone_title)

        self.dropzone_sub = QLabel("or click the button below to browse your computer")
        self.dropzone_sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.dropzone_sub.setStyleSheet("font-size: 12.5px; color: #647087; border: none;")
        box_col.addWidget(self.dropzone_sub)

        select_btn = QPushButton("Select Files")
        select_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        select_btn.setStyleSheet(
            "background-color: #E5322D; color: #FFFFFF; border: none; border-radius: 10px; "
            "padding: 10px 26px; font-size: 13.5px; font-weight: 700;"
        )
        select_btn.clicked.connect(self._prompt_add_files)
        box_col.addWidget(select_btn, 0, Qt.AlignmentFlag.AlignCenter)

        layout.addWidget(box)
        return wrapper

    # ------------------------------------------------------------------------
    # Context-Aware Right Sidebar Option Panels (One per Tool)
    # ------------------------------------------------------------------------
    def _build_opts_images_to_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(14)

        lbl1 = QLabel("Page Orientation")
        lbl1.setObjectName("SectionHeader")
        col.addWidget(lbl1)
        self.img2pdf_orientation = VisualToggleGroup(
            [("portrait", "Portrait", "Vertical"), ("landscape", "Landscape", "Horizontal")],
            default_key="portrait",
            columns=2,
        )
        col.addWidget(self.img2pdf_orientation)

        lbl2 = QLabel("Page Size")
        lbl2.setObjectName("SectionHeader")
        col.addWidget(lbl2)
        self.img2pdf_pagesize = VisualToggleGroup(
            [
                ("a4", "A4", "210×297 mm"),
                ("letter", "Letter", "8.5×11 in"),
                ("fit", "Fit to Image", "Original size"),
            ],
            default_key="a4",
            columns=3,
        )
        col.addWidget(self.img2pdf_pagesize)

        lbl3 = QLabel("Margin")
        lbl3.setObjectName("SectionHeader")
        col.addWidget(lbl3)
        self.img2pdf_margin = VisualToggleGroup(
            [
                ("none", "No Margin", "0 mm"),
                ("small", "Small", "8 mm"),
                ("big", "Big", "19 mm"),
            ],
            default_key="none",
            columns=3,
        )
        col.addWidget(self.img2pdf_margin)

        self.img2pdf_merge_chk = QCheckBox("Merge all images into one PDF file")
        self.img2pdf_merge_chk.setChecked(True)
        col.addWidget(self.img2pdf_merge_chk)

        col.addStretch()
        return panel

    def _build_opts_pdf_to_images(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(14)

        lbl1 = QLabel("Output Image Format")
        lbl1.setObjectName("SectionHeader")
        col.addWidget(lbl1)
        self.pdf2img_format = VisualToggleGroup(
            [("png", "PNG", "Lossless sharp"), ("jpg", "JPG", "Smaller size")],
            default_key="png",
            columns=2,
        )
        self.pdf2img_format.changed.connect(self._on_pdf2img_format_changed)
        col.addWidget(self.pdf2img_format)

        lbl2 = QLabel("Render Quality (DPI)")
        lbl2.setObjectName("SectionHeader")
        col.addWidget(lbl2)
        self.pdf2img_dpi = VisualToggleGroup(
            [
                ("150", "150 DPI", "Standard"),
                ("300", "300 DPI", "Print HD"),
                ("600", "600 DPI", "Ultra"),
            ],
            default_key="150",
            columns=3,
        )
        col.addWidget(self.pdf2img_dpi)

        lbl3 = QLabel("Color Mode")
        lbl3.setObjectName("SectionHeader")
        col.addWidget(lbl3)
        self.pdf2img_color = VisualToggleGroup(
            [("rgb", "Full Color", "RGB"), ("gray", "Grayscale", "B&W")],
            default_key="rgb",
            columns=2,
        )
        col.addWidget(self.pdf2img_color)

        self.pdf2img_quality_box = QWidget()
        q_col = QVBoxLayout(self.pdf2img_quality_box)
        q_col.setContentsMargins(0, 0, 0, 0)
        q_col.setSpacing(6)
        self.pdf2img_q_lbl = QLabel("JPEG Quality: 90%")
        self.pdf2img_q_lbl.setObjectName("SectionHeader")
        q_col.addWidget(self.pdf2img_q_lbl)
        self.pdf2img_q_slider = QSlider(Qt.Orientation.Horizontal)
        self.pdf2img_q_slider.setRange(50, 100)
        self.pdf2img_q_slider.setValue(90)
        self.pdf2img_q_slider.valueChanged.connect(lambda v: self.pdf2img_q_lbl.setText(f"JPEG Quality: {v}%"))
        q_col.addWidget(self.pdf2img_q_slider)
        self.pdf2img_quality_box.hide()
        col.addWidget(self.pdf2img_quality_box)

        col.addStretch()
        return panel

    def _on_pdf2img_format_changed(self, fmt: str) -> None:
        self.pdf2img_quality_box.setVisible(fmt == "jpg")

    def _build_opts_merge_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(14)

        lbl1 = QLabel("Merge Order Mode")
        lbl1.setObjectName("SectionHeader")
        col.addWidget(lbl1)
        self.merge_mode_toggle = VisualToggleGroup(
            [
                ("sequential", "Sequential", "Append in order"),
                ("interleave", "Interleave", "Alternate pages"),
            ],
            default_key="sequential",
            columns=2,
        )
        col.addWidget(self.merge_mode_toggle)

        self.merge_bookmarks_chk = QCheckBox("Preserve internal links & outlines")
        self.merge_bookmarks_chk.setChecked(True)
        col.addWidget(self.merge_bookmarks_chk)

        self.merge_pad_even_chk = QCheckBox("Insert blank page after odd-page PDFs")
        self.merge_pad_even_chk.setChecked(False)
        col.addWidget(self.merge_pad_even_chk)

        tip = QLabel("Drag cards on the left grid to change the exact merge order.")
        tip.setWordWrap(True)
        tip.setStyleSheet(
            "background-color: #F8FAFC; color: #647087; border: 1px solid #E2E8F0; "
            "border-radius: 8px; padding: 10px; font-size: 12px;"
        )
        col.addWidget(tip)
        col.addStretch()
        return panel

    def _build_opts_split_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(14)

        lbl1 = QLabel("Split Mode")
        lbl1.setObjectName("SectionHeader")
        col.addWidget(lbl1)
        self.split_mode_toggle = VisualToggleGroup(
            [
                ("ranges", "Custom Ranges", "e.g. 1-3, 5"),
                ("burst", "Burst All", "1 PDF per page"),
                ("interval", "Fixed Step", "Every N pages"),
            ],
            default_key="ranges",
            columns=3,
        )
        self.split_mode_toggle.changed.connect(self._on_split_settings_changed)
        col.addWidget(self.split_mode_toggle)

        # Custom Ranges Input Container
        self.split_range_box = QWidget()
        r_col = QVBoxLayout(self.split_range_box)
        r_col.setContentsMargins(0, 0, 0, 0)
        r_col.setSpacing(8)
        r_lbl = QLabel("Page Ranges (1-indexed)")
        r_lbl.setObjectName("SectionHeader")
        r_col.addWidget(r_lbl)

        self.split_range_edit = QLineEdit("1")
        self.split_range_edit.setPlaceholderText("e.g. 1-3, 5, 8-10")
        self.split_range_edit.textChanged.connect(self._on_split_settings_changed)
        r_col.addWidget(self.split_range_edit)

        self.split_merge_ranges_chk = QCheckBox("Merge extracted ranges into one PDF")
        self.split_merge_ranges_chk.setChecked(True)
        r_col.addWidget(self.split_merge_ranges_chk)
        col.addWidget(self.split_range_box)

        # Fixed Interval Container
        self.split_interval_box = QWidget()
        i_col = QVBoxLayout(self.split_interval_box)
        i_col.setContentsMargins(0, 0, 0, 0)
        i_col.setSpacing(8)
        i_lbl = QLabel("Pages per Split File")
        i_lbl.setObjectName("SectionHeader")
        i_col.addWidget(i_lbl)
        self.split_interval_edit = QLineEdit("2")
        self.split_interval_edit.setPlaceholderText("Number of pages (e.g. 2)")
        i_col.addWidget(self.split_interval_edit)
        self.split_interval_box.hide()
        col.addWidget(self.split_interval_box)

        self.split_preview_hint = QLabel("Highlighted pages on the left will be extracted.")
        self.split_preview_hint.setWordWrap(True)
        self.split_preview_hint.setStyleSheet(
            "background-color: #FFF7ED; color: #C2410C; border: 1px solid #FED7AA; "
            "border-radius: 8px; padding: 9px; font-size: 12px;"
        )
        col.addWidget(self.split_preview_hint)

        col.addStretch()
        return panel

    def _on_split_settings_changed(self, *args) -> None:
        mode = self.split_mode_toggle.current_key()
        self.split_range_box.setVisible(mode == "ranges")
        self.split_interval_box.setVisible(mode == "interval")

        if not self.items:
            return

        total = len(self.items)
        highlighted_indices = set()
        if mode == "burst":
            highlighted_indices = set(range(total))
            self.split_preview_hint.setText(f"All {total} page(s) will be saved as separate PDFs.")
        elif mode == "interval":
            highlighted_indices = set(range(total))
            val = self.split_interval_edit.text().strip()
            step = int(val) if val.isdigit() and int(val) > 0 else 1
            parts = math.ceil(total / step)
            self.split_preview_hint.setText(f"Will create {parts} PDF file(s) of {step} page(s) each.")
        else:
            try:
                idxs = parse_page_ranges(self.split_range_edit.text(), total)
                highlighted_indices = set(idxs)
                self.split_preview_hint.setText(f"{len(idxs)} page(s) matched and highlighted in orange.")
            except ValueError as err:
                self.split_preview_hint.setText(str(err))

        for i, it in enumerate(self.items):
            it.highlighted = i in highlighted_indices
        self._rebuild_preview_grid()

    def _build_opts_organize_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(14)

        lbl1 = QLabel("Bulk Page Rotation")
        lbl1.setObjectName("SectionHeader")
        col.addWidget(lbl1)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        rot_l = QPushButton("↺ Left 90°")
        rot_l.setObjectName("TopActionBtn")
        rot_l.setCursor(Qt.CursorShape.PointingHandCursor)
        rot_l.clicked.connect(lambda: self._rotate_all_items(-90))
        btn_row.addWidget(rot_l)

        rot_r = QPushButton("↻ Right 90°")
        rot_r.setObjectName("TopActionBtn")
        rot_r.setCursor(Qt.CursorShape.PointingHandCursor)
        rot_r.clicked.connect(lambda: self._rotate_all_items(90))
        btn_row.addWidget(rot_r)
        col.addLayout(btn_row)

        reset_rot_btn = QPushButton("Reset All Rotations")
        reset_rot_btn.setObjectName("TopActionBtn")
        reset_rot_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        reset_rot_btn.clicked.connect(self._reset_all_rotations)
        col.addWidget(reset_rot_btn)

        self.organize_stats_lbl = QLabel("Pages: 0")
        self.organize_stats_lbl.setWordWrap(True)
        self.organize_stats_lbl.setStyleSheet(
            "background-color: #EEF2FF; color: #3730A3; border: 1px solid #C7D2FE; "
            "border-radius: 8px; padding: 10px; font-size: 12.5px; font-weight: 600;"
        )
        col.addWidget(self.organize_stats_lbl)

        col.addStretch()
        return panel

    def _build_opts_compress_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(14)

        lbl1 = QLabel("Compression Level")
        lbl1.setObjectName("SectionHeader")
        col.addWidget(lbl1)
        self.compress_preset = VisualToggleGroup(
            [
                ("extreme", "Extreme", "Smallest size"),
                ("recommended", "Balanced", "Recommended"),
                ("light", "Light", "High quality"),
            ],
            default_key="recommended",
            columns=3,
        )
        self.compress_preset.changed.connect(self._on_compress_preset_changed)
        col.addWidget(self.compress_preset)

        self.compress_q_lbl = QLabel("Image Quality: 65%")
        self.compress_q_lbl.setObjectName("SectionHeader")
        col.addWidget(self.compress_q_lbl)

        self.compress_q_slider = QSlider(Qt.Orientation.Horizontal)
        self.compress_q_slider.setRange(20, 95)
        self.compress_q_slider.setValue(65)
        self.compress_q_slider.valueChanged.connect(
            lambda v: self.compress_q_lbl.setText(f"Image Quality: {v}%")
        )
        col.addWidget(self.compress_q_slider)

        self.compress_images_chk = QCheckBox("Downsample & optimize embedded images")
        self.compress_images_chk.setChecked(True)
        col.addWidget(self.compress_images_chk)

        self.compress_streams_chk = QCheckBox("Deep clean unused PDF objects & streams")
        self.compress_streams_chk.setChecked(True)
        col.addWidget(self.compress_streams_chk)

        self.compress_gray_chk = QCheckBox("Convert images to grayscale (extra savings)")
        self.compress_gray_chk.setChecked(False)
        col.addWidget(self.compress_gray_chk)

        col.addStretch()
        return panel

    def _on_compress_preset_changed(self, preset: str) -> None:
        mapping = {"extreme": 40, "recommended": 65, "light": 85}
        if preset in mapping:
            self.compress_q_slider.setValue(mapping[preset])

    def _build_opts_security_pdf(self) -> QWidget:
        panel = QWidget()
        col = QVBoxLayout(panel)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(14)

        lbl1 = QLabel("Security Action")
        lbl1.setObjectName("SectionHeader")
        col.addWidget(lbl1)
        self.sec_mode_toggle = VisualToggleGroup(
            [
                ("protect", "Protect PDF", "Add password"),
                ("unlock", "Unlock PDF", "Remove password"),
            ],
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

        self.sec_show_pwd_chk = QCheckBox("Show password")
        self.sec_show_pwd_chk.toggled.connect(
            lambda checked: self.sec_pwd_edit.setEchoMode(
                QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
            )
        )
        col.addWidget(self.sec_show_pwd_chk)

        # Protect-only permissions section
        self.sec_protect_box = QWidget()
        p_col = QVBoxLayout(self.sec_protect_box)
        p_col.setContentsMargins(0, 0, 0, 0)
        p_col.setSpacing(10)

        enc_lbl = QLabel("Encryption Standard")
        enc_lbl.setObjectName("SectionHeader")
        p_col.addWidget(enc_lbl)

        self.sec_enc_toggle = VisualToggleGroup(
            [("aes256", "AES-256", "Maximum security"), ("aes128", "AES-128", "Legacy compatible")],
            default_key="aes256",
            columns=2,
        )
        p_col.addWidget(self.sec_enc_toggle)

        perm_lbl = QLabel("Document Permissions")
        perm_lbl.setObjectName("SectionHeader")
        p_col.addWidget(perm_lbl)

        self.sec_print_chk = QCheckBox("Allow printing")
        self.sec_print_chk.setChecked(True)
        p_col.addWidget(self.sec_print_chk)

        self.sec_copy_chk = QCheckBox("Allow copying text & graphics")
        self.sec_copy_chk.setChecked(True)
        p_col.addWidget(self.sec_copy_chk)

        self.sec_edit_chk = QCheckBox("Allow editing & annotations")
        self.sec_edit_chk.setChecked(False)
        p_col.addWidget(self.sec_edit_chk)

        col.addWidget(self.sec_protect_box)
        col.addStretch()
        return panel

    def _on_security_mode_changed(self, mode: str) -> None:
        is_protect = mode == "protect"
        self.sec_protect_box.setVisible(is_protect)
        self.sec_pwd_lbl.setText("Set Document Password" if is_protect else "Current PDF Password (if locked)")

    # ------------------------------------------------------------------------
    # Navigation: Compact Home Launcher <-> Split-Pane Workspace
    # ------------------------------------------------------------------------
    def _enter_home_mode(self) -> None:
        self.active_tool = None
        self.items.clear()
        self.stack.setCurrentWidget(self.home_page)
        self.setMinimumSize(780, 540)
        self.resize(860, 580)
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

        self.ws_tool_icon.setPixmap(render_tool_icon(spec.tool_id, spec.accent_hex, 24))
        self.ws_tool_title.setText(spec.title)
        self.convert_btn.setText(spec.action_label)
        self.dropzone_icon.setPixmap(render_tool_icon(spec.tool_id, spec.accent_hex, 44))

        if spec.accepts == "images":
            self.dropzone_title.setText("Drop Images Here (JPG, PNG, WebP, BMP, TIFF)")
        else:
            self.dropzone_title.setText("Drop PDF File(s) Here")

        self.merge_view_btn.setVisible(tool_id == "merge_pdf")
        self.merge_view_btn.setText("Switch to Page View")

        # Activate corresponding right-sidebar options panel
        idx = [t.tool_id for t in TOOLS].index(tool_id)
        self.options_stack.setCurrentIndex(idx)

        self.stack.setCurrentWidget(self.workspace_page)
        self.setMinimumSize(980, 650)
        if self.width() < 1120 or self.height() < 700:
            self.resize(1160, 730)
            self._center_on_screen()

        self._refresh_workspace_state()

    def _center_on_screen(self) -> None:
        screen = QApplication.primaryScreen()
        if screen:
            geo = screen.availableGeometry()
            self.move(
                geo.x() + (geo.width() - self.width()) // 2,
                geo.y() + (geo.height() - self.height()) // 2,
            )

    def _on_home_tool_clicked(self, tool_id: str) -> None:
        self._enter_workspace_mode(tool_id)
        self._prompt_add_files()

    def _on_home_tool_dropped(self, tool_id: str, paths: List[str]) -> None:
        self._enter_workspace_mode(tool_id)
        self._ingest_file_paths(paths)

    # Support dropping files anywhere onto the Home Screen window background
    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dropEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
            if not paths:
                return
            event.acceptProposedAction()
            if self.stack.currentWidget() == self.home_page:
                # Auto-route to Images to PDF if images dropped, else Merge PDF
                exts = {Path(p).suffix.lower() for p in paths if os.path.isfile(p)}
                target_tool = "images_to_pdf" if exts and exts.issubset(IMAGE_EXTENSIONS) else "merge_pdf"
                self._enter_workspace_mode(target_tool)
            self._ingest_file_paths(paths)

    # ------------------------------------------------------------------------
    # File Selection & Ingestion
    # ------------------------------------------------------------------------
    def _prompt_add_files(self) -> None:
        if not self.active_tool:
            return
        if self.active_tool.accepts == "images":
            filt = "Images (*.jpg *.jpeg *.png *.webp *.bmp *.tif *.tiff)"
        else:
            filt = "PDF Documents (*.pdf)"

        paths, _ = QFileDialog.getOpenFileNames(self, f"Select Files — {self.active_tool.title}", "", filt)
        if paths:
            self._ingest_file_paths(paths)

    def _ingest_file_paths(self, paths: List[str]) -> None:
        if not self.active_tool:
            return

        # Expand folders if any were dropped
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

        for path in expanded:
            ext = Path(path).suffix.lower()
            if self.active_tool.accepts == "images":
                if ext not in IMAGE_EXTENSIONS:
                    skipped += 1
                    continue
                item = WorkspaceItem(
                    item_id=uuid.uuid4().hex,
                    kind="image",
                    file_path=path,
                    file_size_bytes=os.path.getsize(path),
                )
                new_items.append(item)
            else:
                if ext not in PDF_EXTENSIONS:
                    skipped += 1
                    continue
                new_items.extend(self._load_pdf_items(path))

        if new_items:
            self.items.extend(new_items)
            self.original_page_count += len(new_items)
            self._enqueue_thumbnails(new_items)

        if skipped > 0:
            self._show_banner(f"Skipped {skipped} unsupported file(s) for {self.active_tool.title}.", is_error=False)

        self._refresh_workspace_state()

    def _load_pdf_items(self, path: str) -> List[WorkspaceItem]:
        """Opens a PDF, prompts for password if needed, and creates WorkspaceItems."""
        assert self.active_tool is not None
        tool_id = self.active_tool.tool_id
        fsize = os.path.getsize(path)
        password = ""
        is_enc = False

        doc = fitz.open(path)
        try:
            if doc.is_encrypted:
                is_enc = True
                # In Unlock mode, allow loading locked PDF without immediate prompt if user prefers sidebar
                if tool_id != "security_pdf":
                    dlg = PasswordPromptDialog(os.path.basename(path), self)
                    if dlg.exec() == QDialog.DialogCode.Accepted and dlg.password:
                        if doc.authenticate(dlg.password):
                            password = dlg.password
                            is_enc = False
                        else:
                            self._show_banner(f"Incorrect password for '{os.path.basename(path)}'.", is_error=True)
                            return []
                    else:
                        return []

            page_count = max(1, len(doc))

            # Doc-level cards for Merge (in doc mode), Compress, and Security
            expand_pages = tool_id in ("pdf_to_images", "split_pdf", "organize_pdf") or (
                tool_id == "merge_pdf" and self.merge_view_mode == "page"
            )

            if expand_pages and not is_enc:
                result: List[WorkspaceItem] = []
                for p_idx in range(page_count):
                    result.append(
                        WorkspaceItem(
                            item_id=uuid.uuid4().hex,
                            kind="pdf_page",
                            file_path=path,
                            page_index=p_idx,
                            total_pages=page_count,
                            password=password,
                            file_size_bytes=fsize,
                            is_encrypted=is_enc,
                        )
                    )
                return result
            else:
                return [
                    WorkspaceItem(
                        item_id=uuid.uuid4().hex,
                        kind="pdf_doc",
                        file_path=path,
                        page_index=0,
                        total_pages=page_count,
                        password=password,
                        file_size_bytes=fsize,
                        is_encrypted=is_enc,
                    )
                ]
        finally:
            doc.close()

    def _toggle_merge_view_mode(self) -> None:
        """Toggles Merge PDF between whole-document cards and individual page cards."""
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
                            )
                        )
                else:
                    expanded.append(it)
            self.items = expanded
            self._enqueue_thumbnails(self.items)
        else:
            self.merge_view_mode = "doc"
            self.merge_view_btn.setText("Switch to Page View")
            # Collapse contiguous pages from same file back into doc cards
            collapsed: List[WorkspaceItem] = []
            for it in self.items:
                if collapsed and collapsed[-1].file_path == it.file_path:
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
                    )
                )
            self.items = collapsed
            self._enqueue_thumbnails(self.items)

        self._refresh_workspace_state()

    # ------------------------------------------------------------------------
    # Thumbnail Worker Dispatch & Main-Thread Slot
    # ------------------------------------------------------------------------
    def _enqueue_thumbnails(self, items: List[WorkspaceItem]) -> None:
        for item in items:
            worker = ThumbnailWorker(item)
            worker.signals.ready.connect(self._on_thumbnail_ready)
            self.thread_pool.start(worker)

    def _on_thumbnail_ready(self, item_id: str, qimg: QImage, dims_text: str) -> None:
        pm = QPixmap.fromImage(qimg)
        for it in self.items:
            if it.item_id == item_id:
                it.thumbnail = pm
                if dims_text:
                    it.dimensions_text = dims_text
                break
        self._rebuild_preview_grid()

    # ------------------------------------------------------------------------
    # Visual Grid Management & Card Interactions
    # ------------------------------------------------------------------------
    def _refresh_workspace_state(self) -> None:
        count = len(self.items)
        unit = "image" if (self.active_tool and self.active_tool.accepts == "images") else "item"
        if self.items and self.items[0].kind == "pdf_page":
            unit = "page"
        self.ws_count_pill.setText(f"{count} {unit}" if count == 1 else f"{count} {unit}s")

        has_items = count > 0
        self.convert_btn.setEnabled(has_items)
        self.clear_btn.setEnabled(has_items)
        self.left_stack.setCurrentIndex(1 if has_items else 0)

        if self.active_tool and self.active_tool.tool_id == "organize_pdf":
            rotated = sum(1 for it in self.items if it.rotation % 360 != 0)
            deleted = max(0, self.original_page_count - count)
            self.organize_stats_lbl.setText(
                f"Remaining Pages: {count}  •  Deleted: {deleted}  •  Rotated: {rotated}"
            )

        if self.active_tool and self.active_tool.tool_id == "split_pdf" and has_items:
            # Update default range intelligently if user hasn't edited it
            if self.split_range_edit.text().strip() == "1" and count > 1:
                self.split_range_edit.setText(f"1-{min(count, 2)}")
            self._on_split_settings_changed()
            return

        self._rebuild_preview_grid()

    def _rebuild_preview_grid(self) -> None:
        # Clear existing grid widgets safely
        while self.cards_grid.count():
            child = self.cards_grid.takeAt(0)
            if child.widget():
                child.widget().deleteLater()

        if not self.items:
            return

        # Calculate responsive column count based on available left-pane width
        avail_w = max(440, self.preview_scroll.viewport().width() - 40)
        cols = max(2, avail_w // 212)

        total = len(self.items)
        for idx, item in enumerate(self.items):
            card = PreviewGridCard(idx, total, item)
            card.move_requested.connect(self._move_item)
            card.rotate_requested.connect(self._rotate_item)
            card.delete_requested.connect(self._delete_item)
            card.reorder_dropped.connect(self._reorder_item)
            self.cards_grid.addWidget(card, idx // cols, idx % cols)

        add_card = AddMoreCard()
        add_card.clicked.connect(self._prompt_add_files)
        self.cards_grid.addWidget(add_card, total // cols, total % cols)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        if self.stack.currentWidget() == self.workspace_page and self.items:
            self._rebuild_preview_grid()

    def _move_item(self, index: int, delta: int) -> None:
        new_idx = index + delta
        if 0 <= index < len(self.items) and 0 <= new_idx < len(self.items):
            self.items[index], self.items[new_idx] = self.items[new_idx], self.items[index]
            self._refresh_workspace_state()

    def _reorder_item(self, src_idx: int, dst_idx: int) -> None:
        if 0 <= src_idx < len(self.items) and 0 <= dst_idx < len(self.items):
            moved = self.items.pop(src_idx)
            self.items.insert(dst_idx, moved)
            self._refresh_workspace_state()

    def _rotate_item(self, index: int) -> None:
        if 0 <= index < len(self.items):
            self.items[index].rotation = (self.items[index].rotation + 90) % 360
            self._refresh_workspace_state()

    def _rotate_all_items(self, delta_deg: int) -> None:
        for it in self.items:
            it.rotation = (it.rotation + delta_deg) % 360
        self._refresh_workspace_state()

    def _reset_all_rotations(self) -> None:
        for it in self.items:
            it.rotation = 0
        self._refresh_workspace_state()

    def _delete_item(self, index: int) -> None:
        if 0 <= index < len(self.items):
            self.items.pop(index)
            self._refresh_workspace_state()

    def _clear_workspace_items(self) -> None:
        self.items.clear()
        self.original_page_count = 0
        self.status_banner.hide()
        self._refresh_workspace_state()

    # ------------------------------------------------------------------------
    # Convert / Save Action & Background Execution
    # ------------------------------------------------------------------------
    def _collect_tool_options(self) -> dict:
        assert self.active_tool is not None
        tid = self.active_tool.tool_id

        if tid == "images_to_pdf":
            return {
                "orientation": self.img2pdf_orientation.current_key(),
                "page_size": self.img2pdf_pagesize.current_key(),
                "margin": self.img2pdf_margin.current_key(),
                "merge_all": self.img2pdf_merge_chk.isChecked(),
            }
        if tid == "pdf_to_images":
            return {
                "format": self.pdf2img_format.current_key(),
                "dpi": int(self.pdf2img_dpi.current_key()),
                "color_mode": self.pdf2img_color.current_key(),
                "jpg_quality": self.pdf2img_q_slider.value(),
            }
        if tid == "merge_pdf":
            return {
                "merge_mode": self.merge_mode_toggle.current_key(),
                "keep_bookmarks": self.merge_bookmarks_chk.isChecked(),
                "pad_even": self.merge_pad_even_chk.isChecked(),
            }
        if tid == "split_pdf":
            val = self.split_interval_edit.text().strip()
            return {
                "split_mode": self.split_mode_toggle.current_key(),
                "range_text": self.split_range_edit.text(),
                "interval": int(val) if val.isdigit() else 2,
                "merge_ranges": self.split_merge_ranges_chk.isChecked(),
            }
        if tid == "organize_pdf":
            return {}
        if tid == "compress_pdf":
            return {
                "preset": self.compress_preset.current_key(),
                "quality": self.compress_q_slider.value(),
                "optimize_images": self.compress_images_chk.isChecked(),
                "clean_streams": self.compress_streams_chk.isChecked(),
                "grayscale": self.compress_gray_chk.isChecked(),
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
        return False

    def _on_convert_clicked(self) -> None:
        if not self.active_tool or not self.items:
            return

        options = self._collect_tool_options()

        # Pre-validate Split PDF ranges before opening Save dialog
        if self.active_tool.tool_id == "split_pdf" and options.get("split_mode") == "ranges":
            try:
                parse_page_ranges(options.get("range_text", ""), len(self.items))
            except ValueError as err:
                self._show_banner(str(err), is_error=True)
                return

        if self.active_tool.tool_id == "security_pdf" and options.get("security_mode") == "protect":
            if not options.get("password"):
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
            }
            default_name = os.path.join(default_dir, suffix_map.get(self.active_tool.tool_id, "output.pdf"))
            out_target, _ = QFileDialog.getSaveFileName(
                self, "Save Output PDF", default_name, "PDF Document (*.pdf)"
            )
            if not out_target:
                return
            if not out_target.lower().endswith(".pdf"):
                out_target += ".pdf"

        self.convert_btn.setEnabled(False)
        self.open_output_btn.hide()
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
        self.last_output_target = target_path
        self._show_banner(summary, is_error=False, is_success=True)
        self.open_output_btn.show()

    def _on_worker_failed(self, error_msg: str) -> None:
        self.convert_btn.setEnabled(bool(self.items))
        self.open_output_btn.hide()
        self._show_banner(f"Error: {error_msg}", is_error=True)

    def _show_banner(self, text: str, is_error: bool = False, is_success: bool = False) -> None:
        if is_error:
            self.status_banner.setStyleSheet(
                "background-color: #FEF2F2; border: 1px solid #FECACA; border-radius: 10px;"
            )
            self.status_lbl.setStyleSheet("font-size: 12px; font-weight: 700; color: #DC2626; border: none;")
        elif is_success:
            self.status_banner.setStyleSheet(
                "background-color: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 10px;"
            )
            self.status_lbl.setStyleSheet("font-size: 12px; font-weight: 700; color: #15803D; border: none;")
        else:
            self.status_banner.setStyleSheet(
                "background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 10px;"
            )
            self.status_lbl.setStyleSheet("font-size: 12px; font-weight: 600; color: #334155; border: none;")

        self.status_lbl.setText(text)
        self.status_banner.show()

    def _open_last_output(self) -> None:
        if not self.last_output_target or not os.path.exists(self.last_output_target):
            return
        try:
            if sys.platform == "win32":
                os.startfile(self.last_output_target)
            elif sys.platform == "darwin":
                import subprocess

                subprocess.Popen(["open", self.last_output_target])
            else:
                import subprocess

                subprocess.Popen(["xdg-open", self.last_output_target])
        except Exception:
            pass


# ============================================================================
# 8. APPLICATION ENTRY POINT
# ============================================================================


def main() -> None:
    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setStyle("Fusion")

    window = OfflinePDFMainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()