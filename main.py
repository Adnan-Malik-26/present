#!/usr/bin/env python3
"""
PresViewer — Fullscreen PDF & PPTX Presentation Viewer
A minimal, distraction-free presentation tool for Linux (+ macOS/Windows).
"""

import sys
import os
import json
import time
import threading
from pathlib import Path
from typing import Optional

# ── GUI ────────────────────────────────────────────────────────────────────────
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QLabel,
    QVBoxLayout, QHBoxLayout, QFileDialog, QMessageBox
)
from PyQt6.QtGui import (
    QPixmap, QImage, QKeyEvent, QPainter, QColor,
    QFont, QPen, QBrush, QFontDatabase
)
from PyQt6.QtCore import (
    Qt, QTimer, QThread, pyqtSignal, QSize, QRect, QPoint
)

# ── Renderers ──────────────────────────────────────────────────────────────────
try:
    import fitz  # PyMuPDF
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False

try:
    from pptx import Presentation
    from pptx.util import Inches
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

# ── Constants ──────────────────────────────────────────────────────────────────
APP_NAME    = "PresViewer"
STATE_FILE  = Path.home() / ".presviewer_state.json"
CACHE_SIZE  = 5          # slides kept in memory on each side of current
ZOOM_STEP   = 0.15
ZOOM_MIN    = 0.3
ZOOM_MAX    = 4.0
ANIM_MS     = 120        # slide-transition fade duration (ms)
INDICATOR_TIMEOUT = 2500 # ms before indicator fades out


# ══════════════════════════════════════════════════════════════════════════════
# Slide Cache — LRU-style ring buffer
# ══════════════════════════════════════════════════════════════════════════════
class SlideCache:
    """Bounded LRU cache: slide_index → QPixmap at base resolution."""

    def __init__(self, capacity: int = CACHE_SIZE * 2 + 1):
        self._cap   = capacity
        self._store: dict[int, QPixmap] = {}
        self._order: list[int] = []

    def get(self, idx: int) -> Optional[QPixmap]:
        return self._store.get(idx)

    def put(self, idx: int, px: QPixmap):
        if idx in self._store:
            self._order.remove(idx)
        elif len(self._order) >= self._cap:
            evict = self._order.pop(0)
            del self._store[evict]
        self._store[idx] = px
        self._order.append(idx)

    def invalidate(self):
        self._store.clear()
        self._order.clear()


# ══════════════════════════════════════════════════════════════════════════════
# Background prefetch worker
# ══════════════════════════════════════════════════════════════════════════════
class PrefetchWorker(QThread):
    slide_ready = pyqtSignal(int, QPixmap)

    def __init__(self, renderer, indices: list[int]):
        super().__init__()
        self._renderer = renderer
        self._indices  = indices

    def run(self):
        for i in self._indices:
            px = self._renderer.render_slide(i)
            if px:
                self.slide_ready.emit(i, px)


# ══════════════════════════════════════════════════════════════════════════════
# PDF Renderer (PyMuPDF)
# ══════════════════════════════════════════════════════════════════════════════
class PDFRenderer:
    DPI = 144  # base render resolution

    def __init__(self, path: str):
        if not HAS_PYMUPDF:
            raise RuntimeError("PyMuPDF (fitz) is not installed.")
        self._doc   = fitz.open(path)
        self.count  = len(self._doc)
        self._lock  = threading.Lock()

    def render_slide(self, idx: int) -> Optional[QPixmap]:
        if idx < 0 or idx >= self.count:
            return None
        mat = fitz.Matrix(self.DPI / 72, self.DPI / 72)
        with self._lock:
            page = self._doc[idx]
            pix  = page.get_pixmap(matrix=mat, alpha=False)
        img = QImage(pix.samples, pix.width, pix.height,
                     pix.stride, QImage.Format.Format_RGB888)
        return QPixmap.fromImage(img)

    def close(self):
        self._doc.close()


# ══════════════════════════════════════════════════════════════════════════════
# PPTX Renderer (python-pptx → LibreOffice → PDF → fitz, or direct image export)
# ══════════════════════════════════════════════════════════════════════════════
class PPTXRenderer:
    """
    Strategy:
      1. Try LibreOffice headless to convert PPTX → PDF, then use PDFRenderer.
      2. Fall back to a slide-by-slide PIL/Pillow rasterisation via python-pptx
         shapes (limited fidelity, but zero extra deps beyond Pillow).
    """

    def __init__(self, path: str):
        if not HAS_PPTX:
            raise RuntimeError("python-pptx is not installed.")
        self._path = path
        self._pdf_renderer: Optional[PDFRenderer] = None
        self._prs: Optional[Presentation] = None
        self._tmp_pdf: Optional[Path] = None

        # ── Try LibreOffice conversion ─────────────────────────────────────
        converted = self._try_libreoffice(path)
        if converted:
            self._pdf_renderer = PDFRenderer(str(converted))
            self._tmp_pdf = converted
            self.count = self._pdf_renderer.count
        else:
            # Fall back: load pptx and render via Pillow
            self._prs = Presentation(path)
            self.count = len(self._prs.slides)
            self._slide_images: dict[int, QPixmap] = {}

    def _try_libreoffice(self, path: str) -> Optional[Path]:
        import subprocess, tempfile
        tmp_dir = Path(tempfile.mkdtemp(prefix="presviewer_"))
        try:
            result = subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "pdf",
                 "--outdir", str(tmp_dir), path],
                capture_output=True, timeout=60
            )
            pdf_files = list(tmp_dir.glob("*.pdf"))
            if result.returncode == 0 and pdf_files:
                return pdf_files[0]
        except (FileNotFoundError, subprocess.TimeoutExpired):
            pass
        return None

    def render_slide(self, idx: int) -> Optional[QPixmap]:
        if self._pdf_renderer:
            return self._pdf_renderer.render_slide(idx)
        # Fallback: Pillow-based rendering
        return self._render_pillow(idx)

    def _render_pillow(self, idx: int) -> Optional[QPixmap]:
        """Very basic fallback — renders slide background + text shapes."""
        try:
            from PIL import Image, ImageDraw, ImageFont
        except ImportError:
            return self._placeholder(idx)

        if idx in self._slide_images:
            return self._slide_images[idx]

        slide = self._prs.slides[idx]
        sw    = int(self._prs.slide_width  / 9144)  # EMU → px at 96dpi
        sh    = int(self._prs.slide_height / 9144)
        sw, sh = max(sw, 960), max(sh, 540)

        img  = Image.new("RGB", (sw, sh), (255, 255, 255))
        draw = ImageDraw.Draw(img)

        for shape in slide.shapes:
            if shape.has_text_frame:
                try:
                    x = int(shape.left   / 9144)
                    y = int(shape.top    / 9144)
                    for para in shape.text_frame.paragraphs:
                        text = para.text
                        if text.strip():
                            draw.text((x, y), text, fill=(30, 30, 30))
                            y += 24
                except Exception:
                    pass

        data   = img.tobytes("raw", "RGB")
        qimg   = QImage(data, img.width, img.height, QImage.Format.Format_RGB888)
        px     = QPixmap.fromImage(qimg)
        self._slide_images[idx] = px
        return px

    def _placeholder(self, idx: int) -> QPixmap:
        px = QPixmap(960, 540)
        px.fill(QColor(30, 30, 30))
        painter = QPainter(px)
        painter.setPen(QColor(200, 200, 200))
        painter.setFont(QFont("monospace", 18))
        painter.drawText(px.rect(), Qt.AlignmentFlag.AlignCenter,
                         f"Slide {idx + 1}\n(Install Pillow or LibreOffice\nfor full rendering)")
        painter.end()
        return px

    def close(self):
        if self._pdf_renderer:
            self._pdf_renderer.close()
        if self._tmp_pdf and self._tmp_pdf.exists():
            import shutil
            shutil.rmtree(self._tmp_pdf.parent, ignore_errors=True)


# ══════════════════════════════════════════════════════════════════════════════
# Slide Display Widget
# ══════════════════════════════════════════════════════════════════════════════
class SlideWidget(QWidget):
    """Renders a single slide pixmap, centred and scaled, with optional zoom."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pixmap:   Optional[QPixmap] = None
        self._zoom:     float = 1.0
        self._offset:   QPoint = QPoint(0, 0)
        self._drag_start: Optional[QPoint] = None
        self._alpha:    float = 1.0   # for fade animation

        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_OpaquePaintEvent)

    # ── public API ─────────────────────────────────────────────────────────
    def set_pixmap(self, px: Optional[QPixmap], reset_zoom: bool = False):
        self._pixmap = px
        if reset_zoom:
            self._zoom   = 1.0
            self._offset = QPoint(0, 0)
        self.update()

    @property
    def zoom(self) -> float:
        return self._zoom

    def set_zoom(self, z: float):
        self._zoom = max(ZOOM_MIN, min(ZOOM_MAX, z))
        self._clamp_offset()
        self.update()

    def set_alpha(self, a: float):
        self._alpha = a
        self.update()

    # ── painting ───────────────────────────────────────────────────────────
    def paintEvent(self, _):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)

        # Background
        painter.fillRect(self.rect(), QColor(10, 10, 10))

        if not self._pixmap:
            return

        # Scale pixmap to fit widget, apply zoom
        w, h = self.width(), self.height()
        px_w, px_h = self._pixmap.width(), self._pixmap.height()
        fit_scale = min(w / px_w, h / px_h)
        final_scale = fit_scale * self._zoom

        disp_w = int(px_w * final_scale)
        disp_h = int(px_h * final_scale)

        # Centre + apply pan offset
        base_x = (w - disp_w) // 2
        base_y = (h - disp_h) // 2
        x = base_x + self._offset.x()
        y = base_y + self._offset.y()

        # Opacity for fade transition
        painter.setOpacity(self._alpha)
        painter.drawPixmap(QRect(x, y, disp_w, disp_h), self._pixmap)

    # ── drag-to-pan (when zoomed) ──────────────────────────────────────────
    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self._drag_start = e.position().toPoint()

    def mouseMoveEvent(self, e):
        if self._drag_start and self._zoom > 1.01:
            delta = e.position().toPoint() - self._drag_start
            self._drag_start = e.position().toPoint()
            self._offset += delta
            self._clamp_offset()
            self.update()

    def mouseReleaseEvent(self, _):
        self._drag_start = None

    def wheelEvent(self, e):
        delta = e.angleDelta().y()
        if delta > 0:
            self.set_zoom(self._zoom + ZOOM_STEP)
        else:
            self.set_zoom(self._zoom - ZOOM_STEP)

    def _clamp_offset(self):
        if not self._pixmap:
            return
        w, h   = self.width(), self.height()
        px_w   = self._pixmap.width()
        px_h   = self._pixmap.height()
        fit    = min(w / px_w, h / px_h)
        dw     = int(px_w * fit * self._zoom)
        dh     = int(px_h * fit * self._zoom)
        max_ox = max(0, (dw - w) // 2)
        max_oy = max(0, (dh - h) // 2)
        ox = max(-max_ox, min(max_ox, self._offset.x()))
        oy = max(-max_oy, min(max_oy, self._offset.y()))
        self._offset = QPoint(ox, oy)


# ══════════════════════════════════════════════════════════════════════════════
# HUD Overlay — slide indicator + zoom badge
# ══════════════════════════════════════════════════════════════════════════════
class HUDWidget(QWidget):
    """Transparent overlay drawn on top of the slide widget."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)

        self._current   = 1
        self._total     = 1
        self._zoom      = 1.0
        self._show_zoom = False
        self._alpha     = 1.0

        self._hide_timer = QTimer(self)
        self._hide_timer.setSingleShot(True)
        self._hide_timer.timeout.connect(self._fade_out)

        self._fade_timer = QTimer(self)
        self._fade_timer.setInterval(16)
        self._fade_timer.timeout.connect(self._tick_fade)

    def update_slide(self, current: int, total: int):
        self._current = current
        self._total   = total
        self._alpha   = 1.0
        self._fade_timer.stop()
        self.update()
        self._hide_timer.start(INDICATOR_TIMEOUT)

    def update_zoom(self, zoom: float):
        self._zoom      = zoom
        self._show_zoom = True
        self._alpha     = 1.0
        self._fade_timer.stop()
        self.update()
        self._hide_timer.start(INDICATOR_TIMEOUT)

    def _fade_out(self):
        self._fade_timer.start()

    def _tick_fade(self):
        self._alpha = max(0.0, self._alpha - 0.05)
        self.update()
        if self._alpha <= 0:
            self._fade_timer.stop()
            self._show_zoom = False

    def paintEvent(self, _):
        if self._alpha <= 0:
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)

        # ── Slide indicator (bottom-right) ────────────────────────────────
        text = f"{self._current} / {self._total}"
        font = QFont("monospace", 14, QFont.Weight.Bold)
        p.setFont(font)
        fm   = p.fontMetrics()
        tw   = fm.horizontalAdvance(text)
        th   = fm.height()
        pad  = 10
        rx   = self.width()  - tw - pad * 3 - 2
        ry   = self.height() - th - pad * 2 - 2

        p.setOpacity(self._alpha * 0.75)
        p.setBrush(QColor(0, 0, 0, 160))
        p.setPen(Qt.PenStyle.NoPen)
        p.drawRoundedRect(rx - pad, ry - pad // 2, tw + pad * 2, th + pad, 6, 6)

        p.setOpacity(self._alpha)
        p.setPen(QColor(240, 240, 240))
        p.drawText(rx, ry + fm.ascent(), text)

        # ── Zoom badge (bottom-left) ──────────────────────────────────────
        if self._show_zoom and abs(self._zoom - 1.0) > 0.01:
            zt   = f"zoom  {self._zoom:.1f}×"
            ztw  = fm.horizontalAdvance(zt)
            zx   = pad
            zy   = self.height() - th - pad * 2 - 2

            p.setOpacity(self._alpha * 0.75)
            p.setBrush(QColor(0, 0, 0, 160))
            p.setPen(Qt.PenStyle.NoPen)
            p.drawRoundedRect(zx, zy - pad // 2, ztw + pad * 2, th + pad, 6, 6)

            p.setOpacity(self._alpha)
            p.setPen(QColor(180, 230, 180))
            p.drawText(zx + pad, zy + fm.ascent(), zt)

        p.end()


# ══════════════════════════════════════════════════════════════════════════════
# Help Overlay
# ══════════════════════════════════════════════════════════════════════════════
class HelpOverlay(QWidget):
    SHORTCUTS = [
        ("→  /  Space",  "Next slide"),
        ("←",            "Previous slide"),
        ("g g",          "First slide"),
        ("G",            "Last slide"),
        ("+  /  =",      "Zoom in"),
        ("-",            "Zoom out"),
        ("0",            "Reset zoom"),
        ("F",            "Toggle fullscreen"),
        ("?",            "Toggle this help"),
        ("O",            "Open file"),
        ("Q  /  Esc",    "Quit"),
    ]

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.hide()

    def toggle(self):
        self.setVisible(not self.isVisible())
        self.raise_()

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)

        # Dim background
        p.fillRect(self.rect(), QColor(0, 0, 0, 200))

        font_title = QFont("monospace", 20, QFont.Weight.Bold)
        font_body  = QFont("monospace", 14)

        # Card
        card_w, card_h = 460, 420
        cx = (self.width()  - card_w) // 2
        cy = (self.height() - card_h) // 2
        p.setBrush(QColor(18, 18, 22))
        p.setPen(QColor(60, 60, 80))
        p.drawRoundedRect(cx, cy, card_w, card_h, 14, 14)

        # Title
        p.setFont(font_title)
        p.setPen(QColor(200, 200, 255))
        p.drawText(QRect(cx, cy + 20, card_w, 40),
                   Qt.AlignmentFlag.AlignHCenter, "Keyboard Shortcuts")

        # Separator
        p.setPen(QColor(50, 50, 70))
        p.drawLine(cx + 30, cy + 68, cx + card_w - 30, cy + 68)

        # Rows
        p.setFont(font_body)
        row_h  = 28
        y_off  = cy + 82
        for key, desc in self.SHORTCUTS:
            p.setPen(QColor(130, 200, 255))
            p.drawText(QRect(cx + 30, y_off, 160, row_h),
                       Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, key)
            p.setPen(QColor(190, 190, 190))
            p.drawText(QRect(cx + 200, y_off, 240, row_h),
                       Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, desc)
            y_off += row_h

        # Footer
        p.setPen(QColor(90, 90, 110))
        p.drawText(QRect(cx, cy + card_h - 30, card_w, 24),
                   Qt.AlignmentFlag.AlignHCenter, "press  ?  to close")
        p.end()


# ══════════════════════════════════════════════════════════════════════════════
# Main Window
# ══════════════════════════════════════════════════════════════════════════════
class MainWindow(QMainWindow):

    def __init__(self, filepath: Optional[str] = None):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.setStyleSheet("background: #0a0a0a;")

        # State
        self._renderer:  Optional[PDFRenderer | PPTXRenderer] = None
        self._cache      = SlideCache()
        self._current    = 0
        self._total      = 0
        self._zoom       = 1.0
        self._g_pressed  = False      # for 'gg' sequence
        self._g_timer    = QTimer()
        self._g_timer.setSingleShot(True)
        self._g_timer.setInterval(500)
        self._g_timer.timeout.connect(lambda: setattr(self, '_g_pressed', False))
        self._filepath: Optional[str] = None

        # Fade animation
        self._fade_alpha  = 1.0
        self._fade_dir    = 1          # 1 = fade in, -1 = fade out
        self._next_idx    = 0
        self._fade_timer  = QTimer()
        self._fade_timer.setInterval(16)
        self._fade_timer.timeout.connect(self._tick_fade)

        # ── Widgets ────────────────────────────────────────────────────────
        self._slide_w  = SlideWidget(self)
        self._hud      = HUDWidget(self)
        self._help     = HelpOverlay(self)

        self.setCentralWidget(self._slide_w)

        # ── Fullscreen ─────────────────────────────────────────────────────
        self.showFullScreen()

        # ── Open file ─────────────────────────────────────────────────────
        if filepath:
            self._open_file(filepath)
        else:
            self._prompt_open()

    # ── resize — keep overlay widgets in sync ─────────────────────────────
    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._hud.setGeometry(self.centralWidget().geometry())
        self._help.setGeometry(self.centralWidget().geometry())

    # ── File handling ──────────────────────────────────────────────────────
    def _prompt_open(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Open Presentation", str(Path.home()),
            "Presentations (*.pdf *.pptx *.ppt);;All Files (*)"
        )
        if path:
            self._open_file(path)
        else:
            # Show empty state
            self._slide_w.set_pixmap(self._make_splash())

    def _open_file(self, path: str):
        ext = Path(path).suffix.lower()
        try:
            if ext == ".pdf":
                renderer = PDFRenderer(path)
            elif ext in (".pptx", ".ppt"):
                renderer = PPTXRenderer(path)
            else:
                QMessageBox.critical(self, "Unsupported format",
                                     f"Cannot open '{ext}' files.")
                return

            # Close previous
            if self._renderer:
                self._renderer.close()
            self._cache.invalidate()

            self._renderer = renderer
            self._total    = renderer.count
            self._filepath = path

            # Restore last slide
            start = self._load_state(path)
            self._goto(start, animate=False)
            self.setWindowTitle(f"{Path(path).name}  —  {APP_NAME}")

        except Exception as exc:
            QMessageBox.critical(self, "Error opening file", str(exc))

    # ── Navigation ─────────────────────────────────────────────────────────
    def _goto(self, idx: int, animate: bool = True):
        if not self._renderer:
            return
        idx = max(0, min(self._total - 1, idx))
        if idx == self._current and self._slide_w._pixmap is not None:
            return

        px = self._get_slide(idx)
        if animate:
            self._animate_to(idx, px)
        else:
            self._current = idx
            self._slide_w.set_pixmap(px, reset_zoom=True)
            self._hud.update_slide(idx + 1, self._total)
            self._save_state()

        # Prefetch neighbours
        self._prefetch(idx)

    def _animate_to(self, idx: int, px: Optional[QPixmap]):
        """Quick fade-out → swap → fade-in."""
        self._next_idx   = idx
        self._next_px    = px
        self._fade_dir   = -1
        self._fade_alpha = 1.0
        self._fade_timer.start()

    def _tick_fade(self):
        step = 1.0 / (ANIM_MS / 16)
        self._fade_alpha += self._fade_dir * step

        if self._fade_dir == -1 and self._fade_alpha <= 0:
            # Mid-transition: swap slide
            self._fade_alpha = 0.0
            self._current    = self._next_idx
            self._slide_w.set_pixmap(self._next_px, reset_zoom=True)
            self._hud.update_slide(self._current + 1, self._total)
            self._save_state()
            self._fade_dir = 1

        elif self._fade_dir == 1 and self._fade_alpha >= 1.0:
            self._fade_alpha = 1.0
            self._fade_timer.stop()

        self._slide_w.set_alpha(self._fade_alpha)

    def _get_slide(self, idx: int) -> Optional[QPixmap]:
        """Return from cache or render synchronously."""
        px = self._cache.get(idx)
        if px is None and self._renderer:
            px = self._renderer.render_slide(idx)
            if px:
                self._cache.put(idx, px)
        return px

    def _prefetch(self, idx: int):
        neighbours = []
        for d in range(1, CACHE_SIZE + 1):
            for candidate in (idx + d, idx - d):
                if 0 <= candidate < self._total and self._cache.get(candidate) is None:
                    neighbours.append(candidate)
        if neighbours and self._renderer:
            worker = PrefetchWorker(self._renderer, neighbours)
            worker.slide_ready.connect(lambda i, p: self._cache.put(i, p))
            worker.start()

    # ── Zoom ───────────────────────────────────────────────────────────────
    def _set_zoom(self, z: float):
        self._zoom = max(ZOOM_MIN, min(ZOOM_MAX, z))
        self._slide_w.set_zoom(self._zoom)
        self._hud.update_zoom(self._zoom)

    # ── Keyboard ───────────────────────────────────────────────────────────
    def keyPressEvent(self, event: QKeyEvent):
        key  = event.key()
        mods = event.modifiers()

        # ── Navigation ─────────────────────────────────────────────────────
        if key in (Qt.Key.Key_Right, Qt.Key.Key_Space):
            self._goto(self._current + 1)

        elif key == Qt.Key.Key_Left:
            self._goto(self._current - 1)

        elif key == Qt.Key.Key_G and mods & Qt.KeyboardModifier.ShiftModifier:
            self._goto(self._total - 1)   # G → last

        elif key == Qt.Key.Key_G:
            if self._g_pressed:           # gg → first
                self._goto(0)
                self._g_pressed = False
                self._g_timer.stop()
            else:
                self._g_pressed = True
                self._g_timer.start()
            return  # don't fall through

        # ── Zoom ────────────────────────────────────────────────────────────
        elif key in (Qt.Key.Key_Plus, Qt.Key.Key_Equal):
            self._set_zoom(self._zoom + ZOOM_STEP)

        elif key == Qt.Key.Key_Minus:
            self._set_zoom(self._zoom - ZOOM_STEP)

        elif key == Qt.Key.Key_0:
            self._set_zoom(1.0)
            self._slide_w._offset = QPoint(0, 0)
            self._slide_w.update()

        # ── UI ──────────────────────────────────────────────────────────────
        elif key == Qt.Key.Key_F:
            if self.isFullScreen():
                self.showNormal()
            else:
                self.showFullScreen()

        elif key == Qt.Key.Key_Question:
            self._help.toggle()
            self._help.setGeometry(self.centralWidget().geometry())

        elif key == Qt.Key.Key_O:
            self._prompt_open()

        elif key in (Qt.Key.Key_Q, Qt.Key.Key_Escape):
            if self._help.isVisible():
                self._help.hide()
            elif self.isFullScreen():
                self.showNormal()
            else:
                self.close()

        # Reset 'g' state on any other key
        self._g_pressed = False
        self._g_timer.stop()

    # ── State persistence ──────────────────────────────────────────────────
    def _save_state(self):
        if not self._filepath:
            return
        try:
            data = self._load_all_states()
            data[self._filepath] = self._current
            STATE_FILE.write_text(json.dumps(data))
        except Exception:
            pass

    def _load_state(self, path: str) -> int:
        data = self._load_all_states()
        return data.get(path, 0)

    def _load_all_states(self) -> dict:
        try:
            if STATE_FILE.exists():
                return json.loads(STATE_FILE.read_text())
        except Exception:
            pass
        return {}

    # ── Splash screen ──────────────────────────────────────────────────────
    def _make_splash(self) -> QPixmap:
        w, h = 1280, 720
        px = QPixmap(w, h)
        px.fill(QColor(10, 10, 10))
        p = QPainter(px)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)

        p.setFont(QFont("monospace", 36, QFont.Weight.Bold))
        p.setPen(QColor(80, 100, 200))
        p.drawText(QRect(0, h // 2 - 60, w, 60),
                   Qt.AlignmentFlag.AlignHCenter, APP_NAME)

        p.setFont(QFont("monospace", 16))
        p.setPen(QColor(120, 120, 140))
        p.drawText(QRect(0, h // 2 + 10, w, 40),
                   Qt.AlignmentFlag.AlignHCenter,
                   "Press  O  to open a file   ·   ?  for help")
        p.end()
        return px

    def closeEvent(self, _):
        if self._renderer:
            self._renderer.close()


# ══════════════════════════════════════════════════════════════════════════════
# Entry point
# ══════════════════════════════════════════════════════════════════════════════
def main():
    # Wayland hint — prefer native window controls
    if "WAYLAND_DISPLAY" in os.environ:
        os.environ.setdefault("QT_QPA_PLATFORM", "wayland")

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)

    filepath = sys.argv[1] if len(sys.argv) > 1 else None
    win = MainWindow(filepath)
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
