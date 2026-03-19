#!/usr/bin/env python3
"""
PresViewer — Fullscreen PDF & PPTX Presentation Viewer
A minimal, distraction-free presentation tool for Linux (+ macOS/Windows).
"""

import sys
import os
import json
import threading
from pathlib import Path
from typing import Optional

# ── GUI ────────────────────────────────────────────────────────────────────────
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget,
    QFileDialog, QMessageBox
)
from PyQt6.QtGui import (
    QPixmap, QImage, QKeyEvent, QPainter, QColor, QFont
)
from PyQt6.QtCore import (
    Qt, QTimer, QThread, pyqtSignal, QRect, QPoint
)

# ── Optional renderers ─────────────────────────────────────────────────────────
try:
    import fitz          # PyMuPDF
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False

try:
    from pptx import Presentation
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

# ── Constants ──────────────────────────────────────────────────────────────────
APP_NAME          = "PresViewer"
STATE_FILE        = Path.home() / ".presviewer_state.json"
CACHE_SIZE        = 5      # slides kept in memory on each side of current
ZOOM_STEP         = 0.15
ZOOM_MIN          = 0.3
ZOOM_MAX          = 4.0
ANIM_MS           = 120    # slide-transition fade duration (ms)
INDICATOR_TIMEOUT = 2500   # ms before HUD indicator fades out


# ══════════════════════════════════════════════════════════════════════════════
# Slide Cache — LRU ring buffer
# ══════════════════════════════════════════════════════════════════════════════
class SlideCache:
    """Bounded LRU cache: slide_index → QImage (safe to share across threads)."""

    def __init__(self, capacity: int = CACHE_SIZE * 2 + 1):
        self._cap   = capacity
        self._store: dict[int, QImage] = {}
        self._order: list[int] = []
        self._lock  = threading.Lock()

    def get(self, idx: int) -> Optional[QImage]:
        with self._lock:
            return self._store.get(idx)

    def put(self, idx: int, img: QImage):
        with self._lock:
            if idx in self._store:
                self._order.remove(idx)
            elif len(self._order) >= self._cap:
                evict = self._order.pop(0)
                del self._store[evict]
            self._store[idx] = img
            self._order.append(idx)

    def invalidate(self):
        with self._lock:
            self._store.clear()
            self._order.clear()


# ══════════════════════════════════════════════════════════════════════════════
# Background prefetch worker
# ══════════════════════════════════════════════════════════════════════════════
class PrefetchWorker(QThread):
    """
    Renders slides in a background thread and emits QImage (NOT QPixmap).

    Three rules obeyed to prevent crashes:
      1. QPixmap must only be created in the GUI thread — we emit QImage instead.
      2. Raw pixel bytes are copied into a Python `bytes` object so the QImage
         buffer stays alive independently of the fitz Pixmap.
      3. The owner (MainWindow) keeps a reference in self._workers so Python's
         GC cannot destroy this object while the OS thread is still running.
    """
    slide_ready = pyqtSignal(int, QImage)

    def __init__(self, renderer, indices: list[int], cache: SlideCache):
        super().__init__()
        self._renderer = renderer
        self._indices  = indices
        self._cache    = cache

    def run(self):
        for idx in self._indices:
            if self.isInterruptionRequested():
                break
            if self._cache.get(idx) is not None:
                continue
            img = self._renderer.render_qimage(idx)
            if img is not None and not img.isNull():
                self._cache.put(idx, img)
                self.slide_ready.emit(idx, img)


# ══════════════════════════════════════════════════════════════════════════════
# PDF Renderer  (PyMuPDF)
# ══════════════════════════════════════════════════════════════════════════════
class PDFRenderer:
    DPI = 144  # base render resolution

    def __init__(self, path: str):
        if not HAS_PYMUPDF:
            raise RuntimeError(
                "PyMuPDF is not installed.\nRun:  pip install PyMuPDF"
            )
        self._doc  = fitz.open(path)
        self.count = len(self._doc)
        self._lock = threading.Lock()

    def render_qimage(self, idx: int) -> Optional[QImage]:
        """Thread-safe render → QImage with owned pixel buffer."""
        if idx < 0 or idx >= self.count:
            return None
        mat = fitz.Matrix(self.DPI / 72, self.DPI / 72)
        with self._lock:
            page    = self._doc[idx]
            fitz_px = page.get_pixmap(matrix=mat, alpha=False)
            # Copy into a plain bytes object — survives fitz_px GC
            raw     = bytes(fitz_px.samples)
            w, h, stride = fitz_px.width, fitz_px.height, fitz_px.stride
        # Build QImage pointing at `raw`, then .copy() so Qt owns the buffer
        tmp = QImage(raw, w, h, stride, QImage.Format.Format_RGB888)
        return tmp.copy()

    def close(self):
        self._doc.close()


# ══════════════════════════════════════════════════════════════════════════════
# PPTX Renderer
# ══════════════════════════════════════════════════════════════════════════════
class PPTXRenderer:
    """
    Render strategy (tried in order):
      1. LibreOffice headless  → PDF → PDFRenderer   (full fidelity)
      2. Pillow shape walk     → QImage               (text only, no extra deps)
      3. Placeholder tile                             (last resort)
    """

    def __init__(self, path: str):
        if not HAS_PPTX:
            raise RuntimeError(
                "python-pptx is not installed.\nRun:  pip install python-pptx"
            )
        self._path         = path
        self._pdf_renderer: Optional[PDFRenderer] = None
        self._prs: Optional[Presentation]         = None
        self._tmp_dir: Optional[Path]             = None

        converted = self._try_libreoffice(path)
        if converted:
            self._pdf_renderer = PDFRenderer(str(converted))
            self.count = self._pdf_renderer.count
        else:
            self._prs  = Presentation(path)
            self.count = len(self._prs.slides)

    def _try_libreoffice(self, path: str) -> Optional[Path]:
        import subprocess, tempfile
        tmp_dir = Path(tempfile.mkdtemp(prefix="presviewer_"))
        self._tmp_dir = tmp_dir
        for binary in ("libreoffice", "soffice"):
            try:
                result = subprocess.run(
                    [binary, "--headless", "--convert-to", "pdf",
                     "--outdir", str(tmp_dir), path],
                    capture_output=True, timeout=90
                )
                pdf_files = list(tmp_dir.glob("*.pdf"))
                if result.returncode == 0 and pdf_files:
                    return pdf_files[0]
            except (FileNotFoundError, subprocess.TimeoutExpired):
                continue
        return None

    def render_qimage(self, idx: int) -> Optional[QImage]:
        if self._pdf_renderer:
            return self._pdf_renderer.render_qimage(idx)
        return self._render_pillow(idx)

    def _render_pillow(self, idx: int) -> Optional[QImage]:
        try:
            from PIL import Image, ImageDraw
        except ImportError:
            return self._placeholder_qimage(idx)

        if self._prs is None:
            return self._placeholder_qimage(idx)

        slide  = self._prs.slides[idx]
        sw     = int(self._prs.slide_width  / 9144)
        sh     = int(self._prs.slide_height / 9144)
        sw, sh = max(sw, 960), max(sh, 540)

        img  = Image.new("RGB", (sw, sh), (255, 255, 255))
        draw = ImageDraw.Draw(img)

        for shape in slide.shapes:
            if shape.has_text_frame:
                try:
                    x = int(shape.left / 9144)
                    y = int(shape.top  / 9144)
                    for para in shape.text_frame.paragraphs:
                        text = para.text
                        if text.strip():
                            draw.text((x, y), text, fill=(30, 30, 30))
                            y += 24
                except Exception:
                    pass

        raw  = bytes(img.tobytes("raw", "RGB"))
        tmp  = QImage(raw, img.width, img.height, QImage.Format.Format_RGB888)
        return tmp.copy()

    def _placeholder_qimage(self, idx: int) -> QImage:
        img = QImage(960, 540, QImage.Format.Format_RGB888)
        img.fill(QColor(30, 30, 30))
        p = QPainter(img)
        p.setPen(QColor(200, 200, 200))
        p.setFont(QFont("monospace", 18))
        p.drawText(img.rect(), Qt.AlignmentFlag.AlignCenter,
                   f"Slide {idx + 1}\n(Install Pillow or LibreOffice\nfor full rendering)")
        p.end()
        return img

    def close(self):
        if self._pdf_renderer:
            self._pdf_renderer.close()
        if self._tmp_dir and self._tmp_dir.exists():
            import shutil
            shutil.rmtree(self._tmp_dir, ignore_errors=True)


# ══════════════════════════════════════════════════════════════════════════════
# Slide Display Widget
# ══════════════════════════════════════════════════════════════════════════════
class SlideWidget(QWidget):

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pixmap:     Optional[QPixmap] = None
        self._zoom:       float = 1.0
        self._offset:     QPoint = QPoint(0, 0)
        self._drag_start: Optional[QPoint] = None
        self._alpha:      float = 1.0

        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_OpaquePaintEvent)

    def set_image(self, img: Optional[QImage], reset_zoom: bool = False):
        """Convert QImage → QPixmap on the main thread, then repaint."""
        if img is not None and not img.isNull():
            self._pixmap = QPixmap.fromImage(img)
        else:
            self._pixmap = None
        if reset_zoom:
            self._zoom   = 1.0
            self._offset = QPoint(0, 0)
        self.update()

    def set_pixmap(self, px: Optional[QPixmap], reset_zoom: bool = False):
        self._pixmap = px
        if reset_zoom:
            self._zoom   = 1.0
            self._offset = QPoint(0, 0)
        self.update()

    def set_zoom(self, z: float):
        self._zoom = max(ZOOM_MIN, min(ZOOM_MAX, z))
        self._clamp_offset()
        self.update()

    def set_alpha(self, a: float):
        self._alpha = a
        self.update()

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.fillRect(self.rect(), QColor(10, 10, 10))
        if not self._pixmap:
            return
        w, h   = self.width(), self.height()
        fit    = min(w / self._pixmap.width(), h / self._pixmap.height())
        final  = fit * self._zoom
        dw, dh = int(self._pixmap.width() * final), int(self._pixmap.height() * final)
        x      = (w - dw) // 2 + self._offset.x()
        y      = (h - dh) // 2 + self._offset.y()
        p.setOpacity(self._alpha)
        p.drawPixmap(QRect(x, y, dw, dh), self._pixmap)

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self._drag_start = e.position().toPoint()

    def mouseMoveEvent(self, e):
        if self._drag_start and self._zoom > 1.01:
            self._offset    += e.position().toPoint() - self._drag_start
            self._drag_start = e.position().toPoint()
            self._clamp_offset()
            self.update()

    def mouseReleaseEvent(self, _):
        self._drag_start = None

    def wheelEvent(self, e):
        self.set_zoom(self._zoom + (ZOOM_STEP if e.angleDelta().y() > 0 else -ZOOM_STEP))

    def _clamp_offset(self):
        if not self._pixmap:
            return
        w, h   = self.width(), self.height()
        fit    = min(w / self._pixmap.width(), h / self._pixmap.height())
        dw     = int(self._pixmap.width()  * fit * self._zoom)
        dh     = int(self._pixmap.height() * fit * self._zoom)
        max_ox = max(0, (dw - w) // 2)
        max_oy = max(0, (dh - h) // 2)
        self._offset = QPoint(
            max(-max_ox, min(max_ox, self._offset.x())),
            max(-max_oy, min(max_oy, self._offset.y())),
        )


# ══════════════════════════════════════════════════════════════════════════════
# HUD Overlay
# ══════════════════════════════════════════════════════════════════════════════
class HUDWidget(QWidget):

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)

        self._current   = 1
        self._total     = 1
        self._zoom      = 1.0
        self._show_zoom = False
        self._alpha     = 0.0

        self._hide_timer = QTimer(self)
        self._hide_timer.setSingleShot(True)
        self._hide_timer.timeout.connect(self._start_fade)

        self._fade_timer = QTimer(self)
        self._fade_timer.setInterval(16)
        self._fade_timer.timeout.connect(self._tick_fade)

    def update_slide(self, current: int, total: int):
        self._current = current
        self._total   = total
        self._bump()

    def update_zoom(self, zoom: float):
        self._zoom      = zoom
        self._show_zoom = True
        self._bump()

    def _bump(self):
        self._alpha = 1.0
        self._fade_timer.stop()
        self.update()
        self._hide_timer.start(INDICATOR_TIMEOUT)

    def _start_fade(self):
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
        font = QFont("monospace", 14, QFont.Weight.Bold)
        p.setFont(font)
        fm  = p.fontMetrics()
        th  = fm.height()
        pad = 10

        text = f"{self._current} / {self._total}"
        tw   = fm.horizontalAdvance(text)
        rx   = self.width()  - tw - pad * 3 - 2
        ry   = self.height() - th - pad * 2 - 2

        p.setOpacity(self._alpha * 0.75)
        p.setBrush(QColor(0, 0, 0, 160))
        p.setPen(Qt.PenStyle.NoPen)
        p.drawRoundedRect(rx - pad, ry - pad // 2, tw + pad * 2, th + pad, 6, 6)
        p.setOpacity(self._alpha)
        p.setPen(QColor(240, 240, 240))
        p.drawText(rx, ry + fm.ascent(), text)

        if self._show_zoom and abs(self._zoom - 1.0) > 0.01:
            zt  = f"zoom  {self._zoom:.1f}×"
            ztw = fm.horizontalAdvance(zt)
            zx  = pad
            zy  = self.height() - th - pad * 2 - 2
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
        p.fillRect(self.rect(), QColor(0, 0, 0, 200))

        card_w, card_h = 460, 420
        cx = (self.width()  - card_w) // 2
        cy = (self.height() - card_h) // 2

        p.setBrush(QColor(18, 18, 22))
        p.setPen(QColor(60, 60, 80))
        p.drawRoundedRect(cx, cy, card_w, card_h, 14, 14)

        p.setFont(QFont("monospace", 20, QFont.Weight.Bold))
        p.setPen(QColor(200, 200, 255))
        p.drawText(QRect(cx, cy + 20, card_w, 40),
                   Qt.AlignmentFlag.AlignHCenter, "Keyboard Shortcuts")

        p.setPen(QColor(50, 50, 70))
        p.drawLine(cx + 30, cy + 68, cx + card_w - 30, cy + 68)

        p.setFont(QFont("monospace", 14))
        y = cy + 82
        for key, desc in self.SHORTCUTS:
            p.setPen(QColor(130, 200, 255))
            p.drawText(QRect(cx + 30, y, 160, 28),
                       Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, key)
            p.setPen(QColor(190, 190, 190))
            p.drawText(QRect(cx + 200, y, 240, 28),
                       Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, desc)
            y += 28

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

        self._renderer:  Optional[PDFRenderer | PPTXRenderer] = None
        self._cache      = SlideCache()
        self._current    = 0
        self._total      = 0
        self._zoom       = 1.0
        self._filepath:  Optional[str] = None

        # 'gg' detection
        self._g_pressed  = False
        self._g_timer    = QTimer(self)
        self._g_timer.setSingleShot(True)
        self._g_timer.setInterval(500)
        self._g_timer.timeout.connect(self._clear_g)

        # Active prefetch workers — kept alive here to prevent GC-while-running crash
        self._workers: list[PrefetchWorker] = []

        # Fade animation
        self._fade_alpha = 1.0
        self._fade_dir   = 1
        self._next_idx   = 0
        self._next_img:  Optional[QImage] = None
        self._fade_timer = QTimer(self)
        self._fade_timer.setInterval(16)
        self._fade_timer.timeout.connect(self._tick_fade)

        self._slide_w = SlideWidget(self)
        self._hud     = HUDWidget(self)
        self._help    = HelpOverlay(self)
        self.setCentralWidget(self._slide_w)

        self.showFullScreen()

        if filepath:
            self._open_file(filepath)
        else:
            self._slide_w.set_pixmap(self._make_splash())

    def resizeEvent(self, e):
        super().resizeEvent(e)
        cw = self.centralWidget()
        if cw:
            geo = cw.geometry()
            self._hud.setGeometry(geo)
            self._help.setGeometry(geo)

    # ── File handling ──────────────────────────────────────────────────────
    def _prompt_open(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Open Presentation", str(Path.home()),
            "Presentations (*.pdf *.pptx *.ppt);;All Files (*)"
        )
        if path:
            self._open_file(path)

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

            self._stop_workers()
            if self._renderer:
                self._renderer.close()
            self._cache.invalidate()

            self._renderer = renderer
            self._total    = renderer.count
            self._filepath = path

            start = self._load_state(path)
            self._goto(start, animate=False)
            self.setWindowTitle(f"{Path(path).name}  —  {APP_NAME}")

        except Exception as exc:
            QMessageBox.critical(self, "Error opening file", str(exc))

    # ── Worker lifecycle ───────────────────────────────────────────────────
    def _stop_workers(self):
        for w in list(self._workers):
            w.requestInterruption()
        for w in list(self._workers):
            w.wait(300)
        self._workers.clear()

    def _spawn_prefetch(self, indices: list[int]):
        if not indices or not self._renderer:
            return
        worker = PrefetchWorker(self._renderer, indices, self._cache)
        worker.slide_ready.connect(self._on_prefetch_ready)
        worker.finished.connect(lambda: self._remove_worker(worker))
        self._workers.append(worker)
        worker.start()

    def _remove_worker(self, worker: PrefetchWorker):
        try:
            self._workers.remove(worker)
        except ValueError:
            pass

    def _on_prefetch_ready(self, idx: int, img: QImage):
        if idx == self._current and self._slide_w._pixmap is None:
            self._slide_w.set_image(img)

    # ── Navigation ─────────────────────────────────────────────────────────
    def _goto(self, idx: int, animate: bool = True):
        if not self._renderer:
            return
        idx = max(0, min(self._total - 1, idx))
        if idx == self._current and self._slide_w._pixmap is not None:
            return

        img = self._get_image(idx)
        if animate and self._slide_w._pixmap is not None:
            self._animate_to(idx, img)
        else:
            self._current = idx
            self._slide_w.set_image(img, reset_zoom=True)
            self._hud.update_slide(idx + 1, self._total)
            self._save_state()

        self._schedule_prefetch(idx)

    def _animate_to(self, idx: int, img: Optional[QImage]):
        self._next_idx   = idx
        self._next_img   = img
        self._fade_dir   = -1
        self._fade_alpha = 1.0
        self._fade_timer.start()

    def _tick_fade(self):
        step = 1.0 / max(1, ANIM_MS / 16)
        self._fade_alpha += self._fade_dir * step

        if self._fade_dir == -1 and self._fade_alpha <= 0:
            self._fade_alpha = 0.0
            self._current    = self._next_idx
            self._slide_w.set_image(self._next_img, reset_zoom=True)
            self._hud.update_slide(self._current + 1, self._total)
            self._save_state()
            self._fade_dir = 1

        elif self._fade_dir == 1 and self._fade_alpha >= 1.0:
            self._fade_alpha = 1.0
            self._fade_timer.stop()

        self._slide_w.set_alpha(self._fade_alpha)

    def _get_image(self, idx: int) -> Optional[QImage]:
        img = self._cache.get(idx)
        if img is None and self._renderer:
            img = self._renderer.render_qimage(idx)
            if img is not None and not img.isNull():
                self._cache.put(idx, img)
        return img

    def _schedule_prefetch(self, idx: int):
        needed = [
            c for d in range(1, CACHE_SIZE + 1)
            for c in (idx + d, idx - d)
            if 0 <= c < self._total and self._cache.get(c) is None
        ]
        self._spawn_prefetch(needed)

    # ── Zoom ───────────────────────────────────────────────────────────────
    def _set_zoom(self, z: float):
        self._zoom = max(ZOOM_MIN, min(ZOOM_MAX, z))
        self._slide_w.set_zoom(self._zoom)
        self._hud.update_zoom(self._zoom)

    # ── Keyboard ───────────────────────────────────────────────────────────
    def _clear_g(self):
        self._g_pressed = False

    def keyPressEvent(self, event: QKeyEvent):
        key  = event.key()
        mods = event.modifiers()

        if key in (Qt.Key.Key_Right, Qt.Key.Key_Space):
            self._goto(self._current + 1)

        elif key == Qt.Key.Key_Left:
            self._goto(self._current - 1)

        elif key == Qt.Key.Key_G and mods & Qt.KeyboardModifier.ShiftModifier:
            self._goto(self._total - 1)
            self._g_pressed = False
            self._g_timer.stop()
            return

        elif key == Qt.Key.Key_G:
            if self._g_pressed:
                self._goto(0)
                self._g_pressed = False
                self._g_timer.stop()
            else:
                self._g_pressed = True
                self._g_timer.start()
            return

        elif key in (Qt.Key.Key_Plus, Qt.Key.Key_Equal):
            self._set_zoom(self._zoom + ZOOM_STEP)

        elif key == Qt.Key.Key_Minus:
            self._set_zoom(self._zoom - ZOOM_STEP)

        elif key == Qt.Key.Key_0:
            self._set_zoom(1.0)
            self._slide_w._offset = QPoint(0, 0)
            self._slide_w.update()

        elif key == Qt.Key.Key_F:
            self.showNormal() if self.isFullScreen() else self.showFullScreen()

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
            return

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
        return self._load_all_states().get(path, 0)

    def _load_all_states(self) -> dict:
        try:
            if STATE_FILE.exists():
                return json.loads(STATE_FILE.read_text())
        except Exception:
            pass
        return {}

    # ── Splash ─────────────────────────────────────────────────────────────
    def _make_splash(self) -> QPixmap:
        w, h = 1280, 720
        px   = QPixmap(w, h)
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
        self._stop_workers()
        if self._renderer:
            self._renderer.close()


# ══════════════════════════════════════════════════════════════════════════════
# Entry point
# ══════════════════════════════════════════════════════════════════════════════
def main():
    # Suppress the Kvantum style-override warning present on many distros
    os.environ["QT_STYLE_OVERRIDE"] = ""

    if "WAYLAND_DISPLAY" in os.environ:
        os.environ.setdefault("QT_QPA_PLATFORM", "wayland")

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setStyle("Fusion")   # consistent cross-distro appearance

    filepath = sys.argv[1] if len(sys.argv) > 1 else None
    win = MainWindow(filepath)
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
