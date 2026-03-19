# Present

> A fullscreen, distraction-free presentation viewer for **PDF** and **PPTX** files, built in Python.  
> Designed for Linux (Wayland & X11) with portability to macOS and Windows.

```
╔══════════════════════════════════════════════════════════╗
║                                                          ║
║                                                          ║
║                  [ slide content ]                       ║
║                                                          ║
║                                                          ║
║                                            5 / 24        ║
╚══════════════════════════════════════════════════════════╝
```

---

## Table of Contents

- [Features](#features)
- [Requirements](#requirements)
- [Installation](#installation)
  - [Automated install (recommended)](#automated-install-recommended)
  - [Manual install](#manual-install)
  - [Uninstalling](#uninstalling)
- [Usage](#usage)
  - [Opening a file](#opening-a-file)
  - [Keyboard shortcuts](#keyboard-shortcuts)
  - [Mouse controls](#mouse-controls)
- [PPTX Rendering](#pptx-rendering)
- [Architecture](#architecture)
  - [Class overview](#class-overview)
  - [Threading model](#threading-model)
  - [Memory management](#memory-management)
- [Configuration](#configuration)
- [Platform Notes](#platform-notes)
  - [Linux (Wayland)](#linux-wayland)
  - [Linux (X11)](#linux-x11)
  - [macOS](#macos)
  - [Windows](#windows)
- [Troubleshooting](#troubleshooting)
- [Design Decisions](#design-decisions)
- [Dependencies](#dependencies)

---

## Features

- **Fullscreen by default** — launches directly into a clean, distraction-free presentation mode
- **PDF rendering** via PyMuPDF at 144 DPI — a 1080p page renders in ~10 ms
- **PPTX rendering** via LibreOffice (full fidelity) or Pillow fallback (text only)
- **Vim-style navigation** — `gg`, `G`, arrow keys, and spacebar
- **Zoom and pan** — keyboard shortcuts, mouse wheel zoom, click-and-drag pan
- **Background prefetch** — ±5 slides preloaded asynchronously so navigation feels instant
- **LRU slide cache** — bounded memory use regardless of deck size
- **Smooth fade transitions** — 120 ms cross-fade between slides
- **HUD indicator** — slide counter and zoom badge that auto-fade after 2.5 seconds
- **Keyboard shortcut overlay** — press `?` at any time
- **Last-slide memory** — resumes from where you left off, per file
- **Zero telemetry** — fully offline, no network access

---

## Requirements

| Requirement | Version | Notes |
|---|---|---|
| Python | 3.10+ | Type union syntax (`X \| Y`) requires 3.10 |
| PyQt6 | 6.4+ | GUI framework |
| PyMuPDF | 1.23+ | PDF rendering |
| python-pptx | 0.6.21+ | PPTX file parsing |
| Pillow | 10.0+ | Optional — PPTX fallback renderer |
| LibreOffice | Any recent | Optional — required for full-fidelity PPTX |

**Operating system:** Linux (primary), macOS, Windows.
On Linux, both Wayland and X11 are supported.

---

## Installation

### Automated install (recommended)

The installer handles everything: system libraries, Python dependencies, a virtualenv, a launcher script, a `.desktop` entry, and MIME-type registration.

**1. Download the files**

```bash
git clone https://github.com/Adnan-Malik-26/present
cd present
```

Or place `viewer.py`, `install.sh`, and `requirements.txt` in the same directory.

**2. Run the installer**

```bash
bash install.sh
```

The installer will:

- Check Python 3.10+ and pip are available
- Install Qt6 system libraries (`libxcb-*`, `libgl1`, etc.) via your package manager
- Prompt to install LibreOffice for high-fidelity PPTX rendering
- Create a virtualenv at `~/.local/share/present/venv`
- Install Python packages into the virtualenv
- Verify all imports succeed before continuing
- Copy `viewer.py` to `~/.local/share/present/`
- Create a launcher wrapper at `~/.local/share/present/present`
- Symlink the launcher to `~/.local/bin/present`
- Write a `.desktop` entry with a PNG icon so present appears in your app launcher and file manager
- Register PDF and PPTX MIME types via `xdg-mime`

**3. Ensure `~/.local/bin` is in your PATH**

If the installer warns that `~/.local/bin` is not in your `PATH`, add this to your `~/.bashrc` or `~/.zshrc`:

```bash
export PATH="$HOME/.local/bin:$PATH"
```

Then reload:

```bash
source ~/.bashrc
```

**Installer options**

```
bash install.sh [options]

Options:
  --no-libreoffice   Skip LibreOffice installation (PPTX fidelity will be reduced)
  --no-venv          Install Python packages globally (not recommended)
  --uninstall        Remove present completely
  --help             Show help
```

---

### Manual install

If you prefer to manage the environment yourself:

```bash
# 1. Create and activate a virtualenv
python3 -m venv .venv
source .venv/bin/activate

# 2. Install Python packages
pip install -r requirements.txt

# 3. (Linux) Install LibreOffice for full PPTX rendering
#    Debian / Ubuntu:
sudo apt install libreoffice-core libreoffice-impress

#    Fedora:
sudo dnf install libreoffice-impress

#    Arch:
sudo pacman -S libreoffice-still

# 4. (Linux / X11) Install Qt6 xcb platform plugins if needed
sudo apt install libxcb-cursor0 libxcb-icccm4 libxcb-image0 \
    libxcb-keysyms1 libxcb-randr0 libxcb-render-util0 \
    libxcb-shape0 libxcb-xinerama0 libxcb-xkb1 \
    libxkbcommon-x11-0 libgl1

# 5. Run
python viewer.py slides.pdf
python viewer.py deck.pptx
```

---

### Uninstalling

```bash
bash install.sh --uninstall
```

This removes:
- `~/.local/bin/present` (symlink)
- `~/.local/share/present/` (application files and virtualenv)
- `~/.local/share/applications/present.desktop`
- `~/.local/share/icons/hicolor/128x128/apps/present.png`

It does **not** remove LibreOffice or any Python packages installed globally.
The state file `~/.present.json` is also left intact so your slide positions are preserved if you reinstall.

---

## Usage

### Opening a file

**From the command line:**

```bash
present slides.pdf
present deck.pptx
present "/home/user/My Presentation.pptx"
```

**Without an argument** — a file-picker dialog opens on launch:

```bash
present
```

**From the file manager** — after installation, double-clicking a `.pdf` or `.pptx` file will offer present as a viewer (if you accepted the MIME registration during install).

**From inside the app** — press `O` at any time to open a new file without restarting.

---

### Keyboard shortcuts

| Key | Action |
|---|---|
| `→` or `Space` | Next slide |
| `←` | Previous slide |
| `g` `g` | Jump to first slide |
| `G` (Shift+g) | Jump to last slide |
| `+` or `=` | Zoom in |
| `-` | Zoom out |
| `0` | Reset zoom and pan |
| `F` | Toggle fullscreen / windowed |
| `?` | Toggle keyboard shortcut overlay |
| `O` | Open file |
| `Q` or `Esc` | Quit (or exit fullscreen / close overlay first) |

**`gg` behaviour:** press `g` twice within 500 ms. Any other key in between cancels the sequence.

**`Esc` / `Q` priority order:**
1. If the help overlay is open → close it
2. Else if in fullscreen → exit fullscreen
3. Else → quit the application

---

### Mouse controls

| Action | Effect |
|---|---|
| Scroll wheel up | Zoom in |
| Scroll wheel down | Zoom out |
| Click and drag | Pan (only active when zoom > 1.0×) |

Pan is clamped to the edges of the slide — you cannot scroll past the content boundary.

---

## PPTX Rendering

PPTX files cannot be rendered directly; they must first be converted to an image format. present tries two strategies in order:

```
PPTX file opened
      │
      ▼
Is LibreOffice available?
      │
     yes ──► Convert PPTX → PDF (once, on open) ──► PDFRenderer
      │          stored in a temp dir under /tmp/present*
      │          full vector fidelity: fonts, images, shapes, gradients
      │
      no
      │
      ▼
Is Pillow available?
      │
     yes ──► Walk python-pptx shapes, extract text runs ──► QImage
      │          text positions are approximate
      │          images, backgrounds, and shapes are NOT rendered
      │
      no
      │
      ▼
Placeholder tile showing slide number
```

**For best PPTX quality, install LibreOffice.** The conversion happens once when you open the file. Subsequent slide navigation uses the fast PDF path (identical to opening a `.pdf` directly).

The temporary PDF lives in `/tmp/present_<random>/` for the duration of the session and is deleted automatically on close.

---

## Architecture

### Class overview

```
MainWindow
├── SlideWidget          QPainter canvas: renders pixmap with zoom, pan, opacity
├── HUDWidget            Transparent overlay: slide counter + zoom badge, auto-fades
├── HelpOverlay          Full-window overlay: keyboard shortcut card
│
├── PDFRenderer          PyMuPDF → QImage at 144 DPI, thread-safe via Lock
├── PPTXRenderer         Delegates to PDFRenderer (LibreOffice) or Pillow fallback
│
├── SlideCache           LRU cache: int → QImage, bounded capacity, Lock-protected
└── PrefetchWorker       QThread: background-renders neighbours into the cache
```

### Threading model

Present uses one background `QThread` per navigation event to prefetch neighbouring slides. A critical Qt constraint is that **`QPixmap` can only be created on the GUI thread** — it is a graphics resource managed by the display server.

The threading contract is:

- `PDFRenderer.render_qimage()` and `PPTXRenderer.render_qimage()` return `QImage` — a plain memory buffer, safe to create on any thread.
- `SlideCache` stores `QImage` objects, protected by a `threading.Lock`.
- `PrefetchWorker` (a `QThread` subclass) calls `render_qimage()`, stores results in the cache, and emits a `slide_ready(int, QImage)` signal.
- `SlideWidget.set_image()` calls `QPixmap.fromImage()` — always on the main thread, either directly or via Qt's queued cross-thread signal delivery.

**Worker lifetime:** Every spawned `PrefetchWorker` is appended to `MainWindow._workers`. Python's garbage collector cannot destroy a `QThread` while its OS thread is still running — doing so causes an `IOT instruction / core dump`. Workers are removed from the list only via their `finished` signal (emitted after the OS thread has fully exited). `_stop_workers()` sends `requestInterruption()` and calls `.wait(300)` before clearing the list, ensuring clean shutdown when a new file is opened or the app closes.

**Pixel buffer ownership:** `fitz.Pixmap.samples` is a memoryview into C-managed memory tied to the `fitz.Pixmap` object's lifetime. Constructing `QImage(pix.samples, ...)` gives Qt a raw pointer that becomes dangling the moment the `fitz.Pixmap` is garbage-collected. The fix is a two-step copy: `raw = bytes(fitz_px.samples)` (into Python-owned memory) then `tmp.copy()` (Qt allocates its own internal buffer), after which both `fitz_px` and `raw` can be freed safely.

### Memory management

The `SlideCache` is a bounded LRU ring buffer. With the default `CACHE_SIZE = 5`, the cache holds at most `CACHE_SIZE * 2 + 1 = 11` slides simultaneously (5 ahead, the current slide, 5 behind). At 144 DPI a 1920×1080 slide occupies roughly 6 MB as a `QImage`. The cache therefore uses at most ~66 MB of RAM for slide images, regardless of how large the deck is.

When you navigate, `_schedule_prefetch()` calculates which of the ±5 neighbours are absent from the cache and hands that list to a new `PrefetchWorker`. Slides already cached are skipped without spawning any thread work.

---

## Configuration

Constants at the top of `viewer.py` can be adjusted without any other code changes:

| Constant | Default | Effect |
|---|---|---|
| `CACHE_SIZE` | `5` | Slides prefetched and cached on each side of the current slide |
| `ZOOM_STEP` | `0.15` | Zoom change per keypress or scroll tick (15%) |
| `ZOOM_MIN` | `0.3` | Minimum zoom level (30%) |
| `ZOOM_MAX` | `4.0` | Maximum zoom level (400%) |
| `ANIM_MS` | `120` | Duration of the slide fade transition in milliseconds. Set to `0` to disable. |
| `INDICATOR_TIMEOUT` | `2500` | Milliseconds before the HUD slide counter begins fading out |
| `PDFRenderer.DPI` | `144` | Render resolution. Increase on HiDPI displays. |

**Example — disable animations and increase DPI for a 4K display:**

```python
ANIM_MS    = 0
CACHE_SIZE = 3   # larger slides use more RAM; reduce cache if needed

class PDFRenderer:
    DPI = 216
```

---

## Platform Notes

### Linux (Wayland)

Present detects `WAYLAND_DISPLAY` at startup and sets `QT_QPA_PLATFORM=wayland` automatically if not already set. No manual configuration is required on GNOME, KDE Plasma, or Sway.

If you see rendering artifacts or the window does not go fullscreen correctly, try forcing X11 compatibility mode:

```bash
QT_QPA_PLATFORM=xcb present slides.pdf
```

### Linux (X11)

Works out of the box. If PyQt6 fails to load with a message about missing `xcb` plugins, install the platform libraries:

```bash
# Debian / Ubuntu
sudo apt install libxcb-cursor0 libxcb-icccm4 libxcb-image0 \
    libxcb-keysyms1 libxcb-randr0 libxcb-render-util0 \
    libxcb-shape0 libxcb-xinerama0 libxcb-xkb1 \
    libxkbcommon-x11-0 libgl1
```

The `QT_STYLE_OVERRIDE` environment variable is cleared at startup to suppress the `"invalid style override 'kvantum'"` warning common on Arch-based distributions.

### macOS

Present works on macOS with no code changes. Install Python dependencies via pip as shown above. For LibreOffice on macOS, the binary is in a non-standard location. Add it to the search list in `PPTXRenderer._try_libreoffice()`:

```python
for binary in (
    "libreoffice",
    "soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
):
```

### Windows

Present works on Windows. Install Python from python.org (ensure "Add to PATH" is checked), then:

```powershell
pip install PyQt6 PyMuPDF python-pptx Pillow
python viewer.py slides.pdf
```

For LibreOffice on Windows, add the `soffice.exe` path to the binary search list in `PPTXRenderer._try_libreoffice()`:

```python
for binary in (
    "libreoffice",
    "soffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
):
```

---

## Troubleshooting

**`QT_STYLE_OVERRIDE` / Kvantum warning**

```
QApplication: invalid style override 'kvantum' passed, ignoring it.
Available styles: Windows, Fusion
```

This is a harmless warning generated by some Linux distros that set `QT_STYLE_OVERRIDE=kvantum` globally. Present clears this variable at startup. If you still see it with an older version, run:

```bash
QT_STYLE_OVERRIDE= Present slides.pdf
```

---

**`QThread: Destroyed while thread '' is still running` followed by a crash**

This indicates an older copy of `viewer.py` (before the threading fix) is being used. Replace it with the current version. The fix stores all `PrefetchWorker` instances in `MainWindow._workers` to prevent garbage collection while the OS thread is still running.

---

**PPTX slides appear blank, text-only, or as a placeholder tile**

LibreOffice is not installed or is not on `PATH`. Install it:

```bash
sudo apt install libreoffice-core libreoffice-impress   # Debian/Ubuntu
sudo dnf install libreoffice-impress                    # Fedora
sudo pacman -S libreoffice-still                        # Arch
```

Then reopen the file. Present checks for LibreOffice fresh each time a `.pptx` is opened.

---

**`xcb` plugin error on X11**

```
qt.qpa.plugin: Could not load the Qt platform plugin "xcb" in ""
```

Install the missing system libraries:

```bash
sudo apt install libxcb-cursor0 libxcb-icccm4 libxcb-image0 \
    libxcb-keysyms1 libxcb-randr0 libxcb-render-util0 \
    libxcb-shape0 libxcb-xinerama0 libxcb-xkb1 \
    libxkbcommon-x11-0 libgl1
```

---

**Slides look blurry on a HiDPI / 4K display**

Increase `PDFRenderer.DPI` in `viewer.py`:

```python
class PDFRenderer:
    DPI = 216   # or 288 for very high-density displays
```

Higher DPI values use proportionally more RAM and take slightly longer to render. The default `144` gives crisp output on 1080p and most 1440p screens.

---

**File picker does not open on Wayland**

Some Wayland compositors require the `xdg-desktop-portal` service for Qt file dialogs. Install it:

```bash
sudo apt install xdg-desktop-portal xdg-desktop-portal-gtk
```

Or switch to XCB compatibility mode: `QT_QPA_PLATFORM=xcb present`.

---

**PPTX opens slowly**

The LibreOffice conversion runs once when the file is first opened and typically takes 3–10 seconds depending on deck complexity and system speed. Once converted, all navigation is fast (same performance as opening a `.pdf` directly). There is currently no cross-session cache for the converted PDF.

---

## Design Decisions

**Why PyQt6 and not Tkinter or GTK?**

Tkinter cannot composite transparent overlay widgets, lacks GPU-accelerated `SmoothPixmapTransform` scaling, and has no `QThread` equivalent for background rendering without GIL issues. PyGTK/PyGObject would work but has weaker cross-platform packaging and a less ergonomic Python API. PyQt6 offers native Wayland and X11 support, a mature threading and signal/slot model, and `QPainter` — which gives pixel-perfect slide rendering at arbitrary zoom levels in a single `drawPixmap()` call.

**Why PyMuPDF and not pdf2image or Poppler?**

`pdf2image` shells out to `pdftoppm` (a subprocess per page), which adds 50–100 ms of process-spawn overhead per render. PyMuPDF calls directly into the MuPDF C library with no subprocess; a full-resolution page renders in ~10 ms. It also handles a wider range of malformed PDFs and does not require Poppler or Ghostscript to be installed separately.

**Why store `QImage` in the cache instead of `QPixmap`?**

`QPixmap` is a display-server resource that can only be created, accessed, or destroyed on the GUI thread. `QImage` is a plain heap buffer — safe to create and pass across threads. The cache stores `QImage`; conversion to `QPixmap` happens in `SlideWidget.set_image()`, which always runs on the main thread via Qt's signal delivery.

**Why copy the fitz pixel buffer twice?**

`fitz.Pixmap.samples` is a memoryview into C-managed memory whose lifetime is tied to the `fitz.Pixmap` object. Constructing `QImage(pix.samples, ...)` gives Qt a raw C pointer. When the `fitz.Pixmap` is garbage-collected — which can happen at any point after the `with self._lock` block exits — that pointer becomes dangling, and Qt may read freed memory during a future paint. The two-step copy (`raw = bytes(...)` then `tmp.copy()`) ensures Qt holds its own independent buffer before any Python object can be freed.

**Why a fade animation at 120 ms?**

A 120 ms opacity cross-fade is driven by a 16 ms `QTimer` (~60 fps) and `QPainter.setOpacity()`. This duration is deliberately short — fast enough to feel like an immediate response to input, slow enough to eliminate the visual jolt of a hard-cut. It can be disabled entirely by setting `ANIM_MS = 0` in the constants.

**Why `~/.present.json`?**

A single JSON file in the home directory is the simplest portable approach. It maps absolute file paths to the last-viewed slide index. No database, no XDG config directory traversal, and nothing that requires cleanup on uninstall beyond the one file.

---

## Dependencies

| Package | Version | Purpose | License |
|---|---|---|---|
| [PyQt6](https://pypi.org/project/PyQt6/) | ≥ 6.4 | GUI framework, event loop, threading | GPL v3 / commercial |
| [PyMuPDF](https://pypi.org/project/PyMuPDF/) | ≥ 1.23 | PDF rendering via MuPDF | AGPL v3 / commercial |
| [python-pptx](https://pypi.org/project/python-pptx/) | ≥ 0.6.21 | PPTX file parsing | MIT |
| [Pillow](https://pypi.org/project/Pillow/) | ≥ 10.0 | PPTX fallback text rendering (optional) | HPND |
| [LibreOffice](https://www.libreoffice.org/) | any recent | PPTX → PDF conversion (optional, system) | MPL v2 |

> **PyQt6 licensing note:** PyQt6 is GPL v3, meaning applications that use it must also be GPL v3 (or a compatible license) unless a commercial PyQt6 license is purchased from Riverbank Computing. For personal and open-source use, the GPL v3 terms apply.
