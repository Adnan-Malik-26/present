#!/usr/bin/env bash
set -euo pipefail

# ── Config ─────────────────────────────────────────────────────────────────────
APP_NAME="present"
INSTALL_DIR="$HOME/.local/share/present"
BIN_LINK="$HOME/.local/bin/present"
DESKTOP_FILE="$HOME/.local/share/applications/present.desktop"
ICON_DIR="$HOME/.local/share/icons/hicolor/128x128/apps"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

# ── Colours ────────────────────────────────────────────────────────────────────
if [[ -t 1 ]]; then
  RED='\033[0;31m'
  GREEN='\033[0;32m'
  YELLOW='\033[1;33m'
  CYAN='\033[0;36m'
  BOLD='\033[1m'
  RESET='\033[0m'
else
  RED=''
  GREEN=''
  YELLOW=''
  CYAN=''
  BOLD=''
  RESET=''
fi

info() { echo -e "${CYAN}  →  ${RESET}$*"; }
success() { echo -e "${GREEN}  ✓  ${RESET}$*"; }
warn() { echo -e "${YELLOW}  ⚠  ${RESET}$*"; }
die() {
  echo -e "${RED}  ✗  ${RESET}$*" >&2
  exit 1
}
header() { echo -e "\n${BOLD}$*${RESET}"; }

# ── Flags ──────────────────────────────────────────────────────────────────────
SKIP_LIBREOFFICE=0
SKIP_VENV=0
DO_UNINSTALL=0

for arg in "$@"; do
  case "$arg" in
  --no-libreoffice) SKIP_LIBREOFFICE=1 ;;
  --no-venv) SKIP_VENV=1 ;;
  --uninstall) DO_UNINSTALL=1 ;;
  --help | -h)
    echo "Usage: bash install.sh [options]"
    echo ""
    echo "Options:"
    echo "  --no-libreoffice   Skip LibreOffice installation (PPTX fidelity reduced)"
    echo "  --no-venv          Install Python packages globally (not recommended)"
    echo "  --uninstall        Remove present from this system"
    echo "  --help             Show this message"
    exit 0
    ;;
  *) warn "Unknown option: $arg (ignored)" ;;
  esac
done

# ══════════════════════════════════════════════════════════════════════════════
# Uninstall
# ══════════════════════════════════════════════════════════════════════════════
if [[ $DO_UNINSTALL -eq 1 ]]; then
  header "Uninstalling Present…"
  [[ -L "$BIN_LINK" ]] && rm "$BIN_LINK" && success "Removed $BIN_LINK"
  [[ -f "$DESKTOP_FILE" ]] && rm "$DESKTOP_FILE" && success "Removed $DESKTOP_FILE"
  [[ -d "$INSTALL_DIR" ]] && rm -rf "$INSTALL_DIR" && success "Removed $INSTALL_DIR"
  [[ -f "$ICON_DIR/present.png" ]] && rm "$ICON_DIR/present.png"
  command -v update-desktop-database &>/dev/null && update-desktop-database "$HOME/.local/share/applications" 2>/dev/null || true
  success "Present uninstalled."
  exit 0
fi

# ══════════════════════════════════════════════════════════════════════════════
# Banner
# ══════════════════════════════════════════════════════════════════════════════
echo -e "${BOLD}"
cat <<'EOF'
__________                                      __   
\______   \_______   ____   ______ ____   _____/  |_ 
 |     ___/\_  __ \_/ __ \ /  ___// __ \ /    \   __\
 |    |     |  | \/\  ___/ \___ \\  ___/|   |  \  |  
 |____|     |__|    \___  >____  >\___  >___|  /__|  
                        \/     \/     \/     \/      

EOF
echo -e "${RESET}  Fullscreen PDF & PPTX Presentation Viewer — Installer\n"

# ══════════════════════════════════════════════════════════════════════════════
# 1. Preflight checks
# ══════════════════════════════════════════════════════════════════════════════
header "[ 1 / 5 ]  Preflight checks"

# Must not run as root
[[ $EUID -eq 0 ]] && die "Do not run this installer as root. Run as your normal user."

# Python 3.10+
if ! command -v python3 &>/dev/null; then
  die "python3 not found. Install Python 3.10+ first."
fi

PY_VER=$(python3 -c "import sys; print(f'{sys.version_info.major}.{sys.version_info.minor}')")
PY_MAJOR=$(echo "$PY_VER" | cut -d. -f1)
PY_MINOR=$(echo "$PY_VER" | cut -d. -f2)

if [[ $PY_MAJOR -lt 3 ]] || { [[ $PY_MAJOR -eq 3 ]] && [[ $PY_MINOR -lt 10 ]]; }; then
  die "Python 3.10+ required (found $PY_VER)."
fi
success "Python $PY_VER"

# pip
if ! python3 -m pip --version &>/dev/null; then
  die "pip not found. Install it with: sudo apt install python3-pip"
fi
success "pip available"

# viewer.py present
if [[ ! -f "$SCRIPT_DIR/viewer.py" ]]; then
  die "viewer.py not found in $SCRIPT_DIR — run this script from the Present directory."
fi
success "viewer.py found"

# ══════════════════════════════════════════════════════════════════════════════
# 2. System dependencies
# ══════════════════════════════════════════════════════════════════════════════
header "[ 2 / 5 ]  System dependencies"

detect_pkg_manager() {
  for pm in apt-get dnf pacman zypper; do
    command -v "$pm" &>/dev/null && echo "$pm" && return
  done
  echo "unknown"
}

PKG_MANAGER=$(detect_pkg_manager)

install_pkg() {
  local pkg="$1"
  case "$PKG_MANAGER" in
  apt-get) sudo apt-get install -y "$pkg" ;;
  dnf) sudo dnf install -y "$pkg" ;;
  pacman) sudo pacman -S --noconfirm "$pkg" ;;
  zypper) sudo zypper install -y "$pkg" ;;
  *)
    warn "Cannot auto-install $pkg — please install it manually."
    return 1
    ;;
  esac
}

# Qt6 / xcb platform plugins (needed on X11)
QT_MISSING=0
if ! python3 -c "from PyQt6.QtWidgets import QApplication" 2>/dev/null; then
  # PyQt6 not yet installed; check for system xcb libs that pip wheel needs
  case "$PKG_MANAGER" in
  apt-get)
    info "Installing Qt6 system libraries…"
    sudo apt-get install -y \
      libxcb-cursor0 libxcb-icccm4 libxcb-image0 libxcb-keysyms1 \
      libxcb-randr0 libxcb-render-util0 libxcb-shape0 libxcb-xinerama0 \
      libxcb-xkb1 libxkbcommon-x11-0 libgl1 libglib2.0-0 \
      2>/dev/null || true
    ;;
  dnf)
    sudo dnf install -y \
      xcb-util-cursor xcb-util-image xcb-util-keysyms \
      xcb-util-renderutil xcb-util-wm mesa-libGL \
      2>/dev/null || true
    ;;
  pacman)
    sudo pacman -S --noconfirm --needed xcb-util-cursor mesa 2>/dev/null || true
    ;;
  esac
fi

# LibreOffice (for high-fidelity PPTX rendering)
if [[ $SKIP_LIBREOFFICE -eq 0 ]]; then
  if command -v libreoffice &>/dev/null || command -v soffice &>/dev/null; then
    LO_VER=$(libreoffice --version 2>/dev/null | head -1 || soffice --version 2>/dev/null | head -1 || echo "unknown")
    success "LibreOffice already installed: $LO_VER"
  else
    warn "LibreOffice not found — needed for full PPTX rendering quality."
    read -r -p "  Install LibreOffice now? [Y/n] " reply
    reply="${reply:-Y}"
    if [[ "$reply" =~ ^[Yy]$ ]]; then
      info "Installing LibreOffice (this may take a minute)…"
      case "$PKG_MANAGER" in
      apt-get) sudo apt-get install -y libreoffice-core libreoffice-impress ;;
      dnf) sudo dnf install -y libreoffice-impress ;;
      pacman) sudo pacman -S --noconfirm libreoffice-still ;;
      zypper) sudo zypper install -y libreoffice ;;
      *) warn "Please install LibreOffice manually for best PPTX support." ;;
      esac
      success "LibreOffice installed"
    else
      warn "Skipping LibreOffice — PPTX will use Pillow text-only fallback."
    fi
  fi
else
  warn "Skipping LibreOffice (--no-libreoffice)"
fi

# ══════════════════════════════════════════════════════════════════════════════
# 3. Python environment + packages
# ══════════════════════════════════════════════════════════════════════════════
header "[ 3 / 5 ]  Python environment"

mkdir -p "$INSTALL_DIR"

if [[ $SKIP_VENV -eq 0 ]]; then
  VENV_DIR="$INSTALL_DIR/venv"
  if [[ ! -d "$VENV_DIR" ]]; then
    info "Creating virtual environment at $VENV_DIR …"
    python3 -m venv "$VENV_DIR"
    success "Virtual environment created"
  else
    success "Virtual environment already exists"
  fi
  PIP="$VENV_DIR/bin/pip"
  PYTHON="$VENV_DIR/bin/python"
else
  warn "Installing packages globally (--no-venv)"
  PIP="python3 -m pip"
  PYTHON="python3"
fi

info "Upgrading pip…"
$PIP install --upgrade pip --quiet

info "Installing Python dependencies…"
$PIP install \
  "PyQt6>=6.4.0" \
  "PyMuPDF>=1.23.0" \
  "python-pptx>=0.6.21" \
  "Pillow>=10.0.0" \
  --quiet

success "Python packages installed"

# Verify imports
info "Verifying imports…"
$PYTHON -c "
from PyQt6.QtWidgets import QApplication
import fitz
from pptx import Presentation
from PIL import Image
print('all imports OK')
" || die "Import verification failed — check the output above."
success "All imports verified"

# ══════════════════════════════════════════════════════════════════════════════
# 4. Copy application files
# ══════════════════════════════════════════════════════════════════════════════
header "[ 4 / 5 ]  Installing application"

info "Copying viewer.py to $INSTALL_DIR …"
cp "$SCRIPT_DIR/viewer.py" "$INSTALL_DIR/viewer.py"
success "Application files copied"

# Create the launcher wrapper
LAUNCHER="$INSTALL_DIR/present"
cat >"$LAUNCHER" <<LAUNCHER_EOF
#!/usr/bin/env bash
# Present launcher — generated by install.sh
exec "${PYTHON}" "${INSTALL_DIR}/viewer.py" "\$@"
LAUNCHER_EOF
chmod +x "$LAUNCHER"

# Symlink into ~/.local/bin
mkdir -p "$HOME/.local/bin"
ln -sf "$LAUNCHER" "$BIN_LINK"
success "Launcher installed at $BIN_LINK"

# .desktop entry for app launchers / file managers
mkdir -p "$(dirname "$DESKTOP_FILE")"

# Inline a minimal SVG icon (a simple film-frame shape) encoded as PNG via Python
ICON_PATH="$ICON_DIR/present.png"
mkdir -p "$ICON_DIR"
$PYTHON - <<ICON_EOF
from pathlib import Path
try:
    from PIL import Image, ImageDraw, ImageFont
    size = 128
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    # Background rounded square
    d.rounded_rectangle([4, 4, 124, 124], radius=18, fill=(18, 22, 60))
    # Film-frame side strips
    for y in [14, 34, 54, 74, 94]:
        d.rectangle([10, y, 22, y+12], fill=(80, 100, 220))
        d.rectangle([106, y, 118, y+12], fill=(80, 100, 220))
    # Play triangle
    d.polygon([(46, 38), (46, 90), (96, 64)], fill=(120, 160, 255))
    img.save("${ICON_PATH}")
    print("icon written")
except Exception as e:
    print(f"icon skipped: {e}")
ICON_EOF

cat >"$DESKTOP_FILE" <<DESKTOP_EOF
[Desktop Entry]
Name=Present
Comment=Fullscreen PDF & PPTX Presentation Viewer
Exec=${BIN_LINK} %F
Icon=${ICON_PATH}
Terminal=false
Type=Application
Categories=Office;Viewer;Presentation;
MimeType=application/pdf;application/vnd.openxmlformats-officedocument.presentationml.presentation;application/vnd.ms-powerpoint;
StartupNotify=true
DESKTOP_EOF

# Register MIME types / refresh desktop database
if command -v update-desktop-database &>/dev/null; then
  update-desktop-database "$HOME/.local/share/applications" 2>/dev/null || true
fi
if command -v xdg-mime &>/dev/null; then
  xdg-mime default present.desktop application/pdf 2>/dev/null || true
  xdg-mime default present.desktop application/vnd.openxmlformats-officedocument.presentationml.presentation 2>/dev/null || true
fi

success ".desktop entry created"

# ══════════════════════════════════════════════════════════════════════════════
# 5. PATH check
# ══════════════════════════════════════════════════════════════════════════════
header "[ 5 / 5 ]  Final checks"

if [[ ":$PATH:" != *":$HOME/.local/bin:"* ]]; then
  warn "~/.local/bin is not in your PATH."
  echo ""
  echo "  Add this line to your ~/.bashrc or ~/.zshrc:"
  echo ""
  echo -e "    ${CYAN}export PATH=\"\$HOME/.local/bin:\$PATH\"${RESET}"
  echo ""
  echo "  Then reload your shell:  source ~/.bashrc"
else
  success "~/.local/bin is in PATH"
fi

# Smoke test
if "$BIN_LINK" --help &>/dev/null 2>&1 || python3 -c "import ast; ast.parse(open('$INSTALL_DIR/viewer.py').read())" &>/dev/null; then
  success "Smoke test passed"
fi

# ══════════════════════════════════════════════════════════════════════════════
# Done
# ══════════════════════════════════════════════════════════════════════════════
echo ""
echo -e "${GREEN}${BOLD}  Installation complete!${RESET}"
echo ""
echo "  Run it:"
echo -e "    ${CYAN}present slides.pdf${RESET}"
echo -e "    ${CYAN}present deck.pptx${RESET}"
echo -e "    ${CYAN}present${RESET}              (opens file picker)"
echo ""
echo "  Uninstall anytime:"
echo -e "    ${CYAN}bash install.sh --uninstall${RESET}"
echo ""
