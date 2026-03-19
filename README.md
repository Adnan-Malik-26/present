# PDF/PPTX Presenter

A lightweight, fullscreen presentation viewer for Linux that supports PDF and PowerPoint files. Built as a simple alternative to Impressive.

## Features

- **Multiple formats**: PDF, PPTX, and PPT support
- **Fullscreen presentation mode** with clean, distraction-free interface
- **Quick navigation**: Arrow keys, page numbers, and jump-to-slide
- **Blank screens**: Black or white screen toggle for presentation pauses
- **Page caching**: Smooth transitions between slides

## Requirements

```bash
# Python packages
pip install -r requirement.txt

# LibreOffice (for PPTX support)
sudo apt-get install libreoffice      # Ubuntu/Debian
sudo dnf install libreoffice           # Fedora
sudo pacman -S libreoffice-fresh       # Arch
```

## Usage

```bash
python3 presenter.py presentation.pdf
python3 presenter.py slides.pptx
```

## Keyboard Controls

| Key | Action |
|-----|--------|
| `→` `Space` `PgDn` | Next slide |
| `←` `Backspace` `PgUp` | Previous slide |
| `Home` | First slide |
| `End` | Last slide |
| `G` | Go to slide (enter number) |
| `B` | Toggle black screen |
| `W` | Toggle white screen |
| `Q` `Esc` | Quit |

## How It Works

- PDF files are rendered directly using PyMuPDF
- PPTX files are converted to PDF on-the-fly using LibreOffice headless mode
- Slides are cached in memory for smooth navigation
- Automatic scaling maintains aspect ratio on any screen size

## License

MIT
