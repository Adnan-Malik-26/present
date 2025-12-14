#!/usr/bin/env python3
"""
Simple PDF/PPTX Presentation Viewer for Linux
A lightweight alternative to Impressive for presenting PDFs and PowerPoint files

Usage: python3 presenter.py <pdf_file_or_pptx_file>

Controls:
    Right Arrow / Space / Page Down : Next slide
    Left Arrow / Backspace / Page Up : Previous slide
    Home : First slide
    End : Last slide
    G : Go to specific slide (enter number)
    F / F11 : Toggle fullscreen
    Q / Escape : Quit
    B : Black screen (blank)
    W : White screen (blank)

Requirements:
    - LibreOffice (for PPTX conversion)
    - PyMuPDF (fitz)
    - pygame
"""

import sys
import os
import fitz  # PyMuPDF
import pygame
from pygame.locals import *
import subprocess
import tempfile
import shutil

class SlideRenderer:
    """Base class for slide rendering"""
    def __init__(self, file_path):
        self.file_path = file_path
        self.total_pages = 0
    
    def render_slide(self, slide_num, width, height):
        """Render a slide to a pygame surface"""
        raise NotImplementedError
    
    def cleanup(self):
        pass

class PDFRenderer(SlideRenderer):
    """Renderer for PDF files"""
    def __init__(self, file_path):
        super().__init__(file_path)
        self.doc = fitz.open(file_path)
        self.total_pages = len(self.doc)
    
    def render_slide(self, slide_num, width, height):
        page = self.doc[slide_num]
        
        # Calculate zoom to fit screen
        page_rect = page.rect
        page_width = page_rect.width
        page_height = page_rect.height
        
        # Calculate scale to fit screen while maintaining aspect ratio
        scale_x = width / page_width
        scale_y = height / page_height
        scale = min(scale_x, scale_y)
        
        # Render page to pixmap
        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        
        # Convert to pygame surface
        img_data = pix.samples
        img = pygame.image.frombuffer(img_data, (pix.width, pix.height), "RGB")
        
        return img
    
    def cleanup(self):
        self.doc.close()

class PPTXRenderer(SlideRenderer):
    """Renderer for PPTX files - converts to PDF using LibreOffice"""
    def __init__(self, file_path):
        super().__init__(file_path)
        self.file_path = file_path
        self.temp_dir = None
        self.pdf_path = None
        self.pdf_doc = None
        
        # Convert PPTX to PDF
        self._convert_to_pdf()
        
        # Open the converted PDF
        self.pdf_doc = fitz.open(self.pdf_path)
        self.total_pages = len(self.pdf_doc)
    
    def _convert_to_pdf(self):
        """Convert PPTX to PDF using LibreOffice"""
        # Check if LibreOffice is available
        libreoffice_commands = ['libreoffice', 'soffice']
        libreoffice_cmd = None
        
        for cmd in libreoffice_commands:
            if shutil.which(cmd):
                libreoffice_cmd = cmd
                break
        
        if not libreoffice_cmd:
            raise RuntimeError(
                "LibreOffice is not installed. Please install it:\n"
                "  Ubuntu/Debian: sudo apt-get install libreoffice\n"
                "  Fedora: sudo dnf install libreoffice\n"
                "  Arch: sudo pacman -S libreoffice-fresh"
            )
        
        # Create temporary directory
        self.temp_dir = tempfile.mkdtemp(prefix='pptx_presenter_')
        
        print(f"Converting {os.path.basename(self.file_path)} to PDF...")
        print("This may take a moment...")
        
        try:
            # Convert PPTX to PDF using LibreOffice headless mode
            result = subprocess.run(
                [
                    libreoffice_cmd,
                    '--headless',
                    '--convert-to', 'pdf',
                    '--outdir', self.temp_dir,
                    self.file_path
                ],
                capture_output=True,
                text=True,
                timeout=60
            )
            
            if result.returncode != 0:
                raise RuntimeError(f"LibreOffice conversion failed: {result.stderr}")
            
            # Find the converted PDF
            base_name = os.path.splitext(os.path.basename(self.file_path))[0]
            self.pdf_path = os.path.join(self.temp_dir, f"{base_name}.pdf")
            
            if not os.path.exists(self.pdf_path):
                raise RuntimeError("Conversion failed: PDF file not created")
            
            print("Conversion complete!")
            
        except subprocess.TimeoutExpired:
            raise RuntimeError("LibreOffice conversion timed out")
        except Exception as e:
            self._cleanup_temp()
            raise RuntimeError(f"Failed to convert PPTX to PDF: {str(e)}")
    
    def render_slide(self, slide_num, width, height):
        """Render a slide using the converted PDF"""
        page = self.pdf_doc[slide_num]
        
        # Calculate zoom to fit screen
        page_rect = page.rect
        page_width = page_rect.width
        page_height = page_rect.height
        
        # Calculate scale to fit screen while maintaining aspect ratio
        scale_x = width / page_width
        scale_y = height / page_height
        scale = min(scale_x, scale_y)
        
        # Render page to pixmap
        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        
        # Convert to pygame surface
        img_data = pix.samples
        img = pygame.image.frombuffer(img_data, (pix.width, pix.height), "RGB")
        
        return img
    
    def _cleanup_temp(self):
        """Clean up temporary directory"""
        if self.temp_dir and os.path.exists(self.temp_dir):
            shutil.rmtree(self.temp_dir)
    
    def cleanup(self):
        if self.pdf_doc:
            self.pdf_doc.close()
        self._cleanup_temp()

class Presenter:
    def __init__(self, file_path):
        self.file_path = file_path
        self.current_page = 0
        self.zoom = 1.0
        self.blank_mode = None  # None, 'black', or 'white'
        
        # Determine file type and create appropriate renderer
        file_ext = os.path.splitext(file_path)[1].lower()
        if file_ext == '.pdf':
            self.renderer = PDFRenderer(file_path)
        elif file_ext in ['.pptx', '.ppt']:
            self.renderer = PPTXRenderer(file_path)
        else:
            raise ValueError(f"Unsupported file type: {file_ext}")
        
        self.total_pages = self.renderer.total_pages
        
        # Initialize Pygame
        pygame.init()
        
        # Get display info
        display_info = pygame.display.Info()
        self.screen_width = display_info.current_w
        self.screen_height = display_info.current_h
        
        # Create fullscreen window
        self.screen = pygame.display.set_mode(
            (self.screen_width, self.screen_height),
            pygame.FULLSCREEN | pygame.DOUBLEBUF
        )
        pygame.display.set_caption(f"Presenter - {os.path.basename(file_path)}")
        
        # Hide mouse cursor in fullscreen
        pygame.mouse.set_visible(False)
        
        # Cache for rendered pages
        self.page_cache = {}
        
        # Font for page numbers and input
        self.font = pygame.font.Font(None, 36)
        self.small_font = pygame.font.Font(None, 24)
        
        # Go to page mode
        self.goto_mode = False
        self.goto_input = ""
        
    def render_page(self, page_num):
        """Render a page to a pygame surface"""
        if page_num in self.page_cache:
            return self.page_cache[page_num]
        
        img = self.renderer.render_slide(page_num, self.screen_width, self.screen_height)
        
        # Cache the rendered page
        self.page_cache[page_num] = img
        
        return img
    
    def draw_page(self):
        """Draw the current page centered on screen"""
        self.screen.fill((0, 0, 0))
        
        if self.blank_mode == 'black':
            self.screen.fill((0, 0, 0))
        elif self.blank_mode == 'white':
            self.screen.fill((255, 255, 255))
        else:
            # Render and display the page
            page_surface = self.render_page(self.current_page)
            
            # Center the page on screen
            x = (self.screen_width - page_surface.get_width()) // 2
            y = (self.screen_height - page_surface.get_height()) // 2
            
            self.screen.blit(page_surface, (x, y))
            
            # Draw page number in bottom right
            page_text = f"{self.current_page + 1} / {self.total_pages}"
            text_surface = self.small_font.render(page_text, True, (200, 200, 200))
            text_rect = text_surface.get_rect()
            text_rect.bottomright = (self.screen_width - 20, self.screen_height - 20)
            
            # Semi-transparent background for page number
            bg_rect = text_rect.inflate(10, 5)
            s = pygame.Surface((bg_rect.width, bg_rect.height))
            s.set_alpha(128)
            s.fill((0, 0, 0))
            self.screen.blit(s, bg_rect)
            self.screen.blit(text_surface, text_rect)
        
        # Draw goto input if active
        if self.goto_mode:
            prompt = f"Go to page: {self.goto_input}_"
            text_surface = self.font.render(prompt, True, (255, 255, 255))
            text_rect = text_surface.get_rect(center=(self.screen_width // 2, self.screen_height // 2))
            
            # Background box
            bg_rect = text_rect.inflate(40, 20)
            pygame.draw.rect(self.screen, (50, 50, 50), bg_rect)
            pygame.draw.rect(self.screen, (200, 200, 200), bg_rect, 2)
            self.screen.blit(text_surface, text_rect)
        
        pygame.display.flip()
    
    def next_page(self):
        """Go to next page"""
        if self.current_page < self.total_pages - 1:
            self.current_page += 1
            self.blank_mode = None
    
    def prev_page(self):
        """Go to previous page"""
        if self.current_page > 0:
            self.current_page -= 1
            self.blank_mode = None
    
    def first_page(self):
        """Go to first page"""
        self.current_page = 0
        self.blank_mode = None
    
    def last_page(self):
        """Go to last page"""
        self.current_page = self.total_pages - 1
        self.blank_mode = None
    
    def goto_page(self, page_num):
        """Go to specific page (1-indexed)"""
        page_num = max(1, min(page_num, self.total_pages))
        self.current_page = page_num - 1
        self.blank_mode = None
    
    def handle_goto_input(self, event):
        """Handle keyboard input for goto mode"""
        if event.key == K_RETURN:
            if self.goto_input:
                try:
                    page = int(self.goto_input)
                    self.goto_page(page)
                except ValueError:
                    pass
            self.goto_mode = False
            self.goto_input = ""
        elif event.key == K_ESCAPE:
            self.goto_mode = False
            self.goto_input = ""
        elif event.key == K_BACKSPACE:
            self.goto_input = self.goto_input[:-1]
        elif event.unicode.isdigit():
            self.goto_input += event.unicode
    
    def run(self):
        """Main presentation loop"""
        clock = pygame.time.Clock()
        running = True
        
        while running:
            for event in pygame.event.get():
                if event.type == QUIT:
                    running = False
                
                elif event.type == KEYDOWN:
                    if self.goto_mode:
                        self.handle_goto_input(event)
                    else:
                        # Navigation
                        if event.key in (K_RIGHT, K_SPACE, K_PAGEDOWN, K_DOWN):
                            self.next_page()
                        elif event.key in (K_LEFT, K_BACKSPACE, K_PAGEUP, K_UP):
                            self.prev_page()
                        elif event.key == K_HOME:
                            self.first_page()
                        elif event.key == K_END:
                            self.last_page()
                        
                        # Goto page
                        elif event.key == K_g:
                            self.goto_mode = True
                            self.goto_input = ""
                        
                        # Blank screens
                        elif event.key == K_b:
                            self.blank_mode = 'black' if self.blank_mode != 'black' else None
                        elif event.key == K_w:
                            self.blank_mode = 'white' if self.blank_mode != 'white' else None
                        
                        # Quit
                        elif event.key in (K_q, K_ESCAPE):
                            running = False
            
            self.draw_page()
            clock.tick(60)
        
        self.cleanup()
    
    def cleanup(self):
        """Clean up resources"""
        self.renderer.cleanup()
        pygame.quit()


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 presenter.py <pdf_file_or_pptx_file>")
        print("\nSupported formats: PDF, PPTX, PPT")
        print("\nRequirements:")
        print("  - PyMuPDF: pip install PyMuPDF")
        print("  - pygame: pip install pygame")
        print("  - LibreOffice (for PPTX support):")
        print("      Ubuntu/Debian: sudo apt-get install libreoffice")
        print("      Fedora: sudo dnf install libreoffice")
        print("      Arch: sudo pacman -S libreoffice-fresh")
        print("\nControls:")
        print("  Right Arrow / Space / Page Down : Next slide")
        print("  Left Arrow / Backspace / Page Up : Previous slide")
        print("  Home : First slide")
        print("  End : Last slide")
        print("  G : Go to specific slide (enter number)")
        print("  B : Black screen (blank)")
        print("  W : White screen (blank)")
        print("  Q / Escape : Quit")
        sys.exit(1)
    
    file_path = sys.argv[1]
    
    if not os.path.exists(file_path):
        print(f"Error: File not found: {file_path}")
        sys.exit(1)
    
    file_ext = os.path.splitext(file_path)[1].lower()
    if file_ext not in ['.pdf', '.pptx', '.ppt']:
        print(f"Error: Unsupported file type: {file_ext}")
        print("Supported formats: .pdf, .pptx, .ppt")
        sys.exit(1)
    
    try:
        presenter = Presenter(file_path)
        presenter.run()
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
