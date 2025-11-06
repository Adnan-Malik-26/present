#!/usr/bin/env python3
"""
Simple PDF Presentation Viewer for Linux
A lightweight alternative to Impressive for presenting PDFs

Usage: python3 pdf_presenter.py <pdf_file>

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
"""

import sys
import os
import fitz  # PyMuPDF
import pygame
from pygame.locals import *

class PDFPresenter:
    def __init__(self, pdf_path):
        self.pdf_path = pdf_path
        self.doc = fitz.open(pdf_path)
        self.current_page = 0
        self.total_pages = len(self.doc)
        self.zoom = 1.0
        self.blank_mode = None  # None, 'black', or 'white'
        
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
        pygame.display.set_caption(f"PDF Presenter - {os.path.basename(pdf_path)}")
        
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
        """Render a PDF page to a pygame surface"""
        if page_num in self.page_cache:
            return self.page_cache[page_num]
        
        page = self.doc[page_num]
        
        # Calculate zoom to fit screen
        page_rect = page.rect
        page_width = page_rect.width
        page_height = page_rect.height
        
        # Calculate scale to fit screen while maintaining aspect ratio
        scale_x = self.screen_width / page_width
        scale_y = self.screen_height / page_height
        scale = min(scale_x, scale_y) * self.zoom
        
        # Render page to pixmap
        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        
        # Convert to pygame surface
        img_data = pix.samples
        img = pygame.image.frombuffer(img_data, (pix.width, pix.height), "RGB")
        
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
        self.doc.close()
        pygame.quit()


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 pdf_presenter.py <pdf_file>")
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
    
    pdf_path = sys.argv[1]
    
    if not os.path.exists(pdf_path):
        print(f"Error: File not found: {pdf_path}")
        sys.exit(1)
    
    try:
        presenter = PDFPresenter(pdf_path)
        presenter.run()
    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
