"""
TOC Generator with Clickable Links using ReportLab
Creates a proper TOC page with clickable page numbers
"""

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_RIGHT
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle
from reportlab.lib import colors
from reportlab.pdfgen import canvas
from typing import List, Tuple
import PyPDF2
from pathlib import Path


class TOCGenerator:
    def __init__(self, toc_entries: List[Tuple], output_pdf: str):
        """
        Initialize TOC Generator
        
        Args:
            toc_entries: List of (title, page_num, level, bookmark) tuples
            output_pdf: Path for output PDF with clickable TOC
        """
        self.toc_entries = toc_entries
        self.output_pdf = Path(output_pdf)
        self.temp_toc_pdf = self.output_pdf.parent / "temp_toc.pdf"
        self.toc_pages_count = 1  # Will be calculated
        
    def calculate_toc_pages(self):
        """Calculate how many pages the TOC will need"""
        lines_per_page = 35  # Conservative estimate (page height ~750 / line height 18)
        total_lines = len(self.toc_entries)
        self.toc_pages_count = max(1, (total_lines + lines_per_page - 1) // lines_per_page)
        return self.toc_pages_count
    
    def adjust_page_numbers(self):
        """Adjust page numbers if TOC spans multiple pages"""
        pages_needed = self.calculate_toc_pages()
        
        if pages_needed > 1:
            # TOC currently occupies 1 page (index 2)
            # If it needs more, all subsequent pages shift
            adjustment = pages_needed - 1
            
            print(f"  TOC needs {pages_needed} pages, adjusting page numbers by +{adjustment}")
            
            # Adjust all page numbers in TOC entries
            self.toc_entries = [
                (title, page_num + adjustment, level, bookmark)
                for title, page_num, level, bookmark in self.toc_entries
            ]
        
        return self.toc_entries
        
    def generate_toc_page(self):
        """Generate a TOC page with clickable page numbers"""
        print("Generating clickable TOC page with ReportLab...")
        
        # First, adjust page numbers if TOC spans multiple pages
        self.adjust_page_numbers()
        
        from reportlab.pdfgen import canvas as pdf_canvas
        
        # Create PDF
        c = pdf_canvas.Canvas(str(self.temp_toc_pdf), pagesize=A4)
        width, height = A4
        
        # Set up fonts
        c.setFont("Helvetica-Bold", 24)
        c.drawString(72, height - 100, "Contents")
        
        # Starting position for TOC entries
        y_position = height - 150
        page_num_counter = 1
        
        # Draw each TOC entry
        for title, page_num, level, bookmark in self.toc_entries:
            # Check if we need a new page
            if y_position < 100:
                c.showPage()
                page_num_counter += 1
                y_position = height - 100
                
                # Add "Contents (continued)" on new page
                c.setFont("Helvetica-Bold", 24)
                c.drawString(72, height - 50, "Contents (continued)")
                y_position = height - 100
            
            # Indent based on level
            x_indent = 72 + (30 if level == 2 else 0)
            
            # Draw title
            c.setFont("Helvetica", 11 if level == 1 else 10)
            c.drawString(x_indent, y_position, title)
            
            # Calculate positions for dots and page number
            title_width = c.stringWidth(title, "Helvetica", 11 if level == 1 else 10)
            dots_start_x = x_indent + title_width + 5
            page_text = str(page_num)
            c.setFont("Helvetica-Bold", 11 if level == 1 else 10)
            page_number_width = c.stringWidth(page_text, "Helvetica-Bold", 11 if level == 1 else 10)
            page_x = width - 72
            
            # Calculate space for dots
            available_space = page_x - dots_start_x - 5
            dot_width = c.stringWidth(".", "Helvetica", 11 if level == 1 else 10)
            num_dots = int(available_space / dot_width)
            
            # Draw dots
            c.setFont("Helvetica", 11 if level == 1 else 10)
            dots_string = "." * num_dots
            c.drawString(dots_start_x, y_position, dots_string)
            
            # Draw page number
            c.setFont("Helvetica-Bold", 11 if level == 1 else 10)
            c.drawString(page_x, y_position, page_text)
            
            y_position -= 18
        
        # Save
        c.save()
        print(f"  TOC generated: {page_num_counter} page(s) in {self.temp_toc_pdf}")
        print(f"  Clickable links will be added during merge")
        
        return self.temp_toc_pdf
    
    def replace_toc_in_pdf(self, base_pdf: Path, output_pdf: Path):
        """
        Replace the TOC page(s) in the base PDF with the new one(s)
        AND add clickable links to page numbers
        
        Args:
            base_pdf: Path to the PDF with merged content
            output_pdf: Path for final output PDF
        """
        print(f"Replacing TOC page(s) and adding clickable links...")
        
        try:
            from PyPDF2.generic import (
                DictionaryObject, ArrayObject, FloatObject, 
                NameObject, NumberObject
            )
            
            # Read both PDFs with proper file handling
            toc_file = open(self.temp_toc_pdf, 'rb')
            base_file = open(base_pdf, 'rb')
            
            try:
                toc_pdf = PyPDF2.PdfReader(toc_file)
                base_pdf_reader = PyPDF2.PdfReader(base_file)
                pdf_writer = PyPDF2.PdfWriter()
                
                # Get all TOC pages
                toc_pages = [toc_pdf.pages[i] for i in range(len(toc_pdf.pages))]
                num_toc_pages = len(toc_pages)
                
                print(f"  TOC has {num_toc_pages} page(s)")
                
                # Copy all pages, replacing TOC page(s) (starting at page 3, index 2)
                toc_start_index = 2  # After cover and issue sheet
                
                base_page_idx = 0
                for i in range(len(base_pdf_reader.pages) + num_toc_pages - 1):
                    if i >= toc_start_index and i < toc_start_index + num_toc_pages:
                        # Insert TOC pages
                        toc_page_offset = i - toc_start_index
                        pdf_writer.add_page(toc_pages[toc_page_offset])
                        print(f"  Added TOC page {toc_page_offset + 1} at position {i+1}")
                        
                        # Skip original TOC page only once
                        if toc_page_offset == 0:
                            base_page_idx += 1
                    else:
                        # Add pages from base PDF
                        if base_page_idx < len(base_pdf_reader.pages):
                            pdf_writer.add_page(base_pdf_reader.pages[base_page_idx])
                            base_page_idx += 1
                
                # Add clickable annotations to all TOC pages
                print("  Adding clickable links to page numbers...")
                for toc_page_idx in range(toc_start_index, toc_start_index + num_toc_pages):
                    entries_on_this_page = self._get_entries_for_page(toc_page_idx - toc_start_index, num_toc_pages)
                    self._add_click_annotations_to_page(pdf_writer, toc_page_idx, entries_on_this_page)
                
                # Write final PDF
                with open(output_pdf, 'wb') as output_file:
                    pdf_writer.write(output_file)
                
                print(f"  Final PDF with clickable TOC: {output_pdf}")
                
            finally:
                # Close file handles
                toc_file.close()
                base_file.close()
            
            # Cleanup temp file
            if self.temp_toc_pdf.exists():
                self.temp_toc_pdf.unlink()
            
            return True
            
        except Exception as e:
            print(f"  Error replacing TOC: {e}")
            import traceback
            traceback.print_exc()
            return False
    
    def _get_entries_for_page(self, page_index, total_pages):
        """Determine which TOC entries are on which page"""
        entries_per_page = 35  # Should match the calculation in generate_toc_page
        start_idx = page_index * entries_per_page
        end_idx = min(start_idx + entries_per_page, len(self.toc_entries))
        return self.toc_entries[start_idx:end_idx]
    
    def _add_click_annotations_to_page(self, pdf_writer, toc_page_index, entries):
        """Add clickable annotations to a specific TOC page"""
        try:
            from PyPDF2.generic import (
                DictionaryObject, ArrayObject, FloatObject,
                NameObject, NumberObject
            )
            
            toc_page = pdf_writer.pages[toc_page_index]
            
            # Get page dimensions (A4)
            page_height = 842
            page_width = 595
            
            # Starting position
            y_position = page_height - 150
            
            # Create annotations array if needed
            if '/Annots' not in toc_page:
                toc_page[NameObject('/Annots')] = ArrayObject()
            
            for title, target_page, level, bookmark in entries:
                target_page_idx = target_page - 1
                
                if target_page_idx < 0 or target_page_idx >= len(pdf_writer.pages):
                    y_position -= 18
                    continue
                
                # Get reference to the target page
                target_page_obj = pdf_writer.pages[target_page_idx]
                
                # Indent based on level
                x_indent = 72 + (30 if level == 2 else 0)
                
                # Create clickable rectangle covering the entire line
                link_dict = DictionaryObject()
                link_dict.update({
                    NameObject('/Type'): NameObject('/Annot'),
                    NameObject('/Subtype'): NameObject('/Link'),
                    NameObject('/Rect'): ArrayObject([
                        FloatObject(x_indent),
                        FloatObject(y_position - 2),
                        FloatObject(page_width - 60),
                        FloatObject(y_position + 12)
                    ]),
                    NameObject('/Border'): ArrayObject([
                        NumberObject(0), NumberObject(0), NumberObject(0)
                    ]),
                    NameObject('/Dest'): ArrayObject([
                        target_page_obj.indirect_reference,
                        NameObject('/Fit')
                    ])
                })
                
                # Add the annotation
                annot_ref = pdf_writer._add_object(link_dict)
                toc_page[NameObject('/Annots')].append(annot_ref)
                y_position -= 18
            
        except Exception as e:
            print(f"  Warning: Could not add clickable links to page {toc_page_index}: {e}")
    
    def _add_click_annotations_v2(self, pdf_writer, toc_page_index):
        """Add clickable link annotations to the TOC page - full line is clickable"""
        try:
            from PyPDF2.generic import (
                DictionaryObject, ArrayObject, FloatObject,
                NameObject, NumberObject, IndirectObject
            )
            
            toc_page = pdf_writer.pages[toc_page_index]
            
            # Get page dimensions (A4)
            page_height = 842  # A4 height in points
            page_width = 595   # A4 width in points
            
            # Starting position (matching where we drew text)
            y_position = page_height - 150
            
            # Create annotations array if needed
            if '/Annots' not in toc_page:
                toc_page[NameObject('/Annots')] = ArrayObject()
            
            annots_added = 0
            
            for title, target_page, level, bookmark in self.toc_entries:
                target_page_idx = target_page - 1
                
                if target_page_idx < 0 or target_page_idx >= len(pdf_writer.pages):
                    y_position -= 18
                    continue
                
                # Get reference to the target page
                target_page_obj = pdf_writer.pages[target_page_idx]
                
                # Indent based on level
                x_indent = 72 + (30 if level == 2 else 0)
                
                # Create clickable rectangle covering THE ENTIRE LINE
                link_dict = DictionaryObject()
                link_dict.update({
                    NameObject('/Type'): NameObject('/Annot'),
                    NameObject('/Subtype'): NameObject('/Link'),
                    NameObject('/Rect'): ArrayObject([
                        FloatObject(x_indent),           # Start from title
                        FloatObject(y_position - 2),     # Bottom
                        FloatObject(page_width - 60),    # End at page number
                        FloatObject(y_position + 12)     # Top
                    ]),
                    NameObject('/Border'): ArrayObject([
                        NumberObject(0), NumberObject(0), NumberObject(0)
                    ]),
                    # Link destination: go to target page
                    NameObject('/Dest'): ArrayObject([
                        target_page_obj.indirect_reference,
                        NameObject('/Fit')  # Fit page in window
                    ])
                })
                
                # Add the annotation
                annot_ref = pdf_writer._add_object(link_dict)
                toc_page[NameObject('/Annots')].append(annot_ref)
                annots_added += 1
                y_position -= 18
            
            print(f"  Added {annots_added} clickable full-line links")
            
        except Exception as e:
            print(f"  Warning: Could not add clickable links: {e}")
            import traceback
            traceback.print_exc()
    
    def _add_click_annotations(self, toc_page, pdf_writer):
        """Add clickable link annotations to the TOC page"""
        try:
            from PyPDF2.generic import (
                DictionaryObject, ArrayObject, FloatObject,
                NameObject, NumberObject
            )
            
            # Get page dimensions (A4)
            page_height = 842  # A4 height in points
            page_width = 595   # A4 width in points
            
            # Starting position (matching where we drew text)
            y_position = page_height - 150
            
            # Create annotations array if needed
            if '/Annots' not in toc_page:
                toc_page[NameObject('/Annots')] = ArrayObject()
            
            for title, target_page, level, bookmark in self.toc_entries:
                target_page_idx = target_page - 1
                
                if target_page_idx < 0 or target_page_idx >= len(pdf_writer.pages):
                    y_position -= 18
                    continue
                
                # Create clickable rectangle over the page number area
                link_dict = DictionaryObject()
                link_dict.update({
                    NameObject('/Type'): NameObject('/Annot'),
                    NameObject('/Subtype'): NameObject('/Link'),
                    NameObject('/Rect'): ArrayObject([
                        FloatObject(page_width - 100),  # Right side
                        FloatObject(y_position - 2),
                        FloatObject(page_width - 50),
                        FloatObject(y_position + 12)
                    ]),
                    NameObject('/Border'): ArrayObject([
                        NumberObject(0), NumberObject(0), NumberObject(0)
                    ]),
                    NameObject('/Dest'): ArrayObject([
                        pdf_writer.pages[target_page_idx].indirect_reference,
                        NameObject('/XYZ'),
                        NumberObject(0),
                        NumberObject(page_height),
                        NumberObject(0)
                    ])
                })
                
                toc_page[NameObject('/Annots')].append(pdf_writer._add_object(link_dict))
                y_position -= 18
            
            print(f"  Added {len(self.toc_entries)} clickable links to TOC")
            
        except Exception as e:
            print(f"  Warning: Could not add clickable links: {e}")


# Example usage
if __name__ == "__main__":
    # Example TOC structure
    toc_entries = [
        ("1. Introduction", 4, 1, "intro"),
        ("2. Technical Data", 8, 1, "tech"),
        ("2.1. J&E Hall Condenser", 10, 2, "tech_1"),
        ("2.2. Kelvion Evaporator", 14, 2, "tech_2"),
    ]
    
    generator = TOCGenerator(
        toc_entries=toc_entries,
        output_pdf="test_output.pdf"
    )
    
    toc_pdf = generator.generate_toc_page()
    print(f"Generated TOC: {toc_pdf}")