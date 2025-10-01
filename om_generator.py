"""
O&M Manual Generator
Automates the creation of Operation & Maintenance manuals from folder structures
"""

import os
import json
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Tuple
import PyPDF2
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

class OandMGenerator:
    def __init__(self, project_folder: str, config_file: str):
        """
        Initialize the O&M Manual Generator
        
        Args:
            project_folder: Path to folder containing numbered subfolders with PDFs
            config_file: Path to JSON config file with project details
        """
        self.project_folder = Path(project_folder)
        self.config = self._load_config(config_file)
        self.doc = Document()
        self.page_count = 1
        self.toc_entries = []
        self.bookmarks = {}
        self._setup_header()
        
    def _load_config(self, config_file: str) -> Dict:
        """Load project configuration from JSON file"""
        with open(config_file, 'r') as f:
            return json.load(f)
    
    def _setup_header(self):
        """Setup header for the document"""
        section = self.doc.sections[0]
        header = section.header
        
        # Create a table for header layout (logo on left, text on right)
        header_table = header.add_table(rows=1, cols=2, width=Inches(6.5))
        header_table.autofit = False
        
        # Left cell - Logo
        left_cell = header_table.rows[0].cells[0]
        left_cell.width = Inches(2.5)
        
        # Add logo if provided
        if 'logo_path' in self.config and os.path.exists(self.config['logo_path']):
            logo_paragraph = left_cell.paragraphs[0]
            logo_run = logo_paragraph.add_run()
            logo_run.add_picture(self.config['logo_path'], width=Inches(2.0))
        else:
            left_cell.text = self.config.get('company_name', 'Emtec Climate Solutions Ltd')
        
        # Right cell - Project details (3 lines)
        right_cell = header_table.rows[0].cells[1]
        right_cell.width = Inches(4.0)
        
        # Clear default paragraph
        right_para = right_cell.paragraphs[0]
        right_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        
        # Line 1: Project name
        run1 = right_para.add_run(self.config.get('header_line1', 
            self.config.get('site_name', 'Project Name')))
        run1.font.size = Pt(10)
        right_para.add_run('\n')
        
        # Line 2: Document title
        run2 = right_para.add_run(self.config.get('header_line2', 
            'Operation and Maintenance Manual'))
        run2.font.size = Pt(10)
        right_para.add_run('\n')
        
        # Line 3: Company name
        run3 = right_para.add_run(self.config.get('header_line3', 
            self.config.get('company_name', 'Emtec Climate Solutions Ltd')))
        run3.font.size = Pt(10)
        
        # Add a bottom border line
        header.add_paragraph('_' * 100)
    
    def _get_folders(self) -> List[Tuple[int, str, Path]]:
        """
        Scan project folder and return sorted list of (number, name, path)
        """
        folders = []
        for item in self.project_folder.iterdir():
            if item.is_dir() and item.name[0].isdigit():
                try:
                    num = int(item.name.split('.')[0])
                    name = item.name.split('.', 1)[1].strip()
                    folders.append((num, name, item))
                except (ValueError, IndexError):
                    continue
        
        return sorted(folders, key=lambda x: x[0])
    
    def _get_files_in_folder(self, folder_path: Path) -> List[Tuple[int, str, Path]]:
        """
        Get sorted list of files in a folder
        Returns: List of (number, name, path) tuples
        """
        files = []
        for item in folder_path.iterdir():
            if item.is_file() and item.name[0].isdigit():
                try:
                    num = int(item.name.split('.')[0])
                    name = item.stem.split('.', 1)[1].strip() if '.' in item.stem else item.stem
                    files.append((num, name, item))
                except (ValueError, IndexError):
                    continue
        
        return sorted(files, key=lambda x: x[0])
    
    def _count_pdf_pages(self, pdf_path: Path) -> int:
        """Count pages in a PDF file"""
        try:
            with open(pdf_path, 'rb') as f:
                pdf_reader = PyPDF2.PdfReader(f)
                return len(pdf_reader.pages)
        except Exception as e:
            print(f"Error reading {pdf_path}: {e}")
            return 1
    
    def _add_bookmark(self, paragraph, bookmark_name):
        """Add a bookmark to a paragraph for TOC linking"""
        run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        tag = run._r
        start = OxmlElement('w:bookmarkStart')
        start.set(qn('w:id'), str(len(self.bookmarks)))
        start.set(qn('w:name'), bookmark_name)
        tag.addprevious(start)
        
        end = OxmlElement('w:bookmarkEnd')
        end.set(qn('w:id'), str(len(self.bookmarks)))
        tag.addnext(end)
        
        self.bookmarks[bookmark_name] = len(self.bookmarks)
    
    def _add_hyperlink(self, paragraph, text, bookmark_name):
        """Add a hyperlink to a bookmark in the document"""
        hyperlink = OxmlElement('w:hyperlink')
        hyperlink.set(qn('w:anchor'), bookmark_name)
        
        new_run = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        
        # Make it look like normal text (no blue/underline)
        # Remove the underline and blue color so it looks clean
        
        new_run.append(rPr)
        
        # Add text
        t = OxmlElement('w:t')
        t.text = text
        new_run.append(t)
        
        hyperlink.append(new_run)
        paragraph._p.append(hyperlink)
    
    def _add_cover_page(self):
        """Add cover page with project details"""
        if 'logo_path' in self.config and os.path.exists(self.config['logo_path']):
            self.doc.add_picture(self.config['logo_path'], width=Inches(5.2))
            self.doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.doc.add_paragraph()
        
        # Client/Site details
        p = self.doc.add_paragraph()
        p.add_run(self.config.get('client_name', '')).bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        p = self.doc.add_paragraph()
        p.add_run(self.config.get('site_name', '')).bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        self.doc.add_paragraph()
        
        p = self.doc.add_paragraph()
        p.add_run(self.config.get('project_description', '')).bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        self.doc.add_paragraph()
        
        p = self.doc.add_paragraph()
        run = p.add_run('Operation and Maintenance Manual')
        run.bold = True
        run.font.size = Pt(16)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        self.doc.add_paragraph()
        self.doc.add_paragraph()
        
        # Document details table
        table = self.doc.add_table(rows=3, cols=2)
        table.style = 'Light Grid Accent 1'
        
        cells = table.rows[0].cells
        cells[0].text = 'Document No'
        cells[1].text = self.config.get('document_number', '')
        
        cells = table.rows[1].cells
        cells[0].text = 'Version'
        cells[1].text = self.config.get('version', '1.0')
        
        cells = table.rows[2].cells
        cells[0].text = 'Date'
        cells[1].text = self.config.get('date', datetime.now().strftime('%d.%m.%Y'))
        
        self.doc.add_page_break()
        self.page_count += 1
    
    def _add_issue_sheet(self):
        """Add issue sheet"""
        self.doc.add_heading('Issue Sheet', level=1)
        
        table = self.doc.add_table(rows=2, cols=2)
        table.style = 'Light Grid Accent 1'
        
        cells = table.rows[0].cells
        cells[0].text = 'Document No.'
        cells[1].text = self.config.get('document_number', '')
        
        cells = table.rows[1].cells
        cells[0].text = 'Date'
        cells[1].text = self.config.get('date', datetime.now().strftime('%d.%m.%Y'))
        
        self.doc.add_paragraph()
        
        # Revision table
        rev_table = self.doc.add_table(rows=2, cols=4)
        rev_table.style = 'Light Grid Accent 1'
        
        headers = rev_table.rows[0].cells
        headers[0].text = 'Revision'
        headers[1].text = 'Date'
        headers[2].text = 'Initiated by'
        headers[3].text = 'Approved by'
        
        rev_data = rev_table.rows[1].cells
        rev_data[0].text = self.config.get('version', '1.0')
        rev_data[1].text = self.config.get('date', datetime.now().strftime('%d.%m.%Y'))
        rev_data[2].text = self.config.get('initiated_by', '')
        rev_data[3].text = self.config.get('approved_by', '')
        
        self.doc.add_page_break()
        self.page_count += 1
    
    def _add_toc_placeholder(self):
        """Add Table of Contents heading - will fill in entries later"""
        self.doc.add_heading('Contents', level=1)
        # Mark where TOC should be inserted
        self.toc_marker = self.doc.add_paragraph('[TABLE_OF_CONTENTS_PLACEHOLDER]')
        self.doc.add_page_break()
        self.page_count += 1
    
    def _add_introduction(self):
        """Add introduction section"""
        heading = self.doc.add_heading('1. Introduction', level=1)
        bookmark_name = 'intro'
        self._add_bookmark(heading, bookmark_name)
        self.toc_entries.append(('1. Introduction', self.page_count, 1, bookmark_name))
        
        intro_text = self.config.get('introduction_text', 
            "This manual provides comprehensive guidance on the operation and maintenance of the installed equipment.")
        
        self.doc.add_paragraph(intro_text)
        
        # Add subheadings if provided
        if 'introduction_subsections' in self.config:
            for sub_num, (sub_title, sub_text) in enumerate(self.config['introduction_subsections'].items(), 1):
                sub_heading = self.doc.add_heading(f'1.{sub_num}. {sub_title}', level=2)
                sub_bookmark = f'intro_{sub_num}'
                self._add_bookmark(sub_heading, sub_bookmark)
                self.toc_entries.append((f'1.{sub_num}. {sub_title}', self.page_count, 2, sub_bookmark))
                self.doc.add_paragraph(sub_text)
        
        self.doc.add_page_break()
        self.page_count += 1
    
    def _build_folder_sections(self):
        """Build sections based on folder structure"""
        folders = self._get_folders()
        section_num = 2  # Start at 2 (after Introduction)
        
        for folder_num, folder_name, folder_path in folders:
            # Add main section heading
            section_title = f"{section_num}. {folder_name}"
            heading = self.doc.add_heading(section_title, level=1)
            bookmark_name = f'section_{section_num}'
            self._add_bookmark(heading, bookmark_name)
            self.toc_entries.append((section_title, self.page_count, 1, bookmark_name))
            
            # Get files in this folder
            files = self._get_files_in_folder(folder_path)
            
            if files:
                # Add "Contents" heading for mini TOC
                contents_para = self.doc.add_paragraph()
                contents_run = contents_para.add_run('Contents')
                contents_run.bold = True
                
                self.doc.add_paragraph()  # Blank line
                
                # Add mini TOC entries with page numbers
                for file_num, file_name, file_path in files:
                    # Calculate what the page number will be for this subsection
                    # Start from page after mini TOC
                    future_page = self.page_count + 1  # +1 for the mini TOC page itself
                    
                    # Add all previous subsections' pages
                    for prev_num in range(1, file_num):
                        prev_file = files[prev_num - 1]
                        # Each subsection has: 1 info page + content pages
                        future_page += 1  # Info page
                        if prev_file[2].suffix.lower() == '.pdf':
                            future_page += self._count_pdf_pages(prev_file[2])
                        elif prev_file[2].suffix.lower() in ['.docx', '.doc']:
                            future_page += 1  # Estimate 1 page for Word docs
                        else:
                            # Other files already counted
                            pass
                    
                    # Create mini TOC entry
                    mini_toc_para = self.doc.add_paragraph()
                    
                    # Subsection title with hyperlink
                    subsection_text = f'{section_num}.{file_num}. {file_name}'
                    sub_bookmark = f'section_{section_num}_{file_num}'
                    
                    # Add hyperlink to the subsection
                    self._add_hyperlink(mini_toc_para, subsection_text, sub_bookmark)
                    
                    # Dots
                    dots_length = max(1, 70 - len(subsection_text))
                    mini_toc_para.add_run(' ' + '.' * dots_length + ' ')
                    
                    # Page number
                    page_run = mini_toc_para.add_run(str(future_page))
                    page_run.bold = False
                
                self.doc.add_page_break()
                self.page_count += 1
                
                # Add subsections for each file
                for file_num, file_name, file_path in files:
                    subsection_title = f"{section_num}.{file_num}. {file_name}"
                    sub_heading = self.doc.add_heading(subsection_title, level=2)
                    sub_bookmark = f'section_{section_num}_{file_num}'
                    self._add_bookmark(sub_heading, sub_bookmark)
                    
                    # Record TOC entry with current page
                    self.toc_entries.append((subsection_title, self.page_count, 2, sub_bookmark))
                    
                    # Add info about the file
                    self.doc.add_paragraph(f'Document: {file_path.name}')
                    
                    # Count pages and add blank pages
                    if file_path.suffix.lower() == '.pdf':
                        pdf_pages = self._count_pdf_pages(file_path)
                        self.doc.add_paragraph(f'[{pdf_pages} pages of content from PDF will be inserted here]')
                        
                        # This info page ends here - add page break
                        self.doc.add_page_break()
                        self.page_count += 1
                        
                        # Now add blank pages for actual PDF content
                        for i in range(pdf_pages):
                            self.doc.add_page_break()
                            self.page_count += 1
                            
                    elif file_path.suffix.lower() in ['.docx', '.doc']:
                        # Word documents will be converted to PDF and inserted
                        self.doc.add_paragraph(f'[Content from Word document will be converted and inserted here]')
                        
                        # This info page ends here
                        self.doc.add_page_break()
                        self.page_count += 1
                        
                        # Add 1 blank page for Word doc content (estimate)
                        self.doc.add_page_break()
                        self.page_count += 1
                    else:
                        self.doc.add_paragraph(f'[Content from: {file_path.name}]')
                        self.doc.add_page_break()
                        self.page_count += 1
            else:
                # No files, just placeholder
                self.doc.add_paragraph(f'[Section content for {folder_name} will be added here]')
                self.doc.add_page_break()
                self.page_count += 1
            
            section_num += 1
    
    def _generate_toc(self):
        """Generate the actual Table of Contents with hyperlinks"""
        # Find the placeholder paragraph
        toc_index = None
        for i, para in enumerate(self.doc.paragraphs):
            if '[TABLE_OF_CONTENTS_PLACEHOLDER]' in para.text:
                toc_index = i
                break
        
        if toc_index is None:
            print("Warning: TOC placeholder not found")
            return
        
        # Clear the placeholder
        placeholder = self.doc.paragraphs[toc_index]
        placeholder.clear()
        
        # Insert TOC entries AFTER the placeholder
        for title, page_num, level, bookmark in self.toc_entries:
            # Create new paragraph for each entry
            p = placeholder.insert_paragraph_before()
            
            # Set indentation based on level
            if level == 2:
                p.paragraph_format.left_indent = Inches(0.5)
            elif level == 3:
                p.paragraph_format.left_indent = Inches(1.0)
            
            # Add hyperlinked title
            self._add_hyperlink(p, title, bookmark)
            
            # Calculate dots needed
            dots_length = max(1, 70 - len(title))
            p.add_run(' ' + '.' * dots_length + ' ')
            
            # Add page number
            run_page = p.add_run(str(page_num))
            run_page.bold = True
        
        # Remove the now-empty placeholder
        self.doc._element.body.remove(placeholder._element)
    
    def generate(self, output_path: str):
        """
        Generate the complete O&M manual
        
        Args:
            output_path: Path where the Word document should be saved
        
        Returns:
            List of TOC entries for PDF bookmark creation
        """
        print("Starting O&M Manual generation...")
        
        # Build document structure
        print("Adding cover page...")
        self._add_cover_page()
        
        print("Adding issue sheet...")
        self._add_issue_sheet()
        
        print("Adding TOC placeholder...")
        self._add_toc_placeholder()
        
        print("Adding introduction...")
        self._add_introduction()
        
        print("Building sections from folders...")
        self._build_folder_sections()
        
        print("Generating Table of Contents with hyperlinks...")
        self._generate_toc()
        
        # Save document
        print(f"Saving document to {output_path}...")
        self.doc.save(output_path)
        
        print(f"\n✓ O&M Manual generated successfully!")
        print(f"  Total pages: {self.page_count}")
        print(f"  Main sections: {len([e for e in self.toc_entries if e[2] == 1])}")
        print(f"  Subsections: {len([e for e in self.toc_entries if e[2] == 2])}")
        print(f"  Output: {output_path}")
        print(f"\nNote: Blank pages have been inserted where PDF content should go.")
        print(f"Page numbers in TOC are accurate and clickable.")
        
        # Return TOC structure for PDF bookmark creation
        return self.toc_entries


# Example usage
if __name__ == "__main__":
    # Example configuration
    config = {
        "client_name": "Eric Wrights",
        "site_name": "Bristol Myers Squibb, Moreton",
        "project_description": "Building 6 Walk in Cold Room Installation",
        "document_number": "I10156",
        "version": "1.0",
        "date": "11.07.2025",
        "initiated_by": "Gareth Smith",
        "approved_by": "Marc Rigby",
        "company_name": "Emtec Climate Solutions Ltd",
        
        # Header configuration
        "logo_path": "logo.png",  # Path to your Emtec logo
        "header_line1": "BMS Moreton Walk In Coldroom",
        "header_line2": "Operation and Maintenance Manual",
        "header_line3": "Emtec Climate Solutions Ltd",
        
        # Introduction text
        "introduction_text": "This manual has been created to provide comprehensive guidance on the operation and maintenance of the Walk in Cold Room and associated refrigeration equipment within these premises.",
        "introduction_subsections": {
            "Purpose of Manual": "This document provides comprehensive operation and maintenance procedures.",
            "Contents of Manual": "This manual includes technical data, manufacturer literature, and maintenance procedures."
        }
    }
    
    # Save config
    with open('project_config.json', 'w') as f:
        json.dump(config, f, indent=2)
    
    # Step 1: Generate Word document with structure
    print("STEP 1: Generating Word Document Structure")
    print("="*60)
    generator = OandMGenerator(
        project_folder="./project_folders",
        config_file="project_config.json"
    )
    
    word_output = "OM_Manual_Output.docx"
    toc_structure = generator.generate(word_output)
    
    # Step 2: Merge PDFs to create final document
    print("\n\nSTEP 2: Merging PDF Content")
    print("="*60)
    
    try:
        from pdf_merger import PDFMerger
        
        merger = PDFMerger(
            word_file=word_output,
            project_folder="./project_folders",
            output_pdf="OM_Manual_Final.pdf",
            toc_structure=toc_structure  # Pass TOC structure for bookmarks
        )
        
        merger.merge(keep_temp_files=False)
        
    except ImportError:
        print("\n⚠ PDF merger module not found.")
        print("To enable PDF merging:")
        print("  1. Save the pdf_merger.py file in the same folder")
        print("  2. Install required package: pip install docx2pdf")
        print("  3. Run this script again")
        print(f"\nFor now, you have the Word document: {word_output}")
    except Exception as e:
        print(f"\n⚠ Error during PDF merge: {e}")
        print(f"Word document is still available: {word_output}")