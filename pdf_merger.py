"""
PDF Merger Module
Converts Word document to PDF and merges all source PDFs at correct locations
Preserves bookmarks for clickable TOC navigation
"""

import os
from pathlib import Path
from typing import List, Tuple, Dict
import PyPDF2
from docx2pdf import convert

class PDFMerger:
    def __init__(self, word_file: str, project_folder: str, output_pdf: str, toc_structure: List = None):
        """
        Initialize PDF Merger
        
        Args:
            word_file: Path to the generated Word document
            project_folder: Path to folder with source PDFs
            output_pdf: Path for final merged PDF output
            toc_structure: List of TOC entries for bookmark creation
        """
        self.word_file = Path(word_file)
        self.project_folder = Path(project_folder)
        self.output_pdf = Path(output_pdf)
        self.temp_base_pdf = self.word_file.with_suffix('.pdf')
        self.toc_structure = toc_structure or []
        self.bookmarks = {}
        
    def _get_folders(self) -> List[Tuple[int, str, Path]]:
        """Get sorted list of numbered folders"""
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
        """Get sorted list of numbered files in folder"""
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
    
    def _convert_word_to_pdf(self):
        """Convert the Word document to PDF"""
        print(f"Converting Word to PDF: {self.word_file} -> {self.temp_base_pdf}")
        try:
            convert(str(self.word_file), str(self.temp_base_pdf))
            print(f"✓ Conversion successful")
            return True
        except Exception as e:
            print(f"✗ Error converting to PDF: {e}")
            return False
    
    def _convert_docx_to_pdf(self, docx_path: Path) -> Path:
        """Convert a Word document to PDF for insertion"""
        pdf_path = docx_path.with_suffix('.pdf')
        temp_pdf = pdf_path.parent / f"temp_{pdf_path.name}"
        
        try:
            print(f"  Converting {docx_path.name} to PDF...")
            convert(str(docx_path), str(temp_pdf))
            return temp_pdf
        except Exception as e:
            print(f"  ✗ Error converting {docx_path.name}: {e}")
            return None
    
    def _calculate_insertion_points(self) -> List[Tuple[int, Path, bool]]:
        """
        Calculate where each file should be inserted
        Returns list of (page_number, file_path, needs_conversion) tuples
        """
        insertion_points = []
        
        # Start after cover, issue sheet, TOC, and introduction
        current_page = 4  # Approximate starting point
        
        folders = self._get_folders()
        section_num = 2  # Start at section 2
        
        for folder_num, folder_name, folder_path in folders:
            files = self._get_files_in_folder(folder_path)
            
            if files:
                # Add 1 page for the section header + mini TOC
                current_page += 1
                
                # Process each file
                for file_num, file_name, file_path in files:
                    # Subsection heading page
                    current_page += 1
                    
                    # Determine if file needs conversion
                    needs_conversion = file_path.suffix.lower() in ['.docx', '.doc']
                    
                    if file_path.suffix.lower() == '.pdf' or needs_conversion:
                        # Record insertion point
                        insertion_points.append((current_page, file_path, needs_conversion))
                        
                        # Count pages to update position
                        if file_path.suffix.lower() == '.pdf':
                            try:
                                with open(file_path, 'rb') as f:
                                    pdf_reader = PyPDF2.PdfReader(f)
                                    pdf_pages = len(pdf_reader.pages)
                                    current_page += pdf_pages
                            except Exception as e:
                                print(f"Warning: Could not read {file_path}: {e}")
                                current_page += 1
                        else:
                            # Estimate 1 page for Word docs (will be accurate after conversion)
                            current_page += 1
                    else:
                        current_page += 1
            else:
                current_page += 1
            
            section_num += 1
        
        return insertion_points
    
    def _merge_pdfs(self, insertion_points: List[Tuple[int, Path, bool]]):
        """
        Merge base PDF with source PDFs/documents at specified locations
        Also adds PDF bookmarks for clickable navigation
        """
        print(f"\nMerging {len(insertion_points)} documents...")
        
        # Track temp files for cleanup
        temp_files = []
        
        # Read the base PDF (converted Word doc)
        with open(self.temp_base_pdf, 'rb') as base_file:
            base_pdf = PyPDF2.PdfReader(base_file)
            pdf_writer = PyPDF2.PdfWriter()
            
            base_page_index = 0
            total_base_pages = len(base_pdf.pages)
            current_output_page = 0
            
            print(f"Base PDF has {total_base_pages} pages")
            
            # Sort insertion points by page number
            sorted_insertions = sorted(insertion_points, key=lambda x: x[0])
            
            for insert_page, file_path, needs_conversion in sorted_insertions:
                # Copy base pages up to insertion point (including the subsection header page)
                while base_page_index < insert_page and base_page_index < total_base_pages:
                    pdf_writer.add_page(base_pdf.pages[base_page_index])
                    current_output_page += 1
                    base_page_index += 1
                
                # Convert Word doc to PDF if needed
                source_pdf_path = file_path
                if needs_conversion:
                    converted_pdf = self._convert_docx_to_pdf(file_path)
                    if converted_pdf:
                        source_pdf_path = converted_pdf
                        temp_files.append(converted_pdf)
                    else:
                        continue
                
                # Insert the PDF content
                try:
                    with open(source_pdf_path, 'rb') as source_file:
                        source_pdf = PyPDF2.PdfReader(source_file)
                        num_source_pages = len(source_pdf.pages)
                        
                        print(f"  Inserting {file_path.name} ({num_source_pages} pages) at page {insert_page}")
                        
                        # Add all pages from source PDF
                        for page_num in range(num_source_pages):
                            pdf_writer.add_page(source_pdf.pages[page_num])
                            current_output_page += 1
                        
                        # Skip the blank placeholder pages in base PDF
                        base_page_index += num_source_pages
                        
                except Exception as e:
                    print(f"  ✗ Error inserting {file_path.name}: {e}")
            
            # Copy remaining base pages
            while base_page_index < total_base_pages:
                pdf_writer.add_page(base_pdf.pages[base_page_index])
                current_output_page += 1
                base_page_index += 1
            
            # Add bookmarks for TOC navigation
            print("\nAdding PDF bookmarks for navigation...")
            self._add_bookmarks_to_pdf(pdf_writer)
            
            # Write final merged PDF
            print(f"\nWriting final PDF to: {self.output_pdf}")
            with open(self.output_pdf, 'wb') as output_file:
                pdf_writer.write(output_file)
        
        # Cleanup temporary converted files
        for temp_file in temp_files:
            if temp_file.exists():
                temp_file.unlink()
    
    def _add_bookmarks_to_pdf(self, pdf_writer):
        """Add PDF bookmarks AND internal page links based on TOC structure"""
        if not self.toc_structure:
            print("  No TOC structure provided, skipping bookmarks")
            return
        
        parent_bookmarks = {}
        
        # Add bookmarks to navigation panel
        for title, page_num, level, bookmark_name in self.toc_structure:
            # Adjust page number to 0-based index
            page_index = page_num - 1
            
            if page_index < 0 or page_index >= len(pdf_writer.pages):
                continue
            
            try:
                if level == 1:
                    # Main section - add as top level bookmark
                    parent = pdf_writer.add_outline_item(
                        title, 
                        page_index,
                        parent=None
                    )
                    parent_bookmarks[title] = parent
                    print(f"  Added bookmark: {title} -> Page {page_num}")
                    
                elif level == 2:
                    # Subsection - add under parent
                    section_num = title.split('.')[0]
                    parent_title = None
                    
                    for key in parent_bookmarks.keys():
                        if key.startswith(f"{section_num}."):
                            parent_title = key
                            break
                    
                    if parent_title and parent_title in parent_bookmarks:
                        pdf_writer.add_outline_item(
                            title,
                            page_index,
                            parent=parent_bookmarks[parent_title]
                        )
                        print(f"    Added sub-bookmark: {title} -> Page {page_num}")
                    else:
                        pdf_writer.add_outline_item(title, page_index, parent=None)
                        
            except Exception as e:
                print(f"  Warning: Could not add bookmark for {title}: {e}")
        
        # Add clickable links to TOC page numbers
        print("\n  Adding clickable page number links in TOC...")
        self._add_toc_page_links(pdf_writer)
    
    def _add_toc_page_links(self, pdf_writer):
        """Add clickable links to page numbers in the TOC"""
        try:
            from PyPDF2.generic import (
                DictionaryObject, ArrayObject, FloatObject, 
                NameObject, NumberObject, RectangleObject
            )
            
            print("  Adding clickable page number links to TOC...")
            
            # TOC is typically on page 3 (0-indexed: page 2)
            # Adjust if your TOC is on different pages
            toc_page_indices = [2]  # Page 3 (after cover and issue sheet)
            
            for toc_page_idx in toc_page_indices:
                if toc_page_idx >= len(pdf_writer.pages):
                    continue
                
                page = pdf_writer.pages[toc_page_idx]
                
                # Get page dimensions
                page_width = float(page.mediabox.width)
                page_height = float(page.mediabox.height)
                
                # Create annotations array if it doesn't exist
                if '/Annots' not in page:
                    page[NameObject('/Annots')] = ArrayObject()
                
                # Add link for each TOC entry
                # Approximate positions - page numbers are typically on the right
                y_position = page_height - 150  # Start below header
                line_height = 20
                
                for idx, (title, target_page, level, bookmark_name) in enumerate(self.toc_structure):
                    target_page_idx = target_page - 1
                    
                    if target_page_idx < 0 or target_page_idx >= len(pdf_writer.pages):
                        continue
                    
                    # Create link annotation
                    link_dict = DictionaryObject()
                    link_dict.update({
                        NameObject('/Type'): NameObject('/Annot'),
                        NameObject('/Subtype'): NameObject('/Link'),
                        NameObject('/Rect'): ArrayObject([
                            FloatObject(page_width - 100),  # Right side for page numbers
                            FloatObject(y_position - line_height),
                            FloatObject(page_width - 20),
                            FloatObject(y_position)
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
                    
                    page[NameObject('/Annots')].append(pdf_writer._add_object(link_dict))
                    y_position -= line_height
                
                print(f"    Added {len(self.toc_structure)} clickable page links to TOC")
                
        except Exception as e:
            print(f"    Warning: Could not add TOC page links: {e}")
            print(f"    You can still navigate using page numbers manually")
    
    def merge(self, keep_temp_files: bool = False):
        """
        Main merge process
        
        Args:
            keep_temp_files: If True, keeps the intermediate PDF files
        """
        print("="*60)
        print("Starting PDF Merge Process")
        print("="*60)
        
        # Step 1: Convert Word to PDF
        if not self._convert_word_to_pdf():
            return False
        
        # Step 2: Calculate insertion points
        print("\nCalculating PDF insertion points...")
        insertion_points = self._calculate_insertion_points()
        print(f"Found {len(insertion_points)} documents to merge")
        
        # Step 3: Merge PDFs
        self._merge_pdfs(insertion_points)
        
        # Step 4: Replace TOC with clickable version
        print("\n" + "="*60)
        print("Creating clickable TOC page")
        print("="*60)
        
        try:
            from toc_generator import TOCGenerator
            
            # Create clickable TOC
            toc_gen = TOCGenerator(
                toc_entries=self.toc_structure,
                output_pdf=self.output_pdf
            )
            
            # Generate new TOC page
            toc_gen.generate_toc_page()
            
            # Replace TOC in merged PDF
            temp_merged = self.output_pdf.with_name(f"temp_{self.output_pdf.name}")
            self.output_pdf.rename(temp_merged)
            
            if toc_gen.replace_toc_in_pdf(temp_merged, self.output_pdf):
                print("✓ Clickable TOC created successfully")
                if not keep_temp_files and temp_merged.exists():
                    temp_merged.unlink()
            else:
                # If TOC replacement fails, keep the original
                temp_merged.rename(self.output_pdf)
                print("⚠ Using original TOC (replacement failed)")
                
        except ImportError:
            print("\n⚠ TOC generator module not found")
            print("  Install: pip install reportlab")
            print("  TOC will not have clickable links, but manual is complete")
        except Exception as e:
            print(f"\n⚠ Error creating clickable TOC: {e}")
            print("  TOC will not have clickable links, but manual is complete")
        
        # Step 5: Cleanup
        if not keep_temp_files:
            print("\nCleaning up temporary files...")
            if self.temp_base_pdf.exists():
                self.temp_base_pdf.unlink()
                print(f"  Removed {self.temp_base_pdf}")
        
        print("\n" + "="*60)
        print(f"✓ PDF Merge Complete!")
        print(f"  Output: {self.output_pdf}")
        print(f"  Size: {self.output_pdf.stat().st_size / (1024*1024):.2f} MB")
        print(f"  TOC: {'Clickable' if 'toc_generator' in dir() else 'Static'}")
        print("="*60)
        
        return True


# Example usage
if __name__ == "__main__":
    merger = PDFMerger(
        word_file="./output/OM_Manual_Output.docx",
        project_folder="./project_folders",
        output_pdf="./output/OM_Manual_Final.pdf"
    )
    
    merger.merge(keep_temp_files=False)