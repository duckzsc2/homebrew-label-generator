#!/usr/bin/env python3
"""
Homebrew Label Word Generator

Generates a printable Word document with beer bottle labels.
Each label contains: beer name, yeast name, alcohol percentage, and bottling date.
"""

import argparse
import sys
from datetime import datetime
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def parse_arguments():
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description='Generate a Word document with beer bottle labels for printing.'
    )
    parser.add_argument('beer_name', help='Name of the beer')
    parser.add_argument('yeast', help='Name of the yeast used')
    parser.add_argument('abv', help='Alcohol percentage (e.g., "6.5%")')
    parser.add_argument('bottling_date', help='Date bottled (YYYY-MM-DD or any date format)')
    parser.add_argument('num_labels', type=int, help='Number of labels required')
    
    return parser.parse_args()


def validate_inputs(args):
    """Validate command-line inputs."""
    if args.num_labels < 1:
        print("Error: Number of labels must be at least 1.", file=sys.stderr)
        sys.exit(1)
    
    if not args.beer_name.strip():
        print("Error: Beer name cannot be empty.", file=sys.stderr)
        sys.exit(1)
    
    if not args.yeast.strip():
        print("Error: Yeast name cannot be empty.", file=sys.stderr)
        sys.exit(1)


def set_cell_border(cell, **kwargs):
    """Set border for a table cell."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    
    for border_name, border_value in kwargs.items():
        tag = 'w:' + border_name
        border = OxmlElement(tag)
        for attr_name, attr_value in border_value.items():
            border.set(qn('w:' + attr_name), str(attr_value))
        tcPr.append(border)


def add_label_to_cell(cell, beer_name, yeast, abv, bottling_date):
    """Add formatted label content to a table cell."""
    # Clear existing paragraphs
    cell.text = ''
    
    # Beer name (bold, larger)
    beer_para = cell.paragraphs[0]
    beer_run = beer_para.add_run(beer_name)
    beer_run.bold = True
    beer_run.font.size = Pt(14)
    beer_run.font.name = 'Arial'
    beer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Add line break
    cell.add_paragraph()
    
    # Yeast
    yeast_para = cell.add_paragraph()
    yeast_run = yeast_para.add_run(f"Yeast: {yeast}")
    yeast_run.font.size = Pt(11)
    yeast_run.font.name = 'Arial'
    yeast_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # ABV
    abv_para = cell.add_paragraph()
    abv_run = abv_para.add_run(f"ABV: {abv}")
    abv_run.font.size = Pt(11)
    abv_run.font.name = 'Arial'
    abv_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Bottling date
    date_para = cell.add_paragraph()
    date_run = date_para.add_run(f"Bottled: {bottling_date}")
    date_run.font.size = Pt(11)
    date_run.font.name = 'Arial'
    date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Set borders
    set_cell_border(
        cell,
        top={'val': 'single', 'sz': '4', 'space': '0', 'color': '000000'},
        bottom={'val': 'single', 'sz': '4', 'space': '0', 'color': '000000'},
        left={'val': 'single', 'sz': '4', 'space': '0', 'color': '000000'},
        right={'val': 'single', 'sz': '4', 'space': '0', 'color': '000000'}
    )


def generate_word(beer_name, yeast, abv, bottling_date, num_labels):
    """Generate Word document with formatted labels."""
    doc = Document()
    
    # Set page margins for better printing
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
    
    # Calculate number of rows needed (2 columns per row)
    labels_per_row = 2
    num_rows = (num_labels + labels_per_row - 1) // labels_per_row  # Ceiling division
    
    # Create table with appropriate number of rows and 2 columns
    table = doc.add_table(rows=num_rows, cols=labels_per_row)
    table.style = 'Table Grid'
    
    # Set column widths (approximately 3.5 inches each)
    for col in table.columns:
        for cell in col.cells:
            cell.width = Inches(3.5)
    
    # Set row heights (approximately 2 inches)
    for row in table.rows:
        row.height = Inches(2)
    
    # Fill table with labels
    label_count = 0
    for row_idx, row in enumerate(table.rows):
        for col_idx, cell in enumerate(row.cells):
            if label_count < num_labels:
                add_label_to_cell(cell, beer_name, yeast, abv, bottling_date)
                label_count += 1
            else:
                # Empty cell - remove borders for empty cells if needed
                cell.text = ''
    
    # Generate filename
    safe_beer_name = "".join(c for c in beer_name if c.isalnum() or c in (' ', '-', '_')).strip()
    safe_beer_name = safe_beer_name.replace(' ', '_')
    filename = f"beer_labels_{safe_beer_name}_{datetime.now().strftime('%Y%m%d')}.docx"
    
    doc.save(filename)
    return filename


def main():
    """Main entry point."""
    args = parse_arguments()
    validate_inputs(args)
    
    try:
        filename = generate_word(
            args.beer_name,
            args.yeast,
            args.abv,
            args.bottling_date,
            args.num_labels
        )
        print(f"Successfully generated {filename} with {args.num_labels} label(s).")
    except Exception as e:
        print(f"Error generating Word document: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()

