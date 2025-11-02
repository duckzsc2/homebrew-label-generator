#!/usr/bin/env python3
"""
Homebrew Label Excel Generator

Generates a printable Excel file with beer bottle labels.
Each label contains: beer name, yeast name, alcohol percentage, and bottling date.
"""

import argparse
import sys
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def parse_arguments():
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description='Generate an Excel file with beer bottle labels for printing.'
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


def create_label_text(beer_name, yeast, abv, bottling_date):
    """Create formatted label text with all information."""
    return f"{beer_name}\nYeast: {yeast}\nABV: {abv}\nBottled: {bottling_date}"


def generate_excel(beer_name, yeast, abv, bottling_date, num_labels):
    """Generate Excel workbook with formatted labels."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Beer Labels"
    
    # Define formatting styles
    label_font = Font(name='Arial', size=12, bold=True)
    info_font = Font(name='Arial', size=10)
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Arrange labels in a 2-column grid
    labels_per_row = 2
    current_row = 1
    current_col = 1
    
    for i in range(num_labels):
        cell = ws.cell(row=current_row, column=current_col)
        cell.value = create_label_text(beer_name, yeast, abv, bottling_date)
        cell.font = label_font
        cell.alignment = center_alignment
        cell.border = border
        
        # Move to next position
        current_col += 1
        if current_col > labels_per_row:
            current_col = 1
            current_row += 1
    
    # Set column widths for printable labels (approximately 3.5 inches each column)
    # Assuming standard A4 paper, 2 columns with margins
    ws.column_dimensions['A'].width = 35
    ws.column_dimensions['B'].width = 35
    
    # Set row heights (approximately 2 inches)
    for row in range(1, current_row + 1):
        ws.row_dimensions[row].height = 60
    
    # Generate filename
    safe_beer_name = "".join(c for c in beer_name if c.isalnum() or c in (' ', '-', '_')).strip()
    safe_beer_name = safe_beer_name.replace(' ', '_')
    filename = f"labels_{safe_beer_name}_{datetime.now().strftime('%Y%m%d')}.xlsx"
    
    wb.save(filename)
    return filename


def main():
    """Main entry point."""
    args = parse_arguments()
    validate_inputs(args)
    
    try:
        filename = generate_excel(
            args.beer_name,
            args.yeast,
            args.abv,
            args.bottling_date,
            args.num_labels
        )
        print(f"Successfully generated {filename} with {args.num_labels} label(s).")
    except Exception as e:
        print(f"Error generating Excel file: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()

