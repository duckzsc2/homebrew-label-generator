# Homebrew Label Generator

Python scripts that generate printable Excel or Word documents with simple beer bottle labels. 

## Features

- Generate printable beer bottle labels in Excel or Word format
- All label information (beer name, yeast, ABV, bottling date) in a single cell per label
- 2-column grid layout optimized for printing and cutting
- Formatted labels with borders and proper sizing
- Command-line interface for easy batch generation

## Requirements

- Python 3.6 or higher
- openpyxl library (for Excel generation)
- python-docx library (for Word generation)

## Installation

1. Clone this repository:
```bash
git clone <repository-url>
cd label-maker
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Usage

Two scripts are available:
- `generate_labels_excel.py` - Generates Excel (.xlsx) files
- `generate_labels_word.py` - Generates Word (.docx) files

Both scripts use the same command-line arguments:

```bash
python generate_labels_excel.py <beer_name> <yeast> <abv> <bottling_date> <num_labels>
python generate_labels_word.py <beer_name> <yeast> <abv> <bottling_date> <num_labels>
```

### Arguments

1. **beer_name** - Name of the beer (e.g., "IPA", "Stout")
2. **yeast** - Name of the yeast used (e.g., "US-05", "Wyeast 1056")
3. **abv** - Alcohol percentage (e.g., "6.5%")
4. **bottling_date** - Date the beer was bottled (e.g., "2024-01-15")
5. **num_labels** - Number of labels to generate (must be a positive integer)

### Examples

**Excel format:**
```bash
python generate_labels_excel.py "IPA" "US-05" "6.5%" "2024-01-15" 24
```
This will generate a file named `labels_IPA_20240115.xlsx` with 24 labels arranged in a 2-column grid.

**Word format:**
```bash
python generate_labels_word.py "IPA" "US-05" "6.5%" "2024-01-15" 24
```
This will generate a file named `beer_labels_IPA_20240115.docx` with 24 labels arranged in a 2-column grid.

## Output

Both scripts generate files with:
- Labels arranged in a 2-column grid for easy printing
- Each label cell containing:
  - Beer name (bold, larger font)
  - Yeast information
  - ABV (alcohol by volume)
  - Bottling date
- Proper sizing for standard label dimensions
- Borders around each label for easy cutting

**Excel files:** Cell sizing is set to 35-character width and 60-point height.

**Word files:** Table cells are set to 3.5 inches width and 2 inches height.

## File Format

Each label displays information in the following format:
```
<Beer Name>
Yeast: <yeast_name>
ABV: <abv>
Bottled: <bottling_date>
```

## Notes

- Generated files are named using the format: `beer_labels_<beer_name>_<date>.<ext>`
- Beer names are sanitized (spaces converted to underscores, special characters removed) for filename compatibility
- Labels are sized for standard bottle label dimensions and can be printed on standard printer paper
- The 2-column layout allows you to cut out labels after printing
- Choose Excel format if you prefer to edit in Excel, or Word format if you prefer Word or need .docx compatibility



