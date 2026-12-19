# Convert Excel to PDF

Python scripts that convert every Excel file (`.xlsx`, `.xls`) in a folder to PDF. The scripts also search all subfolders. The output folder copies the input folder's structure: `input/p1/report.xlsx` produces its PDFs in `output/p1/`.

## Scripts

| Script | Output |
|---|---|
| `convert.py` | One PDF per sheet: `report_Sheet1.pdf`, `report_Sheet2.pdf`, … |
| `convert_layout.py` | Same as `convert.py`, but sets every sheet to portrait or landscape first |
| `convert_merge.py` | One PDF per workbook, with all sheets in order: `report.pdf` |

Characters that file names can't contain (`\ / : * ? " < > |`) are replaced with `_` in sheet names. After a run, the script lists each file and sheet with ✓ or ✗ and prints a total.

## How it converts

The method depends on the operating system:

- **Windows**: drives Microsoft Excel through COM (`pywin32`). Each file is copied to a temp folder and unblocked first, so Excel doesn't open downloaded or OneDrive files in Protected View. The original file is never modified.
- **macOS**: drives Microsoft Excel with AppleScript. If that fails, it uses LibreOffice instead.
- **Linux**: uses LibreOffice (`soffice --headless`).

When `convert.py` and `convert_layout.py` use LibreOffice, they keep only the cell values: formatting, charts, and images are dropped. `convert_merge.py` converts the whole file unchanged, so its output keeps the formatting.

## Requirements

- Python 3.8+
- `pip install python-dotenv`
- Windows: Microsoft Excel and `pip install pywin32`
- macOS / Linux: `pip install openpyxl`, and LibreOffice for the fallback

## Setup

Create a `.env` file in the project folder:

```env
INPUT_PATH=C:/path/to/excel_folder
OUTPUT_PATH=C:/path/to/pdf_output
LAYOUT=P        # only used by convert_layout.py: P = portrait (default), L = landscape
```

`INPUT_PATH` must be a folder. `.env` is listed in `.gitignore` and is not committed.

## Usage

```bash
python convert.py           # one PDF per sheet
python convert_layout.py    # one PDF per sheet, with the orientation from LAYOUT
python convert_merge.py     # one PDF per workbook
```
