# ShadowOffice

**A small, private office suite for Windows: a word processor and a spreadsheet in one window.**
Everything runs on your computer. No account, no cloud, no tracking.

By Shadow Creative Studio - Hassan Malik - hassanmalik.net@gmail.com

## What it does

**Documents (Word-style)**
- Fonts, sizes, bold / italic / underline / strikethrough, text and highlight colours
- Headings, alignment, bullet and numbered lists, indent
- Tables, pictures, links, horizontal line
- Open and save `.docx` (also `.html` and `.txt`), export to PDF, print

**Spreadsheets (Excel-style)**
- Formulas: `+ - * / ^ & %`, comparisons, cell references (`A1`, `$A$1`) and ranges (`A1:A10`)
- Functions: SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, MEDIAN, IF, IFERROR, AND, OR, NOT, ROUND, ABS, SQRT, POWER, MOD, INT,
  LEN, UPPER, LOWER, TRIM, CONCAT, LEFT, RIGHT, MID, SUMIF, COUNTIF, VLOOKUP, PI, TODAY, NOW
- Formatting (bold, colours, alignment), number formats (number, currency, percent, date)
- Undo / redo, copy and paste (formulas adjust), fill down (Ctrl+D), sort, AutoSum, bar / line / pie chart
- Open and save `.xlsx` and `.csv`

## Honest limits

ShadowOffice covers everyday use. It is **not** a full replacement for Microsoft Office:
- Word files: headings, text formatting, lists, tables and pictures are kept. Text boxes, tracked changes, comments,
  headers/footers and advanced styles are not.
- Excel files: values, formulas, basic formatting and number formats are kept for the first sheet. Multiple sheets, pivot
  tables, macros, conditional formatting and Excel's own charts are not.
- Only the functions listed above exist. Others show `#NAME?`.
- Always keep a copy of important originals before saving over them.

## Run from source

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

## Build the Windows app

```
pip install -r requirements-dev.txt
python scripts\build_windows.py
```
Output: `dist\ShadowOffice\ShadowOffice.exe` and `dist\ShadowOffice-<version>-windows-portable.zip`.
The build runs the tests, then the packaged app runs its own self-test (formulas, xlsx, csv, docx, PDF).

## Licence

`LICENSE` currently holds the same AGPL-3.0 text as DocuCraft. ShadowOffice does not use PyMuPDF, so you may choose a
different licence for it - decide before publishing.
