# ShadowOffice

**A small, private office suite for Windows: a word processor and a spreadsheet in one window.**
Everything runs on your computer. No account, no cloud, no tracking.

By Shadow Creative Studio - Hassan Malik - hassanmalik.net@gmail.com

## What it does

**Documents (Word-style)**
- Fonts, sizes, bold / italic / underline / strikethrough / sub- and superscript, text and highlight colours
- Headings, alignment, line spacing, bullet and numbered lists, indent, page breaks
- Tables (insert / delete rows and columns, merge and split cells), pictures, links, horizontal line, date
- **Page setup**: orientation, margins, header, footer, page numbers
- Find and replace, word count, page count
- Open and save `.docx` (also `.html` and `.txt`), **print preview**, print, export to PDF

**Spreadsheets (Excel-style)**
- Multiple sheets, with formulas across sheets (`=Sheet2!A1*2`)
- About 80 functions: SUM, AVERAGE, COUNT, MIN, MAX, MEDIAN, IF, IFERROR, AND, OR, ROUND, SUMIF(S), COUNTIF(S), AVERAGEIF,
  VLOOKUP, XLOOKUP, INDEX, MATCH, CHOOSE, TEXT, TEXTJOIN, LEFT, RIGHT, MID, FIND, SUBSTITUTE, LARGE, SMALL, RANK, STDEV, DATE,
  YEAR, MONTH, DAY, TODAY, NOW and more (anything else shows `#NAME?`)
- Merge cells, borders, wrap text, font size, number formats (number, currency, percent, date), more / fewer decimals
- Conditional formatting, insert / delete rows and columns (formulas follow), undo / redo, copy and paste (formulas adjust)
- Fill down / right, sort, AutoSum, find and replace, bar / line / pie charts
- Open and save `.xlsx` (all sheets) and `.csv`; print preview, print and PDF export

## Honest limits

ShadowOffice covers everyday work. It is **not** a full replacement for Microsoft Office:
- **Word files:** headings, text formatting, lists, tables, pictures, links, page setup and header/footer are kept. Text boxes,
  tracked changes, comments, footnotes, styles beyond the basics and vertically merged table cells are not.
- **Excel files:** values, formulas, basic formatting, borders, merged cells, column widths, number formats and simple
  conditional formats are kept for every sheet. Pivot tables, macros, data validation, freeze panes, Excel charts and
  images are not. Formulas are saved without cached results, so apps that do not recalculate (some file previewers) show
  them empty until opened in a spreadsheet program.
- The document editor shows one continuous page (no page boundaries while typing). Use Print preview to see page breaks.
- There is no spell checker.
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
