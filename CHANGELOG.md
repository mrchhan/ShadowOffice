# Changelog

## 0.2.0 - "Pro" upgrade

**Spreadsheet**
- Multiple sheets (tabs at the bottom: add, rename, delete, reorder) and cross-sheet formulas such as `=Sheet2!A1*2`.
- About 80 functions (new: SUMIFS, COUNTIFS, AVERAGEIF, INDEX, MATCH, XLOOKUP, CHOOSE, TEXT, TEXTJOIN, SUBSTITUTE, FIND, SEARCH,
  LARGE, SMALL, RANK, STDEV, VAR, SUMPRODUCT, ROUNDUP/DOWN, CEILING, FLOOR, DATE, YEAR, MONTH, DAY, WEEKDAY, ISBLANK, ISNUMBER,
  ISERROR, IFNA and more). Dates are real date values.
- Insert and delete rows and columns, with every formula (also on other sheets) following the change; fully undoable.
- Merge cells, borders, wrap text, font size, more / fewer decimals, conditional formatting (greater, less, equal, between,
  text contains), find and replace, fill right (Ctrl+R), sort a selection, status bar sum / average / count of the selection.
- Column widths, borders, merged cells, wrapped text and conditional formats are saved to and read from `.xlsx`; all sheets are kept.
- Print, print preview and PDF export for spreadsheets.

**Documents**
- Page-width editor on a grey desk, with Page setup: orientation, margins, header, footer and "Page 1 of N".
- Print preview (page by page), PDF export and printing share the same page layout, so what you preview is what prints.
- Find and replace, line spacing, subscript / superscript, page breaks, clear formatting, insert date, Heading 4, word count.
- Table tools: insert / delete rows and columns, merge and split cells; tables now fill the page width.
- `.docx`: links, highlight colour, line spacing, page breaks, sub/superscript, merged table cells, page size, margins and
  header / footer with page numbers are kept when saving and opening.
- Open recent files; page X of N in the status bar.

## 0.1.0

First release: a Word-style document editor (.docx, .html, .txt, PDF export, print) and a spreadsheet (formulas,
formatting, sorting, charts, .xlsx and .csv) in one offline app.
