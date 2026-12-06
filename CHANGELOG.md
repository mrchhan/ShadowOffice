# Changelog

## 0.4.0 - Slides, review tools and more formats

- **Slides** module (.pptx, PDF export, full-screen show, speaker notes, themes, charts/tables from sheets).
- **Documents:** spell checker, track changes, comments, footnotes, styles, table of contents, templates, mail merge, live embedded
  tables/charts, PDF import, .odt / .rtf / .md.
- **Spreadsheets:** freeze panes, filters, data validation, pivot tables, chart extras, currencies, text to columns, remove duplicates,
  finance functions, templates.
- Auto-save with crash recovery; open the current file in DocuCraft.

## 0.3.0 - Charts and embedding

**Charts**
- Charts sit on the sheet (Chart button): drag to move, drag the corner to resize, double-click or right-click to edit,
  copy as picture, save as PNG, delete. They redraw live when the numbers change and follow row / column inserts and deletes.
- Types: bar, stacked bar, line, area, pie, doughnut, scatter (X-Y). Chart title, axis titles, five colour palettes,
  automatic or manual "first column = labels" and "first row = series names"; live preview in the editor.
- Charts can use data from another sheet (`Sheet2!A1:C10`) and follow a sheet when it is renamed.
- Charts are saved into `.xlsx` as real Excel charts and read back from `.xlsx` files (common chart types).

**Embedding**
- Word -> Insert > "Table or chart from spreadsheet": a range becomes an editable table (bold, colours, fills, alignment kept),
  or a chart picture (new chart or one already on the sheet). "Chart…" in the document's Insert menu builds a chart from a
  spreadsheet range or from a table in the document.
- Excel <- Word: "Table from document" copies a document table into the sheet. Tables copied from Word, Excel or web pages paste
  into cells; copied cells also paste as tables into other programs.
- Between sheets: "Paste link" pastes cells as `=Sheet1!B2` formulas that stay up to date; charts can point at other sheets;
  Duplicate sheet; Copy sheet to another open workbook.
- New Insert menu in the main window.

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
