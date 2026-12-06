"""Moving content between the word processor and the spreadsheet: ranges become tables, tables become cells, charts become
pictures, and cell blocks travel as HTML tables (so they also paste into Word, Excel and web mail)."""
from __future__ import annotations

import json
from html import escape

from PySide6.QtCore import QObject, Qt
from PySide6.QtGui import QTextFormat
from PySide6.QtGui import QBrush, QColor, QFont, QTextBlockFormat, QTextCharFormat, QTextCursor, QTextDocument, QTextLength, QTextTable, QTextTableCellFormat

from .sheet_model import Book, ROWS

PROP_LINK = QTextFormat.UserProperty + 26          # table / image format: JSON describing where the content came from


def range_text_grid(model, r1: int, c1: int, r2: int, c2: int) -> list[list[str]]:
    return [[str(model.data(model.index(r, c), Qt.DisplayRole) or "") for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]


def range_html(model, r1: int, c1: int, r2: int, c2: int) -> str:
    rows = []
    for r in range(r1, r2 + 1):
        tds = []
        for c in range(c1, c2 + 1):
            f = model.fmt(r, c)
            st = []
            if f.bold:
                st.append("font-weight:bold")
            if f.italic:
                st.append("font-style:italic")
            if f.fg:
                st.append(f"color:{f.fg}")
            if f.bg:
                st.append(f"background-color:{f.bg}")
            if f.align:
                st.append(f"text-align:{f.align}")
            txt = escape(str(model.data(model.index(r, c), Qt.DisplayRole) or ""))
            tds.append(f'<td style="{";".join(st)}">{txt}</td>')
        rows.append("<tr>" + "".join(tds) + "</tr>")
    return '<table border="1" cellspacing="0" cellpadding="3">' + "".join(rows) + "</table>"


def insert_range_table(cursor: QTextCursor, model, r1: int, c1: int, r2: int, c2: int, header: bool = False, link: dict | None = None) -> QTextTable:
    """Insert the cells (as displayed, with bold / colour / fill / alignment) as an editable table at the cursor."""
    rows, cols = r2 - r1 + 1, c2 - c1 + 1
    table = cursor.insertTable(rows, cols)
    tf = table.format()
    tf.setBorder(1)
    tf.setBorderCollapse(True)
    tf.setCellPadding(4)
    tf.setWidth(QTextLength(QTextLength.PercentageLength, 100))
    if link:
        tf.setProperty(PROP_LINK, json.dumps(link))
    table.setFormat(tf)
    for r in range(rows):
        for c in range(cols):
            f = model.fmt(r1 + r, c1 + c)
            cell = table.cellAt(r, c)
            cc = cell.firstCursorPosition()
            cf = QTextCharFormat()
            if f.bold or (header and r == 0):
                cf.setFontWeight(QFont.Bold)
            if f.italic:
                cf.setFontItalic(True)
            if f.underline:
                cf.setFontUnderline(True)
            if f.fg:
                cf.setForeground(QColor(f.fg))
            bf = QTextBlockFormat()
            val = model.sheet.display_value(r1 + r, c1 + c)
            al = f.align or ("right" if isinstance(val, (int, float)) and not isinstance(val, bool) else "")
            bf.setAlignment({"right": Qt.AlignRight, "center": Qt.AlignHCenter}.get(al, Qt.AlignLeft))
            cc.setBlockFormat(bf)
            cc.insertText(str(model.data(model.index(r1 + r, c1 + c), Qt.DisplayRole) or ""), cf)
            if f.bg:
                tcf = QTextTableCellFormat()
                tcf.setBackground(QBrush(QColor(f.bg)))
                cell.setFormat(tcf)
    return table


def doc_tables(doc: QTextDocument) -> list[QTextTable]:
    out: list[QTextTable] = []

    def walk(frame):
        for ch in frame.childFrames():
            if isinstance(ch, QTextTable):
                out.append(ch)
            walk(ch)
    walk(doc.rootFrame())
    return out


def table_rows(table: QTextTable) -> list[list[str]]:
    rows = []
    for r in range(table.rows()):
        row = []
        for c in range(table.columns()):
            cell = table.cellAt(r, c)
            cur = cell.firstCursorPosition()
            cur.setPosition(cell.lastCursorPosition().position(), QTextCursor.KeepAnchor)
            row.append(cur.selectedText().replace(" ", "\n").replace(" ", "\n").strip())
        rows.append(row)
    return rows


def table_label(i: int, table: QTextTable) -> str:
    rows = table_rows(table)
    first = next((t for row in rows for t in row if t), "")
    return f"Table {i + 1}: {table.rows()}×{table.columns()}" + (f" — “{first[:24]}”" if first else "")


def html_table_rows(html: str) -> list[list[str]]:
    """First table found in an HTML clipboard fragment (from Word, Excel, a web page ...)."""
    doc = QTextDocument()
    doc.setHtml(html)
    tabs = doc_tables(doc)
    return table_rows(tabs[0]) if tabs else []


def rows_to_model(rows: list[list[str]], name: str = "Table"):
    """A throw-away one-sheet workbook holding the text of a table, so it can be charted."""
    b = Book()
    m = b.add_sheet(name)
    cells = {}
    for r, row in enumerate(rows[:ROWS]):
        for c, v in enumerate(row[:26]):
            if v != "":
                cells[(r, c)] = v
    m.set_cells(cells, "x")
    return m


def link_of(fmt) -> dict | None:
    v = fmt.property(PROP_LINK)
    if not v or not isinstance(v, str):
        return None
    try:
        return json.loads(v)
    except ValueError:
        return None


def refresh_links(doc: QTextDocument, find_model, render_chart) -> tuple[int, int]:
    """Re-read every linked table / chart picture of the document from its spreadsheet.
    find_model(link) -> SheetModel | None;  render_chart(link, model) -> QImage | None.  Returns (updated, missing)."""
    ok = missing = 0
    for table in reversed(doc_tables(doc)):                              # last first, so positions stay valid
        link = link_of(table.format())
        if not link or link.get("kind") != "table":
            continue
        m = find_model(link)
        if m is None:
            missing += 1
            continue
        r1, c1, r2, c2 = link["box"]
        cur = table.firstCursorPosition()
        pos = cur.position()
        table.removeRows(0, table.rows())
        c = QTextCursor(doc)
        c.setPosition(min(pos, max(doc.characterCount() - 1, 0)))
        insert_range_table(c, m, r1, c1, r2, c2, link=link)
        ok += 1
    from PySide6.QtGui import QTextImageFormat
    frags = []
    b = doc.begin()
    while b.isValid():
        it = b.begin()
        while not it.atEnd():
            f = it.fragment()
            it += 1
            if f.isValid() and f.charFormat().isImageFormat() and link_of(f.charFormat()):
                frags.append((f.position(), f.charFormat().toImageFormat()))
        b = b.next()
    for pos, fmt in reversed(frags):
        link = link_of(fmt)
        m = find_model(link)
        img = render_chart(link, m) if m is not None else None
        if img is None or img.isNull():
            missing += 1
            continue
        name = f"chart{id(img)}"
        doc.addResource(QTextDocument.ImageResource, name, img)
        nf = QTextImageFormat()
        nf.setName(name)
        nf.setWidth(fmt.width())
        nf.setHeight(fmt.width() * img.height() / img.width())
        nf.setProperty(PROP_LINK, json.dumps(link))
        c = QTextCursor(doc)
        c.setPosition(pos)
        c.setPosition(pos + 1, QTextCursor.KeepAnchor)
        c.removeSelectedText()
        c.insertImage(nf)
        ok += 1
    return ok, missing
