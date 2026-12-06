"""Ready-made documents and spreadsheets (File > New from template). Placeholders like {{Name}} work with Mail merge."""
from __future__ import annotations

from .sheet_model import Fmt

TABLE = '<table border="1" cellspacing="0" cellpadding="5" width="100%">'


def _tbl(rows: list[list[str]], head: bool = True) -> str:
    out = [TABLE]
    for i, row in enumerate(rows):
        tag = "th" if head and i == 0 else "td"
        out.append("<tr>" + "".join(f"<{tag}>{c}</{tag}>" for c in row) + "</tr>")
    out.append("</table>")
    return "".join(out)


DOC_TEMPLATES: dict[str, tuple[str, str]] = {
    "Business letter": ("Formal letter with sender, date, recipient and sign-off (mail-merge ready)", (
        "<p>{{Your name}}<br>{{Your address}}<br>{{Your phone}} · {{Your email}}</p><p>{{Date}}</p>"
        "<p>{{Recipient name}}<br>{{Recipient address}}</p><p><b>Subject: {{Subject}}</b></p>"
        "<p>Dear {{Recipient name}},</p><p>Write the opening of your letter here.</p><p>Add the main points here.</p>"
        "<p>Close with the action you would like the reader to take.</p><p>Yours sincerely,</p><p><br><br>{{Your name}}</p>")),
    "Resume / CV": ("One-page resume with sections", (
        "<h1>{{Your name}}</h1><p>{{Your phone}} · {{Your email}} · {{City, Country}}</p>"
        "<h2>Profile</h2><p>Two or three sentences about who you are and what you do best.</p>"
        "<h2>Experience</h2><p><b>Job title</b>, Company — 2022 to present<br>• Key achievement with a number<br>• Key responsibility</p>"
        "<p><b>Job title</b>, Company — 2019 to 2022<br>• Key achievement<br>• Key responsibility</p>"
        "<h2>Education</h2><p><b>Degree</b>, University — Year</p><h2>Skills</h2><p>Skill one · Skill two · Skill three</p>")),
    "Invoice": ("Invoice with a line-item table", (
        "<h1>INVOICE</h1><p><b>{{Your company}}</b><br>{{Your address}}<br>{{Your email}}</p>"
        "<p>Invoice no: {{Invoice number}}<br>Date: {{Date}}<br>Due date: {{Due date}}</p>"
        "<p><b>Bill to:</b><br>{{Customer name}}<br>{{Customer address}}</p>"
        + _tbl([["Description", "Qty", "Unit price", "Amount"], ["", "", "", ""], ["", "", "", ""], ["", "", "", ""],
                ["", "", "<b>Total</b>", "{{Total}}"]]) +
        "<p><b>Payment details:</b> bank, account name and number.</p><p>Thank you for your business.</p>")),
    "Quotation": ("Price quotation with validity and terms", (
        "<h1>QUOTATION</h1><p><b>{{Your company}}</b> · {{Your phone}} · {{Your email}}</p>"
        "<p>Quote no: {{Quote number}}<br>Date: {{Date}}<br>Valid until: {{Valid until}}</p><p>Prepared for: <b>{{Customer name}}</b></p>"
        + _tbl([["Item", "Description", "Qty", "Price"], ["", "", "", ""], ["", "", "", ""], ["", "", "<b>Total</b>", "{{Total}}"]]) +
        "<h3>Terms</h3><p>• Prices are in {{Currency}} and exclude taxes unless stated.<br>• 50% deposit to start work.</p><p>Accepted by: ____________________ Date: __________</p>")),
    "Meeting minutes": ("Agenda, attendees, decisions and action items", (
        "<h1>Meeting minutes</h1><p><b>Meeting:</b> {{Meeting title}}<br><b>Date:</b> {{Date}}<br><b>Attendees:</b> {{Attendees}}</p>"
        "<h2>Agenda</h2><p>1. Item one<br>2. Item two</p><h2>Discussion and decisions</h2><p>Notes here.</p>"
        "<h2>Action items</h2>" + _tbl([["Action", "Owner", "Due"], ["", "", ""], ["", "", ""]]))),
    "Memo": ("Internal memo", (
        "<h1>MEMO</h1>" + _tbl([["To:", "{{To}}"], ["From:", "{{From}}"], ["Date:", "{{Date}}"], ["Subject:", "{{Subject}}"]], head=False) +
        "<p>Write the message here. Start with the most important point.</p>")),
    "Report": ("Title, headings and a table of contents to fill in", (
        "<h1>Report title</h1><p>Prepared by {{Your name}} · {{Date}}</p><h1>1. Summary</h1><p>Key findings in a few lines.</p>"
        "<h1>2. Background</h1><p>Why this report exists.</p><h1>3. Findings</h1><h2>3.1 First finding</h2><p>Details.</p>"
        "<h2>3.2 Second finding</h2><p>Details.</p><h1>4. Recommendations</h1><p>What should happen next.</p>")),
}


def _put(m, cells: dict, fmts: dict | None = None) -> None:
    m.set_cells(cells, "Template", fmts or {})
    m.undo.clear()


def _heads(r: int, labels: list[str]):
    return {(r, c): Fmt(bold=True, bg="#dbeafe", border="b") for c in range(len(labels))}


def sheet_budget(book):
    m = book.models[0]
    m.name = m.name
    labels = ["Category", "Planned", "Actual", "Difference"]
    cats = ["Rent / mortgage", "Utilities", "Groceries", "Transport", "Insurance", "Phone & internet", "Savings", "Entertainment", "Other"]
    cells = {(0, c): t for c, t in enumerate(labels)}
    for i, name in enumerate(cats, 1):
        cells[(i, 0)] = name
        cells[(i, 3)] = f"=B{i + 1}-C{i + 1}"
    n = len(cats) + 1
    cells.update({(n, 0): "Total", (n, 1): f"=SUM(B2:B{n})", (n, 2): f"=SUM(C2:C{n})", (n, 3): f"=SUM(D2:D{n})"})
    fm = _heads(0, labels)
    for r in range(1, n + 1):
        for c in (1, 2, 3):
            fm[(r, c)] = Fmt(numfmt="currency")
    for c in range(4):
        fm[(n, c)] = Fmt(bold=True, border="t", numfmt="currency" if c else "")
    _put(m, cells, fm)
    m.col_widths[0] = 180
    m.set_freeze(1, 0)
    m.undo.clear()


def sheet_invoice(book):
    m = book.models[0]
    cells = {(0, 0): "INVOICE", (1, 0): "Customer", (1, 1): "", (2, 0): "Invoice no", (2, 1): "", (3, 0): "Date", (3, 1): "=TODAY()",
             (5, 0): "Description", (5, 1): "Qty", (5, 2): "Unit price", (5, 3): "Amount"}
    for r in range(6, 12):
        cells[(r, 3)] = f'=IF(B{r + 1}="","",B{r + 1}*C{r + 1})'
    cells.update({(12, 2): "Subtotal", (12, 3): "=SUM(D7:D12)", (13, 2): "Tax rate", (13, 3): 0.1, (14, 2): "Tax", (14, 3): "=D13*D14",
                  (15, 2): "Total", (15, 3): "=D13+D15"})
    fm = {(0, 0): Fmt(bold=True, size=18), (3, 1): Fmt(numfmt="date")}
    fm.update(_heads(5, ["", "", "", ""]))
    for r in list(range(6, 12)) + [12, 14, 15]:
        fm[(r, 3)] = Fmt(numfmt="currency")
        if r in (6, 7, 8, 9, 10, 11):
            fm[(r, 2)] = Fmt(numfmt="currency")
    fm[(13, 3)] = Fmt(numfmt="percent")
    fm[(15, 2)] = Fmt(bold=True)
    fm[(15, 3)] = Fmt(bold=True, numfmt="currency", border="t")
    _put(m, cells, fm)
    m.col_widths.update({0: 220, 2: 100})


def sheet_expenses(book):
    m = book.models[0]
    labels = ["Date", "Category", "Description", "Amount", "Paid by"]
    cells = {(0, c): t for c, t in enumerate(labels)}
    cells.update({(21, 2): "Total", (21, 3): "=SUM(D2:D21)"})
    fm = _heads(0, labels)
    for r in range(1, 21):
        fm[(r, 0)] = Fmt(numfmt="date")
        fm[(r, 3)] = Fmt(numfmt="currency")
    fm[(21, 2)] = Fmt(bold=True)
    fm[(21, 3)] = Fmt(bold=True, numfmt="currency", border="t")
    _put(m, cells, fm)
    m.col_widths.update({2: 200})
    m.set_freeze(1, 0)
    m.undo.clear()


def sheet_sales(book):
    m = book.models[0]
    labels = ["Date", "Customer", "Product", "Qty", "Unit price", "Total"]
    cells = {(0, c): t for c, t in enumerate(labels)}
    for r in range(1, 31):
        cells[(r, 5)] = f'=IF(D{r + 1}="","",D{r + 1}*E{r + 1})'
    cells.update({(31, 4): "Total sales", (31, 5): "=SUM(F2:F31)", (32, 4): "Orders", (32, 5): "=COUNT(F2:F31)"})
    fm = _heads(0, labels)
    for r in range(1, 31):
        fm[(r, 0)] = Fmt(numfmt="date")
        fm[(r, 4)] = Fmt(numfmt="currency")
        fm[(r, 5)] = Fmt(numfmt="currency")
    fm[(31, 5)] = Fmt(bold=True, numfmt="currency")
    _put(m, cells, fm)
    m.col_widths.update({1: 150, 2: 150})
    m.set_freeze(1, 0)
    m.undo.clear()


def sheet_attendance(book):
    m = book.models[0]
    cells = {(0, 0): "Name"}
    for d in range(1, 32):
        cells[(0, d)] = d
    cells[(0, 32)] = "Days present"
    for r in range(1, 21):
        cells[(r, 32)] = f'=COUNTIF(B{r + 1}:AF{r + 1},"P")'
    fm = {(0, c): Fmt(bold=True, bg="#dbeafe", align="center") for c in range(33)}
    _put(m, cells, fm)
    m.col_widths[0] = 160
    for c in range(1, 32):
        m.col_widths[c] = 34
    m.col_widths[32] = 90
    m.set_freeze(1, 1)
    m.undo.clear()


def sheet_loan(book):
    m = book.models[0]
    cells = {(0, 0): "Loan calculator", (2, 0): "Loan amount", (2, 1): 20000, (3, 0): "Yearly interest rate", (3, 1): 0.06,
             (4, 0): "Years", (4, 1): 5, (6, 0): "Monthly payment", (6, 1): "=-PMT(B4/12,B5*12,B3)",
             (7, 0): "Total paid", (7, 1): "=B7*B5*12", (8, 0): "Total interest", (8, 1): "=B8-B3"}
    fm = {(0, 0): Fmt(bold=True, size=16), (2, 1): Fmt(numfmt="currency"), (3, 1): Fmt(numfmt="percent"),
          (6, 1): Fmt(bold=True, numfmt="currency"), (7, 1): Fmt(numfmt="currency"), (8, 1): Fmt(numfmt="currency")}
    _put(m, cells, fm)
    m.col_widths[0] = 180
    m.col_widths[1] = 120


SHEET_TEMPLATES = {
    "Monthly budget": ("Planned vs actual by category, with totals", sheet_budget),
    "Invoice calculator": ("Line items, tax and total with formulas", sheet_invoice),
    "Expense tracker": ("Date, category, amount and a running total", sheet_expenses),
    "Sales tracker": ("Orders with line totals and a sales total", sheet_sales),
    "Attendance sheet": ("31-day attendance grid, mark P for present", sheet_attendance),
    "Loan calculator": ("Monthly payment, total paid and interest (PMT)", sheet_loan),
}


def load_doc_template(doc_widget, name: str) -> None:
    from PySide6.QtGui import QTextCursor
    from . import docstyles as ds
    html = DOC_TEMPLATES[name][1]
    doc = doc_widget.edit.document()
    doc.setHtml(html)
    cur = QTextCursor(doc)
    blk = doc.begin()
    defs = doc_widget.style_defs
    while blk.isValid():
        lvl = blk.blockFormat().headingLevel()
        c = QTextCursor(blk)
        if 1 <= lvl <= 4:
            ds.style_block(c, f"Heading {lvl}", defs)
        blk = blk.next()
    cf_all = QTextCursor(doc)
    cf_all.select(QTextCursor.Document)
    from PySide6.QtGui import QFont, QTextCharFormat
    f = QTextCharFormat()
    f.setFontFamilies([doc_widget.edit.document().defaultFont().family()])
    cf_all.mergeCharFormat(f)
    doc.setModified(True)
    doc.clearUndoRedoStacks()
