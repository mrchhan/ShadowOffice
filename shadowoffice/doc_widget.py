"""The Word-style tab: formatting toolbars + a page-width editor on a grey desk."""
from __future__ import annotations

import datetime as _dt
from pathlib import Path

from PySide6.QtCore import QSize, Qt, QTimer, Signal
from PySide6.QtGui import (QAction, QColor, QFont, QImage, QKeySequence, QPdfWriter, QTextBlockFormat, QTextCharFormat,
                           QTextCursor, QTextDocument, QTextFormat, QTextImageFormat, QTextLength, QTextListFormat)
from PySide6.QtWidgets import (QCheckBox, QColorDialog, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFileDialog,
                               QFontComboBox, QFormLayout, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMenu, QMessageBox,
                               QTextEdit, QToolBar, QToolButton, QVBoxLayout, QWidget)

from . import docx_io, printing
from .printing import PageSetup

SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72]
STYLES = ["Normal", "Heading 1", "Heading 2", "Heading 3", "Heading 4"]
LINE_SPACINGS = [("Single", 100), ("1.15", 115), ("1.5", 150), ("Double", 200)]
HTML_FILTER = "Word document (*.docx);;HTML page (*.html);;Plain text (*.txt)"
DPI = 96.0
PROPORTIONAL = 1                       # QTextBlockFormat.ProportionalHeight


class PageSetupDialog(QDialog):
    def __init__(self, parent, ps: PageSetup) -> None:
        super().__init__(parent)
        self.setWindowTitle("Page setup")
        self.orient = QComboBox()
        self.orient.addItems(["Portrait", "Landscape"])
        self.orient.setCurrentIndex(1 if ps.landscape else 0)
        self.m_tb, self.m_lr = QDoubleSpinBox(), QDoubleSpinBox()
        for sp, v in ((self.m_tb, ps.margin_tb), (self.m_lr, ps.margin_lr)):
            sp.setRange(5, 60)
            sp.setSuffix(" mm")
            sp.setValue(v)
        self.header, self.footer = QLineEdit(ps.header), QLineEdit(ps.footer)
        self.numbers = QCheckBox("Show “Page 1 of N” at the bottom")
        self.numbers.setChecked(ps.numbers)
        form = QFormLayout()
        form.addRow("Paper:", QLabel("A4"))
        form.addRow("Orientation:", self.orient)
        form.addRow("Top and bottom margins:", self.m_tb)
        form.addRow("Left and right margins:", self.m_lr)
        form.addRow("Header text:", self.header)
        form.addRow("Footer text:", self.footer)
        form.addRow("", self.numbers)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addLayout(form)
        lay.addWidget(bb)

    def result_setup(self) -> PageSetup:
        return PageSetup(landscape=self.orient.currentIndex() == 1, margin_tb=self.m_tb.value(), margin_lr=self.m_lr.value(),
                         header=self.header.text().strip(), footer=self.footer.text().strip(), numbers=self.numbers.isChecked())


class DocFindDialog(QDialog):
    def __init__(self, doc: "DocWidget") -> None:
        super().__init__(doc)
        self.dw = doc
        self.setWindowTitle("Find and replace")
        self.find, self.repl = QLineEdit(), QLineEdit()
        self.case, self.whole = QCheckBox("Match case"), QCheckBox("Whole words only")
        self.msg = QLabel("")
        form = QFormLayout()
        form.addRow("Find:", self.find)
        form.addRow("Replace with:", self.repl)
        form.addRow(self.case)
        form.addRow(self.whole)
        row = QHBoxLayout()
        for text, fn in (("Find next", self._next), ("Find previous", self._prev), ("Replace", self._rep),
                         ("Replace all", self._all), ("Close", self.close)):
            b = QToolButton()
            b.setText(text)
            b.setToolButtonStyle(Qt.ToolButtonTextOnly)
            b.clicked.connect(lambda *_, f=fn: f())
            row.addWidget(b)
        lay = QVBoxLayout(self)
        lay.addLayout(form)
        lay.addLayout(row)
        lay.addWidget(self.msg)
        self.find.returnPressed.connect(self._next)

    def _flags(self, backward=False):
        fl = QTextDocument.FindFlag(0)
        if self.case.isChecked():
            fl |= QTextDocument.FindCaseSensitively
        if self.whole.isChecked():
            fl |= QTextDocument.FindWholeWords
        if backward:
            fl |= QTextDocument.FindBackward
        return fl

    def _go(self, backward=False) -> bool:
        t = self.find.text()
        if not t:
            return False
        ed = self.dw.edit
        if ed.find(t, self._flags(backward)):
            return True
        cur = ed.textCursor()                                            # wrap around
        cur.movePosition(QTextCursor.End if backward else QTextCursor.Start)
        ed.setTextCursor(cur)
        return ed.find(t, self._flags(backward))

    def _next(self) -> None:
        self.msg.setText("" if self._go() else "Not found.")

    def _prev(self) -> None:
        self.msg.setText("" if self._go(True) else "Not found.")

    def _rep(self) -> None:
        cur = self.dw.edit.textCursor()
        t = self.find.text()
        if cur.hasSelection() and (cur.selectedText() == t if self.case.isChecked() else cur.selectedText().lower() == t.lower()):
            cur.insertText(self.repl.text())
        self._next()

    def _all(self) -> None:
        t = self.find.text()
        if not t:
            return
        ed = self.dw.edit
        cur = ed.textCursor()
        cur.movePosition(QTextCursor.Start)
        ed.setTextCursor(cur)
        n = 0
        cur.beginEditBlock()
        while ed.find(t, self._flags()):
            ed.textCursor().insertText(self.repl.text())
            n += 1
        cur.endEditBlock()
        self.msg.setText(f"Replaced {n}.")


class DocWidget(QWidget):
    changed = Signal()
    stats_changed = Signal()
    kind = "doc"

    def __init__(self) -> None:
        super().__init__()
        self.path: Path | None = None
        self.ps = PageSetup()
        self._find: DocFindDialog | None = None
        self._pages = 1
        self.edit = QTextEdit()
        self.edit.setAcceptRichText(True)
        self.edit.setFrameShape(QTextEdit.NoFrame)
        base = QFont(docx_io.DEFAULT_FONT, docx_io.DEFAULT_PT)
        if not QFont(docx_io.DEFAULT_FONT).exactMatch():
            base = QFont("Arial", docx_io.DEFAULT_PT)
        self.edit.document().setDefaultFont(base)
        self.edit.setFont(base)
        self.edit.setStyleSheet("QTextEdit { background:#ffffff; color:#111111; }")
        self.edit.setLineWrapMode(QTextEdit.WidgetWidth)
        self.edit.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        self.edit.document().modificationChanged.connect(lambda *_: self.changed.emit())
        self.edit.document().contentsChanged.connect(self._schedule_stats)
        self.edit.cursorPositionChanged.connect(self._sync)
        self.edit.currentCharFormatChanged.connect(lambda *_: self._sync())
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(500)
        self._timer.timeout.connect(self._update_pages)
        self.toolbar = self._build_toolbar()
        self.toolbar2 = self._build_toolbar2()
        desk = QWidget()
        desk.setObjectName("desk")
        desk.setStyleSheet("#desk { background:#c9ced8; }")
        row = QHBoxLayout(desk)
        row.setContentsMargins(0, 14, 0, 0)
        row.addStretch(1)
        row.addWidget(self.edit)
        row.addStretch(1)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(self.toolbar)
        lay.addWidget(self.toolbar2)
        lay.addWidget(desk, 1)
        self.apply_setup(self.ps, mark=False)

    # -- page ------------------------------------------------------------------------------------------------
    def apply_setup(self, ps: PageSetup, mark: bool = True) -> None:
        self.ps = ps
        w, _ = (round(x / 25.4 * DPI) for x in ps.size_mm())
        margin = round(ps.margin_lr / 25.4 * DPI)
        self.edit.document().setDocumentMargin(margin)
        self.edit.setFixedWidth(w + 16)                                  # + vertical scroll bar
        self.edit.setMinimumHeight(300)
        self._schedule_stats()
        if mark:
            self.edit.document().setModified(True)
            self.changed.emit()

    def page_setup_dialog(self) -> None:
        dlg = PageSetupDialog(self, self.ps)
        if dlg.exec() == QDialog.Accepted:
            self.apply_setup(dlg.result_setup())

    def _schedule_stats(self) -> None:
        self.stats_changed.emit()
        self._timer.start()

    def _update_pages(self) -> None:
        try:
            probe = QImage(10, 10, QImage.Format_RGB32)
            cw, ch = self.ps.content_px(DPI)
            d, band, body_h = printing._prepare(self.edit.document(), probe, cw, ch, self.ps, DPI)
            self._pages = max(1, d.pageCount())
        except Exception:
            self._pages = 1
        self.stats_changed.emit()

    def page_count(self) -> int:
        return self._pages

    # -- toolbars ---------------------------------------------------------------------------------------------
    def _act(self, tb, text, slot, shortcut=None, tip=None, checkable=False):
        a = QAction(text, self)
        a.setCheckable(checkable)
        a.triggered.connect(lambda *_: slot())
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
            a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
        a.setToolTip(tip or text)
        tb.addAction(a)
        return a

    def _menu_button(self, tb, text, items, tip=""):
        btn = QToolButton()
        btn.setText(text + " ▾")
        btn.setToolTip(tip or text)
        btn.setPopupMode(QToolButton.InstantPopup)
        menu = QMenu(btn)
        for label, fn in items:
            if label == "-":
                menu.addSeparator()
            else:
                menu.addAction(label, fn)
        btn.setMenu(menu)
        tb.addWidget(btn)
        return btn

    def _build_toolbar(self) -> QToolBar:
        tb = QToolBar("Format")
        tb.setMovable(False)
        self.style_box = QComboBox()
        self.style_box.addItems(STYLES)
        self.style_box.activated.connect(lambda i: self.set_style(STYLES[i]))
        tb.addWidget(self.style_box)
        self.font_box = QFontComboBox()
        self.font_box.setFixedWidth(170)
        self.font_box.activated.connect(lambda *_: self._merge(lambda f: f.setFontFamilies([self.font_box.currentFont().family()])))
        tb.addWidget(self.font_box)
        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.addItems([str(s) for s in SIZES])
        self.size_box.setFixedWidth(64)
        self.size_box.setCurrentText(str(docx_io.DEFAULT_PT))
        self.size_box.activated.connect(lambda *_: self._apply_size())
        self.size_box.lineEdit().returnPressed.connect(self._apply_size)
        tb.addWidget(self.size_box)
        tb.addSeparator()
        self.a_bold = self._act(tb, "B", lambda: self.toggle("bold"), "Ctrl+B", "Bold (Ctrl+B)", True)
        self.a_italic = self._act(tb, "I", lambda: self.toggle("italic"), "Ctrl+I", "Italic (Ctrl+I)", True)
        self.a_under = self._act(tb, "U", lambda: self.toggle("underline"), "Ctrl+U", "Underline (Ctrl+U)", True)
        self.a_strike = self._act(tb, "S", lambda: self.toggle("strike"), None, "Strikethrough", True)
        self.a_sub = self._act(tb, "x₂", lambda: self.toggle("sub"), None, "Subscript", True)
        self.a_sup = self._act(tb, "x²", lambda: self.toggle("sup"), None, "Superscript", True)
        for a, css in ((self.a_bold, "font-weight:bold"), (self.a_italic, "font-style:italic"),
                       (self.a_under, "text-decoration:underline"), (self.a_strike, "text-decoration:line-through")):
            tb.widgetForAction(a).setStyleSheet(css)
        self._act(tb, "Text colour", self.text_color)
        self._act(tb, "Highlight", self.highlight)
        self._act(tb, "Clear format", self.clear_format, None, "Clear formatting of the selection")
        return tb

    def _build_toolbar2(self) -> QToolBar:
        tb = QToolBar("Paragraph")
        tb.setMovable(False)
        self.a_left = self._act(tb, "Left", lambda: self.align(Qt.AlignLeft), "Ctrl+L", "Align left", True)
        self.a_center = self._act(tb, "Center", lambda: self.align(Qt.AlignHCenter), "Ctrl+E", "Centre", True)
        self.a_right = self._act(tb, "Right", lambda: self.align(Qt.AlignRight), "Ctrl+R", "Align right", True)
        self.a_just = self._act(tb, "Justify", lambda: self.align(Qt.AlignJustify), "Ctrl+J", "Justify", True)
        self.spacing = QComboBox()
        self.spacing.setToolTip("Line spacing")
        for label, _ in LINE_SPACINGS:
            self.spacing.addItem(label)
        self.spacing.activated.connect(lambda i: self.set_line_spacing(LINE_SPACINGS[i][1]))
        tb.addWidget(self.spacing)
        tb.addSeparator()
        self._act(tb, "• Bullets", lambda: self.make_list(QTextListFormat.ListDisc))
        self._act(tb, "1. Numbers", lambda: self.make_list(QTextListFormat.ListDecimal))
        self._act(tb, "→ Indent", lambda: self.indent(1))
        self._act(tb, "← Outdent", lambda: self.indent(-1))
        tb.addSeparator()
        self._menu_button(tb, "Table", [
            ("Insert table…", self.insert_table), ("-", None),
            ("Row above", lambda: self.table_op("row_above")), ("Row below", lambda: self.table_op("row_below")),
            ("Column left", lambda: self.table_op("col_left")), ("Column right", lambda: self.table_op("col_right")), ("-", None),
            ("Delete row", lambda: self.table_op("del_row")), ("Delete column", lambda: self.table_op("del_col")),
            ("Merge selected cells", lambda: self.table_op("merge")), ("Split cell", lambda: self.table_op("split"))])
        self._menu_button(tb, "Insert", [
            ("Picture…", self.insert_picture), ("Link…", self.insert_link), ("Horizontal line", self.insert_rule),
            ("Page break", self.insert_page_break), ("Date", self.insert_date)])
        self._act(tb, "Page setup", self.page_setup_dialog, None, "Margins, orientation, header, footer, page numbers")
        self._act(tb, "Find…", self.show_find, "Ctrl+F", "Find and replace (Ctrl+F)")
        return tb

    # -- formatting -------------------------------------------------------------------------------------------
    def _merge(self, fn) -> None:
        cur = self.edit.textCursor()
        fmt = QTextCharFormat()
        fn(fmt)
        cur.mergeCharFormat(fmt)
        self.edit.mergeCurrentCharFormat(fmt)
        self.edit.setFocus()

    def toggle(self, what: str) -> None:
        cf = self.edit.currentCharFormat()
        if what == "bold":
            self._merge(lambda f: f.setFontWeight(QFont.Normal if cf.fontWeight() > QFont.Normal else QFont.Bold))
        elif what == "italic":
            self._merge(lambda f: f.setFontItalic(not cf.fontItalic()))
        elif what == "underline":
            self._merge(lambda f: f.setFontUnderline(not cf.fontUnderline()))
        elif what == "strike":
            self._merge(lambda f: f.setFontStrikeOut(not cf.fontStrikeOut()))
        elif what in ("sub", "sup"):
            want = QTextCharFormat.AlignSubScript if what == "sub" else QTextCharFormat.AlignSuperScript
            now = cf.verticalAlignment()
            self._merge(lambda f: f.setVerticalAlignment(QTextCharFormat.AlignNormal if now == want else want))

    def _apply_size(self) -> None:
        try:
            pt = float(self.size_box.currentText())
        except ValueError:
            return
        if 1 <= pt <= 400:
            self._merge(lambda f: f.setFontPointSize(pt))

    def text_color(self) -> None:
        c = QColorDialog.getColor(self.edit.currentCharFormat().foreground().color(), self, "Text colour")
        if c.isValid():
            self._merge(lambda f: f.setForeground(c))

    def highlight(self) -> None:
        c = QColorDialog.getColor(QColor("#ffee58"), self, "Highlight colour")
        if c.isValid():
            self._merge(lambda f: f.setBackground(c))

    def clear_format(self) -> None:
        cur = self.edit.textCursor()
        if cur.hasSelection():
            base = QTextCharFormat()
            base.setFont(self.edit.document().defaultFont())
            cur.setCharFormat(base)
        self.edit.setCurrentCharFormat(QTextCharFormat())

    def align(self, a) -> None:
        self.edit.setAlignment(a)
        self._sync()

    def set_line_spacing(self, pct: int) -> None:
        cur = self.edit.textCursor()
        bf = QTextBlockFormat()
        bf.setLineHeight(float(pct), PROPORTIONAL)
        cur.mergeBlockFormat(bf)
        self.edit.setFocus()

    def set_style(self, name: str) -> None:
        cur = self.edit.textCursor()
        lvl = STYLES.index(name)
        bf = cur.blockFormat()
        bf.setHeadingLevel(lvl)
        cur.beginEditBlock()
        cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        cf.setFontPointSize(docx_io.HEADING_PT[lvl] if lvl else docx_io.DEFAULT_PT)
        cf.setFontWeight(QFont.Bold if lvl else QFont.Normal)
        sel = QTextCursor(cur)
        sel.movePosition(QTextCursor.StartOfBlock)
        sel.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
        sel.mergeCharFormat(cf)
        cur.endEditBlock()
        self.edit.setTextCursor(cur)
        self.edit.mergeCurrentCharFormat(cf)                              # what is typed next in an empty line
        self.edit.setFocus()

    def make_list(self, style) -> None:
        cur = self.edit.textCursor()
        lst = cur.currentList()
        if lst is not None and lst.format().style() == style:
            bf = cur.blockFormat()
            bf.setIndent(0)
            cur.setBlockFormat(bf)
            lst.remove(cur.block())
            return
        lf = QTextListFormat()
        lf.setStyle(style)
        cur.createList(lf)

    def indent(self, d: int) -> None:
        cur = self.edit.textCursor()
        lst = cur.currentList()
        if lst is not None:
            lf = lst.format()
            lf.setIndent(max(1, lf.indent() + d))
            lst.setFormat(lf)
        else:
            bf = cur.blockFormat()
            bf.setIndent(max(0, bf.indent() + d))
            cur.setBlockFormat(bf)

    # -- tables -----------------------------------------------------------------------------------------------
    def insert_table(self, rows: int | None = None, cols: int | None = None) -> None:
        if rows is None:
            rows, ok = QInputDialog.getInt(self, "Table", "Rows:", 3, 1, 100)
            if not ok:
                return
            cols, ok = QInputDialog.getInt(self, "Table", "Columns:", 3, 1, 20)
            if not ok:
                return
        table = self.edit.textCursor().insertTable(rows, cols)
        tf = table.format()
        tf.setBorder(1)
        tf.setBorderCollapse(True)
        tf.setCellPadding(4)
        tf.setWidth(QTextLength(QTextLength.PercentageLength, 100))
        table.setFormat(tf)

    def table_op(self, op: str) -> bool:
        cur = self.edit.textCursor()
        table = cur.currentTable()
        if table is None:
            QMessageBox.information(self, "Table", "Click inside a table first.")
            return False
        cell = table.cellAt(cur)
        r, c = cell.row(), cell.column()
        if op == "row_above":
            table.insertRows(r, 1)
        elif op == "row_below":
            table.insertRows(r + 1, 1)
        elif op == "col_left":
            table.insertColumns(c, 1)
        elif op == "col_right":
            table.insertColumns(c + 1, 1)
        elif op == "del_row" and table.rows() > 1:
            table.removeRows(r, 1)
        elif op == "del_col" and table.columns() > 1:
            table.removeColumns(c, 1)
        elif op == "merge":
            if cur.hasSelection():
                table.mergeCells(cur)
        elif op == "split":
            if cell.rowSpan() > 1 or cell.columnSpan() > 1:
                table.splitCell(r, c, 1, 1)
        else:
            return False
        r2, c2 = min(r, table.rows() - 1), min(c, table.columns() - 1)    # keep the caret inside the table
        self.edit.setTextCursor(table.cellAt(r2, c2).firstCursorPosition())
        return True

    # -- inserts ----------------------------------------------------------------------------------------------
    def insert_picture(self, path: str | None = None) -> None:
        if not path:
            path, _ = QFileDialog.getOpenFileName(self, "Insert picture", "", "Images (*.png *.jpg *.jpeg *.bmp *.gif)")
        if not path:
            return
        img = QImage(path)
        if img.isNull():
            QMessageBox.warning(self, "Picture", "That file could not be read as an image.")
            return
        name = f"pic{id(img)}"
        self.edit.document().addResource(QTextDocument.ImageResource, name, img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        w = min(img.width(), int(self.ps.content_px(DPI)[0] * 0.9))
        fmt.setWidth(w)
        fmt.setHeight(img.height() * w / img.width())
        self.edit.textCursor().insertImage(fmt)

    def insert_link(self) -> None:
        url, ok = QInputDialog.getText(self, "Link", "Address (https://…):")
        if not ok or not url.strip():
            return
        cur = self.edit.textCursor()
        text = cur.selectedText() or url
        fmt = QTextCharFormat()
        fmt.setAnchor(True)
        fmt.setAnchorHref(url.strip())
        fmt.setForeground(QColor(docx_io.LINK_BLUE))
        fmt.setFontUnderline(True)
        cur.insertText(text, fmt)

    def insert_rule(self) -> None:
        self.edit.textCursor().insertHtml("<hr/>")

    def insert_page_break(self) -> None:
        cur = self.edit.textCursor()
        bf = QTextBlockFormat()
        bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
        cur.insertBlock(bf)
        self.edit.setFocus()

    def insert_date(self) -> None:
        self.edit.textCursor().insertText(_dt.date.today().strftime("%d %B %Y"))

    # -- find -------------------------------------------------------------------------------------------------
    def show_find(self) -> None:
        if self._find is None:
            self._find = DocFindDialog(self)
        sel = self.edit.textCursor().selectedText()
        if sel and " " not in sel:
            self._find.find.setText(sel)
        self._find.show()
        self._find.find.setFocus()
        self._find.find.selectAll()

    def _sync(self) -> None:
        cf = self.edit.currentCharFormat()
        for a, v in ((self.a_bold, cf.fontWeight() > QFont.Normal), (self.a_italic, cf.fontItalic()),
                     (self.a_under, cf.fontUnderline()), (self.a_strike, cf.fontStrikeOut()),
                     (self.a_sub, cf.verticalAlignment() == QTextCharFormat.AlignSubScript),
                     (self.a_sup, cf.verticalAlignment() == QTextCharFormat.AlignSuperScript)):
            a.setChecked(bool(v))
        al = self.edit.alignment()
        for a, k in ((self.a_left, Qt.AlignLeft), (self.a_center, Qt.AlignHCenter), (self.a_right, Qt.AlignRight),
                     (self.a_just, Qt.AlignJustify)):
            a.setChecked(bool(al & k))
        bf = self.edit.textCursor().blockFormat()
        self.style_box.setCurrentIndex(min(bf.headingLevel(), len(STYLES) - 1))
        lh = int(bf.lineHeight()) if int(bf.lineHeightType()) == PROPORTIONAL and bf.lineHeight() > 0 else 100
        self.spacing.setCurrentIndex(next((i for i, (_, p) in enumerate(LINE_SPACINGS) if abs(p - lh) < 3), 0))
        fam = cf.fontFamilies()
        if fam:
            self.font_box.setCurrentFont(QFont(fam[0] if isinstance(fam, list) else cf.fontFamily()))
        pt = cf.fontPointSize()
        if pt > 0 and not self.size_box.lineEdit().hasFocus():
            self.size_box.setCurrentText(f"{pt:g}")

    # -- stats ------------------------------------------------------------------------------------------------
    def word_count(self) -> int:
        return len(self.edit.toPlainText().split())

    def char_count(self, spaces: bool = True) -> int:
        t = self.edit.toPlainText()
        return len(t) if spaces else len("".join(t.split()))

    def stats_text(self) -> str:
        return f"Page {self._current_page()} of {self._pages}   ·   {self.word_count():,} words"

    def _current_page(self) -> int:
        try:
            doc = self.edit.document()
            y = self.edit.cursorRect().top() + self.edit.verticalScrollBar().value()
            return max(1, min(self._pages, int(y / max(1, self.ps.content_px(DPI)[1])) + 1))
        except Exception:
            return 1

    def show_word_count(self) -> None:
        paras = sum(1 for b in self._blocks() if b.text().strip())
        QMessageBox.information(self, "Word count",
                                f"Words: {self.word_count():,}\nCharacters (with spaces): {self.char_count():,}\n"
                                f"Characters (no spaces): {self.char_count(False):,}\nParagraphs: {paras:,}\nPages: {self._pages}")

    def _blocks(self):
        b = self.edit.document().begin()
        while b.isValid():
            yield b
            b = b.next()

    # -- files ------------------------------------------------------------------------------------------------
    @property
    def modified(self) -> bool:
        return self.edit.document().isModified()

    def open_file(self, path: str) -> None:
        low = path.lower()
        doc = self.edit.document()
        ps = PageSetup()
        if low.endswith(".docx"):
            ps = docx_io.load_docx(doc, path)
        elif low.endswith((".html", ".htm")):
            doc.setHtml(Path(path).read_text(encoding="utf-8", errors="replace"))
        else:
            doc.setPlainText(Path(path).read_text(encoding="utf-8", errors="replace"))
        self.apply_setup(ps, mark=False)
        doc.setModified(False)
        doc.clearUndoRedoStacks()
        self.path = Path(path)

    def save_file(self, path: str) -> None:
        low = path.lower()
        doc = self.edit.document()
        if low.endswith((".html", ".htm")):
            Path(path).write_text(doc.toHtml(), encoding="utf-8")
        elif low.endswith(".txt"):
            Path(path).write_text(doc.toPlainText(), encoding="utf-8")
        else:
            docx_io.save_docx(doc, path, self.ps)
        doc.setModified(False)
        self.path = Path(path)

    def export_pdf(self, path: str) -> None:
        w = QPdfWriter(path)
        w.setTitle(self.path.stem if self.path else "Document")
        printing.paint_document(w, self.edit.document(), self.ps)

    def print_to(self, printer) -> None:
        printing.paint_document(printer, self.edit.document(), self.ps)

    def print_doc(self):
        return self.edit.document()

    def page_setup(self) -> PageSetup:
        return self.ps

    @property
    def filters(self) -> str:
        return HTML_FILTER
