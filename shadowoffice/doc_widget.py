"""The Word-style tab: formatting toolbar + page-like rich text editor."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QMarginsF, QSizeF, Qt, Signal
from PySide6.QtGui import (QAction, QColor, QFont, QImage, QKeySequence, QPageLayout, QPageSize, QPdfWriter,
                           QTextBlockFormat, QTextCharFormat, QTextCursor, QTextDocument, QTextImageFormat,
                           QTextListFormat)
from PySide6.QtWidgets import (QColorDialog, QComboBox, QFileDialog, QFontComboBox, QInputDialog, QMessageBox, QTextEdit,
                               QToolBar, QVBoxLayout, QWidget)

from . import docx_io

SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72]
STYLES = ["Normal", "Heading 1", "Heading 2", "Heading 3"]
HTML_FILTER = "Word document (*.docx);;HTML page (*.html);;Plain text (*.txt)"


class DocWidget(QWidget):
    changed = Signal()
    kind = "doc"

    def __init__(self) -> None:
        super().__init__()
        self.path: Path | None = None
        self.edit = QTextEdit()
        self.edit.setAcceptRichText(True)
        self.edit.setFrameShape(QTextEdit.NoFrame)
        base = QFont(docx_io.DEFAULT_FONT, docx_io.DEFAULT_PT)
        if not QFont(docx_io.DEFAULT_FONT).exactMatch():
            base = QFont("Arial", docx_io.DEFAULT_PT)
        self.edit.document().setDefaultFont(base)
        self.edit.setFont(base)
        self.edit.setStyleSheet("QTextEdit { background:#ffffff; color:#111111; padding:24px 64px; }")
        self.edit.setLineWrapMode(QTextEdit.WidgetWidth)
        self.edit.document().modificationChanged.connect(lambda *_: self.changed.emit())
        self.edit.cursorPositionChanged.connect(self._sync)
        self.edit.currentCharFormatChanged.connect(lambda *_: self._sync())
        self.toolbar = self._build_toolbar()
        self.toolbar2 = self._build_toolbar2()
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(self.toolbar)
        lay.addWidget(self.toolbar2)
        lay.addWidget(self.edit, 1)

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
        for a, css in ((self.a_bold, "font-weight:bold"), (self.a_italic, "font-style:italic"),
                       (self.a_under, "text-decoration:underline"), (self.a_strike, "text-decoration:line-through")):
            tb.widgetForAction(a).setStyleSheet(css)
        self._act(tb, "Text colour", self.text_color)
        self._act(tb, "Highlight", self.highlight)
        return tb

    def _build_toolbar2(self) -> QToolBar:
        tb = QToolBar("Paragraph")
        tb.setMovable(False)
        self.a_left = self._act(tb, "Left", lambda: self.align(Qt.AlignLeft), "Ctrl+L", "Align left", True)
        self.a_center = self._act(tb, "Center", lambda: self.align(Qt.AlignHCenter), "Ctrl+E", "Centre", True)
        self.a_right = self._act(tb, "Right", lambda: self.align(Qt.AlignRight), "Ctrl+R", "Align right", True)
        self.a_just = self._act(tb, "Justify", lambda: self.align(Qt.AlignJustify), "Ctrl+J", "Justify", True)
        tb.addSeparator()
        self._act(tb, "• Bullets", lambda: self.make_list(QTextListFormat.ListDisc))
        self._act(tb, "1. Numbers", lambda: self.make_list(QTextListFormat.ListDecimal))
        self._act(tb, "→ Indent", lambda: self.indent(1))
        self._act(tb, "← Outdent", lambda: self.indent(-1))
        tb.addSeparator()
        self._act(tb, "Table…", self.insert_table)
        self._act(tb, "Picture…", self.insert_picture)
        self._act(tb, "Link…", self.insert_link)
        self._act(tb, "Line", self.insert_rule, None, "Horizontal line")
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
        else:
            self._merge(lambda f: f.setFontStrikeOut(not cf.fontStrikeOut()))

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

    def align(self, a) -> None:
        self.edit.setAlignment(a)
        self._sync()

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

    def insert_table(self) -> None:
        rows, ok = QInputDialog.getInt(self, "Table", "Rows:", 3, 1, 100)
        if not ok:
            return
        cols, ok = QInputDialog.getInt(self, "Table", "Columns:", 3, 1, 20)
        if not ok:
            return
        cur = self.edit.textCursor()
        table = cur.insertTable(rows, cols)
        tf = table.format()
        tf.setBorder(1)
        tf.setBorderCollapse(True)
        tf.setCellPadding(4)
        table.setFormat(tf)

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
        w = min(img.width(), 480)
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
        fmt.setForeground(QColor("#1a5fd0"))
        fmt.setFontUnderline(True)
        cur.insertText(text, fmt)

    def insert_rule(self) -> None:
        self.edit.textCursor().insertHtml("<hr/>")

    def _sync(self) -> None:
        cf = self.edit.currentCharFormat()
        for a, v in ((self.a_bold, cf.fontWeight() > QFont.Normal), (self.a_italic, cf.fontItalic()),
                     (self.a_under, cf.fontUnderline()), (self.a_strike, cf.fontStrikeOut())):
            a.setChecked(bool(v))
        al = self.edit.alignment()
        for a, k in ((self.a_left, Qt.AlignLeft), (self.a_center, Qt.AlignHCenter), (self.a_right, Qt.AlignRight),
                     (self.a_just, Qt.AlignJustify)):
            a.setChecked(bool(al & k))
        self.style_box.setCurrentIndex(min(self.edit.textCursor().blockFormat().headingLevel(), 3))
        fam = cf.fontFamilies()
        if fam:
            self.font_box.setCurrentFont(QFont(fam[0] if isinstance(fam, list) else cf.fontFamily()))
        pt = cf.fontPointSize()
        if pt > 0 and not self.size_box.lineEdit().hasFocus():
            self.size_box.setCurrentText(f"{pt:g}")

    # -- stats ------------------------------------------------------------------------------------------------
    def word_count(self) -> int:
        return len(self.edit.toPlainText().split())

    # -- files ------------------------------------------------------------------------------------------------
    @property
    def modified(self) -> bool:
        return self.edit.document().isModified()

    def open_file(self, path: str) -> None:
        low = path.lower()
        doc = self.edit.document()
        if low.endswith(".docx"):
            docx_io.load_docx(doc, path)
        elif low.endswith((".html", ".htm")):
            doc.setHtml(Path(path).read_text(encoding="utf-8", errors="replace"))
        else:
            doc.setPlainText(Path(path).read_text(encoding="utf-8", errors="replace"))
        doc.setModified(False)
        doc.clearUndoRedoStacks()
        self.path = Path(path)

    def save_file(self, path: str) -> None:
        low = path.lower()
        doc = self.edit.document()
        if low.endswith(".html") or low.endswith(".htm"):
            Path(path).write_text(doc.toHtml(), encoding="utf-8")
        elif low.endswith(".txt"):
            Path(path).write_text(doc.toPlainText(), encoding="utf-8")
        else:
            docx_io.save_docx(doc, path)
        doc.setModified(False)
        self.path = Path(path)

    def export_pdf(self, path: str) -> None:
        w = QPdfWriter(path)
        w.setPageSize(QPageSize(QPageSize.A4))
        w.setPageMargins(QMarginsF(20, 20, 20, 20), QPageLayout.Millimeter)
        w.setTitle(self.path.stem if self.path else "Document")
        doc = self.edit.document().clone()
        doc.setPageSize(QSizeF(w.width(), w.height()))
        doc.print_(w)

    def print_to(self, printer) -> None:
        self.edit.document().print_(printer)

    @property
    def filters(self) -> str:
        return HTML_FILTER
