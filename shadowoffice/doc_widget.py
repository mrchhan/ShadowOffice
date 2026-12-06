"""The Word-style tab: formatting toolbars + a page-width editor on a grey desk."""
from __future__ import annotations

import json

import datetime as _dt
from pathlib import Path

from PySide6.QtCore import QSize, Qt, QTimer, Signal
from PySide6.QtGui import (QAction, QColor, QFont, QImage, QKeySequence, QPdfWriter, QTextBlockFormat, QTextCharFormat,
                           QTextCursor, QTextDocument, QTextDocumentFragment, QTextFormat, QTextImageFormat, QTextLength, QTextListFormat)
from PySide6.QtWidgets import (QCheckBox, QColorDialog, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFileDialog,
                               QFontComboBox, QFormLayout, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMenu, QMessageBox,
                               QTextEdit, QToolBar, QToolButton, QVBoxLayout, QWidget)

from . import docx_io, embed, printing
from .printing import PageSetup

SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72]
from . import docformats, docstyles, review
from .docedit import DocEdit
from . import spell as spellmod
STYLES = docstyles.NAMES
LINE_SPACINGS = [("Single", 100), ("1.15", 115), ("1.5", 150), ("Double", 200)]
HTML_FILTER = ("Word document (*.docx);;OpenDocument text (*.odt);;Rich Text (*.rtf);;Markdown (*.md);;HTML page (*.html);;Plain text (*.txt)")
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
        self.style_defs = docstyles.default_defs()
        self.comments: dict[str, dict] = {}
        self.spawn = None                     # set by the main window: opens a new document tab
        self.edit = DocEdit()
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
        self.reviewer = review.Reviewer(self.edit.document())
        self.edit.tracker = self.reviewer
        self.edit.follow_anchor.connect(self.edit.scrollToAnchor)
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
        self.toolbar3 = self._build_toolbar3()
        self.panel = self._build_panel()
        desk = QWidget()
        desk.setObjectName("desk")
        desk.setStyleSheet("#desk { background:#c9ced8; }")
        row = QHBoxLayout(desk)
        row.setContentsMargins(0, 14, 0, 0)
        row.addStretch(1)
        row.addWidget(self.edit)
        row.addStretch(1)
        row.addWidget(self.panel)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(self.toolbar)
        lay.addWidget(self.toolbar2)
        lay.addWidget(self.toolbar3)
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
            ("Picture…", self.insert_picture), ("PDF…", self.insert_pdf), ("Table or chart from spreadsheet…", self.insert_from_spreadsheet),
            ("Chart…", self.insert_chart), ("Link…", self.insert_link), ("Horizontal line", self.insert_rule),
            ("Page break", self.insert_page_break), ("Date", self.insert_date)])
        self._act(tb, "Page setup", self.page_setup_dialog, None, "Margins, orientation, header, footer, page numbers")
        self._act(tb, "Find…", self.show_find, "Ctrl+F", "Find and replace (Ctrl+F)")
        return tb

    # -- review toolbar ---------------------------------------------------------------------------------------
    def _build_toolbar3(self) -> QToolBar:
        tb = QToolBar("Review")
        tb.setMovable(False)
        self.a_spell = self._act(tb, "Spelling", self.toggle_spelling, None, "Underline misspelled words (right-click a word for suggestions)", True)
        self.a_spell.setChecked(True)
        self._menu_button(tb, "Language", [(n, lambda c=c: self.set_spell_language(c)) for n, c in spellmod.LANGUAGES.items()], "Spell-check language")
        tb.addSeparator()
        self.a_track = self._act(tb, "Track changes", self.toggle_tracking, None, "Record insertions and deletions so they can be accepted or rejected", True)
        self._menu_button(tb, "Review", [("Next change", self.next_change), ("-", None), ("Accept change", lambda: self.resolve(True, True)),
                                         ("Reject change", lambda: self.resolve(False, True)), ("Accept all", lambda: self.resolve(True)),
                                         ("Reject all", lambda: self.resolve(False))], "Accept or reject tracked changes")
        self._act(tb, "Comment", self.add_comment, None, "Add a comment to the selected text")
        self.a_panel = self._act(tb, "Comments panel", self.toggle_panel, None, "Show all comments", True)
        self._act(tb, "Footnote", self.add_footnote, None, "Insert a footnote at the cursor")
        self._menu_button(tb, "Contents", [("Insert table of contents", self.insert_toc), ("Update table of contents", self.update_toc)],
                          "Table of contents built from the headings")
        self._menu_button(tb, "Styles", [("Update style from selection", self.update_style)], "Redefine the paragraph style from your formatting")
        self._act(tb, "Refresh from spreadsheet", lambda: self.refresh_embedded(), None, "Update tables and charts that came from a spreadsheet")
        self._act(tb, "Mail merge", self.mail_merge, None, "Fill {{Field}} placeholders from a spreadsheet")
        return tb

    def _build_panel(self) -> QWidget:
        from PySide6.QtWidgets import QListWidget, QPushButton
        p = QWidget()
        p.setFixedWidth(250)
        p.setVisible(False)
        self.comment_list = QListWidget()
        self.comment_list.itemClicked.connect(self._goto_comment)
        edit, rem = QPushButton("Edit"), QPushButton("Delete")
        edit.clicked.connect(self.edit_comment)
        rem.clicked.connect(self.delete_comment)
        lay = QVBoxLayout(p)
        lay.setContentsMargins(6, 0, 6, 6)
        lay.addWidget(QLabel("Comments"))
        lay.addWidget(self.comment_list, 1)
        row = QHBoxLayout()
        row.addWidget(edit)
        row.addWidget(rem)
        lay.addLayout(row)
        return p

    def toggle_spelling(self) -> None:
        self.edit.set_spelling(self.a_spell.isChecked())

    def set_spell_language(self, code: str) -> None:
        self.edit.speller.set_language(code)
        self.edit.highlighter.rehighlight()

    def toggle_tracking(self) -> None:
        self.reviewer.on = self.a_track.isChecked()

    def resolve(self, accept: bool, current: bool = False) -> None:
        only = None
        if current:
            c = self.edit.textCursor()
            only = (c.selectionStart(), max(c.selectionEnd(), c.selectionStart() + 1))
        n = self.reviewer.resolve(accept, only)
        if not n and not self.reviewer.changes():
            QMessageBox.information(self, "Review", "There are no tracked changes.")

    def next_change(self) -> None:
        hit = self.reviewer.next_change(self.edit.textCursor().position())
        if hit is None:
            QMessageBox.information(self, "Review", "There are no tracked changes.")
            return
        c = self.edit.textCursor()
        c.setPosition(hit[0])
        c.setPosition(hit[1], QTextCursor.KeepAnchor)
        self.edit.setTextCursor(c)

    # comments
    def add_comment(self, text: str | None = None) -> None:
        import uuid
        cur = self.edit.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.WordUnderCursor)
        if not cur.hasSelection():
            QMessageBox.information(self, "Comment", "Select the text you want to comment on first.")
            return
        if text is None:
            text, ok = QInputDialog.getMultiLineText(self, "Comment", "Comment:")
            if not ok or not text.strip():
                return
        cid = uuid.uuid4().hex[:6]
        self.comments[cid] = {"author": self.reviewer.author, "text": text.strip(), "date": self.reviewer._now()}
        review.apply_comment(self.edit.document(), cur.selectionStart(), cur.selectionEnd(), cid)
        self._refresh_comments()
        self.panel.setVisible(True)
        self.a_panel.setChecked(True)

    def toggle_panel(self) -> None:
        self._refresh_comments()
        self.panel.setVisible(self.a_panel.isChecked())

    def _refresh_comments(self) -> None:
        self.comment_list.clear()
        rngs = review.comment_ranges(self.edit.document())
        from PySide6.QtWidgets import QListWidgetItem
        for cid, (a, b) in sorted(rngs.items(), key=lambda kv: kv[1]):
            info = self.comments.get(cid, {"author": "?", "text": ""})
            c = QTextCursor(self.edit.document())
            c.setPosition(a)
            c.setPosition(b, QTextCursor.KeepAnchor)
            it = QListWidgetItem(f"{info['author']}: {info['text']}\n   on “{c.selectedText()[:30]}”")
            it.setData(Qt.UserRole, cid)
            self.comment_list.addItem(it)

    def _goto_comment(self, item) -> None:
        a, b = review.comment_ranges(self.edit.document()).get(item.data(Qt.UserRole), (0, 0))
        c = self.edit.textCursor()
        c.setPosition(a)
        c.setPosition(b, QTextCursor.KeepAnchor)
        self.edit.setTextCursor(c)

    def edit_comment(self) -> None:
        it = self.comment_list.currentItem()
        if it is None:
            return
        cid = it.data(Qt.UserRole)
        text, ok = QInputDialog.getMultiLineText(self, "Comment", "Comment:", self.comments[cid]["text"])
        if ok and text.strip():
            self.comments[cid]["text"] = text.strip()
            self._refresh_comments()

    def delete_comment(self) -> None:
        it = self.comment_list.currentItem()
        if it is None:
            return
        cid = it.data(Qt.UserRole)
        review.clear_comment(self.edit.document(), cid)
        self.comments.pop(cid, None)
        self._refresh_comments()

    # footnotes
    def add_footnote(self, text: str | None = None) -> None:
        if text is None:
            text, ok = QInputDialog.getMultiLineText(self, "Footnote", "Footnote text:")
            if not ok or not text.strip():
                return
        review.insert_footnote(self.edit.document(), self.edit.textCursor(), text.strip().replace("\n", " "))

    # table of contents
    def page_of(self, block) -> int:
        y = self.edit.document().documentLayout().blockBoundingRect(block).top()
        return max(1, int(y / max(1, self.ps.content_px(DPI)[1])) + 1)

    def insert_toc(self) -> None:
        if not docstyles.headings(self.edit.document()):
            QMessageBox.information(self, "Table of contents", "Give some paragraphs a Heading style first (the Normal ▾ box in the toolbar).")
            return
        docstyles.build_toc(self.edit.document(), self.edit.textCursor(), self.page_of, self.ps.content_px(DPI)[0] - 8)

    def update_toc(self) -> None:
        if not docstyles.update_toc(self.edit.document(), self.page_of, self.ps.content_px(DPI)[0] - 8):
            QMessageBox.information(self, "Table of contents", "This document has no table of contents yet.")

    # mail merge
    def mail_merge(self) -> None:
        from . import merge
        from .embed_ui import default_range
        srcs = self._sources()
        if not srcs:
            QMessageBox.information(self, "Mail merge", "Open the spreadsheet with your records first (first row = field names).")
            return
        dlg = merge.MergeDialog(self, srcs, merge.placeholders(self.edit.document()), default_range)
        if dlg.exec() != QDialog.Accepted:
            return
        from .chart import parse_range_text
        src = srcs[dlg.src.currentIndex()]
        p = parse_range_text(dlg.rng.text(), src.model.name)
        if p is None:
            QMessageBox.warning(self, "Mail merge", "Enter a range such as A1:E20.")
            return
        _, r1, c1, r2, c2 = p
        heads, recs = merge.records_from(src.model, r1, c1, r2, c2)
        if not recs:
            QMessageBox.information(self, "Mail merge", "The range has no records below the field-name row.")
            return
        self.merge_records(recs, dlg.out.currentIndex(), dlg.name_col.text().strip())

    def merge_records(self, recs: list[dict], mode: int, name_col: str = "") -> None:
        from . import merge
        doc = self.edit.document()
        if mode == 0:
            out = merge.combine(doc, recs)
            w = self.spawn() if self.spawn else None
            if w is None:
                return
            w.edit.setDocument(out) if False else None
            cur = w.edit.textCursor()
            cur.insertFragment(QTextDocumentFragment(out))
            w.apply_setup(self.ps, mark=False)
            w.edit.document().setModified(True)
            return
        folder = QFileDialog.getExistingDirectory(self, "Save merged files in…")
        if not folder:
            return
        for i, rec in enumerate(recs, 1):
            base = merge.safe_name(rec.get(name_col, "") if name_col else "", f"Record {i}")
            filled = merge.fill(doc, rec)
            target = Path(folder) / (base + (".pdf" if mode == 1 else ".docx"))
            n = 2
            while target.exists():
                target = target.with_name(f"{base} ({n}){target.suffix}")
                n += 1
            if mode == 1:
                w = QPdfWriter(str(target))
                printing.paint_document(w, filled, self.ps)
            else:
                docx_io.save_docx(filled, target, self.ps)
        QMessageBox.information(self, "Mail merge", f"{len(recs)} file(s) saved in {folder}.")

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
        docstyles.apply_style(self.edit, name, self.style_defs)
        self.edit.setFocus()

    def update_style(self) -> None:
        """Redefine the current paragraph style from the text at the cursor (and restyle every paragraph that uses it)."""
        name = docstyles.block_style(self.edit.textCursor().block())
        docstyles.update_style_from_cursor(self.edit, name, self.style_defs)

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
        self.insert_image(img)

    def insert_image(self, img: QImage, link: dict | None = None) -> None:
        name = f"pic{id(img)}"
        self.edit.document().addResource(QTextDocument.ImageResource, name, img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        w = min(img.width(), int(self.ps.content_px(DPI)[0] * 0.9))
        fmt.setWidth(w)
        fmt.setHeight(img.height() * w / img.width())
        if link:
            fmt.setProperty(embed.PROP_LINK, json.dumps(link))
        self.edit.textCursor().insertImage(fmt)

    # -- embedding from the spreadsheet -----------------------------------------------------------------------
    workbooks = staticmethod(lambda: [])            # set by the main window: -> [(tab title, SheetWidget)]

    def _sources(self, with_table: bool = False):
        from .embed_ui import Source
        out = [Source(f"{title} — {m.name}", m, w) for title, w in self.workbooks() for m in w.book.models]
        if with_table:
            tabs = embed.doc_tables(self.edit.document())
            cur = self.edit.textCursor().currentTable()
            for i, t in enumerate(tabs):
                if cur is not None and t.firstPosition() == cur.firstPosition():
                    out.append(Source("This document — " + embed.table_label(i, t), embed.rows_to_model(embed.table_rows(t), "Table"), None))
        return out

    def insert_from_spreadsheet(self, chart_only: bool = False) -> None:
        from .chart import ChartDialog, ChartSpec, render_pixmap
        from .embed_ui import EmbedDialog
        from . import theme
        srcs = self._sources(with_table=chart_only)
        if not srcs:
            QMessageBox.information(self, "Insert from spreadsheet", "Open or create a spreadsheet tab first" + (", or click inside a table of this document." if chart_only else "."))
            return
        dlg = EmbedDialog(self, srcs, chart_only)
        if dlg.exec() != QDialog.Accepted:
            return
        src, (r1, c1, r2, c2), mode, idx = dlg.choice()
        m = src.model
        title = src.label.rsplit(" — ", 1)[0]
        if mode == "table":
            link = {"kind": "table", "wb": title, "sheet": m.name, "box": [r1, c1, r2, c2]} if src.widget is not None else None
            embed.insert_range_table(self.edit.textCursor(), m, r1, c1, r2, c2, link=link)
            return
        if mode == "existing":
            spec = m.charts[idx]
            self.insert_image(render_pixmap(src.model.book.model(spec.sheet) or m, spec, 1200, int(1200 * spec.h / max(spec.w, 1))).toImage(),
                              self._chart_link(title, spec) if src.widget is not None else None)
            return
        names = [x.name for x in m.book.models]
        spec = ChartSpec(sheet=m.name, r1=r1, c1=c1, r2=r2, c2=c2)
        cd = ChartDialog(self, spec, lambda n: m.book.model(n), names, False)
        cd.setWindowTitle("Chart to insert")
        if cd.exec() == QDialog.Accepted:
            s = cd.spec()
            self.insert_image(render_pixmap(m.book.model(s.sheet) or m, s, 1200, int(1200 * s.h / max(s.w, 1))).toImage(),
                              self._chart_link(title, s) if src.widget is not None else None)

    @staticmethod
    def _chart_link(title: str, spec) -> dict:
        from dataclasses import asdict
        return {"kind": "chart", "wb": title, "spec": asdict(spec)}

    def refresh_embedded(self, quiet: bool = False) -> tuple[int, int]:
        """Update every table and chart that was inserted from a spreadsheet with the spreadsheet's current numbers."""
        from .chart import ChartSpec, render_pixmap

        def find(link):
            wbs = self.workbooks()
            w = next((w for t, w in wbs if t == link.get("wb")), None)
            if w is None:
                return None
            return w.book.model(link["sheet"] if link["kind"] == "table" else link["spec"]["sheet"])

        def chart(link, model):
            spec = ChartSpec(**link["spec"])
            return render_pixmap(model, spec, 1200, int(1200 * spec.h / max(spec.w, 1))).toImage()
        ok, missing = embed.refresh_links(self.edit.document(), find, chart)
        if not quiet:
            QMessageBox.information(self, "Refresh from spreadsheet", f"{ok} table(s)/chart(s) updated." + (f" {missing} could not be updated because their spreadsheet is not open." if missing else "")
                                    if ok or missing else "This document has no tables or charts linked to a spreadsheet.")
        return ok, missing

    def insert_chart(self) -> None:
        self.insert_from_spreadsheet(chart_only=True)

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
        self.style_box.setCurrentIndex(STYLES.index(docstyles.block_style(self.edit.textCursor().block())))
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
            self.comments = {}
            ps = docx_io.load_docx(doc, path, self.comments)
        elif low.endswith((".html", ".htm")):
            doc.setHtml(Path(path).read_text(encoding="utf-8", errors="replace"))
        elif low.endswith(".odt"):
            doc.setHtml(docformats.odt_to_html(path))
            self._style_headings()
        elif low.endswith(".rtf"):
            doc.setPlainText(docformats.read_rtf(path))
        elif low.endswith((".md", ".markdown")):
            doc.setMarkdown(Path(path).read_text(encoding="utf-8", errors="replace"))
            self._style_headings()
        elif low.endswith(".pdf"):
            doc.setHtml(docformats.pdf_to_html(path))
            self._style_headings()
        else:
            doc.setPlainText(Path(path).read_text(encoding="utf-8", errors="replace"))
        self.apply_setup(ps, mark=False)
        doc.setModified(False)
        doc.clearUndoRedoStacks()
        self.path = Path(path)
        self._refresh_comments()

    def _style_headings(self) -> None:
        """Give headings imported from other formats the same look as the style box produces."""
        doc = self.edit.document()
        blk = doc.begin()
        while blk.isValid():
            lvl = blk.blockFormat().headingLevel()
            if 1 <= lvl <= 4:
                docstyles.style_block(QTextCursor(blk), f"Heading {lvl}", self.style_defs)
            blk = blk.next()
        f = QTextCharFormat()
        f.setFontFamilies([self.edit.document().defaultFont().family()])
        c = QTextCursor(doc)
        c.select(QTextCursor.Document)
        c.mergeCharFormat(f)

    def insert_pdf(self, path: str | None = None, mode: str | None = None) -> None:
        """Insert a PDF: its pages as pictures, or its text as editable paragraphs."""
        if not path:
            path, _ = QFileDialog.getOpenFileName(self, "Insert PDF", "", "PDF (*.pdf)")
        if not path:
            return
        if mode is None:
            mode, ok = QInputDialog.getItem(self, "Insert PDF", "Insert as:", ["Editable text (best effort)", "Pages as pictures"], 0, False)
            if not ok:
                return
        cur = self.edit.textCursor()
        if mode.startswith("Pages"):
            for i, img in enumerate(docformats.pdf_pages_as_images(path)):
                if i:
                    cur.insertBlock()
                self.edit.setTextCursor(cur)
                self.insert_image(img)
                cur = self.edit.textCursor()
        else:
            tmp = QTextDocument()
            tmp.setHtml(docformats.pdf_to_html(path))
            cur.insertFragment(QTextDocumentFragment(tmp))
            self._style_headings()

    recovery_ext = ".docx"

    def snapshot(self, path: str) -> None:
        docx_io.save_docx(self.edit.document(), path, self.ps, self.comments)

    def mark_modified(self) -> None:
        self.edit.document().setModified(True)
        self.changed.emit()

    def save_file(self, path: str) -> None:
        low = path.lower()
        doc = self.edit.document()
        if low.endswith((".html", ".htm")):
            Path(path).write_text(doc.toHtml(), encoding="utf-8")
        elif low.endswith(".txt"):
            Path(path).write_text(doc.toPlainText(), encoding="utf-8")
        elif low.endswith(".odt"):
            docformats.write_odt(doc, path)
        elif low.endswith(".rtf"):
            docformats.write_rtf(doc, path)
        elif low.endswith((".md", ".markdown")):
            Path(path).write_text(doc.toMarkdown(), encoding="utf-8")
        else:
            docx_io.save_docx(doc, path, self.ps, self.comments)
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
