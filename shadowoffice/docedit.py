"""The text editor itself: spell-check menu, Ctrl+click on in-document links, and tracked-change typing."""
from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QTextCursor
from PySide6.QtWidgets import QMenu, QTextEdit

from . import spell


class DocEdit(QTextEdit):
    follow_anchor = Signal(str)

    def __init__(self) -> None:
        super().__init__()
        self.speller = spell.Speller()
        self.highlighter = spell.SpellHighlighter(self.document(), self.speller)
        self.tracker = None                                # object with .on, .delete_selection(cursor)

    # -- spelling ------------------------------------------------------------------------------------------
    def set_spelling(self, on: bool) -> None:
        self.highlighter.on = on
        self.highlighter.rehighlight()

    def contextMenuEvent(self, ev):                                        # noqa: N802
        menu = self.createStandardContextMenu()
        cur = self.cursorForPosition(ev.pos())
        cur.select(QTextCursor.WordUnderCursor)
        word = cur.selectedText()
        if self.highlighter.on and word and self.speller.is_wrong(word) and spell.WORD.fullmatch(word):
            first = menu.actions()[0] if menu.actions() else None
            sugg = self.speller.suggestions(word)
            items = []
            for s in sugg:
                a = menu.addAction(s)
                a.triggered.connect(lambda _=False, s=s, c=QTextCursor(cur): self._replace(c, s))
                f = a.font()
                f.setBold(True)
                a.setFont(f)
                items.append(a)
            if not sugg:
                a = menu.addAction("(no suggestions)")
                a.setEnabled(False)
                items.append(a)
            add = menu.addAction(f"Add “{word}” to dictionary")
            add.triggered.connect(lambda: (self.speller.learn(word), self.highlighter.rehighlight()))
            ign = menu.addAction("Ignore")
            ign.triggered.connect(lambda: (self.speller.extra.add(word.lower()), self.speller._cache.pop(word.lower(), None), self.highlighter.rehighlight()))
            items += [add, ign]
            sep = QMenu().addSeparator()
            for a in items:
                menu.removeAction(a)
                menu.insertAction(first, a)
            menu.insertSeparator(first)
        menu.exec(ev.globalPos())

    @staticmethod
    def _replace(cur: QTextCursor, text: str) -> None:
        cur.insertText(text)

    # -- links inside the document (table of contents) ------------------------------------------------------
    def mouseReleaseEvent(self, ev):                                       # noqa: N802
        if ev.button() == Qt.LeftButton and ev.modifiers() & Qt.ControlModifier:
            a = self.anchorAt(ev.pos())
            if a and a.startswith("#"):
                self.follow_anchor.emit(a[1:])
                return
        super().mouseReleaseEvent(ev)

    # -- tracked changes ------------------------------------------------------------------------------------
    def keyPressEvent(self, ev):                                           # noqa: N802
        t = self.tracker
        if t is not None and t.on:
            cur = self.textCursor()
            key = ev.key()
            if key in (Qt.Key_Backspace, Qt.Key_Delete) and not ev.modifiers() & Qt.ControlModifier:
                t.delete_selection(cur, backwards=key == Qt.Key_Backspace)
                self.setTextCursor(cur)
                return
            if cur.hasSelection() and ev.text() and ev.text().isprintable() and not ev.modifiers() & (Qt.ControlModifier | Qt.AltModifier):
                t.delete_selection(cur, backwards=False)
                self.setTextCursor(cur)
        super().keyPressEvent(ev)

    def insertFromMimeData(self, source):                                   # noqa: N802
        t = self.tracker
        if t is not None and t.on:
            cur = self.textCursor()
            if cur.hasSelection():
                t.delete_selection(cur, backwards=False)
                self.setTextCursor(cur)
        super().insertFromMimeData(source)
