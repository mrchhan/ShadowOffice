"""Review tools for documents: tracked changes, comments and footnotes. Everything is stored as properties on the text itself, so
copy / paste and undo keep working; docx_io turns the same properties into real Word insertions, deletions and comments."""
from __future__ import annotations

import datetime as _dt
import getpass

from PySide6.QtCore import QObject, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QTextCharFormat, QTextCursor, QTextDocument, QTextFormat

PROP_REV = QTextFormat.UserProperty + 20          # char: "ins|author|iso|orig_fg|orig_underline" or "del|..."
PROP_CMT = QTextFormat.UserProperty + 21          # char: comment id
PROP_FN = QTextFormat.UserProperty + 22           # char: footnote reference id
PROP_FNBLOCK = QTextFormat.UserProperty + 23      # block: footnote id (note paragraph) or "head"
INS_COLOR, DEL_COLOR, CMT_BG = "#1a56db", "#d92d20", "#fff3a3"


def default_author() -> str:
    try:
        return getpass.getuser().replace(".", " ").title() or "Author"
    except Exception:
        return "Author"


def mark_format(cf: QTextCharFormat, kind: str, author: str, when: str) -> QTextCharFormat:
    """Return cf styled as a tracked insertion / deletion (original look is remembered inside the property)."""
    out = QTextCharFormat(cf)
    fg = cf.foreground().color().name() if cf.foreground().style() != Qt.NoBrush else ""
    out.setProperty(PROP_REV, f"{kind}|{author}|{when}|{fg}|{int(cf.fontUnderline())}|{int(cf.fontStrikeOut())}")
    out.setForeground(QColor(INS_COLOR if kind == "ins" else DEL_COLOR))
    if kind == "ins":
        out.setFontUnderline(True)
    else:
        out.setFontStrikeOut(True)
    return out


def rev_info(cf: QTextCharFormat):
    v = cf.property(PROP_REV)
    if not v or not isinstance(v, str):
        return None
    kind, author, when, fg, ul, st = (v.split("|") + ["", "", "", "", "0", "0"])[:6]
    return kind, author, when, fg, ul == "1", st == "1"


def original_format(cf: QTextCharFormat) -> QTextCharFormat:
    """The format without the tracked-change styling (for docx export and for accepting a change)."""
    info = rev_info(cf)
    out = QTextCharFormat(cf)
    if info:
        kind, _, _, fg, ul, st = info
        if fg:
            out.setForeground(QColor(fg))
        else:
            out.clearForeground()
        out.setFontUnderline(ul)
        out.setFontStrikeOut(st)
        out.setProperty(PROP_REV, "")
    return out


class Reviewer(QObject):
    """Tracked changes for one document."""

    def __init__(self, doc: QTextDocument) -> None:
        super().__init__(doc)
        self.doc = doc
        self.on = False
        self.author = default_author()
        self._busy = False
        doc.contentsChange.connect(self._changed)

    def _now(self) -> str:
        return _dt.datetime.now().replace(microsecond=0).isoformat()

    # -- typing is recorded as insertion ---------------------------------------------------------------------
    def _changed(self, pos: int, removed: int, added: int) -> None:
        if not self.on or self._busy or added <= 0:
            return
        self._busy = True
        try:
            cur = QTextCursor(self.doc)
            when = self._now()
            for start, end, cf in self._fragments(pos, pos + added):
                if rev_info(cf) or cf.isImageFormat() and False:
                    continue
                c = QTextCursor(self.doc)
                c.setPosition(start)
                c.setPosition(end, QTextCursor.KeepAnchor)
                c.setCharFormat(mark_format(cf, "ins", self.author, when))
        finally:
            self._busy = False

    def _fragments(self, a: int, b: int):
        out = []
        block = self.doc.findBlock(a)
        while block.isValid() and block.position() < b:
            it = block.begin()
            while not it.atEnd():
                f = it.fragment()
                it += 1
                s, e = max(f.position(), a), min(f.position() + f.length(), b)
                if s < e:
                    out.append((s, e, f.charFormat()))
            block = block.next()
        return out

    # -- deleting is recorded as deletion ------------------------------------------------------------------------
    def delete_selection(self, cur: QTextCursor, backwards: bool) -> None:
        if not cur.hasSelection():
            if backwards:
                if cur.atStart():
                    return
                cur.movePosition(QTextCursor.PreviousCharacter, QTextCursor.KeepAnchor)
            else:
                if cur.atEnd():
                    return
                cur.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
        a, b = cur.selectionStart(), cur.selectionEnd()
        when = self._now()
        self._busy = True
        self.doc.blockSignals(False)
        try:
            cur.beginEditBlock()
            for s, e, cf in reversed(self._fragments(a, b)):
                info = rev_info(cf)
                c = QTextCursor(self.doc)
                c.setPosition(s)
                c.setPosition(e, QTextCursor.KeepAnchor)
                if info and info[0] == "del":
                    continue
                if info and info[0] == "ins" and info[1] == self.author:
                    c.removeSelectedText()                         # deleting your own tracked insertion just removes it
                else:
                    c.setCharFormat(mark_format(cf, "del", self.author, when))
            cur.endEditBlock()
        finally:
            self._busy = False
        cur.clearSelection()
        cur.setPosition(a if backwards else min(b, self.doc.characterCount() - 1))

    # -- review -------------------------------------------------------------------------------------------------
    def changes(self) -> list[tuple[int, int, str, str, str]]:
        """-> [(start, end, kind, author, when)] in document order (neighbouring pieces by one author are merged)."""
        out = []
        block = self.doc.begin()
        while block.isValid():
            it = block.begin()
            while not it.atEnd():
                f = it.fragment()
                it += 1
                info = rev_info(f.charFormat())
                if info:
                    s, e = f.position(), f.position() + f.length()
                    if out and out[-1][2] == info[0] and out[-1][3] == info[1] and out[-1][1] == s:
                        out[-1] = (out[-1][0], e, info[0], info[1], info[2])
                    else:
                        out.append((s, e, info[0], info[1], info[2]))
            block = block.next()
        return out

    def resolve(self, accept: bool, only: tuple[int, int] | None = None) -> int:
        n = 0
        self._busy = True
        try:
            for s, e, kind, _, _ in reversed(self.changes()):
                if only is not None and not (s <= only[0] < e or only[0] <= s < only[1]):
                    continue
                c = QTextCursor(self.doc)
                c.setPosition(s)
                c.setPosition(e, QTextCursor.KeepAnchor)
                keep = (kind == "ins") == accept
                if keep:                                               # the text stays; drop the marking
                    pieces = self._fragments(s, e)
                    c.beginEditBlock()
                    for ps, pe, cf in pieces:
                        pc = QTextCursor(self.doc)
                        pc.setPosition(ps)
                        pc.setPosition(pe, QTextCursor.KeepAnchor)
                        pc.setCharFormat(original_format(cf))
                    c.endEditBlock()
                else:
                    c.removeSelectedText()
                n += 1
        finally:
            self._busy = False
        return n

    def next_change(self, after: int) -> tuple[int, int] | None:
        ch = self.changes()
        for s, e, *_ in ch:
            if s > after:
                return s, e
        return (ch[0][0], ch[0][1]) if ch else None


# ---------------------------------------------------------------------------------------------------- comments
def comment_ranges(doc: QTextDocument) -> dict[str, tuple[int, int]]:
    out: dict[str, list[int]] = {}
    block = doc.begin()
    while block.isValid():
        it = block.begin()
        while not it.atEnd():
            f = it.fragment()
            it += 1
            cid = f.charFormat().property(PROP_CMT)
            if cid and isinstance(cid, str):
                s, e = f.position(), f.position() + f.length()
                out[cid] = [min(out[cid][0], s), max(out[cid][1], e)] if cid in out else [s, e]
        block = block.next()
    return {k: (v[0], v[1]) for k, v in out.items()}


def apply_comment(doc: QTextDocument, a: int, b: int, cid: str) -> None:
    c = QTextCursor(doc)
    c.setPosition(a)
    c.setPosition(b, QTextCursor.KeepAnchor)
    cf = QTextCharFormat()
    cf.setProperty(PROP_CMT, cid)
    cf.setBackground(QBrush(QColor(CMT_BG)))
    c.mergeCharFormat(cf)


def clear_comment(doc: QTextDocument, cid: str) -> None:
    rng = comment_ranges(doc).get(cid)
    if not rng:
        return
    c = QTextCursor(doc)
    c.setPosition(rng[0])
    c.setPosition(rng[1], QTextCursor.KeepAnchor)
    cf = QTextCharFormat()
    cf.setProperty(PROP_CMT, "")
    cf.clearBackground()
    c.mergeCharFormat(cf)


# ---------------------------------------------------------------------------------------------------- footnotes
def _refs(doc: QTextDocument) -> list[tuple[int, int, str]]:
    out = []
    block = doc.begin()
    while block.isValid():
        it = block.begin()
        while not it.atEnd():
            f = it.fragment()
            it += 1
            fid = f.charFormat().property(PROP_FN)
            if fid and isinstance(fid, str):
                out.append((f.position(), f.position() + f.length(), fid))
        block = block.next()
    return out


def insert_footnote(doc: QTextDocument, cursor: QTextCursor, text: str) -> None:
    """Superscript number at the cursor, the note itself in a Footnotes section at the end of the document."""
    import uuid
    fid = uuid.uuid4().hex[:8]
    ref = QTextCharFormat()
    ref.setVerticalAlignment(QTextCharFormat.AlignSuperScript)
    ref.setProperty(PROP_FN, fid)
    cursor.insertText("0", ref)
    end = QTextCursor(doc)
    end.movePosition(QTextCursor.End)
    if not any(b.blockFormat().property(PROP_FNBLOCK) == "head" for b in _blocks(doc)):
        end.insertBlock()
        from PySide6.QtGui import QTextBlockFormat
        hf = QTextBlockFormat()
        hf.setProperty(PROP_FNBLOCK, "head")
        end.setBlockFormat(hf)
        hc = QTextCharFormat()
        hc.setFontPointSize(10)
        hc.setFontWeight(QFont.Bold)
        end.insertText("Footnotes", hc)
    from PySide6.QtGui import QTextBlockFormat
    end.insertBlock()
    nf = QTextBlockFormat()
    nf.setProperty(PROP_FNBLOCK, fid)
    end.setBlockFormat(nf)
    nc = QTextCharFormat()
    nc.setFontPointSize(9)
    end.insertText("0. " + text, nc)
    renumber_footnotes(doc)


def _blocks(doc):
    b = doc.begin()
    while b.isValid():
        yield b
        b = b.next()


def renumber_footnotes(doc: QTextDocument) -> None:
    refs = sorted(_refs(doc))
    notes = {b.blockFormat().property(PROP_FNBLOCK): b for b in _blocks(doc)
             if b.blockFormat().property(PROP_FNBLOCK) not in (None, "", "head")}
    order = []
    for _, _, fid in refs:
        if fid not in order:
            order.append(fid)
    for n, fid in enumerate(order, 1):
        for a, b, rid in sorted(_refs(doc), reverse=True):
            if rid == fid:
                c = QTextCursor(doc)
                c.setPosition(a)
                c.setPosition(b, QTextCursor.KeepAnchor)
                if c.selectedText() != str(n):
                    fmt = c.charFormat()
                    c.insertText(str(n), fmt)
        blk = notes.get(fid)
        if blk is not None and blk.isValid():
            txt = blk.text()
            body = txt.split(". ", 1)[1] if ". " in txt[:6] else txt
            c = QTextCursor(blk)
            c.movePosition(QTextCursor.StartOfBlock)
            c.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
            fmt = QTextCharFormat()
            fmt.setFontPointSize(9)
            c.insertText(f"{n}. {body}", fmt)
    for fid, blk in notes.items():                                    # notes whose reference was deleted
        if fid not in order and blk.isValid():
            c = QTextCursor(blk)
            c.select(QTextCursor.BlockUnderCursor)
            c.removeSelectedText()
    if not order:                                                     # no notes left: drop the heading as well
        for b in list(_blocks(doc)):
            if b.blockFormat().property(PROP_FNBLOCK) == "head":
                c = QTextCursor(b)
                c.select(QTextCursor.BlockUnderCursor)
                c.removeSelectedText()
                c.select(QTextCursor.LineUnderCursor)
                c.removeSelectedText()
