"""Paragraph styles (Title, Subtitle, Headings, Quote, Caption) that can be redefined from the current text, and a table of
contents built from the headings."""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont, QTextBlockFormat, QTextCharFormat, QTextCursor, QTextDocument, QTextFormat, QTextOption

PROP_STYLE = QTextFormat.UserProperty + 24        # block: Title / Subtitle / Quote / Caption
PROP_TOC = QTextFormat.UserProperty + 25          # block: part of the table of contents
NAMES = ["Normal", "Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3", "Heading 4", "Quote", "Caption"]
EXTRA = {"Title", "Subtitle", "Quote", "Caption"}


def default_defs() -> dict[str, dict]:
    return {
        "Normal": dict(size=11, bold=False, italic=False, color="", align="left", left=0, bottom=6),
        "Title": dict(size=28, bold=True, italic=False, color="#1c2433", align="left", left=0, bottom=10),
        "Subtitle": dict(size=14, bold=False, italic=True, color="#5b667a", align="left", left=0, bottom=12),
        "Heading 1": dict(size=22, bold=True, italic=False, color="", align="left", left=0, bottom=8),
        "Heading 2": dict(size=17, bold=True, italic=False, color="", align="left", left=0, bottom=6),
        "Heading 3": dict(size=14, bold=True, italic=False, color="", align="left", left=0, bottom=4),
        "Heading 4": dict(size=12, bold=True, italic=False, color="", align="left", left=0, bottom=4),
        "Quote": dict(size=11, bold=False, italic=True, color="#4b5565", align="left", left=28, bottom=8),
        "Caption": dict(size=9, bold=False, italic=True, color="#5b667a", align="center", left=0, bottom=6),
    }


ALIGN = {"left": Qt.AlignLeft, "center": Qt.AlignHCenter, "right": Qt.AlignRight, "justify": Qt.AlignJustify}


def block_style(block) -> str:
    bf = block.blockFormat()
    s = bf.property(PROP_STYLE)
    if s and isinstance(s, str):
        return s
    lvl = bf.headingLevel()
    return f"Heading {lvl}" if 1 <= lvl <= 4 else "Normal"


def _char_format(d: dict) -> QTextCharFormat:
    cf = QTextCharFormat()
    cf.setFontPointSize(d["size"])
    cf.setFontWeight(QFont.Bold if d["bold"] else QFont.Normal)
    cf.setFontItalic(d["italic"])
    if d["color"]:
        cf.setForeground(QColor(d["color"]))
    else:
        cf.setForeground(QColor("#111111"))
    return cf


def style_block(cur: QTextCursor, name: str, defs: dict) -> None:
    """Apply a named style to the block under `cur` (block format + the look of the text in it)."""
    d = defs[name]
    bf = cur.blockFormat()
    bf.setHeadingLevel(int(name.split()[-1]) if name.startswith("Heading") else 0)
    bf.setProperty(PROP_STYLE, name if name in EXTRA else "")
    bf.setAlignment(ALIGN.get(d["align"], Qt.AlignLeft))
    bf.setLeftMargin(d["left"])
    bf.setBottomMargin(d["bottom"])
    cur.setBlockFormat(bf)
    sel = QTextCursor(cur)
    sel.movePosition(QTextCursor.StartOfBlock)
    sel.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
    sel.mergeCharFormat(_char_format(d))


def apply_style(edit, name: str, defs: dict) -> None:
    cur = edit.textCursor()
    cur.beginEditBlock()
    a, b = cur.selectionStart(), cur.selectionEnd()
    c = QTextCursor(edit.document())
    c.setPosition(a)
    blk = c.block()
    while blk.isValid() and blk.position() <= b:
        style_block(QTextCursor(blk), name, defs)
        blk = blk.next()
        if blk.isValid() and blk.position() > b:
            break
    cur.endEditBlock()
    edit.setTextCursor(cur)
    edit.mergeCurrentCharFormat(_char_format(defs[name]))


def update_style_from_cursor(edit, name: str, defs: dict) -> None:
    """Redefine `name` to look like the text at the cursor and restyle every paragraph that uses it."""
    cur = edit.textCursor()
    cf = cur.charFormat()
    bf = cur.blockFormat()
    inv = {v: k for k, v in ALIGN.items()}
    a = bf.alignment() & (Qt.AlignLeft | Qt.AlignHCenter | Qt.AlignRight | Qt.AlignJustify)
    d = defs[name]
    d.update(size=cf.fontPointSize() or d["size"], bold=cf.fontWeight() >= QFont.Bold, italic=cf.fontItalic(),
             color=cf.foreground().color().name() if cf.foreground().style() != Qt.NoBrush else "",
             align=next((inv[k] for k in inv if a & k), "left"), left=int(bf.leftMargin()), bottom=int(bf.bottomMargin()))
    doc = edit.document()
    blk = doc.begin()
    cur.beginEditBlock()
    while blk.isValid():
        if block_style(blk) == name:
            style_block(QTextCursor(blk), name, defs)
        blk = blk.next()
    cur.endEditBlock()


# ---------------------------------------------------------------------------------------------------- table of contents
def headings(doc: QTextDocument, levels: int = 3) -> list:
    out = []
    b = doc.begin()
    while b.isValid():
        lvl = b.blockFormat().headingLevel()
        if 1 <= lvl <= levels and b.text().strip() and not b.blockFormat().property(PROP_TOC):
            out.append(b)
        b = b.next()
    return out


def _toc_blocks(doc: QTextDocument) -> list:
    out, b = [], doc.begin()
    while b.isValid():
        if b.blockFormat().property(PROP_TOC):
            out.append(b)
        b = b.next()
    return out


def build_toc(doc: QTextDocument, cur: QTextCursor, page_of, width_px: int, levels: int = 3) -> int:
    """Write a table of contents after the paragraph at `cur`; page_of(block) -> page number. Returns the number of entries."""
    heads = headings(doc, levels)
    cur.beginEditBlock()
    for i, b in enumerate(heads):                                        # anchors the entries link to
        c = QTextCursor(b)
        c.setPosition(b.position())
        c.setPosition(b.position() + 1, QTextCursor.KeepAnchor)
        cf = QTextCharFormat()
        cf.setAnchor(True)
        cf.setAnchorNames([f"toc{i}"])
        c.mergeCharFormat(cf)
    info = [(b.text().strip(), b.blockFormat().headingLevel(), page_of(b)) for b in heads]
    if cur.block().text():                                               # work in an empty paragraph of our own
        cur.movePosition(QTextCursor.EndOfBlock)
        cur.insertBlock(QTextBlockFormat(), QTextCharFormat())
    title_fmt = QTextBlockFormat()
    title_fmt.setProperty(PROP_TOC, "title")
    cur.setBlockFormat(title_fmt)
    tcf = QTextCharFormat()
    tcf.setFontPointSize(16)
    tcf.setFontWeight(QFont.Bold)
    cur.insertText("Table of Contents", tcf)
    for i, (text, lvl, page) in enumerate(info):
        bf = QTextBlockFormat()
        bf.setProperty(PROP_TOC, "entry")
        bf.setLeftMargin(18 * (lvl - 1))
        bf.setBottomMargin(2)
        bf.setTabPositions([QTextOption.Tab(float(width_px), QTextOption.RightTab)])
        cur.insertBlock(bf, QTextCharFormat())
        ecf = QTextCharFormat()
        ecf.setFontPointSize(11)
        ecf.setAnchor(True)
        ecf.setAnchorHref(f"#toc{i}")
        cur.insertText(f"{text}\t{page}", ecf)
    end = QTextBlockFormat()
    end.setProperty(PROP_TOC, "end")
    cur.insertBlock(end, QTextCharFormat())
    cur.endEditBlock()
    return len(heads)


def update_toc(doc: QTextDocument, page_of, width_px: int) -> bool:
    old = _toc_blocks(doc)
    if not old:
        return False
    first, last = old[0], old[-1]
    cur = QTextCursor(doc)
    cur.beginEditBlock()
    cur.setPosition(first.position())
    cur.setPosition(last.position() + last.length() - 1, QTextCursor.KeepAnchor)
    cur.removeSelectedText()
    cur.setBlockFormat(QTextBlockFormat())
    cur.setCharFormat(QTextCharFormat())
    build_toc(doc, cur, page_of, width_px)
    cur.endEditBlock()
    return True
