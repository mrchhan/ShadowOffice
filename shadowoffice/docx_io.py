"""Convert between a QTextDocument and a .docx file (python-docx). Covers what the editor can express: headings,
paragraph alignment, bold / italic / underline / strike, font + size + colour, bullet and numbered lists, tables and
inline pictures. Anything else in an opened .docx (text boxes, tracked changes, ...) is ignored rather than guessed at."""
from __future__ import annotations

import io
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, Qt
from PySide6.QtGui import (QColor, QFont, QImage, QTextBlockFormat, QTextCharFormat, QTextCursor, QTextDocument,
                           QTextImageFormat, QTextListFormat)

HEADING_PT = {1: 22, 2: 17, 3: 14, 4: 12, 5: 11, 6: 10}
ALIGN_TO_DOCX = {Qt.AlignLeft: WD_ALIGN_PARAGRAPH.LEFT, Qt.AlignHCenter: WD_ALIGN_PARAGRAPH.CENTER,
                 Qt.AlignRight: WD_ALIGN_PARAGRAPH.RIGHT, Qt.AlignJustify: WD_ALIGN_PARAGRAPH.JUSTIFY}
DOCX_TO_ALIGN = {WD_ALIGN_PARAGRAPH.CENTER: Qt.AlignHCenter, WD_ALIGN_PARAGRAPH.RIGHT: Qt.AlignRight,
                 WD_ALIGN_PARAGRAPH.JUSTIFY: Qt.AlignJustify}
DEFAULT_FONT, DEFAULT_PT = "Calibri", 11


# ----------------------------------------------------------------------------------------------- export
def _image_bytes(doc: QTextDocument, name: str) -> bytes | None:
    res = doc.resource(QTextDocument.ImageResource, name)
    img = QImage()
    if isinstance(res, QImage):
        img = res
    elif res is not None and hasattr(res, "toImage"):
        img = res.toImage()
    if img.isNull():
        img = QImage(name.replace("file:///", "").replace("file://", ""))
    if img.isNull():
        return None
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.WriteOnly)
    img.save(buf, "PNG")
    return bytes(ba)


def _write_runs(par, block, doc: QTextDocument) -> None:
    it = block.begin()
    while not it.atEnd():
        frag = it.fragment()
        it += 1
        if not frag.isValid():
            continue
        cf: QTextCharFormat = frag.charFormat()
        if cf.isImageFormat():
            imf = cf.toImageFormat()
            data = _image_bytes(doc, imf.name())
            if data:
                w = imf.width()
                run = par.add_run()
                if w:
                    run.add_picture(io.BytesIO(data), width=Pt(min(w * 0.75, 460)))
                else:
                    run.add_picture(io.BytesIO(data), width=Pt(300))
            continue
        txt = frag.text().replace(" ", "\n").replace(" ", " ")
        if not txt:
            continue
        run = par.add_run(txt)
        f = cf.font()
        run.bold = f.bold() or None
        run.italic = f.italic() or None
        run.underline = f.underline() or None
        run.font.strike = f.strikeOut() or None
        fam = cf.fontFamilies()
        fam = (fam[0] if isinstance(fam, list) and fam else f.family()) or DEFAULT_FONT
        run.font.name = fam
        pt = cf.fontPointSize() or f.pointSizeF()
        if pt and pt > 0:
            run.font.size = Pt(pt)
        if cf.foreground().style() != Qt.NoBrush:
            c = cf.foreground().color()
            if c.isValid() and c != QColor(0, 0, 0):
                run.font.color.rgb = RGBColor(c.red(), c.green(), c.blue())


def _write_block(d: Document, block, doc: QTextDocument, container=None) -> None:
    bf: QTextBlockFormat = block.blockFormat()
    lst = block.textList()
    style = None
    if lst is not None:
        style = "List Number" if lst.format().style() in (QTextListFormat.ListDecimal, QTextListFormat.ListLowerAlpha,
                                                          QTextListFormat.ListUpperAlpha) else "List Bullet"
    lvl = bf.headingLevel()
    target = container if container is not None else d
    if lvl:
        par = target.add_paragraph(style=f"Heading {min(lvl, 6)}") if container is None else target.add_paragraph()
    elif style:
        par = target.add_paragraph(style=style)
    else:
        par = target.add_paragraph()
    a = bf.alignment() & (Qt.AlignLeft | Qt.AlignHCenter | Qt.AlignRight | Qt.AlignJustify)
    for k, v in ALIGN_TO_DOCX.items():
        if a & k:
            par.alignment = v
            break
    _write_runs(par, block, doc)


def _write_table(d: Document, table, doc: QTextDocument) -> None:
    t = d.add_table(rows=table.rows(), cols=table.columns())
    t.style = "Table Grid"
    for r in range(table.rows()):
        for c in range(table.columns()):
            cell = table.cellAt(r, c)
            tc = t.cell(r, c)
            first = True
            it = cell.begin()
            while not it.atEnd():
                blk = it.currentBlock()
                it += 1
                if not blk.isValid():
                    continue
                par = tc.paragraphs[0] if first else tc.add_paragraph()
                first = False
                _write_runs(par, blk, doc)


def save_docx(doc: QTextDocument, path: str | Path) -> None:
    d = Document()
    st = d.styles["Normal"]
    st.font.name, st.font.size = DEFAULT_FONT, Pt(DEFAULT_PT)
    for lv, pt in HEADING_PT.items():
        try:
            d.styles[f"Heading {lv}"].font.size = Pt(pt)
        except KeyError:
            pass
    from PySide6.QtGui import QTextFrame, QTextTable

    def walk(frame):
        it = frame.begin()
        while not it.atEnd():
            blk = it.currentBlock()
            child = it.currentFrame()
            it += 1
            if child is not None:
                if isinstance(child, QTextTable):
                    _write_table(d, child, doc)
                continue
            if blk.isValid():
                _write_block(d, blk, doc)
    walk(doc.rootFrame())
    d.save(str(path))


# ----------------------------------------------------------------------------------------------- import
def _fmt_for_run(run, par_style: str) -> QTextCharFormat:
    cf = QTextCharFormat()
    f = QFont(run.font.name or DEFAULT_FONT)
    size = run.font.size.pt if run.font.size else None
    if par_style.startswith("Heading"):
        try:
            lv = int(par_style.split()[-1])
        except ValueError:
            lv = 1
        size = size or HEADING_PT.get(lv, 12)
        f.setBold(True)
    f.setPointSizeF(size or DEFAULT_PT)
    if run.bold:
        f.setBold(True)
    if run.bold is False:
        f.setBold(False)
    f.setItalic(bool(run.italic))
    f.setUnderline(bool(run.underline))
    f.setStrikeOut(bool(run.font.strike))
    cf.setFont(f)
    try:
        rgb = run.font.color.rgb
        if rgb is not None:
            cf.setForeground(QColor(f"#{rgb}"))
    except Exception:
        pass
    return cf


def _insert_runs(cur: QTextCursor, par, doc: QTextDocument, counter: list[int]) -> None:
    style = par.style.name if par.style is not None else ""
    for run in par.runs:
        blips = run._r.xpath(".//a:blip/@r:embed")
        if blips:
            try:
                blob = par.part.related_parts[blips[0]].blob
            except KeyError:
                blob = None
            img = QImage.fromData(blob) if blob else QImage()
            if not img.isNull():
                counter[0] += 1
                name = f"img{counter[0]}"
                doc.addResource(QTextDocument.ImageResource, name, img)
                fmt = QTextImageFormat()
                fmt.setName(name)
                w = min(img.width(), 560)
                fmt.setWidth(w)
                fmt.setHeight(img.height() * w / img.width())
                cur.insertImage(fmt)
        if run.text:
            cur.insertText(run.text.replace("\t", "    "), _fmt_for_run(run, style))


def _block_fmt(par) -> tuple[QTextBlockFormat, str]:
    bf = QTextBlockFormat()
    style = par.style.name if par.style is not None else ""
    if style.startswith("Heading"):
        try:
            bf.setHeadingLevel(int(style.split()[-1]))
        except ValueError:
            pass
    al = par.alignment
    if al in DOCX_TO_ALIGN:
        bf.setAlignment(DOCX_TO_ALIGN[al])
    return bf, style


def load_docx(doc: QTextDocument, path: str | Path) -> None:
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    src = Document(str(path))
    doc.clear()
    cur = QTextCursor(doc)
    counter = [0]
    first = True
    in_list = None

    def new_block(bf: QTextBlockFormat):
        nonlocal first
        if first:
            cur.setBlockFormat(bf)
            first = False
        else:
            cur.insertBlock(bf, QTextCharFormat())

    for child in src.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            par = Paragraph(child, src)
            bf, style = _block_fmt(par)
            new_block(bf)
            if style.startswith("List"):
                numbered = "Number" in style
                lf = QTextListFormat()
                lf.setStyle(QTextListFormat.ListDecimal if numbered else QTextListFormat.ListDisc)
                cur.createList(lf)
            _insert_runs(cur, par, doc, counter)
        elif tag == "tbl":
            tbl = Table(child, src)
            rows, cols = len(tbl.rows), len(tbl.columns)
            if rows and cols:
                if not first:
                    cur.insertBlock(QTextBlockFormat(), QTextCharFormat())
                first = False
                table = cur.insertTable(rows, cols)
                tf = table.format()
                tf.setBorder(1)
                tf.setBorderCollapse(True)
                table.setFormat(tf)
                for r in range(rows):
                    for c in range(cols):
                        try:
                            cell = tbl.cell(r, c)
                        except IndexError:
                            continue
                        cc = table.cellAt(r, c).firstCursorPosition()
                        for i, p in enumerate(cell.paragraphs):
                            if i:
                                cc.insertBlock()
                            _insert_runs(cc, p, doc, counter)
                cur = QTextCursor(doc)
                cur.movePosition(QTextCursor.End)
    if doc.isEmpty():
        doc.setPlainText("")
