"""Convert between a QTextDocument and a .docx file (python-docx). Covers what the editor can express: headings,
alignment, line spacing, page breaks, bold / italic / underline / strike / sub- and superscript, font + size + colour +
highlight, links, bullet and numbered lists, tables, inline pictures, page size / margins and header / footer with page numbers.
Anything else in an opened .docx (text boxes, tracked changes, comments, ...) is ignored rather than guessed at."""
from __future__ import annotations

import io
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, Qt
from PySide6.QtGui import (QColor, QFont, QImage, QTextBlockFormat, QTextCharFormat, QTextCursor, QTextDocument, QTextFormat,
                           QTextImageFormat, QTextLength, QTextListFormat)

from .printing import PageSetup

HEADING_PT = {1: 22, 2: 17, 3: 14, 4: 12, 5: 11, 6: 10}
ALIGN_TO_DOCX = {Qt.AlignLeft: WD_ALIGN_PARAGRAPH.LEFT, Qt.AlignHCenter: WD_ALIGN_PARAGRAPH.CENTER,
                 Qt.AlignRight: WD_ALIGN_PARAGRAPH.RIGHT, Qt.AlignJustify: WD_ALIGN_PARAGRAPH.JUSTIFY}
DOCX_TO_ALIGN = {WD_ALIGN_PARAGRAPH.CENTER: Qt.AlignHCenter, WD_ALIGN_PARAGRAPH.RIGHT: Qt.AlignRight,
                 WD_ALIGN_PARAGRAPH.JUSTIFY: Qt.AlignJustify}
DEFAULT_FONT, DEFAULT_PT = "Calibri", 11
LINK_BLUE = "#1a5fd0"
PROPORTIONAL = 1                       # QTextBlockFormat.ProportionalHeight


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


def _style_run(run, cf: QTextCharFormat) -> None:
    f = cf.font()
    run.bold = f.bold() or None
    run.italic = f.italic() or None
    run.underline = f.underline() or None
    run.font.strike = f.strikeOut() or None
    va = cf.verticalAlignment()
    if va == QTextCharFormat.AlignSuperScript:
        run.font.superscript = True
    elif va == QTextCharFormat.AlignSubScript:
        run.font.subscript = True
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
    if cf.background().style() != Qt.NoBrush:
        c = cf.background().color()
        if c.isValid() and c.alpha() > 0:
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), c.name()[1:].upper())
            run._r.get_or_add_rPr().append(shd)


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
                run.add_picture(io.BytesIO(data), width=Pt(min(w * 0.75, 460)) if w else Pt(300))
            continue
        txt = frag.text().replace(" ", "\n").replace(" ", " ")
        if not txt:
            continue
        if cf.isAnchor() and cf.anchorHref():
            rid = par.part.relate_to(cf.anchorHref(), RT.HYPERLINK, is_external=True)
            h = OxmlElement("w:hyperlink")
            h.set(qn("r:id"), rid)
            run = par.add_run(txt)
            _style_run(run, cf)
            run.font.color.rgb = RGBColor(0x1A, 0x5F, 0xD0)
            run.underline = True
            h.append(run._r)
            par._p.append(h)
            continue
        run = par.add_run(txt)
        _style_run(run, cf)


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
    pf = par.paragraph_format
    if int(bf.lineHeightType()) == PROPORTIONAL and bf.lineHeight() > 0 and abs(bf.lineHeight() - 100) > 0.5:
        pf.line_spacing = bf.lineHeight() / 100.0
    if bf.bottomMargin() > 0:
        pf.space_after = Pt(round(bf.bottomMargin() * 0.75))
    if bf.pageBreakPolicy() & QTextFormat.PageBreak_AlwaysBefore:
        pf.page_break_before = True
    _write_runs(par, block, doc)


def _write_table(d: Document, table, doc: QTextDocument) -> None:
    t = d.add_table(rows=table.rows(), cols=table.columns())
    t.style = "Table Grid"
    for r in range(table.rows()):
        for c in range(table.columns()):
            cell = table.cellAt(r, c)
            if cell.row() != r or cell.column() != c:            # covered by a merged cell
                continue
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
            rs, cs = cell.rowSpan(), cell.columnSpan()
            if rs > 1 or cs > 1:
                tc.merge(t.cell(r + rs - 1, c + cs - 1))


def _field(par, instr: str) -> None:
    f = OxmlElement("w:fldSimple")
    f.set(qn("w:instr"), instr)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    f.append(r)
    par._p.append(f)


def _apply_setup(d: Document, ps: PageSetup) -> None:
    sec = d.sections[0]
    w, h = ps.size_mm()
    sec.orientation = WD_ORIENT.LANDSCAPE if ps.landscape else WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = Mm(w), Mm(h)
    sec.left_margin = sec.right_margin = Mm(ps.margin_lr)
    sec.top_margin = sec.bottom_margin = Mm(ps.margin_tb)
    if ps.header:
        sec.header.paragraphs[0].text = ps.header
    if ps.footer:
        sec.footer.paragraphs[0].text = ps.footer
    if ps.numbers:
        par = sec.footer.add_paragraph() if ps.footer else sec.footer.paragraphs[0]
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par.add_run("Page ")
        _field(par, "PAGE")
        par.add_run(" of ")
        _field(par, "NUMPAGES")


def save_docx(doc: QTextDocument, path: str | Path, ps: PageSetup | None = None) -> None:
    d = Document()
    st = d.styles["Normal"]
    st.font.name, st.font.size = DEFAULT_FONT, Pt(DEFAULT_PT)
    for lv, pt in HEADING_PT.items():
        try:
            d.styles[f"Heading {lv}"].font.size = Pt(pt)
        except KeyError:
            pass
    from PySide6.QtGui import QTextTable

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
    _apply_setup(d, ps or PageSetup())
    d.save(str(path))


# ----------------------------------------------------------------------------------------------- import
def _fmt_for_run(run, par_style: str, link: str = "") -> QTextCharFormat:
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
    if run.font.superscript:
        cf.setVerticalAlignment(QTextCharFormat.AlignSuperScript)
    elif run.font.subscript:
        cf.setVerticalAlignment(QTextCharFormat.AlignSubScript)
    try:
        rgb = run.font.color.rgb
        if rgb is not None:
            cf.setForeground(QColor(f"#{rgb}"))
    except Exception:
        pass
    shd = run._r.xpath("./w:rPr/w:shd/@w:fill")
    if shd and re.fullmatch(r"[0-9A-Fa-f]{6}", shd[0]):
        cf.setBackground(QColor(f"#{shd[0]}"))
    if link:
        cf.setAnchor(True)
        cf.setAnchorHref(link)
        if cf.foreground().style() == Qt.NoBrush or run.font.color.rgb is None:
            cf.setForeground(QColor(LINK_BLUE))
        cf.setFontUnderline(True)
    return cf


def _insert_run(cur: QTextCursor, run, par, doc: QTextDocument, counter: list[int], style: str, link: str = "") -> None:
    for blip in run._r.xpath(".//a:blip/@r:embed"):
        try:
            blob = par.part.related_parts[blip].blob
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
        cur.insertText(run.text.replace("\t", "    "), _fmt_for_run(run, style, link))


def _insert_runs(cur: QTextCursor, par, doc: QTextDocument, counter: list[int]) -> None:
    style = par.style.name if par.style is not None else ""
    for item in par.iter_inner_content():
        if hasattr(item, "url"):                                      # a hyperlink holding runs
            for run in item.runs:
                _insert_run(cur, run, par, doc, counter, style, item.url or "")
        else:
            _insert_run(cur, item, par, doc, counter, style)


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
    pf = par.paragraph_format
    ls = pf.line_spacing
    if isinstance(ls, float) and 0.5 <= ls <= 4:
        bf.setLineHeight(float(ls * 100), PROPORTIONAL)
    if pf.space_after is not None and pf.space_after.pt > 0:
        bf.setBottomMargin(pf.space_after.pt / 0.75)
    if pf.page_break_before:
        bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
    return bf, style


def _header_footer(sec) -> tuple[str, str, bool]:
    def texts(part):
        out, numbered = [], False
        for p in part.paragraphs:
            xml = p._p.xml
            if "PAGE" in xml and ("fldSimple" in xml or "instrText" in xml):
                numbered = True
                continue
            if p.text.strip():
                out.append(p.text.strip())
        return " ".join(out), numbered
    head, _ = texts(sec.header)
    foot, numbered = texts(sec.footer)
    return head, foot, numbered


def load_docx(doc: QTextDocument, path: str | Path) -> PageSetup:
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    src = Document(str(path))
    ps = PageSetup()
    try:
        sec = src.sections[0]
        ps.landscape = sec.orientation == WD_ORIENT.LANDSCAPE or (sec.page_width or 0) > (sec.page_height or 1)
        if sec.left_margin is not None:
            ps.margin_lr = max(5.0, min(60.0, round(sec.left_margin.mm, 1)))
        if sec.top_margin is not None:
            ps.margin_tb = max(5.0, min(60.0, round(sec.top_margin.mm, 1)))
        ps.header, ps.footer, ps.numbers = _header_footer(sec)
    except Exception:                                                  # unusual section data: keep the defaults
        pass
    doc.clear()
    cur = QTextCursor(doc)
    counter = [0]
    first = True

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
                lf = QTextListFormat()
                lf.setStyle(QTextListFormat.ListDecimal if "Number" in style else QTextListFormat.ListDisc)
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
                tf.setCellPadding(4)
                tf.setWidth(QTextLength(QTextLength.PercentageLength, 100))
                table.setFormat(tf)
                done: set = set()
                for r in range(rows):
                    for c in range(cols):
                        try:
                            cell = tbl.cell(r, c)
                        except IndexError:
                            continue
                        if cell._tc in done:                            # merged cell already filled
                            continue
                        done.add(cell._tc)
                        cc = table.cellAt(r, c).firstCursorPosition()
                        for i, p in enumerate(cell.paragraphs):
                            if i:
                                cc.insertBlock()
                            _insert_runs(cc, p, doc, counter)
                        gs = cell._tc.grid_span
                        if gs > 1:
                            table.mergeCells(r, c, 1, gs)
                cur = QTextCursor(doc)
                cur.movePosition(QTextCursor.End)
    if doc.isEmpty():
        doc.setPlainText("")
    return ps
