"""More file formats for documents: OpenDocument text (.odt), Rich Text (.rtf), Markdown (.md) and PDF import."""
from __future__ import annotations

import base64
import re
import zipfile
from html import escape
from pathlib import Path
from xml.etree import ElementTree as ET

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont, QTextBlock, QTextCharFormat, QTextDocument, QTextDocumentWriter, QTextFormat, QTextListFormat, QTextTable

NS = {"office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0", "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
      "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0", "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
      "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0", "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
      "xlink": "http://www.w3.org/1999/xlink"}


def _q(prefix: str, name: str) -> str:
    return "{" + NS[prefix] + "}" + name


# ---------------------------------------------------------------------------------------------------- ODT
def write_odt(doc: QTextDocument, path: str | Path) -> None:
    """Own OpenDocument writer (Qt's drops headings and breaks tables after lists): paragraphs, headings, character formatting,
    alignment, bullet / numbered lists, links, tables and pictures."""
    from PySide6.QtGui import QTextTable
    from . import docx_io
    char_styles: dict[tuple, str] = {}
    par_styles: dict[tuple, str] = {}
    pictures: list[tuple[str, bytes]] = []

    def cstyle(cf: QTextCharFormat) -> str:
        f = cf.font()
        fg = cf.foreground().color().name() if cf.foreground().style() != Qt.NoBrush and cf.foreground().color().name() != "#000000" else ""
        bg = cf.background().color().name() if cf.background().style() != Qt.NoBrush and cf.background().color().alpha() else ""
        pt = cf.fontPointSize() or (f.pointSizeF() if f.pointSizeF() > 0 else 0)
        va = {QTextCharFormat.AlignSuperScript: "super", QTextCharFormat.AlignSubScript: "sub"}.get(cf.verticalAlignment(), "")
        key = (f.bold(), f.italic(), cf.fontUnderline(), cf.fontStrikeOut(), round(pt, 1), fg, bg, va)
        if not any(key):
            return ""
        return char_styles.setdefault(key, f"T{len(char_styles) + 1}")

    def pstyle(bf, extra: str = "") -> str:
        al = "center" if bf.alignment() & Qt.AlignHCenter else "end" if bf.alignment() & Qt.AlignRight else "justify" if bf.alignment() & Qt.AlignJustify else ""
        brk = bool(bf.pageBreakPolicy() & QTextFormat.PageBreak_AlwaysBefore)
        key = (al, round(bf.leftMargin()), round(bf.bottomMargin()), brk)
        if not any(key):
            return ""
        return par_styles.setdefault(key, f"P{len(par_styles) + 1}")

    def runs(block) -> str:
        out = []
        it = block.begin()
        while not it.atEnd():
            f = it.fragment()
            it += 1
            cf = f.charFormat()
            if cf.isImageFormat():
                imf = cf.toImageFormat()
                data = docx_io._image_bytes(doc, imf.name())
                if data:
                    n = len(pictures) + 1
                    pictures.append((f"Pictures/img{n}.png", data))
                    w = max(imf.width(), 50) / 96 * 2.54
                    h = (imf.height() or imf.width() * 0.6) / 96 * 2.54
                    out.append(f'<draw:frame draw:name="img{n}" text:anchor-type="as-char" svg:width="{w:.2f}cm" svg:height="{h:.2f}cm">'
                               f'<draw:image xlink:href="Pictures/img{n}.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>')
                continue
            txt = escape(f.text()).replace("\u2028", "<text:line-break/>").replace("\t", "<text:tab/>")
            txt = re.sub(r" {2,}", lambda m: " " + f'<text:s text:c="{len(m.group()) - 1}"/>', txt)
            st = cstyle(cf)
            if st:
                txt = f'<text:span text:style-name="{st}">{txt}</text:span>'
            if cf.isAnchor() and cf.anchorHref() and not cf.anchorHref().startswith("#"):
                txt = f'<text:a xlink:type="simple" xlink:href="{escape(cf.anchorHref())}">{txt}</text:a>'
            out.append(txt)
        return "".join(out)

    def para(block) -> str:
        bf = block.blockFormat()
        st = pstyle(bf)
        attr = f' text:style-name="{st}"' if st else ""
        lvl = bf.headingLevel()
        if lvl:
            return f'<text:h text:outline-level="{min(lvl, 6)}"{attr}>{runs(block)}</text:h>'
        return f"<text:p{attr}>{runs(block)}</text:p>"

    def table(tbl: QTextTable) -> str:
        rows = []
        for r in range(tbl.rows()):
            cells = []
            for c in range(tbl.columns()):
                cell = tbl.cellAt(r, c)
                if cell.row() != r or cell.column() != c:
                    cells.append("<table:covered-table-cell/>")
                    continue
                inner = []
                cur = cell.begin()
                while not cur.atEnd():
                    if cur.currentBlock().isValid():
                        inner.append(para(cur.currentBlock()))
                    cur += 1
                span = (f' table:number-columns-spanned="{cell.columnSpan()}"' if cell.columnSpan() > 1 else "") + \
                       (f' table:number-rows-spanned="{cell.rowSpan()}"' if cell.rowSpan() > 1 else "")
                cells.append(f'<table:table-cell office:value-type="string"{span}>{"".join(inner) or "<text:p/>"}</table:table-cell>')
            rows.append("<table:table-row>" + "".join(cells) + "</table:table-row>")
        cols = f'<table:table-column table:number-columns-repeated="{tbl.columns()}"/>'
        return f'<table:table table:name="Table{id(tbl) % 9999}" table:style-name="Tbl">{cols}{"".join(rows)}</table:table>'

    body: list[str] = []
    state = {"list": None}

    def close_list():
        if state["list"] is not None:
            body.append("</text:list>")
            state["list"] = None

    def walk(frame):
        it = frame.begin()
        while not it.atEnd():
            blk, child = it.currentBlock(), it.currentFrame()
            it += 1
            if child is not None:
                close_list()
                if isinstance(child, QTextTable):
                    body.append(table(child))
                continue
            if not blk.isValid():
                continue
            lst = blk.textList()
            if lst is not None:
                kind = "LN" if lst.format().style() in (QTextListFormat.ListDecimal, QTextListFormat.ListLowerAlpha, QTextListFormat.ListUpperAlpha) else "LB"
                if state["list"] != kind:
                    close_list()
                    body.append(f'<text:list text:style-name="{kind}">')
                    state["list"] = kind
                body.append(f"<text:list-item>{para(blk)}</text:list-item>")
            else:
                close_list()
                body.append(para(blk))
        close_list()
    walk(doc.rootFrame())
    auto = []
    for (b, i, u, st, pt, fg, bg, va), name in char_styles.items():
        props = (' fo:font-weight="bold"' if b else "") + (' fo:font-style="italic"' if i else "") + \
                (' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"' if u else "") + \
                (' style:text-line-through-style="solid"' if st else "") + (f' fo:font-size="{pt}pt"' if pt else "") + \
                (f' fo:color="{fg}"' if fg else "") + (f' fo:background-color="{bg}"' if bg else "") + \
                (f' style:text-position="{"33%" if va == "super" else "-33%"} 58%"' if va else "")
        auto.append(f'<style:style style:name="{name}" style:family="text"><style:text-properties{props}/></style:style>')
    for (al, left, bottom, brk), name in par_styles.items():
        props = (f' fo:text-align="{al}"' if al else "") + (f' fo:margin-left="{left * 0.0265:.2f}cm"' if left else "") + \
                (f' fo:margin-bottom="{bottom * 0.0265:.2f}cm"' if bottom else "") + (' fo:break-before="page"' if brk else "")
        auto.append(f'<style:style style:name="{name}" style:family="paragraph"><style:paragraph-properties{props}/></style:style>')
    auto.append('<text:list-style style:name="LB"><text:list-level-style-bullet text:level="1" text:bullet-char="•"/></text:list-style>')
    auto.append('<text:list-style style:name="LN"><text:list-level-style-number text:level="1" style:num-suffix="." style:num-format="1"/></text:list-style>')
    auto.append('<style:style style:name="Tbl" style:family="table"><style:table-properties style:width="17cm" table:align="margins"/></style:style>')
    nsdecl = "".join(f' xmlns:{k}="{v}"' for k, v in NS.items()) + ' xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"'
    content = (f'<?xml version="1.0" encoding="UTF-8"?><office:document-content{nsdecl} office:version="1.2">'
               f'<office:automatic-styles>{"".join(auto)}</office:automatic-styles><office:body><office:text>{"".join(body)}</office:text></office:body></office:document-content>')
    manifest = ('<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">'
                '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>'
                '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
                + "".join(f'<manifest:file-entry manifest:full-path="{p}" manifest:media-type="image/png"/>' for p, _ in pictures) + "</manifest:manifest>")
    with zipfile.ZipFile(str(path), "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/vnd.oasis.opendocument.text")     # first, uncompressed
        z.writestr("META-INF/manifest.xml", manifest, zipfile.ZIP_DEFLATED)
        z.writestr("content.xml", content, zipfile.ZIP_DEFLATED)
        for p, data in pictures:
            z.writestr(p, data, zipfile.ZIP_DEFLATED)


def odt_to_html(path: str | Path) -> str:
    """Headings, paragraphs, bold / italic / underline, lists, links, tables and pictures of a .odt file as HTML."""
    z = zipfile.ZipFile(str(path))
    root = ET.fromstring(z.read("content.xml"))
    styles: dict[str, set[str]] = {}
    for st in list(root.iter(_q("style", "style"))):
        name = st.get(_q("style", "name"))
        tp = st.find(_q("style", "text-properties"))
        flags = set()
        if tp is not None:
            if tp.get(_q("fo", "font-weight")) == "bold":
                flags.add("b")
            if tp.get(_q("fo", "font-style")) == "italic":
                flags.add("i")
            if (tp.get(_q("style", "text-underline-style")) or "none") != "none":
                flags.add("u")
            if (tp.get(_q("style", "text-line-through-style")) or "none") != "none":
                flags.add("s")
        pp = st.find(_q("style", "paragraph-properties"))
        if pp is not None and pp.get(_q("fo", "text-align")) in ("center", "end", "right", "justify"):
            flags.add("align:" + {"end": "right"}.get(pp.get(_q("fo", "text-align")), pp.get(_q("fo", "text-align"))))
        styles[name] = flags

    def inline(el) -> str:
        out = escape(el.text or "")
        for ch in el:
            tag = ch.tag.rsplit("}", 1)[-1]
            if tag == "span":
                inner = inline(ch)
                for f in sorted(styles.get(ch.get(_q("text", "style-name")), set())):
                    if f in ("b", "i", "u", "s"):
                        inner = f"<{f}>{inner}</{f}>"
                out += inner
            elif tag == "a":
                out += f'<a href="{escape(ch.get(_q("xlink", "href"), ""))}">{inline(ch)}</a>'
            elif tag == "s":
                out += " " * int(ch.get(_q("text", "c"), "1"))
            elif tag == "tab":
                out += "&emsp;"
            elif tag == "line-break":
                out += "<br>"
            elif tag == "frame":
                img = ch.find(_q("draw", "image"))
                if img is not None:
                    href = img.get(_q("xlink", "href"), "")
                    try:
                        data = base64.b64encode(z.read(href)).decode()
                        ext = href.rsplit(".", 1)[-1].lower().replace("jpg", "jpeg")
                        out += f'<img src="data:image/{ext};base64,{data}" width="480">'
                    except KeyError:
                        pass
            else:
                out += inline(ch)
            out += escape(ch.tail or "")
        return out

    def par(el, tag: str) -> str:
        flags = styles.get(el.get(_q("text", "style-name")), set())
        al = next((f.split(":")[1] for f in flags if f.startswith("align:")), "")
        body = inline(el)
        for f in ("b", "i", "u"):
            if f in flags and tag == "p":
                body = f"<{f}>{body}</{f}>"
        attr = f' align="{al}"' if al else ""
        return f"<{tag}{attr}>{body}</{tag}>"

    def block(el) -> str:
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "h":
            lvl = min(int(el.get(_q("text", "outline-level"), "1")), 4)
            return par(el, f"h{lvl}")
        if tag == "p":
            return par(el, "p")
        if tag == "list":
            items = "".join("<li>" + "".join(block(c) for c in li) + "</li>" for li in el.findall(_q("text", "list-item")))
            return f"<ul>{items}</ul>"
        if tag == "table":
            rows = ""
            for tr in el.iter(_q("table", "table-row")):
                cells = "".join("<td>" + "".join(block(c) for c in td) + "</td>" for td in tr.findall(_q("table", "table-cell")))
                rows += f"<tr>{cells}</tr>"
            return f'<table border="1" cellspacing="0" cellpadding="4" width="100%">{rows}</table>'
        return ""
    body = root.find(".//" + _q("office", "text"))
    return "<html><body>" + "".join(block(c) for c in (body if body is not None else [])) + "</body></html>"


# ---------------------------------------------------------------------------------------------------- RTF
def _rtf_escape(text: str) -> str:
    out = []
    for ch in text:
        if ch in "\\{}":
            out.append("\\" + ch)
        elif ord(ch) > 127:
            n = ord(ch)
            out.append(f"\\u{n if n < 32768 else n - 65536}?")
        elif ch == "\n" or ch == " ":
            out.append("\\line ")
        else:
            out.append(ch)
    return "".join(out)


def write_rtf(doc: QTextDocument, path: str | Path) -> None:
    colors: list[str] = []

    def color_idx(c) -> int:
        n = c.name()
        if n not in colors:
            colors.append(n)
        return colors.index(n) + 1
    body = []
    b = doc.begin()
    while b.isValid():
        bf = b.blockFormat()
        al = bf.alignment()
        tag = "\\qc" if al & Qt.AlignHCenter else "\\qr" if al & Qt.AlignRight else "\\qj" if al & Qt.AlignJustify else "\\ql"
        runs = []
        it = b.begin()
        while not it.atEnd():
            f = it.fragment()
            it += 1
            cf = f.charFormat()
            if cf.isImageFormat():
                continue
            fnt = cf.font()
            pre = ""
            if fnt.bold():
                pre += "\\b"
            if fnt.italic():
                pre += "\\i"
            if cf.fontUnderline():
                pre += "\\ul"
            if cf.fontStrikeOut():
                pre += "\\strike"
            size = cf.fontPointSize() or fnt.pointSizeF()
            if size and size > 0:
                pre += f"\\fs{int(round(size * 2))}"
            if cf.foreground().style() != Qt.NoBrush and cf.foreground().color().name() != "#000000":
                pre += f"\\cf{color_idx(cf.foreground().color())}"
            txt = _rtf_escape(f.text())
            runs.append("{" + pre + " " + txt + "}" if pre else txt)
        body.append("{\\pard" + tag + " " + "".join(runs) + "\\par}")
        b = b.next()
    ctbl = "{\\colortbl ;" + "".join(f"\\red{int(c[1:3], 16)}\\green{int(c[3:5], 16)}\\blue{int(c[5:7], 16)};" for c in colors) + "}"
    Path(path).write_text("{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Calibri;}}" + ctbl + "\n" + "\n".join(body) + "}", encoding="ascii")


def read_rtf(path: str | Path) -> str:
    from striprtf.striprtf import rtf_to_text
    return rtf_to_text(Path(path).read_text(encoding="latin-1", errors="replace"), errors="ignore")


# ---------------------------------------------------------------------------------------------------- PDF import
def pdf_pages_as_images(path: str | Path, dpi: int = 130, limit: int = 100):
    import fitz
    from PySide6.QtGui import QImage
    out = []
    with fitz.open(str(path)) as pdf:
        for page in list(pdf)[:limit]:
            pix = page.get_pixmap(dpi=dpi)
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
            out.append(img)
    return out


def pdf_to_html(path: str | Path, limit: int = 300) -> str:
    """Best-effort editable text: headings from larger fonts, paragraphs from text blocks."""
    import fitz
    parts: list[str] = []
    with fitz.open(str(path)) as pdf:
        sizes: list[float] = []
        pages = list(pdf)[:limit]
        for page in pages:
            for blk in page.get_text("dict")["blocks"]:
                for ln in blk.get("lines", []):
                    for sp in ln["spans"]:
                        if sp["text"].strip():
                            sizes += [sp["size"]] * len(sp["text"])
        sizes.sort()
        body = sizes[len(sizes) // 2] if sizes else 11
        for pi, page in enumerate(pages):
            for blk in page.get_text("dict")["blocks"]:
                lines = []
                top = 0.0
                for ln in blk.get("lines", []):
                    txt = "".join(sp["text"] for sp in ln["spans"]).strip()
                    if txt:
                        lines.append(txt)
                        top = max(top, max(sp["size"] for sp in ln["spans"]))
                if not lines:
                    continue
                text = escape(" ".join(lines))
                if top >= body * 1.7:
                    parts.append(f"<h1>{text}</h1>")
                elif top >= body * 1.35:
                    parts.append(f"<h2>{text}</h2>")
                elif top >= body * 1.15:
                    parts.append(f"<h3>{text}</h3>")
                else:
                    parts.append(f"<p>{text}</p>")
    return "<html><body>" + "".join(parts) + "</body></html>"
