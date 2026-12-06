"""Paged output shared by documents and spreadsheets: PDF export, printing and the print preview.

A QTextDocument is laid out to the printable area of a page, then each page is painted with an optional header, footer and
page number. The same function drives QPdfWriter (PDF), QPrinter (paper) so the three always agree."""
from __future__ import annotations

from dataclasses import dataclass, field

from PySide6.QtCore import QMarginsF, QRectF, QSizeF, Qt
from PySide6.QtGui import (QAbstractTextDocumentLayout, QColor, QFont, QImage, QPageLayout, QPageSize, QPainter, QPen,
                           QTextDocument)
from PySide6.QtWidgets import (QDialog, QHBoxLayout, QLabel, QPushButton, QScrollArea, QVBoxLayout, QWidget)

A4_MM = (210.0, 297.0)


@dataclass
class PageSetup:
    landscape: bool = False
    margin_tb: float = 20.0          # mm, top and bottom
    margin_lr: float = 20.0          # mm, left and right
    header: str = ""
    footer: str = ""
    numbers: bool = False            # "Page 1 of 3" in the footer

    def size_mm(self) -> tuple[float, float]:
        w, h = A4_MM
        return (h, w) if self.landscape else (w, h)

    def content_px(self, dpi: float = 96.0) -> tuple[int, int]:
        w, h = self.size_mm()
        return (round((w - 2 * self.margin_lr) / 25.4 * dpi), round((h - 2 * self.margin_tb) / 25.4 * dpi))


def _band_text(p: QPainter, rect: QRectF, text: str, align, size: float = 9.0) -> None:
    f = QFont("Arial")
    f.setPointSizeF(size)
    p.setFont(f)
    p.setPen(QPen(QColor("#555555")))
    p.drawText(rect, int(align | Qt.AlignVCenter), text)


def _draw_page(p: QPainter, doc: QTextDocument, page: int, pages: int, w: float, h: float, body_h: float, band: float,
               ps: PageSetup, pixel_ratio: float = 1.0) -> None:
    has_head = bool(ps.header)
    has_foot = bool(ps.footer) or ps.numbers
    top = band if (has_head or has_foot) else 0.0
    if has_head:
        _band_text(p, QRectF(0, 0, w, band), ps.header, Qt.AlignLeft)
    if has_foot:
        left = ps.footer
        right = f"Page {page + 1} of {pages}" if ps.numbers else ""
        _band_text(p, QRectF(0, h - band, w, band), left, Qt.AlignLeft)
        _band_text(p, QRectF(0, h - band, w, band), right, Qt.AlignRight)
    p.save()
    p.translate(0, top - page * body_h)
    clip = QRectF(0, page * body_h, w, body_h)
    p.setClipRect(clip)
    ctx = QAbstractTextDocumentLayout.PaintContext()
    ctx.clip = clip
    doc.documentLayout().draw(p, ctx)
    p.restore()


def _prepare(doc: QTextDocument, device, w: float, h: float, ps: PageSetup, dpi: float):
    d = doc.clone()
    for name in _image_names(doc):                                  # clone() does not always carry the pictures along
        res = doc.resource(QTextDocument.ImageResource, name)
        if res is not None:
            d.addResource(QTextDocument.ImageResource, name, res)
    d.setDocumentMargin(0)                      # the editor's on-screen page margin must not be added to the real one
    d.documentLayout().setPaintDevice(device)
    band = dpi * 0.4 if (ps.header or ps.footer or ps.numbers) else 0.0
    body_h = h - (2 * band if band else 0.0)
    d.setPageSize(QSizeF(w, body_h))
    return d, band, body_h


def _image_names(doc: QTextDocument) -> list[str]:
    names = []
    block = doc.begin()
    while block.isValid():
        it = block.begin()
        while not it.atEnd():
            cf = it.fragment().charFormat()
            if cf.isImageFormat():
                names.append(cf.toImageFormat().name())
            it += 1
        block = block.next()
    # table cells are reached through the same blocks; nothing else holds images
    return names


def paint_document(device, doc: QTextDocument, ps: PageSetup) -> int:
    """Paint `doc` onto a QPdfWriter / QPrinter (any QPagedPaintDevice). Returns the page count."""
    device.setPageSize(QPageSize(QPageSize.A4))
    device.setPageOrientation(QPageLayout.Landscape if ps.landscape else QPageLayout.Portrait)
    device.setPageMargins(QMarginsF(ps.margin_lr, ps.margin_tb, ps.margin_lr, ps.margin_tb), QPageLayout.Millimeter)
    w, h = float(device.width()), float(device.height())
    dpi = float(device.logicalDpiX())
    d, band, body_h = _prepare(doc, device, w, h, ps, dpi)
    pages = max(1, d.pageCount())
    p = QPainter(device)
    for i in range(pages):
        if i:
            device.newPage()
        _draw_page(p, d, i, pages, w, h, body_h, band, ps)
    p.end()
    return pages


def render_pages(doc: QTextDocument, ps: PageSetup, dpi: int = 96, scale: float = 1.0) -> list[QImage]:
    """Page pictures for the print preview (approximate: the paper output uses the printer's own metrics)."""
    pw, ph = (round(x / 25.4 * dpi) for x in ps.size_mm())
    cw, ch = ps.content_px(dpi)
    ml, mt = round(ps.margin_lr / 25.4 * dpi), round(ps.margin_tb / 25.4 * dpi)
    probe = QImage(pw, ph, QImage.Format_RGB32)
    d, band, body_h = _prepare(doc, probe, cw, ch, ps, dpi)
    pages = max(1, d.pageCount())
    out = []
    for i in range(pages):
        img = QImage(round(pw * scale), round(ph * scale), QImage.Format_RGB32)
        img.fill(QColor("white"))
        p = QPainter(img)
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.TextAntialiasing)
        p.scale(scale, scale)
        p.translate(ml, mt)
        _draw_page(p, d, i, pages, cw, ch, body_h, band, ps)
        p.end()
        out.append(img)
    return out


class PreviewDialog(QDialog):
    """Page-by-page preview with Print and Save-as-PDF buttons (replaces Qt's own preview dialog, which crashes on some PCs)."""

    def __init__(self, parent, doc: QTextDocument, ps: PageSetup, on_print, on_pdf) -> None:
        super().__init__(parent)
        self.setWindowTitle("Print preview")
        self.resize(780, 860)
        from PySide6.QtGui import QPixmap
        pages = render_pages(doc, ps, 96, 0.8)
        host = QWidget()
        lay = QVBoxLayout(host)
        lay.setAlignment(Qt.AlignHCenter)
        self.page_count = len(pages)
        for i, img in enumerate(pages):
            lab = QLabel()
            lab.setPixmap(QPixmap.fromImage(img))
            lab.setStyleSheet("border:1px solid #999;")
            lab.setFixedSize(img.width() + 2, img.height() + 2)
            lay.addWidget(lab, 0, Qt.AlignHCenter)
        scroll = QScrollArea()
        scroll.setWidget(host)
        scroll.setWidgetResizable(True)
        top = QHBoxLayout()
        b1, b2, b3 = QPushButton("Print…"), QPushButton("Save as PDF…"), QPushButton("Close")
        b1.clicked.connect(on_print)
        b2.clicked.connect(on_pdf)
        b3.clicked.connect(self.accept)
        top.addWidget(QLabel(f"{len(pages)} page{'s' if len(pages) != 1 else ''}"))
        top.addStretch()
        for b in (b1, b2, b3):
            top.addWidget(b)
        root = QVBoxLayout(self)
        root.addLayout(top)
        root.addWidget(scroll, 1)


# -- spreadsheets as printable documents ---------------------------------------------------------------------------
def sheet_document(model, only: tuple[int, int, int, int] | None = None) -> QTextDocument:
    """The used range (or a selection) of a sheet as an HTML table in a QTextDocument."""
    from html import escape

    from .sheet_model import format_value
    rows, cols = model.used_bounds()
    r1, c1, r2, c2 = (0, 0, rows - 1, cols - 1) if only is None else only
    spans = {(a, b): (c - a + 1, d - b + 1) for a, b, c, d in model.merges}
    covered = {(r, c) for a, b, c_, d in model.merges for r in range(a, c_ + 1) for c in range(b, d + 1)} - set(spans)
    out = ['<table border="1" cellspacing="0" cellpadding="3" style="border-collapse:collapse; font-family:Arial; font-size:10pt;">']
    for r in range(r1, r2 + 1):
        out.append("<tr>")
        for c in range(c1, c2 + 1):
            if (r, c) in covered:
                continue
            f = model.fmt(r, c)
            rule = model.cond_style(r, c)
            v = model.sheet.display_value(r, c)
            txt = escape(format_value(v, f.numfmt, f.decimals))
            if f.bold:
                txt = f"<b>{txt}</b>"
            if f.italic:
                txt = f"<i>{txt}</i>"
            if f.underline:
                txt = f"<u>{txt}</u>"
            al = f.align or ("right" if isinstance(v, (int, float)) and not isinstance(v, bool) else "left")
            bg = (rule.bg if rule else f.bg)
            fg = (rule.fg if rule else f.fg)
            style = f"text-align:{al};" + (f"background-color:{bg};" if bg else "") + (f"color:{fg};" if fg else "")
            span = spans.get((r, c))
            attrs = f' colspan="{span[1]}" rowspan="{span[0]}"' if span else ""
            out.append(f'<td{attrs} style="{style}">{txt or "&nbsp;"}</td>')
        out.append("</tr>")
    out.append("</table>")
    doc = QTextDocument()
    doc.setHtml("".join(out))
    return doc
