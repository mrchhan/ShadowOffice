"""Packaged-app self-test: runs the real engines (formulas, xlsx, csv, docx, PDF export) and writes PASS/FAIL lines."""
from __future__ import annotations

import tempfile
from pathlib import Path


def run(out: str | None) -> int:
    from PySide6.QtGui import QColor

    from . import branding, xlsx_io
    from .doc_widget import DocWidget
    from .formula import Sheet
    from .sheet_model import SheetModel
    results: list[tuple[str, bool, str]] = []

    def check(name, fn):
        try:
            fn()
            results.append((name, True, ""))
        except Exception as e:                                          # noqa: BLE001
            results.append((name, False, f"{type(e).__name__}: {e}"))

    tmp = Path(tempfile.mkdtemp(prefix="shadowoffice-selftest-"))

    def t_brand():
        branding.verify()

    def t_formula():
        s = Sheet()
        s.set(0, 0, 2); s.set(1, 0, 3); s.set(2, 0, "=SUM(A1:A2)*2")
        assert s.display_value(2, 0) == 10

    def t_xlsx():
        m = SheetModel()
        m.setData(m.index(0, 0), "4"); m.setData(m.index(1, 0), "=A1*A1")
        m2 = m.book.add_sheet("Second")
        m2.setData(m2.index(0, 0), "=Sheet1!A2+1")
        xlsx_io.save_xlsx(m.book, tmp / "a.xlsx")
        book = xlsx_io.load_xlsx(tmp / "a.xlsx")
        assert [x.name for x in book.models] == ["Sheet1", "Second"]
        assert book.models[0].sheet.display_value(1, 0) == 16 and book.models[1].sheet.display_value(0, 0) == 17

    def t_csv():
        m = SheetModel()
        m.setData(m.index(0, 0), "x"); m.setData(m.index(0, 1), "5")
        xlsx_io.save_csv(m, tmp / "a.csv")
        assert xlsx_io.load_csv(tmp / "a.csv").models[0].sheet.raw(0, 1) == 5

    def t_docx():
        w = DocWidget()
        w.edit.setPlainText("Hello from ShadowOffice")
        w.save_file(str(tmp / "a.docx"))
        w2 = DocWidget()
        w2.open_file(str(tmp / "a.docx"))
        assert "Hello from ShadowOffice" in w2.edit.toPlainText()

    def t_pdf():
        from .printing import PageSetup
        w = DocWidget()
        w.edit.setPlainText("PDF export check\n" * 300)
        w.apply_setup(PageSetup(header="Header", footer="Footer", numbers=True))
        w.export_pdf(str(tmp / "a.pdf"))
        assert (tmp / "a.pdf").read_bytes().startswith(b"%PDF")
        w._update_pages()
        assert w.page_count() >= 2

    def t_sheetpdf():
        from .sheet_widget import SheetWidget
        w = SheetWidget()
        w.model.setData(w.model.index(0, 0), "hello")
        w.export_pdf(str(tmp / "s.pdf"))
        assert (tmp / "s.pdf").read_bytes().startswith(b"%PDF")

    def t_charts():
        from .chart import ChartSpec, render_pixmap
        m = SheetModel()
        for r, (a, b) in enumerate((("x", 1), ("y", 3), ("z", 2))):
            m.setData(m.index(r, 0), a); m.setData(m.index(r, 1), str(b))
        m.charts = [ChartSpec(kind="line", sheet="Sheet1", r1=0, c1=0, r2=2, c2=1, title="T")]
        assert not render_pixmap(m, m.charts[0], 200, 120).isNull()
        xlsx_io.save_xlsx(m.book, tmp / "c.xlsx")
        assert xlsx_io.load_xlsx(tmp / "c.xlsx").models[0].charts[0].kind == "line"

    def t_embed():
        from . import embed
        m = SheetModel()
        m.setData(m.index(0, 0), "5")
        w = DocWidget()
        t = embed.insert_range_table(w.edit.textCursor(), m, 0, 0, 0, 0)
        assert embed.table_rows(t) == [["5"]]

    def t_slides():
        from .slides_widget import SlidesWidget
        w = SlidesWidget()
        w.add_slide("Title slide")
        w.save_file(str(tmp / "a.pptx"))
        v = SlidesWidget()
        v.open_file(str(tmp / "a.pptx"))
        assert len(v.deck["slides"]) == 2

    def t_formats():
        from . import docformats
        w = DocWidget()
        w.edit.setPlainText("Format check")
        for ext in (".odt", ".rtf", ".md"):
            w.save_file(str(tmp / ("f" + ext)))
        w2 = DocWidget()
        w2.open_file(str(tmp / "f.odt"))
        assert "Format check" in w2.edit.toPlainText()

    def t_spell():
        from .spell import Speller
        s = Speller("en")
        assert s.is_wrong("helo") and not s.is_wrong("hello")

    for n, f in (("brand integrity", t_brand), ("formulas", t_formula), ("xlsx round trip", t_xlsx), ("csv round trip", t_csv),
                 ("docx round trip", t_docx), ("pdf export", t_pdf), ("sheet pdf export", t_sheetpdf), ("charts", t_charts), ("embedding", t_embed), ("slides", t_slides), ("odt/rtf/md", t_formats), ("spell checker", t_spell)):
        check(n, f)
    text = "\n".join(f"{'PASS' if ok else 'FAIL'}  {n}  {msg}".rstrip() for n, ok, msg in results)
    if out:
        Path(out).write_text(text + "\n", encoding="utf-8")
    print(text)
    return 0 if all(ok for _, ok, _ in results) else 1
