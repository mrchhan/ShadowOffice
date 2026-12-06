from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QTextCursor

from shadowoffice import docx_io, docstyles, embed, merge, review, spell, templates
from shadowoffice.doc_widget import DocWidget
from shadowoffice.main_window import MainWindow


def type_text(w, text):
    c = w.edit.textCursor()
    c.insertText(text)
    w.edit.setTextCursor(c)


def test_spell_checker_finds_errors_and_suggests(app, tmp_path, monkeypatch):
    monkeypatch.setattr(spell, "_dict_file", lambda: tmp_path / "dict.txt")
    sp = spell.Speller()
    assert sp.is_wrong("recieve") and not sp.is_wrong("receive") and not sp.is_wrong("NASA") and not sp.is_wrong("a")
    assert "receive" in sp.suggestions("recieve")
    sp.learn("Shadowoffice")
    assert not sp.is_wrong("shadowoffice") and "shadowoffice" in (tmp_path / "dict.txt").read_text()
    assert spell.Speller("es").is_wrong("recieve") is True and not spell.Speller("es").is_wrong("hola")
    w = DocWidget()
    w.edit.setPlainText("This is a tset of the speling checker.")
    w.edit.highlighter.rehighlight()
    blk = w.edit.document().begin()
    fmts = blk.layout().formats()
    words = {blk.text()[f.start:f.start + f.length] for f in fmts}
    assert {"tset", "speling"} <= words and "checker" not in words


def test_named_styles_update_and_docx(app, tmp_path):
    w = DocWidget()
    w.edit.setPlainText("Big title\nSub\nBody")
    for i, name in enumerate(["Title", "Subtitle", "Normal"]):
        c = w.edit.textCursor()
        c.setPosition(w.edit.document().findBlockByNumber(i).position())
        w.edit.setTextCursor(c)
        w.set_style(name)
    b0 = w.edit.document().findBlockByNumber(0)
    assert docstyles.block_style(b0) == "Title" and _first_size(b0) == 28
    # redefine Title from a new look: every Title paragraph follows
    c = w.edit.textCursor()
    c.setPosition(0)
    c.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
    w.edit.setTextCursor(c)
    from PySide6.QtGui import QTextCharFormat
    cf = QTextCharFormat(); cf.setFontPointSize(40)
    c.mergeCharFormat(cf)
    c.setPosition(0); w.edit.setTextCursor(c)
    w.update_style()
    assert w.style_defs["Title"]["size"] == 40
    p = tmp_path / "s.docx"
    w.save_file(str(p))
    from docx import Document
    assert [x.style.name for x in Document(str(p)).paragraphs] == ["Title", "Subtitle", "Normal"]
    w2 = DocWidget(); w2.open_file(str(p))
    assert docstyles.block_style(w2.edit.document().findBlockByNumber(1)) == "Subtitle"


def test_table_of_contents_builds_and_updates(app):
    w = DocWidget()
    w.edit.setPlainText("Intro\ntext\nMethods\nmore")
    for n, lvl in ((0, "Heading 1"), (2, "Heading 2")):
        c = w.edit.textCursor()
        c.setPosition(w.edit.document().findBlockByNumber(n).position())
        w.edit.setTextCursor(c)
        w.set_style(lvl)
    c = w.edit.textCursor(); c.setPosition(0); w.edit.setTextCursor(c)
    w.insert_toc()
    texts = [b.text() for b in _blocks(w)]
    assert "Table of Contents" in texts and any(t.startswith("Intro\t") for t in texts) and any(t.startswith("Methods\t") for t in texts)
    # add a heading, update: entries grow, the old TOC is replaced and not duplicated
    c = w.edit.textCursor(); c.movePosition(QTextCursor.End); c.insertBlock(); c.insertText("Results"); w.edit.setTextCursor(c)
    w.set_style("Heading 1")
    w.update_toc()
    texts = [b.text() for b in _blocks(w)]
    assert texts.count("Table of Contents") == 1 and any(t.startswith("Results\t") for t in texts)
    assert w.edit.document().toPlainText().count("Intro") == 2           # heading + one TOC entry


def _first_size(b):
    return b.begin().fragment().charFormat().fontPointSize()


def _blocks(w):
    b = w.edit.document().begin()
    while b.isValid():
        yield b
        b = b.next()


def test_track_changes_accept_reject_and_docx(app, tmp_path):
    w = DocWidget()
    w.edit.setPlainText("Hello world")
    w.a_track.setChecked(True); w.toggle_tracking()
    c = w.edit.textCursor(); c.setPosition(5); w.edit.setTextCursor(c)
    type_text(w, " brave")
    assert w.reviewer.changes() and w.reviewer.changes()[0][2] == "ins"
    c = w.edit.textCursor()
    c.setPosition(w.edit.toPlainText().index("world")); c.setPosition(c.position() + 5, QTextCursor.KeepAnchor)
    w.reviewer.delete_selection(c, False)
    kinds = [x[2] for x in w.reviewer.changes()]
    assert kinds == ["ins", "del"] and w.edit.toPlainText() == "Hello brave world"      # deleted text stays, struck through
    p = tmp_path / "t.docx"
    w.save_file(str(p))
    import zipfile
    xml = zipfile.ZipFile(p).read("word/document.xml").decode()
    assert "<w:ins " in xml and "<w:del " in xml and "w:delText" in xml
    w2 = DocWidget(); w2.open_file(str(p))
    assert [x[2] for x in w2.reviewer.changes()] == ["ins", "del"] and w2.edit.toPlainText() == "Hello brave world"
    w.resolve(True)                                             # accept all: insertion kept, deletion applied
    assert w.edit.toPlainText() == "Hello brave " and not w.reviewer.changes()
    w2.resolve(False)                                           # reject all: back to the original
    assert w2.edit.toPlainText() == "Hello world"


def test_comments_and_footnotes(app, tmp_path):
    w = DocWidget()
    w.edit.setPlainText("Alpha beta gamma")
    c = w.edit.textCursor(); c.setPosition(6); c.setPosition(10, QTextCursor.KeepAnchor); w.edit.setTextCursor(c)
    w.add_comment("Check this word")
    cid = next(iter(w.comments))
    rng = review.comment_ranges(w.edit.document())[cid]
    assert w.edit.toPlainText()[rng[0]:rng[1]] == "beta" and w.comment_list.count() == 1
    p = tmp_path / "c.docx"
    w.save_file(str(p))
    w2 = DocWidget(); w2.open_file(str(p))
    assert list(w2.comments.values())[0]["text"] == "Check this word"
    r2 = review.comment_ranges(w2.edit.document())
    assert w2.edit.toPlainText()[list(r2.values())[0][0]:list(r2.values())[0][1]] == "beta"
    w.comment_list.setCurrentRow(0); w.delete_comment()
    assert not review.comment_ranges(w.edit.document())
    # footnotes renumber as notes are added in front of others
    w3 = DocWidget(); w3.edit.setPlainText("One. Two.")
    c = w3.edit.textCursor(); c.setPosition(9); w3.edit.setTextCursor(c); w3.add_footnote("second source")
    c = w3.edit.textCursor(); c.setPosition(4); w3.edit.setTextCursor(c); w3.add_footnote("first source")
    t = w3.edit.toPlainText()
    assert "One.1 Two.2" in t and "1. first source" in t and "2. second source" in t and "Footnotes" in t


def test_templates_and_merge(app, tmp_path):
    w = DocWidget()
    templates.load_doc_template(w, "Invoice")
    assert "INVOICE" in w.edit.toPlainText() and {"Customer name", "Total", "Date"} <= set(merge.placeholders(w.edit.document()))
    assert len(embed.doc_tables(w.edit.document())) == 1
    recs = [{"Customer name": "Ali", "Total": "100", "Date": "1 Jan"}, {"Customer name": "Sara", "Total": "250", "Date": "2 Jan"}]
    one = merge.fill(w.edit.document(), recs[0]).toPlainText()
    assert "Ali" in one and "{{Customer name}}" not in one and "{{Your company}}" in one
    both = merge.combine(w.edit.document(), recs).toPlainText()
    assert "Ali" in both and "Sara" in both
    # separate files
    import shadowoffice.doc_widget as dw
    w.merge_records(recs, 2, "Customer name") if False else None
    for mode, ext in ((1, ".pdf"), (2, ".docx")):
        from PySide6.QtWidgets import QFileDialog
        QFileDialog.getExistingDirectory = staticmethod(lambda *a, **k: str(tmp_path))
        from PySide6.QtWidgets import QMessageBox
        QMessageBox.information = staticmethod(lambda *a, **k: None)
        w.merge_records(recs, mode, "Customer name")
        assert (tmp_path / f"Ali{ext}").exists() and (tmp_path / f"Sara{ext}").exists()
    win = MainWindow()
    s = win.make_from_template("sheet", "Monthly budget")
    assert s.model.sheet.display_value(10, 1) == 0 and "Total" == s.model.sheet.display_value(10, 0) and s.model.freeze == (1, 0)
    s.model.setData(s.model.index(1, 1), "500"); s.model.setData(s.model.index(1, 2), "450")
    assert s.model.sheet.display_value(1, 3) == 50 and s.model.sheet.display_value(10, 3) == 50
    ln = win.make_from_template("sheet", "Loan calculator")
    assert abs(ln.model.sheet.display_value(6, 1) - 386.66) < 0.1
    for name in templates.SHEET_TEMPLATES:
        win.make_from_template("sheet", name)
    for name in templates.DOC_TEMPLATES:
        assert win.make_from_template("doc", name).edit.toPlainText().strip()
    win.tabs.clear()


def test_linked_table_and_chart_refresh(app):
    from shadowoffice import embed_ui
    from PySide6.QtWidgets import QDialog
    win = MainWindow()
    s = win.new_sheet(); d = win.new_doc()
    s.model.set_cells({(0, 0): "A", (0, 1): "B", (1, 0): "x", (1, 1): 5}, "x")
    from shadowoffice.chart import ChartSpec
    s.model.set_charts([ChartSpec(sheet=s.model.name, r1=0, c1=0, r2=1, c2=1)])
    seq = iter([("table", None), ("existing", 0)])
    embed_ui.EmbedDialog.exec = lambda self: QDialog.Accepted
    embed_ui.EmbedDialog.choice = lambda self: (self.sources[0], (0, 0, 1, 1), *next(seq))
    d.insert_from_spreadsheet(); d.insert_from_spreadsheet()
    s.model.setData(s.model.index(1, 1), "42")
    from PySide6.QtWidgets import QMessageBox
    QMessageBox.information = staticmethod(lambda *a, **k: None)
    ok, missing = d.refresh_embedded()
    assert ok == 2 and missing == 0
    assert embed.table_rows(embed.doc_tables(d.edit.document())[0])[1] == ["x", "42"]
    win.tabs.clear()


def test_other_formats_round_trip(app, tmp_path):
    w = DocWidget()
    w.edit.setHtml("<h1>Title here</h1><p>Some <b>bold</b> and <i>italic</i> text.</p><ul><li>one</li><li>two</li></ul>"
                   "<table border='1'><tr><td>a</td><td>b</td></tr></table>")
    w._style_headings()
    for ext in (".odt", ".md", ".rtf", ".html", ".txt"):
        p = tmp_path / f"f{ext}"
        w.save_file(str(p))
        assert p.stat().st_size > 20, ext
    r = DocWidget(); r.open_file(str(tmp_path / "f.odt"))
    t = r.edit.toPlainText()
    assert "Title here" in t and "bold" in t and "one" in t and len(embed.doc_tables(r.edit.document())) == 1
    assert docstyles.block_style(r.edit.document().begin()) == "Heading 1"
    r2 = DocWidget(); r2.open_file(str(tmp_path / "f.md"))
    assert "Title here" in r2.edit.toPlainText() and "bold" in r2.edit.toPlainText()
    r3 = DocWidget(); r3.open_file(str(tmp_path / "f.rtf"))
    assert "Title here" in r3.edit.toPlainText() and "italic" in r3.edit.toPlainText()
    assert "{\\rtf1" in (tmp_path / "f.rtf").read_text() and "\\b" in (tmp_path / "f.rtf").read_text()


def test_pdf_import_text_and_pictures(app, tmp_path):
    w = DocWidget()
    w.edit.setHtml("<h1>Big heading</h1><p>Body paragraph of the pdf document.</p>")
    w._style_headings()
    pdf = tmp_path / "x.pdf"
    w.export_pdf(str(pdf))
    t = DocWidget(); t.insert_pdf(str(pdf), "Editable text (best effort)")
    assert "Big heading" in t.edit.toPlainText() and "Body paragraph" in t.edit.toPlainText()
    pic = DocWidget(); pic.insert_pdf(str(pdf), "Pages as pictures")
    assert "￼" in pic.edit.toPlainText()                                 # an image was inserted
    o = DocWidget(); o.open_file(str(pdf))
    assert "Big heading" in o.edit.toPlainText()
