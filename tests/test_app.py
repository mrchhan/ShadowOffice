import pytest
from PySide6.QtCore import QItemSelectionModel, QItemSelection, Qt
from PySide6.QtGui import QColor, QFont, QImage, QTextCharFormat, QTextCursor, QTextListFormat

from shadowoffice import branding, docx_io, printing, xlsx_io
from shadowoffice.chart import chart_data
from shadowoffice.doc_widget import DocWidget
from shadowoffice.formula import shift_formula
from shadowoffice.main_window import MainWindow
from shadowoffice.printing import PageSetup
from shadowoffice.sheet_model import CondRule, Fmt, SheetModel
from shadowoffice.sheet_widget import SheetWidget


def fill(m, rows):
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            if v is not None:
                m.setData(m.index(r, c), str(v))


def select(w, r1, c1, r2, c2):
    w.select_range(r1, c1, r2, c2)


def test_branding_integrity(monkeypatch):
    branding.verify()
    monkeypatch.setitem(branding._ASSETS, "emblem_dark", (branding._EMBLEM_LIGHT, branding._EMBLEM_DARK_SHA))
    with pytest.raises(RuntimeError):
        branding.asset("emblem_dark")


# ---------------------------------------------------------------------------------------------- spreadsheet model
def test_model_edit_undo_format(app):
    m = SheetModel()
    m.setData(m.index(0, 0), "5")
    m.setData(m.index(1, 0), "=A1*3")
    assert m.data(m.index(1, 0)) == "15" and m.data(m.index(1, 0), Qt.EditRole) == "=A1*3"
    m.toggle_format([(0, 0)], "bold")
    assert m.fmt(0, 0).bold
    m.undo.undo()
    assert not m.fmt(0, 0).bold
    m.undo.undo(); m.undo.undo()
    assert m.data(m.index(0, 0)) is None
    m.undo.redo()
    assert m.data(m.index(0, 0)) == "5"


def test_number_formats_and_decimals(app):
    m = SheetModel()
    m.setData(m.index(0, 0), "1234.5")
    m.apply_format([(0, 0)], numfmt="currency")
    assert m.data(m.index(0, 0)) == "$1,234.50"
    m.apply_format([(0, 0)], numfmt="percent")
    assert m.data(m.index(0, 0)) == "123450.00%"
    m.apply_format([(0, 0)], numfmt="number", decimals=0)
    assert m.data(m.index(0, 0)) == "1,234"


def test_sort_follows_rows(app):
    m = SheetModel()
    for i, v in enumerate([3, 1, 2]):
        m.setData(m.index(i, 0), str(v))
        m.setData(m.index(i, 1), f"=A{i + 1}*10")
    m.sort_column(0)
    assert [m.data(m.index(i, 0)) for i in range(3)] == ["1", "2", "3"]
    assert [m.data(m.index(i, 1)) for i in range(3)] == ["10", "20", "30"]
    m.sort_column(0, descending=True)
    assert [m.data(m.index(i, 0)) for i in range(3)] == ["3", "2", "1"]
    m.undo.undo()
    assert [m.data(m.index(i, 0)) for i in range(3)] == ["1", "2", "3"]


def test_shift_formula():
    assert shift_formula("=A1+$B$2+C3", 1, 1) == "=B2+$B$2+D4"
    assert shift_formula('=A1&"A1"', 2, 0) == '=A3&"A1"'
    assert shift_formula("=Data!A1+'Q1 2026'!B2", 1, 0) == "=Data!A2+'Q1 2026'!B3"


def test_fill_down_copy_paste_and_autosum(app):
    w = SheetWidget()
    m = w.model
    fill(m, [[1, "=A1*2"], [2, None]])
    select(w, 0, 1, 1, 1)
    w.fill_down()
    assert m.data(m.index(1, 1)) == "4"
    select(w, 0, 1, 0, 1)
    w.copy()
    w.view.setCurrentIndex(m.index(5, 3))
    w.paste()
    assert m.sheet.raw(5, 3) == "=C6*2"
    for i in range(3):
        m.setData(m.index(8 + i, 0), str(i + 1))
    w.view.setCurrentIndex(m.index(11, 0))
    w.autosum()
    assert m.data(m.index(11, 0)) == "6"


# ---------------------------------------------------------------------------------------------- multi-sheet, structure
def test_multiple_sheets_and_cross_references(app):
    w = SheetWidget()
    w.model.setData(w.model.index(0, 0), "7")
    s2 = w.add_sheet()
    assert w.tabbar.count() == 2 and w.model is s2 and s2.name == "Sheet2"
    s2.setData(s2.index(0, 0), "=Sheet1!A1*2")
    assert s2.data(s2.index(0, 0)) == "14"
    w.book.models[0].setData(w.book.models[0].index(0, 0), "10")
    assert s2.data(s2.index(0, 0)) == "20"
    assert w.book.rename(s2, "Totals") and s2.name == "Totals" and w.book.engine["Totals"] is s2.sheet
    s2.setData(s2.index(1, 0), "=Totals!A1+1")
    assert s2.data(s2.index(1, 0)) == "21"
    assert not w.book.rename(s2, "Sheet1") and not w.book.rename(s2, "bad/name")


def test_rename_updates_formulas_that_use_the_old_name(app):
    w = SheetWidget()
    a = w.model
    b = w.add_sheet()
    a.setData(a.index(0, 0), "=Sheet2!A1+1")
    b.setData(b.index(0, 0), "4")
    assert a.data(a.index(0, 0)) == "5"
    w.book.rename(b, "Cost Data")
    assert a.sheet.raw(0, 0) == "='Cost Data'!A1+1" and a.data(a.index(0, 0)) == "5"


def test_insert_delete_rows_cols_with_undo(app):
    m = SheetModel()
    fill(m, [[1, 10], [2, 20], [3, 30]])
    m.setData(m.index(3, 0), "=SUM(A1:A3)")
    m.apply_format([(1, 0)], bold=True)
    m.insert_rows(1, 1)
    assert m.sheet.raw(4, 0) == "=SUM(A1:A4)" and m.data(m.index(4, 0)) == "6"
    assert m.fmt(2, 0).bold and not m.fmt(1, 0).bold
    m.undo.undo()
    assert m.sheet.raw(3, 0) == "=SUM(A1:A3)" and m.fmt(1, 0).bold
    m.undo.redo()
    m.delete_rows(1, 1)                                         # remove the blank row again
    assert m.sheet.raw(3, 0) == "=SUM(A1:A3)"
    m.insert_cols(0, 1)
    assert m.sheet.raw(3, 1) == "=SUM(B1:B3)" and m.data(m.index(0, 1)) == "1" and m.data(m.index(0, 0)) is None
    m.delete_cols(1, 1)                                         # deleting the column the formula sums -> the sum is gone
    assert m.sheet.raw(3, 1) is None and m.data(m.index(0, 1)) == "10"


def test_merge_and_cond_format(app):
    w = SheetWidget()
    m = w.model
    fill(m, [["Title", "x", None], [5, 15, 25]])
    m.merge((0, 0, 0, 2))
    assert m.merges == [(0, 0, 0, 2)] and m.sheet.raw(0, 1) is None and m.fmt(0, 0).align == "center"
    w._structure_changed()
    assert w.view.rowSpan(0, 0) == 1 and w.view.columnSpan(0, 0) == 3
    m.merge((0, 0, 0, 2), on=False)
    assert m.merges == []
    m.add_cond(CondRule(1, 0, 1, 2, ">", "10"))
    assert m.cond_style(1, 0) is None and m.cond_style(1, 1) and m.cond_style(1, 2)
    assert m.data(m.index(1, 1), Qt.BackgroundRole).color().name() == "#ffc7ce"
    m.add_cond(CondRule(1, 0, 1, 2, "contains", "x", "", "#c6efce", "#006100"))
    m.undo.undo(); m.undo.undo()
    assert m.cond == []


def test_borders_wrap_size_and_toolbar_actions(app):
    w = SheetWidget()
    m = w.model
    fill(m, [["a", "b"], ["c", "d"]])
    m.set_border((0, 0, 1, 1), "outside")
    assert m.fmt(0, 0).border == "lt" and m.fmt(1, 1).border == "br"
    m.set_border((0, 0, 1, 1), "all")
    assert sorted(m.fmt(0, 1).border) == sorted("tblr")
    m.set_border((0, 0, 1, 1), "none")
    assert m.fmt(0, 0).border == ""
    select(w, 0, 0, 1, 1)
    w.toggle_wrap()
    assert m.fmt(0, 0).wrap
    w.size_box.setCurrentIndex(5)
    w.size_box.activated.emit(5)
    assert m.fmt(0, 0).size == 12
    w._decimals(1)
    assert m.fmt(0, 0).decimals >= 0


def test_find_replace_sheet(app):
    w = SheetWidget()
    m = w.model
    fill(m, [["apple", "pear"], ["Apple pie", "=A1&\"!\""]])
    assert w.find_next("apple") and (w.view.currentIndex().row(), w.view.currentIndex().column()) == (1, 0)
    assert w.find_next("APPLE", case=True) is False
    assert w.replace_all("apple", "plum") == 2
    assert m.sheet.raw(0, 0) == "plum" and m.sheet.raw(1, 0) == "plum pie" and m.sheet.raw(1, 1) == '=A1&"!"'
    assert w.replace_all("A1", "B1", case=True) == 1 and m.sheet.raw(1, 1) == '=B1&"!"'      # formulas are searched too


def test_status_text_sum(app):
    w = SheetWidget()
    fill(w.model, [[1], [2], [3]])
    select(w, 0, 0, 2, 0)
    assert "Sum: 6" in w.stats_text() and "Count: 3" in w.stats_text()


def test_sheet_delete_and_move(app, monkeypatch):
    from PySide6.QtWidgets import QMessageBox
    w = SheetWidget()
    w.add_sheet(); w.add_sheet()
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: QMessageBox.Yes)
    w.delete_sheet(1)
    assert [m.name for m in w.book.models] == ["Sheet1", "Sheet3"] and list(w.book.engine) == ["Sheet1", "Sheet3"]
    assert w.modified


# ---------------------------------------------------------------------------------------------- xlsx / csv
def test_xlsx_roundtrip_everything(app, tmp_path):
    w = SheetWidget()
    m = w.model
    fill(m, [["Item", "Cost", None], ["Tea", 2.5, None]])
    m.setData(m.index(2, 1), "=SUM(B2:B2)*2")
    m.apply_format([(0, 0), (0, 1)], bold=True, bg="#ffee58", size=14)
    m.apply_format([(1, 1)], numfmt="currency")
    m.set_border((0, 0, 1, 1), "all")
    m.apply_format([(1, 0)], wrap=True)
    m.merge((4, 0, 4, 2))
    m.add_cond(CondRule(1, 1, 3, 1, ">", "1", "", "#c6efce", "#006100"))
    m.add_cond(CondRule(1, 0, 1, 0, "contains", "ea"))
    m.col_widths[0] = 140
    s2 = w.add_sheet("Other Sheet")
    s2.setData(s2.index(0, 0), "='Sheet1'!B2*10")
    p = tmp_path / "t.xlsx"
    w.save_file(str(p))
    assert not w.modified
    from openpyxl import load_workbook
    wb = load_workbook(p)
    assert wb.sheetnames == ["Sheet1", "Other Sheet"] and wb["Sheet1"]["B3"].value == "=SUM(B2:B2)*2"
    assert "A5:C5" in [str(r) for r in wb["Sheet1"].merged_cells.ranges]
    w2 = SheetWidget()
    w2.open_file(str(p))
    a, b = w2.book.models
    assert a.name == "Sheet1" and b.name == "Other Sheet"
    assert a.data(a.index(2, 1)) == "5" and b.data(b.index(0, 0)) == "25"
    f = a.fmt(0, 0)
    assert f.bold and f.bg.lower() == "#ffee58" and f.size == 14 and set(f.border) == set("tblr")
    assert a.fmt(1, 1).numfmt == "currency" and a.fmt(1, 0).wrap
    assert a.merges == [(4, 0, 4, 2)] and abs(a.col_widths[0] - 140) <= 7
    assert any(r.op == ">" and r.v1 == "1" for r in a.cond) and any(r.op == "contains" and r.v1 == "ea" for r in a.cond)


def test_csv_roundtrip(app, tmp_path):
    m = SheetModel()
    m.setData(m.index(0, 0), "a,b"); m.setData(m.index(0, 1), "3"); m.setData(m.index(1, 1), "=B1*2")
    p = tmp_path / "t.csv"
    xlsx_io.save_csv(m, p)
    book = xlsx_io.load_csv(p)
    m2 = book.models[0]
    assert m2.sheet.raw(0, 0) == "a,b" and m2.sheet.raw(1, 1) == 6 and m2.name == "t"


def test_chart_data(app):
    m = SheetModel()
    fill(m, [["Name", "Sales"], ["A", 3], ["B", 5]])
    labels, series = chart_data(m, 0, 0, 2, 1)
    assert labels == ["A", "B"] and series == [("Sales", [3.0, 5.0])]


# ---------------------------------------------------------------------------------------------- documents
def type_(w, text, fmt=None):
    c = w.edit.textCursor()
    c.insertText(text, fmt) if fmt else c.insertText(text)


def test_docx_roundtrip_text_styles(app, tmp_path):
    w = DocWidget()
    w.set_style("Heading 1")
    type_(w, "Title")
    w.edit.textCursor().insertBlock()
    w.set_style("Normal")
    type_(w, "plain ")
    f = QTextCharFormat(); f.setFontWeight(QFont.Bold); f.setForeground(QColor("#cc0000")); f.setBackground(QColor("#ffee58"))
    type_(w, "bold red", f)
    f2 = QTextCharFormat(); f2.setVerticalAlignment(QTextCharFormat.AlignSuperScript)
    type_(w, "2", f2)
    w.edit.textCursor().insertBlock()
    w.make_list(QTextListFormat.ListDisc)
    type_(w, "item one")
    w.edit.textCursor().insertBlock()
    type_(w, "item two")
    w.set_line_spacing(150)
    p = tmp_path / "t.docx"
    w.save_file(str(p))
    from docx import Document
    d = Document(str(p))
    texts = [(x.style.name, x.text) for x in d.paragraphs]
    assert texts[0] == ("Heading 1", "Title") and d.paragraphs[0].runs[0].font.size.pt == 22 and d.paragraphs[0].runs[0].bold
    assert any(t == "plain bold red2" for _, t in texts)
    assert ("List Bullet", "item one") in texts and ("List Bullet", "item two") in texts
    run = [r for x in d.paragraphs for r in x.runs if r.text == "bold red"][0]
    assert run.bold and str(run.font.color.rgb) == "CC0000" and "FFEE58" in run._r.xml
    assert [r for x in d.paragraphs for r in x.runs if r.text == "2"][0].font.superscript
    assert d.paragraphs[-1].paragraph_format.line_spacing == 1.5
    w2 = DocWidget()
    w2.open_file(str(p))
    assert "Title" in w2.edit.toPlainText() and "item two" in w2.edit.toPlainText()
    assert w2.edit.document().firstBlock().blockFormat().headingLevel() == 1
    last = w2.edit.document().lastBlock().blockFormat()
    assert last.lineHeight() == 150


def test_docx_table_picture_link_pagebreak(app, tmp_path):
    w = DocWidget()
    w.edit.textCursor().insertText("Intro ")
    link = QTextCharFormat(); link.setAnchor(True); link.setAnchorHref("https://example.com/x"); link.setForeground(QColor("#1a5fd0"))
    w.edit.textCursor().insertText("click here", link)
    w.edit.textCursor().insertBlock()
    cur = w.edit.textCursor()
    t = cur.insertTable(2, 2)
    t.cellAt(0, 0).firstCursorPosition().insertText("A1")
    t.cellAt(1, 1).firstCursorPosition().insertText("B2")
    img = QImage(40, 20, QImage.Format_RGB32); img.fill(QColor("#2e9bff"))
    png = tmp_path / "i.png"; img.save(str(png))
    w.edit.moveCursor(QTextCursor.End)
    w.insert_picture(str(png))
    w.insert_page_break()
    w.edit.textCursor().insertText("after the break")
    p = tmp_path / "t.docx"
    w.save_file(str(p))
    from docx import Document
    d = Document(str(p))
    assert d.tables[0].cell(0, 0).text == "A1" and d.tables[0].cell(1, 1).text == "B2" and len(d.inline_shapes) == 1
    assert "https://example.com/x" in [r.target_ref for r in d.part.rels.values() if r.is_external]
    assert d.paragraphs[-1].paragraph_format.page_break_before
    w2 = DocWidget()
    w2.open_file(str(p))
    html = w2.edit.document().toHtml()
    assert "<img" in html and "https://example.com/x" in html and "click here" in w2.edit.toPlainText()
    assert "A1" in w2.edit.toPlainText() and "B2" in w2.edit.toPlainText()


def test_page_setup_header_footer_roundtrip(app, tmp_path):
    w = DocWidget()
    w.edit.setPlainText("Body")
    w.apply_setup(PageSetup(landscape=True, margin_tb=15, margin_lr=25, header="ACME Ltd", footer="Confidential", numbers=True))
    assert w.edit.width() > 1000 and w.modified
    p = tmp_path / "t.docx"
    w.save_file(str(p))
    from docx import Document
    sec = Document(str(p)).sections[0]
    assert sec.orientation == 1 and round(sec.left_margin.mm) == 25 and round(sec.top_margin.mm) == 15
    assert sec.header.paragraphs[0].text == "ACME Ltd" and "PAGE" in sec.footer._element.xml and "NUMPAGES" in sec.footer._element.xml
    w2 = DocWidget()
    w2.open_file(str(p))
    ps = w2.ps
    assert ps.landscape and ps.header == "ACME Ltd" and ps.footer == "Confidential" and ps.numbers and ps.margin_lr == 25


def test_table_tools(app):
    w = DocWidget()
    w.insert_table(2, 2)
    cur = w.edit.textCursor()
    table = cur.currentTable() or w.edit.document().rootFrame().childFrames()[0]
    w.edit.setTextCursor(table.cellAt(0, 0).firstCursorPosition())
    assert w.table_op("row_below") and table.rows() == 3
    assert w.table_op("col_right") and table.columns() == 3
    assert w.table_op("del_row") and table.rows() == 2
    assert w.table_op("del_col") and table.columns() == 2


def test_find_replace_doc(app):
    w = DocWidget()
    w.edit.setPlainText("one two Two three two")
    w.show_find()
    d = w._find
    d.find.setText("two"); d.repl.setText("2")
    d._all()
    assert w.edit.toPlainText() == "one 2 2 three 2"


def test_pdf_export_with_header_footer_and_pages(app, tmp_path):
    w = DocWidget()
    w.edit.setPlainText("Hello PDF paragraph.\n" * 400)
    w.apply_setup(PageSetup(header="My Header", footer="My Footer", numbers=True))
    out = tmp_path / "o.pdf"
    w.export_pdf(str(out))
    data = out.read_bytes()
    assert data.startswith(b"%PDF")
    import re
    assert len(re.findall(rb"/Type\s*/Page[^s]", data)) >= 2
    w._update_pages()
    assert w.page_count() >= 2 and "of" in w.stats_text()


def test_pdf_export_keeps_pictures(app, tmp_path):
    w = DocWidget()
    img = QImage(300, 200, QImage.Format_RGB32); img.fill(QColor("#ff0000"))
    png = tmp_path / "i.png"; img.save(str(png))
    w.insert_picture(str(png))
    out = tmp_path / "o.pdf"
    w.export_pdf(str(out))
    assert b"/Image" in out.read_bytes()


def test_print_preview_pages(app):
    w = DocWidget()
    w.edit.setPlainText("Line\n" * 300)
    ps = PageSetup(header="H", footer="F", numbers=True)
    pages = printing.render_pages(w.edit.document(), ps)
    assert len(pages) >= 3 and pages[0].width() == 794 and pages[0].height() == 1123
    dlg = printing.PreviewDialog(None, w.edit.document(), ps, lambda: None, lambda: None)
    assert dlg.page_count == len(pages)
    land = printing.render_pages(w.edit.document(), PageSetup(landscape=True))
    assert land[0].width() == 1123


def test_sheet_print_and_pdf(app, tmp_path):
    w = SheetWidget()
    fill(w.model, [["Name", "Qty"], ["Tea", 3], ["Coffee", 5]])
    w.model.apply_format([(0, 0), (0, 1)], bold=True, bg="#2e9bff")
    html = w.print_doc().toHtml()
    assert "Coffee" in html and "Qty" in html
    out = tmp_path / "s.pdf"
    w.export_pdf(str(out))
    assert out.read_bytes().startswith(b"%PDF")
    assert len(printing.render_pages(w.print_doc(), w.page_setup())) == 1


def test_word_count_and_stats(app):
    w = DocWidget()
    w.edit.setPlainText("one two three\nfour")
    assert w.word_count() == 4 and w.char_count(False) == 15 and "4 words" in w.stats_text()


# ---------------------------------------------------------------------------------------------- main window
def test_main_window_tabs_recent_and_open(app, tmp_path):
    from PySide6.QtCore import QSettings
    st = QSettings(str(tmp_path / "s.ini"), QSettings.IniFormat)
    win = MainWindow(st)
    assert win.tabs.count() == 1
    s = win.new_sheet()
    s.model.setData(s.model.index(0, 0), "7")
    assert s.modified and win.tabs.count() == 2
    p = tmp_path / "x.xlsx"
    s.save_file(str(p))
    win._add_recent(str(p))
    assert win.recent_menu.isEnabled() and win.recent_menu.actions()[0].text() == "x.xlsx"
    assert win.open_path(str(p)) and win.tabs.count() == 3
    d = tmp_path / "d.docx"
    w = DocWidget(); w.edit.setPlainText("hi"); w.save_file(str(d))
    assert win.open_path(str(d)) and isinstance(win.current(), DocWidget)
    assert win.recent_menu.actions()[0].text() == "d.docx" and win.recent_menu.actions()[1].text() == "x.xlsx"


def test_bad_files_do_not_crash(app, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QMessageBox
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: None)
    bad = tmp_path / "bad.docx"; bad.write_bytes(b"not a zip")
    badx = tmp_path / "bad.xlsx"; badx.write_bytes(b"not a zip")
    win = MainWindow()
    assert win.open_path(str(bad)) is False and win.open_path(str(badx)) is False
