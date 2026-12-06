import io

import pytest
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QImage, QTextCursor, QTextDocument

from shadowoffice import branding, docx_io
from shadowoffice.chart import chart_data
from shadowoffice.doc_widget import DocWidget
from shadowoffice.main_window import MainWindow
from shadowoffice.sheet_model import Fmt, SheetModel
from shadowoffice.formula import shift_formula
from shadowoffice.sheet_widget import SheetWidget
from shadowoffice import xlsx_io


def test_branding_integrity(monkeypatch):
    branding.verify()
    monkeypatch.setitem(branding._ASSETS, "emblem_dark", (branding._EMBLEM_LIGHT, branding._EMBLEM_DARK_SHA))
    with pytest.raises(RuntimeError):
        branding.asset("emblem_dark")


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


def test_number_formats(app):
    m = SheetModel()
    m.setData(m.index(0, 0), "1234.5")
    m.apply_format([(0, 0)], numfmt="currency")
    assert m.data(m.index(0, 0)) == "$1,234.50"
    m.apply_format([(0, 0)], numfmt="percent")
    assert m.data(m.index(0, 0)) == "123450.00%"


def test_sort(app):
    m = SheetModel()
    for i, v in enumerate([3, 1, 2]):
        m.setData(m.index(i, 0), str(v))
        m.setData(m.index(i, 1), f"=A{i + 1}*10")
    m.sort_column(0)
    assert [m.data(m.index(i, 0)) for i in range(3)] == ["1", "2", "3"]
    assert [m.data(m.index(i, 1)) for i in range(3)] == ["10", "20", "30"]
    m.sort_column(0, descending=True)
    assert [m.data(m.index(i, 0)) for i in range(3)] == ["3", "2", "1"]


def testshift_formula():
    assert shift_formula("=A1+$B$2+C3", 1, 1) == "=B2+$B$2+D4"
    assert shift_formula('=A1&"A1"', 2, 0) == '=A3&"A1"'


def test_fill_down_and_copy_paste(app):
    w = SheetWidget()
    m = w.model
    m.setData(m.index(0, 0), "1"); m.setData(m.index(1, 0), "2")
    m.setData(m.index(0, 1), "=A1*2")
    w.view.setCurrentIndex(m.index(0, 1))
    from PySide6.QtCore import QItemSelection, QItemSelectionModel
    w.view.selectionModel().select(QItemSelection(m.index(0, 1), m.index(1, 1)), QItemSelectionModel.ClearAndSelect)
    w.fill_down()
    assert m.data(m.index(1, 1)) == "4"
    w.view.setCurrentIndex(m.index(0, 1))
    w.view.selectionModel().select(m.index(0, 1), QItemSelectionModel.ClearAndSelect)
    w.copy()
    w.view.setCurrentIndex(m.index(5, 3))
    w.paste()
    assert m.sheet.raw(5, 3) == "=C6*2"


def test_autosum(app):
    w = SheetWidget()
    m = w.model
    for i in range(3):
        m.setData(m.index(i, 0), str(i + 1))
    w.view.setCurrentIndex(m.index(3, 0))
    w.autosum()
    assert m.data(m.index(3, 0)) == "6"


def test_xlsx_roundtrip(app, tmp_path):
    m = SheetModel()
    m.setData(m.index(0, 0), "Item"); m.setData(m.index(0, 1), "Cost")
    m.setData(m.index(1, 0), "Tea"); m.setData(m.index(1, 1), "2.5")
    m.setData(m.index(2, 1), "=SUM(B2:B2)*2")
    m.apply_format([(0, 0), (0, 1)], bold=True, bg="#ffee58")
    m.apply_format([(1, 1)], numfmt="currency")
    p = tmp_path / "t.xlsx"
    xlsx_io.save_xlsx(m, p)
    m2 = SheetModel()
    xlsx_io.load_xlsx(m2, p)
    assert m2.sheet.raw(2, 1) == "=SUM(B2:B2)*2" and m2.data(m2.index(2, 1)) == "5"
    assert m2.fmt(0, 0).bold and m2.fmt(0, 0).bg.lower() == "#ffee58" and m2.fmt(1, 1).numfmt == "currency"
    from openpyxl import load_workbook
    assert load_workbook(p).active["B3"].value == "=SUM(B2:B2)*2"


def test_csv_roundtrip(app, tmp_path):
    m = SheetModel()
    m.setData(m.index(0, 0), "a,b"); m.setData(m.index(0, 1), "3"); m.setData(m.index(1, 1), "=B1*2")
    p = tmp_path / "t.csv"
    xlsx_io.save_csv(m, p)
    m2 = SheetModel()
    xlsx_io.load_csv(m2, p)
    assert m2.sheet.raw(0, 0) == "a,b" and m2.sheet.raw(1, 1) == 6


def test_chart_data(app):
    m = SheetModel()
    for i, (n, v) in enumerate([("Name", "Sales"), ("A", 3), ("B", 5)]):
        m.setData(m.index(i, 0), n); m.setData(m.index(i, 1), str(v))
    labels, series = chart_data(m, 0, 0, 2, 1)
    assert labels == ["A", "B"] and series == [("Sales", [3.0, 5.0])]


def test_docx_roundtrip(app, tmp_path):
    w = DocWidget()
    c = w.edit.textCursor()
    w.set_style("Heading 1")
    w.edit.textCursor().insertText("Title")
    w.edit.textCursor().insertBlock()
    w.set_style("Normal")
    c = w.edit.textCursor()
    c.insertText("plain ")
    from PySide6.QtGui import QTextCharFormat, QFont
    f = QTextCharFormat(); f.setFontWeight(QFont.Bold); f.setForeground(QColor("#cc0000"))
    c.insertText("bold red", f)
    c.insertBlock()
    w.edit.setTextCursor(c)
    w.make_list(__import__("PySide6.QtGui", fromlist=["QTextListFormat"]).QTextListFormat.ListDisc)
    c = w.edit.textCursor()
    c.insertText("item one")
    c.insertBlock()
    c.insertText("item two")
    p = tmp_path / "t.docx"
    w.save_file(str(p))
    from docx import Document
    d = Document(str(p))
    texts = [(x.style.name, x.text) for x in d.paragraphs]
    assert texts[0] == ("Heading 1", "Title")
    assert d.paragraphs[0].runs[0].font.size.pt == 22 and d.paragraphs[0].runs[0].bold
    assert any(t == "plain bold red" for _, t in texts)
    assert ("List Bullet", "item one") in texts and ("List Bullet", "item two") in texts
    bold_run = [r for x in d.paragraphs for r in x.runs if r.text == "bold red"][0]
    assert bold_run.bold and str(bold_run.font.color.rgb) == "CC0000"
    w2 = DocWidget()
    w2.open_file(str(p))
    assert "Title" in w2.edit.toPlainText() and "item two" in w2.edit.toPlainText()
    assert w2.edit.document().firstBlock().blockFormat().headingLevel() == 1


def test_docx_table_and_picture(app, tmp_path):
    w = DocWidget()
    cur = w.edit.textCursor()
    t = cur.insertTable(2, 2)
    t.cellAt(0, 0).firstCursorPosition().insertText("A1")
    t.cellAt(1, 1).firstCursorPosition().insertText("B2")
    img = QImage(40, 20, QImage.Format_RGB32); img.fill(QColor("#2e9bff"))
    png = tmp_path / "i.png"; img.save(str(png))
    w.edit.moveCursor(QTextCursor.End)
    w.insert_picture(str(png))
    p = tmp_path / "t.docx"
    w.save_file(str(p))
    from docx import Document
    d = Document(str(p))
    assert d.tables and d.tables[0].cell(0, 0).text == "A1" and d.tables[0].cell(1, 1).text == "B2"
    assert len(d.inline_shapes) == 1
    w2 = DocWidget()
    w2.open_file(str(p))
    assert "A1" in w2.edit.toPlainText() and "B2" in w2.edit.toPlainText()
    assert "<img" in w2.edit.document().toHtml()


def test_pdf_export(app, tmp_path):
    w = DocWidget()
    w.edit.setPlainText("Hello PDF " * 50)
    out = tmp_path / "o.pdf"
    w.export_pdf(str(out))
    assert out.read_bytes().startswith(b"%PDF") and out.stat().st_size > 1000


def test_main_window_tabs_and_open(app, tmp_path):
    win = MainWindow()
    assert win.tabs.count() == 1
    s = win.new_sheet()
    s.model.setData(s.model.index(0, 0), "7")
    assert s.modified and win.tabs.count() == 2
    win.close_tab = lambda i: None
