from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDialog

from shadowoffice import embed, xlsx_io
from shadowoffice.chart import ChartSpec, chart_values, render_pixmap, KINDS
from shadowoffice.doc_widget import DocWidget
from shadowoffice.main_window import MainWindow
from shadowoffice.sheet_model import Book
from shadowoffice.sheet_widget import SheetWidget

DATA = [["Month", "Sales", "Cost"], ["Jan", 10, 4], ["Feb", 14, 6], ["Mar", 9, 5], ["Apr", 18, 7]]


def filled(widget=None):
    w = widget or SheetWidget()
    m = w.model
    m.set_cells({(r, c): v for r, row in enumerate(DATA) for c, v in enumerate(row)}, "x")
    return w


def test_chart_values_and_all_kinds_render(app):
    w = filled()
    m = w.model
    labels, series = chart_values(m, ChartSpec(sheet=m.name, r1=0, c1=0, r2=4, c2=2))
    assert labels == ["Jan", "Feb", "Mar", "Apr"] and series == [("Sales", [10.0, 14.0, 9.0, 5.0 + 13]), ("Cost", [4.0, 6.0, 5.0, 7.0])]
    for k in KINDS.values():
        c1 = 1 if k == "scatter" else 0
        pm = render_pixmap(m, ChartSpec(kind=k, sheet=m.name, r1=0, c1=c1, r2=4, c2=2, title="t"), 400, 250)
        img = pm.toImage()
        assert len({img.pixel(x, y) for x in range(0, 400, 7) for y in range(0, 250, 7)}) > 4, k    # not blank


def test_chart_lives_on_sheet_updates_and_shifts(app):
    w = filled()
    w.show()
    m = w.model
    m.set_charts([ChartSpec(sheet=m.name, r1=0, c1=0, r2=4, c2=2, x=50, y=120)])
    assert len(w._frames) == 1 and w._frames[0].isVisible()
    m.insert_rows(0, 2)
    assert (m.charts[0].r1, m.charts[0].r2) == (2, 6)
    m.undo.undo()
    assert (m.charts[0].r1, m.charts[0].r2) == (0, 4)
    m.delete_rows(0, 5)
    assert m.charts == []                                             # its data is gone, so is the chart
    m.undo.undo()
    assert len(m.charts) == 1 and len(w._frames) == 1
    # live: changing a number changes the series the chart draws
    m.setData(m.index(1, 1), "99")
    assert chart_values(m, m.charts[0])[1][0][1][0] == 99.0
    w.close()


def test_chart_follows_sheet_rename_and_other_sheet_data(app):
    w = filled()
    b = w.book
    s2 = b.add_sheet("Report")
    s2.charts = [ChartSpec(sheet=w.model.name, r1=0, c1=0, r2=4, c2=2)]
    old = w.model.name
    assert b.rename(w.model, "Data 2024")
    assert s2.charts[0].sheet == "Data 2024"
    assert chart_values(b.model("Data 2024"), s2.charts[0])[0][0] == "Jan"


def test_charts_round_trip_through_xlsx(app, tmp_path):
    w = filled()
    m = w.model
    b = w.book
    rep = b.add_sheet("Report")
    rep.charts = [ChartSpec(kind=k, sheet=m.name, r1=0, c1=0, r2=4, c2=2, title="T " + k, x_title="Months", y_title="Amount", x=120, y=60)
                  for k in ("bar", "stacked", "line", "area", "pie", "doughnut")]
    p = tmp_path / "c.xlsx"
    xlsx_io.save_xlsx(b, p)
    back = xlsx_io.load_xlsx(p)
    got = back.model("Report").charts
    assert [c.kind for c in got] == ["bar", "stacked", "line", "area", "pie", "doughnut"]
    assert got[0].title == "T bar" and got[0].sheet == m.name and got[0].range_text(False) == "A1:C5"
    assert got[0].x_title == "Months" and got[0].y_title == "Amount"
    import zipfile
    assert sum(n.startswith("xl/charts/chart") for n in zipfile.ZipFile(p).namelist()) == 6      # real Excel chart parts


def test_range_into_document_as_editable_table(app):
    w = filled()
    w.model.apply_format([(0, 0), (0, 1), (0, 2)], bold=True, bg="#ffeeaa")
    d = DocWidget()
    t = embed.insert_range_table(d.edit.textCursor(), w.model, 0, 0, 4, 2)
    assert (t.rows(), t.columns()) == (5, 3)
    assert embed.table_rows(t)[1] == ["Jan", "10", "4"]
    assert t.cellAt(0, 1).format().background().color().name() == "#ffeeaa"
    assert embed.doc_tables(d.edit.document())[0].rows() == 5


def test_document_table_into_sheet_and_html_paste(app):
    d = DocWidget()
    d.insert_table(2, 2)
    cur = d.edit.document().rootFrame().childFrames()[0]
    cur.cellAt(0, 0).firstCursorPosition().insertText("Name")
    cur.cellAt(0, 1).firstCursorPosition().insertText("Qty")
    cur.cellAt(1, 0).firstCursorPosition().insertText("Pen")
    cur.cellAt(1, 1).firstCursorPosition().insertText("12")
    rows = embed.table_rows(embed.doc_tables(d.edit.document())[0])
    s = SheetWidget()
    s.model.paste_block(0, 0, rows)
    assert s.model.sheet.display_value(1, 1) == 12 and s.model.sheet.display_value(0, 0) == "Name"
    # HTML tables (what Word / Excel / web pages put on the clipboard) become cells
    assert embed.html_table_rows("<table><tr><td>a</td><td>3</td></tr><tr><td>b</td><td>4</td></tr></table>") == [["a", "3"], ["b", "4"]]
    from PySide6.QtGui import QGuiApplication
    from PySide6.QtCore import QMimeData
    md = QMimeData(); md.setHtml("<table><tr><td>x</td><td>5</td></tr></table>")
    QGuiApplication.clipboard().setMimeData(md)
    s.view.setCurrentIndex(s.model.index(3, 1))
    s.paste()
    assert s.model.sheet.display_value(3, 2) == 5


def test_copy_carries_html_table(app):
    from PySide6.QtGui import QGuiApplication
    w = filled()
    w.select_range(0, 0, 1, 1)
    w.copy()
    h = QGuiApplication.clipboard().mimeData().html()
    assert "<table" in h and "Jan" in h and "Sales" in h


def test_paste_link_follows_source_and_duplicate_sheet(app):
    w = filled()
    s2 = w.add_sheet("Summary")
    w.tabbar.setCurrentIndex(0)
    w.select_range(1, 1, 2, 1)
    w.copy()
    w.tabbar.setCurrentIndex(1)
    w.view.setCurrentIndex(w.model.index(0, 0))
    w.paste_link()
    assert s2.sheet.raw(0, 0) == f"={w.book.models[0].name}!B2" and s2.sheet.display_value(1, 0) == 14
    w.book.models[0].setData(w.book.models[0].index(1, 1), "77")
    assert s2.sheet.display_value(0, 0) == 77                              # linked, not copied
    n = len(w.book.models)
    w.duplicate_sheet(0)
    dup = w.book.models[-1]
    assert len(w.book.models) == n + 1 and dup.sheet.display_value(1, 1) == 77 and dup.name != w.book.models[0].name


def test_copy_sheet_to_other_workbook_and_embedding_dialog_plumbing(app, monkeypatch):
    win = MainWindow()
    a = win.new_sheet(); filled(a)
    b = win.new_sheet()
    d = win.new_doc()
    assert [t for t, _ in d.workbooks()] != [] and len(d.workbooks()) == 2 and len(a.documents()) == 2
    a.copy_sheet_to(0, b)
    assert len(b.book.models) == 2 and b.book.models[-1].sheet.display_value(2, 1) == 14
    # insert a spreadsheet range into the document through the dialog's own code path
    from shadowoffice import embed_ui
    monkeypatch.setattr(embed_ui.EmbedDialog, "exec", lambda self: QDialog.Accepted)
    monkeypatch.setattr(embed_ui.EmbedDialog, "choice", lambda self: (self.sources[0], (0, 0, 4, 2), "table", None))
    d.insert_from_spreadsheet()
    assert embed.doc_tables(d.edit.document())[0].rows() == 5
    win.tabs.clear()                                                  # skip the save-changes prompt


# ---------------------------------------------------------------------------------------------- 0.4.0 spreadsheet features
def test_pivot_table_values(app):
    from shadowoffice.sheet_features import PivotSpec, compute_pivot
    w = SheetWidget()
    rows = [["Region", "Product", "Sales"], ["East", "A", 10], ["West", "A", 20], ["East", "B", 5], ["West", "B", 15], ["East", "A", 7]]
    w.model.set_cells({(r, c): v for r, row in enumerate(rows) for c, v in enumerate(row)}, "x")
    g = compute_pivot(w.model, PivotSpec("Sheet1", 0, 0, 5, 2, 0, 1, 2, "sum", True, "P"))
    assert g[1] == ["East", 17, 5, 22] and g[-1] == ["Grand total", 37, 20, 57]
    one = compute_pivot(w.model, PivotSpec("Sheet1", 0, 0, 5, 2, 0, -1, 2, "count", True, "P"))
    assert one[1] == ["East", 3] and one[-1][1] == 5


def test_pivot_creation_and_refresh_on_sheet(app, monkeypatch):
    from shadowoffice import sheet_tools
    w = SheetWidget()
    rows = [["Region", "Sales"], ["East", 10], ["West", 20], ["East", 5]]
    w.model.set_cells({(r, c): v for r, row in enumerate(rows) for c, v in enumerate(row)}, "x")
    monkeypatch.setattr(sheet_tools.PivotDialog, "exec", lambda self: QDialog.Accepted)
    w.create_pivot()
    pv = w.model
    assert pv.name == "Pivot 1" and pv.sheet.display_value(1, 0) == "East" and pv.sheet.display_value(1, 1) == 15
    w.book.models[0].setData(w.book.models[0].index(1, 1), "100")
    w.refresh_pivots()
    assert pv.sheet.display_value(1, 1) == 105


def test_validation_filter_freeze_and_xlsx_round_trip(app, tmp_path):
    from shadowoffice.sheet_features import Validation
    w = SheetWidget()
    m = w.model
    rows = [["Region", "Qty"], ["East", 10], ["West", 20], ["East", 5]]
    m.set_cells({(r, c): v for r, row in enumerate(rows) for c, v in enumerate(row)}, "x")
    shown = []
    m.validation_failed = shown.append
    m.add_validation(Validation(1, 1, 3, 1, "whole", "between", "0", "50"))
    assert m.setData(m.index(1, 1), "99") is False and shown and m.sheet.raw(1, 1) == 10
    assert m.setData(m.index(1, 1), "12") is True and m.sheet.raw(1, 1) == 12
    m.add_validation(Validation(1, 0, 3, 0, "list", items=("East", "West")))
    assert m.setData(m.index(2, 0), "North") is False and m.setData(m.index(2, 0), "east") is True
    m.set_filter((0, 0, 3, 1), {0: frozenset({"East"})})
    assert m.hidden_rows() == {2}
    w._apply_hidden_rows()
    assert w.view.isRowHidden(2) and not w.view.isRowHidden(1)
    m.set_freeze(1, 1)
    w.show()
    assert set(w.freeze.parts) >= {"rows", "cols", "corner"}
    m.insert_rows(0, 1)                                              # everything moves down with the data
    assert m.filter_range == (1, 0, 4, 1) and m.validations[0].r1 == 2 and m.freeze == (2, 1)
    m.undo.undo()
    assert m.filter_range == (0, 0, 3, 1) and m.freeze == (1, 1)
    p = tmp_path / "f.xlsx"
    xlsx_io.save_xlsx(w.book, p)
    back = xlsx_io.load_xlsx(p).models[0]
    assert back.freeze == (1, 1) and back.filter_range == (0, 0, 3, 1) and back.filters == {0: frozenset({"East"})}
    assert [v.kind for v in back.validations] == ["whole", "list"] and back.validations[1].items == ("East", "West")
    w.close()


def test_currency_text_to_columns_and_duplicates(app, monkeypatch, tmp_path):
    from shadowoffice import sheet_tools
    from shadowoffice.sheet_model import format_value
    from shadowoffice.sheet_features import CURRENCIES, split_text, unique_rows
    assert format_value(1234.5, "currency", -1, "€") == "€1,234.50" and format_value(-3, "currency") == "-$3.00"
    assert format_value(5, "currency", -1, "Rs ") == "Rs 5.00"
    w = SheetWidget()
    m = w.model
    m.apply_format([(0, 0)], numfmt="currency", cur="£")
    m.set_cells({(0, 0): 9}, "x")
    xlsx_io.save_xlsx(w.book, tmp_path / "c.xlsx")
    assert xlsx_io.load_xlsx(tmp_path / "c.xlsx").models[0].fmt(0, 0).cur == "£"
    assert split_text("a, b ,c", "comma") == ["a", "b", "c"] and split_text("a  b", "space") == ["a", "b"]
    assert unique_rows([["a", 1], ["A", 1], ["b", 2]], [0]) == [["a", 1], ["b", 2]]
    m.set_cells({(2, 0): "x;1;2", (3, 0): "y;3;4"}, "x")
    w.select_range(2, 0, 3, 0)
    monkeypatch.setattr(sheet_tools.TextToColumnsDialog, "exec", lambda self: QDialog.Accepted)
    monkeypatch.setattr(sheet_tools.TextToColumnsDialog, "separator", lambda self: "semicolon")
    w.text_to_columns()
    assert m.sheet.raw(2, 0) == "x" and m.sheet.raw(2, 2) == 2 and m.sheet.raw(3, 1) == 3


def test_chart_extras_render_and_save(app, tmp_path):
    w = filled()
    m = w.model
    b = w.book
    rep = b.add_sheet("R")
    m.set_cells({(0, 3): "Margin", (1, 3): 50, (2, 3): 55, (3, 3): 40, (4, 3): 60}, "x")
    specs = [ChartSpec(kind="bar", sheet=m.name, r1=0, c1=0, r2=4, c2=3, data_labels=True, combo=True, secondary=True, trend=True),
             ChartSpec(kind="line", sheet=m.name, r1=0, c1=0, r2=4, c2=2, trend=True, data_labels=True)]
    for s in specs:
        assert not render_pixmap(m, s, 500, 300).isNull()
    rep.charts = specs
    xlsx_io.save_xlsx(b, tmp_path / "x.xlsx")
    import zipfile
    xml = "".join(zipfile.ZipFile(tmp_path / "x.xlsx").read(n).decode() for n in zipfile.ZipFile(tmp_path / "x.xlsx").namelist() if n.startswith("xl/charts/chart"))
    assert "trendline" in xml and "showVal" in xml and "lineChart" in xml and "barChart" in xml
