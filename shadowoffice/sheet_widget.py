"""The spreadsheet tab: formula bar, formatting toolbar and the grid."""
from __future__ import annotations

import json
from pathlib import Path

from PySide6.QtCore import QItemSelectionModel, QMimeData, Qt, Signal
from PySide6.QtGui import QAction, QColor, QGuiApplication, QKeySequence
from PySide6.QtWidgets import (QAbstractItemView, QColorDialog, QComboBox, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
                               QMessageBox, QTableView, QToolBar, QVBoxLayout, QWidget)

from . import xlsx_io
from .chart import ChartDialog, chart_data
from .formula import cell_name, parse_ref, shift_formula
from .sheet_model import NUMFMTS, Fmt, SheetModel

MIME = "application/x-shadowoffice-cells"


class SheetWidget(QWidget):
    changed = Signal()

    kind = "sheet"

    def __init__(self) -> None:
        super().__init__()
        self.path: Path | None = None
        self.model = SheetModel()
        self.view = QTableView()
        self.view.setModel(self.model)
        self.view.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.view.horizontalHeader().setDefaultSectionSize(96)
        self.view.verticalHeader().setDefaultSectionSize(24)
        self.view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.view.setAlternatingRowColors(False)
        self.view.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed | QAbstractItemView.AnyKeyPressed)
        self.view.selectionModel().currentChanged.connect(self._current)
        self.model.dataChanged.connect(self._data_changed)
        self.model.undo.cleanChanged.connect(self._emit_changed)

        self.name_box = QLineEdit()
        self.name_box.setFixedWidth(80)
        self.name_box.returnPressed.connect(self._goto)
        self.bar = QLineEdit()
        self.bar.setPlaceholderText("Type a value or a formula, e.g. =SUM(A1:A5)")
        self.bar.returnPressed.connect(self._commit_bar)
        fx = QLabel(" fx ")
        fx.setStyleSheet("font-style:italic;font-weight:600;")
        top = QHBoxLayout()
        top.setContentsMargins(6, 4, 6, 4)
        top.addWidget(self.name_box)
        top.addWidget(fx)
        top.addWidget(self.bar, 1)

        self.toolbar = self._build_toolbar()
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(self.toolbar)
        lay.addLayout(top)
        lay.addWidget(self.view, 1)
        self.view.setCurrentIndex(self.model.index(0, 0))

    def _emit_changed(self, *_) -> None:
        try:
            self.changed.emit()
        except RuntimeError:                                            # widget already deleted during shutdown
            pass

    def _data_changed(self, *_) -> None:
        self._sync_bar()
        self._emit_changed()

    # -- toolbar ----------------------------------------------------------------------------------------------
    def _act(self, tb, text, slot, shortcut=None, tip=None):
        a = QAction(text, self)
        a.triggered.connect(lambda *_: slot())
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
            a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
        a.setToolTip(tip or text)
        tb.addAction(a)
        return a

    def _build_toolbar(self) -> QToolBar:
        tb = QToolBar("Sheet")
        tb.setMovable(False)
        self.a_bold = self._act(tb, "B", lambda: self._toggle("bold"), "Ctrl+B", "Bold (Ctrl+B)")
        self.a_italic = self._act(tb, "I", lambda: self._toggle("italic"), "Ctrl+I", "Italic (Ctrl+I)")
        self.a_under = self._act(tb, "U", lambda: self._toggle("underline"), "Ctrl+U", "Underline (Ctrl+U)")
        for a, css in ((self.a_bold, "font-weight:bold"), (self.a_italic, "font-style:italic"), (self.a_under, "text-decoration:underline")):
            tb.widgetForAction(a).setStyleSheet(css)
        tb.addSeparator()
        self._act(tb, "Left", lambda: self._align("left"))
        self._act(tb, "Center", lambda: self._align("center"))
        self._act(tb, "Right", lambda: self._align("right"))
        tb.addSeparator()
        self._act(tb, "Fill colour", lambda: self._color("bg"))
        self._act(tb, "Text colour", lambda: self._color("fg"))
        tb.addSeparator()
        self.numfmt = QComboBox()
        self.numfmt.addItems(list(NUMFMTS))
        self.numfmt.activated.connect(lambda i: self.model.apply_format(self.selected_cells(), numfmt=list(NUMFMTS.values())[i] or ""))
        tb.addWidget(self.numfmt)
        tb.addSeparator()
        self._act(tb, "Sort A→Z", lambda: self._sort(False), None, "Sort the used rows by the current column, A to Z")
        self._act(tb, "Sort Z→A", lambda: self._sort(True), None, "Sort the used rows by the current column, Z to A")
        self._act(tb, "Σ Sum", self.autosum, None, "Put =SUM() of the cells above/left in the next cell")
        self._act(tb, "Chart", self.chart, None, "Chart the selected cells")
        return tb

    # -- selection helpers ------------------------------------------------------------------------------------
    def selected_cells(self) -> list[tuple[int, int]]:
        cells = {(i.row(), i.column()) for i in self.view.selectionModel().selectedIndexes()}
        if not cells:
            cur = self.view.currentIndex()
            cells = {(cur.row(), cur.column())}
        return sorted(cells)

    def selection_bounds(self):
        cells = self.selected_cells()
        rs, cs = [c[0] for c in cells], [c[1] for c in cells]
        return min(rs), min(cs), max(rs), max(cs)

    def _current(self, cur, _prev=None) -> None:
        if cur.isValid():
            self.name_box.setText(cell_name(cur.row(), cur.column()))
        self._sync_bar()

    def _sync_bar(self) -> None:
        cur = self.view.currentIndex()
        if cur.isValid() and not self.bar.hasFocus():
            self.bar.setText(self.model.sheet.raw_text(cur.row(), cur.column()))
            f = self.model.fmt(cur.row(), cur.column())
            vals = list(NUMFMTS.values())
            self.numfmt.setCurrentIndex(vals.index(f.numfmt or None) if (f.numfmt or None) in vals else 0)

    def _commit_bar(self) -> None:
        cur = self.view.currentIndex()
        self.model.setData(cur, self.bar.text())
        self.view.setFocus()
        self.view.setCurrentIndex(self.model.index(min(cur.row() + 1, self.model.rowCount() - 1), cur.column()))

    def _goto(self) -> None:
        try:
            r, c = parse_ref(self.name_box.text().strip())
        except Exception:
            return
        idx = self.model.index(r, c)
        self.view.setCurrentIndex(idx)
        self.view.scrollTo(idx)
        self.view.setFocus()

    # -- formatting / editing actions -------------------------------------------------------------------------
    def _toggle(self, attr):
        self.model.toggle_format(self.selected_cells(), attr)

    def _align(self, a):
        self.model.apply_format(self.selected_cells(), align=a)

    def _color(self, attr):
        col = QColorDialog.getColor(QColor("#ffffff") if attr == "bg" else QColor("#000000"), self, "Pick a colour")
        if col.isValid():
            self.model.apply_format(self.selected_cells(), **{attr: col.name()})

    def _sort(self, desc):
        self.model.sort_column(self.view.currentIndex().column(), desc)

    def autosum(self) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        sh = self.model.sheet
        if r1 != r2 or c1 != c2:                                        # a range is selected: total goes just below it
            tr, tc = r2 + 1, c1
            rng = f"{cell_name(r1, c1)}:{cell_name(r2, c1)}"
        else:
            tr, tc = r1, c1
            top = tr
            while top > 0 and isinstance(sh.display_value(top - 1, tc), (int, float)):
                top -= 1
            if top == tr:
                left = tc
                while left > 0 and isinstance(sh.display_value(tr, left - 1), (int, float)):
                    left -= 1
                if left == tc:
                    return
                rng = f"{cell_name(tr, left)}:{cell_name(tr, tc - 1)}"
            else:
                rng = f"{cell_name(top, tc)}:{cell_name(tr - 1, tc)}"
        self.model.set_cells({(tr, tc): f"=SUM({rng})"}, "AutoSum")
        self.view.setCurrentIndex(self.model.index(tr, tc))

    def chart(self) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        if r1 == r2 and c1 == c2:
            QMessageBox.information(self, "Chart", "Select the cells you want to chart first (labels in the first column, numbers next to them).")
            return
        labels, series = chart_data(self.model, r1, c1, r2, c2)
        from . import theme
        ChartDialog(self, labels, series, theme.is_dark()).exec()

    def fill_down(self) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        if r2 == r1:
            r2 = r1 + 1
            r1 -= 0
        ch = {}
        for c in range(c1, c2 + 1):
            src = self.model.sheet.raw(r1, c)
            for r in range(r1 + 1, r2 + 1):
                ch[(r, c)] = shift_formula(src, r - r1, 0) if isinstance(src, str) and src.startswith("=") else src
        self.model.set_cells(ch, "Fill down")

    def delete_selection(self) -> None:
        self.model.set_cells({c: None for c in self.selected_cells()}, "Clear")

    def copy(self, cut: bool = False) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        md = QMimeData()
        md.setText(self.model.to_tsv(r1, c1, r2, c2))
        payload = {"raw": self.model.raw_block(r1, c1, r2, c2), "origin": [r1, c1],
                   "fmt": [[_fmt_dict(self.model.formats.get((r, c))) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]}
        md.setData(MIME, json.dumps(payload).encode())
        QGuiApplication.clipboard().setMimeData(md)
        if cut:
            self.delete_selection()

    def paste(self) -> None:
        md = QGuiApplication.clipboard().mimeData()
        cur = self.view.currentIndex()
        r0, c0 = cur.row(), cur.column()
        if md.hasFormat(MIME):
            data = json.loads(bytes(md.data(MIME)).decode())
            dr, dc = r0 - data["origin"][0], c0 - data["origin"][1]
            block = [[shift_formula(v, dr, dc) if isinstance(v, str) and v.startswith("=") else v for v in row] for row in data["raw"]]
            fmts = [[Fmt(**f) if f else None for f in row] for row in data["fmt"]]
            self.model.paste_block(r0, c0, block, fmts)
        elif md.hasText():
            rows = md.text().replace("\r\n", "\n").rstrip("\n").split("\n")
            self.model.paste_block(r0, c0, [r.split("\t") for r in rows])

    def keyPressEvent(self, ev):                                        # noqa: N802
        if ev.matches(QKeySequence.Copy):
            self.copy()
        elif ev.matches(QKeySequence.Cut):
            self.copy(cut=True)
        elif ev.matches(QKeySequence.Paste):
            self.paste()
        elif ev.key() == Qt.Key_Delete:
            self.delete_selection()
        elif ev.key() == Qt.Key_D and ev.modifiers() & Qt.ControlModifier:
            self.fill_down()
        else:
            super().keyPressEvent(ev)

    # -- files ------------------------------------------------------------------------------------------------
    @property
    def modified(self) -> bool:
        return not self.model.undo.isClean()

    def open_file(self, path: str) -> None:
        (xlsx_io.load_csv if path.lower().endswith(".csv") else xlsx_io.load_xlsx)(self.model, path)
        self.path = Path(path)
        self.model.undo.setClean()

    def save_file(self, path: str) -> None:
        (xlsx_io.save_csv if path.lower().endswith(".csv") else xlsx_io.save_xlsx)(self.model, path)
        self.path = Path(path)
        self.model.undo.setClean()

    @property
    def filters(self) -> str:
        return "Excel workbook (*.xlsx);;CSV (*.csv)"


def _fmt_dict(f):
    return None if f is None else {k: getattr(f, k) for k in f.__dataclass_fields__}
