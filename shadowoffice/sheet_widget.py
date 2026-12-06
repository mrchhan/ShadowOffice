"""The spreadsheet tab: formula bar, formatting toolbars, the grid and the sheet tabs."""
from __future__ import annotations

import json
from dataclasses import replace
from pathlib import Path

from PySide6.QtCore import QItemSelection, QItemSelectionModel, QMimeData, QRect, Qt, Signal
from PySide6.QtGui import QAction, QColor, QGuiApplication, QKeySequence, QPen
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QColorDialog, QComboBox, QDialog, QDialogButtonBox,
                               QFormLayout, QHBoxLayout, QHeaderView, QInputDialog, QLabel, QLineEdit, QMenu, QMessageBox,
                               QStyleOptionViewItem, QStyledItemDelegate, QTabBar, QTableView, QToolBar, QToolButton,
                               QVBoxLayout, QWidget)

from . import embed, printing, xlsx_io
from .freeze import FreezePanes
from .sheet_features import CURRENCIES, compute_pivot, split_text, unique_rows
from . import sheet_tools
from .chart import ChartDialog, ChartFrame, ChartSpec, chart_data
from .formula import cell_name, parse_ref, shift_formula
from .sheet_model import COND_COLORS, COND_OPS, NUMFMTS, Book, CondRule, Fmt, SheetModel

MIME = "application/x-shadowoffice-cells"
FONT_SIZES = ["Default", "8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "36"]


class CellDelegate(QStyledItemDelegate):
    """Draws cell borders, wraps text, drop-down lists (data validation) and filter arrows."""
    owner = None                                                      # the SheetWidget, for the filter menu

    def createEditor(self, parent, option, index):                    # noqa: N802
        m = index.model()
        v = m.validation_at(index.row(), index.column()) if m.validations else None
        if v is not None and v.kind == "list":
            box = QComboBox(parent)
            box.addItem("")
            box.addItems(list(v.items))
            box.activated.connect(lambda *_: (self.commitData.emit(box), self.closeEditor.emit(box)))
            return box
        return super().createEditor(parent, option, index)

    def setEditorData(self, editor, index):                           # noqa: N802
        if isinstance(editor, QComboBox):
            editor.setCurrentText(str(index.data(Qt.EditRole) or ""))
        else:
            super().setEditorData(editor, index)

    def setModelData(self, editor, model, index):                     # noqa: N802
        if isinstance(editor, QComboBox):
            model.setData(index, editor.currentText())
        else:
            super().setModelData(editor, model, index)

    def _filter_header(self, index) -> bool:
        m = index.model()
        fr = m.filter_range
        return bool(fr) and index.row() == fr[0] and fr[1] <= index.column() <= fr[3]

    def editorEvent(self, event, model, option, index):               # noqa: N802
        if event.type() == event.Type.MouseButtonPress and self._filter_header(index) and self.owner is not None:
            if event.position().x() > option.rect.right() - 20:
                self.owner.filter_column(index.column())
                return True
        return super().editorEvent(event, model, option, index)

    def initStyleOption(self, option, index):                         # noqa: N802
        super().initStyleOption(option, index)
        m = index.model()
        if m.fmt(index.row(), index.column()).wrap:
            option.features |= QStyleOptionViewItem.WrapText

    def paint(self, painter, option, index):
        super().paint(painter, option, index)
        m = index.model()
        mark = None
        if self._filter_header(index):
            mark = "▼" if index.column() in m.filters else "▾"
        elif m.validations:
            v = m.validation_at(index.row(), index.column())
            if v is not None and v.kind == "list":
                mark = "▾"
        if mark:
            painter.save()
            painter.setPen(QColor("#3a6ea5" if mark == "▼" else "#8896ab"))
            painter.drawText(option.rect.adjusted(0, 0, -4, 0), Qt.AlignRight | Qt.AlignVCenter, mark)
            painter.restore()
        b = index.model().fmt(index.row(), index.column()).border
        if b:
            painter.save()
            painter.setPen(QPen(QColor("#1c2433"), 1.4))
            r = option.rect.adjusted(0, 0, -1, -1)
            if "t" in b:
                painter.drawLine(r.topLeft(), r.topRight())
            if "b" in b:
                painter.drawLine(r.bottomLeft(), r.bottomRight())
            if "l" in b:
                painter.drawLine(r.topLeft(), r.bottomLeft())
            if "r" in b:
                painter.drawLine(r.topRight(), r.bottomRight())
            painter.restore()


class FindDialog(QDialog):
    def __init__(self, sheet: "SheetWidget") -> None:
        super().__init__(sheet)
        self.sw = sheet
        self.setWindowTitle("Find and replace")
        self.find = QLineEdit()
        self.repl = QLineEdit()
        self.case = QCheckBox("Match case")
        self.whole = QCheckBox("Match entire cell")
        self.msg = QLabel("")
        form = QFormLayout()
        form.addRow("Find:", self.find)
        form.addRow("Replace with:", self.repl)
        form.addRow(self.case)
        form.addRow(self.whole)
        bb = QHBoxLayout()
        for text, fn in (("Find next", self._next), ("Replace", self._rep), ("Replace all", self._all), ("Close", self.close)):
            b = QToolButton()
            b.setText(text)
            b.setToolButtonStyle(Qt.ToolButtonTextOnly)
            b.clicked.connect(lambda *_, f=fn: f())
            bb.addWidget(b)
        lay = QVBoxLayout(self)
        lay.addLayout(form)
        lay.addLayout(bb)
        lay.addWidget(self.msg)
        self.find.returnPressed.connect(self._next)

    def _next(self) -> None:
        hit = self.sw.find_next(self.find.text(), self.case.isChecked(), self.whole.isChecked())
        self.msg.setText("" if hit else "Not found.")

    def _rep(self) -> None:
        ok = self.sw.replace_current(self.find.text(), self.repl.text(), self.case.isChecked(), self.whole.isChecked())
        self.msg.setText("" if ok else "Not found.")

    def _all(self) -> None:
        n = self.sw.replace_all(self.find.text(), self.repl.text(), self.case.isChecked(), self.whole.isChecked())
        self.msg.setText(f"Replaced {n} cell{'s' if n != 1 else ''}.")


class CondDialog(QDialog):
    def __init__(self, parent, range_text: str) -> None:
        super().__init__(parent)
        self.setWindowTitle("New conditional format")
        self.rng = QLineEdit(range_text)
        self.op = QComboBox()
        self.op.addItems(list(COND_OPS))
        self.v1 = QLineEdit()
        self.v2 = QLineEdit()
        self.v2.setPlaceholderText("and (for Between)")
        self.color = QComboBox()
        self.color.addItems(list(COND_COLORS))
        form = QFormLayout()
        form.addRow("Apply to:", self.rng)
        form.addRow("Format cells that are:", self.op)
        form.addRow("Value:", self.v1)
        form.addRow("", self.v2)
        form.addRow("Format:", self.color)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addLayout(form)
        lay.addWidget(bb)

    def rule(self) -> CondRule | None:
        a, _, b = self.rng.text().strip().partition(":")
        try:
            r1, c1 = parse_ref(a)
            r2, c2 = parse_ref(b or a)
        except Exception:
            return None
        if not self.v1.text().strip():
            return None
        bg, fg = COND_COLORS[self.color.currentText()]
        return CondRule(min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2), COND_OPS[self.op.currentText()],
                        self.v1.text().strip(), self.v2.text().strip(), bg, fg)


class SheetWidget(QWidget):
    changed = Signal()
    stats_changed = Signal()
    kind = "sheet"

    def __init__(self) -> None:
        super().__init__()
        self.path: Path | None = None
        self.book = Book()
        self._applying = False
        self._dirty = False                   # sheet added / renamed / deleted / moved (not on the undo stack)
        self._find_dialog: FindDialog | None = None
        first = self.book.add_sheet("Sheet1")
        self.view = QTableView()
        self._delegate = CellDelegate(self.view)
        self._delegate.owner = self
        self.view.setItemDelegate(self._delegate)
        self.freeze = FreezePanes(self.view)
        self.view.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.view.horizontalHeader().setDefaultSectionSize(96)
        self.view.verticalHeader().setDefaultSectionSize(24)
        self.view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.view.horizontalHeader().sectionResized.connect(self._col_resized)
        self.view.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed | QAbstractItemView.AnyKeyPressed)
        self.view.setContextMenuPolicy(Qt.CustomContextMenu)
        self.view.customContextMenuRequested.connect(self._context_menu)
        self.book.undo.cleanChanged.connect(self._emit_changed)
        self.book.undo.indexChanged.connect(self._emit_changed)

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

        self._wired: set = set()
        self._frames: list = []
        self.tabbar = QTabBar()
        self.tabbar.setShape(QTabBar.RoundedSouth)
        self.tabbar.setMovable(True)
        self.tabbar.setExpanding(False)
        self.tabbar.currentChanged.connect(self._sheet_changed)
        self.tabbar.tabMoved.connect(self._tab_moved)
        self.tabbar.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tabbar.customContextMenuRequested.connect(self._tab_menu)
        self.tabbar.tabBarDoubleClicked.connect(self.rename_sheet)
        add = QToolButton()
        add.setText("+")
        add.setToolTip("Add sheet")
        add.clicked.connect(lambda *_: self.add_sheet())
        bottom = QHBoxLayout()
        bottom.setContentsMargins(4, 0, 4, 0)
        bottom.addWidget(add)
        bottom.addWidget(self.tabbar, 1)

        self.toolbar = self._build_toolbar()
        self.toolbar2 = self._build_toolbar2()
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(self.toolbar)
        lay.addWidget(self.toolbar2)
        self.toolbar3 = self._build_toolbar3()
        lay.addWidget(self.toolbar3)
        lay.addLayout(top)
        lay.addWidget(self.view, 1)
        lay.addLayout(bottom)
        self.view.horizontalScrollBar().valueChanged.connect(lambda *_: self._place_frames())
        self.view.verticalScrollBar().valueChanged.connect(lambda *_: self._place_frames())
        self._rebuild_tabs()

    # -- the current sheet --------------------------------------------------------------------------------------
    @property
    def model(self) -> SheetModel:
        return self.view.model()

    def _rebuild_tabs(self, select: int = 0) -> None:
        self.tabbar.blockSignals(True)
        while self.tabbar.count():
            self.tabbar.removeTab(0)
        for m in self.book.models:
            self.tabbar.addTab(m.name)
        self.tabbar.blockSignals(False)
        select = max(0, min(select, len(self.book.models) - 1))
        self.tabbar.setCurrentIndex(select)
        self._show_model(self.book.models[select])

    def _show_model(self, m: SheetModel) -> None:
        old = self.view.model()
        if old is not None:
            try:
                old.structure_changed.disconnect(self._structure_changed)
                old.dataChanged.disconnect(self._data_changed)
            except (RuntimeError, TypeError):
                pass
        self.view.setModel(m)
        m.structure_changed.connect(self._structure_changed)
        m.dataChanged.connect(self._data_changed)
        self.view.selectionModel().currentChanged.connect(self._current)
        self.view.selectionModel().selectionChanged.connect(lambda *_: self.stats_changed.emit())
        for other in self.book.models:
            if other not in self._wired:
                self._wired.add(other)
                other.dataChanged.connect(self._update_frames)
        for other in self.book.models:
            other.validation_failed = self._invalid
        self._structure_changed()
        self.view.setCurrentIndex(m.index(0, 0))
        self._current(m.index(0, 0))

    def _structure_changed(self) -> None:
        m = self.model
        self._applying = True
        h = self.view.horizontalHeader()
        for c in range(m.columnCount()):
            h.resizeSection(c, m.col_widths.get(c, 96))
        self._applying = False
        self.view.clearSpans()
        for r1, c1, r2, c2 in m.merges:
            self.view.setSpan(r1, c1, r2 - r1 + 1, c2 - c1 + 1)
        self._fit_wrapped_rows()
        self._apply_hidden_rows()
        self.freeze.apply(*m.freeze)
        self._sync_frames()

    def _apply_hidden_rows(self) -> None:
        hidden = self.model.hidden_rows()
        for r in range(self.model.rowCount()):
            want = r in hidden
            if self.view.isRowHidden(r) != want:
                self.view.setRowHidden(r, want)

    def _invalid(self, msg: str) -> None:
        from PySide6.QtCore import QTimer
        QTimer.singleShot(0, lambda: QMessageBox.warning(self, "Data validation", msg))

    # -- charts floating on the sheet -----------------------------------------------------------------------
    def _sync_frames(self) -> None:
        from . import theme
        for f in getattr(self, "_frames", []):
            f.setParent(None)
            f.deleteLater()
        self._frames = []
        vp = self.view.viewport()
        for spec in self.model.charts:
            f = ChartFrame(vp, spec, lambda name: self.book.model(name), theme.is_dark)
            f.moved.connect(self._frame_moved)
            f.edit_requested.connect(self.edit_chart)
            f.delete_requested.connect(self.delete_chart)
            self._frames.append(f)
            f.show()
        self._place_frames()

    def _place_frames(self) -> None:
        hs, vs = self.view.horizontalScrollBar().value(), self.view.verticalScrollBar().value()
        for f in self._frames:
            f.setGeometry(f.spec.x - hs, f.spec.y - vs, f.spec.w, f.spec.h)

    def _update_frames(self, *_) -> None:
        for f in getattr(self, "_frames", []):
            f.update()

    def _frame_moved(self, frame) -> None:
        hs, vs = self.view.horizontalScrollBar().value(), self.view.verticalScrollBar().value()
        new = replace(frame.spec, x=frame.x() + hs, y=frame.y() + vs, w=frame.width(), h=frame.height())
        i = self._frames.index(frame)
        self.model.charts[i] = new
        frame.spec = new
        self._dirty = True
        self.changed.emit()

    def _names(self) -> list[str]:
        return [m.name for m in self.book.models]

    def edit_chart(self, frame) -> None:
        from . import theme
        i = self._frames.index(frame)
        dlg = ChartDialog(self, frame.spec, lambda n: self.book.model(n), self._names(), theme.is_dark(), editing=True)
        if dlg.exec() == QDialog.Accepted:
            charts = list(self.model.charts)
            charts[i] = dlg.spec()
            self.model.set_charts(charts, "Edit chart")
            self._dirty = True
            self.changed.emit()

    def delete_chart(self, frame) -> None:
        i = self._frames.index(frame)
        charts = [c for j, c in enumerate(self.model.charts) if j != i]
        self.model.set_charts(charts, "Delete chart")
        self._dirty = True
        self.changed.emit()

    def _fit_wrapped_rows(self) -> None:
        m = self.model
        wrap_rows = {r for (r, c), f in m.formats.items() if f.wrap}
        for r in wrap_rows:
            self.view.resizeRowToContents(r)

    def _sheet_changed(self, i: int) -> None:
        if 0 <= i < len(self.book.models):
            self._show_model(self.book.models[i])

    def _tab_moved(self, frm: int, to: int) -> None:
        self._dirty = True
        self.book.models.insert(to, self.book.models.pop(frm))
        engine = {m.name: m.sheet for m in self.book.models}
        self.book.engine.clear()
        self.book.engine.update(engine)

    def add_sheet(self, name: str | None = None) -> SheetModel:
        m = self.book.add_sheet(name)
        self._dirty = True
        self._rebuild_tabs(len(self.book.models) - 1)
        self.changed.emit()
        return m

    def rename_sheet(self, i: int | None = None) -> None:
        i = self.tabbar.currentIndex() if i is None else i
        m = self.book.models[i]
        new, ok = QInputDialog.getText(self, "Rename sheet", "Sheet name:", text=m.name)
        if ok and new.strip():
            if self.book.rename(m, new):
                self.tabbar.setTabText(i, m.name)
                self._dirty = True
                self.model.refresh()
                self.changed.emit()
            else:
                QMessageBox.warning(self, "Rename sheet", "That name is empty, already used, or has characters that are not allowed ( [ ] : * ? / \\ ! ' ).")

    def delete_sheet(self, i: int | None = None) -> None:
        i = self.tabbar.currentIndex() if i is None else i
        if len(self.book.models) < 2:
            QMessageBox.information(self, "Delete sheet", "A workbook needs at least one sheet.")
            return
        m = self.book.models[i]
        if QMessageBox.question(self, "Delete sheet", f"Delete “{m.name}”? This cannot be undone.") != QMessageBox.Yes:
            return
        self.book.models.pop(i)
        del self.book.engine[m.name]
        self.book.undo.clear()
        for other in self.book.models:
            other.sheet.invalidate()
        self._dirty = True
        self._rebuild_tabs(max(0, i - 1))
        self.changed.emit()

    def _tab_menu(self, pos) -> None:
        i = self.tabbar.tabAt(pos)
        if i < 0:
            return
        menu = QMenu(self)
        menu.addAction("Rename…", lambda: self.rename_sheet(i))
        menu.addAction("Delete", lambda: self.delete_sheet(i))
        menu.addAction("Add sheet", lambda: self.add_sheet())
        menu.addAction("Duplicate", lambda: self.duplicate_sheet(i))
        others = [(t, o) for t, o in self.siblings() if o is not self]
        if others:
            sub = menu.addMenu("Copy to workbook")
            for t, o in others:
                sub.addAction(t, lambda o=o: self.copy_sheet_to(i, o))
        menu.exec(self.tabbar.mapToGlobal(pos))

    # -- toolbars ---------------------------------------------------------------------------------------------
    def _act(self, tb, text, slot, shortcut=None, tip=None):
        a = QAction(text, self)
        a.triggered.connect(lambda *_: slot())
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
            a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
        a.setToolTip(tip or text)
        tb.addAction(a)
        return a

    def _menu_button(self, tb, text, items, tip=""):
        btn = QToolButton()
        btn.setText(text + " ▾")
        btn.setToolTip(tip or text)
        btn.setPopupMode(QToolButton.InstantPopup)
        menu = QMenu(btn)
        for label, fn in items:
            if label == "-":
                menu.addSeparator()
            else:
                menu.addAction(label, fn)
        btn.setMenu(menu)
        tb.addWidget(btn)
        return btn

    def _build_toolbar(self) -> QToolBar:
        tb = QToolBar("Sheet")
        tb.setMovable(False)
        self.a_bold = self._act(tb, "B", lambda: self._toggle("bold"), "Ctrl+B", "Bold (Ctrl+B)")
        self.a_italic = self._act(tb, "I", lambda: self._toggle("italic"), "Ctrl+I", "Italic (Ctrl+I)")
        self.a_under = self._act(tb, "U", lambda: self._toggle("underline"), "Ctrl+U", "Underline (Ctrl+U)")
        for a, css in ((self.a_bold, "font-weight:bold"), (self.a_italic, "font-style:italic"), (self.a_under, "text-decoration:underline")):
            tb.widgetForAction(a).setStyleSheet(css)
        self.size_box = QComboBox()
        self.size_box.addItems(FONT_SIZES)
        self.size_box.setToolTip("Font size")
        self.size_box.activated.connect(lambda i: self.model.apply_format(self.selected_cells(), size=0 if i == 0 else int(FONT_SIZES[i])))
        tb.addWidget(self.size_box)
        tb.addSeparator()
        self._act(tb, "Left", lambda: self._align("left"))
        self._act(tb, "Center", lambda: self._align("center"))
        self._act(tb, "Right", lambda: self._align("right"))
        self._act(tb, "Wrap", self.toggle_wrap, None, "Wrap text in the cell")
        self._act(tb, "Merge", self.toggle_merge, None, "Merge / unmerge the selected cells")
        tb.addSeparator()
        self._act(tb, "Fill", lambda: self._color("bg"), None, "Fill colour")
        self._act(tb, "Text", lambda: self._color("fg"), None, "Text colour")
        self._menu_button(tb, "Borders", [
            ("All borders", lambda: self._border("all")), ("Outside borders", lambda: self._border("outside")),
            ("Bottom border", lambda: self._border("bottom")), ("Top border", lambda: self._border("top")),
            ("-", None), ("No borders", lambda: self._border("none"))])
        tb.addSeparator()
        self.numfmt = QComboBox()
        self.numfmt.addItems(list(NUMFMTS))
        self.numfmt.activated.connect(lambda i: self.model.apply_format(self.selected_cells(), numfmt=list(NUMFMTS.values())[i] or "", decimals=-1))
        tb.addWidget(self.numfmt)
        self._act(tb, ".0→.00", lambda: self._decimals(1), None, "More decimal places")
        self._act(tb, ".00→.0", lambda: self._decimals(-1), None, "Fewer decimal places")
        return tb

    def _build_toolbar2(self) -> QToolBar:
        tb = QToolBar("Sheet tools")
        tb.setMovable(False)
        self._menu_button(tb, "Insert", [
            ("Row above", lambda: self.insert_rows()), ("Row below", lambda: self.insert_rows(below=True)),
            ("Column left", lambda: self.insert_cols()), ("Column right", lambda: self.insert_cols(right=True))])
        self._menu_button(tb, "Delete", [("Selected rows", self.delete_rows), ("Selected columns", self.delete_cols),
                                         ("-", None), ("Clear contents", self.delete_selection)])
        tb.addSeparator()
        self._act(tb, "Sort A→Z", lambda: self._sort(False), None, "Sort by the current column, A to Z")
        self._act(tb, "Sort Z→A", lambda: self._sort(True), None, "Sort by the current column, Z to A")
        self._act(tb, "Σ Sum", self.autosum, None, "AutoSum")
        tb.addSeparator()
        self._menu_button(tb, "Conditional", [("New rule…", self.add_cond), ("Clear rules on this sheet", self.clear_cond)],
                          "Conditional formatting")
        self._act(tb, "Find…", self.show_find, "Ctrl+F", "Find and replace (Ctrl+F)")
        self._act(tb, "Chart", self.chart, None, "Insert a chart for the selected cells")
        self._act(tb, "Paste link", self.paste_link, None, "Paste the copied cells as links to the originals")
        self._act(tb, "Table from document", self.insert_table_from_document, None, "Insert a table from an open document")
        return tb

    def _build_toolbar3(self) -> QToolBar:
        tb = QToolBar("Data tools")
        tb.setMovable(False)
        self._menu_button(tb, "Freeze panes", [
            ("Freeze top row", lambda: self.freeze_panes("row")), ("Freeze first column", lambda: self.freeze_panes("col")),
            ("Freeze above and left of the selected cell", lambda: self.freeze_panes("cell")), ("-", None),
            ("Unfreeze", lambda: self.freeze_panes("none"))], "Keep headings visible while scrolling")
        self._menu_button(tb, "Filter", [("Filter this column…", lambda: self.filter_column()), ("Clear all filters", self.clear_filters)],
                          "Show only the rows you want")
        self._menu_button(tb, "Validation", [("Set rule for selection…", self.data_validation),
                                             ("Clear rules in selection", self.clear_validation)], "Data validation (drop-down lists, limits)")
        self._act(tb, "Pivot table", self.create_pivot, None, "Summarise a range into a pivot table on a new sheet")
        self._act(tb, "Refresh pivots", self.refresh_pivots, None, "Recalculate pivot tables from their data")
        tb.addSeparator()
        self._act(tb, "Text to columns", self.text_to_columns, None, "Split text in the selection into columns")
        self._act(tb, "Remove duplicates", self.remove_duplicates, None, "Remove duplicate rows in the selection")
        cur = [(label, (lambda s=sym: self.model.apply_format(self.selected_cells(), numfmt="currency", cur=s, decimals=-1)))
               for label, sym in CURRENCIES.items()]
        self._menu_button(tb, "Currency", cur, "Show numbers as money in another currency")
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

    def select_range(self, r1: int, c1: int, r2: int, c2: int) -> None:
        m = self.model
        self.view.setCurrentIndex(m.index(r1, c1))
        self.view.selectionModel().select(QItemSelection(m.index(r1, c1), m.index(r2, c2)), QItemSelectionModel.ClearAndSelect)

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
            self.size_box.setCurrentIndex(FONT_SIZES.index(str(f.size)) if str(f.size) in FONT_SIZES else 0)

    def _emit_changed(self, *_) -> None:
        try:
            self.changed.emit()
        except RuntimeError:                                            # widget already deleted during shutdown
            pass

    def _data_changed(self, *_) -> None:
        self._sync_bar()
        if self.model.filters:
            self._apply_hidden_rows()

    def _commit_bar(self) -> None:
        cur = self.view.currentIndex()
        self.model.setData(cur, self.bar.text())
        self.view.setFocus()
        self.view.setCurrentIndex(self.model.index(min(cur.row() + 1, self.model.rowCount() - 1), cur.column()))

    def _goto(self) -> None:
        text = self.name_box.text().strip()
        if "!" in text:                                                  # Sheet2!B4
            sheet, _, text = text.rpartition("!")
            m = self.book.model(sheet.strip("'"))
            if m is not None:
                self.tabbar.setCurrentIndex(self.book.models.index(m))
        try:
            r, c = parse_ref(text)
        except Exception:
            return
        idx = self.model.index(r, c)
        self.view.setCurrentIndex(idx)
        self.view.scrollTo(idx)
        self.view.setFocus()

    def _col_resized(self, col: int, _old: int, new: int) -> None:
        if not self._applying and self.view.model() is not None:
            self.model.col_widths[col] = new

    # -- formatting / editing actions -------------------------------------------------------------------------
    def _toggle(self, attr):
        self.model.toggle_format(self.selected_cells(), attr)

    def _align(self, a):
        self.model.apply_format(self.selected_cells(), align=a)

    def _color(self, attr):
        col = QColorDialog.getColor(QColor("#ffffff") if attr == "bg" else QColor("#000000"), self, "Pick a colour")
        if col.isValid():
            self.model.apply_format(self.selected_cells(), **{attr: col.name()})

    def _decimals(self, delta: int) -> None:
        cells = self.selected_cells()
        fm = {}
        for r, c in cells:
            f = self.model.fmt(r, c)
            cur = f.decimals
            if cur < 0:
                v = self.model.sheet.display_value(r, c)
                s = f"{v:.10g}" if isinstance(v, float) else ""
                cur = len(s.split(".")[1]) if "." in s else (2 if f.numfmt in ("number", "currency", "percent") else 0)
            fm[(r, c)] = replace(f, decimals=max(0, min(10, cur + delta)))
        from .sheet_model import _SetCells
        self.model.undo.push(_SetCells(self.model, {}, fm, "Decimals"))

    def _border(self, mode: str) -> None:
        self.model.set_border(self.selection_bounds(), mode)

    def toggle_wrap(self) -> None:
        cells = self.selected_cells()
        on = not all(self.model.fmt(r, c).wrap for r, c in cells)
        self.model.apply_format(cells, wrap=on)
        for r in {r for r, _ in cells}:
            if on:
                self.view.resizeRowToContents(r)
            else:
                self.view.setRowHeight(r, 24)

    def toggle_merge(self) -> None:
        b = self.selection_bounds()
        merged = any(m[0] <= b[2] and b[0] <= m[2] and m[1] <= b[3] and b[1] <= m[3] for m in self.model.merges)
        self.model.merge(b, on=not merged)

    def _sort(self, desc):
        r1, c1, r2, c2 = self.selection_bounds()
        bounds = (r1, c1, r2, c2) if (r2 > r1 and c2 >= c1) else None
        self.model.sort_column(self.view.currentIndex().column(), desc, bounds=bounds)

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
        """Insert a chart for the selected cells on the current sheet."""
        from . import theme
        r1, c1, r2, c2 = self.selection_bounds()
        if r1 == r2 and c1 == c2:
            QMessageBox.information(self, "Chart", "Select the cells you want to chart first (labels in the first column, numbers next to them).")
            return
        vp = self.view.viewport()
        rect = self.view.visualRect(self.model.index(max(r1 - 0, 0), min(c2 + 1, 25)))
        hs, vs = self.view.horizontalScrollBar().value(), self.view.verticalScrollBar().value()
        x = (rect.x() if rect.isValid() else 40) + hs + 12
        y = (self.view.visualRect(self.model.index(r1, c1)).y()) + vs
        spec = ChartSpec(sheet=self.model.name, r1=r1, c1=c1, r2=r2, c2=c2, x=max(x, 20), y=max(y, 20))
        dlg = ChartDialog(self, spec, lambda n: self.book.model(n), self._names(), theme.is_dark())
        if dlg.exec() == QDialog.Accepted:
            self.model.set_charts(list(self.model.charts) + [dlg.spec()], "Insert chart")
            self._dirty = True
            self.changed.emit()

    # -- data tools -------------------------------------------------------------------------------------------
    def freeze_panes(self, mode: str) -> None:
        cur = self.view.currentIndex()
        rows, cols = {"row": (1, 0), "col": (0, 1), "cell": (cur.row(), cur.column()), "none": (0, 0)}[mode]
        self.model.set_freeze(rows, cols)
        self._dirty = True
        self.changed.emit()

    def _filter_bounds(self):
        m = self.model
        if m.filter_range:
            return m.filter_range
        r1, c1, r2, c2 = self.selection_bounds()
        if (r1, c1) == (r2, c2):
            rows, cols = m.used_bounds()
            return 0, 0, max(rows, 1) - 1, max(cols, 1) - 1
        return r1, c1, r2, c2

    def filter_column(self, col: int | None = None) -> None:
        m = self.model
        rng = self._filter_bounds()
        col = self.view.currentIndex().column() if col is None else col
        if not rng[1] <= col <= rng[3]:
            QMessageBox.information(self, "Filter", "Click a cell in the column you want to filter (inside the table).")
            return
        m.filter_range = rng if not m.filter_range else m.filter_range
        head = str(m.data(m.index(rng[0], col), Qt.DisplayRole) or cell_name(rng[0], col))
        dlg = sheet_tools.FilterDialog(self, head, m.filter_values(col), set(m.filters[col]) if col in m.filters else None)
        if dlg.exec() != QDialog.Accepted:
            if not m.filters:
                m.filter_range = None
            return
        filters = dict(m.filters)
        allowed = dlg.allowed()
        if allowed is None:
            filters.pop(col, None)
        else:
            filters[col] = frozenset(allowed)
        m.set_filter(rng if (filters or m.filter_range) else None, filters)
        self._dirty = True
        self.changed.emit()

    def clear_filters(self) -> None:
        self.model.set_filter(None, {})
        self._dirty = True
        self.changed.emit()

    def data_validation(self) -> None:
        dlg = sheet_tools.ValidationDialog(self, self.selection_bounds())
        if dlg.exec() == QDialog.Accepted:
            self.model.add_validation(dlg.validation())
            self._dirty = True
            self.changed.emit()

    def clear_validation(self) -> None:
        self.model.clear_validation(self.selection_bounds())

    def create_pivot(self) -> None:
        def heads(sheet, b):
            m = self.book.model(sheet)
            return [str(m.sheet.display_value(b[0], c) or f"Column {c - b[1] + 1}") for c in range(b[1], b[3] + 1)] if m else []
        r1, c1, r2, c2 = self.selection_bounds()
        if (r1, c1) == (r2, c2):
            rows, cols = self.model.used_bounds()
            r1, c1, r2, c2 = 0, 0, max(rows, 1) - 1, max(cols, 1) - 1
        dlg = sheet_tools.PivotDialog(self, [m.name for m in self.book.models], self.model.name, (r1, c1, r2, c2), heads)
        if dlg.exec() != QDialog.Accepted:
            return
        name, n = "Pivot 1", 1
        while self.book.model(name):
            n += 1
            name = f"Pivot {n}"
        spec = dlg.spec(name)
        if spec is None:
            QMessageBox.information(self, "Pivot table", "Check the data range.")
            return
        out = self.book.add_sheet(name)
        out.pivots.append(spec)
        self._rebuild_tabs(len(self.book.models) - 1)
        self.refresh_pivots()
        self._dirty = True
        self.changed.emit()

    def refresh_pivots(self) -> None:
        for m in self.book.models:
            for spec in m.pivots:
                src = self.book.model(spec.sheet)
                if src is None:
                    continue
                grid = compute_pivot(src, spec)
                m.sheet.cells.clear()
                m.formats.clear()
                ch = {(spec.out_r + i, spec.out_c + j): v for i, row in enumerate(grid) for j, v in enumerate(row) if v is not None}
                fm = {}
                for j in range(len(grid[0])):
                    fm[(spec.out_r, spec.out_c + j)] = Fmt(bold=True, bg="#dbeafe", border="b")
                for i in range(len(grid)):
                    fm[(spec.out_r + i, spec.out_c)] = Fmt(bold=True, bg="#dbeafe" if i == 0 else "")
                if spec.totals:
                    for j in range(len(grid[0])):
                        fm[(spec.out_r + len(grid) - 1, spec.out_c + j)] = Fmt(bold=True, border="t")
                    if spec.col_field >= 0:
                        for i in range(len(grid)):
                            fm[(spec.out_r + i, spec.out_c + len(grid[0]) - 1)] = Fmt(bold=True)
                m.set_cells(ch, "Pivot table", fm)
                m.col_widths[spec.out_c] = 150
        self.model.refresh()
        self._structure_changed()

    def text_to_columns(self) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        if c1 != c2:
            QMessageBox.information(self, "Text to columns", "Select the cells of one column first.")
            return
        sh = self.model.sheet
        dlg = sheet_tools.TextToColumnsDialog(self, str(sh.display_value(r1, c1) or ""))
        if dlg.exec() != QDialog.Accepted:
            return
        sep = dlg.separator()
        ch = {}
        for r in range(r1, r2 + 1):
            raw = sh.raw(r, c1)
            if raw is None or (isinstance(raw, str) and raw.startswith("=")):
                continue
            for j, part in enumerate(split_text(str(raw), sep)):
                ch[(r, c1 + j)] = self.model._coerce(part)
        self.model.set_cells(ch, "Text to columns")

    def remove_duplicates(self) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        if r2 <= r1:
            QMessageBox.information(self, "Remove duplicates", "Select a table with several rows first.")
            return
        sh = self.model.sheet
        heads = [str(sh.display_value(r1, c) or f"Column {cell_name(0, c)[:-1]}") for c in range(c1, c2 + 1)]
        dlg = sheet_tools.DedupDialog(self, heads)
        if dlg.exec() != QDialog.Accepted:
            return
        start = r1 + (1 if dlg.has_header.isChecked() else 0)
        rows = [[sh.raw(r, c) for c in range(c1, c2 + 1)] for r in range(start, r2 + 1)]
        keep = unique_rows(rows, dlg.key_cols())
        ch = {}
        for i in range(len(rows)):
            for j in range(c2 - c1 + 1):
                ch[(start + i, c1 + j)] = keep[i][j] if i < len(keep) else None
        self.model.set_cells(ch, "Remove duplicates")
        QMessageBox.information(self, "Remove duplicates", f"{len(rows) - len(keep)} duplicate row(s) removed; {len(keep)} kept.")

    def insert_rows(self, below: bool = False) -> None:
        r1, _, r2, _ = self.selection_bounds()
        self.model.insert_rows(r2 + 1 if below else r1, r2 - r1 + 1)

    def delete_rows(self) -> None:
        r1, _, r2, _ = self.selection_bounds()
        self.model.delete_rows(r1, r2 - r1 + 1)

    def insert_cols(self, right: bool = False) -> None:
        _, c1, _, c2 = self.selection_bounds()
        self.model.insert_cols(c2 + 1 if right else c1, c2 - c1 + 1)

    def delete_cols(self) -> None:
        _, c1, _, c2 = self.selection_bounds()
        self.model.delete_cols(c1, c2 - c1 + 1)

    def add_cond(self) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        rng = cell_name(r1, c1) + (f":{cell_name(r2, c2)}" if (r1, c1) != (r2, c2) else "")
        dlg = CondDialog(self, rng)
        if dlg.exec() == QDialog.Accepted:
            rule = dlg.rule()
            if rule is None:
                QMessageBox.warning(self, "Conditional format", "Enter a valid range (like A1:C10) and a value.")
            else:
                self.model.add_cond(rule)

    def clear_cond(self) -> None:
        self.model.clear_cond()

    def fill_down(self) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        if r2 == r1:
            r2 = r1 + 1
        ch = {}
        for c in range(c1, c2 + 1):
            src = self.model.sheet.raw(r1, c)
            for r in range(r1 + 1, r2 + 1):
                ch[(r, c)] = shift_formula(src, r - r1, 0) if isinstance(src, str) and src.startswith("=") else src
        self.model.set_cells(ch, "Fill down")

    def fill_right(self) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        if c2 == c1:
            c2 = c1 + 1
        ch = {}
        for r in range(r1, r2 + 1):
            src = self.model.sheet.raw(r, c1)
            for c in range(c1 + 1, c2 + 1):
                ch[(r, c)] = shift_formula(src, 0, c - c1) if isinstance(src, str) and src.startswith("=") else src
        self.model.set_cells(ch, "Fill right")

    def delete_selection(self) -> None:
        self.model.set_cells({c: None for c in self.selected_cells()}, "Clear")

    def copy(self, cut: bool = False) -> None:
        r1, c1, r2, c2 = self.selection_bounds()
        md = QMimeData()
        md.setText(self.model.to_tsv(r1, c1, r2, c2))
        payload = {"raw": self.model.raw_block(r1, c1, r2, c2), "origin": [r1, c1],
                   "fmt": [[_fmt_dict(self.model.formats.get((r, c))) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]}
        payload.update(sheet=self.model.name, book=id(self.book), bounds=[r1, c1, r2, c2])
        md.setData(MIME, json.dumps(payload).encode())
        md.setHtml(embed.range_html(self.model, r1, c1, r2, c2))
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
        elif md.hasHtml() and "<table" in md.html().lower() and embed.html_table_rows(md.html()):
            self.model.paste_block(r0, c0, embed.html_table_rows(md.html()))
        elif md.hasText():
            rows = md.text().replace("\r\n", "\n").rstrip("\n").split("\n")
            self.model.paste_block(r0, c0, [r.split("\t") for r in rows])

    def paste_link(self) -> None:
        """Paste the copied cells as formulas that point at the originals (=Sheet1!A1), so they follow any change."""
        md = QGuiApplication.clipboard().mimeData()
        if not md.hasFormat(MIME):
            QMessageBox.information(self, "Paste link", "Copy some cells in a spreadsheet first, then use Paste link.")
            return
        data = json.loads(bytes(md.data(MIME)).decode())
        if data.get("book") != id(self.book) or "bounds" not in data:
            QMessageBox.information(self, "Paste link", "Links work between sheets of the same workbook. For another workbook, use Paste (copies the values).")
            return
        sheet = data["sheet"]
        q = f"'{sheet}'" if any(ch in sheet for ch in " -+()&,;") else sheet
        r1, c1, r2, c2 = data["bounds"]
        cur = self.view.currentIndex()
        ch = {(cur.row() + r - r1, cur.column() + c - c1): f"={q}!{cell_name(r, c)}" for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
        self.model.set_cells(ch, "Paste link")

    # -- embedding ---------------------------------------------------------------------------------------------
    documents = staticmethod(lambda: [])            # set by the main window: -> [(tab title, DocWidget)]
    siblings = staticmethod(lambda: [])             # set by the main window: -> [(tab title, SheetWidget)] of the other workbooks

    def insert_table_from_document(self) -> None:
        from .embed_ui import TablePickDialog
        items = []
        for title, d in self.documents():
            for i, t in enumerate(embed.doc_tables(d.edit.document())):
                items.append((f"{title} — {embed.table_label(i, t)}", t))
        if not items:
            QMessageBox.information(self, "Insert table", "No open document has a table yet. Open a document and insert a table in it first.")
            return
        dlg = TablePickDialog(self, items)
        if dlg.exec() == QDialog.Accepted:
            cur = self.view.currentIndex()
            self.model.paste_block(cur.row(), cur.column(), embed.table_rows(dlg.table()))
            self._dirty = True
            self.changed.emit()

    def _copy_into(self, src: SheetModel, dst_book: Book, name: str) -> SheetModel:
        m = dst_book.add_sheet(name)
        m.sheet.cells = dict(src.sheet.cells)
        m.formats, m.col_widths = dict(src.formats), dict(src.col_widths)
        m.cond, m.merges, m.charts = list(src.cond), list(src.merges), list(src.charts)
        m.sheet.invalidate()
        return m

    def duplicate_sheet(self, i: int | None = None) -> None:
        i = self.tabbar.currentIndex() if i is None else i
        src = self.book.models[i]
        base, n = f"{src.name} (2)", 2
        while self.book.model(base):
            n += 1
            base = f"{src.name} ({n})"
        self._copy_into(src, self.book, base)
        self._dirty = True
        self._rebuild_tabs(len(self.book.models) - 1)
        self.changed.emit()

    def copy_sheet_to(self, i: int, other: "SheetWidget") -> None:
        src = self.book.models[i]
        if any(isinstance(v, str) and v.startswith("=") and "!" in v for v in src.sheet.cells.values()):
            QMessageBox.information(self, "Copy sheet", "Some formulas on this sheet refer to other sheets of this workbook. They will keep pointing at sheet names that may not exist in the other workbook.")
        name, n = src.name, 1
        while other.book.model(name):
            n += 1
            name = f"{src.name} ({n})"
        other._copy_into(src, other.book, name)
        other._dirty = True
        other._rebuild_tabs(len(other.book.models) - 1)
        other.changed.emit()

    def _context_menu(self, pos) -> None:
        menu = QMenu(self)
        menu.addAction("Cut", lambda: self.copy(cut=True))
        menu.addAction("Copy", self.copy)
        menu.addAction("Paste", self.paste)
        menu.addAction("Paste link (follows the original)", self.paste_link)
        menu.addSeparator()
        menu.addAction("Insert row above", lambda: self.insert_rows())
        menu.addAction("Insert column left", lambda: self.insert_cols())
        menu.addAction("Delete rows", self.delete_rows)
        menu.addAction("Delete columns", self.delete_cols)
        menu.addAction("Clear contents", self.delete_selection)
        menu.exec(self.view.viewport().mapToGlobal(pos))

    # -- find / replace ---------------------------------------------------------------------------------------
    def show_find(self) -> None:
        if self._find_dialog is None:
            self._find_dialog = FindDialog(self)
        self._find_dialog.show()
        self._find_dialog.find.setFocus()
        self._find_dialog.find.selectAll()

    @staticmethod
    def _hit(raw: str, needle: str, case: bool, whole: bool) -> bool:
        a, b = (raw, needle) if case else (raw.lower(), needle.lower())
        return a == b if whole else b in a

    def find_next(self, needle: str, case=False, whole=False) -> bool:
        if not needle:
            return False
        sh = self.model.sheet
        cur = self.view.currentIndex()
        here = (cur.row(), cur.column())
        keys = sorted(sh.cells)
        after = [k for k in keys if k > here] + [k for k in keys if k <= here]
        for k in after:
            if self._hit(sh.raw_text(*k), needle, case, whole):
                self.view.setCurrentIndex(self.model.index(*k))
                self.view.scrollTo(self.model.index(*k))
                return True
        return False

    def replace_current(self, needle: str, new: str, case=False, whole=False) -> bool:
        sh = self.model.sheet
        cur = self.view.currentIndex()
        key = (cur.row(), cur.column())
        if sh.raw(*key) is not None and self._hit(sh.raw_text(*key), needle, case, whole):
            self._replace_in(key, needle, new, case, whole)
        return self.find_next(needle, case, whole)

    def _replace_in(self, key, needle, new, case, whole) -> None:
        import re
        raw = self.model.sheet.raw_text(*key)
        out = new if whole else re.sub(re.escape(needle), lambda _m: new, raw, flags=0 if case else re.I)
        self.model.set_cells({key: self.model._coerce(out)}, "Replace")

    def replace_all(self, needle: str, new: str, case=False, whole=False) -> int:
        if not needle:
            return 0
        import re
        sh = self.model.sheet
        ch = {}
        for k in sorted(sh.cells):
            raw = sh.raw_text(*k)
            if self._hit(raw, needle, case, whole):
                out = new if whole else re.sub(re.escape(needle), lambda _m: new, raw, flags=0 if case else re.I)
                ch[k] = self.model._coerce(out)
        if ch:
            self.model.set_cells(ch, "Replace all")
        return len(ch)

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
        elif ev.key() == Qt.Key_R and ev.modifiers() & Qt.ControlModifier:
            self.fill_right()
        else:
            super().keyPressEvent(ev)

    # -- files and output -------------------------------------------------------------------------------------
    @property
    def modified(self) -> bool:
        return self._dirty or not self.book.undo.isClean()

    def stats_text(self) -> str:
        m = self.model
        vals = [v for r, c in self.selected_cells() if m.sheet.raw(r, c) is not None
                and isinstance(v := m.sheet.display_value(r, c), (int, float)) and not isinstance(v, bool)]
        if len(self.selected_cells()) < 2 or not vals:
            return m.name
        from .sheet_model import format_value
        return (f"Average: {format_value(sum(vals) / len(vals))}   ·   Count: {len(vals)}   ·   Sum: {format_value(sum(vals))}")

    recovery_ext = ".xlsx"

    def snapshot(self, path: str) -> None:
        xlsx_io.save_xlsx(self.book, path)

    def mark_modified(self) -> None:
        self._dirty = True
        self.changed.emit()

    def open_file(self, path: str) -> None:
        book = xlsx_io.load_csv(path) if path.lower().endswith(".csv") else xlsx_io.load_xlsx(path)
        old = self.book
        self.book = book
        self.book.undo.cleanChanged.connect(self._emit_changed)
        self.book.undo.indexChanged.connect(self._emit_changed)
        self.view.setModel(None)
        self._rebuild_tabs(0)
        old.deleteLater()
        self.path = Path(path)
        self._dirty = False
        self.book.undo.setClean()

    def save_file(self, path: str) -> None:
        if path.lower().endswith(".csv"):
            xlsx_io.save_csv(self.model, path)
        else:
            xlsx_io.save_xlsx(self.book, path)
        self.path = Path(path)
        self._dirty = False
        self.book.undo.setClean()

    def print_doc(self):
        b = self.selection_bounds()
        only = b if b[0] != b[2] or b[1] != b[3] else None
        return printing.sheet_document(self.model, only)

    def page_setup(self) -> printing.PageSetup:
        r, c = self.model.used_bounds()
        return printing.PageSetup(landscape=c > 7, margin_tb=15, margin_lr=12, header=self.model.name,
                                  numbers=True)

    def export_pdf(self, path: str) -> None:
        from PySide6.QtGui import QPdfWriter
        w = QPdfWriter(path)
        w.setTitle(self.path.stem if self.path else self.model.name)
        printing.paint_document(w, self.print_doc(), self.page_setup())

    def print_to(self, printer) -> None:
        printing.paint_document(printer, self.print_doc(), self.page_setup())

    @property
    def filters(self) -> str:
        return "Excel workbook (*.xlsx);;CSV (*.csv)"


def _fmt_dict(f):
    return None if f is None else {k: getattr(f, k) for k in f.__dataclass_fields__}
