"""Dialogs for the spreadsheet's data tools."""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFormLayout, QLabel, QLineEdit, QListWidget,
                               QListWidgetItem, QPushButton, QVBoxLayout)

from .formula import cell_name, parse_ref
from .sheet_features import AGGS, VAL_KINDS, VAL_OPS, PivotSpec, Validation


def _buttons(dlg, ok="OK"):
    bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    bb.button(QDialogButtonBox.Ok).setText(ok)
    bb.accepted.connect(dlg.accept)
    bb.rejected.connect(dlg.reject)
    return bb


def parse_box(text: str):
    a, _, b = text.strip().partition(":")
    try:
        r1, c1 = parse_ref(a)
        r2, c2 = parse_ref(b or a)
    except Exception:
        return None
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


class ValidationDialog(QDialog):
    def __init__(self, parent, bounds) -> None:
        super().__init__(parent)
        self.setWindowTitle("Data validation")
        self.rng = QLineEdit(f"{cell_name(bounds[0], bounds[1])}:{cell_name(bounds[2], bounds[3])}")
        self.kind = QComboBox()
        self.kind.addItems(list(VAL_KINDS))
        self.op = QComboBox()
        self.op.addItems(list(VAL_OPS))
        self.v1, self.v2 = QLineEdit(), QLineEdit()
        self.items = QLineEdit()
        self.items.setPlaceholderText("Yes, No, Maybe")
        self.msg = QLineEdit()
        self.msg.setPlaceholderText("Optional message shown when a value is rejected")
        self.err = QLabel("")
        self.err.setStyleSheet("color:#d92d20;")
        f = QFormLayout()
        f.addRow("Cells:", self.rng)
        f.addRow("Allow:", self.kind)
        f.addRow("List items (comma separated):", self.items)
        f.addRow("Condition:", self.op)
        f.addRow("Value / minimum:", self.v1)
        f.addRow("Maximum:", self.v2)
        f.addRow("Message:", self.msg)
        lay = QVBoxLayout(self)
        lay.addLayout(f)
        lay.addWidget(self.err)
        lay.addWidget(_buttons(self, "Apply"))
        self.kind.currentIndexChanged.connect(self._kind)
        self._kind()

    def _kind(self) -> None:
        lst = VAL_KINDS[self.kind.currentText()] == "list"
        self.items.setEnabled(lst)
        for w in (self.op, self.v1, self.v2):
            w.setEnabled(not lst)

    def accept(self) -> None:
        if self.validation() is None:
            self.err.setText("Check the cell range and the values.")
            return
        super().accept()

    def validation(self):
        b = parse_box(self.rng.text())
        if b is None:
            return None
        kind = VAL_KINDS[self.kind.currentText()]
        if kind == "list":
            items = tuple(t.strip() for t in self.items.text().split(",") if t.strip())
            return Validation(*b, "list", items=items, msg=self.msg.text()) if items else None
        try:
            float(self.v1.text())
            if VAL_OPS[self.op.currentText()] in ("between", "notBetween"):
                float(self.v2.text())
        except ValueError:
            return None
        return Validation(*b, kind, VAL_OPS[self.op.currentText()], self.v1.text().strip(), self.v2.text().strip(), msg=self.msg.text())


class FilterDialog(QDialog):
    """Tick the values that stay visible in one column."""

    def __init__(self, parent, title: str, values: list[str], allowed: set[str] | None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Filter: {title}")
        self.list = QListWidget()
        for v in values:
            it = QListWidgetItem(v if v != "" else "(blank)")
            it.setData(Qt.UserRole, v)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if allowed is None or v in allowed else Qt.Unchecked)
            self.list.addItem(it)
        all_ = QPushButton("Select all")
        none = QPushButton("Select none")
        all_.clicked.connect(lambda: self._set(Qt.Checked))
        none.clicked.connect(lambda: self._set(Qt.Unchecked))
        lay = QVBoxLayout(self)
        lay.addWidget(all_)
        lay.addWidget(none)
        lay.addWidget(self.list)
        lay.addWidget(_buttons(self, "Apply filter"))
        self.resize(300, 420)

    def _set(self, st) -> None:
        for i in range(self.list.count()):
            self.list.item(i).setCheckState(st)

    def allowed(self) -> set[str] | None:
        got = {self.list.item(i).data(Qt.UserRole) for i in range(self.list.count()) if self.list.item(i).checkState() == Qt.Checked}
        return None if len(got) == self.list.count() else got


class PivotDialog(QDialog):
    def __init__(self, parent, sheet_names: list[str], sheet: str, bounds, headers_for) -> None:
        super().__init__(parent)
        self.setWindowTitle("Pivot table")
        self.headers_for = headers_for
        self.names = sheet_names
        self.rng = QLineEdit(f"{sheet}!{cell_name(bounds[0], bounds[1])}:{cell_name(bounds[2], bounds[3])}")
        self.rows, self.cols, self.vals = QComboBox(), QComboBox(), QComboBox()
        self.agg = QComboBox()
        self.agg.addItems(list(AGGS))
        self.totals = QCheckBox("Grand totals")
        self.totals.setChecked(True)
        self.err = QLabel("")
        self.err.setStyleSheet("color:#d92d20;")
        f = QFormLayout()
        f.addRow("Data (first row = headings):", self.rng)
        f.addRow("Rows:", self.rows)
        f.addRow("Columns (optional):", self.cols)
        f.addRow("Values:", self.vals)
        f.addRow("Calculate:", self.agg)
        f.addRow(self.totals)
        lay = QVBoxLayout(self)
        lay.addLayout(f)
        lay.addWidget(QLabel("The pivot table is written to a new sheet. Use “Refresh pivot tables” after the data changes."))
        lay.addWidget(self.err)
        lay.addWidget(_buttons(self, "Create"))
        self.rng.editingFinished.connect(self._heads)
        self._heads()

    def _parse(self):
        t = self.rng.text().strip()
        sheet = None
        if "!" in t:
            sheet, _, t = t.rpartition("!")
            sheet = sheet.strip("'")
        b = parse_box(t)
        return (sheet, b) if b and sheet and any(n.lower() == sheet.lower() for n in self.names) else None

    def _heads(self) -> None:
        p = self._parse()
        heads = self.headers_for(p[0], p[1]) if p else []
        for box, extra in ((self.rows, []), (self.cols, ["(none)"]), (self.vals, [])):
            box.clear()
            box.addItems(extra + heads)
        if len(heads) > 1:
            self.vals.setCurrentIndex(len(heads) - 1)

    def spec(self, out_sheet: str):
        p = self._parse()
        if p is None or self.rows.count() == 0:
            return None
        sheet, (r1, c1, r2, c2) = p
        sheet = next(n for n in self.names if n.lower() == sheet.lower())
        col = self.cols.currentIndex() - 1
        return PivotSpec(sheet, r1, c1, r2, c2, self.rows.currentIndex(), col, self.vals.currentIndex(), AGGS[self.agg.currentText()],
                         self.totals.isChecked(), out_sheet)


class TextToColumnsDialog(QDialog):
    def __init__(self, parent, sample: str) -> None:
        super().__init__(parent)
        self.setWindowTitle("Text to columns")
        self.delim = QComboBox()
        self.delim.addItems(["comma", "semicolon", "tab", "space", "pipe", "custom"])
        self.custom = QLineEdit()
        self.custom.setMaxLength(3)
        self.custom.setPlaceholderText("custom separator")
        f = QFormLayout()
        f.addRow("Split on:", self.delim)
        f.addRow("Custom:", self.custom)
        lay = QVBoxLayout(self)
        lay.addLayout(f)
        lay.addWidget(QLabel("Each selected cell is split into the cells to its right.\nFirst value: " + sample[:60]))
        lay.addWidget(_buttons(self, "Split"))

    def separator(self) -> str:
        d = self.delim.currentText()
        return self.custom.text() if d == "custom" else d


class DedupDialog(QDialog):
    def __init__(self, parent, headers: list[str]) -> None:
        super().__init__(parent)
        self.setWindowTitle("Remove duplicates")
        self.has_header = QCheckBox("My selection has a header row")
        self.has_header.setChecked(True)
        self.list = QListWidget()
        for h in headers:
            it = QListWidgetItem(h)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked)
            self.list.addItem(it)
        lay = QVBoxLayout(self)
        lay.addWidget(self.has_header)
        lay.addWidget(QLabel("Rows count as duplicates when these columns match:"))
        lay.addWidget(self.list)
        lay.addWidget(_buttons(self, "Remove"))

    def key_cols(self) -> list[int]:
        return [i for i in range(self.list.count()) if self.list.item(i).checkState() == Qt.Checked]
