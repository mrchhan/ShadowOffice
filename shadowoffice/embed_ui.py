"""Dialogs for the embedding features."""
from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtWidgets import (QComboBox, QDialog, QDialogButtonBox, QFormLayout, QLabel, QLineEdit, QVBoxLayout)

from .chart import parse_range_text
from .formula import cell_name


@dataclass
class Source:
    label: str
    model: object                     # SheetModel the cells come from
    widget: object | None = None      # the SheetWidget that owns it (None for a table taken from a document)


def default_range(src: Source) -> str:
    m = src.model
    w = src.widget
    if w is not None and w.model is m:
        r1, c1, r2, c2 = w.selection_bounds()
        if (r1, c1) != (r2, c2):
            return f"{cell_name(r1, c1)}:{cell_name(r2, c2)}"
    rows, cols = m.used_bounds() if hasattr(m, "used_bounds") else (1, 1)
    return f"A1:{cell_name(max(rows, 1) - 1, max(cols, 1) - 1)}"


class EmbedDialog(QDialog):
    """Pick a spreadsheet range (or a table) and how it should arrive in the document."""

    def __init__(self, parent, sources: list[Source], chart_only: bool = False) -> None:
        super().__init__(parent)
        self.setWindowTitle("Insert chart from data" if chart_only else "Insert from spreadsheet")
        self.sources = sources
        self.chart_only = chart_only
        self.src = QComboBox()
        for s in sources:
            self.src.addItem(s.label)
        self.rng = QLineEdit()
        self.what = QComboBox()
        self.msg = QLabel("")
        self.msg.setStyleSheet("color:#d92d20;")
        form = QFormLayout()
        form.addRow("Data from:", self.src)
        form.addRow("Range:", self.rng)
        if not chart_only:
            form.addRow("Insert as:", self.what)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self._ok)
        bb.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addLayout(form)
        lay.addWidget(QLabel("The content is copied into the document at the cursor. Tables stay editable; charts become pictures."))
        lay.addWidget(self.msg)
        lay.addWidget(bb)
        self.src.currentIndexChanged.connect(self._src_changed)
        self._src_changed()
        self.result_range = None

    def _src_changed(self) -> None:
        s = self.sources[self.src.currentIndex()]
        self.rng.setText(default_range(s))
        self.what.clear()
        self.what.addItems(["Editable table", "New chart from this range…"])
        for c in getattr(s.model, "charts", []):
            self.what.addItem(f"Existing chart: {c.title or c.range_text()}")

    def _ok(self) -> None:
        s = self.sources[self.src.currentIndex()]
        p = parse_range_text(self.rng.text(), s.model.name)
        if p is None:
            self.msg.setText("Enter a range such as A1:D10.")
            return
        _, r1, c1, r2, c2 = p
        self.result_range = (r1, c1, r2, c2)
        self.accept()

    def choice(self):
        """-> (source, (r1,c1,r2,c2), mode, existing_chart_index)  mode: table | chart | existing"""
        s = self.sources[self.src.currentIndex()]
        i = self.what.currentIndex()
        if self.chart_only:
            return s, self.result_range, "chart", None
        return s, self.result_range, ("table" if i == 0 else "chart" if i == 1 else "existing"), (i - 2 if i >= 2 else None)


class TablePickDialog(QDialog):
    """Pick one of the tables in an open document."""

    def __init__(self, parent, items: list[tuple[str, object]]) -> None:
        super().__init__(parent)
        self.setWindowTitle("Insert table from document")
        self.items = items
        self.box = QComboBox()
        for label, _ in items:
            self.box.addItem(label)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Copy a table from an open document into the sheet, starting at the selected cell:"))
        lay.addWidget(self.box)
        lay.addWidget(bb)

    def table(self):
        return self.items[self.box.currentIndex()][1]
