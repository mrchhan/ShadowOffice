"""Mail merge: fill {{Field}} placeholders of a document from the rows of a spreadsheet."""
from __future__ import annotations

import re
from pathlib import Path

from PySide6.QtCore import QRegularExpression
from PySide6.QtGui import QTextCursor, QTextDocument, QTextDocumentFragment, QTextFormat, QTextBlockFormat
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QLabel, QLineEdit, QVBoxLayout)

PLACEHOLDER = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def placeholders(doc: QTextDocument) -> list[str]:
    seen: list[str] = []
    for m in PLACEHOLDER.finditer(doc.toPlainText()):
        if m.group(1) not in seen:
            seen.append(m.group(1))
    return seen


def records_from(model, r1: int, c1: int, r2: int, c2: int) -> tuple[list[str], list[dict]]:
    """First row = field names; the following rows = records."""
    heads = [str(model.data(model.index(r1, c), 0) or f"Column{c - c1 + 1}") for c in range(c1, c2 + 1)]
    recs = []
    for r in range(r1 + 1, r2 + 1):
        row = {h: str(model.data(model.index(r, c1 + i), 0) or "") for i, h in enumerate(heads)}
        if any(row.values()):
            recs.append(row)
    return heads, recs


def fill(doc: QTextDocument, record: dict) -> QTextDocument:
    """A copy of doc with every {{Field}} replaced (unknown fields stay visible)."""
    out = doc.clone()
    lower = {k.lower(): v for k, v in record.items()}
    rx = QRegularExpression(r"\{\{[^{}]+\}\}")
    pos = 0
    while True:
        cur = out.find(rx, pos)
        if cur.isNull():
            break
        name = PLACEHOLDER.fullmatch(cur.selectedText())
        key = name.group(1).strip().lower() if name else ""
        if key in lower:
            cur.insertText(lower[key])
            pos = cur.position()
        else:
            pos = cur.selectionEnd()
    return out


def combine(doc: QTextDocument, records: list[dict]) -> QTextDocument:
    out = QTextDocument()
    out.setDefaultFont(doc.defaultFont())
    cur = QTextCursor(out)
    for i, rec in enumerate(records):
        filled = fill(doc, rec)
        if i:
            bf = QTextBlockFormat()
            bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
            cur.insertBlock(bf)
        cur.insertFragment(QTextDocumentFragment(filled))
    return out


def safe_name(text: str, fallback: str) -> str:
    t = re.sub(r'[\\/:*?"<>|\r\n]+', "_", text).strip(" .")
    return t[:60] or fallback


class MergeDialog(QDialog):
    def __init__(self, parent, sources, fields: list[str], range_default) -> None:
        super().__init__(parent)
        self.setWindowTitle("Mail merge")
        self.sources = sources
        self.src = QComboBox()
        for s in sources:
            self.src.addItem(s.label)
        self.rng = QLineEdit()
        self.out = QComboBox()
        self.out.addItems(["One combined document (page break between records)", "Separate PDF files", "Separate Word (.docx) files"])
        self.name_col = QLineEdit()
        self.name_col.setPlaceholderText("Column to use for file names (optional)")
        self.err = QLabel("")
        self.err.setStyleSheet("color:#d92d20;")
        f = QFormLayout()
        f.addRow("Data from:", self.src)
        f.addRow("Range (first row = field names):", self.rng)
        f.addRow("Create:", self.out)
        f.addRow("File name column:", self.name_col)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Fields found in the document: " + (", ".join(fields) if fields else "none — type {{Name}} where data should go")))
        lay.addLayout(f)
        lay.addWidget(self.err)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self._default = range_default
        self.src.currentIndexChanged.connect(lambda *_: self.rng.setText(self._default(self.sources[self.src.currentIndex()])))
        self.rng.setText(self._default(self.sources[0]))
