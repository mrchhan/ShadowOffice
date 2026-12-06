"""Frozen rows / columns for a QTableView: read-only-looking overlays that share the model and the selection and follow the
main view's scrolling, plus overlays for the row numbers / column letters."""
from __future__ import annotations

from PySide6.QtCore import QEvent, QObject, QRect, Qt
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QAbstractItemView, QFrame, QTableView, QWidget


class _Overlay(QTableView):
    def __init__(self, main: QTableView, mode: str) -> None:
        super().__init__(main)
        self.main, self.mode = main, mode
        self.setFocusPolicy(Qt.NoFocus)
        self.setFrameShape(QFrame.NoFrame)
        self.horizontalHeader().hide()
        self.verticalHeader().hide()
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setContextMenuPolicy(Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(
            lambda pos: main.customContextMenuRequested.emit(main.viewport().mapFromGlobal(self.viewport().mapToGlobal(pos))))
        self.setStyleSheet("QTableView{border-bottom:2px solid #8896ab;border-right:2px solid #8896ab;}"
                           if mode == "corner" else "QTableView{border-bottom:2px solid #8896ab;}" if mode == "rows"
                           else "QTableView{border-right:2px solid #8896ab;}")

    def mousePressEvent(self, ev):                                      # noqa: N802
        super().mousePressEvent(ev)
        self.main.setFocus()


class _Labels(QWidget):
    """Row numbers or column letters of the frozen part."""

    def __init__(self, main: QTableView, vertical: bool) -> None:
        super().__init__(main)
        self.main, self.vertical, self.count = main, vertical, 0
        self.setAttribute(Qt.WA_TransparentForMouseEvents)

    def paintEvent(self, ev):                                           # noqa: N802
        p = QPainter(self)
        p.fillRect(self.rect(), self.palette().window())
        p.setPen(QColor("#5b667a"))
        h = self.main.verticalHeader() if self.vertical else self.main.horizontalHeader()
        y = 0
        for i in range(self.count):
            size = self.main.rowHeight(i) if self.vertical else self.main.columnWidth(i)
            r = QRect(0, y, self.width(), size) if self.vertical else QRect(y, 0, size, self.height())
            p.drawText(r, Qt.AlignCenter, str(self.main.model().headerData(i, h.orientation())))
            p.setPen(QColor("#d0d6e0"))
            p.drawRect(r.adjusted(0, 0, -1, -1))
            p.setPen(QColor("#5b667a"))
            y += size


class FreezePanes(QObject):
    def __init__(self, view: QTableView) -> None:
        super().__init__(view)
        self.view = view
        view.installEventFilter(self)
        self.n = (0, 0)
        self.parts: dict[str, QWidget] = {}
        view.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        view.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        view.horizontalScrollBar().valueChanged.connect(self._sync)
        view.verticalScrollBar().valueChanged.connect(self._sync)
        view.horizontalHeader().sectionResized.connect(self._sections)
        view.verticalHeader().sectionResized.connect(self._sections)

    def eventFilter(self, obj, ev):                                      # noqa: N802
        if obj is self.view and ev.type() in (QEvent.Resize, QEvent.Show, QEvent.LayoutRequest):
            self.layout()
        return False

    def _clear(self) -> None:
        for w in self.parts.values():
            w.setParent(None)
            w.deleteLater()
        self.parts = {}

    def apply(self, rows: int, cols: int) -> None:
        """Show `rows` frozen rows and `cols` frozen columns (0 = none)."""
        v = self.view
        self._clear()
        self.n = (rows, cols)
        m = v.model()
        if m is None or (rows == 0 and cols == 0):
            return
        modes = []
        if cols:
            modes.append("cols")
        if rows:
            modes.append("rows")
        if rows and cols:
            modes.append("corner")
        for mode in modes:
            o = _Overlay(v, mode)
            o.setModel(m)
            o.setSelectionModel(v.selectionModel())
            o.setItemDelegate(v.itemDelegate())
            o.horizontalHeader().setDefaultSectionSize(v.horizontalHeader().defaultSectionSize())
            o.verticalHeader().setDefaultSectionSize(v.verticalHeader().defaultSectionSize())
            for r in range(m.rowCount()):
                if mode in ("rows", "corner") and r >= rows:
                    o.setRowHidden(r, True)
            for c in range(m.columnCount()):
                if mode in ("cols", "corner") and c >= cols:
                    o.setColumnHidden(c, True)
            self.parts[mode] = o
        if rows:
            self.parts["rowlabels"] = _Labels(v, True)
            self.parts["rowlabels"].count = rows
        if cols:
            self.parts["collabels"] = _Labels(v, False)
            self.parts["collabels"].count = cols
        self._sections()
        for key in ("cols", "rows", "corner", "rowlabels", "collabels"):      # stacking order
            if key in self.parts:
                self.parts[key].show()
                self.parts[key].raise_()

    def _sections(self, *_) -> None:
        v = self.view
        if not self.parts:
            return
        rows, cols = self.n
        for o in self.parts.values():
            if isinstance(o, _Overlay):
                for c in range(v.model().columnCount()):
                    o.setColumnWidth(c, v.columnWidth(c))
                for r in range(v.model().rowCount()):
                    o.setRowHeight(r, v.rowHeight(r))
        self.layout()

    def layout(self) -> None:
        v = self.view
        if not self.parts:
            return
        rows, cols = self.n
        vp = v.viewport().geometry()
        h = sum(v.rowHeight(r) for r in range(rows))
        w = sum(v.columnWidth(c) for c in range(cols))
        if "cols" in self.parts:
            self.parts["cols"].setGeometry(vp.x(), vp.y(), w, vp.height())
        if "rows" in self.parts:
            self.parts["rows"].setGeometry(vp.x(), vp.y(), vp.width(), h)
        if "corner" in self.parts:
            self.parts["corner"].setGeometry(vp.x(), vp.y(), w, h)
        vh, hh = v.verticalHeader().geometry(), v.horizontalHeader().geometry()
        if "rowlabels" in self.parts:
            self.parts["rowlabels"].setGeometry(vh.x(), vp.y(), vh.width(), h)
        if "collabels" in self.parts:
            self.parts["collabels"].setGeometry(vp.x(), hh.y(), w, hh.height())
        self._sync()

    def _sync(self, *_) -> None:
        v = self.view
        for mode, o in self.parts.items():
            if not isinstance(o, _Overlay):
                continue
            if mode == "rows":
                o.horizontalScrollBar().setValue(v.horizontalScrollBar().value())
            elif mode == "cols":
                o.verticalScrollBar().setValue(v.verticalScrollBar().value())
