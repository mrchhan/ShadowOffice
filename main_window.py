"""ShadowOffice main window: tabs holding documents and spreadsheets."""
from __future__ import annotations

import os
from pathlib import Path

from PySide6.QtCore import QSettings, Qt
from PySide6.QtGui import QAction, QIcon, QKeySequence, QPixmap
from PySide6.QtWidgets import (QApplication, QFileDialog, QLabel, QMainWindow, QMessageBox, QTabBar, QTabWidget,
                               QToolButton, QWidget)

from . import __version__, branding, theme
from .doc_widget import DocWidget
from .sheet_widget import SheetWidget

OPEN_FILTER = "Documents and spreadsheets (*.docx *.xlsx *.csv *.html *.txt);;Word (*.docx);;Excel (*.xlsx);;CSV (*.csv);;All files (*)"


def window_icon() -> QIcon:
    pm = QPixmap()
    pm.loadFromData(branding.asset("app_icon"))
    ic = QIcon()
    for s in (16, 24, 32, 48, 64, 128, 256):
        ic.addPixmap(pm.scaled(s, s, Qt.KeepAspectRatio, Qt.SmoothTransformation))
    return ic


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("ShadowOffice")
        self.setWindowIcon(window_icon())
        self.resize(1180, 760)
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        self.tabs.currentChanged.connect(self._tab_changed)
        self.setCentralWidget(self.tabs)
        self.count_label = QLabel("")
        self.statusBar().addWidget(self.count_label)
        credit = QLabel(branding.CONTACT_LINE)
        credit.setStyleSheet("color:#667085;")
        self.statusBar().addPermanentWidget(credit)
        self._menus()
        self.new_doc()

    # -- menus ------------------------------------------------------------------------------------------------
    def _a(self, menu, text, slot, shortcut=None):
        a = QAction(text, self)
        a.triggered.connect(lambda *_: slot())
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
        menu.addAction(a)
        return a

    def _menus(self) -> None:
        mb = self.menuBar()
        f = mb.addMenu("&File")
        self._a(f, "New document", self.new_doc, "Ctrl+N")
        self._a(f, "New spreadsheet", self.new_sheet, "Ctrl+Shift+N")
        self._a(f, "Open…", self.open_dialog, "Ctrl+O")
        f.addSeparator()
        self._a(f, "Save", self.save, "Ctrl+S")
        self._a(f, "Save as…", lambda: self.save(as_new=True), "Ctrl+Shift+S")
        self._a(f, "Export as PDF…", self.export_pdf)
        self._a(f, "Print…", self.print_current, "Ctrl+P")
        f.addSeparator()
        self._a(f, "Close tab", lambda: self.close_tab(self.tabs.currentIndex()), "Ctrl+W")
        self._a(f, "Exit", self.close, "Alt+F4")
        e = mb.addMenu("&Edit")
        self._a(e, "Undo", lambda: self._undo(), "Ctrl+Z")
        self._a(e, "Redo", lambda: self._redo(), "Ctrl+Y")
        v = mb.addMenu("&View")
        self._a(v, "Light theme", lambda: self.set_theme("light"))
        self._a(v, "Dark theme", lambda: self.set_theme("dark"))
        h = mb.addMenu("&Help")
        self._a(h, "About ShadowOffice", self.about)

    # -- tabs -------------------------------------------------------------------------------------------------
    def current(self):
        return self.tabs.currentWidget()

    def _add(self, w, title: str) -> None:
        w.changed.connect(lambda w=w: self._retitle(w))
        i = self.tabs.addTab(w, title)
        x = QToolButton()
        x.setText("×")
        x.setAutoRaise(True)
        x.setToolTip("Close")
        x.clicked.connect(lambda *_, w=w: self.close_tab(self.tabs.indexOf(w)))
        self.tabs.tabBar().setTabButton(i, QTabBar.RightSide, x)
        self.tabs.setCurrentIndex(i)
        w.setProperty("n", i)
        self._retitle(w)

    def new_doc(self) -> DocWidget:
        w = DocWidget()
        self._count = getattr(self, "_count", 0) + 1
        w.untitled = f"Document {self._count}"
        self._add(w, w.untitled)
        w.edit.textChanged.connect(self._stats)
        w.edit.setFocus()
        return w

    def new_sheet(self) -> SheetWidget:
        w = SheetWidget()
        self._count = getattr(self, "_count", 0) + 1
        w.untitled = f"Spreadsheet {self._count}"
        self._add(w, w.untitled)
        return w

    def _retitle(self, w) -> None:
        try:
            i = self.tabs.indexOf(w)
            if i < 0:
                return
            name = w.path.name if w.path else w.untitled
            mark = " •" if w.modified else ""
            self.tabs.setTabText(i, name + mark)
            if w is self.current():
                self.setWindowTitle(f"{name}{mark} - ShadowOffice")
        except RuntimeError:                                            # a tab being torn down during shutdown
            pass

    def _tab_changed(self) -> None:
        w = self.current()
        if w is not None:
            self._retitle(w)
            self._stats()

    def _stats(self) -> None:
        w = self.current()
        self.count_label.setText(f"{w.word_count():,} words" if isinstance(w, DocWidget) else "")

    def close_tab(self, i: int) -> None:
        w = self.tabs.widget(i)
        if w is None:
            return
        if w.modified:
            self.tabs.setCurrentIndex(i)
            name = w.path.name if w.path else w.untitled
            r = QMessageBox.question(self, "Unsaved changes", f"Save changes to {name}?",
                                     QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
            if r == QMessageBox.Cancel or (r == QMessageBox.Save and not self.save()):
                return
        self.tabs.removeTab(i)
        w.deleteLater()
        if self.tabs.count() == 0:
            self.new_doc()

    def closeEvent(self, ev):                                           # noqa: N802
        while self.tabs.count():
            n = self.tabs.count()
            self.close_tab(self.tabs.count() - 1)
            if self.tabs.count() >= n and any(self.tabs.widget(i).modified for i in range(self.tabs.count())):
                ev.ignore()
                return
            if self.tabs.count() == 1 and not self.tabs.widget(0).modified and not self.tabs.widget(0).path:
                break
        ev.accept()

    # -- files ------------------------------------------------------------------------------------------------
    def open_dialog(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(self, "Open", "", OPEN_FILTER)
        for p in paths:
            self.open_path(p)

    def open_path(self, path: str) -> bool:
        low = path.lower()
        try:
            cur = self.current()
            if low.endswith((".xlsx", ".csv")):
                w = SheetWidget()
                w.untitled = Path(path).name
                w.open_file(path)
            else:
                w = DocWidget()
                w.untitled = Path(path).name
                w.open_file(path)
        except Exception as e:                                          # noqa: BLE001 - show any read problem to the user
            QMessageBox.warning(self, "Open", f"Could not open {Path(path).name}:\n{e}")
            return False
        replace = (isinstance(cur, (DocWidget, SheetWidget)) and cur.path is None and not cur.modified
                   and isinstance(cur, DocWidget) and isinstance(cur.edit.document().toPlainText(), str)
                   and not cur.edit.document().toPlainText())
        self._add(w, Path(path).name)
        if replace:
            self.tabs.removeTab(self.tabs.indexOf(cur))
        return True

    def save(self, as_new: bool = False) -> bool:
        w = self.current()
        path = None if as_new else (str(w.path) if w.path else None)
        if path is None or not path.lower().endswith(tuple(x for x in (".docx", ".html", ".htm", ".txt", ".xlsx", ".csv"))):
            default = (w.path.name if w.path else w.untitled + (".docx" if w.kind == "doc" else ".xlsx"))
            path, _ = QFileDialog.getSaveFileName(self, "Save", default, w.filters)
            if not path:
                return False
            if "." not in Path(path).name:
                path += ".docx" if w.kind == "doc" else ".xlsx"
        try:
            w.save_file(path)
        except Exception as e:                                          # noqa: BLE001
            QMessageBox.warning(self, "Save", f"Could not save:\n{e}")
            return False
        self._retitle(w)
        return True

    def export_pdf(self) -> None:
        w = self.current()
        if not isinstance(w, DocWidget):
            QMessageBox.information(self, "Export as PDF", "PDF export is available for documents.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export as PDF", (w.path.stem if w.path else w.untitled) + ".pdf", "PDF (*.pdf)")
        if path:
            try:
                w.export_pdf(path)
            except Exception as e:                                      # noqa: BLE001
                QMessageBox.warning(self, "Export", f"Could not export:\n{e}")

    def print_current(self) -> None:
        from PySide6.QtPrintSupport import QPrintDialog, QPrinter
        w = self.current()
        if not isinstance(w, DocWidget):
            QMessageBox.information(self, "Print", "Printing is available for documents. For a spreadsheet, export a chart or save it as CSV/XLSX.")
            return
        printer = QPrinter(QPrinter.HighResolution)
        if QPrintDialog(printer, self).exec():
            w.print_to(printer)

    def _undo(self) -> None:
        w = self.current()
        (w.edit.undo if isinstance(w, DocWidget) else w.model.undo.undo)()

    def _redo(self) -> None:
        w = self.current()
        (w.edit.redo if isinstance(w, DocWidget) else w.model.undo.redo)()

    def set_theme(self, mode: str) -> None:
        theme.apply(QApplication.instance(), mode)
        QSettings("ShadowCreativeStudio", "ShadowOffice").setValue("theme", mode)

    def about(self) -> None:
        QMessageBox.about(self, "About ShadowOffice",
                          f"<h3>ShadowOffice {__version__}</h3><p>An offline word processor and spreadsheet.<br>"
                          f"Your files stay on your computer.</p><p>{branding.STUDIO}<br>{branding.CONTACT_LINE}</p>")
