"""ShadowOffice main window: tabs holding documents and spreadsheets."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QSettings, Qt
from PySide6.QtGui import QAction, QIcon, QKeySequence, QPixmap
from PySide6.QtWidgets import (QApplication, QFileDialog, QHBoxLayout, QLabel, QMainWindow, QMessageBox, QTabBar, QTabWidget,
                               QToolButton, QWidget)

from . import __version__, branding, printing, recovery, theme
from .doc_widget import DocWidget
from .sheet_widget import SheetWidget
from .slides_widget import SlidesWidget

OPEN_FILTER = ("Office files (*.docx *.odt *.rtf *.md *.xlsx *.csv *.pptx *.pdf *.html *.txt);;Word (*.docx);;OpenDocument (*.odt);;Rich Text (*.rtf);;"
               "Markdown (*.md);;Excel (*.xlsx);;CSV (*.csv);;PowerPoint (*.pptx);;PDF (*.pdf);;All files (*)")
SETTINGS = ("ShadowCreativeStudio", "ShadowOffice")
MAX_RECENT = 8


def window_icon() -> QIcon:
    pm = QPixmap()
    pm.loadFromData(branding.asset("app_icon"))
    ic = QIcon()
    for s in (16, 24, 32, 48, 64, 128, 256):
        ic.addPixmap(pm.scaled(s, s, Qt.KeepAspectRatio, Qt.SmoothTransformation))
    return ic


class MainWindow(QMainWindow):
    def __init__(self, settings: QSettings | None = None, recovery_dir=None, autosave_ms: int = 60000) -> None:
        super().__init__()
        self.recovery = recovery.Recovery(recovery_dir)
        self.settings = settings or QSettings(*SETTINGS)
        self.setWindowTitle("ShadowOffice")
        self.setWindowIcon(window_icon())
        self.resize(1240, 800)
        self._count = 0
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        self.tabs.currentChanged.connect(self._tab_changed)
        self.setCentralWidget(self.tabs)
        self.count_label = QLabel("")
        self.statusBar().addWidget(self.count_label)
        self.statusBar().addPermanentWidget(self._credit_widget())
        self._menus()
        self.new_doc()
        from PySide6.QtCore import QTimer
        self._autosave_timer = QTimer(self)
        self._autosave_timer.setInterval(autosave_ms)
        self._autosave_timer.timeout.connect(self.autosave)
        self._autosave_timer.start()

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
        self._a(f, "New presentation", self.new_slides, "Ctrl+Alt+N")
        self._a(f, "New from template…", self.new_from_template)
        self._a(f, "Open…", self.open_dialog, "Ctrl+O")
        self.recent_menu = f.addMenu("Open recent")
        self._refresh_recent()
        f.addSeparator()
        self._a(f, "Save", self.save, "Ctrl+S")
        self._a(f, "Save as…", lambda: self.save(as_new=True), "Ctrl+Shift+S")
        self._a(f, "Export as PDF…", self.export_pdf)
        f.addSeparator()
        self._a(f, "Page setup…", self.page_setup)
        self._a(f, "Print preview…", self.print_preview, "Ctrl+Shift+P")
        self._a(f, "Print…", self.print_current, "Ctrl+P")
        f.addSeparator()
        self._a(f, "Close tab", lambda: self.close_tab(self.tabs.currentIndex()), "Ctrl+W")
        self._a(f, "Exit", self.close, "Alt+F4")
        e = mb.addMenu("&Edit")
        self._a(e, "Undo", self._undo, "Ctrl+Z")
        self._a(e, "Redo", self._redo, "Ctrl+Y")
        i = mb.addMenu("&Insert")
        self._a(i, "Chart from a spreadsheet range into the document…", lambda: self._doc_do("insert_chart"))
        self._a(i, "Spreadsheet table or chart into the document…", lambda: self._doc_do("insert_from_spreadsheet"))
        self._a(i, "Document table into the spreadsheet…", lambda: self._sheet_do("insert_table_from_document"))
        self._a(i, "Paste link into the spreadsheet", lambda: self._sheet_do("paste_link"))
        self._a(i, "Mail merge (document + spreadsheet)…", lambda: self._doc_do("mail_merge"))
        self._a(i, "Refresh tables and charts from spreadsheets", lambda: self._doc_do("refresh_embedded"))
        self._a(i, "Duplicate current sheet", lambda: self._sheet_do("duplicate_sheet"))
        t = mb.addMenu("&Tools")
        self._a(t, "Word count…", self.word_count)
        self._a(t, "Open current file in DocuCraft (PDF editor)…", self.open_in_docucraft)
        v = mb.addMenu("&View")
        self._a(v, "Light theme", lambda: self.set_theme("light"))
        self._a(v, "Dark theme", lambda: self.set_theme("dark"))
        h = mb.addMenu("&Help")
        self._a(h, "About ShadowOffice", self.about)

    def _recent(self) -> list[str]:
        v = self.settings.value("recent", [])
        return [str(x) for x in (v if isinstance(v, list) else [v] if v else [])]

    def _add_recent(self, path: str) -> None:
        items = [p for p in self._recent() if p != path]
        self.settings.setValue("recent", ([path] + items)[:MAX_RECENT])
        self._refresh_recent()

    def _refresh_recent(self) -> None:
        self.recent_menu.clear()
        items = [p for p in self._recent() if Path(p).exists()]
        for p in items:
            self.recent_menu.addAction(Path(p).name, lambda p=p: self.open_path(p)).setToolTip(p)
        self.recent_menu.setEnabled(bool(items))

    # -- tabs -------------------------------------------------------------------------------------------------
    def new_from_template(self) -> None:
        from PySide6.QtWidgets import QDialog, QDialogButtonBox, QLabel, QListWidget, QListWidgetItem, QVBoxLayout
        from . import templates
        dlg = QDialog(self)
        dlg.setWindowTitle("New from template")
        lst = QListWidget()
        for name, (desc, _) in templates.DOC_TEMPLATES.items():
            it = QListWidgetItem(f"📝  {name} — {desc}")
            it.setData(Qt.UserRole, ("doc", name))
            lst.addItem(it)
        for name, (desc, _) in templates.SHEET_TEMPLATES.items():
            it = QListWidgetItem(f"📊  {name} — {desc}")
            it.setData(Qt.UserRole, ("sheet", name))
            lst.addItem(it)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        lst.itemDoubleClicked.connect(lambda *_: dlg.accept())
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel("Pick a template. Documents use {{Field}} placeholders that Mail merge can fill."))
        lay.addWidget(lst)
        lay.addWidget(bb)
        dlg.resize(560, 420)
        if dlg.exec() != QDialog.Accepted or lst.currentItem() is None:
            return
        self.make_from_template(*lst.currentItem().data(Qt.UserRole))

    def make_from_template(self, kind: str, name: str):
        from . import templates
        if kind == "doc":
            w = self.new_doc()
            templates.load_doc_template(w, name)
            return w
        w = self.new_sheet()
        templates.SHEET_TEMPLATES[name][1](w.book)
        w.model.refresh()
        w._structure_changed()
        w._dirty = True
        w.changed.emit()
        return w

    def _doc_do(self, name: str) -> None:
        w = self.current()
        if isinstance(w, DocWidget):
            getattr(w, name)()
        else:
            QMessageBox.information(self, "Insert", "Switch to a document tab first.")

    def _sheet_do(self, name: str) -> None:
        w = self.current()
        if isinstance(w, SheetWidget):
            getattr(w, name)()
        else:
            QMessageBox.information(self, "Insert", "Switch to a spreadsheet tab first.")

    def current(self):
        return self.tabs.currentWidget()

    def _sheets(self):
        return [(self.tabs.tabText(i).rstrip(" •"), self.tabs.widget(i)) for i in range(self.tabs.count()) if isinstance(self.tabs.widget(i), SheetWidget)]

    def _docs(self):
        return [(self.tabs.tabText(i).rstrip(" •"), self.tabs.widget(i)) for i in range(self.tabs.count()) if isinstance(self.tabs.widget(i), DocWidget)]

    def _add(self, w, title: str) -> None:
        w.workbooks = self._sheets
        w.documents = self._docs
        if isinstance(w, SlidesWidget):
            w.workbooks = self._sheets
        if isinstance(w, DocWidget):
            w.spawn = self.new_doc
        w.siblings = self._sheets
        w.changed.connect(lambda w=w: self._retitle(w))
        w.stats_changed.connect(self._stats)
        i = self.tabs.addTab(w, title)
        x = QToolButton()
        x.setText("×")
        x.setAutoRaise(True)
        x.setToolTip("Close")
        x.clicked.connect(lambda *_, w=w: self.close_tab(self.tabs.indexOf(w)))
        self.tabs.tabBar().setTabButton(i, QTabBar.RightSide, x)
        self.tabs.setCurrentIndex(i)
        self._retitle(w)

    def new_doc(self) -> DocWidget:
        w = DocWidget()
        self._count += 1
        w.untitled = f"Document {self._count}"
        self._add(w, w.untitled)
        w.edit.setFocus()
        return w

    def new_slides(self) -> SlidesWidget:
        w = SlidesWidget()
        self._count += 1
        w.untitled = f"Presentation {self._count}"
        self._add(w, w.untitled)
        return w

    def new_sheet(self) -> SheetWidget:
        w = SheetWidget()
        self._count += 1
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
        try:
            self.count_label.setText(w.stats_text() if w is not None else "")
        except RuntimeError:
            pass

    def autosave(self) -> int:
        n = 0
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            if w.modified and self.recovery.save(w):
                n += 1
        return n

    def offer_recovery(self) -> int:
        """After a crash: offer to reopen the unsaved work that was auto-saved. Returns how many files were restored."""
        items = self.recovery.pending()
        if not items:
            return 0
        names = "\n".join("• " + i["title"] for i in items)
        if QMessageBox.question(self, "Recover unsaved work", f"ShadowOffice did not close normally. Restore these files?\n\n{names}") != QMessageBox.Yes:
            self.recovery.clear()
            return 0
        n = 0
        for i in items:
            p = str(self.recovery.folder / i["file"])
            try:
                w = {"doc": DocWidget, "sheet": SheetWidget, "slides": SlidesWidget}[i["kind"]]()
                w.open_file(p)
            except Exception:                                          # noqa: BLE001
                continue
            w.path = None
            w.untitled = f"{Path(i['title']).stem} (recovered)"
            self._add(w, w.untitled)
            w.mark_modified()
            n += 1
        self.recovery.clear()
        return n

    def close_tab(self, i: int) -> bool:
        w = self.tabs.widget(i)
        if w is None:
            return True
        if w.modified:
            self.tabs.setCurrentIndex(i)
            name = w.path.name if w.path else w.untitled
            r = QMessageBox.question(self, "Unsaved changes", f"Save changes to {name}?",
                                     QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
            if r == QMessageBox.Cancel or (r == QMessageBox.Save and not self.save()):
                return False
        self.recovery.discard(w)
        self.tabs.removeTab(i)
        w.deleteLater()
        if self.tabs.count() == 0:
            self.new_doc()
        return True

    def closeEvent(self, ev):                                           # noqa: N802
        for i in reversed(range(self.tabs.count())):
            if self.tabs.widget(i).modified and not self.close_tab(i):
                ev.ignore()
                return
        self.recovery.clear()
        ev.accept()

    # -- files ------------------------------------------------------------------------------------------------
    def open_dialog(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(self, "Open", "", OPEN_FILTER)
        for p in paths:
            self.open_path(p)

    def open_path(self, path: str) -> bool:
        low = path.lower()
        cur = self.current()
        try:
            w = SheetWidget() if low.endswith((".xlsx", ".csv")) else SlidesWidget() if low.endswith(".pptx") else DocWidget()
            w.untitled = Path(path).name
            w.open_file(path)
        except Exception as e:                                          # noqa: BLE001 - show any read problem to the user
            QMessageBox.warning(self, "Open", f"Could not open {Path(path).name}:\n{e}")
            return False
        replace = isinstance(cur, DocWidget) and cur.path is None and not cur.modified and not cur.edit.toPlainText()
        self._add(w, Path(path).name)
        if replace:
            self.tabs.removeTab(self.tabs.indexOf(cur))
            cur.deleteLater()
        self._add_recent(str(Path(path).resolve()))
        return True

    def save(self, as_new: bool = False) -> bool:
        w = self.current()
        path = None if as_new else (str(w.path) if w.path else None)
        if path is not None and w.kind == "sheet" and not path.lower().endswith((".xlsx", ".csv")):
            path = None
        if path is not None and w.kind == "slides" and not path.lower().endswith(".pptx"):
            path = None
        if path is None:
            ext = {"doc": ".docx", "sheet": ".xlsx", "slides": ".pptx"}[w.kind]
            default = (w.path.name if w.path else w.untitled + ext)
            path, _ = QFileDialog.getSaveFileName(self, "Save", default, w.filters)
            if not path:
                return False
            if "." not in Path(path).name:
                path += {"doc": ".docx", "sheet": ".xlsx", "slides": ".pptx"}[w.kind]
        if w.kind == "sheet" and path.lower().endswith(".csv") and len(w.book.models) > 1:
            if QMessageBox.question(self, "Save as CSV", "CSV keeps only the current sheet and no formatting. Continue?") != QMessageBox.Yes:
                return False
        try:
            w.save_file(path)
        except Exception as e:                                          # noqa: BLE001
            QMessageBox.warning(self, "Save", f"Could not save:\n{e}")
            return False
        self._retitle(w)
        self.recovery.discard(w)
        self._add_recent(str(Path(path).resolve()))
        return True

    def export_pdf(self) -> None:
        w = self.current()
        path, _ = QFileDialog.getSaveFileName(self, "Export as PDF", (w.path.stem if w.path else w.untitled) + ".pdf", "PDF (*.pdf)")
        if path:
            try:
                w.export_pdf(path)
            except Exception as e:                                      # noqa: BLE001
                QMessageBox.warning(self, "Export", f"Could not export:\n{e}")

    def open_in_docucraft(self) -> None:
        """Hand the current file (or a PDF export of it) to DocuCraft, the separate PDF editor, if it is installed."""
        import subprocess
        import tempfile
        exe = self.settings.value("docucraft_exe", "")
        if not exe or not Path(str(exe)).exists():
            exe, _ = QFileDialog.getOpenFileName(self, "Find DocuCraft", "", "Programs (*.exe);;All files (*)")
            if not exe:
                return
            self.settings.setValue("docucraft_exe", exe)
        w = self.current()
        if w is None:
            return
        pdf = str(Path(tempfile.mkdtemp(prefix="shadowoffice-")) / ((w.path.stem if w.path else w.untitled) + ".pdf"))
        w.export_pdf(pdf)
        subprocess.Popen([str(exe), pdf])
        self.statusBar().showMessage("Opened a PDF copy in DocuCraft", 4000)

    def page_setup(self) -> None:
        w = self.current()
        if isinstance(w, DocWidget):
            w.page_setup_dialog()
        else:
            QMessageBox.information(self, "Page setup", "Spreadsheets print on A4, landscape when they have many columns, with the sheet name in the header and page numbers.")

    def print_preview(self) -> None:
        w = self.current()
        if w.kind == "slides":
            w.present()
            return
        try:
            dlg = printing.PreviewDialog(self, w.print_doc(), w.page_setup(), self.print_current, self.export_pdf)
            dlg.exec()
        except Exception as e:                                          # noqa: BLE001 - a preview problem must never close the app
            QMessageBox.warning(self, "Print preview", f"Could not build the preview:\n{e}")

    def print_current(self) -> None:
        from PySide6.QtPrintSupport import QPrintDialog, QPrinter
        w = self.current()
        printer = QPrinter(QPrinter.HighResolution)
        if QPrintDialog(printer, self).exec():
            try:
                w.print_to(printer)
            except Exception as e:                                      # noqa: BLE001
                QMessageBox.warning(self, "Print", f"Could not print:\n{e}")

    def word_count(self) -> None:
        w = self.current()
        if isinstance(w, DocWidget):
            w.show_word_count()

    def _undo(self) -> None:
        w = self.current()
        (w.edit.undo if isinstance(w, DocWidget) else w.undo if isinstance(w, SlidesWidget) else w.book.undo.undo)()

    def _credit_widget(self) -> QWidget:
        """Footer: Shadow logo, studio, phone, email and a clickable web address."""
        box = QWidget()
        row = QHBoxLayout(box)
        row.setContentsMargins(0, 0, 6, 0)
        row.setSpacing(6)
        pm = QPixmap()
        pm.loadFromData(branding.asset("emblem_dark"))
        logo = QLabel()
        logo.setPixmap(pm.scaled(20, 20, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        row.addWidget(logo)
        text = QLabel(f'Created by {branding.STUDIO}  \u00b7  {branding.PHONE}  \u00b7  {branding.EMAIL}  \u00b7  '
                      f'<a href="https://{branding.WEB}" style="color:#2e9bff;text-decoration:none">{branding.WEB}</a>')
        text.setStyleSheet("color:#667085;")
        text.setOpenExternalLinks(True)
        row.addWidget(text)
        return box

    def _redo(self) -> None:
        w = self.current()
        (w.edit.redo if isinstance(w, DocWidget) else w.redo if isinstance(w, SlidesWidget) else w.book.undo.redo)()

    def set_theme(self, mode: str) -> None:
        theme.apply(QApplication.instance(), mode)
        self.settings.setValue("theme", mode)

    def about(self) -> None:
        box = QMessageBox(self)
        box.setWindowTitle("About ShadowOffice")
        pm = QPixmap()
        pm.loadFromData(branding.asset("emblem_dark"))
        box.setIconPixmap(pm.scaled(72, 72, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        box.setTextFormat(Qt.RichText)
        box.setText(f"<h3>ShadowOffice {__version__}</h3><p>Documents, spreadsheets and slides.<br>Your files stay on your computer.</p>"
                    f"<p>{branding.STUDIO}<br>{branding.PHONE}<br>{branding.EMAIL}<br>"
                    f'<a href="https://{branding.WEB}">{branding.WEB}</a></p>')
        box.exec()
