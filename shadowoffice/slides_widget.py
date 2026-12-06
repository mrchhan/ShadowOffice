"""Slides: a PowerPoint-style editor. A slide is a 960 x 540 canvas holding text boxes, pictures and shapes you can drag, resize
and restyle; slides are listed on the left, speaker notes sit under the canvas, and Present shows the show full screen."""
from __future__ import annotations

import base64
from pathlib import Path

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QPointF, QRectF, QSize, QSizeF, Qt, Signal
from PySide6.QtGui import (QAction, QColor, QFont, QIcon, QImage, QKeySequence, QPageSize, QPainter, QPen, QPdfWriter, QPixmap,
                           QTextBlockFormat, QTextCharFormat, QTextCursor, QTextFormat)
from PySide6.QtWidgets import (QColorDialog, QComboBox, QDialog, QFileDialog, QGraphicsItem, QGraphicsScene, QGraphicsTextItem,
                               QGraphicsView, QHBoxLayout, QInputDialog, QListWidget, QListWidgetItem, QMenu, QMessageBox, QSplitter,
                               QTextEdit, QToolBar, QToolButton, QVBoxLayout, QWidget)

from . import pptx_io, slides_model as sm

HANDLE = 16


def _png_b64(img: QImage) -> str:
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.WriteOnly)
    img.save(buf, "PNG")
    return base64.b64encode(bytes(ba)).decode()


# ------------------------------------------------------------------------------------------------ boxes on the slide
class BoxBase:
    """Selection frame, resize handle in the bottom-right corner, and 'something changed' signalling."""
    _resizing = False

    def box_size(self) -> tuple[float, float]:
        raise NotImplementedError

    def set_box_size(self, w: float, h: float) -> None:
        raise NotImplementedError

    def _hr(self) -> QRectF:
        w, h = self.box_size()
        return QRectF(w - HANDLE, h - HANDLE, HANDLE, HANDLE)

    def paint_frame(self, p: QPainter) -> None:
        if self.isSelected():
            w, h = self.box_size()
            p.setPen(QPen(QColor("#2e9bff"), 1.5, Qt.DashLine))
            p.setBrush(Qt.NoBrush)
            p.drawRect(QRectF(0, 0, w, h))
            p.setPen(Qt.NoPen)
            p.setBrush(QColor("#2e9bff"))
            p.drawRect(self._hr())

    def mousePressEvent(self, ev):                                       # noqa: N802
        if self.isSelected() and self._hr().contains(ev.pos()) and ev.button() == Qt.LeftButton:
            self._resizing = True
            self._start = (ev.pos(), self.box_size())
            ev.accept()
            return
        self._moved_from = self.pos()
        super().mousePressEvent(ev)

    def mouseMoveEvent(self, ev):                                        # noqa: N802
        if self._resizing:
            d = ev.pos() - self._start[0]
            w0, h0 = self._start[1]
            self.prepareGeometryChange()
            self.set_box_size(max(24.0, w0 + d.x()), max(8.0, h0 + d.y()))
            ev.accept()
            return
        super().mouseMoveEvent(ev)

    def mouseReleaseEvent(self, ev):                                     # noqa: N802
        if self._resizing:
            self._resizing = False
            self.scene().committed.emit()
            ev.accept()
            return
        super().mouseReleaseEvent(ev)
        if getattr(self, "_moved_from", None) is not None and self.pos() != self._moved_from:
            self._moved_from = None
            self.scene().committed.emit()


class TextBox(BoxBase, QGraphicsTextItem):
    def __init__(self, data: dict, theme: dict) -> None:
        super().__init__()
        self.data, self.theme = data, theme
        self.setFlags(QGraphicsItem.ItemIsMovable | QGraphicsItem.ItemIsSelectable | QGraphicsItem.ItemIsFocusable)
        self.setPos(data["x"], data["y"])
        self.setTextWidth(data["w"])
        self.document().setDocumentMargin(6)
        self.setDefaultTextColor(QColor(sm.resolve(theme, "", data.get("role", "body"))))
        self.setFont(QFont("Calibri"))
        self._fill_document(data["paras"])
        self._editing = False

    def _fill_document(self, paras: list) -> None:
        doc = self.document()
        doc.clear()
        cur = QTextCursor(doc)
        for i, p in enumerate(paras):
            bf = QTextBlockFormat()
            bf.setAlignment({"center": Qt.AlignHCenter, "right": Qt.AlignRight, "justify": Qt.AlignJustify}.get(p.get("align"), Qt.AlignLeft))
            if i:
                cur.insertBlock(bf)
            else:
                cur.setBlockFormat(bf)
            for r in p["runs"]:
                cf = QTextCharFormat()
                cf.setProperty(QTextFormat.FontPixelSize, int(r["size"]))
                cf.setFontWeight(QFont.Bold if r["bold"] else QFont.Normal)
                cf.setFontItalic(r["italic"])
                cf.setFontUnderline(r["underline"])
                if r.get("color"):
                    cf.setForeground(QColor(sm.resolve(self.theme, r["color"])))
                cur.insertText(r["text"], cf)

    def to_dict(self) -> dict:
        paras = []
        blk = self.document().begin()
        while blk.isValid():
            al = blk.blockFormat().alignment()
            runs = []
            it = blk.begin()
            while not it.atEnd():
                f = it.fragment()
                it += 1
                cf = f.charFormat()
                col = cf.foreground().color().name() if cf.foreground().style() != Qt.NoBrush else ""
                runs.append({"text": f.text(), "size": cf.intProperty(QTextFormat.FontPixelSize) or 24, "bold": cf.fontWeight() >= QFont.Bold,
                             "italic": cf.fontItalic(), "underline": cf.fontUnderline(), "color": col})
            if not runs:
                runs = [{"text": "", "size": 24, "bold": False, "italic": False, "underline": False, "color": ""}]
            paras.append({"align": "center" if al & Qt.AlignHCenter else "right" if al & Qt.AlignRight else "justify" if al & Qt.AlignJustify else "left", "runs": runs})
            blk = blk.next()
        d = dict(self.data)
        d.update(x=round(self.x()), y=round(self.y()), w=round(self.textWidth()), h=round(self.boundingRect().height()), paras=paras,
                 z=self.zValue(), ph=bool(self.data.get("ph")))
        return d

    def box_size(self):
        return self.textWidth(), self.boundingRect().height()

    def set_box_size(self, w: float, h: float) -> None:
        self.setTextWidth(w)

    def paint(self, p, option, widget=None):
        if self.data.get("fill"):
            p.fillRect(self.boundingRect(), QColor(sm.resolve(self.theme, self.data["fill"])))
        from PySide6.QtWidgets import QStyle, QStyleOptionGraphicsItem
        opt = QStyleOptionGraphicsItem(option)
        opt.state &= ~QStyle.State_Selected & ~QStyle.State_HasFocus
        super().paint(p, opt, widget)
        self.paint_frame(p)

    def mouseDoubleClickEvent(self, ev):                                 # noqa: N802
        self.start_edit()
        super().mouseDoubleClickEvent(ev)

    def start_edit(self) -> None:
        self._editing = True
        self.setTextInteractionFlags(Qt.TextEditorInteraction)
        self.setFocus()
        if self.data.get("ph"):
            c = self.textCursor()
            c.select(QTextCursor.Document)
            self.setTextCursor(c)
            self.data["ph"] = False

    def focusOutEvent(self, ev):                                         # noqa: N802
        super().focusOutEvent(ev)
        if self._editing:
            self._editing = False
            self.setTextInteractionFlags(Qt.NoTextInteraction)
            c = self.textCursor()
            c.clearSelection()
            self.setTextCursor(c)
            self.scene().committed.emit()

    def keyPressEvent(self, ev):                                         # noqa: N802
        if ev.key() == Qt.Key_Escape and self._editing:
            self.clearFocus()
            return
        super().keyPressEvent(ev)


class ImageBox(BoxBase, QGraphicsItem):
    def __init__(self, data: dict, theme: dict) -> None:
        super().__init__()
        self.data = data
        self.img = QImage.fromData(base64.b64decode(data["png"]))
        self.w, self.h = float(data["w"]), float(data["h"])
        self.setFlags(QGraphicsItem.ItemIsMovable | QGraphicsItem.ItemIsSelectable)
        self.setPos(data["x"], data["y"])

    def boundingRect(self) -> QRectF:                                    # noqa: N802
        return QRectF(0, 0, self.w, self.h)

    def box_size(self):
        return self.w, self.h

    def set_box_size(self, w: float, h: float) -> None:
        ratio = self.img.height() / max(self.img.width(), 1)
        self.w, self.h = w, w * ratio

    def paint(self, p, option, widget=None):
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        p.drawImage(self.boundingRect(), self.img)
        self.paint_frame(p)

    def to_dict(self) -> dict:
        d = dict(self.data)
        d.update(x=round(self.x()), y=round(self.y()), w=round(self.w), h=round(self.h), z=self.zValue())
        return d


class ShapeBox(BoxBase, QGraphicsItem):
    def __init__(self, data: dict, theme: dict) -> None:
        super().__init__()
        self.data, self.theme = data, theme
        self.w, self.h = float(data["w"]), float(data["h"])
        self.setFlags(QGraphicsItem.ItemIsMovable | QGraphicsItem.ItemIsSelectable)
        self.setPos(data["x"], data["y"])

    def boundingRect(self) -> QRectF:                                    # noqa: N802
        return QRectF(0, 0, self.w, max(self.h, 12))

    def box_size(self):
        return self.w, max(self.h, 12)

    def set_box_size(self, w: float, h: float) -> None:
        self.w, self.h = w, (h if self.data["shape"] in ("line", "arrow") else max(h, 8))

    def paint(self, p, option, widget=None):
        p.setRenderHint(QPainter.Antialiasing)
        d = self.data
        fill = QColor(sm.resolve(self.theme, d["fill"])) if d.get("fill") else None
        line = QColor(sm.resolve(self.theme, d["line"])) if d.get("line") else None
        r = QRectF(0, 0, self.w, self.h)
        if d["shape"] in ("line", "arrow"):
            p.setPen(QPen(line or fill or QColor(sm.resolve(self.theme, "")), d.get("lw", 2)))
            p.drawLine(QPointF(0, 0), QPointF(self.w, self.h))
            if d["shape"] == "arrow":
                import math
                ang = math.atan2(self.h, self.w)
                for s in (-0.5, 0.5):
                    p.drawLine(QPointF(self.w, self.h), QPointF(self.w - 16 * math.cos(ang + s), self.h - 16 * math.sin(ang + s)))
        else:
            p.setPen(QPen(line, d.get("lw", 2)) if line else Qt.NoPen)
            p.setBrush(fill or Qt.NoBrush)
            (p.drawEllipse if d["shape"] == "ellipse" else p.drawRect)(r)
        self.paint_frame(p)

    def to_dict(self) -> dict:
        d = dict(self.data)
        d.update(x=round(self.x()), y=round(self.y()), w=round(self.w), h=round(self.h), z=self.zValue())
        return d


class SlideScene(QGraphicsScene):
    committed = Signal()

    def __init__(self) -> None:
        super().__init__(0, 0, sm.W, sm.H)
        self.bg = QColor("#ffffff")

    def drawBackground(self, p, rect):                                   # noqa: N802
        p.fillRect(rect, QColor("#c9ced8"))
        p.fillRect(self.sceneRect(), self.bg)

    def load(self, slide: dict, theme: dict) -> None:
        self.clear()
        self.bg = QColor(slide.get("bg") or theme["bg"])
        for z, it in enumerate(slide["items"]):
            box = {"text": TextBox, "image": ImageBox, "shape": ShapeBox}[it["type"]](it, theme)
            box.setZValue(it.get("z", z))
            self.addItem(box)

    def collect(self) -> list[dict]:
        items = [i for i in self.items() if hasattr(i, "to_dict")]
        items.sort(key=lambda i: i.zValue())
        out = []
        for z, i in enumerate(items):
            d = i.to_dict()
            d["z"] = z
            out.append(d)
        return out


def render_slide(deck: dict, index: int, width: int = 1280) -> QImage:
    sc = SlideScene()
    sc.load(deck["slides"][index], sm.THEMES.get(deck["theme"], sm.THEMES["Shadow dark"]))
    img = QImage(width, int(width * sm.H / sm.W), QImage.Format_ARGB32)
    img.fill(Qt.white)
    p = QPainter(img)
    p.setRenderHints(QPainter.Antialiasing | QPainter.TextAntialiasing | QPainter.SmoothPixmapTransform)
    sc.render(p, QRectF(img.rect()), QRectF(0, 0, sm.W, sm.H))
    p.end()
    sc.clear()
    return img


class PresentWindow(QWidget):
    """Full-screen slide show: click / arrows / space to move on, Esc to leave, B for a black screen."""

    def __init__(self, deck: dict, start: int = 0) -> None:
        super().__init__()
        self.deck, self.i, self.black = deck, start, False
        self.setWindowTitle("Slide show")
        self.setStyleSheet("background:#000;")
        self.setFocusPolicy(Qt.StrongFocus)

    def paintEvent(self, ev):                                            # noqa: N802
        p = QPainter(self)
        p.fillRect(self.rect(), Qt.black)
        if self.black:
            return
        w = self.width()
        h = int(w * sm.H / sm.W)
        if h > self.height():
            h = self.height()
            w = int(h * sm.W / sm.H)
        img = render_slide(self.deck, self.i, w)
        p.drawImage((self.width() - w) // 2, (self.height() - h) // 2, img)
        p.setPen(QColor("#667085"))
        p.drawText(self.rect().adjusted(0, 0, -14, -10), Qt.AlignRight | Qt.AlignBottom, f"{self.i + 1} / {len(self.deck['slides'])}")

    def go(self, d: int) -> None:
        self.i = max(0, min(len(self.deck["slides"]) - 1, self.i + d))
        self.black = False
        self.update()

    def keyPressEvent(self, ev):                                         # noqa: N802
        k = ev.key()
        if k in (Qt.Key_Escape, Qt.Key_Q):
            self.close()
        elif k in (Qt.Key_Right, Qt.Key_Down, Qt.Key_Space, Qt.Key_PageDown, Qt.Key_Return):
            self.go(1)
        elif k in (Qt.Key_Left, Qt.Key_Up, Qt.Key_PageUp, Qt.Key_Backspace):
            self.go(-1)
        elif k == Qt.Key_B:
            self.black = not self.black
            self.update()
        elif k == Qt.Key_Home:
            self.i = 0
            self.update()
        elif k == Qt.Key_End:
            self.i = len(self.deck["slides"]) - 1
            self.update()

    def mousePressEvent(self, ev):                                       # noqa: N802
        self.go(1 if ev.button() == Qt.LeftButton else -1)


# ------------------------------------------------------------------------------------------------ the editor
class SlidesWidget(QWidget):
    changed = Signal()
    stats_changed = Signal()
    kind = "slides"
    recovery_ext = ".pptx"
    filters = "PowerPoint (*.pptx)"

    def __init__(self) -> None:
        super().__init__()
        self.path: Path | None = None
        self.untitled = "Presentation"
        self.deck = sm.new_deck()
        self.cur = 0
        self._hist: list[str] = []
        self._pos = -1
        self._clean = -1
        self._loading = False
        self.workbooks = lambda: []
        self.scene = SlideScene()
        self.scene.committed.connect(self.commit)
        self.scene.selectionChanged.connect(self._sel_changed)
        self.view = QGraphicsView(self.scene)
        self.view.setRenderHints(QPainter.Antialiasing | QPainter.TextAntialiasing)
        self.view.setAlignment(Qt.AlignCenter)
        self.view.setFrameShape(QGraphicsView.NoFrame)
        self.thumbs = QListWidget()
        self.thumbs.setIconSize(QSize(176, 99))
        self.thumbs.setFixedWidth(210)
        self.thumbs.setSpacing(4)
        self.thumbs.currentRowChanged.connect(self._pick)
        self.notes = QTextEdit()
        self.notes.setPlaceholderText("Speaker notes")
        self.notes.setFixedHeight(70)
        self.notes.textChanged.connect(self._notes_changed)
        centre = QWidget()
        cl = QVBoxLayout(centre)
        cl.setContentsMargins(0, 0, 0, 0)
        cl.setSpacing(0)
        cl.addWidget(self.view, 1)
        cl.addWidget(self.notes)
        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(0)
        row.addWidget(self.thumbs)
        row.addWidget(centre, 1)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.tb1, self.tb2, self.tb3 = self._toolbar_slide(), self._toolbar_insert(), self._toolbar_format()
        for tb in (self.tb1, self.tb2, self.tb3):
            lay.addWidget(tb)
        lay.addLayout(row, 1)
        self._rebuild(0)
        self._push()
        self._clean = self._pos

    # -- toolbars -----------------------------------------------------------------------------------------------
    def _act(self, tb, text, slot, tip="", shortcut=None):
        a = QAction(text, self)
        a.triggered.connect(lambda *_: slot())
        a.setToolTip(tip or text)
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
            a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
        tb.addAction(a)
        return a

    def _menu(self, tb, text, items, tip=""):
        b = QToolButton()
        b.setText(text + " ▾")
        b.setToolTip(tip or text)
        b.setPopupMode(QToolButton.InstantPopup)
        m = QMenu(b)
        for label, fn in items:
            if label == "-":
                m.addSeparator()
            else:
                m.addAction(label, fn)
        b.setMenu(m)
        tb.addWidget(b)

    def _toolbar_slide(self) -> QToolBar:
        tb = QToolBar("Slides")
        tb.setMovable(False)
        self._menu(tb, "New slide", [(n, lambda n=n: self.add_slide(n)) for n in sm.LAYOUTS], "Add a slide with a layout")
        self._act(tb, "Duplicate", self.duplicate_slide, "Duplicate the slide")
        self._act(tb, "Delete slide", self.delete_slide)
        self._act(tb, "↑", lambda: self.move_slide(-1), "Move slide up")
        self._act(tb, "↓", lambda: self.move_slide(1), "Move slide down")
        tb.addSeparator()
        self._menu(tb, "Theme", [(n, lambda n=n: self.set_theme(n)) for n in sm.THEMES], "Colour theme for the whole presentation")
        self._act(tb, "Background", self.pick_background, "Background colour of this slide")
        tb.addSeparator()
        self._act(tb, "▶ Present", self.present, "Start the slide show (F5)", "F5")
        return tb

    def _toolbar_insert(self) -> QToolBar:
        tb = QToolBar("Insert")
        tb.setMovable(False)
        self._act(tb, "Text box", self.add_text)
        self._act(tb, "Picture…", self.add_picture)
        self._menu(tb, "Shape", [("Rectangle", lambda: self.add_shape("rect")), ("Ellipse", lambda: self.add_shape("ellipse")),
                                 ("Line", lambda: self.add_shape("line")), ("Arrow", lambda: self.add_shape("arrow"))])
        self._act(tb, "Chart or table from spreadsheet…", self.add_from_spreadsheet, "Put a spreadsheet chart or range on the slide as a picture")
        tb.addSeparator()
        self._act(tb, "Duplicate item", self.duplicate_item, "", "Ctrl+D")
        self._act(tb, "Bring to front", lambda: self._z(1))
        self._act(tb, "Send to back", lambda: self._z(-1))
        self._act(tb, "Delete item", self.delete_item, "Delete the selected item", "Del")
        return tb

    def _toolbar_format(self) -> QToolBar:
        tb = QToolBar("Format")
        tb.setMovable(False)
        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.addItems([str(s) for s in (12, 14, 16, 18, 20, 24, 28, 32, 36, 44, 54, 66, 80, 96)])
        self.size_box.setCurrentText("24")
        self.size_box.setFixedWidth(70)
        self.size_box.activated.connect(lambda *_: self._set_size())
        self.size_box.lineEdit().returnPressed.connect(self._set_size)
        tb.addWidget(self.size_box)
        self._act(tb, "B", lambda: self._toggle("bold"), "Bold", "Ctrl+B")
        self._act(tb, "I", lambda: self._toggle("italic"), "Italic", "Ctrl+I")
        self._act(tb, "U", lambda: self._toggle("underline"), "Underline", "Ctrl+U")
        self._act(tb, "Text colour", self.pick_text_color)
        self._act(tb, "Fill / line colour", self.pick_fill)
        for label, al in (("Left", "left"), ("Centre", "center"), ("Right", "right")):
            self._act(tb, label, lambda al=al: self._align(al), f"Align {label.lower()}")
        return tb

    # -- slides ------------------------------------------------------------------------------------------------
    @property
    def theme(self) -> dict:
        return sm.THEMES.get(self.deck["theme"], sm.THEMES["Shadow dark"])

    def _icon(self, i: int) -> QIcon:
        return QIcon(QPixmap.fromImage(render_slide(self.deck, i, 352)))

    def _rebuild(self, select: int) -> None:
        self._loading = True
        self.thumbs.clear()
        for i in range(len(self.deck["slides"])):
            it = QListWidgetItem(self._icon(i), str(i + 1))
            self.thumbs.addItem(it)
        self.cur = max(0, min(select, len(self.deck["slides"]) - 1))
        self.thumbs.setCurrentRow(self.cur)
        self._loading = False
        self._show(self.cur)

    def _show(self, i: int) -> None:
        self._loading = True
        self.cur = i
        s = self.deck["slides"][i]
        self.scene.load(s, self.theme)
        self.notes.setPlainText(s.get("notes", ""))
        self._loading = False
        self.view.fitInView(self.scene.sceneRect(), Qt.KeepAspectRatio)
        self.view.viewport().update()
        self.stats_changed.emit()

    def resizeEvent(self, ev):                                           # noqa: N802
        super().resizeEvent(ev)
        self.view.fitInView(self.scene.sceneRect(), Qt.KeepAspectRatio)

    def showEvent(self, ev):                                             # noqa: N802
        super().showEvent(ev)
        self.view.fitInView(self.scene.sceneRect(), Qt.KeepAspectRatio)

    def _sync(self) -> None:
        if not self._loading and 0 <= self.cur < len(self.deck["slides"]):
            self.deck["slides"][self.cur]["items"] = self.scene.collect()

    def _pick(self, row: int) -> None:
        if self._loading or row < 0 or row == self.cur:
            return
        self._sync()
        self._show(row)

    def _notes_changed(self) -> None:
        if self._loading:
            return
        self.deck["slides"][self.cur]["notes"] = self.notes.toPlainText()
        self._push(merge=True)
        self.changed.emit()

    def _refresh_thumb(self) -> None:
        it = self.thumbs.item(self.cur)
        if it is not None:
            it.setIcon(self._icon(self.cur))

    def add_slide(self, layout: str = "Title and content") -> None:
        self._sync()
        self.deck["slides"].insert(self.cur + 1, sm.new_slide(layout))
        self._rebuild(self.cur + 1)
        self.commit(sync=False)

    def duplicate_slide(self) -> None:
        self._sync()
        self.deck["slides"].insert(self.cur + 1, sm.clone(self.deck["slides"][self.cur]))
        self._rebuild(self.cur + 1)
        self.commit(sync=False)

    def delete_slide(self) -> None:
        if len(self.deck["slides"]) < 2:
            QMessageBox.information(self, "Delete slide", "A presentation needs at least one slide.")
            return
        self._sync()
        del self.deck["slides"][self.cur]
        self._rebuild(self.cur)
        self.commit(sync=False)

    def move_slide(self, d: int) -> None:
        j = self.cur + d
        if not 0 <= j < len(self.deck["slides"]):
            return
        self._sync()
        s = self.deck["slides"]
        s[self.cur], s[j] = s[j], s[self.cur]
        self._rebuild(j)
        self.commit(sync=False)

    def set_theme(self, name: str) -> None:
        self._sync()
        self.deck["theme"] = name
        self._rebuild(self.cur)
        self.commit(sync=False)

    def pick_background(self) -> None:
        c = QColorDialog.getColor(QColor(self.deck["slides"][self.cur].get("bg") or self.theme["bg"]), self, "Slide background")
        if c.isValid():
            self.deck["slides"][self.cur]["bg"] = c.name()
            self._show(self.cur)
            self.commit()

    # -- items ---------------------------------------------------------------------------------------------------
    def _add_item(self, item: dict) -> None:
        self._sync()
        self.deck["slides"][self.cur]["items"].append(item)
        self._show(self.cur)
        self.commit(sync=False)
        for it in self.scene.items():
            if hasattr(it, "data") and it.data is not None and it.zValue() == len(self.deck["slides"][self.cur]["items"]) - 1:
                it.setSelected(True)

    def add_text(self) -> None:
        self._add_item(sm.text_item(120, 200, 500, 80, "Text", 28, "body", ph=True))

    def add_shape(self, kind: str) -> None:
        self._add_item(sm.shape_item(kind, 200, 200, 260, 0 if kind in ("line", "arrow") else 140,
                                     fill="accent" if kind in ("rect", "ellipse") else "", line="accent" if kind in ("line", "arrow") else ""))

    def add_image(self, img: QImage, name: str = "") -> None:
        w = min(img.width(), 640)
        h = w * img.height() / max(img.width(), 1)
        if h > 420:
            w, h = w * 420 / h, 420
        self._add_item({"type": "image", "x": int((sm.W - w) / 2), "y": int((sm.H - h) / 2), "w": round(w), "h": round(h), "png": _png_b64(img)})

    def add_picture(self, path: str | None = None) -> None:
        if not path:
            path, _ = QFileDialog.getOpenFileName(self, "Insert picture", "", "Images (*.png *.jpg *.jpeg *.bmp *.gif)")
        if not path:
            return
        img = QImage(path)
        if img.isNull():
            QMessageBox.warning(self, "Picture", "That file could not be read as an image.")
            return
        self.add_image(img)

    def add_from_spreadsheet(self) -> None:
        from PySide6.QtGui import QTextDocument
        from . import embed
        from .chart import ChartDialog, ChartSpec, render_pixmap
        from .embed_ui import EmbedDialog, Source
        srcs = [Source(f"{t} — {m.name}", m, w) for t, w in self.workbooks() for m in w.book.models]
        if not srcs:
            QMessageBox.information(self, "Spreadsheet", "Open or create a spreadsheet tab first.")
            return
        dlg = EmbedDialog(self, srcs)
        if dlg.exec() != QDialog.Accepted:
            return
        src, (r1, c1, r2, c2), mode, idx = dlg.choice()
        m = src.model
        if mode == "table":
            d = QTextDocument()
            d.setDefaultFont(QFont("Calibri", 14))
            d.setHtml(f'<body style="color:#111111;background:#ffffff">{embed.range_html(m, r1, c1, r2, c2)}</body>')
            d.setTextWidth(900)
            img = QImage(int(d.idealWidth()) + 20, int(d.size().height()) + 20, QImage.Format_ARGB32)
            img.fill(Qt.white)
            p = QPainter(img)
            p.translate(10, 10)
            d.drawContents(p)
            p.end()
            self.add_image(img)
        elif mode == "existing":
            spec = m.charts[idx]
            self.add_image(render_pixmap(m.book.model(spec.sheet) or m, spec, 1200, int(1200 * spec.h / max(spec.w, 1))).toImage())
        else:
            spec = ChartSpec(sheet=m.name, r1=r1, c1=c1, r2=r2, c2=c2)
            cd = ChartDialog(self, spec, lambda n: m.book.model(n), [x.name for x in m.book.models], False)
            if cd.exec() == QDialog.Accepted:
                s = cd.spec()
                self.add_image(render_pixmap(m.book.model(s.sheet) or m, s, 1200, int(1200 * s.h / max(s.w, 1))).toImage())

    def _selected(self):
        return [i for i in self.scene.selectedItems() if hasattr(i, "to_dict")]

    def delete_item(self) -> None:
        sel = self._selected()
        if sel and not any(getattr(i, "_editing", False) for i in sel):
            for i in sel:
                self.scene.removeItem(i)
            self.commit()

    def duplicate_item(self) -> None:
        sel = self._selected()
        if not sel:
            return
        self._sync()
        for i in sel:
            d = sm.clone(i.to_dict())
            d["x"] += 24
            d["y"] += 24
            d["ph"] = False
            self.deck["slides"][self.cur]["items"].append(d)
        self._show(self.cur)
        self.commit(sync=False)

    def _z(self, d: int) -> None:
        sel = self._selected()
        if not sel:
            return
        items = [i for i in self.scene.items() if hasattr(i, "to_dict")]
        zs = [i.zValue() for i in items]
        for i in sel:
            i.setZValue((max(zs) + 1) if d > 0 else (min(zs) - 1))
        self.commit()

    # -- formatting ----------------------------------------------------------------------------------------------
    def _text_cursor_for(self, item) -> QTextCursor:
        c = item.textCursor()
        if not c.hasSelection():
            c = QTextCursor(item.document())
            c.select(QTextCursor.Document)
        return c

    def _merge(self, cf: QTextCharFormat) -> None:
        done = False
        for it in self._selected():
            if isinstance(it, TextBox):
                self._text_cursor_for(it).mergeCharFormat(cf)
                done = True
        if done:
            self.commit()

    def _set_size(self) -> None:
        try:
            n = int(float(self.size_box.currentText()))
        except ValueError:
            return
        cf = QTextCharFormat()
        cf.setProperty(QTextFormat.FontPixelSize, max(6, min(300, n)))
        self._merge(cf)

    def _toggle(self, what: str) -> None:
        items = [i for i in self._selected() if isinstance(i, TextBox)]
        if not items:
            return
        cur = self._text_cursor_for(items[0]).charFormat()
        cf = QTextCharFormat()
        if what == "bold":
            cf.setFontWeight(QFont.Normal if cur.fontWeight() >= QFont.Bold else QFont.Bold)
        elif what == "italic":
            cf.setFontItalic(not cur.fontItalic())
        else:
            cf.setFontUnderline(not cur.fontUnderline())
        self._merge(cf)

    def _align(self, al: str) -> None:
        flag = {"left": Qt.AlignLeft, "center": Qt.AlignHCenter, "right": Qt.AlignRight}[al]
        changed = False
        for it in self._selected():
            if isinstance(it, TextBox):
                c = QTextCursor(it.document())
                c.select(QTextCursor.Document)
                bf = QTextBlockFormat()
                bf.setAlignment(flag)
                c.mergeBlockFormat(bf)
                changed = True
        if changed:
            self.commit()

    def pick_text_color(self) -> None:
        c = QColorDialog.getColor(QColor("#ffffff"), self, "Text colour")
        if c.isValid():
            cf = QTextCharFormat()
            cf.setForeground(c)
            self._merge(cf)

    def pick_fill(self) -> None:
        sel = self._selected()
        if not sel:
            return
        c = QColorDialog.getColor(QColor("#2e9bff"), self, "Fill colour")
        if not c.isValid():
            return
        for it in sel:
            if isinstance(it, (TextBox, ShapeBox)):
                it.data["fill" if not (isinstance(it, ShapeBox) and it.data["shape"] in ("line", "arrow")) else "line"] = c.name()
                it.update()
        self.commit()

    def _sel_changed(self) -> None:
        for it in self._selected():
            if isinstance(it, TextBox):
                sz = self._text_cursor_for(it).charFormat().intProperty(QTextFormat.FontPixelSize)
                if sz:
                    self.size_box.setCurrentText(str(sz))
                break

    def keyPressEvent(self, ev):                                         # noqa: N802
        if ev.key() in (Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down) and self._selected() and not any(getattr(i, "_editing", False) for i in self._selected()):
            step = 10 if ev.modifiers() & Qt.ShiftModifier else 2
            dx = {Qt.Key_Left: -step, Qt.Key_Right: step}.get(ev.key(), 0)
            dy = {Qt.Key_Up: -step, Qt.Key_Down: step}.get(ev.key(), 0)
            for i in self._selected():
                i.moveBy(dx, dy)
            self.commit()
            return
        super().keyPressEvent(ev)

    # -- history -------------------------------------------------------------------------------------------------
    def _push(self, merge: bool = False) -> None:
        snap = sm.dumps({"deck": self.deck, "cur": self.cur})
        if merge and self._pos >= 0 and self._pos == len(self._hist) - 1:
            self._hist[self._pos] = snap                       # typing in the notes should not create a step per key
            return
        del self._hist[self._pos + 1:]
        self._hist.append(snap)
        self._pos = len(self._hist) - 1
        if len(self._hist) > 100:
            self._hist.pop(0)
            self._pos -= 1
            self._clean -= 1

    def commit(self, sync: bool = True) -> None:
        if self._loading:
            return
        if sync:
            self._sync()
        self._push()
        self._refresh_thumb()
        self.changed.emit()

    def _restore(self) -> None:
        d = sm.loads(self._hist[self._pos])
        self.deck, cur = d["deck"], d["cur"]
        self._rebuild(cur)
        self.changed.emit()

    def undo(self) -> None:
        if self._pos > 0:
            self._pos -= 1
            self._restore()

    def redo(self) -> None:
        if self._pos < len(self._hist) - 1:
            self._pos += 1
            self._restore()

    # -- show / files -------------------------------------------------------------------------------------------
    def present(self) -> None:
        self._sync()
        self._pw = PresentWindow(self.deck, self.cur)
        self._pw.showFullScreen()
        self._pw.setFocus()

    @property
    def modified(self) -> bool:
        return self._pos != self._clean

    def mark_modified(self) -> None:
        self._clean = -999
        self.changed.emit()

    def stats_text(self) -> str:
        words = sum(len(r["text"].split()) for s in self.deck["slides"] for it in s["items"] if it["type"] == "text" for p in it["paras"] for r in p["runs"])
        return f"Slide {self.cur + 1} of {len(self.deck['slides'])}   ·   {words:,} words"

    def open_file(self, path: str) -> None:
        self.deck = pptx_io.load_pptx(path)
        self._hist, self._pos = [], -1
        self._rebuild(0)
        self._push()
        self._clean = self._pos
        self.path = Path(path)

    def snapshot(self, path: str) -> None:
        self._sync()
        pptx_io.save_pptx(self.deck, path)

    def save_file(self, path: str) -> None:
        self.snapshot(path)
        self._clean = self._pos
        self.path = Path(path)
        self.changed.emit()

    def export_pdf(self, path: str) -> None:
        w = QPdfWriter(path)
        w.setPageSize(QPageSize(QSizeF(254, 142.9), QPageSize.Millimeter))
        w.setPageMargins(__import__("PySide6.QtCore", fromlist=["QMarginsF"]).QMarginsF(0, 0, 0, 0))
        self._paint_pages(w)

    def print_to(self, printer) -> None:
        self._paint_pages(printer)

    def _paint_pages(self, device) -> None:
        self._sync()
        p = QPainter(device)
        for i in range(len(self.deck["slides"])):
            if i:
                device.newPage()
            rect = QRectF(0, 0, p.device().width(), p.device().height())
            img = render_slide(self.deck, i, max(int(rect.width()), 400))
            h = rect.width() * sm.H / sm.W
            p.drawImage(QRectF(0, (rect.height() - h) / 2, rect.width(), h), img)
        p.end()
