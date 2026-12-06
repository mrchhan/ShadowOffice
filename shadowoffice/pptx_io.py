"""Read and write .pptx (python-pptx): text boxes with formatted runs, pictures, simple shapes and lines, backgrounds, notes."""
from __future__ import annotations

import base64
import io

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Pt

from .slides_model import H, THEMES, W, new_deck, resolve

PX = 12700                                           # EMU per slide pixel (960 px = 13.333 in)
ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}
BACK = {PP_ALIGN.CENTER: "center", PP_ALIGN.RIGHT: "right", PP_ALIGN.JUSTIFY: "justify"}


def _rgb(hexcolor: str) -> RGBColor:
    h = hexcolor.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def save_pptx(deck: dict, path: str) -> None:
    theme = THEMES.get(deck["theme"], THEMES["Shadow dark"])
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(W * PX), Emu(H * PX)
    blank = prs.slide_layouts[6]
    for s in deck["slides"]:
        slide = prs.slides.add_slide(blank)
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = _rgb(s.get("bg") or theme["bg"])
        for it in s["items"]:
            x, y, w, h = (Emu(int(it[k] * PX)) for k in ("x", "y", "w", "h"))
            if it["type"] == "text":
                tb = slide.shapes.add_textbox(x, y, w, h)
                tf = tb.text_frame
                tf.word_wrap = True
                if it.get("fill"):
                    tb.fill.solid()
                    tb.fill.fore_color.rgb = _rgb(resolve(theme, it["fill"]))
                for i, p in enumerate(it["paras"]):
                    para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    para.alignment = ALIGN.get(p.get("align", "left"), PP_ALIGN.LEFT)
                    for r in p["runs"]:
                        run = para.add_run()
                        run.text = r["text"]
                        run.font.size = Pt(r["size"])
                        run.font.bold, run.font.italic, run.font.underline = r["bold"], r["italic"], r["underline"]
                        run.font.color.rgb = _rgb(resolve(theme, r.get("color", ""), it.get("role", "body")))
            elif it["type"] == "image":
                slide.shapes.add_picture(io.BytesIO(base64.b64decode(it["png"])), x, y, w, h)
            elif it["type"] == "shape":
                col = resolve(theme, it.get("fill", ""), "body") if it.get("fill") else ""
                lcol = resolve(theme, it.get("line", ""), "body") if it.get("line") else ""
                if it["shape"] in ("line", "arrow"):
                    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x, y, Emu(x + w), Emu(y + h))
                    c.line.color.rgb = _rgb(lcol or col or theme["text"])
                    c.line.width = Pt(it.get("lw", 2))
                else:
                    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL if it["shape"] == "ellipse" else MSO_SHAPE.RECTANGLE, x, y, w, h)
                    if col:
                        sh.fill.solid()
                        sh.fill.fore_color.rgb = _rgb(col)
                    else:
                        sh.fill.background()
                    if lcol:
                        sh.line.color.rgb = _rgb(lcol)
                        sh.line.width = Pt(it.get("lw", 2))
                    else:
                        sh.line.fill.background()
        if s.get("notes"):
            slide.notes_slide.notes_text_frame.text = s["notes"]
    prs.save(path)


def load_pptx(path: str) -> dict:
    prs = Presentation(path)
    sx, sy = W / (prs.slide_width or W * PX), H / (prs.slide_height or H * PX)
    deck = {"theme": "Clean light", "slides": []}
    for sl in prs.slides:
        bg = ""
        try:
            if sl.background.fill.type == 1:
                bg = "#" + str(sl.background.fill.fore_color.rgb)
        except Exception:
            pass
        items = []
        for sh in sl.shapes:
            try:
                x, y, w, h = sh.left * sx, sh.top * sy, sh.width * sx, sh.height * sy
            except TypeError:
                continue
            base = {"x": round(x), "y": round(y), "w": round(w), "h": round(h)}
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                items.append({"type": "image", **base, "png": base64.b64encode(_png(sh.image.blob)).decode()})
            elif sh.shape_type == MSO_SHAPE_TYPE.LINE or sh.__class__.__name__ == "Connector":
                items.append({"type": "shape", "shape": "line", **base, "fill": "", "line": "#808080", "lw": 2})
            elif sh.has_text_frame and sh.text_frame.text.strip():
                paras = []
                for p in sh.text_frame.paragraphs:
                    runs = []
                    for r in p.runs:
                        col = ""
                        try:
                            if r.font.color and r.font.color.type is not None:
                                col = "#" + str(r.font.color.rgb)
                        except Exception:
                            pass
                        runs.append({"text": r.text, "size": int(r.font.size.pt) if r.font.size else 18, "bold": bool(r.font.bold),
                                     "italic": bool(r.font.italic), "underline": bool(r.font.underline), "color": col or "#222222"})
                    paras.append({"align": BACK.get(p.alignment, "left"), "runs": runs or [{"text": "", "size": 18, "bold": False, "italic": False, "underline": False, "color": ""}]})
                items.append({"type": "text", **base, "paras": paras, "role": "body", "fill": "", "ph": False})
            elif sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                fill = ""
                try:
                    if sh.fill.type == 1:
                        fill = "#" + str(sh.fill.fore_color.rgb)
                except Exception:
                    pass
                kind = "ellipse" if "OVAL" in str(sh.auto_shape_type) else "rect"
                items.append({"type": "shape", "shape": kind, **base, "fill": fill, "line": "", "lw": 2})
        notes = ""
        try:
            if sl.has_notes_slide:
                notes = sl.notes_slide.notes_text_frame.text
        except Exception:
            pass
        deck["slides"].append({"layout": "Blank", "bg": bg or "#ffffff", "notes": notes, "items": items})
    if not deck["slides"]:
        return new_deck()
    return deck


def _png(blob: bytes) -> bytes:
    """Pictures in pptx may be jpeg / emf: convert to PNG so the scene can always show them."""
    from PySide6.QtCore import QBuffer, QByteArray, QIODevice
    from PySide6.QtGui import QImage
    img = QImage.fromData(blob)
    if img.isNull():
        return blob
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.WriteOnly)
    img.save(buf, "PNG")
    return bytes(ba)
