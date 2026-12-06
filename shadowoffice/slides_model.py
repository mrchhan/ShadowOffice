"""Presentation data (plain dicts so it can be copied, saved for undo and written to .pptx) and the built-in layouts / themes."""
from __future__ import annotations

import copy
import json

W, H = 960, 540

THEMES = {
    "Shadow dark": {"bg": "#14171f", "title": "#ffffff", "text": "#e6eaf2", "accent": "#2e9bff"},
    "Clean light": {"bg": "#ffffff", "title": "#1c2433", "text": "#2b3445", "accent": "#2563eb"},
    "Ocean": {"bg": "#0b3c5d", "title": "#ffffff", "text": "#d9eaf5", "accent": "#f2a900"},
    "Sunset": {"bg": "#fff4e6", "title": "#7a2e0e", "text": "#4a2c1a", "accent": "#e8590c"},
    "Forest": {"bg": "#12372a", "title": "#fbfada", "text": "#e3ecd3", "accent": "#adbc9f"},
}


def text_item(x, y, w, h, text="", size=24, role="body", bold=False, align="left", ph=False, fill=""):
    paras = [{"align": align, "runs": [{"text": t, "size": size, "bold": bold, "italic": False, "underline": False, "color": ""}]}
             for t in (text.split("\n") if text else [""])]
    return {"type": "text", "x": x, "y": y, "w": w, "h": h, "paras": paras, "role": role, "fill": fill, "ph": ph}


def shape_item(shape, x, y, w, h, fill="", line="", lw=2):
    return {"type": "shape", "shape": shape, "x": x, "y": y, "w": w, "h": h, "fill": fill, "line": line, "lw": lw}


LAYOUTS = {
    "Title slide": lambda: [text_item(80, 170, 800, 110, "Presentation title", 54, "title", True, "center", True),
                            text_item(120, 300, 720, 70, "Subtitle", 26, "body", False, "center", True)],
    "Title and content": lambda: [text_item(60, 30, 840, 80, "Slide title", 40, "title", True, "left", True),
                                  text_item(60, 130, 840, 360, "• First point\n• Second point\n• Third point", 28, "body", False, "left", True)],
    "Two columns": lambda: [text_item(60, 30, 840, 80, "Slide title", 40, "title", True, "left", True),
                            text_item(60, 130, 410, 360, "• Left column", 26, "body", False, "left", True),
                            text_item(490, 130, 410, 360, "• Right column", 26, "body", False, "left", True)],
    "Section header": lambda: [text_item(80, 200, 800, 110, "Section title", 48, "title", True, "left", True),
                               shape_item("rect", 80, 320, 160, 6, fill="accent")],
    "Title only": lambda: [text_item(60, 30, 840, 80, "Slide title", 40, "title", True, "left", True)],
    "Blank": lambda: [],
}


def new_slide(layout: str = "Title and content") -> dict:
    return {"layout": layout, "bg": "", "notes": "", "items": LAYOUTS[layout]()}


def new_deck() -> dict:
    return {"theme": "Shadow dark", "slides": [new_slide("Title slide")]}


def resolve(theme: dict, color: str, role: str = "body") -> str:
    """'' -> the theme's colour for that role; 'accent' -> the theme accent; otherwise the colour itself."""
    if color == "accent":
        return theme["accent"]
    if color:
        return color
    return theme["title"] if role == "title" else theme["text"]


def dumps(deck: dict) -> str:
    return json.dumps(deck, separators=(",", ":"))


def loads(s: str) -> dict:
    return json.loads(s)


def clone(obj):
    return copy.deepcopy(obj)
