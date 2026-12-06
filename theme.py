"""Light / dark look (same palette family as DocuCraft)."""
from __future__ import annotations

from PySide6.QtWidgets import QApplication

PAL = {
    "light": dict(bg="#f3f5f9", panel="#ffffff", border="#d9dee8", text="#1c2433", muted="#667085", accent="#2f6df6",
                  hover="#e6ebf5", sel="#dbe7ff", canvas="#dfe4ec"),
    "dark": dict(bg="#14181f", panel="#1b212b", border="#2e3846", text="#e6eaf2", muted="#98a2b3", accent="#5b8cff",
                 hover="#2a3342", sel="#26396b", canvas="#0f1319"),
}
_mode = "light"


def is_dark() -> bool:
    return _mode == "dark"


def apply(app: QApplication, mode: str) -> None:
    global _mode
    _mode = mode if mode in PAL else "light"
    p = PAL[_mode]
    app.setStyle("Fusion")
    app.setStyleSheet(f"""
    QMainWindow, QDialog, QWidget {{ background:{p['bg']}; color:{p['text']}; }}
    QToolBar {{ background:{p['panel']}; border:0; border-bottom:1px solid {p['border']}; spacing:4px; padding:3px; }}
    QToolButton {{ padding:4px 9px; border-radius:6px; }}
    QToolButton:hover {{ background:{p['hover']}; }}
    QToolButton:checked {{ background:{p['sel']}; }}
    QLineEdit, QComboBox, QSpinBox, QFontComboBox {{ background:{p['panel']}; border:1px solid {p['border']}; border-radius:6px; padding:3px 6px; }}
    QTableView {{ background:{p['panel']}; gridline-color:{p['border']}; selection-background-color:{p['sel']}; selection-color:{p['text']}; }}
    QHeaderView::section {{ background:{p['bg']}; color:{p['muted']}; border:0; border-right:1px solid {p['border']}; border-bottom:1px solid {p['border']}; padding:3px; }}
    QTabWidget::pane {{ border:0; }}
    QTabBar::tab {{ background:{p['bg']}; padding:7px 16px; border:0; border-bottom:2px solid transparent; }}
    QTabBar::tab:selected {{ background:{p['panel']}; border-bottom:2px solid {p['accent']}; }}
    QMenuBar, QMenu, QStatusBar {{ background:{p['panel']}; }}
    QMenu::item:selected, QMenuBar::item:selected {{ background:{p['sel']}; }}
    QPushButton {{ background:{p['panel']}; border:1px solid {p['border']}; border-radius:6px; padding:5px 14px; }}
    QPushButton:hover {{ background:{p['hover']}; }}
    QScrollArea {{ background:{p['canvas']}; border:0; }}
    """)
