import os
import sys
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pytest
from PySide6.QtWidgets import QApplication


@pytest.fixture(scope="session")
def app():
    a = QApplication.instance() or QApplication([])
    from shadowoffice import theme
    theme.apply(a, "light")
    return a


@pytest.fixture(autouse=True)
def no_modal_dialogs(monkeypatch):
    """A modal box in a test would hang it forever: make any unexpected one fail loudly instead."""
    from PySide6.QtWidgets import QMessageBox

    def boom(*a, **k):
        raise AssertionError(f"unexpected modal dialog: {a[1:3] if len(a) > 2 else a}")
    for name in ("information", "warning", "question", "critical"):
        monkeypatch.setattr(QMessageBox, name, staticmethod(boom))


@pytest.fixture(autouse=True)
def clean_clipboard():
    """Qt's offscreen platform crashes at interpreter exit if the clipboard still owns data (a test-environment quirk)."""
    yield
    from PySide6.QtGui import QGuiApplication
    if QGuiApplication.instance() is not None:
        QGuiApplication.clipboard().clear()
