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
