"""ShadowOffice entry point."""
from __future__ import annotations

import sys

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication


def main() -> int:
    from shadowoffice import branding, theme
    from shadowoffice.main_window import MainWindow, window_icon
    branding.verify()
    app = QApplication(sys.argv)
    if "--selftest" in sys.argv:
        from shadowoffice import selftest
        out = sys.argv[sys.argv.index("--selftest-out") + 1] if "--selftest-out" in sys.argv else None
        return selftest.run(out)
    app.setApplicationName("ShadowOffice")
    app.setOrganizationName("ShadowCreativeStudio")
    app.setWindowIcon(window_icon())
    theme.apply(app, str(QSettings("ShadowCreativeStudio", "ShadowOffice").value("theme", "light")))
    win = MainWindow()
    for p in sys.argv[1:]:
        win.open_path(p)
    win.show()
    win.offer_recovery()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
