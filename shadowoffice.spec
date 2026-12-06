# PyInstaller spec - build with:  python scripts/build_windows.py
from pathlib import Path

ROOT = Path(SPECPATH)
a = Analysis(
    ["main.py"],
    pathex=[str(ROOT)],
    datas=[(str(ROOT / "assets"), "assets")] + __import__("PyInstaller.utils.hooks", fromlist=["x"]).collect_data_files("spellchecker"),
    hiddenimports=["docx", "openpyxl", "et_xmlfile", "pptx", "spellchecker", "striprtf", "fitz"],
    excludes=["tkinter", "matplotlib", "IPython", "pytest", "PIL", "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets",
              "PySide6.Qt3DCore", "PySide6.QtQuick", "PySide6.QtQml", "PySide6.QtMultimedia"],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name="ShadowOffice", console=False,
          icon=str(ROOT / "assets" / "icons" / "shadowoffice.ico"), upx=False)
coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name="ShadowOffice")
