"""Build ShadowOffice for Windows: tests -> PyInstaller -> packaged self-test -> portable zip.


Run this on Windows 10/11. It does not claim the result works until you have tested it on a clean machine.
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def run(cmd: list[str], **kw) -> None:
    print(">", " ".join(map(str, cmd)))
    subprocess.run(cmd, check=True, cwd=ROOT, **kw)


def version() -> str:
    return re.search(r'__version__\s*=\s*"([^"]+)"', (ROOT / "shadowoffice" / "__init__.py").read_text()).group(1)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-tests", action="store_true")
    a = ap.parse_args()
    if not a.skip_tests:
        run([sys.executable, "-m", "pytest", "-q", "tests"])
    shutil.rmtree(ROOT / "build", ignore_errors=True)
    shutil.rmtree(ROOT / "dist" / "ShadowOffice", ignore_errors=True)
    run([sys.executable, "-m", "PyInstaller", "shadowoffice.spec", "--noconfirm", "--clean"])
    exe = ROOT / "dist" / "ShadowOffice" / ("ShadowOffice.exe" if sys.platform.startswith("win") else "ShadowOffice")
    if not exe.exists():
        sys.exit("Build failed: executable not found.")
    report = ROOT / "build" / "selftest.txt"
    report.parent.mkdir(exist_ok=True)
    report.unlink(missing_ok=True)
    env = None if sys.platform.startswith("win") else {**os.environ, "QT_QPA_PLATFORM": "offscreen"}
    # the packaged app runs its real engines (render, redact, merge, PDF->Word, database) and reports PASS/FAIL per check
    rc = subprocess.run([str(exe), "--selftest", "--selftest-out", str(report)], cwd=ROOT, env=env).returncode
    text = report.read_text(encoding="utf-8") if report.exists() else "(no report written)"
    print(text)
    if rc != 0 or "FAIL" in text:
        sys.exit("Packaged self-test FAILED - do not ship this build.")
    print("Packaged self-test passed:", exe)
    # portable download: the whole app folder in one zip (no installer needed; unzip anywhere and run ShadowOffice.exe)
    zip_base = ROOT / "dist" / f"ShadowOffice-{version()}-windows-portable"
    shutil.make_archive(str(zip_base), "zip", ROOT / "dist", "ShadowOffice")
    print("Portable zip written to", f"{zip_base}.zip")


if __name__ == "__main__":
    main()
