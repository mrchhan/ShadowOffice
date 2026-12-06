"""Auto-save and crash recovery: unsaved work is copied to a recovery folder every minute and offered back after a crash."""
from __future__ import annotations

import json
import shutil
import uuid
from pathlib import Path

from PySide6.QtCore import QStandardPaths


def default_dir() -> Path:
    base = QStandardPaths.writableLocation(QStandardPaths.AppDataLocation) or str(Path.home() / ".shadowoffice")
    return Path(base) / "recovery"


class Recovery:
    def __init__(self, folder: Path | None = None) -> None:
        self.folder = Path(folder) if folder is not None else default_dir()

    def _manifest(self) -> list[dict]:
        try:
            return json.loads((self.folder / "manifest.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return []

    def _write(self, items: list[dict]) -> None:
        self.folder.mkdir(parents=True, exist_ok=True)
        (self.folder / "manifest.json").write_text(json.dumps(items), encoding="utf-8")

    def save(self, w) -> bool:
        """Snapshot one modified widget. Returns False if the widget cannot be snapshotted."""
        try:
            self.folder.mkdir(parents=True, exist_ok=True)
            rid = getattr(w, "_recovery_id", None) or uuid.uuid4().hex[:10]
            w._recovery_id = rid
            file = self.folder / f"{rid}{w.recovery_ext}"
            w.snapshot(str(file))
            items = [i for i in self._manifest() if i["id"] != rid]
            items.append({"id": rid, "kind": w.kind, "title": w.path.name if w.path else w.untitled, "file": file.name,
                          "original": str(w.path) if w.path else ""})
            self._write(items)
            return True
        except Exception:                                                  # noqa: BLE001 - auto-save must never disturb the user
            return False

    def discard(self, w) -> None:
        rid = getattr(w, "_recovery_id", None)
        if not rid:
            return
        items = self._manifest()
        for i in items:
            if i["id"] == rid:
                (self.folder / i["file"]).unlink(missing_ok=True)
        self._write([i for i in items if i["id"] != rid])
        w._recovery_id = None

    def pending(self) -> list[dict]:
        return [i for i in self._manifest() if (self.folder / i["file"]).exists()]

    def clear(self) -> None:
        shutil.rmtree(self.folder, ignore_errors=True)
