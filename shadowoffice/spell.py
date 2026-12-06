"""Offline spell checking: red wavy underline on unknown words, suggestions in the right-click menu, a personal dictionary."""
from __future__ import annotations

import re
from pathlib import Path

from PySide6.QtCore import QStandardPaths
from PySide6.QtGui import QColor, QSyntaxHighlighter, QTextCharFormat

LANGUAGES = {"English": "en", "Spanish": "es", "French": "fr", "German": "de", "Italian": "it", "Portuguese": "pt",
             "Dutch": "nl", "Russian": "ru", "Arabic": "ar"}
WORD = re.compile(r"[^\W\d_][^\W\d_']*(?:'[^\W\d_]+)?", re.UNICODE)
_checkers: dict[str, object] = {}


def _dict_file() -> Path:
    base = QStandardPaths.writableLocation(QStandardPaths.AppDataLocation) or str(Path.home() / ".shadowoffice")
    p = Path(base)
    p.mkdir(parents=True, exist_ok=True)
    return p / "personal-dictionary.txt"


def personal_words() -> set[str]:
    try:
        return {w.strip().lower() for w in _dict_file().read_text(encoding="utf-8").splitlines() if w.strip()}
    except OSError:
        return set()


def add_personal(word: str) -> None:
    words = personal_words() | {word.lower()}
    try:
        _dict_file().write_text("\n".join(sorted(words)), encoding="utf-8")
    except OSError:
        pass


def checker(lang: str = "en"):
    if lang not in _checkers:
        from spellchecker import SpellChecker
        _checkers[lang] = SpellChecker(language=lang)
    return _checkers[lang]


class Speller:
    def __init__(self, lang: str = "en") -> None:
        self.lang = lang
        self.extra: set[str] = personal_words()
        self._cache: dict[str, bool] = {}

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self._cache.clear()

    def is_wrong(self, word: str) -> bool:
        if len(word) < 2 or word.isupper() or word.lower() in self.extra:
            return False
        key = word.lower()
        if key not in self._cache:
            self._cache[key] = bool(checker(self.lang).unknown([key.replace("’", "'")]))
        return self._cache[key]

    def suggestions(self, word: str, n: int = 6) -> list[str]:
        c = checker(self.lang)
        cands = c.candidates(word.lower()) or set()
        out = sorted(cands, key=lambda w: (-c.word_usage_frequency(w) if hasattr(c, "word_usage_frequency") else 0, w))[:n]
        if word[:1].isupper():
            out = [w.capitalize() for w in out]
        return out

    def learn(self, word: str) -> None:
        self.extra.add(word.lower())
        self._cache.pop(word.lower(), None)
        add_personal(word)


class SpellHighlighter(QSyntaxHighlighter):
    def __init__(self, document, speller: Speller) -> None:
        super().__init__(document)
        self.speller = speller
        self.on = True
        self.fmt = QTextCharFormat()
        self.fmt.setUnderlineStyle(QTextCharFormat.SpellCheckUnderline)
        self.fmt.setUnderlineColor(QColor("#e11d48"))

    def highlightBlock(self, text: str) -> None:                          # noqa: N802
        if not self.on:
            return
        for m in WORD.finditer(text):
            if "http" in text[max(0, m.start() - 8):m.start()].lower() or "@" in text[max(0, m.start() - 1):m.start()]:
                continue
            if self.speller.is_wrong(m.group()):
                self.setFormat(m.start(), m.end() - m.start(), self.fmt)
