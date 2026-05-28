from __future__ import annotations

from functools import lru_cache
from pathlib import Path


FONT_DIRS = (
    Path("/System/Library/Fonts"),
    Path("/System/Library/Fonts/Supplemental"),
    Path("/Library/Fonts"),
    Path.home() / "Library" / "Fonts",
)

PREFERRED_CHINESE_FONTS = (
    "PingFang.ttc",
    "PingFang SC.ttf",
    "Hiragino Sans GB.ttc",
    "STHeiti Light.ttc",
    "STHeiti Medium.ttc",
    "Songti.ttc",
    "Arial Unicode.ttf",
    "Arial Unicode MS.ttf",
)

LATIN_FALLBACKS = (
    "Arial.ttf",
    "Helvetica.ttc",
    "Times New Roman.ttf",
)


@lru_cache(maxsize=1)
def find_default_font() -> Path | None:
    for file_name in (*PREFERRED_CHINESE_FONTS, *LATIN_FALLBACKS):
        path = _find_font_by_name(file_name)
        if path:
            return path

    for font_dir in FONT_DIRS:
        if not font_dir.exists():
            continue
        for suffix in ("*.ttf", "*.ttc", "*.otf"):
            try:
                first_match = next(font_dir.rglob(suffix))
            except StopIteration:
                continue
            return first_match
    return None


def _find_font_by_name(file_name: str) -> Path | None:
    for font_dir in FONT_DIRS:
        candidate = font_dir / file_name
        if candidate.exists():
            return candidate
    return None
