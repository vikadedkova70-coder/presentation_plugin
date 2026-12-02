import re
from unicodedata import normalize


MAX_DRIVE_STEM = 150


def _safe_stem(title: str) -> str:
    title = normalize("NFC", title)
    return re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", title).strip()[:MAX_DRIVE_STEM] or "presentation"


def drive_filename(title: str) -> str:
    return f"{_safe_stem(title)}.pptx"


def title_key(title: str) -> str:
    return " ".join(_safe_stem(title).split()).casefold()


def title_from_filename(filename: str) -> str:
    return filename[:-5] if filename.lower().endswith(".pptx") else filename


def version_title(title: str, number: int) -> str:
    suffix = f" (версия {number})"
    return _safe_stem(title)[:MAX_DRIVE_STEM - len(suffix)].rstrip() + suffix
