"""Защита от дубликатов.

Почему не хватает обычного SHA-256 всего файла: PowerPoint при каждом чтении
(Office.js getFileAsync) собирает .pptx заново. Меняются служебные части
(docProps/*: дата изменения, ревизия, миниатюра), время записей в ZIP-архиве,
порядок записей и степень сжатия. Сам контент слайдов при этом тот же,
но байты файла разные -> SHA-256 разный -> дубликат не находился.

Здесь считается «отпечаток содержимого»: хэш по именам и РАСПАКОВАННЫМ данным
частей архива, без служебных и без метаданных ZIP.
"""
import asyncio
import hashlib
import zipfile
from contextlib import asynccontextmanager
from pathlib import Path
from typing import AsyncIterator

VOLATILE_PREFIXES = ("docProps/",)
VOLATILE_NAMES = frozenset({"ppt/revisionInfo.xml"})
VIEW_PARTS = frozenset({"ppt/viewProps.xml", "ppt/_rels/viewProps.xml.rels"})

READ_CHUNK = 1024 * 1024


class ContentTooLargeError(Exception):
    """Распакованное содержимое больше лимита (защита от zip-бомбы)."""


def is_volatile(name: str) -> bool:
    return name.startswith(VOLATILE_PREFIXES) or name in VOLATILE_NAMES or name in VIEW_PARTS


def part_digests(path: Path, max_uncompressed: int, *, include_view: bool = False) -> dict[str, str]:
    """{имя части: sha256 распакованных данных} для всех НЕ служебных частей."""
    result: dict[str, str] = {}
    total = 0
    with zipfile.ZipFile(path) as z:
        for info in z.infolist():
            if info.is_dir() or (is_volatile(info.filename) and not (include_view and info.filename in VIEW_PARTS)):
                continue
            h = hashlib.sha256()
            with z.open(info) as f:
                while chunk := f.read(READ_CHUNK):
                    total += len(chunk)
                    if total > max_uncompressed:
                        raise ContentTooLargeError
                    h.update(chunk)
            result[info.filename] = h.hexdigest()
    return result


def _fingerprint(digests: dict[str, str]) -> str:
    h = hashlib.sha256()
    for name in sorted(digests):
        h.update(name.encode("utf-8"))
        h.update(b"\0")
        h.update(digests[name].encode("ascii"))
        h.update(b"\n")
    return h.hexdigest()


def content_fingerprint(path: Path, max_uncompressed: int) -> str:
    return _fingerprint(part_digests(path, max_uncompressed))


def content_fingerprints(path: Path, max_uncompressed: int) -> tuple[str, str]:
    """Текущий и прежний отпечатки за одно чтение ZIP."""
    digests = part_digests(path, max_uncompressed, include_view=True)
    normalized = {name: digest for name, digest in digests.items() if name not in VIEW_PARTS}
    return _fingerprint(normalized), _fingerprint(digests)


class KeyedLock:
    """Блокировка по ключу: два одновременных запроса с одним файлом идут по очереди,
    поэтому второй увидит запись первого и получит 409 (а не загрузит файл дважды)."""

    def __init__(self) -> None:
        self._locks: dict[str, asyncio.Lock] = {}
        self._users: dict[str, int] = {}

    @asynccontextmanager
    async def hold(self, key: str) -> AsyncIterator[None]:
        lock = self._locks.setdefault(key, asyncio.Lock())
        self._users[key] = self._users.get(key, 0) + 1
        try:
            async with lock:
                yield
        finally:
            self._users[key] -= 1
            if self._users[key] == 0:
                self._users.pop(key, None)
                self._locks.pop(key, None)
