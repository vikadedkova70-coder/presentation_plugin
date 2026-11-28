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

READ_CHUNK = 1024 * 1024


class ContentTooLargeError(Exception):
    """Распакованное содержимое больше лимита (защита от zip-бомбы)."""


def is_volatile(name: str) -> bool:
    return name.startswith(VOLATILE_PREFIXES) or name in VOLATILE_NAMES


def part_digests(path: Path, max_uncompressed: int) -> dict[str, str]:
    """{имя части: sha256 распакованных данных} для всех НЕ служебных частей."""
    result: dict[str, str] = {}
    total = 0
    with zipfile.ZipFile(path) as z:
        for info in z.infolist():
            if info.is_dir() or is_volatile(info.filename):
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


def content_fingerprint(path: Path, max_uncompressed: int) -> str:
    """Отпечаток содержимого презентации (не зависит от метаданных ZIP и docProps)."""
    digests = part_digests(path, max_uncompressed)
    h = hashlib.sha256()
    for name in sorted(digests):
        h.update(name.encode("utf-8"))
        h.update(b"\0")
        h.update(digests[name].encode("ascii"))
        h.update(b"\n")
    return h.hexdigest()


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
