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
import re
import zipfile
from contextlib import asynccontextmanager
from pathlib import Path
from typing import AsyncIterator
from xml.etree import ElementTree as ET

VOLATILE_PREFIXES = ("docProps/",)
VOLATILE_NAMES = frozenset({"ppt/revisionInfo.xml"})
VIEW_PARTS = frozenset({"ppt/viewProps.xml", "ppt/_rels/viewProps.xml.rels"})
FINGERPRINT_VERSION = 6
NORMALIZED_XML_PART = re.compile(
    r"ppt/(?:(?:presentation|presProps)|(?:slides/slide|slideLayouts/slideLayout|slideMasters/slideMaster|"
    r"notesSlides/notesSlide|notesMasters/notesMaster|handoutMasters/handoutMaster|"
    r"webextensions/webextension)[0-9]+)\.xml\Z"
)
PRESENTATION = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WEB_EXTENSION = "{http://schemas.microsoft.com/office/webextensions/webextension/2010/11}"
WEB_EXTENSION_CONTENT = {WEB_EXTENSION + "bindings", WEB_EXTENSION + "snapshot", DRAWING + "extLst"}
POWERPOINT_2010 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
SLIDE_GUIDE_LIST = "{http://schemas.microsoft.com/office/powerpoint/2012/main}sldGuideLst"
SHAPE_CREATION_ID = "{http://schemas.microsoft.com/office/drawing/2014/main}creationId"
SLIDE_EDITOR_IDS = {POWERPOINT_2010 + "creationId", POWERPOINT_2010 + "modId"}
DRAWING_ROOTS = {PRESENTATION + name for name in (
    "sld", "sldLayout", "sldMaster", "notes", "notesMaster", "handoutMaster",
)}
EXTENSIONS = {PRESENTATION + "ext", DRAWING + "ext"}
EXTENSION_LISTS = {PRESENTATION + "extLst", DRAWING + "extLst"}
BUILTIN_FIELD = re.compile(r"(?:slidenum|datetime(?:[1-9]|1[0-3]|FigureOut)?)\Z", re.IGNORECASE)
PROOFING_ATTRIBUTES = {"dirty", "err", "smtClean"}
LANGUAGE_ATTRIBUTES = {"lang", "altLang"}

READ_CHUNK = 1024 * 1024

# PowerPoint may write these default show settings explicitly or omit the block.
DEFAULT_SHOW_PROPERTIES = ET.fromstring(f"""
<p:showPr xmlns:p="{PRESENTATION[1:-1]}" xmlns:a="{DRAWING[1:-1]}"
          xmlns:p14="{POWERPOINT_2010[1:-1]}" showNarration="1">
  <p:present/><p:sldAll/><p:penClr><a:prstClr val="red"/></p:penClr>
  <p:extLst>
    <p:ext uri="{{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}}">
      <p14:laserClr><a:srgbClr val="FF0000"/></p14:laserClr>
    </p:ext>
    <p:ext uri="{{2FDB2607-1784-4EEB-B798-7EB5836EED8A}}">
      <p14:showMediaCtrls val="1"/>
    </p:ext>
  </p:extLst>
</p:showPr>
""")


class ContentTooLargeError(Exception):
    """Распакованное содержимое больше лимита (защита от zip-бомбы)."""


def is_volatile(name: str) -> bool:
    return name.startswith(VOLATILE_PREFIXES) or name in VOLATILE_NAMES or name in VIEW_PARTS


class _DrawingTreeBuilder(ET.TreeBuilder):
    def doctype(self, name, pubid, system):
        raise ET.ParseError("DTD is not supported in presentation XML")


def _remove_editor_ids(root: ET.Element, *, preserve_shape_ids: bool) -> None:
    parents = {child: parent for parent in root.iter() for child in parent}
    shape_references = {
        value.casefold()
        for element in root.iter()
        if element.tag != SHAPE_CREATION_ID
        for value in element.attrib.values()
        if value.startswith("{")
    }
    for element, extension in parents.items():
        if extension.tag not in EXTENSIONS or len(element) or (element.text or "").strip():
            continue
        ignorable_shape_id = (
            element.tag == SHAPE_CREATION_ID and not preserve_shape_ids
            and element.get("id", "").casefold() not in shape_references
        )
        if element.tag not in SLIDE_EDITOR_IDS and not ignorable_shape_id:
            continue
        extension.remove(element)
        if len(extension) == 0 and set(extension.attrib) <= {"uri"} and not (extension.text or "").strip():
            extension_list = parents.get(extension)
            if extension_list is not None and extension_list.tag in EXTENSION_LISTS:
                extension_list.remove(extension)
                if len(extension_list) == 0 and not extension_list.attrib and not (extension_list.text or "").strip():
                    parents[extension_list].remove(extension_list)


def _xml_signature(element: ET.Element) -> tuple:
    return (element.tag, element.attrib, (element.text or "").strip(),
            tuple((_xml_signature(child), (child.tail or "").strip()) for child in element))


def _remove_empty_guides(root: ET.Element) -> None:
    ext_list = root.find(PRESENTATION + "extLst")
    if ext_list is None:
        return
    for extension in list(ext_list):
        if (extension.tag == PRESENTATION + "ext" and len(extension) == 1
                and extension.attrib == {"uri": "{EFAFB233-063F-42B5-8137-9DF3F51BA10A}"}
                and _xml_signature(extension[0]) == (SLIDE_GUIDE_LIST, {}, "", ())
                and not (extension.text or "").strip() and not (extension[0].tail or "").strip()
                and not (extension.tail or "").strip()):
            ext_list.remove(extension)
    if not len(ext_list) and not ext_list.attrib and not (ext_list.text or "").strip():
        root.remove(ext_list)


def _normalize_layout_dates(root: ET.Element) -> None:
    if root.tag not in {PRESENTATION + "sldLayout", PRESENTATION + "sldMaster"}:
        return
    placeholder_path = (
        f"{PRESENTATION}nvSpPr/{PRESENTATION}nvPr/{PRESENTATION}ph[@type='dt']"
    )
    for shape in root.iter(PRESENTATION + "sp"):
        if shape.find(placeholder_path) is None:
            continue
        body = shape.find(PRESENTATION + "txBody")
        if body is None:
            continue
        for field in body.iter(DRAWING + "fld"):
            field_type = field.get("type", "").lower()
            if field_type.startswith("datetime") and BUILTIN_FIELD.fullmatch(field_type):
                # This value is regenerated by Office. Keep the field type and its formatting.
                for text in field.findall(DRAWING + "t"):
                    text.text = None


def _normalize_xml_part(data: bytes, *, preserve_shape_ids: bool) -> bytes:
    try:
        root = ET.fromstring(data, parser=ET.XMLParser(target=_DrawingTreeBuilder()))
    except (ET.ParseError, LookupError):
        return data
    if root.tag == WEB_EXTENSION + "webextension":
        # A task pane's instance ID is document-specific. The add-in reference and settings still count.
        if any(
            len(child) or child.attrib or (child.text or "").strip()
            for child in root if child.tag in WEB_EXTENSION_CONTENT
        ):
            return data
        root.attrib.pop("id", None)
        return ET.tostring(root, encoding="utf-8")
    if root.tag == PRESENTATION + "presentation":
        _remove_empty_guides(root)
        return ET.tostring(root, encoding="utf-8")
    if root.tag == PRESENTATION + "presentationPr":
        show = root.find(PRESENTATION + "showPr")
        if show is not None and _xml_signature(show) == _xml_signature(DEFAULT_SHOW_PROPERTIES):
            root.remove(show)
        return ET.tostring(root, encoding="utf-8")
    if root.tag not in DRAWING_ROOTS:
        return data

    _remove_editor_ids(root, preserve_shape_ids=preserve_shape_ids)
    _normalize_layout_dates(root)
    for field in root.iter(DRAWING + "fld"):
        if BUILTIN_FIELD.fullmatch(field.get("type", "")):
            field.attrib.pop("id", None)

    for paragraph in root.iter(DRAWING + "p"):
        for run in paragraph.findall(DRAWING + "r"):
            properties = run.find(DRAWING + "rPr")
            if properties is None:
                continue
            text = (run.findtext(DRAWING + "t") or "").strip()
            ignored = PROOFING_ATTRIBUTES
            if text.isascii() and text.isdecimal():
                ignored = PROOFING_ATTRIBUTES | LANGUAGE_ATTRIBUTES
            for name in ignored:
                properties.attrib.pop(name, None)
            if not properties.attrib and len(properties) == 0:
                run.remove(properties)

        end = paragraph.find(DRAWING + "endParaRPr")
        if end is not None:
            for name in PROOFING_ATTRIBUTES | LANGUAGE_ATTRIBUTES:
                end.attrib.pop(name, None)
            if not end.attrib and len(end) == 0:
                paragraph.remove(end)

    return ET.tostring(root, encoding="utf-8")


def _part_digests(
    path: Path, max_uncompressed: int, *, include_view: bool = False, normalize_xml: bool = False,
) -> tuple[dict[str, str], dict[str, str]]:
    result: dict[str, str] = {}
    adjusted: dict[str, str] = {}
    total = 0
    with zipfile.ZipFile(path) as z:
        # Modern PowerPoint comments can point to shapes in a different part.
        preserve_shape_ids = any(name.lower().startswith("ppt/comments/") for name in z.namelist())
        for info in z.infolist():
            if info.is_dir() or (is_volatile(info.filename) and not (include_view and info.filename in VIEW_PARTS)):
                continue
            h = hashlib.sha256()
            xml = bytearray() if normalize_xml and NORMALIZED_XML_PART.fullmatch(info.filename) else None
            with z.open(info) as f:
                while chunk := f.read(READ_CHUNK):
                    total += len(chunk)
                    if total > max_uncompressed:
                        raise ContentTooLargeError
                    h.update(chunk)
                    if xml is not None:
                        xml.extend(chunk)
            result[info.filename] = h.hexdigest()
            if xml is not None:
                normalized = _normalize_xml_part(bytes(xml), preserve_shape_ids=preserve_shape_ids)
                adjusted[info.filename] = hashlib.sha256(normalized).hexdigest()
    return result, adjusted


def part_digests(path: Path, max_uncompressed: int) -> dict[str, str]:
    """Хэши распакованных частей для диагностики различий."""
    return _part_digests(path, max_uncompressed)[0]


def _fingerprint(digests: dict[str, str]) -> str:
    h = hashlib.sha256()
    for name in sorted(digests):
        h.update(name.encode("utf-8"))
        h.update(b"\0")
        h.update(digests[name].encode("ascii"))
        h.update(b"\n")
    return h.hexdigest()


def content_fingerprint(path: Path, max_uncompressed: int) -> str:
    return content_fingerprints(path, max_uncompressed)[0]


def content_fingerprints(path: Path, max_uncompressed: int) -> tuple[str, str]:
    """Текущий и прежний отпечатки за одно чтение ZIP."""
    digests, adjusted = _part_digests(path, max_uncompressed, include_view=True, normalize_xml=True)
    normalized = {name: digest for name, digest in digests.items() if name not in VIEW_PARTS}
    normalized.update(adjusted)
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
