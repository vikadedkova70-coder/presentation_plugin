import asyncio
import io
import sqlite3
import zipfile

from app import db
from app.dedup import KeyedLock, content_fingerprint


def make_realistic_pptx(
    slide_text="A",
    core="v1",
    date_time=(2026, 1, 1, 0, 0, 0),
    compression=zipfile.ZIP_DEFLATED,
    reverse=False,
):
    parts = [
        ("[Content_Types].xml", "<Types/>"),
        ("ppt/presentation.xml", "<p/>"),
        ("ppt/slides/slide1.xml", f"<s>{slide_text}</s>"),
        ("docProps/core.xml", f"<core>{core}</core>"),
    ]
    if reverse:
        parts.reverse()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as archive:
        for name, data in parts:
            info = zipfile.ZipInfo(name, date_time=date_time)
            info.compress_type = compression
            archive.writestr(info, data)
    return buf.getvalue()


def test_fingerprint_ignores_docprops_and_zip_metadata(tmp_path):
    a, b = tmp_path / "a.pptx", tmp_path / "b.pptx"
    a.write_bytes(make_realistic_pptx("S"))
    b.write_bytes(make_realistic_pptx("S", core="other", date_time=(2030, 1, 1, 1, 1, 2),
                                      compression=zipfile.ZIP_STORED, reverse=True))
    assert a.read_bytes() != b.read_bytes()
    assert content_fingerprint(a, 10**9) == content_fingerprint(b, 10**9)


def test_fingerprint_changes_with_slide_content(tmp_path):
    a, b = tmp_path / "a.pptx", tmp_path / "b.pptx"
    a.write_bytes(make_realistic_pptx("one"))
    b.write_bytes(make_realistic_pptx("two"))
    assert content_fingerprint(a, 10**9) != content_fingerprint(b, 10**9)


def test_fingerprint_ignores_only_default_show_settings_and_empty_guides(tmp_path):
    p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
    p15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
    guides = f"""<p:extLst><p:ext uri="{{EFAFB233-063F-42B5-8137-9DF3F51BA10A}}">
        <p15:sldGuideLst xmlns:p15="{p15}"/></p:ext></p:extLst>"""
    show = """<p:showPr showNarration="1"><p:present/><p:sldAll/>
        <p:penClr><a:prstClr val="red"/></p:penClr>
        <p:extLst><p:ext uri="{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}">
        <p14:laserClr><a:srgbClr val="FF0000"/></p14:laserClr></p:ext>
        <p:ext uri="{2FDB2607-1784-4EEB-B798-7EB5836EED8A}">
        <p14:showMediaCtrls val="1"/></p:ext></p:extLst></p:showPr>"""

    def fingerprint(name, guides_xml="", show_xml="", text="1"):
        path = tmp_path / name
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr("ppt/presentation.xml", f'<p:presentation xmlns:p="{p}">{guides_xml}</p:presentation>')
            archive.writestr("ppt/presProps.xml",
                             f'<p:presentationPr xmlns:p="{p}" xmlns:a="{a}" xmlns:p14="{p14}">'
                             f'{show_xml}</p:presentationPr>')
            archive.writestr("ppt/slides/slide1.xml", f"<s>{text}</s>")
        return content_fingerprint(path, 10**9)

    base = fingerprint("first.pptx")
    assert fingerprint("reopened.pptx", guides, show) == base
    assert fingerprint("changed-text.pptx", guides, show, "2") != base
    assert fingerprint("changed-show.pptx", guides, show.replace('val="red"', 'val="blue"')) != base
    nonempty_guides = guides.replace('/></p:ext>', '><p15:guide pos="100"/></p15:sldGuideLst></p:ext>')
    assert fingerprint("changed-guides.pptx", nonempty_guides, show) != base


def test_fingerprint_ignores_only_cached_automatic_dates_in_masters_and_layouts(tmp_path):
    p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"

    def fingerprint(name, date, *, fixed="02.12.2026", number="1", date_format="datetimeFigureOut"):
        path = tmp_path / name
        shape = f"""<p:sp><p:nvSpPr><p:nvPr><p:ph type="dt"/></p:nvPr></p:nvSpPr>
            <p:txBody><a:p><a:fld id="date-field" type="{date_format}"><a:rPr lang="ru-RU"/>
            <a:t>{date}</a:t></a:fld><a:r><a:t>{fixed}</a:t></a:r></a:p></p:txBody></p:sp>"""
        with zipfile.ZipFile(path, "w") as archive:
            for kind, directory in (("sldMaster", "slideMasters"), ("sldLayout", "slideLayouts")):
                root = kind.replace("sld", "slide")
                archive.writestr(
                    f"ppt/{directory}/{root}1.xml",
                    f'<p:{kind} xmlns:p="{p}" xmlns:a="{a}">{shape}</p:{kind}>',
                )
            archive.writestr("ppt/slides/slide1.xml", f"<s>{number}</s>")
        return content_fingerprint(path, 10**9)

    original = fingerprint("first.pptx", "02.12.2026")
    assert fingerprint("later.pptx", "05.12.2026") == original
    assert fingerprint("edited-text.pptx", "05.12.2026", fixed="05.12.2026") != original
    assert fingerprint("edited-number.pptx", "05.12.2026", number="2") != original
    assert fingerprint("edited-format.pptx", "05.12.2026", date_format="datetime2") != original


def test_keyed_lock_serializes_and_cleans_up():
    lock = KeyedLock()
    order = []

    async def worker(name):
        async with lock.hold("k"):
            order.append(f"{name}-in")
            await asyncio.sleep(0.01)
            order.append(f"{name}-out")

    async def main():
        await asyncio.gather(worker("a"), worker("b"))

    asyncio.run(main())
    assert order in (["a-in", "a-out", "b-in", "b-out"], ["b-in", "b-out", "a-in", "a-out"])
    assert lock._locks == {} and lock._users == {}


def test_init_db_migrates_existing_exports_table(tmp_path):
    path = tmp_path / "legacy.db"
    with sqlite3.connect(path) as connection:
        connection.execute(
            "CREATE TABLE exports ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL, description TEXT, "
            "tags TEXT, filename TEXT, sha256 TEXT NOT NULL, size_bytes INTEGER, "
            "status TEXT NOT NULL, drive_file_id TEXT, drive_url TEXT, error TEXT, "
            "created_at TEXT NOT NULL DEFAULT '2026-01-01T00:00:00Z')"
        )
        connection.execute(
            "INSERT INTO exports(title,sha256,status,drive_file_id,drive_url) "
            "VALUES ('legacy','old-hash','success','drive-id','https://drive.example/legacy')"
        )
        connection.execute(
            "INSERT INTO exports(title,sha256,status) VALUES ('legacy-failed','failed-hash','failed')"
        )

    db.init_db(str(path))
    record = db.get_export(str(path), 1)
    assert record["presentation_id"] == 1
    assert record["version_number"] == 1
    assert record["is_active"] == 1
    assert record["retry_count"] == 0
    assert record["content_fingerprint"] is None
    assert db.find_success_by_title(str(path), "legacy")["id"] == record["id"]
    assert db.prepare_retry(
        str(path),
        2,
        sha256="new-sha",
        original_sha256="failed-hash",
        content_fingerprint="new-fingerprint",
        size=42,
    )
    retried = db.get_export(str(path), 2)
    assert retried["status"] == "pending"
    assert retried["content_fingerprint"] == "new-fingerprint"


def test_successful_fingerprint_survives_database_reinitialization(tmp_path):
    path = str(tmp_path / "persistent.db")
    db.init_db(path)
    record_id = db.create_pending(
        path,
        title="Persistent",
        description="",
        tags="",
        filename="persistent.pptx",
        sha256="persistent-sha",
        content_fingerprint="persistent-fingerprint",
        size=42,
    )
    db.mark_success(path, record_id, "drive-id", "https://drive.example/persistent")

    db.init_db(path)

    record = db.find_success_by_fingerprint(path, "persistent-fingerprint")
    assert record is not None
    assert record["id"] == record_id
