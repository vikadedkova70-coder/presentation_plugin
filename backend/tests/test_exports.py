import asyncio
import hashlib
import io
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor

import httpx
import pytest
from conftest import make_pptx
from fastapi.testclient import TestClient

from app import db, main
from app.config import get_settings
from app.drive import DriveClient, DriveNameConflict, FOLDER_MIME
from app.main import app

PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
ADMIN = {"X-Admin-Token": "test-admin"}


def post(client, data: bytes, name="deck.pptx", mime=PPTX, title=None):
    if title is None:
        title = f"Отчёт {hashlib.sha256(data).hexdigest()[:12]}"
    return client.post(
        "/api/exports",
        data={"title": title, "description": "d", "tags": "a, b ,a"},
        files={"file": (name, data, mime)},
    )


def test_health(client):
    assert client.get("/health").json() == {"status": "ok"}


def test_openapi_lists_implemented_routes(client):
    paths = client.get("/openapi.json").json()["paths"]
    assert "/api/exports/batch" in paths
    assert "/api/exports/sync-drive" in paths
    assert "/api/exports/{export_id}/versions" in paths
    assert "/api/exports/{export_id}/versions/{version_id}/activate" in paths
    assert "/api/exports/{export_id}/retry" in paths
    assert "207" in paths["/api/exports/batch"]["post"]["responses"]


def test_success(client, fake_drive):
    r = post(client, make_pptx("ok1"))
    assert r.status_code == 201
    body = r.json()
    assert body["status"] == "success" and body["drive_url"].startswith("https://drive.example/")
    assert len(body["sha256"]) == 64
    assert fake_drive.calls == 1


def test_duplicate_returns_409_with_link(client):
    data = make_pptx("dup")
    assert post(client, data).status_code == 201
    r = post(client, data, title="Другое название")
    assert r.status_code == 409
    assert r.json()["detail"]["drive_url"]


def test_title_conflict_has_priority_for_identical_files(client, fake_drive):
    data = make_pptx("both-conflicts")
    assert post(client, data, title="Приоритет названия").status_code == 201
    result = post(client, data, title="ПРИОРИТЕТ НАЗВАНИЯ")
    assert result.status_code == 409
    assert result.json()["detail"]["code"] == "TITLE_CONFLICT"
    assert fake_drive.calls == 1


def test_sync_drive_imports_existing_files_and_is_idempotent(client, fake_drive):
    data = make_pptx("already-in-drive")
    fake_drive.presentations = [
        {
            "id": "drive-existing",
            "name": "Existing deck.pptx",
            "webViewLink": "https://drive.example/existing",
        }
    ]
    fake_drive.presentation_bytes["drive-existing"] = data
    app.dependency_overrides[get_settings] = lambda: get_settings().model_copy(
        update={"drive_stub": False, "google_drive_folder_id": "test-folder"}
    )
    try:
        synced = client.post("/api/exports/sync-drive", headers=ADMIN)
        assert synced.status_code == 200
        assert synced.json()["imported"] == 1
        assert synced.json()["duplicates"] == 0

        duplicate = post(client, data)
        assert duplicate.status_code == 409
        assert duplicate.json()["detail"]["drive_url"] == "https://drive.example/existing"

        synced_again = client.post("/api/exports/sync-drive", headers=ADMIN)
        assert synced_again.status_code == 200
        assert synced_again.json()["imported"] == 0
        assert synced_again.json()["duplicates"] == 1
    finally:
        app.dependency_overrides.pop(get_settings, None)


def test_drive_lists_shared_folder_pages_and_recognizes_pptx_by_extension(monkeypatch):
    def handle(request):
        if request.url.path.endswith("/folder"):
            return httpx.Response(200, json={"mimeType": FOLDER_MIME, "driveId": "shared"})

        params = request.url.params
        assert "'folder' in parents" in params["q"]
        assert params["corpora"] == "drive"
        assert params["driveId"] == "shared"
        assert params["supportsAllDrives"] == "true"
        if params.get("pageToken") == "page-2":
            return httpx.Response(200, json={"files": [
                {"id": "second", "name": "second.PPTX", "mimeType": "application/octet-stream"},
                {"id": "slides", "name": "slides.pptx", "mimeType": "application/vnd.google-apps.presentation"},
            ]})
        return httpx.Response(200, json={
            "nextPageToken": "page-2",
            "files": [{"id": "first", "name": "first.pptx", "mimeType": PPTX}],
        })

    client_type = httpx.AsyncClient
    transport = httpx.MockTransport(handle)
    monkeypatch.setattr(httpx, "AsyncClient", lambda **kwargs: client_type(transport=transport, **kwargs))
    credentials = type("Credentials", (), {"valid": True, "token": "test"})()
    drive = DriveClient(credentials, "folder", make_public=False)
    result = asyncio.run(drive.list_presentations())
    assert [item["id"] for item in result] == ["first", "second"]


def test_concurrent_duplicate_returns_one_success_and_one_link(client, fake_drive):
    fake_drive.delay = 0.05
    data = make_pptx("concurrent")
    with ThreadPoolExecutor(max_workers=2) as pool:
        responses = list(pool.map(lambda i: post(client, data, title=f"Parallel {i}"), range(2)))
    assert sorted(response.status_code for response in responses) == [201, 409]
    duplicate = next(response for response in responses if response.status_code == 409)
    success = next(response for response in responses if response.status_code == 201)
    assert duplicate.json()["detail"]["drive_url"] == success.json()["drive_url"]
    assert fake_drive.calls == 1


def test_concurrent_same_title_with_different_content_is_rejected(client, fake_drive):
    fake_drive.delay = 0.05
    cases = [("title-first", "Общий отчёт"), ("title-second", "  оБЩИЙ  оТЧЁТ  ")]
    with ThreadPoolExecutor(max_workers=2) as pool:
        responses = list(pool.map(lambda case: post(client, make_pptx(case[0]), title=case[1]), cases))
    assert sorted(response.status_code for response in responses) == [201, 409]
    conflict = next(response for response in responses if response.status_code == 409)
    assert conflict.json()["detail"]["code"] == "TITLE_CONFLICT"
    assert fake_drive.calls == 1


def test_drive_upload_rejects_an_existing_name_outside_the_index(tmp_path, monkeypatch):
    credentials = type("Credentials", (), {"valid": True, "token": "test"})()
    drive = DriveClient(credentials, "folder", make_public=False)
    path = tmp_path / "deck.pptx"
    path.write_bytes(make_pptx("external-title"))

    async def list_presentations():
        return [{"name": "новый  отчёт.PPTX"}]

    monkeypatch.setattr(drive, "list_presentations", list_presentations)
    with pytest.raises(DriveNameConflict):
        asyncio.run(drive.upload(path, "Новый отчёт.pptx", "", PPTX))


def make_resaved_pptx(slide_text, core_props, *, reverse=False, last_view="sldView"):
    parts = [
        ("[Content_Types].xml", "<Types/>"),
        ("ppt/presentation.xml", "<p/>"),
        ("ppt/slides/slide1.xml", f"<s>{slide_text}</s>"),
        ("docProps/core.xml", f"<core>{core_props}</core>"),
        ("ppt/viewProps.xml", f'<viewPr lastView="{last_view}"/>'),
    ]
    if reverse:
        parts.reverse()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as archive:
        for name, data in parts:
            year = 2030 if reverse else 2026
            info = zipfile.ZipInfo(name, date_time=(year, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED if not reverse else zipfile.ZIP_STORED
            archive.writestr(info, data)
    return buf.getvalue()


def test_resaved_presentation_returns_409_with_existing_link(client, fake_drive):
    original = make_resaved_pptx("same slides", "first save")
    resaved = make_resaved_pptx("same slides", "second save", reverse=True, last_view="sldSorterView")
    assert original != resaved

    first = post(client, original)
    assert first.status_code == 201

    second = post(client, resaved)
    assert second.status_code == 409
    assert second.json()["detail"]["drive_url"] == first.json()["drive_url"]
    assert fake_drive.calls == 1


def test_drive_files_are_indexed_on_startup_and_dedup_survives_restart(tmp_path, fake_drive, monkeypatch):
    settings = get_settings().model_copy(update={
        "db_path": str(tmp_path / "persistent.db"),
        "drive_stub": False,
        "google_drive_folder_id": "test-folder",
    })
    app.dependency_overrides[get_settings] = lambda: settings
    monkeypatch.setattr(main, "get_settings", lambda: settings)
    monkeypatch.setattr(main, "get_drive", lambda: fake_drive)

    legacy_data = make_resaved_pptx("legacy slide", "original")
    drive_data = make_resaved_pptx("pre-existing slide", "original")
    fake_drive.presentation_bytes.update(legacy=legacy_data, existing=drive_data)
    for file_id, data in fake_drive.presentation_bytes.items():
        fake_drive.presentations.append({
            "id": file_id,
            "name": f"{file_id}.pptx",
            "sha256Checksum": hashlib.sha256(data).hexdigest(),
        })

    db.init_db(settings.db_path)
    legacy_id = db.create_pending(
        settings.db_path, title="Original title", description="Original description", tags="old",
        filename="legacy.pptx", sha256=hashlib.sha256(legacy_data).hexdigest(),
        content_fingerprint=None, size=len(legacy_data),
    )
    legacy_url = "https://drive.example/legacy"
    db.mark_success(settings.db_path, legacy_id, "legacy", legacy_url)
    with db.connect(settings.db_path) as connection:
        connection.execute(
            "UPDATE exports SET fingerprint_version=1, normalized_fingerprint='previous' WHERE id=?",
            (legacy_id,),
        )

    with TestClient(app) as client:
        items = client.get("/api/exports?status=success", headers=ADMIN).json()["items"]
        assert {item["title"] for item in items} == {"Original title", "existing"}
        new_data = make_resaved_pptx("uploaded slide", "original")
        created = post(client, new_data)
        assert created.status_code == 201

    # Known files carry a matching Drive checksum and should not be downloaded again.
    fake_drive.presentation_bytes.clear()
    with TestClient(app) as client:
        for slide, url in (
            ("legacy slide", legacy_url),
            ("pre-existing slide", "https://drive.google.com/file/d/existing/view"),
            ("uploaded slide", created.json()["drive_url"]),
        ):
            reopened = make_resaved_pptx(slide, "reopened", reverse=True, last_view="sldSorterView")
            duplicate = post(client, reopened, title="A different title")
            assert duplicate.status_code == 409
            assert duplicate.json()["detail"]["drive_url"] == url

        assert post(client, make_resaved_pptx("changed slide", "reopened")).status_code == 201

    assert fake_drive.calls == 2


def test_changed_slide_content_is_not_a_duplicate(client, fake_drive):
    assert post(client, make_resaved_pptx("slide one", "same")).status_code == 201
    assert post(client, make_resaved_pptx("slide two", "same")).status_code == 201
    assert fake_drive.calls == 2


def make_edited_number_pptx(number, language, *, end_properties="", run_format=""):
    slide = (
        '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        "<p:cSld><p:spTree><p:sp><p:txBody><a:p>"
        f'<a:r><a:rPr lang="{language}" dirty="0" {run_format}/><a:t>{number}</a:t></a:r>'
        f"{end_properties}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as archive:
        archive.writestr("ppt/presentation.xml", "<presentation/>")
        archive.writestr("ppt/slides/slide1.xml", slide)
    return buf.getvalue()


def test_reverting_slide_number_finds_first_deck_but_content_and_formatting_remain_distinct(client, fake_drive):
    original = make_edited_number_pptx("1", "ru-RU")
    edited = make_edited_number_pptx("2", "ru-RU")
    restored = make_edited_number_pptx("1", "en-US", end_properties='<a:endParaRPr lang="ru-RU" dirty="0"/>')
    formatted = make_edited_number_pptx("1", "en-US", run_format='b="1"')
    first = post(client, original, title="same title")
    assert first.status_code == 201
    assert post(client, edited, title="edited title").status_code == 201

    repeat = post(client, restored, title="another title")
    assert repeat.status_code == 409
    assert repeat.json()["detail"]["drive_url"] == first.json()["drive_url"]
    assert post(client, formatted, title="formatted title").status_code == 201
    assert fake_drive.calls == 3


def make_independent_pptx(identity, *, position=100, media=b"same image"):
    namespaces = (
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" '
        'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"'
    )
    shape_id = f"{{00000000-0000-0000-0000-{identity:012X}}}"
    field_id = f"{{00000000-0000-0000-0001-{identity:012X}}}"
    common = (
        '<p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox 1">'
        '<a:extLst><a:ext uri="shape-id">'
        f'<a16:creationId id="{shape_id}"/>'
        '</a:ext></a:extLst></p:cNvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{position}" y="100"/></a:xfrm></p:spPr>'
        '<p:txBody><a:p><a:r><a:t>1</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>'
        '<p:extLst><p:ext uri="slide-id">'
        f'<p14:creationId val="{identity}"/>'
        '</p:ext></p:extLst></p:cSld>'
    )
    layout_field = f'<a:fld id="{field_id}" type="slidenum"><a:t>1</a:t></a:fld>'
    layout = common.replace("<a:r><a:t>1</a:t></a:r>", layout_field)
    package = io.BytesIO()
    with zipfile.ZipFile(package, "w") as archive:
        archive.writestr("ppt/presentation.xml", "<presentation/>")
        archive.writestr("ppt/slides/slide1.xml", f"<p:sld {namespaces}>{common}</p:sld>")
        archive.writestr(
            "ppt/slideLayouts/slideLayout1.xml",
            f"<p:sldLayout {namespaces}>{layout}</p:sldLayout>",
        )
        archive.writestr("ppt/media/image1.png", media)
    return package.getvalue()


def test_independently_created_decks_deduplicate_across_titles(client, fake_drive):
    first = post(client, make_independent_pptx(12), title="First independent deck")
    assert first.status_code == 201

    duplicate = post(client, make_independent_pptx(24), title="Second independent deck")
    assert duplicate.status_code == 409
    assert duplicate.json()["detail"]["drive_url"] == first.json()["drive_url"]
    assert fake_drive.calls == 1

    assert post(client, make_independent_pptx(36, position=120)).status_code == 201
    assert post(client, make_independent_pptx(48, media=b"new image")).status_code == 201


def make_pptx_with_taskpane(instance_id, *, reference_id="slide-library", bindings=""):
    package = io.BytesIO(make_pptx("same-slide-with-taskpane"))
    extension = (
        '<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" '
        f'id="{instance_id}"><we:reference id="{reference_id}"/>'
        f"<we:properties/><we:bindings>{bindings}</we:bindings><we:snapshot/></we:webextension>"
    )
    with zipfile.ZipFile(package, "a") as archive:
        archive.writestr("ppt/webextensions/webextension1.xml", extension)
    return package.getvalue()


def test_different_taskpane_instances_do_not_create_duplicate_uploads(client, fake_drive):
    original = post(client, make_pptx_with_taskpane("instance-one"), title="First upload with the add-in")
    assert original.status_code == 201

    repeated = post(client, make_pptx_with_taskpane("instance-two"), title="Second upload with the add-in")
    assert repeated.status_code == 409
    assert repeated.json()["detail"]["drive_url"] == original.json()["drive_url"]
    assert fake_drive.calls == 1

    assert post(client, make_pptx_with_taskpane("instance-three", reference_id="other-add-in")).status_code == 201
    bindings = '<we:binding id="linked-content"/>'
    assert post(client, make_pptx_with_taskpane("bound-one", bindings=bindings)).status_code == 201
    assert post(client, make_pptx_with_taskpane("bound-two", bindings=bindings)).status_code == 201


@pytest.fixture()
def indexed_drive(tmp_path, fake_drive, monkeypatch):
    settings = get_settings().model_copy(update={
        "db_path": str(tmp_path / "drive-availability.db"),
        "drive_stub": False,
        "google_drive_folder_id": "test-folder",
    })
    app.dependency_overrides[get_settings] = lambda: settings
    monkeypatch.setattr(main, "get_settings", lambda: settings)
    monkeypatch.setattr(main, "get_drive", lambda: fake_drive)
    return fake_drive


def test_deleted_drive_file_is_replaced_on_next_upload(indexed_drive):
    data = make_pptx("reload-removed-file")
    with TestClient(app) as client:
        original = post(client, data).json()
        indexed_drive.fail_availability_check = True
        assert post(client, data).status_code == 502
        indexed_drive.fail_availability_check = False
        assert post(client, data).status_code == 409

        indexed_drive.unavailable_files.add(original["drive_file_id"])
        replacement = post(client, data)
        assert replacement.status_code == 201
        assert replacement.json()["id"] > original["id"]

        history = client.get("/api/exports", headers=ADMIN).json()["items"]
        archived = next(item for item in history if item["id"] == original["id"])
        assert archived["status"] == "success"
        assert archived["drive_unavailable_at"]
        assert archived["drive_url"] is None and not archived["is_active"]
        library = client.get("/api/exports?available_only=true", headers=ADMIN).json()
        assert [item["id"] for item in library["items"]] == [replacement.json()["id"]]
        duplicate = post(client, data, title="Дубликат восстановленной загрузки")
        assert duplicate.status_code == 409
        assert duplicate.json()["detail"]["drive_url"] == replacement.json()["drive_url"]

        indexed_drive.unavailable_files.add(replacement.json()["drive_file_id"])
        reused = post(client, make_pptx("reuse-removed-title"), title=original["title"])
        assert reused.status_code == 201


def test_drive_monitor_updates_sqlite_without_export(indexed_drive, monkeypatch):
    monkeypatch.setattr(main, "DRIVE_CHECK_INTERVAL_SECONDS", 0.02)
    data = make_pptx("monitor-removed-file")
    with TestClient(app) as client:
        original = post(client, data).json()
        accessible = post(client, make_pptx("monitor-file-outside-folder")).json()
        indexed_drive.unavailable_files.add(original["drive_file_id"])
        deadline = time.monotonic() + 3
        while time.monotonic() < deadline:
            items = client.get("/api/exports?available_only=true", headers=ADMIN).json()["items"]
            if [item["id"] for item in items] == [accessible["id"]]:
                break
            time.sleep(0.02)
        else:
            pytest.fail("Drive monitor did not retire the deleted file")

        file_id = original["drive_file_id"]
        indexed_drive.unavailable_files.remove(file_id)
        indexed_drive.presentation_bytes[file_id] = data
        indexed_drive.presentations = [{"id": file_id, "name": "Restored.pptx"}]
        deadline = time.monotonic() + 3
        while time.monotonic() < deadline:
            items = client.get("/api/exports?available_only=true", headers=ADMIN).json()["items"]
            if {item["id"] for item in items} == {original["id"], accessible["id"]}:
                break
            time.sleep(0.02)
        else:
            pytest.fail("Drive monitor did not restore the presentation")


def test_upload_checks_files_added_directly_to_drive_after_startup(indexed_drive):
    original = make_resaved_pptx("direct-to-drive", "original")
    reopened = make_resaved_pptx("direct-to-drive", "reopened", last_view="sldSorterView")
    with TestClient(app) as client:
        indexed_drive.presentation_bytes.update(manual=original, copy=original)
        indexed_drive.presentations = [
            {"id": "manual", "name": "Drive original.pptx", "sha256Checksum": hashlib.sha256(original).hexdigest()},
            {"id": "copy", "name": "Drive copy.pptx", "sha256Checksum": hashlib.sha256(original).hexdigest()},
        ]
        existing_name = post(client, reopened, title="Drive copy")
        assert existing_name.status_code == 409
        assert existing_name.json()["detail"]["code"] == "TITLE_CONFLICT"
        free_name = post(client, reopened, title="Free title")
        assert free_name.status_code == 409
        assert free_name.json()["detail"]["drive_url"].endswith("/manual/view")
        assert indexed_drive.calls == 0

        # If the indexed copy is deleted, the remaining copy can still block an upload.
        indexed_drive.presentations.pop(0)
        indexed_drive.unavailable_files.add("manual")
        remaining_copy = post(client, reopened, title="Still free")
        assert remaining_copy.status_code == 409
        assert remaining_copy.json()["detail"]["drive_url"].endswith("/copy/view")


def test_drive_refresh_does_not_consume_a_recoverable_failed_upload(indexed_drive):
    data = make_pptx("real-drive-retry")
    with TestClient(app) as client:
        indexed_drive.fail_after_accept = True
        assert post(client, data, title="Recover after scan").status_code == 502
        failed = client.get("/api/exports?status=failed", headers=ADMIN).json()["items"][0]
        marker, info = next(iter(indexed_drive.files.items()))
        indexed_drive.presentation_bytes[info["id"]] = data
        indexed_drive.presentations = [{
            "id": info["id"], "name": "Recover after scan.pptx",
            "sha256Checksum": hashlib.sha256(data).hexdigest(), "appProperties": {"backend_export_id": marker},
        }]
        assert client.post("/api/exports/sync-drive", headers=ADMIN).json()["imported"] == 0
        indexed_drive.fail_after_accept = False
        reply = client.post(f"/api/exports/{failed['id']}/retry", headers=ADMIN,
                            files={"file": ("recover.pptx", data, PPTX)})
        assert reply.status_code == 200
        assert indexed_drive.calls == 1


def test_wrong_extension_415(client):
    assert post(client, make_pptx("x"), name="deck.pdf").status_code == 415


def test_wrong_mime_415(client):
    assert post(client, make_pptx("y"), mime="text/plain").status_code == 415


def test_not_a_pptx_400(client):
    assert post(client, b"hello not a zip").status_code == 400


def test_empty_400(client):
    assert post(client, b"").status_code == 400


def test_too_large_413(client):
    assert post(client, make_pptx("big", extra_bytes=2 * 1024 * 1024)).status_code == 413


def test_missing_title_422(client):
    r = client.post("/api/exports", data={"title": ""}, files={"file": ("a.pptx", make_pptx("t"), PPTX)})
    assert r.status_code == 422


def test_drive_failure_502_and_logged(client, fake_drive):
    fake_drive.fail = True
    assert post(client, make_pptx("fail1")).status_code == 502
    assert any(
        x["status"] == "failed"
        for x in client.get("/api/exports", headers=ADMIN).json()["items"]
    )
    fake_drive.fail = False  # после сбоя повторная загрузка разрешена
    assert post(client, make_pptx("fail1")).status_code == 201


def test_admin_log_lists_success(client):
    post(client, make_pptx("log1"), title="Журнал")
    response = client.get("/api/exports", headers=ADMIN)
    assert response.status_code == 200
    assert response.json()["items"][0]["title"] == "Журнал"
    assert response.json()["items"][0]["status"] == "success"


def test_history_requires_admin_and_supports_pagination_and_status(client):
    post(client, make_pptx("history-success"))
    fake_failed = post(client, b"not a pptx")
    assert fake_failed.status_code == 400
    assert client.get("/api/exports").status_code == 401

    response = client.get("/api/exports?limit=1&offset=0&status=success", headers=ADMIN)
    assert response.status_code == 200
    assert response.json()["limit"] == 1
    assert response.json()["offset"] == 0
    assert response.json()["total"] >= 1
    assert len(response.json()["items"]) == 1
    assert response.json()["items"][0]["status"] == "success"


def post_batch(client, files, **data):
    return client.post(
        "/api/exports/batch",
        data={"description": "batch", "tags": "shared,tag", **data},
        files=[("files", item) for item in files],
    )


def test_batch_success_returns_per_file_results(client, fake_drive):
    response = post_batch(
        client,
        [
            ("one.pptx", make_pptx("batch-one"), PPTX),
            ("two.pptx", make_pptx("batch-two"), PPTX),
        ],
    )
    assert response.status_code == 201
    body = response.json()
    assert body["succeeded"] == 2 and body["failed"] == 0
    assert [item["title"] for item in body["results"]] == ["one", "two"]
    assert fake_drive.calls == 2


def test_batch_partial_failure_does_not_cancel_success(client):
    response = post_batch(
        client,
        [
            ("ok.pptx", make_pptx("batch-partial-ok"), PPTX),
            ("bad.pdf", make_pptx("batch-partial-bad"), PPTX),
        ],
    )
    assert response.status_code == 207
    assert response.json()["succeeded"] == 1
    assert response.json()["failed"] == 1
    assert response.json()["results"][1]["code"] == 415


def test_batch_duplicate_returns_existing_link(client):
    original = make_pptx("batch-duplicate")
    existing = post(client, original)
    response = post_batch(client, [("duplicate.pptx", original, PPTX)])
    assert response.status_code == 207
    result = response.json()["results"][0]
    assert result["status"] == "duplicate"
    assert result["drive_url"] == existing.json()["drive_url"]


def test_batch_name_conflict_requests_rename_without_marking_content_as_duplicate(client):
    data = make_pptx("batch-title-identical")
    response = post_batch(client, [
        ("Итоги.pptx", data, PPTX),
        ("итоги.pptx", data, PPTX),
    ])
    assert response.status_code == 207
    assert response.json()["duplicates"] == 0
    rejected = response.json()["results"][1]
    assert (rejected["status"], rejected["code"]) == ("failed", 409)
    assert rejected["error"] == main.TITLE_CONFLICT_MESSAGE


def test_batch_empty_and_file_count_limit(client):
    empty = client.post("/api/exports/batch", data={"tags": "x"})
    assert empty.status_code == 400
    too_many = post_batch(
        client,
        [(f"{index}.pptx", make_pptx(f"count-{index}"), PPTX) for index in range(11)],
    )
    assert too_many.status_code == 413


def test_batch_total_size_limit(client):
    response = post_batch(
        client,
        [
            ("large-one.pptx", make_pptx("size-one", extra_bytes=600 * 1024), PPTX),
            ("large-two.pptx", make_pptx("size-two", extra_bytes=600 * 1024), PPTX),
        ],
    )
    assert response.status_code == 413


def test_versions_create_list_and_activate_without_overwriting_drive(client, fake_drive):
    initial = post(client, make_pptx("version-one"))
    export_id = initial.json()["id"]
    second = client.post(
        f"/api/exports/{export_id}/versions",
        headers=ADMIN,
        files={"file": ("v2.pptx", make_pptx("version-two"), PPTX)},
    )
    assert second.status_code == 201
    second_body = second.json()
    assert second_body["presentation_id"] == export_id
    assert second_body["version_number"] == 2
    assert second_body["title"] == initial.json()["title"] + " (версия 2)"
    assert second_body["is_active"] is True

    versions = client.get(f"/api/exports/{export_id}/versions", headers=ADMIN).json()["versions"]
    assert len(versions) == 2
    assert sum(version["is_active"] for version in versions) == 1

    restored = client.post(
        f"/api/exports/{export_id}/versions/{export_id}/activate",
        headers=ADMIN,
    )
    assert restored.status_code == 200
    assert restored.json()["active_version_id"] == export_id
    versions_after_restore = client.get(
        f"/api/exports/{export_id}/versions", headers=ADMIN
    ).json()["versions"]
    assert next(version for version in versions_after_restore if version["id"] == export_id)["is_active"]
    assert fake_drive.calls == 2

    named_version = client.post(
        f"/api/exports/{export_id}/versions",
        headers=ADMIN,
        data={"title": "Отчёт с дополнениями"},
        files={"file": ("v3.pptx", make_pptx("version-three"), PPTX)},
    )
    assert named_version.status_code == 201
    assert named_version.json()["title"] == "Отчёт с дополнениями"


def test_versions_reject_missing_and_foreign_version(client):
    first = post(client, make_pptx("first-presentation"))
    second = post(client, make_pptx("second-presentation"))
    path = f"/api/exports/{first.json()['id']}/versions/{second.json()['id']}/activate"
    assert client.post(path, headers=ADMIN).status_code == 404
    assert client.get("/api/exports/999999/versions", headers=ADMIN).status_code == 404


def test_retry_requires_failed_record_and_matching_content(client, fake_drive):
    original = make_pptx("retry-same")
    fake_drive.fail = True
    failed_response = post(client, original, title="Проверка повтора")
    assert failed_response.status_code == 502
    log = client.get("/api/exports?status=failed", headers=ADMIN).json()["items"]
    failed_id = next(item["id"] for item in log if item["title"] == "Проверка повтора")

    changed = client.post(
        f"/api/exports/{failed_id}/retry",
        headers=ADMIN,
        files={"file": ("different.pptx", make_pptx("retry-changed"), PPTX)},
    )
    assert changed.status_code == 409

    fake_drive.fail = False
    retried = client.post(
        f"/api/exports/{failed_id}/retry",
        headers=ADMIN,
        files={"file": ("retry.pptx", original, PPTX)},
    )
    assert retried.status_code == 200
    assert retried.json()["id"] == failed_id
    assert retried.json()["version_number"] == 1
    log_entry = client.get(
        f"/api/exports?status=success", headers=ADMIN
    ).json()["items"]
    assert next(item for item in log_entry if item["id"] == failed_id)["retry_count"] == 1

    retried_again = client.post(
        f"/api/exports/{failed_id}/retry",
        headers=ADMIN,
        files={"file": ("retry.pptx", original, PPTX)},
    )
    assert retried_again.status_code == 409
    missing = client.post(
        "/api/exports/999999/retry",
        headers=ADMIN,
        files={"file": ("retry.pptx", original, PPTX)},
    )
    assert missing.status_code == 404


def test_retry_recovers_drive_upload_after_lost_response(client, fake_drive):
    original = make_pptx("retry-idempotent")
    fake_drive.fail_after_accept = True
    failed = post(client, original)
    assert failed.status_code == 502
    failed_id = client.get("/api/exports?status=failed", headers=ADMIN).json()["items"][0]["id"]

    fake_drive.fail_after_accept = False
    retried = client.post(
        f"/api/exports/{failed_id}/retry",
        headers=ADMIN,
        files={"file": ("retry.pptx", original, PPTX)},
    )
    assert retried.status_code == 200
    assert fake_drive.calls == 1
