import asyncio
import hashlib
import io
import zipfile
from concurrent.futures import ThreadPoolExecutor

import httpx
from conftest import make_pptx
from fastapi.testclient import TestClient

from app import db, main
from app.config import get_settings
from app.drive import DriveClient, FOLDER_MIME
from app.main import app

PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
ADMIN = {"X-Admin-Token": "test-admin"}


def post(client, data: bytes, name="deck.pptx", mime=PPTX, title="Отчёт"):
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
    r = post(client, data)
    assert r.status_code == 409
    assert r.json()["detail"]["drive_url"]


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
        responses = list(pool.map(lambda _: post(client, data), range(2)))
    assert sorted(response.status_code for response in responses) == [201, 409]
    duplicate = next(response for response in responses if response.status_code == 409)
    success = next(response for response in responses if response.status_code == 201)
    assert duplicate.json()["detail"]["drive_url"] == success.json()["drive_url"]
    assert fake_drive.calls == 1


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


def test_versions_reject_missing_and_foreign_version(client):
    first = post(client, make_pptx("first-presentation"))
    second = post(client, make_pptx("second-presentation"))
    path = f"/api/exports/{first.json()['id']}/versions/{second.json()['id']}/activate"
    assert client.post(path, headers=ADMIN).status_code == 404
    assert client.get("/api/exports/999999/versions", headers=ADMIN).status_code == 404


def test_retry_requires_failed_record_and_matching_content(client, fake_drive):
    original = make_pptx("retry-same")
    fake_drive.fail = True
    failed_response = post(client, original)
    assert failed_response.status_code == 502
    log = client.get("/api/exports?status=failed", headers=ADMIN).json()["items"]
    failed_id = next(item["id"] for item in log if item["title"] == "Отчёт")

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
