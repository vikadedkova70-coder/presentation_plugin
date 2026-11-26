import zipfile

from conftest import make_pptx, make_realistic_pptx

PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


def post(client, data: bytes, name="deck.pptx", mime=PPTX, title="Отчёт"):
    return client.post(
        "/api/exports",
        data={"title": title, "description": "d", "tags": "a, b ,a"},
        files={"file": (name, data, mime)},
    )


def test_health(client):
    assert client.get("/health").json() == {"status": "ok"}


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
    assert any(x["status"] == "failed" for x in client.get("/api/exports").json())
    fake_drive.fail = False
    assert post(client, make_pptx("fail1")).status_code == 201


def test_admin_log_lists_success(client):
    post(client, make_pptx("log1"), title="Журнал")
    log = client.get("/api/exports").json()
    assert log[0]["title"] == "Журнал" and log[0]["status"] == "success"


def test_admin_routes_reject_invalid_token(client):
    response = client.get("/api/exports", headers={"X-Admin-Token": "invalid"})
    assert response.status_code == 401


def test_upload_can_select_folder(client, fake_drive):
    response = client.post(
        "/api/exports",
        data={"title": "В папку", "folder_id": "folder-1"},
        files={"file": ("folder.pptx", make_pptx("folder"), PPTX)},
    )
    assert response.status_code == 201
    assert response.json()["folder_id"] == "folder-1"
    assert fake_drive.folder_ids[-1] == "folder-1"


def test_versions_can_be_listed_and_restored(client):
    first = post(client, make_pptx("version-1")).json()
    second = client.post(
        f"/api/exports/{first['id']}/versions",
        files={"file": ("deck.pptx", make_pptx("version-2"), PPTX)},
    )
    assert second.status_code == 201
    assert second.json()["version_number"] == 2
    assert second.json()["root_export_id"] == first["id"]

    versions = client.get(f"/api/exports/{first['id']}/versions").json()
    assert [version["version_number"] for version in versions] == [2, 1]
    assert versions[0]["is_active"] == 1

    restored = client.post(f"/api/exports/{first['id']}/restore/{first['id']}")
    assert restored.status_code == 200
    assert restored.json()["active_version_id"] == first["id"]
    versions = client.get(f"/api/exports/{first['id']}/versions").json()
    assert versions[1]["is_active"] == 1


def test_batch_upload_returns_per_file_results(client, fake_drive):
    response = client.post(
        "/api/exports/batch",
        files=[
            ("files", ("one.pptx", make_pptx("batch-one"), PPTX)),
            ("files", ("bad.pdf", make_pptx("batch-bad"), PPTX)),
        ],
    )
    assert response.status_code == 200
    results = response.json()["results"]
    assert [result["status"] for result in results] == ["success", "failed"]
    assert results[1]["error"]["status"] == 415
    assert fake_drive.calls == 1


def test_retry_creates_successful_attempt(client, fake_drive):
    fake_drive.fail = True
    response = post(client, make_pptx("retry-me"))
    assert response.status_code == 502
    failed = client.get("/api/exports?status=failed").json()[0]

    fake_drive.fail = False
    retried = client.post(
        f"/api/exports/{failed['id']}/retry",
        files={"file": ("retry.pptx", make_pptx("retry-me"), PPTX)},
    )
    assert retried.status_code == 201
    assert client.get("/api/exports?status=success").json()[0]["status"] == "success"


def test_drive_folders_and_sharing_api(client, fake_drive):
    assert client.get("/api/drive/folders").json()[0]["id"] == "folder-1"
    exported = post(client, make_pptx("share-me")).json()
    permission = client.post(
        f"/api/exports/{exported['id']}/permissions",
        json={"type": "user", "role": "reader", "email_address": "person@example.com"},
    )
    assert permission.status_code == 200
    assert permission.json()["emailAddress"] == "person@example.com"
    assert client.get(f"/api/exports/{exported['id']}/permissions").json()
    deleted = client.delete(
        f"/api/exports/{exported['id']}/permissions/{permission.json()['id']}"
    )
    assert deleted.status_code == 204
    assert client.get(f"/api/exports/{exported['id']}/permissions").json() == []


def test_same_content_different_bytes_is_duplicate(client, fake_drive):
    a = make_realistic_pptx("X")
    b = make_realistic_pptx(
        "X",
        core="v2-другая дата изменения",
        date_time=(2026, 5, 5, 10, 30, 0),
        compression=zipfile.ZIP_STORED,
        reverse=True,
    )
    assert a != b
    assert post(client, a).status_code == 201
    r = post(client, b)
    assert r.status_code == 409
    assert r.json()["detail"]["drive_url"]
    assert fake_drive.calls == 1


def test_many_resaves_are_all_rejected(client, fake_drive):
    assert post(client, make_realistic_pptx("many")).status_code == 201
    for i in range(5):
        again = make_realistic_pptx("many", core=f"rev{i}", date_time=(2026, 1, 1 + i, 0, 0, 0))
        assert post(client, again).status_code == 409
    assert fake_drive.calls == 1


def test_changed_slide_is_new_record(client, fake_drive):
    assert post(client, make_realistic_pptx("v1")).status_code == 201
    assert post(client, make_realistic_pptx("v2")).status_code == 201
    assert fake_drive.calls == 2


def test_duplicate_with_other_title_is_still_duplicate(client):
    data = make_realistic_pptx("title-test")
    assert post(client, data, title="Первое название").status_code == 201
    assert post(client, data, title="Другое название").status_code == 409


def test_zip_bomb_rejected_400(client):
    import io

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("ppt/presentation.xml", "<p/>")
        z.writestr("ppt/media/zeros.bin", b"\0" * (6 * 1024 * 1024))
    assert len(buf.getvalue()) < 1024 * 1024
    assert post(client, buf.getvalue()).status_code == 400
