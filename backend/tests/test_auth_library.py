import base64
import hashlib
import logging
import secrets
from urllib.parse import parse_qs, urlsplit

import httpx
import pytest

from app import auth, db, main
from app.config import get_settings
from app.drive import DriveFileMissing, PPTX_MIME, StubDrive
from conftest import make_pptx


@pytest.fixture
def settings(client, tmp_path):
    s = get_settings().model_copy(update={
        "auth_mode": "google", "auth_google_client_id": "test-client",
        "auth_google_client_secret": "test-secret", "auth_member_emails": "member@gmail.com",
        "auth_admin_emails": " Admin@Gmail.com ", "db_path": str(tmp_path / "library.db"),
        "auth_redirect_uri": "https://slides.example/api/auth/google/callback",
    })
    db.init_db(s.db_path)
    main.app.dependency_overrides[get_settings] = lambda: s
    return s


def begin(client):
    verifier = secrets.token_urlsafe(32)
    challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).decode().rstrip("=")
    start = client.post("/api/auth/google/start", json={"code_challenge": challenge})
    assert start.status_code == 200 and start.headers["cache-control"] == "no-store"
    landing = client.get(start.json()["dialog_url"])
    assert landing.status_code == 200 and "/api/auth/google/dialog" in landing.text
    link = client.get("/api/auth/google/dialog", params={"state": start.json()["state"]}, follow_redirects=False)
    url = urlsplit(link.headers["location"])
    assert url.netloc == "accounts.google.com"
    params = parse_qs(url.query)
    assert params["scope"] == ["openid email"]
    assert params["code_challenge"] == [challenge] and params["code_challenge_method"] == ["S256"]
    return {"state": start.json()["state"], "code_verifier": verifier, "code": "google-code"}, params["nonce"][0]


def login(client, monkeypatch, email):
    body, nonce = begin(client)

    async def verified_claims(*_):
        return {"sub": "subject-" + email, "email": email, "email_verified": True, "nonce": nonce}

    monkeypatch.setattr(auth, "_google_claims", verified_claims)
    reply = client.post("/api/auth/session", json=body)
    assert reply.status_code == 200, reply.text
    return {"Authorization": "Bearer " + reply.json()["access_token"]}


def test_exchange_sends_bound_code_to_google_and_validates_id_token(client, settings, monkeypatch):
    from urllib.parse import parse_qsl

    body, nonce = begin(client)
    bad = client.post("/api/auth/session", json={**body, "code_verifier": "z" * 43})
    assert bad.status_code == 400

    def google(request):
        assert str(request.url) == "https://oauth2.googleapis.com/token"
        assert dict(parse_qsl(request.content.decode())) == {
            "code": body["code"], "code_verifier": body["code_verifier"], "grant_type": "authorization_code",
            "client_id": "test-client", "client_secret": "test-secret", "redirect_uri": settings.auth_redirect_uri,
        }
        return httpx.Response(200, json={"id_token": "google-id-token"})

    def verify(token, request, audience):
        assert token == "google-id-token" and audience == "test-client"
        return {"sub": "123", "nonce": nonce, "email_verified": True, "email": "ADMIN@gmail.com"}

    real_client = httpx.AsyncClient
    monkeypatch.setattr(auth.httpx, "AsyncClient", lambda **kw: real_client(transport=httpx.MockTransport(google), **kw))
    monkeypatch.setattr(auth.id_token, "verify_oauth2_token", verify)
    result = client.post("/api/auth/session", json=body)
    assert result.status_code == 200 and result.headers["cache-control"] == "no-store"
    assert client.post("/api/auth/session", json=body).status_code == 400
    assert client.get("/api/auth/google/dialog", params={"state": body["state"]}).status_code == 400
    token = result.json()["access_token"]
    headers = {"Authorization": "Bearer " + token}
    assert client.get("/api/auth/me", headers=headers).json() == {"sub": "123", "email": "admin@gmail.com", "role": "admin"}
    with db.connect(settings.db_path) as c:
        assert c.execute("SELECT token_hash FROM sessions").fetchone()[0] == hashlib.sha256(token.encode()).hexdigest()
    assert client.post("/api/auth/logout", headers=headers).status_code == 204
    assert client.get("/api/library", headers=headers).status_code == 401


@pytest.mark.parametrize(("changes", "status"), [
    ({"nonce": "incorrect"}, 401), ({"email_verified": False}, 401),
    ({"email": "else@gmail.com"}, 403), ({"email": "invited@example.org"}, 403),
])
def test_denied_identity(client, settings, monkeypatch, changes, status):
    settings.auth_member_emails += ",invited@example.org"
    body, nonce = begin(client)

    async def claims(*_):
        return {"nonce": nonce, "email_verified": True, "sub": "123", "email": "member@gmail.com", **changes}

    monkeypatch.setattr(auth, "_google_claims", claims)
    assert client.post("/api/auth/session", json=body).status_code == status
    with db.connect(settings.db_path) as c:
        assert c.execute("SELECT COUNT(*) FROM sessions").fetchone()[0] == 0


def test_expiry_and_role_changes(client, settings, monkeypatch):
    body, _ = begin(client)
    with db.connect(settings.db_path) as c:
        c.execute("UPDATE login_attempts SET expires_at=0")
    assert client.post("/api/auth/session", json=body).status_code == 400
    headers = login(client, monkeypatch, "admin@gmail.com")
    assert client.get("/api/exports", headers=headers).status_code == 200
    settings.auth_admin_emails = ""
    settings.auth_member_emails = "admin@gmail.com"
    assert client.get("/api/exports", headers=headers).status_code == 403
    settings.auth_member_emails = ""
    assert client.get("/api/library", headers=headers).status_code == 403
    with db.connect(settings.db_path) as c:
        c.execute("UPDATE sessions SET expires_at=0")
    assert client.get("/api/auth/me", headers=headers).status_code == 401


def test_login_query_is_redacted_in_access_log():
    record = logging.LogRecord("uvicorn.access", logging.INFO, "", 1, '%s "%s %s HTTP/%s" %d',
                               ("client", "GET", "/api/auth/google/callback?code=secret", "1.1", 200), None)
    assert auth.redact_login_query(record)
    assert "/api/auth/google/callback HTTP" in record.getMessage() and "secret" not in record.getMessage()


def test_session_expires_after_three_days_since_last_use(client, settings, monkeypatch):
    now = 1_800_000_000
    monkeypatch.setattr(auth, "time", type("Clock", (), {"time": staticmethod(lambda: now)}))
    headers = login(client, monkeypatch, "member@gmail.com")
    now += 2 * 24 * 60 * 60
    assert client.get("/api/auth/me", headers=headers).status_code == 200
    now += 3 * 24 * 60 * 60 - 1
    assert client.get("/api/library", headers=headers).status_code == 200
    now += 3 * 24 * 60 * 60
    assert client.get("/api/auth/me", headers=headers).status_code == 401


@pytest.mark.parametrize(("google_status", "expected"), [(400, 401), (503, 502), (200, 401)])
def test_google_exchange_errors_do_not_create_session(client, settings, monkeypatch, google_status, expected):
    body, _ = begin(client)
    google_response = {"id_token": "invalid"} if google_status == 200 else {"error": "invalid_grant"}
    transport = httpx.MockTransport(lambda req: httpx.Response(google_status, json=google_response))
    real_client = httpx.AsyncClient
    monkeypatch.setattr(auth.httpx, "AsyncClient", lambda **kw: real_client(transport=transport, **kw))

    def reject_token(*_):
        raise ValueError("ID token rejected")

    monkeypatch.setattr(auth.id_token, "verify_oauth2_token", reject_token)
    assert client.post("/api/auth/session", json=body).status_code == expected
    with db.connect(settings.db_path) as c:
        assert c.execute("SELECT COUNT(*) FROM sessions").fetchone()[0] == 0


def test_google_routes_require_expected_role(client, settings, monkeypatch):
    member = login(client, monkeypatch, "member@gmail.com")
    file = {"file": ("test.pptx", make_pptx(), PPTX_MIME)}
    for headers in ({}, {"X-Admin-Token": "test-admin"}):
        assert client.get("/api/library", headers=headers).status_code == 401
        assert client.get("/api/library/1/file", headers=headers).status_code == 401
        assert client.post("/api/exports", headers=headers, files=file, data={"title": "X"}).status_code == 401
        assert client.post("/api/exports/batch", headers=headers).status_code == 401
        assert client.get("/api/exports/1/versions", headers=headers).status_code == 401
        assert client.get("/api/exports", headers=headers).status_code == 401
    for path in ("/api/exports/sync-drive", "/api/exports/1/retry", "/api/exports/1/versions",
                 "/api/exports/1/versions/2/activate"):
        assert client.post(path, headers=member, files=file).status_code == 403


def test_open_library_active_version_search_and_manual_deletion(client, settings, fake_drive, monkeypatch):
    member = login(client, monkeypatch, "member@gmail.com")
    admin = login(client, monkeypatch, "admin@gmail.com")
    first, second = make_pptx("first"), make_pptx("second")
    upload = client.post("/api/exports", data={"title": "Отчёт", "description": "Смета", "tags": "Работа, НДС"},
                         files={"file": ("a.pptx", first, PPTX_MIME)}, headers=member)
    assert upload.status_code == 201
    presentation = upload.json()["presentation_id"]
    versions = f"/api/exports/{presentation}/versions"
    v2 = client.post(versions, files={"file": ("b.pptx", second, PPTX_MIME)}, headers=admin)
    assert v2.status_code == 201
    fake_drive.presentation_bytes.update(id1=first, id2=second)
    result = client.get("/api/library?q=СМЕТА&tag=работа", headers=member).json()
    assert result["total"] == 1 and result["items"][0]["tags"] == ["Работа", "НДС"]
    assert result["items"][0]["presentation_id"] == presentation
    assert result["items"][0]["version_id"] == v2.json()["id"]
    for query in ("tag=раб", "q=%25", "offset=1"):
        assert not client.get("/api/library?" + query, headers=member).json()["items"]
    assert client.get("/api/library?q=ОТЧЁТ", headers=member).json()["total"] == 1
    path = f"/api/library/{presentation}/file"
    file = client.get(path, headers=member)
    assert file.content == second and file.headers["content-type"] == PPTX_MIME
    assert "attachment" in file.headers["content-disposition"]
    assert len(client.get(versions, headers=member).json()["versions"]) == 2
    assert client.post(f"{versions}/{presentation}/activate", headers=admin).status_code == 200
    assert client.get(path, headers=member).content == first
    fake_drive.fail_availability_check = True
    assert client.get(path, headers=member).status_code == 502
    fake_drive.fail_availability_check = False
    fake_drive.unavailable_files.add("id1")
    assert client.get(path, headers=member).status_code == 404
    assert client.get(path, headers=member).content == second
    assert client.post(f"{versions}/{presentation}/activate", headers=admin).status_code == 409

    async def disappeared(*_):
        raise DriveFileMissing("404")

    monkeypatch.setattr(fake_drive, "download", disappeared)
    assert client.get(path, headers=member).status_code == 404
    assert client.get("/api/library", headers=member).json()["total"] == 0


def test_local_stub_preserves_files_after_restart(client, settings, tmp_path, monkeypatch):
    member = login(client, monkeypatch, "member@gmail.com")
    directory = tmp_path / "files"
    main.app.dependency_overrides[main.get_drive] = lambda: StubDrive(directory)
    data = make_pptx("persist")
    reply = client.post("/api/exports", data={"title": "Demo"}, files={"file": ("demo.pptx", data, PPTX_MIME)},
                        headers=member)
    assert reply.status_code == 201
    assert client.get(f"/api/library/{reply.json()['presentation_id']}/file", headers=member).content == data


def test_catalog_marks_missing_file_only_when_no_version_is_available(client, settings, fake_drive, monkeypatch):
    member = login(client, monkeypatch, "member@gmail.com")
    admin = login(client, monkeypatch, "admin@gmail.com")
    first = client.post(
        "/api/exports", headers=member, data={"title": "Каталог-история", "tags": "Финансы"},
        files={"file": ("file.pptx", make_pptx("old-version"), PPTX_MIME)},
    ).json()
    pid = first["presentation_id"]
    second = client.post(
        f"/api/exports/{pid}/versions", headers=admin,
        files={"file": ("file.pptx", make_pptx("new-version"), PPTX_MIME)},
    ).json()

    url = "/api/library?include_unavailable=true&tag=финансы&limit=1"
    for version_id, expected in ((second["id"], False), (first["id"], True)):
        file_id = db.get_export(settings.db_path, version_id)["drive_file_id"]
        db.mark_drive_unavailable(settings.db_path, file_id)
        fake_drive.unavailable_files.add(file_id)
        catalog = client.get(url, headers=member).json()
        assert catalog["total"] == 1
        item = catalog["items"][0]
        assert item["presentation_id"] == pid and item["can_delete"]
        assert item["version_id"] == (second["id"] if expected else first["id"])
        assert bool(item["drive_unavailable_at"]) is expected

    assert client.get("/api/library", headers=member).json()["total"] == 0
    assert client.get(url + "&offset=1", headers=member).json()["items"] == []
    assert client.get(f"/api/library/{pid}/file", headers=member).status_code == 404
    assert client.delete(f"/api/library/{pid}", headers=admin).status_code == 204
    assert client.get(url, headers=member).json()["total"] == 0


def test_open_registration_and_delete_only_owned_presentations(client, settings, fake_drive, monkeypatch):
    settings.auth_open_registration = True
    settings.auth_member_emails = ""
    first = login(client, monkeypatch, "first@gmail.com")
    second = login(client, monkeypatch, "second@gmail.com")
    admin = login(client, monkeypatch, "admin@gmail.com")

    def create(headers, title):
        result = client.post("/api/exports", data={"title": title}, headers=headers, files={
            "file": ("file.pptx", make_pptx(title), PPTX_MIME)
        })
        assert result.status_code == 201
        return result.json()["presentation_id"]

    first_id = create(first, "Первая")
    second_id = create(second, "Вторая")
    path = f"/api/library/{first_id}"
    cards = client.get("/api/library", headers=second).json()["items"]
    assert {row["presentation_id"]: row["can_delete"] for row in cards} == {first_id: False, second_id: True}
    assert client.delete(path).status_code == 401
    assert client.delete(path, headers=second).status_code == 403
    assert not fake_drive.trashed
    assert client.delete(path, headers=first).status_code == 204
    assert client.delete(path, headers=first).status_code == 204
    assert client.get(path + "/file", headers=first).status_code == 404
    assert client.delete(f"/api/library/{second_id}", headers=admin).status_code == 204
    assert fake_drive.trashed == ["id1", "id2"]
    assert client.get("/api/library", headers=admin).json()["total"] == 0
    journal = client.get("/api/exports", headers=admin).json()["items"]
    assert all(row["deleted_at"] for row in journal)
    assert create(first, "Первая") != first_id


def test_batch_owner_and_retry_delete_all_versions(client, settings, fake_drive, monkeypatch):
    member = login(client, monkeypatch, "member@gmail.com")
    admin = login(client, monkeypatch, "admin@gmail.com")
    batch = client.post("/api/exports/batch", headers=member, files={
        "files": ("deck.pptx", make_pptx("batch"), PPTX_MIME)
    })
    pid = batch.json()["results"][0]["presentation_id"]
    assert db.get_export(settings.db_path, pid)["owner_subject"] == "subject-member@gmail.com"
    versions = f"/api/exports/{pid}/versions"
    second = {"file": ("second.pptx", make_pptx("second"), PPTX_MIME)}
    assert client.post(versions, headers=admin, files=second).status_code == 201
    fake_drive.fail_trash.add("id2")
    path = f"/api/library/{pid}"
    assert client.delete(path, headers=member).status_code == 502
    assert fake_drive.trashed == ["id1"]
    assert client.get("/api/library", headers=member).json()["total"] == 1
    fake_drive.fail_trash.clear()
    assert client.delete(path, headers=member).status_code == 204
    assert fake_drive.trashed == ["id1", "id2"]
    assert client.post(versions, headers=admin, files=second).status_code == 404
    assert client.post(f"{versions}/{pid}/activate", headers=admin).status_code == 409


def test_only_admin_can_delete_previous_upload_without_owner(client, settings, fake_drive, monkeypatch):
    member = login(client, monkeypatch, "member@gmail.com")
    admin = login(client, monkeypatch, "admin@gmail.com")
    result = client.post("/api/exports", headers=admin, data={"title": "Старая"}, files={
        "file": ("old.pptx", make_pptx("old"), PPTX_MIME)
    })
    pid = result.json()["presentation_id"]
    with db.connect(settings.db_path) as c:
        c.execute("UPDATE exports SET owner_subject=NULL WHERE id=?", (pid,))
    assert client.delete(f"/api/library/{pid}", headers=member).status_code == 403
    assert client.delete(f"/api/library/{pid}", headers=admin).status_code == 204


def test_non_gmail_google_account_cannot_claim_admin_by_email(client, settings, monkeypatch):
    settings.auth_open_registration = True
    settings.auth_admin_emails = "someone@example.org"
    headers = login(client, monkeypatch, "someone@example.org")
    assert client.get("/api/auth/me", headers=headers).json()["role"] == "member"
    assert client.get("/api/exports", headers=headers).status_code == 403
