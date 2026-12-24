"""HTTP markup and slice of a balcony card PDF. Manual crop stays available."""

from __future__ import annotations

from pathlib import Path

import pytest

from app.core.settings import get_settings
from app.main import create_app
from app.security.session import create_session_token
from core import kp_db_schema
from tests.helpers.auth_fixtures import patch_auth_users
from tests.helpers.balcony_pdf_synth import build_synthetic_balcony_pdf, dejavu_available
from tests.helpers.csrf import CsrfAwareTestClient

API = "/api/v1/balcony-cards"
PNG_BYTES = b"\x89PNG\r\n\x1a\n" + b"\x00" * 16

USERS = [
    {
        "id": 1,
        "username": "admin",
        "role": "admin",
        "manager_id": None,
        "is_active": 1,
        "created_at": "2026-01-01 00:00:00",
        "session_version": 0,
    },
    {
        "id": 2,
        "username": "manager_a",
        "role": "manager",
        "manager_id": None,
        "is_active": 1,
        "created_at": "2026-01-01 00:00:00",
        "session_version": 0,
    },
]

pytestmark = pytest.mark.skipif(not dejavu_available(), reason="DejaVuSans.ttf is required")


def _cookie(user_id: int, role: str, username: str) -> dict[str, str]:
    return {
        "app_session": create_session_token(
            {"id": user_id, "username": username, "role": role, "sv": 0},
            ttl_seconds=300,
        )
    }


@pytest.fixture()
def client(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> CsrfAwareTestClient:
    db_path = tmp_path / "plita.db"
    storage = tmp_path / "balcony-cards"
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    monkeypatch.setenv("PLITA_DB_PATH", str(db_path))
    monkeypatch.setenv("BALCONY_CARDS_DIR", str(storage))
    monkeypatch.setenv("OCR_EXTERNAL_ENABLED", "false")
    get_settings.cache_clear()
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(str(db_path))
    patch_auth_users(monkeypatch, USERS)

    def _forbid_ocr(*_args, **_kwargs):
        raise AssertionError("PDF slice must not call Yandex OCR")

    monkeypatch.setattr(
        "app.services.balcony_card_ocr_service.recognize_table_image",
        _forbid_ocr,
    )
    app = create_app()
    return CsrfAwareTestClient(app)


def _admin() -> dict[str, str]:
    return _cookie(1, "admin", "admin")


def _manager() -> dict[str, str]:
    return _cookie(2, "manager_a", "manager_a")


def _card_with_pdf(client: CsrfAwareTestClient, tmp_path: Path) -> dict:
    created = client.post(API, json={"title": "Синтетика"}, cookies=_admin())
    assert created.status_code == 201, created.text
    card = created.json()
    pdf_path = build_synthetic_balcony_pdf(tmp_path / "kit.pdf")
    uploaded = client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("kit.pdf", pdf_path.read_bytes(), "application/pdf")},
        cookies=_admin(),
    )
    assert uploaded.status_code == 200, uploaded.text
    return uploaded.json()


def test_manager_cannot_slice_pdf(client: CsrfAwareTestClient, tmp_path: Path) -> None:
    card = _card_with_pdf(client, tmp_path)
    response = client.post(f"{API}/{card['id']}/pdf-slice", cookies=_manager())
    assert response.status_code == 403


def test_admin_slice_creates_spec_steel_crops_without_ocr(
    client: CsrfAwareTestClient,
    tmp_path: Path,
) -> None:
    card = _card_with_pdf(client, tmp_path)
    before = client.get(f"{API}/{card['id']}", cookies=_admin())
    assert before.status_code == 200
    sliced = client.post(f"{API}/{card['id']}/pdf-slice", cookies=_admin())
    assert sliced.status_code == 200, sliced.text
    body = sliced.json()
    assert body["composition_unchanged"] is True
    roles = [page["role"] for page in body["pages"]]
    assert roles == ["skip", "both", "no_steel"]
    kinds = sorted(crop["kind"] for crop in body["crops"])
    assert kinds == ["spec", "spec", "steel"]
    assert all(crop["mark_hint"] is None for crop in body["crops"])
    after = client.get(f"{API}/{card['id']}", cookies=_admin())
    assert after.json()["items"] == before.json()["items"]
    layout = client.get(f"{API}/{card['id']}/pdf-layout", cookies=_manager())
    assert layout.status_code == 200
    assert [page["role"] for page in layout.json()["pages"]] == roles


def test_manual_crop_still_works_after_slice(client: CsrfAwareTestClient, tmp_path: Path) -> None:
    card = _card_with_pdf(client, tmp_path)
    sliced = client.post(f"{API}/{card['id']}/pdf-slice", cookies=_admin())
    assert sliced.status_code == 200, sliced.text
    uploaded = client.post(
        f"{API}/{card['id']}/crops",
        files={"file": ("manual.png", PNG_BYTES, "image/png")},
        data={"kind": "steel"},
        cookies=_admin(),
    )
    assert uploaded.status_code == 201, uploaded.text
    crops = client.get(f"{API}/{card['id']}/crops", cookies=_admin())
    assert crops.status_code == 200
    assert len(crops.json()) == 4
