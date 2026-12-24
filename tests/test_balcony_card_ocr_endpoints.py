"""HTTP OCR of a balcony crop: roles, format, OCR switch, composition stays."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from app.core.settings import get_settings
from app.main import create_app
from app.security.session import create_session_token
from core import kp_db_schema
from tests.helpers.auth_fixtures import patch_auth_users
from tests.helpers.csrf import CsrfAwareTestClient

API = "/api/v1/balcony-cards"
PNG_BYTES = b"\x89PNG\r\n\x1a\n" + b"\x00" * 16
PDF_BYTES = b"%PDF-1.4 balcony-crop"
JPEG_BYTES = b"\xff\xd8\xff\xe0" + b"\x00" * 16
SECRET = "endpoint-test-yandex-key-not-real"
FIXTURES = Path(__file__).resolve().parent / "fixtures" / "balcony_ocr"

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


def _cookie(user_id: int, role: str, username: str) -> dict[str, str]:
    return {
        "app_session": create_session_token(
            {"id": user_id, "username": username, "role": role, "sv": 0},
            ttl_seconds=300,
        )
    }


def _payload_from_grid(name: str) -> dict:
    grid = json.loads((FIXTURES / name).read_text(encoding="utf-8"))["grid"]
    cells = [
        {
            "rowIndex": row_idx,
            "columnIndex": col_idx,
            "rowSpan": 1,
            "columnSpan": 1,
            "text": text,
        }
        for row_idx, row in enumerate(grid)
        for col_idx, text in enumerate(row)
    ]
    return {
        "result": {
            "textAnnotation": {
                "tables": [
                    {
                        "rowCount": len(grid),
                        "columnCount": len(grid[0]),
                        "cells": cells,
                    }
                ]
            }
        }
    }


@pytest.fixture()
def client(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> CsrfAwareTestClient:
    db_path = tmp_path / "plita.db"
    storage = tmp_path / "balcony-cards"
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    monkeypatch.setenv("PLITA_DB_PATH", str(db_path))
    monkeypatch.setenv("BALCONY_CARDS_DIR", str(storage))
    monkeypatch.setenv("OCR_EXTERNAL_ENABLED", "true")
    monkeypatch.setenv("YANDEX_API_KEY", SECRET)
    get_settings.cache_clear()
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(str(db_path))
    patch_auth_users(monkeypatch, USERS)
    def _recognize(content, image_format):
        if image_format == "jpeg":
            return _payload_from_grid("mkd11_steel.json")
        return _payload_from_grid("mkd11_spec.json")

    monkeypatch.setattr(
        "app.services.balcony_card_ocr_service.recognize_table_image",
        _recognize,
    )
    monkeypatch.setattr(
        "core.balcony_ocr_yandex.recognize_table_image",
        _recognize,
    )
    app = create_app()
    return CsrfAwareTestClient(app)


def _admin() -> dict[str, str]:
    return _cookie(1, "admin", "admin")


def _manager() -> dict[str, str]:
    return _cookie(2, "manager_a", "manager_a")


def _create_card(client: CsrfAwareTestClient) -> dict:
    response = client.post(API, json={"title": "МКД11"}, cookies=_admin())
    assert response.status_code == 201, response.text
    return response.json()


def test_t10_manager_ocr_is_403(client: CsrfAwareTestClient) -> None:
    card = _create_card(client)
    response = client.post(
        f"{API}/{card['id']}/ocr",
        files={"file": ("steel.png", PNG_BYTES, "image/png")},
        data={"kind": "steel"},
        cookies=_manager(),
    )
    assert response.status_code == 403


def test_t11_png_accepted_pdf_rejected(client: CsrfAwareTestClient) -> None:
    card = _create_card(client)
    ok = client.post(
        f"{API}/{card['id']}/ocr",
        files={"file": ("steel.jpg", JPEG_BYTES, "image/jpeg")},
        data={"kind": "steel", "mark_hint": "БП-1-1"},
        cookies=_admin(),
    )
    assert ok.status_code == 200, ok.text
    body = ok.json()
    assert body["composition_unchanged"] is True
    assert body["items"][0]["qty_by_row"]["15"] == 2.36
    assert SECRET not in ok.text
    pdf = client.post(
        f"{API}/{card['id']}/ocr",
        files={"file": ("steel.pdf", PDF_BYTES, "application/pdf")},
        data={"kind": "steel"},
        cookies=_admin(),
    )
    assert pdf.status_code == 400


def test_t12_ocr_disabled_returns_503_manual_patch_works(
    client: CsrfAwareTestClient, monkeypatch: pytest.MonkeyPatch
) -> None:
    card = _create_card(client)
    monkeypatch.setenv("OCR_EXTERNAL_ENABLED", "false")
    get_settings.cache_clear()
    blocked = client.post(
        f"{API}/{card['id']}/ocr",
        files={"file": ("steel.png", PNG_BYTES, "image/png")},
        data={"kind": "steel"},
        cookies=_admin(),
    )
    assert blocked.status_code == 503
    crops = client.get(f"{API}/{card['id']}/crops", cookies=_admin())
    assert crops.status_code == 200
    assert crops.json() == []
    patched = client.patch(
        f"{API}/{card['id']}",
        json={"items": [{"mark_name": "БП-1-1", "qty": 6, "concrete_m3": 0.58}]},
        cookies=_admin(),
    )
    assert patched.status_code == 200, patched.text
    assert patched.json()["items"][0]["mark_name"] == "БП-1-1"


def test_t13_ocr_does_not_change_saved_composition(client: CsrfAwareTestClient) -> None:
    card = _create_card(client)
    saved = client.patch(
        f"{API}/{card['id']}",
        json={
            "items": [
                {
                    "mark_name": "БП-1-1",
                    "qty": 6,
                    "concrete_m3": 0.58,
                    "qty_by_row": {"15": 2.36, "25": 6.94},
                }
            ]
        },
        cookies=_admin(),
    )
    assert saved.status_code == 200, saved.text
    ocr = client.post(
        f"{API}/{card['id']}/ocr",
        files={"file": ("steel.jpg", JPEG_BYTES, "image/jpeg")},
        data={"kind": "steel"},
        cookies=_admin(),
    )
    assert ocr.status_code == 200, ocr.text
    after = client.get(f"{API}/{card['id']}", cookies=_admin())
    assert after.json()["items"][0]["qty_by_row"]["25"] == 6.94
    assert after.json()["items"][0]["concrete_m3"] == 0.58


def test_missing_yandex_key_is_503_without_secret(
    client: CsrfAwareTestClient, monkeypatch: pytest.MonkeyPatch
) -> None:
    card = _create_card(client)
    monkeypatch.setenv("YANDEX_API_KEY", "")
    get_settings.cache_clear()
    response = client.post(
        f"{API}/{card['id']}/ocr",
        files={"file": ("steel.png", PNG_BYTES, "image/png")},
        data={"kind": "steel"},
        cookies=_admin(),
    )
    assert response.status_code == 503
    assert SECRET not in response.text
    assert "Yandex" in response.text


def test_manager_crop_upload_and_apply_are_403(client: CsrfAwareTestClient) -> None:
    card = _create_card(client)
    upload = client.post(
        f"{API}/{card['id']}/crops",
        files={"file": ("spec.png", PNG_BYTES, "image/png")},
        data={"kind": "spec"},
        cookies=_manager(),
    )
    assert upload.status_code == 403
    stored = client.post(
        f"{API}/{card['id']}/ocr-stored",
        json={},
        cookies=_manager(),
    )
    assert stored.status_code == 403
    applied = client.post(
        f"{API}/{card['id']}/ocr-draft/apply",
        json={},
        cookies=_manager(),
    )
    assert applied.status_code == 403


def test_store_list_download_and_reocr_crop(client: CsrfAwareTestClient) -> None:
    card = _create_card(client)
    uploaded = client.post(
        f"{API}/{card['id']}/crops",
        files={"file": ("mkd11-steel.jpg", JPEG_BYTES, "image/jpeg")},
        data={"kind": "steel", "mark_hint": "БП-1-1"},
        cookies=_admin(),
    )
    assert uploaded.status_code == 201, uploaded.text
    crop = uploaded.json()
    assert crop["filename"] == "mkd11-steel.jpg"
    listed = client.get(f"{API}/{card['id']}/crops", cookies=_manager())
    assert listed.status_code == 200, listed.text
    assert listed.json()[0]["id"] == crop["id"]
    downloaded = client.get(
        f"{API}/{card['id']}/crops/{crop['id']}",
        cookies=_manager(),
    )
    assert downloaded.status_code == 200
    assert downloaded.content.startswith(b"\xff\xd8\xff")
    first = client.post(
        f"{API}/{card['id']}/ocr-stored",
        json={"crop_ids": [crop["id"]]},
        cookies=_admin(),
    )
    assert first.status_code == 200, first.text
    second = client.post(
        f"{API}/{card['id']}/ocr-stored",
        json={"crop_ids": [crop["id"]]},
        cookies=_admin(),
    )
    assert second.status_code == 200, second.text
    assert second.json()["items"][0]["qty_by_row"]["15"] == 2.36
    assert SECRET not in second.text


def test_combined_draft_and_apply_keep_saved_composition(client: CsrfAwareTestClient) -> None:
    card = _create_card(client)
    saved = client.patch(
        f"{API}/{card['id']}",
        json={
            "items": [
                {
                    "mark_name": "БП-1-1",
                    "qty": 6,
                    "concrete_m3": 0.58,
                    "qty_by_row": {"15": 1.11},
                }
            ]
        },
        cookies=_admin(),
    )
    assert saved.status_code == 200, saved.text
    spec = client.post(
        f"{API}/{card['id']}/crops",
        files={"file": ("spec.png", PNG_BYTES, "image/png")},
        data={"kind": "spec", "mark_hint": "БП-1-1"},
        cookies=_admin(),
    )
    steel = client.post(
        f"{API}/{card['id']}/crops",
        files={"file": ("steel.jpg", JPEG_BYTES, "image/jpeg")},
        data={"kind": "steel", "mark_hint": "БП-1-1"},
        cookies=_admin(),
    )
    assert spec.status_code == 201, spec.text
    assert steel.status_code == 201, steel.text
    draft = client.post(
        f"{API}/{card['id']}/ocr-stored",
        json={},
        cookies=_admin(),
    )
    assert draft.status_code == 200, draft.text
    body = draft.json()
    assert body["items"][0]["concrete_m3"] == 0.58
    assert body["items"][0]["qty_by_row"]["15"] == 2.36
    assert any(flag["code"] == "mass_mismatch" for flag in body["flags"])
    applied = client.post(
        f"{API}/{card['id']}/ocr-draft/apply",
        json={},
        cookies=_admin(),
    )
    assert applied.status_code == 200, applied.text
    assert applied.json()["composition_unchanged"] is True
    after = client.get(f"{API}/{card['id']}", cookies=_admin())
    assert after.json()["items"][0]["qty_by_row"]["15"] == 1.11
    assert after.json()["status"] == "draft"
    fetched = client.get(f"{API}/{card['id']}/ocr-draft", cookies=_manager())
    assert fetched.status_code == 200
    assert fetched.json()["items"][0]["concrete_m3"] == 0.58


def test_delete_crop_admin_ok_manager_403(client: CsrfAwareTestClient) -> None:
    card = _create_card(client)
    uploaded = client.post(
        f"{API}/{card['id']}/crops",
        files={"file": ("spec.png", PNG_BYTES, "image/png")},
        data={"kind": "spec"},
        cookies=_admin(),
    )
    assert uploaded.status_code == 201, uploaded.text
    crop_id = uploaded.json()["id"]
    forbidden = client.delete(f"{API}/{card['id']}/crops/{crop_id}", cookies=_manager())
    assert forbidden.status_code == 403
    listed = client.get(f"{API}/{card['id']}/crops", cookies=_admin())
    assert listed.json()[0]["id"] == crop_id
    deleted = client.delete(f"{API}/{card['id']}/crops/{crop_id}", cookies=_admin())
    assert deleted.status_code == 204
    empty = client.get(f"{API}/{card['id']}/crops", cookies=_admin())
    assert empty.json() == []
