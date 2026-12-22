"""HTTP карточки балкона: роли, PDF, статусы, Excel, фильтр amo_deal_id."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from app.core.settings import get_settings
from app.main import create_app
from app.security.session import create_session_token
from core import kp_db_schema
from tests.helpers.auth_fixtures import patch_auth_users
from tests.helpers.csrf import CsrfAwareTestClient

API = "/api/v1/balcony-cards"
PDF_BYTES = b"%PDF-1.4 balcony-card"
JPEG_BYTES = b"\xff\xd8\xff\xe0" + b"\x00" * 16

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
    {
        "id": 3,
        "username": "prod_user",
        "role": "production",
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


@pytest.fixture()
def client(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> CsrfAwareTestClient:
    db_path = tmp_path / "plita.db"
    storage = tmp_path / "balcony-cards"
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    monkeypatch.setenv("PLITA_DB_PATH", str(db_path))
    monkeypatch.setenv("BALCONY_CARDS_DIR", str(storage))
    get_settings.cache_clear()
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(str(db_path))
    patch_auth_users(monkeypatch, USERS)
    app = create_app()
    client = CsrfAwareTestClient(app)
    client.storage_dir = storage  # type: ignore[attr-defined]
    return client


def _admin() -> dict[str, str]:
    return _cookie(1, "admin", "admin")


def _manager() -> dict[str, str]:
    return _cookie(2, "manager", "manager_a")


def _production() -> dict[str, str]:
    return _cookie(3, "production", "prod_user")


def _create_card(client: CsrfAwareTestClient, cookies: dict[str, str], **payload) -> dict:
    body = {"title": "МКД11", **payload}
    response = client.post(API, json=body, cookies=cookies)
    assert response.status_code == 201, response.text
    return response.json()


def test_unauthenticated_list_is_401(client: CsrfAwareTestClient) -> None:
    response = client.get(API)
    assert response.status_code == 401


def test_t10_production_list_is_403(client: CsrfAwareTestClient) -> None:
    response = client.get(API, cookies=_production())
    assert response.status_code == 403


def test_manager_creates_card(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _manager(), amo_deal_id="  42 ")
    assert card["status"] == "draft"
    assert card["amo_deal_id"] == "42"
    listed = client.get(API, cookies=_manager())
    assert listed.status_code == 200
    assert listed.json()[0]["id"] == card["id"]


def test_t19_filter_by_amo_deal_id(client: CsrfAwareTestClient) -> None:
    _create_card(client, _manager(), title="A", amo_deal_id="100")
    _create_card(client, _manager(), title="B", amo_deal_id="200")
    found = client.get(API, params={"amo_deal_id": "100"}, cookies=_manager())
    assert [row["title"] for row in found.json()] == ["A"]
    empty = client.get(API, params={"amo_deal_id": ""}, cookies=_manager())
    assert len(empty.json()) == 2


def test_missing_card_is_404(client: CsrfAwareTestClient) -> None:
    response = client.get(f"{API}/999", cookies=_admin())
    assert response.status_code == 404


def test_t8_manager_pdf_and_amo_patch(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _manager())
    upload = client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("kit.pdf", PDF_BYTES, "application/pdf")},
        cookies=_manager(),
    )
    assert upload.status_code == 200, upload.text
    forbidden = client.patch(
        f"{API}/{card['id']}",
        json={"items": [{"mark_name": "X", "qty": 1, "concrete_m3": 0.5}]},
        cookies=_manager(),
    )
    assert forbidden.status_code == 403
    patched = client.patch(
        f"{API}/{card['id']}",
        json={"amo_deal_id": "321"},
        cookies=_manager(),
    )
    assert patched.status_code == 200
    assert patched.json()["amo_deal_id"] == "321"


def test_t9_admin_saves_composition(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _admin())
    response = client.patch(
        f"{API}/{card['id']}",
        json={
            "concrete_class": "30Г",
            "items": [
                {
                    "mark_name": "БП-1-1",
                    "qty": 6,
                    "concrete_m3": 0.58,
                    "qty_by_row": {"15": 2.36},
                }
            ],
        },
        cookies=_admin(),
    )
    assert response.status_code == 200, response.text
    body = response.json()
    assert body["items"][0]["mark_name"] == "БП-1-1"
    assert body["qty_sum"] == 6


def test_t11_jpeg_upload_is_400(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _manager())
    response = client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("photo.jpg", JPEG_BYTES, "image/jpeg")},
        cookies=_manager(),
    )
    assert response.status_code == 400


def test_empty_pdf_is_400(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _manager())
    response = client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("empty.pdf", b"", "application/pdf")},
        cookies=_manager(),
    )
    assert response.status_code == 400


def test_download_pdf_uses_original_name(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _manager())
    client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("чертёж.pdf", PDF_BYTES, "application/pdf")},
        cookies=_manager(),
    )
    response = client.get(f"{API}/{card['id']}/drawing", cookies=_manager())
    assert response.status_code == 200
    assert response.headers["content-type"].startswith("application/pdf")
    assert "filename*=UTF-8''" in response.headers["content-disposition"]
    assert response.content.startswith(b"%PDF")


def _ready_card(client: CsrfAwareTestClient) -> dict:
    card = _create_card(client, _admin())
    client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("kit.pdf", PDF_BYTES, "application/pdf")},
        cookies=_admin(),
    )
    client.patch(
        f"{API}/{card['id']}",
        json={
            "concrete_class": "30Г",
            "items": [
                {"mark_name": "БП-1-1", "qty": 1, "concrete_m3": 0.58},
            ]
        },
        cookies=_admin(),
    )
    return card


def test_t18_manager_cannot_replace_pdf_on_review(client: CsrfAwareTestClient) -> None:
    card = _ready_card(client)
    review = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "on_review"},
        cookies=_admin(),
    )
    assert review.status_code == 200, review.text
    denied = client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("new.pdf", PDF_BYTES, "application/pdf")},
        cookies=_manager(),
    )
    assert denied.status_code == 403
    current = client.get(f"{API}/{card['id']}", cookies=_manager())
    assert current.json()["status"] == "on_review"


def test_manager_cannot_change_status(client: CsrfAwareTestClient) -> None:
    card = _ready_card(client)
    response = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "on_review"},
        cookies=_manager(),
    )
    assert response.status_code == 403


def test_t12_confirm_without_pdf_is_422(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _admin())
    client.patch(
        f"{API}/{card['id']}",
        json={"items": [{"mark_name": "БП-1-1", "qty": 1, "concrete_m3": 0.5}]},
        cookies=_admin(),
    )
    # draft → confirmed is not a legal jump
    jumped = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "confirmed"},
        cookies=_admin(),
    )
    assert jumped.status_code == 422
    review = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "on_review"},
        cookies=_admin(),
    )
    assert review.status_code == 422


def test_t17_zero_qty_saved_and_review_blocked(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _admin())
    saved = client.patch(
        f"{API}/{card['id']}",
        json={"items": [{"mark_name": "ПБ10", "qty": 0, "concrete_m3": 0.86}]},
        cookies=_admin(),
    )
    assert saved.status_code == 200
    assert saved.json()["items"][0]["qty"] == 0
    negative = client.patch(
        f"{API}/{card['id']}",
        json={"items": [{"mark_name": "ПБ10", "qty": -1, "concrete_m3": 0.86}]},
        cookies=_admin(),
    )
    assert negative.status_code == 422
    client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("kit.pdf", PDF_BYTES, "application/pdf")},
        cookies=_admin(),
    )
    review = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "on_review"},
        cookies=_admin(),
    )
    assert review.status_code == 422
    export = client.get(f"{API}/{card['id']}/xlsx", cookies=_admin())
    assert export.status_code == 422


def test_t1_t14_xlsx_download(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _manager(), title="МКД11")
    empty = client.get(f"{API}/{card['id']}/xlsx", cookies=_manager())
    assert empty.status_code == 422
    client.patch(
        f"{API}/{card['id']}",
        json={
            "concrete_class": "30Г",
            "items": [{"mark_name": "БП-1-1", "qty": 6, "concrete_m3": 0.58}],
        },
        cookies=_admin(),
    )
    response = client.get(f"{API}/{card['id']}/xlsx", cookies=_manager())
    assert response.status_code == 200, response.text
    assert "filename*=UTF-8''" in response.headers["content-disposition"]
    workbook = load_workbook(BytesIO(response.content))
    assert "1 вид бетона" in workbook.sheetnames
    assert str(workbook["1 вид бетона"]["H124"].value).startswith("=")
    assert "price" not in response.headers.get("content-type", "")


def test_manager_amo_patch_outside_draft_is_403(client: CsrfAwareTestClient) -> None:
    card = _ready_card(client)
    client.post(
        f"{API}/{card['id']}/status",
        json={"status": "on_review"},
        cookies=_admin(),
    )
    response = client.patch(
        f"{API}/{card['id']}",
        json={"amo_deal_id": "1"},
        cookies=_manager(),
    )
    assert response.status_code == 403


def test_xlsx_forbidden_for_production(client: CsrfAwareTestClient) -> None:
    card = _ready_card(client)
    response = client.get(f"{API}/{card['id']}/xlsx", cookies=_production())
    assert response.status_code == 403


def test_invalid_json_patch_is_422(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _admin())
    response = client.patch(
        f"{API}/{card['id']}",
        content=b"{not-json",
        headers={"Content-Type": "application/json"},
        cookies=_admin(),
    )
    assert response.status_code == 422


def test_duplicate_embeds_are_422(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _admin())
    response = client.patch(
        f"{API}/{card['id']}",
        json={
            "embeds": [
                {"template_row": 85, "name": "МН-1"},
                {"template_row": 85, "name": "МН-2"},
            ]
        },
        cookies=_admin(),
    )
    assert response.status_code == 422


def test_missing_concrete_class_blocks_review_and_xlsx(client: CsrfAwareTestClient) -> None:
    card = _create_card(client, _admin())
    client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("kit.pdf", PDF_BYTES, "application/pdf")},
        cookies=_admin(),
    )
    client.patch(
        f"{API}/{card['id']}",
        json={"items": [{"mark_name": "БП-1-1", "qty": 1, "concrete_m3": 0.58}]},
        cookies=_admin(),
    )
    review = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "on_review"},
        cookies=_admin(),
    )
    assert review.status_code == 422
    export = client.get(f"{API}/{card['id']}/xlsx", cookies=_admin())
    assert export.status_code == 422


def test_confirm_requires_drawing_file_on_disk(client: CsrfAwareTestClient) -> None:
    card = _ready_card(client)
    review = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "on_review"},
        cookies=_admin(),
    )
    assert review.status_code == 200, review.text
    drawing = client.storage_dir / str(card["id"]) / "drawing.pdf"  # type: ignore[attr-defined]
    drawing.unlink()
    confirm = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "confirmed"},
        cookies=_admin(),
    )
    assert confirm.status_code == 422
    current = client.get(f"{API}/{card['id']}", cookies=_admin())
    assert current.json()["status"] == "on_review"
    assert current.json()["has_drawing"] is False


def test_header_patch_resets_confirmed_amo_only_keeps_confirmed(
    client: CsrfAwareTestClient,
) -> None:
    card = _ready_card(client)
    client.post(f"{API}/{card['id']}/status", json={"status": "on_review"}, cookies=_admin())
    confirmed = client.post(
        f"{API}/{card['id']}/status",
        json={"status": "confirmed"},
        cookies=_admin(),
    )
    assert confirmed.status_code == 200, confirmed.text
    amo_only = client.patch(
        f"{API}/{card['id']}",
        json={"amo_deal_id": "555"},
        cookies=_admin(),
    )
    assert amo_only.status_code == 200, amo_only.text
    assert amo_only.json()["status"] == "confirmed"
    assert amo_only.json()["amo_deal_id"] == "555"
    header = client.patch(
        f"{API}/{card['id']}",
        json={"title": "МКД11-правка", "customer_name": "Клиент"},
        cookies=_admin(),
    )
    assert header.status_code == 200, header.text
    assert header.json()["status"] == "draft"
    assert header.json()["title"] == "МКД11-правка"


def test_manager_pdf_on_confirmed_is_403_even_if_file_missing(
    client: CsrfAwareTestClient,
) -> None:
    card = _ready_card(client)
    client.post(f"{API}/{card['id']}/status", json={"status": "on_review"}, cookies=_admin())
    client.post(f"{API}/{card['id']}/status", json={"status": "confirmed"}, cookies=_admin())
    drawing = client.storage_dir / str(card["id"]) / "drawing.pdf"  # type: ignore[attr-defined]
    drawing.unlink()
    denied = client.post(
        f"{API}/{card['id']}/drawing",
        files={"file": ("new.pdf", PDF_BYTES, "application/pdf")},
        cookies=_manager(),
    )
    assert denied.status_code == 403
    current = client.get(f"{API}/{card['id']}", cookies=_manager())
    assert current.json()["status"] == "confirmed"


def test_download_uses_legacy_app_data_pdf(
    client: CsrfAwareTestClient,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from app.services import balcony_card_service as svc_mod

    card = _create_card(client, _manager())
    legacy_root = tmp_path / "legacy-balcony-cards"
    monkeypatch.setattr(svc_mod, "legacy_balcony_cards_storage_dir", lambda: legacy_root)
    legacy_file = legacy_root / str(card["id"]) / "drawing.pdf"
    legacy_file.parent.mkdir(parents=True)
    legacy_file.write_bytes(PDF_BYTES)
    from app.repositories.balcony_card_repository import BalconyCardRepository
    from app.core.settings import get_settings as _settings

    BalconyCardRepository(str(_settings().plita_db_path)).set_drawing(
        card["id"],
        drawing_filename="legacy.pdf",
        drawing_path=f".app_data/balcony-cards/{card['id']}/drawing.pdf",
        updated_by=2,
        now="2026-12-22T12:00:00",
    )
    response = client.get(f"{API}/{card['id']}/drawing", cookies=_manager())
    assert response.status_code == 200
    assert response.content.startswith(b"%PDF")
