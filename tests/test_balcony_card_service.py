"""Сервис карточки балкона: создание, список, состав, статусы, Excel."""

from __future__ import annotations

from pathlib import Path

import pytest

from app.schemas.balcony_card import (
    BalconyCardAdminPatch,
    BalconyCardCreate,
    BalconyCardEmbedIn,
    BalconyCardItemIn,
    BalconyCardManagerPatch,
)
from app.services.balcony_card_service import (
    BalconyCardForbiddenError,
    BalconyCardNotFoundError,
    BalconyCardService,
    BalconyCardValidationError,
)
from core import kp_db_schema

ADMIN = {"id": 1, "username": "admin", "role": "admin"}
MANAGER = {"id": 2, "username": "manager", "role": "manager"}
PDF_BYTES = b"%PDF-1.4 test balcony drawing"


@pytest.fixture()
def service(tmp_path: Path) -> BalconyCardService:
    db_path = str(tmp_path / "plita.db")
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    return BalconyCardService(db_path=db_path, storage_dir=tmp_path / "balcony-cards")


def _create(service: BalconyCardService, **kwargs) -> object:
    payload = BalconyCardCreate(title=kwargs.pop("title", "МКД11"), **kwargs)
    return service.create(payload, MANAGER)


def test_create_draft_and_list(service: BalconyCardService) -> None:
    card = _create(service, amo_deal_id="  555  ", customer_name="Клиент")
    assert card.status == "draft"
    assert card.created_by == MANAGER["id"]
    assert card.amo_deal_id == "555"
    listed = service.list_cards()
    assert len(listed) == 1
    assert listed[0].title == "МКД11"
    assert listed[0].has_drawing is False


def test_empty_title_rejected() -> None:
    with pytest.raises(Exception):
        BalconyCardCreate(title="   ")


def test_filter_amo_deal_id_exact_after_strip(service: BalconyCardService) -> None:
    _create(service, title="A", amo_deal_id="100")
    _create(service, title="B", amo_deal_id="200")
    found = service.list_cards(" 100 ")
    assert [item.title for item in found] == ["A"]
    all_cards = service.list_cards("  ")
    assert len(all_cards) == 2


def test_get_missing_card(service: BalconyCardService) -> None:
    with pytest.raises(BalconyCardNotFoundError):
        service.get(999)


def test_manager_patches_amo_only_in_draft(service: BalconyCardService) -> None:
    card = _create(service)
    updated = service.patch_manager(
        card.id,
        BalconyCardManagerPatch(amo_deal_id="777"),
        MANAGER,
    )
    assert updated.amo_deal_id == "777"


def test_admin_saves_composition_including_zero_qty(service: BalconyCardService) -> None:
    card = _create(service)
    saved = service.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            concrete_class="30Г",
            concrete_label="Бетон В30 F200 W6",
            items=[
                BalconyCardItemIn(
                    mark_name="БП-1-1",
                    qty=6,
                    concrete_m3=0.58,
                    qty_by_row={15: 2.36, 25: 6.94},
                ),
                BalconyCardItemIn(mark_name="ПБ10", qty=0, concrete_m3=0.86),
            ],
            embeds=[BalconyCardEmbedIn(template_row=85, name="МН-1", unit_price=None)],
        ),
        ADMIN,
    )
    assert saved.concrete_class == "30Г"
    assert saved.items[1].qty == 0
    assert saved.qty_sum == 6
    assert saved.embeds[0].name == "МН-1"


def test_unknown_concrete_class_rejected() -> None:
    with pytest.raises(Exception):
        BalconyCardAdminPatch(concrete_class="99")


def test_negative_qty_rejected() -> None:
    with pytest.raises(Exception):
        BalconyCardItemIn(mark_name="X", qty=-1, concrete_m3=0.5)


def test_more_than_fifty_marks_rejected() -> None:
    items = [
        BalconyCardItemIn(mark_name=f"М{i}", qty=1, concrete_m3=0.1) for i in range(51)
    ]
    with pytest.raises(Exception):
        BalconyCardAdminPatch(items=items)


def test_composition_after_confirm_returns_draft(service: BalconyCardService) -> None:
    card = _create(service)
    service.save_drawing(card.id, filename="kit.pdf", content=PDF_BYTES, user=MANAGER)
    service.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            items=[BalconyCardItemIn(mark_name="БП-1-1", qty=1, concrete_m3=0.5)]
        ),
        ADMIN,
    )
    service.patch_admin(
        card.id,
        BalconyCardAdminPatch(concrete_class="30Г"),
        ADMIN,
    )
    service.change_status(card.id, "on_review", ADMIN)
    service.change_status(card.id, "confirmed", ADMIN)
    reverted = service.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            items=[BalconyCardItemIn(mark_name="БП-1-1", qty=2, concrete_m3=0.5)]
        ),
        ADMIN,
    )
    assert reverted.status == "draft"
    assert reverted.items[0].qty == 2


def test_review_requires_pdf_and_qty_sum(service: BalconyCardService) -> None:
    card = _create(service)
    service.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            items=[BalconyCardItemIn(mark_name="БП-1-1", qty=0, concrete_m3=0.5)]
        ),
        ADMIN,
    )
    with pytest.raises(BalconyCardValidationError):
        service.change_status(card.id, "on_review", ADMIN)
    service.save_drawing(card.id, filename="kit.pdf", content=PDF_BYTES, user=MANAGER)
    with pytest.raises(BalconyCardValidationError):
        service.change_status(card.id, "on_review", ADMIN)


def test_manager_cannot_change_status(service: BalconyCardService) -> None:
    card = _create(service)
    with pytest.raises(BalconyCardForbiddenError):
        service.change_status(card.id, "on_review", MANAGER)


def test_export_rejects_zero_qty_sum(service: BalconyCardService) -> None:
    card = _create(service)
    with pytest.raises(BalconyCardValidationError):
        service.export_xlsx(card.id)
    service.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            items=[BalconyCardItemIn(mark_name="ПБ10", qty=0, concrete_m3=0.86)]
        ),
        ADMIN,
    )
    with pytest.raises(BalconyCardValidationError):
        service.export_xlsx(card.id)


def test_export_writes_zero_qty_mark_when_sum_positive(service: BalconyCardService) -> None:
    from io import BytesIO

    from openpyxl import load_workbook

    card = _create(service, title="Ярпрофит")
    service.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            concrete_class="30Г",
            items=[
                BalconyCardItemIn(mark_name="ПБ12", qty=2, concrete_m3=0.5),
                BalconyCardItemIn(mark_name="ПБ10", qty=0, concrete_m3=0.86),
            ]
        ),
        ADMIN,
    )
    payload, filename = service.export_xlsx(card.id)
    assert filename == "Ярпрофит.xlsx"
    sheet = load_workbook(BytesIO(payload))["1 вид бетона"]
    assert sheet["G5"].value == "ПБ12"
    assert sheet["I5"].value == "ПБ10"
    assert sheet["J4"].value == 0
    assert str(sheet["H124"].value).startswith("=")


def _ready_for_review(service: BalconyCardService):
    card = _create(service)
    service.save_drawing(card.id, filename="kit.pdf", content=PDF_BYTES, user=MANAGER)
    service.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            concrete_class="30Г",
            items=[BalconyCardItemIn(mark_name="БП-1-1", qty=1, concrete_m3=0.5)],
        ),
        ADMIN,
    )
    return card


def test_header_patch_on_confirmed_returns_draft(service: BalconyCardService) -> None:
    card = _ready_for_review(service)
    service.change_status(card.id, "on_review", ADMIN)
    service.change_status(card.id, "confirmed", ADMIN)
    kept = service.patch_admin(
        card.id,
        BalconyCardAdminPatch(amo_deal_id="777"),
        ADMIN,
    )
    assert kept.status == "confirmed"
    reverted = service.patch_admin(
        card.id,
        BalconyCardAdminPatch(title="Новое имя", comment="правка"),
        ADMIN,
    )
    assert reverted.status == "draft"
    assert reverted.title == "Новое имя"


def test_confirm_requires_pdf_file_on_disk(service: BalconyCardService) -> None:
    card = _ready_for_review(service)
    service.change_status(card.id, "on_review", ADMIN)
    drawing = service.storage_dir / str(card.id) / "drawing.pdf"
    drawing.unlink()
    with pytest.raises(BalconyCardValidationError):
        service.change_status(card.id, "confirmed", ADMIN)
    assert service.get(card.id).has_drawing is False


def test_missing_concrete_class_blocks_review(service: BalconyCardService) -> None:
    card = _create(service)
    service.save_drawing(card.id, filename="kit.pdf", content=PDF_BYTES, user=MANAGER)
    service.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            items=[BalconyCardItemIn(mark_name="БП-1-1", qty=1, concrete_m3=0.5)]
        ),
        ADMIN,
    )
    with pytest.raises(BalconyCardValidationError):
        service.change_status(card.id, "on_review", ADMIN)
    with pytest.raises(BalconyCardValidationError):
        service.export_xlsx(card.id)


def test_duplicate_embed_rows_rejected(service: BalconyCardService) -> None:
    card = _create(service)
    with pytest.raises(Exception):
        BalconyCardAdminPatch(
            embeds=[
                BalconyCardEmbedIn(template_row=85, name="A"),
                BalconyCardEmbedIn(template_row=85, name="B"),
            ]
        )
    with pytest.raises(BalconyCardValidationError):
        service.patch_admin(
            card.id,
            BalconyCardAdminPatch.model_construct(
                embeds=[
                    BalconyCardEmbedIn(template_row=85, name="A"),
                    BalconyCardEmbedIn(template_row=85, name="B"),
                ]
            ),
            ADMIN,
        )


def test_download_falls_back_to_legacy_storage(
    service: BalconyCardService,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from app.services import balcony_card_service as svc_mod

    card = _create(service)
    legacy_root = tmp_path / "legacy-balcony-cards"
    monkeypatch.setattr(svc_mod, "legacy_balcony_cards_storage_dir", lambda: legacy_root)
    legacy_file = legacy_root / str(card.id) / "drawing.pdf"
    legacy_file.parent.mkdir(parents=True)
    legacy_file.write_bytes(PDF_BYTES)
    service.repo.set_drawing(
        card.id,
        drawing_filename="legacy.pdf",
        drawing_path=f".app_data/balcony-cards/{card.id}/drawing.pdf",
        updated_by=MANAGER["id"],
        now="2026-12-22T12:00:00",
    )
    path, filename = service.drawing_file(card.id)
    assert path == legacy_file.resolve()
    assert filename == "legacy.pdf"
    assert service.get(card.id).has_drawing is True


def test_storage_dir_follows_settings(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from app.core.settings import get_settings
    from app.services.balcony_card_service import balcony_cards_storage_dir
    from core.config.settings import PROJECT_ROOT

    monkeypatch.delenv("BALCONY_CARDS_DIR", raising=False)
    get_settings.cache_clear()
    assert balcony_cards_storage_dir() == PROJECT_ROOT / ".app_data" / "balcony-cards"

    target = tmp_path / "persist-balcony-cards"
    monkeypatch.setenv("BALCONY_CARDS_DIR", str(target))
    get_settings.cache_clear()
    assert balcony_cards_storage_dir() == target
    get_settings.cache_clear()
