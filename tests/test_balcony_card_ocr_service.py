"""Yandex table client and balcony OCR service: no live network, no composition write."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from app.core.settings import get_settings
from app.schemas.balcony_card import BalconyCardAdminPatch, BalconyCardCreate, BalconyCardItemIn
from app.services.balcony_card_ocr_service import (
    BalconyCardOcrService,
    BalconyOcrDisabledError,
    BalconyOcrKeyMissingError,
)
from app.services.balcony_card_service import BalconyCardForbiddenError, BalconyCardService
from core import kp_db_schema
from core.balcony_ocr_yandex import YandexTableOcrError, recognize_table_image

FIXTURES = Path(__file__).resolve().parent / "fixtures" / "balcony_ocr"
PNG_BYTES = b"\x89PNG\r\n\x1a\n" + b"\x00" * 16
ADMIN = {"id": 1, "username": "admin", "role": "admin"}
MANAGER = {"id": 2, "username": "manager", "role": "manager"}
SECRET = "unit-test-yandex-key-not-real"


def _payload_from_grid(name: str) -> dict:
    grid = json.loads((FIXTURES / name).read_text(encoding="utf-8"))["grid"]
    cells = []
    for row_idx, row in enumerate(grid):
        for col_idx, text in enumerate(row):
            cells.append(
                {
                    "rowIndex": row_idx,
                    "columnIndex": col_idx,
                    "rowSpan": 1,
                    "columnSpan": 1,
                    "text": text,
                }
            )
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
def cards(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> BalconyCardService:
    db_path = str(tmp_path / "plita.db")
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    monkeypatch.setenv("OCR_EXTERNAL_ENABLED", "true")
    monkeypatch.setenv("YANDEX_API_KEY", SECRET)
    get_settings.cache_clear()
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    return BalconyCardService(db_path=db_path, storage_dir=tmp_path / "balcony-cards")


def test_recognize_table_sends_model_table_and_hides_key(monkeypatch: pytest.MonkeyPatch) -> None:
    captured: dict = {}

    class _Resp:
        status_code = 200

        def json(self) -> dict:
            return {"result": {"textAnnotation": {"tables": []}}}

    def _post(url, json=None, headers=None, timeout=None):  # noqa: A002
        captured["url"] = url
        captured["json"] = json
        captured["headers"] = headers
        captured["timeout"] = timeout
        return _Resp()

    monkeypatch.setenv("YANDEX_API_KEY", SECRET)
    get_settings.cache_clear()
    monkeypatch.setattr("core.balcony_ocr_yandex.requests.post", _post)
    recognize_table_image(PNG_BYTES, image_format="png")
    assert captured["json"]["model"] == "table"
    assert captured["json"]["mimeType"] == "PNG"
    assert captured["headers"]["Authorization"].startswith("Api-Key ")
    assert SECRET not in json.dumps(captured["json"])


def test_recognize_error_does_not_include_key(monkeypatch: pytest.MonkeyPatch) -> None:
    class _Resp:
        status_code = 401

        def json(self) -> dict:
            return {"message": "denied"}

    monkeypatch.setenv("YANDEX_API_KEY", SECRET)
    get_settings.cache_clear()
    monkeypatch.setattr(
        "core.balcony_ocr_yandex.requests.post",
        lambda *args, **kwargs: _Resp(),
    )
    with pytest.raises(YandexTableOcrError) as exc:
        recognize_table_image(PNG_BYTES, image_format="png")
    assert SECRET not in str(exc.value)


def test_ocr_does_not_overwrite_saved_composition(cards: BalconyCardService) -> None:
    card = cards.create(BalconyCardCreate(title="МКД11"), ADMIN)
    cards.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            items=[
                BalconyCardItemIn(
                    mark_name="БП-1-1",
                    qty=6,
                    concrete_m3=0.58,
                    qty_by_row={15: 2.36},
                )
            ]
        ),
        ADMIN,
    )
    ocr = BalconyCardOcrService(
        cards,
        recognize=lambda content, image_format: _payload_from_grid("mkd11_spec.json"),
    )
    draft = ocr.recognize_crop(
        card.id,
        content=PNG_BYTES,
        image_format="png",
        kind="spec",
        mark_hint="БП-1-1",
        user=ADMIN,
    )
    saved = cards.get(card.id)
    assert draft.composition_unchanged is True
    assert saved.items[0].qty_by_row[15] == 2.36
    assert saved.items[0].concrete_m3 == 0.58
    assert any(flag.code == "mass_mismatch" for flag in draft.flags)
    dumped = draft.model_dump_json()
    assert SECRET not in dumped


def test_manager_cannot_run_ocr(cards: BalconyCardService) -> None:
    card = cards.create(BalconyCardCreate(title="МКД11"), MANAGER)
    ocr = BalconyCardOcrService(cards, recognize=lambda *args, **kwargs: {})
    with pytest.raises(BalconyCardForbiddenError):
        ocr.recognize_crop(
            card.id,
            content=PNG_BYTES,
            image_format="png",
            kind="steel",
            mark_hint=None,
            user=MANAGER,
        )


def test_crop_path_stays_inside_card_dir(cards: BalconyCardService, tmp_path: Path) -> None:
    card = cards.create(BalconyCardCreate(title="МКД11"), ADMIN)
    ocr = BalconyCardOcrService(cards, recognize=lambda *args, **kwargs: {})
    crop = ocr.save_crop(
        card.id,
        content=PNG_BYTES,
        image_format="png",
        kind="steel",
        mark_hint="БП-1-1",
        filename="../../steel.png",
        user=ADMIN,
    )
    stored = cards.crop_file_path(card.id, crop.id, "png")
    crops_root = (tmp_path / "balcony-cards" / str(card.id) / "crops").resolve()
    assert stored.resolve().is_relative_to(crops_root)
    assert stored.is_file()
    assert stored.name == f"{crop.id}.png"
    assert crop.filename == "steel.png"
    drawing = tmp_path / "balcony-cards" / str(card.id) / "drawing.pdf"
    assert not drawing.exists()


def test_reocr_stored_crop_without_reupload(cards: BalconyCardService) -> None:
    card = cards.create(BalconyCardCreate(title="МКД11"), ADMIN)
    calls = {"n": 0}

    def _recognize(content, image_format):
        calls["n"] += 1
        return _payload_from_grid("mkd11_steel.json")

    ocr = BalconyCardOcrService(cards, recognize=_recognize)
    crop = ocr.save_crop(
        card.id,
        content=PNG_BYTES,
        image_format="png",
        kind="steel",
        mark_hint="БП-1-1",
        filename="steel.png",
        user=ADMIN,
    )
    first = ocr.recognize_stored(card.id, crop_ids=[crop.id], user=ADMIN)
    second = ocr.recognize_stored(card.id, crop_ids=[crop.id], user=ADMIN)
    assert calls["n"] == 2
    assert first.items[0].qty_by_row[15] == 2.36
    assert second.items[0].qty_by_row[26] == 11.80
    path, filename, _media = ocr.crop_file(card.id, crop.id)
    assert path.is_file()
    assert filename == "steel.png"


def test_combined_spec_and_steel_draft(cards: BalconyCardService) -> None:
    card = cards.create(BalconyCardCreate(title="МКД11"), ADMIN)

    def _recognize(content, image_format):
        if image_format == "jpeg":
            return _payload_from_grid("mkd11_steel.json")
        return _payload_from_grid("mkd11_spec.json")

    ocr = BalconyCardOcrService(cards, recognize=_recognize)
    spec = ocr.save_crop(
        card.id,
        content=PNG_BYTES,
        image_format="png",
        kind="spec",
        mark_hint="БП-1-1",
        filename="spec.png",
        user=ADMIN,
    )
    steel = ocr.save_crop(
        card.id,
        content=b"\xff\xd8\xff\xe0" + b"\x00" * 16,
        image_format="jpeg",
        kind="steel",
        mark_hint="БП-1-1",
        filename="steel.jpg",
        user=ADMIN,
    )
    ocr.recognize_stored(card.id, crop_ids=[spec.id], user=ADMIN)
    draft = ocr.recognize_stored(card.id, crop_ids=[steel.id], user=ADMIN)
    item = draft.items[0]
    assert item.concrete_m3 == 0.58
    assert item.qty_by_row[15] == 2.36
    assert item.qty_by_row[26] == 11.80
    assert item.mass_kg_ocr == 14.50
    assert any(flag.code == "mass_mismatch" for flag in draft.flags)
    stored = ocr.get_draft(card.id)
    assert stored.items[0].concrete_m3 == 0.58
    assert SECRET not in stored.model_dump_json()


def test_apply_does_not_write_composition(cards: BalconyCardService) -> None:
    card = cards.create(BalconyCardCreate(title="МКД11"), ADMIN)
    cards.patch_admin(
        card.id,
        BalconyCardAdminPatch(
            items=[
                BalconyCardItemIn(
                    mark_name="БП-1-1",
                    qty=6,
                    concrete_m3=0.58,
                    qty_by_row={15: 2.36},
                )
            ]
        ),
        ADMIN,
    )
    ocr = BalconyCardOcrService(
        cards,
        recognize=lambda content, image_format: _payload_from_grid("mkd11_steel.json"),
    )
    crop = ocr.save_crop(
        card.id,
        content=PNG_BYTES,
        image_format="png",
        kind="steel",
        mark_hint=None,
        filename="steel.png",
        user=ADMIN,
    )
    ocr.recognize_stored(card.id, crop_ids=[crop.id], user=ADMIN)
    applied = ocr.apply_draft(card.id, ADMIN)
    saved = cards.get(card.id)
    assert applied.composition_unchanged is True
    assert applied.status_unchanged is True
    assert saved.items[0].qty_by_row[15] == 2.36
    assert 26 not in saved.items[0].qty_by_row
    assert saved.status == "draft"


def test_ocr_disabled_and_missing_key(
    cards: BalconyCardService, monkeypatch: pytest.MonkeyPatch
) -> None:
    card = cards.create(BalconyCardCreate(title="МКД11"), ADMIN)
    ocr = BalconyCardOcrService(cards, recognize=lambda *args, **kwargs: {})
    monkeypatch.setenv("OCR_EXTERNAL_ENABLED", "false")
    get_settings.cache_clear()
    with pytest.raises(BalconyOcrDisabledError):
        ocr.recognize_crop(
            card.id,
            content=PNG_BYTES,
            image_format="png",
            kind="steel",
            mark_hint=None,
            user=ADMIN,
        )
    assert ocr.list_crops(card.id) == []
    monkeypatch.setenv("OCR_EXTERNAL_ENABLED", "true")
    monkeypatch.setenv("YANDEX_API_KEY", "")
    get_settings.cache_clear()
    with pytest.raises(BalconyOcrKeyMissingError):
        ocr.recognize_crop(
            card.id,
            content=PNG_BYTES,
            image_format="png",
            kind="steel",
            mark_hint=None,
            user=ADMIN,
        )
    assert ocr.list_crops(card.id) == []


def test_spec_and_steel_of_different_marks_are_not_glued(cards: BalconyCardService) -> None:
    card = cards.create(BalconyCardCreate(title="Смесь"), ADMIN)

    def _recognize(content, image_format):
        if image_format == "jpeg":
            return _payload_from_grid("yar_pb1_steel.json")
        return _payload_from_grid("mkd11_spec.json")

    ocr = BalconyCardOcrService(cards, recognize=_recognize)
    spec = ocr.save_crop(
        card.id,
        content=PNG_BYTES,
        image_format="png",
        kind="spec",
        mark_hint=None,
        filename="spec.png",
        user=ADMIN,
    )
    steel = ocr.save_crop(
        card.id,
        content=b"\xff\xd8\xff\xe0" + b"\x00" * 16,
        image_format="jpeg",
        kind="steel",
        mark_hint=None,
        filename="steel.jpg",
        user=ADMIN,
    )
    ocr.recognize_stored(card.id, crop_ids=[spec.id], user=ADMIN)
    draft = ocr.recognize_stored(card.id, crop_ids=[steel.id], user=ADMIN)
    marks = {item.mark_name: item for item in draft.items}
    assert "БП-1-1" in marks
    assert "ПБ1" in marks
    assert marks["БП-1-1"].concrete_m3 == 0.58
    assert marks["ПБ1"].concrete_m3 is None
    assert marks["ПБ1"].qty_by_row[13] == 2.0
    assert 13 not in marks["БП-1-1"].qty_by_row
    assert any(flag.code == "mark_mismatch" for flag in draft.flags)
    glued = [
        item
        for item in draft.items
        if item.concrete_m3 == 0.58 and item.qty_by_row.get(13) == 2.0
    ]
    assert glued == []


def test_delete_crop_admin_ok_manager_forbidden(cards: BalconyCardService, tmp_path: Path) -> None:
    card = cards.create(BalconyCardCreate(title="МКД11"), ADMIN)
    ocr = BalconyCardOcrService(cards, recognize=lambda *args, **kwargs: {})
    crop = ocr.save_crop(
        card.id,
        content=PNG_BYTES,
        image_format="png",
        kind="steel",
        mark_hint="БП-1-1",
        filename="steel.png",
        user=ADMIN,
    )
    stored = cards.crop_file_path(card.id, crop.id, "png")
    crops_root = (tmp_path / "balcony-cards" / str(card.id) / "crops").resolve()
    assert stored.resolve().is_relative_to(crops_root)
    with pytest.raises(BalconyCardForbiddenError):
        ocr.delete_crop(card.id, crop.id, MANAGER)
    assert stored.is_file()
    ocr.delete_crop(card.id, crop.id, ADMIN)
    assert not stored.exists()
    assert ocr.list_crops(card.id) == []


def test_empty_folder_id_is_not_sent_and_andex_typo_is_ignored(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    captured: dict = {}

    class _Resp:
        status_code = 200

        def json(self) -> dict:
            return {"result": {"textAnnotation": {"tables": []}}}

    def _post(url, json=None, headers=None, timeout=None):  # noqa: A002
        captured["headers"] = headers
        return _Resp()

    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    monkeypatch.setenv("YANDEX_API_KEY", SECRET)
    monkeypatch.setenv("YANDEX_FOLDER_ID", "")
    monkeypatch.setenv("ANDEX_FOLDER_ID", "typo-folder-must-not-be-read")
    get_settings.cache_clear()
    monkeypatch.setattr("core.balcony_ocr_yandex.requests.post", _post)
    recognize_table_image(PNG_BYTES, image_format="png")
    assert "x-folder-id" not in captured["headers"]
    assert get_settings().yandex_folder_id is None


def test_recognize_retries_http_429_without_logging_key(
    monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    calls = {"n": 0}

    class _Resp:
        def __init__(self, status_code: int) -> None:
            self.status_code = status_code

        def json(self) -> dict:
            return {"result": {"textAnnotation": {"tables": []}}}

    def _post(url, json=None, headers=None, timeout=None):  # noqa: A002
        calls["n"] += 1
        if calls["n"] == 1:
            return _Resp(429)
        return _Resp(200)

    monkeypatch.setenv("YANDEX_API_KEY", SECRET)
    get_settings.cache_clear()
    monkeypatch.setattr("core.balcony_ocr_yandex.requests.post", _post)
    monkeypatch.setattr("core.balcony_ocr_yandex.time.sleep", lambda _seconds: None)
    payload = recognize_table_image(PNG_BYTES, image_format="png")
    assert calls["n"] == 2
    assert payload["result"]["textAnnotation"]["tables"] == []
    assert SECRET not in caplog.text


def _payload_from_raw_grid(grid: list[list[str]]) -> dict:
    cells = []
    for row_idx, row in enumerate(grid):
        for col_idx, text in enumerate(row):
            cells.append(
                {
                    "rowIndex": row_idx,
                    "columnIndex": col_idx,
                    "rowSpan": 1,
                    "columnSpan": 1,
                    "text": text,
                }
            )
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


def test_suspect_and_unmarked_spec_are_not_glued_and_not_no_steel(
    cards: BalconyCardService,
) -> None:
    card = cards.create(BalconyCardCreate(title="ПБ3/ПБ9"), ADMIN)
    spec_pbz = [
        ["Наименование", "Кол.", "Масса ед., кг", "Примечание"],
        ["ПБЗ", "", "", ""],
        ["Бетон", "1,23", "м3", "m=3080кг"],
    ]
    steel_pbz = [
        ["Марка элемента", "A500C", "Всего"],
        ["", "Ø8", ""],
        ["Плита балконная ПБЗ", "33,55", "181,3"],
    ]
    spec_unmarked = [
        ["Наименование", "Кол.", "Масса ед., кг", "Примечание"],
        ["Сборочные единицы", "", "", ""],
        ["Бетон", "1,66", "м3", "m=4160кг"],
    ]
    steel_pb9 = [
        ["Марка элемента", "A500C", "Всего"],
        ["", "Ø8", ""],
        ["Плита балконная ПБ9", "43", "199,0"],
    ]
    payloads = {
        "spec-pbz": _payload_from_raw_grid(spec_pbz),
        "steel-pbz": _payload_from_raw_grid(steel_pbz),
        "spec-pb9": _payload_from_raw_grid(spec_unmarked),
        "steel-pb9": _payload_from_raw_grid(steel_pb9),
    }
    order = ["spec-pbz", "steel-pbz", "spec-pb9", "steel-pb9"]
    calls = {"n": 0}

    def _recognize(content, image_format):
        key = order[calls["n"]]
        calls["n"] += 1
        return payloads[key]

    ocr = BalconyCardOcrService(cards, recognize=_recognize)
    crops = []
    for kind, name in (
        ("spec", "spec-pbz.png"),
        ("steel", "steel-pbz.png"),
        ("spec", "spec-pb9.png"),
        ("steel", "steel-pb9.png"),
    ):
        crops.append(
            ocr.save_crop(
                card.id,
                content=PNG_BYTES,
                image_format="png",
                kind=kind,
                mark_hint=None,
                filename=name,
                user=ADMIN,
            )
        )
    draft = ocr.recognize_stored(card.id, crop_ids=[crop.id for crop in crops], user=ADMIN)
    codes = {flag.code for flag in draft.flags}
    marks = {item.mark_name for item in draft.items}
    assert "ПБ3" not in marks
    assert "ПБЗ" in marks
    assert "no_steel_schedule" not in codes
    assert "mark_ocr_suspect" in codes
    assert "unlinked_candidate" in codes
    assert "mark_link_failed" in codes
    glued = [
        item
        for item in draft.items
        if item.concrete_m3 == 1.66 and item.qty_by_row.get(25) == 43
    ]
    assert glued == []
    saved = cards.get(card.id)
    assert saved.items == []
