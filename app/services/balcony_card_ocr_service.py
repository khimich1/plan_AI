"""Balcony crop OCR: store crops, Yandex table → combined draft. Does not save composition."""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Any, Literal

from app.schemas.balcony_card import (
    BalconyCropOut,
    BalconyOcrApplyItemOut,
    BalconyOcrApplyOut,
    BalconyOcrDraftOut,
    BalconyOcrFlagOut,
    BalconyOcrItemOut,
)
from app.services.balcony_card_service import (
    BalconyCardForbiddenError,
    BalconyCardNotFoundError,
    BalconyCardService,
    safe_crop_filename,
)
from core.balcony_ocr_parser import (
    OcrDraft,
    OcrFlag,
    build_ocr_draft,
    classify_grid,
    normalize_mark,
    pick_spec_grid,
    pick_steel_grid,
    suspect_mark_of,
    table_mark_of,
)
from core.balcony_ocr_yandex import YandexTableOcrError, grids_from_payload, recognize_table_image
from core.config.settings import get_settings

CropKind = Literal["spec", "steel"]
OCR_ENGINE = "yandex-table"

MSG_OCR_DISABLED = (
    "Внешнее распознавание изображений (OCR) отключено. "
    "Заполните состав карточки вручную или включите OCR_EXTERNAL_ENABLED."
)
MSG_OCR_KEY_MISSING = "Ключ Yandex OCR не задан. Заполните состав карточки вручную."
MSG_OCR_UPSTREAM = "Yandex OCR вернул ошибку. Сохранённый состав не изменён."
MSG_OCR_NO_CROPS = "Нет сохранённых кропов для распознавания."


class BalconyOcrError(Exception):
    """Base OCR error for balcony cards."""


class BalconyOcrDisabledError(BalconyOcrError):
    """External OCR is switched off."""


class BalconyOcrKeyMissingError(BalconyOcrError):
    """YANDEX_API_KEY is empty."""


class BalconyOcrUpstreamError(BalconyOcrError):
    """Yandex call failed."""


class BalconyOcrValidationError(BalconyOcrError):
    """Crop payload is not acceptable."""


class BalconyCardOcrService:
    def __init__(
        self,
        cards: BalconyCardService,
        *,
        recognize=None,
    ) -> None:
        self.cards = cards
        self._recognize = recognize

    def save_crop(
        self,
        card_id: int,
        *,
        content: bytes,
        image_format: str,
        kind: str,
        mark_hint: str | None,
        filename: str | None,
        user: dict[str, Any],
    ) -> BalconyCropOut:
        self._require_admin(user, "Загрузка кропов доступна только администратору.")
        self.cards.get(card_id)
        kind_ok = _require_kind(kind)
        image_format = _require_image_format(image_format)
        stored_name = safe_crop_filename(filename, image_format)
        content_type = "image/png" if image_format == "png" else "image/jpeg"
        now = _now()
        crop_id = self.cards.repo.insert_crop(
            card_id=card_id,
            kind=kind_ok,
            mark_hint=_strip_hint(mark_hint),
            filename=stored_name,
            path="",
            content_type=content_type,
            created_by=int(user["id"]),
            now=now,
        )
        target = self.cards.crop_file_path(card_id, crop_id, image_format)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content)
        relative = f"balcony-cards/{int(card_id)}/crops/{int(crop_id)}{target.suffix}"
        self.cards.repo.set_crop_path(crop_id, relative)
        self.cards.reopen_draft_if_locked(card_id, user)
        return self._crop_out(self._require_crop(card_id, crop_id))

    def list_crops(self, card_id: int) -> list[BalconyCropOut]:
        self.cards.get(card_id)
        return [self._crop_out(row) for row in self.cards.repo.list_crops(card_id)]

    def crop_file(self, card_id: int, crop_id: int) -> tuple[Path, str, str]:
        crop = self._require_crop(card_id, crop_id)
        image_format = "png" if crop["content_type"] == "image/png" else "jpeg"
        path = self.cards.crop_file_path(card_id, crop_id, image_format)
        if not path.is_file():
            raise BalconyCardNotFoundError("Кроп не найден.")
        return path, crop["filename"], crop["content_type"]

    def delete_crop(self, card_id: int, crop_id: int, user: dict[str, Any]) -> None:
        self._require_admin(user, "Удаление кропов доступно только администратору.")
        crop = self._require_crop(card_id, crop_id)
        image_format = "png" if crop["content_type"] == "image/png" else "jpeg"
        path = self.cards.crop_file_path(card_id, crop_id, image_format)
        crops_root = path.parent.resolve()
        if path.resolve().is_relative_to(crops_root) and path.is_file():
            path.unlink()
        deleted = self.cards.repo.delete_crop(card_id, crop_id)
        if not deleted:
            raise BalconyCardNotFoundError("Кроп не найден.")
        self.cards.reopen_draft_if_locked(card_id, user)
        remaining = self.cards.repo.list_latest_ok_grids(card_id)
        if remaining:
            self._rebuild_combined_draft(card_id, user)
        else:
            self.cards.repo.save_ocr_draft(
                card_id,
                payload_json=BalconyOcrDraftOut(
                    items=[],
                    flags=[],
                    composition_unchanged=True,
                ).model_dump_json(),
                updated_by=int(user["id"]),
                now=_now(),
            )

    def recognize_crop(
        self,
        card_id: int,
        *,
        content: bytes,
        image_format: str,
        kind: CropKind,
        mark_hint: str | None,
        user: dict[str, Any],
        filename: str | None = None,
    ) -> BalconyOcrDraftOut:
        self._require_admin(user, "Распознавание кропов доступно только администратору.")
        self.cards.get(card_id)
        self._require_ocr_ready()
        crop = self.save_crop(
            card_id,
            content=content,
            image_format=image_format,
            kind=kind,
            mark_hint=mark_hint,
            filename=filename,
            user=user,
        )
        return self.recognize_stored(card_id, crop_ids=[crop.id], user=user)

    def recognize_stored(
        self,
        card_id: int,
        *,
        crop_ids: list[int] | None,
        user: dict[str, Any],
    ) -> BalconyOcrDraftOut:
        self._require_admin(user, "Распознавание кропов доступно только администратору.")
        self.cards.get(card_id)
        self._require_ocr_ready()
        crops = self._crops_for_ocr(card_id, crop_ids)
        if not crops:
            raise BalconyOcrValidationError(MSG_OCR_NO_CROPS)
        recognize = self._recognize or recognize_table_image
        for crop in crops:
            self._ocr_one_crop(card_id, crop, recognize)
        self.cards.reopen_draft_if_locked(card_id, user)
        draft = self._rebuild_combined_draft(card_id, user)
        # Saved composition is independent of OCR until admin PATCHes the form.
        _ = self.cards.get(card_id)
        return draft

    def get_draft(self, card_id: int) -> BalconyOcrDraftOut:
        self.cards.get(card_id)
        stored = self.cards.repo.get_ocr_draft(card_id)
        if stored is None:
            return BalconyOcrDraftOut(items=[], flags=[], composition_unchanged=True)
        payload = json.loads(stored["payload_json"])
        return _draft_from_payload(payload)

    def apply_draft(self, card_id: int, user: dict[str, Any]) -> BalconyOcrApplyOut:
        self._require_admin(user, "Применение черновика доступно только администратору.")
        card = self.cards.get(card_id)
        draft = self.get_draft(card_id)
        existing = {item.mark_name: item for item in card.items}
        items: list[BalconyOcrApplyItemOut] = []
        for draft_item in draft.items:
            saved = existing.get(draft_item.mark_name)
            concrete = draft_item.concrete_m3
            if concrete is None and saved is not None:
                concrete = saved.concrete_m3
            items.append(
                BalconyOcrApplyItemOut(
                    mark_name=draft_item.mark_name,
                    qty=saved.qty if saved is not None else 0,
                    concrete_m3=concrete,
                    qty_by_row=dict(draft_item.qty_by_row),
                )
            )
        _ = self.cards.get(card_id)
        return BalconyOcrApplyOut(
            items=items,
            flags=draft.flags,
            composition_unchanged=True,
            status_unchanged=True,
        )

    def _ocr_one_crop(self, card_id: int, crop: dict[str, Any], recognize) -> None:
        image_format = "png" if crop["content_type"] == "image/png" else "jpeg"
        path = self.cards.crop_file_path(card_id, int(crop["id"]), image_format)
        if not path.is_file():
            raise BalconyCardNotFoundError("Кроп не найден.")
        content = path.read_bytes()
        try:
            payload = recognize(content, image_format=image_format)
        except YandexTableOcrError as exc:
            self.cards.repo.insert_ocr_run(
                crop_id=int(crop["id"]),
                status="error",
                engine=OCR_ENGINE,
                grid_json=None,
                error_text=MSG_OCR_UPSTREAM,
                now=_now(),
            )
            raise BalconyOcrUpstreamError(MSG_OCR_UPSTREAM) from exc
        grids = grids_from_payload(payload)
        kind = crop["kind"]
        steel_grid = pick_steel_grid(grids) if kind == "steel" else None
        spec_grid = pick_spec_grid(grids) if kind == "spec" else None
        if kind == "steel" and steel_grid is None and grids:
            steel_grid = grids[0]
        if kind == "spec" and spec_grid is None and grids:
            spec_grid = grids[0]
        if steel_grid is None and spec_grid is None and grids:
            guessed = classify_grid(grids[0])
            if guessed == "steel":
                steel_grid = grids[0]
            else:
                spec_grid = grids[0]
        chosen = steel_grid if kind == "steel" else spec_grid
        grid_json = json.dumps(chosen or [], ensure_ascii=False)
        self.cards.repo.insert_ocr_run(
            crop_id=int(crop["id"]),
            status="ok",
            engine=OCR_ENGINE,
            grid_json=grid_json,
            error_text=None,
            now=_now(),
        )

    def _rebuild_combined_draft(self, card_id: int, user: dict[str, Any]) -> BalconyOcrDraftOut:
        rows = self.cards.repo.list_latest_ok_grids(card_id)
        buckets: dict[str, dict[str, Any]] = {}
        crop_ids: list[int] = []
        steel_crop_count = 0
        confirmed_steel_marks: list[str] = []
        for row in rows:
            grid = _grid_from_row(row)
            kind = row["kind"]
            steel_grid = grid if kind == "steel" else None
            spec_grid = grid if kind == "spec" else None
            table_mark = table_mark_of(steel_grid=steel_grid, spec_grid=spec_grid)
            suspect_mark = suspect_mark_of(steel_grid=steel_grid, spec_grid=spec_grid)
            hint = normalize_mark(row.get("mark_hint"))
            crop_id = int(row["crop_id"])
            if kind == "steel":
                steel_crop_count += 1
                if table_mark:
                    confirmed_steel_marks.append(table_mark)
            # Suspect OCR marks and missing marks stay unlinked until admin confirms.
            if table_mark:
                mark_key = table_mark
            elif suspect_mark:
                mark_key = f"crop-{crop_id}"
            else:
                mark_key = hint or f"crop-{crop_id}"
            bucket = buckets.setdefault(
                mark_key,
                {
                    "spec_grid": None,
                    "steel_grid": None,
                    "mark_hint": hint,
                    "table_mark": table_mark,
                    "suspect_mark": suspect_mark,
                    "crop_ids": [],
                },
            )
            if kind == "spec":
                bucket["spec_grid"] = spec_grid
            elif kind == "steel":
                bucket["steel_grid"] = steel_grid
            if table_mark:
                bucket["table_mark"] = table_mark
            if suspect_mark:
                bucket["suspect_mark"] = suspect_mark
            if hint and not bucket.get("mark_hint"):
                bucket["mark_hint"] = hint
            bucket["crop_ids"].append(crop_id)
            crop_ids.append(crop_id)

        parsed = OcrDraft()
        spec_marks = {
            key
            for key, bucket in buckets.items()
            if bucket["spec_grid"] and not str(key).startswith("crop-")
        }
        steel_marks = {
            key
            for key, bucket in buckets.items()
            if bucket["steel_grid"] and not str(key).startswith("crop-")
        }
        if spec_marks and steel_marks and spec_marks != steel_marks:
            parsed.flags.append(
                OcrFlag(
                    "mark_mismatch",
                    "Спецификация и ведомость разных марок не склеиваются. Сторона не выбирается.",
                    details={
                        "spec_marks": sorted(spec_marks),
                        "steel_marks": sorted(steel_marks),
                    },
                )
            )
        last_steel = None
        last_spec = None
        unpaired_steel_marks = sorted(
            {
                mark
                for mark in confirmed_steel_marks
                if mark not in spec_marks
            }
        )
        unpaired_steel_buckets = [
            bucket
            for bucket in buckets.values()
            if bucket["steel_grid"] is not None and bucket["spec_grid"] is None
        ]
        for bucket in buckets.values():
            has_spec = bucket["spec_grid"] is not None
            has_steel = bucket["steel_grid"] is not None
            # A sheet without a schedule keeps no_steel_schedule. A broken mark link
            # is flagged only when unmatched steel could belong to this spec.
            if has_spec and not has_steel:
                steel_link_failed = _spec_steel_link_failed(bucket, unpaired_steel_buckets)
            elif has_steel and not has_spec and not bucket.get("table_mark"):
                steel_link_failed = True
            else:
                steel_link_failed = False
            piece = build_ocr_draft(
                steel_grid=bucket["steel_grid"],
                spec_grid=bucket["spec_grid"],
                mark_hint=None if bucket.get("suspect_mark") else bucket.get("mark_hint"),
                steel_link_failed=steel_link_failed,
                unlinked_steel_candidates=unpaired_steel_marks or None,
            )
            parsed.items.extend(piece.items)
            parsed.flags.extend(piece.flags)
            if bucket["steel_grid"] is not None:
                last_steel = bucket["steel_grid"]
            if bucket["spec_grid"] is not None:
                last_spec = bucket["spec_grid"]
        if len(buckets) == 1:
            parsed.steel_grid = last_steel
            parsed.spec_grid = last_spec
        out = _draft_out(parsed, crop_ids)
        dumped = out.model_dump_json()
        self.cards.repo.save_ocr_draft(
            card_id,
            payload_json=dumped,
            updated_by=int(user["id"]),
            now=_now(),
        )
        return out

    def _crops_for_ocr(self, card_id: int, crop_ids: list[int] | None) -> list[dict[str, Any]]:
        stored = self.cards.repo.list_crops(card_id)
        if crop_ids is None:
            return stored
        wanted = {int(crop_id) for crop_id in crop_ids}
        selected = [crop for crop in stored if int(crop["id"]) in wanted]
        if len(selected) != len(wanted):
            raise BalconyCardNotFoundError("Кроп не найден.")
        return selected

    def _require_crop(self, card_id: int, crop_id: int) -> dict[str, Any]:
        self.cards.get(card_id)
        crop = self.cards.repo.get_crop(card_id, crop_id)
        if crop is None:
            raise BalconyCardNotFoundError("Кроп не найден.")
        return crop

    def _require_ocr_ready(self) -> None:
        settings = get_settings()
        if not settings.ocr_external_enabled:
            raise BalconyOcrDisabledError(MSG_OCR_DISABLED)
        if not (settings.yandex_api_key or "").strip():
            raise BalconyOcrKeyMissingError(MSG_OCR_KEY_MISSING)

    def _require_admin(self, user: dict[str, Any], message: str) -> None:
        if user.get("role") != "admin":
            raise BalconyCardForbiddenError(message)

    def _crop_out(self, row: dict[str, Any]) -> BalconyCropOut:
        return BalconyCropOut(
            id=int(row["id"]),
            kind=row["kind"],
            mark_hint=row["mark_hint"],
            filename=row["filename"],
            content_type=row["content_type"],
            created_at=row["created_at"],
        )


def _spec_steel_link_failed(
    bucket: dict[str, Any],
    unpaired_steel_buckets: list[dict[str, Any]],
) -> bool:
    if not unpaired_steel_buckets:
        return False
    spec_mark = bucket.get("table_mark")
    if bucket.get("suspect_mark") or not spec_mark:
        return True
    for steel_bucket in unpaired_steel_buckets:
        steel_mark = steel_bucket.get("table_mark")
        if steel_mark == spec_mark:
            return True
        if steel_mark:
            continue
        suspect = steel_bucket.get("suspect_mark")
        if not suspect:
            return True
        candidate = str(suspect).replace("З", "3").replace("з", "3").replace("Z", "3")
        if candidate == spec_mark:
            return True
    return False


def _draft_out(parsed: OcrDraft, crop_ids: list[int]) -> BalconyOcrDraftOut:
    return BalconyOcrDraftOut(
        items=[
            BalconyOcrItemOut(
                mark_name=item.mark_name,
                concrete_m3=item.concrete_m3,
                qty_by_row=item.qty_by_row,
                suggested_qty_by_row=item.suggested_qty_by_row,
                mass_kg_ocr=item.mass_kg_ocr,
            )
            for item in parsed.items
        ],
        flags=[
            BalconyOcrFlagOut(
                code=flag.code,
                message=flag.message,
                suggested_value=flag.suggested_value,
                details=flag.details,
            )
            for flag in parsed.flags
        ],
        steel_grid=parsed.steel_grid,
        spec_grid=parsed.spec_grid,
        composition_unchanged=True,
        crop_ids=crop_ids,
    )


def _draft_from_payload(payload: dict[str, Any]) -> BalconyOcrDraftOut:
    return BalconyOcrDraftOut.model_validate(payload)


def _grid_from_row(row: dict[str, Any] | None) -> list[list[str]] | None:
    if row is None or not row.get("grid_json"):
        return None
    grid = json.loads(row["grid_json"])
    if not grid:
        return None
    return grid


def _require_kind(kind: str) -> CropKind:
    if kind not in {"spec", "steel"}:
        raise BalconyOcrValidationError("Тип кропа должен быть spec или steel.")
    return kind  # type: ignore[return-value]


def _require_image_format(image_format: str) -> str:
    if image_format not in {"png", "jpeg"}:
        raise BalconyOcrValidationError("Нужен кроп PNG или JPEG.")
    return image_format


def _strip_hint(mark_hint: str | None) -> str | None:
    text = (mark_hint or "").strip()
    return text or None


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")
