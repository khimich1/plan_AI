"""Balcony card use cases: draft, PDF, composition, statuses, Excel export."""

from __future__ import annotations

import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

from app.core.settings import get_settings
from app.repositories.auth_repository import AuthRepository
from app.repositories.balcony_card_repository import BalconyCardRepository
from app.schemas.balcony_card import (
    BalconyCardAdminPatch,
    BalconyCardCreate,
    BalconyCardDetail,
    BalconyCardEmbedOut,
    BalconyCardItemOut,
    BalconyCardListItem,
    BalconyCardManagerPatch,
)
from core.balcony_card_xlsx import (
    CONCRETE_CLASSES,
    BalconyCardExport,
    BalconyCardXlsxError,
    BalconyExportEmbed,
    BalconyExportItem,
    fill_balcony_template,
    safe_xlsx_filename,
)
from core.config.settings import PROJECT_ROOT

_STATUS_TRANSITIONS = {
    ("draft", "on_review"),
    ("on_review", "confirmed"),
    ("on_review", "draft"),
}
# amo_deal_id is search metadata and is not written into the Excel template.
_CONFIRMED_RESET_HEADER_KEYS = frozenset(
    {
        "title",
        "customer_name",
        "comment",
        "concrete_class",
        "concrete_label",
    }
)


class BalconyCardError(Exception):
    """Base error for balcony card operations."""


class BalconyCardNotFoundError(BalconyCardError):
    """Card id does not exist."""


class BalconyCardValidationError(BalconyCardError):
    """Input or status transition is not allowed."""


class BalconyCardForbiddenError(BalconyCardError):
    """Role or status does not allow the action."""


def balcony_cards_storage_dir() -> Path:
    return Path(get_settings().balcony_cards_dir)


def legacy_balcony_cards_storage_dir() -> Path:
    """Local s1 uploads lived under PROJECT_ROOT/.app_data before Docker used /data."""
    return PROJECT_ROOT / ".app_data" / "balcony-cards"


class BalconyCardService:
    def __init__(
        self,
        *,
        db_path: str | None = None,
        storage_dir: Path | None = None,
        repository: BalconyCardRepository | None = None,
    ) -> None:
        settings = get_settings()
        self.db_path = db_path or str(settings.plita_db_path)
        self.storage_dir = Path(storage_dir) if storage_dir else balcony_cards_storage_dir()
        self.repo = repository or BalconyCardRepository(self.db_path)
        self._users = AuthRepository(self.db_path)

    def create(self, payload: BalconyCardCreate, user: dict[str, Any]) -> BalconyCardDetail:
        card_id = self.repo.create(
            title=payload.title,
            customer_name=payload.customer_name,
            comment=payload.comment,
            amo_deal_id=payload.amo_deal_id,
            created_by=int(user["id"]),
            now=_now(),
        )
        return self.get(card_id)

    def list_cards(self, amo_deal_id: str | None = None) -> list[BalconyCardListItem]:
        needle = (amo_deal_id or "").strip() or None
        rows = self.repo.list_cards(needle)
        return [
            BalconyCardListItem(
                id=int(row["id"]),
                title=row["title"],
                customer_name=row["customer_name"],
                amo_deal_id=row["amo_deal_id"],
                status=row["status"],
                updated_at=row["updated_at"],
                has_drawing=self._drawing_exists(int(row["id"])),
            )
            for row in rows
        ]

    def get(self, card_id: int) -> BalconyCardDetail:
        card = self._require_card(card_id)
        items = [
            BalconyCardItemOut(
                id=item["id"],
                sort_order=item["sort_order"],
                mark_name=item["mark_name"],
                qty=item["qty"],
                concrete_m3=item["concrete_m3"],
                qty_by_row=item["qty_by_row"],
            )
            for item in card["items"]
        ]
        embeds = [
            BalconyCardEmbedOut(
                template_row=embed["template_row"],
                name=embed["name"],
                unit_price=embed["unit_price"],
            )
            for embed in card["embeds"]
        ]
        return BalconyCardDetail(
            id=int(card["id"]),
            title=card["title"],
            customer_name=card["customer_name"],
            comment=card["comment"],
            amo_deal_id=card["amo_deal_id"],
            status=card["status"],
            concrete_class=card["concrete_class"],
            concrete_label=card["concrete_label"],
            drawing_filename=card["drawing_filename"],
            has_drawing=self._drawing_exists(int(card["id"])),
            created_by=int(card["created_by"]),
            updated_by=None if card["updated_by"] is None else int(card["updated_by"]),
            updated_by_name=self._username(
                None if card["updated_by"] is None else int(card["updated_by"])
            ),
            created_at=card["created_at"],
            updated_at=card["updated_at"],
            qty_sum=sum(item.qty for item in items),
            items=items,
            embeds=embeds,
        )

    def patch_manager(
        self,
        card_id: int,
        payload: BalconyCardManagerPatch,
        user: dict[str, Any],
    ) -> BalconyCardDetail:
        card = self._require_card(card_id)
        if card["status"] != "draft":
            raise BalconyCardForbiddenError("Менеджер правит номер сделки только в черновике.")
        self.repo.update_header(
            card_id,
            fields={"amo_deal_id": payload.amo_deal_id},
            updated_by=int(user["id"]),
            now=_now(),
        )
        return self.get(card_id)

    def patch_admin(
        self,
        card_id: int,
        payload: BalconyCardAdminPatch,
        user: dict[str, Any],
    ) -> BalconyCardDetail:
        card = self._require_card(card_id)
        header = _admin_header_fields(payload)
        if payload.items is None and payload.embeds is None:
            if header:
                new_status = None
                if card["status"] == "confirmed" and _header_resets_confirmed(header):
                    new_status = "draft"
                self.repo.update_header(
                    card_id,
                    fields=header,
                    updated_by=int(user["id"]),
                    now=_now(),
                    status=new_status,
                )
            return self.get(card_id)
        items = payload.items if payload.items is not None else _items_from_card(card)
        embeds = payload.embeds if payload.embeds is not None else _embeds_from_card(card)
        _assert_unique_embed_rows(embeds)
        if payload.concrete_class is not None and payload.concrete_class not in CONCRETE_CLASSES:
            raise BalconyCardValidationError("Неизвестный класс бетона.")
        new_status = "draft" if card["status"] == "confirmed" else card["status"]
        try:
            self.repo.replace_composition(
                card_id,
                header=header,
                items=[
                    {
                        "sort_order": index,
                        "mark_name": item.mark_name,
                        "qty": item.qty,
                        "concrete_m3": item.concrete_m3,
                        "qty_by_row": item.qty_by_row,
                    }
                    for index, item in enumerate(items, start=1)
                ],
                embeds=[
                    {
                        "template_row": embed.template_row,
                        "name": embed.name,
                        "unit_price": embed.unit_price,
                    }
                    for embed in embeds
                ],
                updated_by=int(user["id"]),
                now=_now(),
                status=new_status,
            )
        except sqlite3.IntegrityError as exc:
            raise BalconyCardValidationError("Некорректный состав карточки.") from exc
        return self.get(card_id)

    def save_drawing(
        self,
        card_id: int,
        *,
        filename: str,
        content: bytes,
        user: dict[str, Any],
    ) -> BalconyCardDetail:
        card = self._require_card(card_id)
        role = user.get("role")
        if role == "manager" and card["status"] != "draft":
            raise BalconyCardForbiddenError("Менеджер кладёт PDF только в черновик.")
        stored_name = _safe_original_filename(filename)
        target = self._drawing_path(card_id)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content)
        new_status = card["status"]
        if role == "admin" and card["status"] in {"on_review", "confirmed"}:
            new_status = "draft"
        self.repo.set_drawing(
            card_id,
            drawing_filename=stored_name,
            drawing_path=f"balcony-cards/{int(card_id)}/drawing.pdf",
            updated_by=int(user["id"]),
            now=_now(),
            status=new_status,
        )
        return self.get(card_id)

    def drawing_file(self, card_id: int) -> tuple[Path, str]:
        card = self._require_card(card_id)
        path = self._existing_drawing_file(card_id)
        if path is None:
            raise BalconyCardNotFoundError("PDF не найден.")
        filename = card["drawing_filename"] or "drawing.pdf"
        return path, filename

    def reopen_draft_if_locked(self, card_id: int, user: dict[str, Any]) -> None:
        """Crop upload or OCR on review/confirmed returns the card to draft, like a composition edit."""
        card = self._require_card(card_id)
        if user.get("role") == "admin" and card["status"] in {"on_review", "confirmed"}:
            self.repo.set_status(
                card_id,
                status="draft",
                updated_by=int(user["id"]),
                now=_now(),
            )

    def crop_file_path(self, card_id: int, crop_id: int, image_format: str) -> Path:
        return _safe_crop_file(self.storage_dir, card_id, crop_id, image_format)

    def change_status(
        self,
        card_id: int,
        new_status: str,
        user: dict[str, Any],
    ) -> BalconyCardDetail:
        if user.get("role") != "admin":
            raise BalconyCardForbiddenError("Статус меняет только admin.")
        card = self._require_card(card_id)
        current = card["status"]
        if (current, new_status) not in _STATUS_TRANSITIONS:
            raise BalconyCardValidationError("Такой переход статуса недопустим.")
        if new_status in {"on_review", "confirmed"}:
            self._assert_ready_for_review(card)
        if new_status == "confirmed":
            self._assert_ready_for_confirm(card)
        self.repo.set_status(
            card_id,
            status=new_status,
            updated_by=int(user["id"]),
            now=_now(),
        )
        return self.get(card_id)

    def export_xlsx(self, card_id: int) -> tuple[bytes, str]:
        card = self._require_card(card_id)
        if not card["items"] or sum(int(item["qty"]) for item in card["items"]) < 1:
            raise BalconyCardValidationError(
                "Выгрузка Excel возможна, когда сумма количеств марок не меньше 1."
            )
        self._assert_concrete_class(card)
        export = BalconyCardExport(
            title=card["title"],
            customer_name=card["customer_name"],
            concrete_class=card["concrete_class"],
            concrete_label=card["concrete_label"],
            items=[
                BalconyExportItem(
                    mark_name=item["mark_name"],
                    qty=int(item["qty"]),
                    concrete_m3=float(item["concrete_m3"]),
                    qty_by_row={int(k): float(v) for k, v in item["qty_by_row"].items()},
                )
                for item in card["items"]
            ],
            embeds=[
                BalconyExportEmbed(
                    template_row=int(embed["template_row"]),
                    name=embed["name"],
                    unit_price=embed["unit_price"],
                )
                for embed in card["embeds"]
            ],
        )
        try:
            payload = fill_balcony_template(export)
        except BalconyCardXlsxError as exc:
            raise BalconyCardValidationError(str(exc)) from exc
        return payload, safe_xlsx_filename(card["title"])

    def _require_card(self, card_id: int) -> dict[str, Any]:
        card = self.repo.get_card(card_id)
        if card is None:
            raise BalconyCardNotFoundError("Карточка не найдена.")
        return card

    def _drawing_path(self, card_id: int) -> Path:
        return _safe_drawing_file(self.storage_dir, card_id)

    def _legacy_drawing_path(self, card_id: int) -> Path | None:
        legacy_root = legacy_balcony_cards_storage_dir()
        try:
            if legacy_root.resolve() == self.storage_dir.resolve():
                return None
        except OSError:
            return None
        return _safe_drawing_file(legacy_root, card_id)

    def _existing_drawing_file(self, card_id: int) -> Path | None:
        primary = self._drawing_path(card_id)
        if primary.is_file():
            return primary
        legacy = self._legacy_drawing_path(card_id)
        if legacy is not None and legacy.is_file():
            return legacy
        return None

    def _drawing_exists(self, card_id: int) -> bool:
        return self._existing_drawing_file(card_id) is not None

    def _username(self, user_id: int | None) -> str | None:
        if user_id is None:
            return None
        try:
            user = self._users.get_user_by_id(int(user_id))
        except Exception:
            return None
        if not user:
            return None
        name = str(user.get("username") or "").strip()
        return name or None

    def _assert_concrete_class(self, card: dict[str, Any]) -> None:
        value = str(card.get("concrete_class") or "").strip()
        if value not in CONCRETE_CLASSES:
            raise BalconyCardValidationError(
                "Нужен класс бетона из списка: 15, 20, 22.5, 25, 30Р, 30Г, 40Г."
            )

    def _assert_drawing_on_disk(self, card: dict[str, Any], *, action: str) -> None:
        if not self._drawing_exists(int(card["id"])):
            raise BalconyCardValidationError(f"Для {action} нужен PDF чертежа.")

    def _assert_ready_for_review(self, card: dict[str, Any]) -> None:
        self._assert_drawing_on_disk(card, action="проверки")
        self._assert_concrete_class(card)
        if sum(int(item["qty"]) for item in card["items"]) < 1:
            raise BalconyCardValidationError(
                "Для проверки сумма количеств марок должна быть не меньше 1."
            )

    def _assert_ready_for_confirm(self, card: dict[str, Any]) -> None:
        self._assert_drawing_on_disk(card, action="подтверждения")
        self._assert_concrete_class(card)
        for item in card["items"]:
            if not str(item["mark_name"] or "").strip():
                raise BalconyCardValidationError("У марки должно быть имя.")
            if float(item["concrete_m3"]) <= 0:
                raise BalconyCardValidationError("Объём бетона марки должен быть больше нуля.")


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _header_resets_confirmed(header: dict[str, Any]) -> bool:
    return any(key in header for key in _CONFIRMED_RESET_HEADER_KEYS)


def _assert_unique_embed_rows(embeds: list[Any]) -> None:
    rows = [int(embed.template_row) for embed in embeds]
    if len(rows) != len(set(rows)):
        raise BalconyCardValidationError("Строки закладных не должны повторяться.")


def _safe_drawing_file(storage_dir: Path, card_id: int) -> Path:
    card_dir = (storage_dir / str(int(card_id))).resolve()
    storage_root = storage_dir.resolve()
    if not _is_relative_to(card_dir, storage_root):
        raise BalconyCardValidationError("Некорректный путь хранения PDF.")
    target = (card_dir / "drawing.pdf").resolve()
    if not _is_relative_to(target, card_dir):
        raise BalconyCardValidationError("Некорректный путь хранения PDF.")
    return target


def _safe_crop_file(storage_dir: Path, card_id: int, crop_id: int, image_format: str) -> Path:
    ext = ".png" if image_format == "png" else ".jpg"
    crops_dir = (storage_dir / str(int(card_id)) / "crops").resolve()
    storage_root = storage_dir.resolve()
    if not _is_relative_to(crops_dir, storage_root):
        raise BalconyCardValidationError("Некорректный путь хранения кропа.")
    target = (crops_dir / f"{int(crop_id)}{ext}").resolve()
    if not _is_relative_to(target, crops_dir):
        raise BalconyCardValidationError("Некорректный путь хранения кропа.")
    return target


def _admin_header_fields(payload: BalconyCardAdminPatch) -> dict[str, Any]:
    fields: dict[str, Any] = {}
    for key in (
        "title",
        "customer_name",
        "comment",
        "amo_deal_id",
        "concrete_class",
        "concrete_label",
    ):
        value = getattr(payload, key)
        if value is not None or key in payload.model_fields_set:
            fields[key] = value
    if "title" in fields and not fields["title"]:
        raise BalconyCardValidationError("Название карточки обязательно.")
    return fields


def _items_from_card(card: dict[str, Any]):
    from app.schemas.balcony_card import BalconyCardItemIn

    return [
        BalconyCardItemIn(
            mark_name=item["mark_name"],
            qty=item["qty"],
            concrete_m3=item["concrete_m3"],
            qty_by_row=item["qty_by_row"],
        )
        for item in card["items"]
    ]


def _embeds_from_card(card: dict[str, Any]):
    from app.schemas.balcony_card import BalconyCardEmbedIn

    return [
        BalconyCardEmbedIn(
            template_row=embed["template_row"],
            name=embed["name"],
            unit_price=embed["unit_price"],
        )
        for embed in card["embeds"]
    ]


def _safe_original_filename(original: str | None) -> str:
    raw = (original or "").strip()
    base = Path(raw).name if raw else "drawing.pdf"
    if ".." in base or "/" in base or "\\" in base:
        base = "drawing.pdf"
    if not base.lower().endswith(".pdf"):
        base = f"{Path(base).stem or 'drawing'}.pdf"
    return base


def safe_crop_filename(original: str | None, image_format: str) -> str:
    ext = ".png" if image_format == "png" else ".jpg"
    raw = (original or "").strip()
    base = Path(raw).name if raw else f"crop{ext}"
    if ".." in base or "/" in base or "\\" in base:
        base = f"crop{ext}"
    stem = Path(base).stem or "crop"
    return f"{stem}{ext}"


def _is_relative_to(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False
