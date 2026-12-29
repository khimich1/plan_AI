"""Цена и отказ по ячейке спроса: запись в прайс, пересчёт ждущих КП, переход в архив."""

from __future__ import annotations

import json
import logging
from typing import Any

from app.repositories.kp_repository import KpRepository
from app.services.draft_store import DraftStore
from app.services.guid_queue_sync import sync_guid_queue_with_kp
from core.price_validation import PriceValidationError, validate_unit_price
from core.catalog_price_demand import (
    STATE_OPEN,
    STATE_PRICED,
    STATE_PRICING,
    claim_open_cell,
    release_claimed_cell,
    DemandCell,
    cell_for_item,
    connect,
    detach_kp,
    get_cell,
    is_refused,
    list_open,
    mark_priced,
    mark_refused,
    open_cell,
    write_kind_price,
)
from core.commercial_pricing import has_unpriced_lines, lines_without_positive_price
from core.domain.enums import KpStatus
from core.kp_order_data import order_data_from_kp_info
from core.kp_price_recalc import line_matches_cell, unit_price_for_line

logger = logging.getLogger(__name__)

REFUSED_NOTICE = "завод не производит"


class CatalogPriceDemandError(ValueError):
    def __init__(self, message: str, status_code: int = 400) -> None:
        super().__init__(message)
        self.status_code = status_code


def sync_saved_offer_demand(
    kp_id: int,
    order_data: list[dict[str, Any]],
    db_path: str,
) -> list[DemandCell]:
    """Открыть ячейки строк без цены и снять КП с ячеек, которых в заказе больше нет."""
    candidates: list[tuple[str, str, str]] = []
    for item in order_data:
        if not isinstance(item, dict) or _stored_price_positive(item):
            continue
        identity = cell_for_item(item)
        if identity is None:
            continue
        if not has_unpriced_lines([item], db_path=db_path):
            continue
        candidates.append(identity)
    conn = connect(db_path)
    try:
        keep: set[tuple[str, str]] = set()
        for kind, key, label in candidates:
            existing = get_cell(conn, kind, key)
            if existing is not None and existing.state != STATE_OPEN:
                continue
            open_cell(
                conn,
                product_kind=kind,
                cell_key=key,
                label=label,
                kp_id=int(kp_id),
            )
            keep.add((kind, key))
        detach_kp(conn, int(kp_id), keep)
        conn.commit()
        return [row for row in list_open(conn) if int(kp_id) in row.kp_ids]
    finally:
        conn.close()


def list_open_demands(db_path: str) -> list[DemandCell]:
    conn = connect(db_path)
    try:
        return list_open(conn)
    finally:
        conn.close()


def apply_catalog_price(
    *,
    product_kind: str,
    cell_key: str,
    price: float,
    pb_db_path: str,
    plita_db_path: str,
) -> DemandCell:
    try:
        price = validate_unit_price(price)
    except PriceValidationError as exc:
        raise CatalogPriceDemandError(str(exc), status_code=422) from exc
    conn = connect(pb_db_path)
    try:
        cell, existing_state = claim_open_cell(conn, product_kind, cell_key)
    finally:
        conn.close()
    if cell is None:
        if existing_state in (STATE_PRICING, STATE_PRICED):
            raise CatalogPriceDemandError(
                "Цена по этой позиции уже обрабатывается или записана",
                status_code=409,
            )
        raise CatalogPriceDemandError("Задача не найдена", status_code=404)
    wrote_price = False
    try:
        write_kind_price(pb_db_path, product_kind, cell.parts(), float(price))
        wrote_price = True
        for kp_id in cell.kp_ids:
            _reprice_waiting_kp(
                kp_id,
                product_kind=product_kind,
                cell_key=cell_key,
                catalog_price=float(price),
                pb_db_path=pb_db_path,
                plita_db_path=plita_db_path,
            )
        conn = connect(pb_db_path)
        try:
            mark_priced(conn, product_kind, cell_key, float(price))
            conn.commit()
            updated = get_cell(conn, product_kind, cell_key)
        finally:
            conn.close()
    except BaseException:
        if not wrote_price:
            rel_conn = connect(pb_db_path)
            try:
                release_claimed_cell(rel_conn, product_kind, cell_key)
                rel_conn.commit()
            finally:
                rel_conn.close()
        raise
    if updated is None:
        raise CatalogPriceDemandError("Задача не найдена", status_code=404)
    return updated


def refuse_catalog_cell(
    *,
    product_kind: str,
    cell_key: str,
    pb_db_path: str,
) -> DemandCell:
    conn = connect(pb_db_path)
    try:
        cell = get_cell(conn, product_kind, cell_key)
        if cell is None or cell.state != STATE_OPEN:
            raise CatalogPriceDemandError("Задача не найдена", status_code=404)
        mark_refused(conn, product_kind, cell_key)
        conn.commit()
        updated = get_cell(conn, product_kind, cell_key)
    finally:
        conn.close()
    if updated is None:
        raise CatalogPriceDemandError("Задача не найдена", status_code=404)
    return updated


def annotate_refused_notices(
    order_data: list[dict[str, Any]],
    db_path: str,
) -> list[dict[str, Any]]:
    conn = connect(db_path)
    try:
        for item in order_data:
            if not isinstance(item, dict) or _stored_price_positive(item):
                continue
            identity = cell_for_item(item)
            if identity is None:
                continue
            kind, key, _label = identity
            if is_refused(conn, kind, key):
                item["price_notice"] = REFUSED_NOTICE
                item["unit_price"] = None
    finally:
        conn.close()
    return order_data


def _reprice_waiting_kp(
    kp_id: int,
    *,
    product_kind: str,
    cell_key: str,
    catalog_price: float,
    pb_db_path: str,
    plita_db_path: str,
) -> None:
    repo = KpRepository(db_path=plita_db_path)
    raw = repo.get_offer(int(kp_id))
    if not raw:
        return
    if str(raw.get("status") or "").strip() != KpStatus.AWAITING_PRICE.value:
        return
    order_data = order_data_from_kp_info(raw)
    _fill_plate_fields_from_raw(order_data, list(raw.get("plates") or []))
    for item in order_data:
        if not line_matches_cell(item, product_kind, cell_key):
            continue
        if _stored_price_positive(item):
            continue
        unit = unit_price_for_line(item, product_kind, catalog_price)
        qty = int(item.get("qty") or 0)
        item["unit_price"] = unit
        item["line_total"] = unit * qty
    repo.update_offer_from_order_data(
        int(kp_id),
        order_data=order_data,
        customer_name=raw.get("customer_name"),
        manager_name=raw.get("manager_name"),
        discount_percent=raw.get("discount_percent"),
        product_type=str(raw.get("product_type") or "plates"),
        xlsx_path=None,
    )
    missing_price = lines_without_positive_price(order_data)
    status = (
        KpStatus.AWAITING_PRICE.value
        if missing_price
        else KpStatus.ARCHIVED.value
    )
    if not missing_price:
        repo.update_offer_status(int(kp_id), KpStatus.ARCHIVED.value)
        _notify_guid(kp_id, order_data, pb_db_path, plita_db_path)
        sync_guid_queue_with_kp(pb_db_path, plita_db_path)
    _sync_bound_drafts(int(kp_id), order_data, status)


def _notify_guid(
    kp_id: int,
    order_data: list[dict[str, Any]],
    pb_db_path: str,
    plita_db_path: str,
) -> None:
    try:
        from app.services.kp_guid_notify import notify_kp_guid_missing

        notify_kp_guid_missing(
            kp_id=int(kp_id),
            seq=int(kp_id),
            order_data=order_data,
            pb_db_path=pb_db_path,
            plita_db_path=plita_db_path,
        )
    except Exception:
        logger.exception("Не удалось уведомить экономистов о GUID для КП №%s", kp_id)


def _sync_bound_drafts(
    kp_id: int,
    order_data: list[dict[str, Any]],
    status: str,
) -> None:
    store = DraftStore()
    if not store.base_dir.exists():
        return
    by_line = {
        str(item.get("line_id")): item
        for item in order_data
        if item.get("line_id")
    }
    for path in store.base_dir.glob("*.json"):
        try:
            raw = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        if not isinstance(raw, dict):
            continue
        metadata = raw.get("metadata") if isinstance(raw.get("metadata"), dict) else {}
        saved = metadata.get("saved_offer") if isinstance(metadata.get("saved_offer"), dict) else {}
        bound = saved.get("kp_id")
        if bound is None:
            bound = metadata.get("resume_kp_id")
        if bound is None or int(bound) != int(kp_id):
            continue
        try:
            payload = store.load_preview(path.stem)
        except Exception:
            logger.exception("Не удалось прочитать черновик %s", path.name)
            continue
        if payload is None:
            continue
        lines = []
        for line in payload.get("order_data") or []:
            if not isinstance(line, dict):
                lines.append(line)
                continue
            updated = by_line.get(str(line.get("line_id") or ""))
            if updated is None:
                lines.append(line)
                continue
            copied = dict(line)
            copied["unit_price"] = updated.get("unit_price")
            if updated.get("line_total") is not None:
                copied["line_total"] = updated.get("line_total")
            lines.append(copied)
        next_meta = dict(payload.get("metadata") or {})
        if isinstance(next_meta.get("saved_offer"), dict):
            offer = dict(next_meta["saved_offer"])
            offer["status"] = status
            next_meta["saved_offer"] = offer
        try:
            store.replace_preview(
                path.stem,
                order=payload["order"],
                optimization_context=payload["optimization_context"],
                order_data=lines,
                metadata=next_meta,
            )
        except Exception:
            logger.exception("Не удалось обновить черновик %s", path.name)


_PLATE_IDENTITY_FIELDS = ("nomenclature_id", "length_dm_raw", "concrete_grade")


def _blank_plate_field(value: Any) -> bool:
    if value is None:
        return True
    return isinstance(value, str) and not value.strip()


def _fill_plate_fields_from_raw(
    order_data: list[dict[str, Any]],
    raw_plates: list[Any],
) -> None:
    """Вернуть поля плиты, которые order_data_from_kp_plates не отдаёт."""
    by_line: dict[str, dict[str, Any]] = {}
    for plate in raw_plates:
        if not isinstance(plate, dict):
            continue
        line_id = str(plate.get("line_id") or "").strip()
        if line_id:
            by_line[line_id] = plate
    for item in order_data:
        source = by_line.get(str(item.get("line_id") or "").strip())
        if source is None:
            continue
        for field in _PLATE_IDENTITY_FIELDS:
            current = item.get(field)
            stored = source.get(field)
            if _blank_plate_field(current) and not _blank_plate_field(stored):
                item[field] = stored


def _stored_price_positive(item: dict) -> bool:
    price = item.get("unit_price")
    if isinstance(price, bool) or not isinstance(price, (int, float)):
        return False
    return float(price) > 0
