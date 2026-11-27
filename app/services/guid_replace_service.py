"""Замена марки экономистом во всех КП открытой строки очереди.

Сначала проверка номера, затем выбор в справочнике, затем цены одним
commit. Запись цен заново читает КП и меняет только строки марки.
Сверка очереди идёт после цен и наружу не бросает.
"""

from __future__ import annotations

import logging
import sqlite3
from dataclasses import dataclass

from core.domain.enums import PlateStatus
from core.guid_demand import list_open
from core.guid_replace import (
    GuidReplaceError,
    ReplacementPreview,
    ReplaceTarget,
    _line_mark,
    build_replacement,
    preview_replacement,
)
from core.kp.offers_read import get_kp_by_id
from core.kp.offers_write import update_kp_from_order_data
from core.kp_db_common import _connect
from core.kp_order_data import order_data_from_kp_info

logger = logging.getLogger(__name__)

QUEUE_NOTICE = "Очередь обновится при открытии страницы."
_PICK_ONE = "Выберите одну из двух карточек."
_GUID_MISMATCH = "Номер не совпадает с карточкой этой марки."
_NO_NUMBER = "У марки нет номера, записать выбор нельзя."
_MANAGER_SINGLE = "Заменить можно только карточку с одним номером."
_ARCHIVED = "в архиве"
_PROTECTED_PLATE_STATUSES = frozenset(
    {PlateStatus.IN_PLAN.value, PlateStatus.IN_PRODUCTION.value}
)
_PLATE_LOCK_TEXT = "Плита уже в плане или в производстве, замените вручную."


@dataclass(frozen=True)
class _DeliveryFields:
    pile_logistics: float
    pile_trip_overrides: dict | None
    fbs_lm_delivery: bool
    long_pile_delivery_enabled: bool
    long_pile_delivery: object
    delivery_sum_enabled: bool = False
    delivery_sum_rub: float = 0.0


def _delivery_fields(info: dict) -> _DeliveryFields:
    """Тарифы и флаги доставки, которые сохранение читает из этого же КП."""
    from core.commercial_pricing import (
        coerce_delivery_sum_enabled,
        coerce_fbs_lm_delivery_enabled,
        coerce_long_pile_delivery_enabled,
    )
    from core.pile_trip_pricing import coerce_pile_trip_overrides

    return _DeliveryFields(
        pile_logistics=max(0.0, float(info.get("pile_logistics_cost") or 0.0)),
        pile_trip_overrides=coerce_pile_trip_overrides(info.get("pile_trip_overrides_json")),
        fbs_lm_delivery=coerce_fbs_lm_delivery_enabled(info.get("fbs_lm_delivery_enabled")),
        long_pile_delivery_enabled=coerce_long_pile_delivery_enabled(
            info.get("long_pile_delivery_enabled")
        ),
        long_pile_delivery=info.get("long_pile_delivery_json"),
        delivery_sum_enabled=coerce_delivery_sum_enabled(info.get("delivery_sum_enabled")),
        delivery_sum_rub=float(info.get("delivery_sum_rub") or 0.0),
    )


def _canonical_guid(given: str, allowed: list[str]) -> str | None:
    folded = given.casefold()
    for item in allowed:
        if item.casefold() == folded:
            return item
    return None


def _choice_note(changed_by: str | None) -> str | None:
    parts = [part for part in ((changed_by or "").strip(), "замена марки") if part]
    return "; ".join(parts) if parts else None


def _reinforced_pile(kind: str, mark: str) -> bool:
    from core.pile_line_parser import is_reinforced_pile_mark

    return kind == "pile" and is_reinforced_pile_mark(mark)


def _non_plate_guids(conn: sqlite3.Connection, kind: str, mark: str) -> list[str]:
    """Две карточки — из duplicate_candidates, одна — из номера для счёта."""
    from core.duplicate_candidates import list_candidates
    from core.nomenclature_guid import ensure_schema, get_guid_for_invoice
    from core.pile_price_db import strip_trailing_u_suffix

    ensure_schema(conn)
    lookup = mark
    reinforced = _reinforced_pile(kind, mark)
    if reinforced:
        lookup = strip_trailing_u_suffix(mark) or mark
    cards = list_candidates(conn, kind=kind, mark=lookup)
    if len(cards) >= 2:
        return [card.guid for card in cards]
    guid = get_guid_for_invoice(conn, kind, lookup, reinforced=reinforced)
    if reinforced and not guid:
        guid = get_guid_for_invoice(conn, kind, mark)
    return [guid] if guid else []


def _begin_immediate(conn: sqlite3.Connection) -> None:
    """Начать запись до чтения. Пустую отложенную транзакцию ``_connect`` закрыть."""
    if conn.in_transaction:
        conn.commit()
    conn.execute("BEGIN IMMEDIATE")


@dataclass(frozen=True)
class SkippedKp:
    kp_id: int
    reason: str


@dataclass(frozen=True)
class WrittenKp:
    kp_id: int
    total: float


@dataclass(frozen=True)
class ReplaceQueueResult:
    written: tuple[WrittenKp, ...]
    skipped: tuple[SkippedKp, ...]
    queue_notice: str | None


@dataclass(frozen=True)
class QueuePreviewItem:
    kp_id: int
    preview: ReplacementPreview


@dataclass(frozen=True)
class PreviewQueueResult:
    items: tuple[QueuePreviewItem, ...]
    skipped: tuple[SkippedKp, ...]


@dataclass
class _ReadyKp:
    kp_id: int
    order: list[dict]
    discount: float
    logistics: float
    pile_logistics: float = 0.0
    pile_trip_overrides: dict | None = None
    fbs_lm_delivery: bool = False
    long_pile_delivery_enabled: bool = False
    long_pile_delivery: object = None
    delivery_sum_enabled: bool = False
    delivery_sum_rub: float = 0.0


class GuidReplaceService:
    def __init__(self, plita_db_path: str, pb_db_path: str) -> None:
        self.plita_db_path = str(plita_db_path)
        self.pb_db_path = str(pb_db_path)

    def preview_in_queue(
        self,
        *,
        product_kind: str,
        mark: str,
        target_mark: str,
        nomenclature_id: str | None = None,
        replace_oneoff: bool = False,
    ) -> PreviewQueueResult:
        ready, skipped, _chosen_guid, _persist = self._prepare(
            product_kind=product_kind,
            mark=mark,
            target_mark=target_mark,
            nomenclature_id=nomenclature_id,
            replace_oneoff=replace_oneoff,
        )
        target = ReplaceTarget(target_mark, _chosen_guid)
        items = tuple(
            QueuePreviewItem(
                kp_id=item.kp_id,
                preview=preview_replacement(
                    item.order,
                    source_mark=mark,
                    target=target,
                    discount_percent=item.discount,
                    kind=product_kind,
                    actor="economist",
                    pb_db_path=self.pb_db_path,
                    totals_db_path=self.plita_db_path,
                    kp_id=item.kp_id,
                    logistics_cost=item.logistics,
                    pile_logistics_cost=item.pile_logistics,
                    pile_trip_overrides=item.pile_trip_overrides,
                    fbs_lm_delivery_enabled=item.fbs_lm_delivery,
                    long_pile_delivery_enabled=item.long_pile_delivery_enabled,
                    long_pile_delivery=item.long_pile_delivery,
                    delivery_sum_enabled=item.delivery_sum_enabled,
                    delivery_sum_rub=item.delivery_sum_rub,
                ),
            )
            for item in ready
        )
        # preview_replacement строит новую строку внутри себя; для окна достаточно
        # уже посчитанных денег. Готовые order здесь — исходные, запись не идёт.
        return PreviewQueueResult(items=items, skipped=tuple(skipped))

    def replace_in_queue(
        self,
        *,
        product_kind: str,
        mark: str,
        target_mark: str,
        nomenclature_id: str | None = None,
        changed_by: str | None = None,
        replace_oneoff: bool = False,
    ) -> ReplaceQueueResult:
        ready, skipped, chosen_guid, persist_choice = self._prepare(
            product_kind=product_kind,
            mark=mark,
            target_mark=target_mark,
            nomenclature_id=nomenclature_id,
            replace_oneoff=replace_oneoff,
        )
        if not ready:
            return ReplaceQueueResult((), tuple(skipped), None)
        if persist_choice and chosen_guid:
            self._save_choice(
                product_kind, target_mark, chosen_guid, changed_by
            )
        late = self._write_all(
            ready,
            product_kind=product_kind,
            mark=mark,
            target_mark=target_mark,
            nomenclature_id=chosen_guid,
            replace_oneoff=replace_oneoff,
            changed_by=changed_by,
        )
        notice = self._finish_queue()
        skipped.extend(late)
        late_ids = {item.kp_id for item in late}
        written = tuple(
            WrittenKp(kp_id=item.kp_id, total=self._total(item.kp_id))
            for item in ready
            if item.kp_id not in late_ids
        )
        return ReplaceQueueResult(written, tuple(skipped), notice)

    def _prepare(
        self,
        *,
        product_kind: str,
        mark: str,
        target_mark: str,
        nomenclature_id: str | None,
        replace_oneoff: bool,
    ) -> tuple[list[_ReadyKp], list[SkippedKp], str | None, bool]:
        kind = str(product_kind or "").strip()
        source = str(mark or "").strip()
        chosen = str(target_mark or "").strip()
        if not kind or not source or not chosen:
            raise GuidReplaceError("Нужны вид, марка очереди и выбранная марка.")
        kp_ids = self._open_kp_ids(kind, source)
        if not kp_ids:
            raise GuidReplaceError(f"В очереди нет открытой строки «{source}».")
        chosen_guid, persist_choice = self._checked_guid(kind, chosen, nomenclature_id)
        ready: list[_ReadyKp] = []
        skipped: list[SkippedKp] = []
        target = ReplaceTarget(chosen, chosen_guid)
        for kp_id in kp_ids:
            decision = self._one_kp(
                kp_id,
                kind=kind,
                source=source,
                target=target,
                replace_oneoff=replace_oneoff,
            )
            if isinstance(decision, SkippedKp):
                skipped.append(decision)
            else:
                ready.append(decision)
        return ready, skipped, chosen_guid, persist_choice

    def _one_kp(
        self,
        kp_id: int,
        *,
        kind: str,
        source: str,
        target: ReplaceTarget,
        replace_oneoff: bool,
    ) -> _ReadyKp | SkippedKp:
        info = get_kp_by_id(kp_id, self.plita_db_path)
        if info is None:
            return SkippedKp(kp_id, f"КП №{kp_id} не найдено.")
        status = str(info.get("status") or "").strip()
        if status != _ARCHIVED:
            shown = status or "без статуса"
            return SkippedKp(
                kp_id,
                f"КП №{kp_id} в статусе «{shown}»: замена пишет только КП «в архиве».",
            )
        order = order_data_from_kp_info(info)
        self._stamp_plate_grades(info, order)
        matched = [line for line in order if _line_mark(line, kind) == source]
        if not matched:
            return SkippedKp(kp_id, f"В КП №{kp_id} нет марки «{source}».")
        if any(not str(line.get("line_id") or "").strip() for line in matched):
            return SkippedKp(kp_id, f"В КП №{kp_id} у строки нет line_id, замена невозможна.")
        if kind == "plate" and self._plate_is_locked(info, matched):
            return SkippedKp(kp_id, f"КП №{kp_id}: {_PLATE_LOCK_TEXT}")
        try:
            for line in matched:
                build_replacement(
                    line,
                    target,
                    float(info.get("discount_percent") or 0.0),
                    kind,
                    actor="economist",
                    pb_db_path=self.pb_db_path,
                    replace_oneoff=replace_oneoff,
                )
        except GuidReplaceError as exc:
            return SkippedKp(kp_id, f"КП №{kp_id}: {exc.detail}")
        delivery = _delivery_fields(info)
        return _ReadyKp(
            kp_id=kp_id,
            order=order,
            discount=float(info.get("discount_percent") or 0.0),
            logistics=float(info.get("logistics_cost") or 0.0),
            pile_logistics=delivery.pile_logistics,
            pile_trip_overrides=delivery.pile_trip_overrides,
            fbs_lm_delivery=delivery.fbs_lm_delivery,
            long_pile_delivery_enabled=delivery.long_pile_delivery_enabled,
            long_pile_delivery=delivery.long_pile_delivery,
            delivery_sum_enabled=delivery.delivery_sum_enabled,
            delivery_sum_rub=delivery.delivery_sum_rub,
        )

    def _write_all(
        self,
        ready: list[_ReadyKp],
        *,
        product_kind: str,
        mark: str,
        target_mark: str,
        nomenclature_id: str | None,
        replace_oneoff: bool,
        changed_by: str | None,
    ) -> list[SkippedKp]:
        """Один commit: свежее чтение, замена только строк марки, битое КП пропуск."""
        conn = _connect(self.plita_db_path)
        skipped: list[SkippedKp] = []
        written_ids: list[int] = []
        try:
            _begin_immediate(conn)
            target = ReplaceTarget(target_mark, nomenclature_id)
            source = str(mark).strip()
            for item in ready:
                decision = self._fresh_order(
                    conn,
                    item,
                    kind=product_kind,
                    source=source,
                    target=target,
                    replace_oneoff=replace_oneoff,
                )
                if isinstance(decision, SkippedKp):
                    skipped.append(decision)
                    continue
                update_kp_from_order_data(
                    item.kp_id,
                    decision,
                    discount_percent=item.discount,
                    db_path=self.plita_db_path,
                    _external_conn=conn,
                    changed_by=changed_by,
                    history_source="replace_economist",
                )
                written_ids.append(item.kp_id)
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()
        from app.services.commercial_draft_lifecycle import recalc_promise_after_edit

        for kp_id in written_ids:
            recalc_promise_after_edit(self.plita_db_path, kp_id)
        return skipped

    def _fresh_order(
        self,
        conn: sqlite3.Connection,
        item: _ReadyKp,
        *,
        kind: str,
        source: str,
        target: ReplaceTarget,
        replace_oneoff: bool,
    ) -> list[dict] | SkippedKp:
        """Состав КП на соединении записи. Чужие строки остаются как прочитаны."""
        info = get_kp_by_id(item.kp_id, self.plita_db_path, conn)
        if info is None:
            return SkippedKp(item.kp_id, f"КП №{item.kp_id} не найдено.")
        order = order_data_from_kp_info(info)
        self._stamp_plate_grades(info, order)
        if any(not str(line.get("line_id") or "").strip() for line in order):
            return SkippedKp(
                item.kp_id,
                f"В КП №{item.kp_id} у строки нет line_id, замена невозможна",
            )
        matched = [line for line in order if _line_mark(line, kind) == source]
        if not matched:
            return SkippedKp(item.kp_id, f"В КП №{item.kp_id} нет марки «{source}».")
        if kind == "plate" and self._plate_is_locked(info, matched):
            return SkippedKp(item.kp_id, f"КП №{item.kp_id}: {_PLATE_LOCK_TEXT}")
        built = [dict(line) for line in order]
        try:
            for index, line in enumerate(built):
                if _line_mark(line, kind) != source:
                    continue
                built[index] = build_replacement(
                    line,
                    target,
                    item.discount,
                    kind,
                    actor="economist",
                    pb_db_path=self.pb_db_path,
                    replace_oneoff=replace_oneoff,
                )
        except GuidReplaceError as exc:
            return SkippedKp(item.kp_id, f"КП №{item.kp_id}: {exc.detail}")
        return built

    def _finish_queue(self) -> str | None:
        failed = False
        try:
            from app.services.guid_queue_sync import sync_guid_queue_with_kp

            report = sync_guid_queue_with_kp(self.pb_db_path, self.plita_db_path)
        except Exception:
            logger.exception("Не удалось сверить очередь после замены марки")
            report = None
        if report is None:
            logger.error("Сверка очереди после замены не выполнена")
            failed = True
        return QUEUE_NOTICE if failed else None

    def _save_choice(
        self,
        product_kind: str,
        target_mark: str,
        nomenclature_id: str,
        changed_by: str | None,
    ) -> None:
        from core.guid_demand import sweep_guid_demand

        conn = sqlite3.connect(self.pb_db_path)
        try:
            if product_kind == "plate":
                from core.plate_guid_choice import set_choice

                set_choice(
                    conn,
                    target_mark,
                    chosen_guid=nomenclature_id,
                    chosen_name=target_mark,
                    decided_by=changed_by,
                    note="замена марки",
                )
            elif _reinforced_pile(product_kind, target_mark):
                from core.nomenclature_guid import upsert
                from core.pile_price_db import strip_trailing_u_suffix

                base = strip_trailing_u_suffix(target_mark) or target_mark
                upsert(
                    conn,
                    product_kind,
                    base,
                    guid_1c_u=nomenclature_id,
                    match_status="manual",
                    match_note=_choice_note(changed_by),
                )
            else:
                from core.nomenclature_guid import set_manual_choice

                set_manual_choice(
                    conn,
                    product_kind,
                    target_mark,
                    guid_1c=nomenclature_id,
                    decided_by=changed_by,
                    note="замена марки",
                )
            sweep_guid_demand(conn)
            conn.commit()
        finally:
            conn.close()

    def _open_kp_ids(self, kind: str, mark: str) -> list[int]:
        conn = sqlite3.connect(self.pb_db_path)
        try:
            ids: list[int] = []
            for row in list_open(conn):
                if row.product_kind == kind and row.mark == mark:
                    ids.extend(int(kp_id) for kp_id in row.kp_ids)
        finally:
            conn.close()
        return list(dict.fromkeys(ids))

    def _checked_guid(
        self,
        kind: str,
        mark: str,
        given: str | None,
        *,
        only_single: bool = False,
    ) -> tuple[str | None, bool]:
        """Проверить номер и вернуть (guid строки, писать ли выбор в справочник).

        Две карточки и больше — поле обязательно и из списка. Одна — пустое
        или этот же номер. Ноль и пустое поле — замена без записи выбора.
        ``only_single`` — черновик менеджера: не один номер, тот же отказ.
        """
        allowed = self._allowed_guids(kind, mark)
        text = str(given or "").strip()
        if only_single and len(allowed) != 1:
            raise GuidReplaceError(_MANAGER_SINGLE)
        if len(allowed) >= 2:
            if not text:
                raise GuidReplaceError(_PICK_ONE)
            match = _canonical_guid(text, allowed)
            if match is None:
                raise GuidReplaceError(_GUID_MISMATCH)
            return match, True
        if len(allowed) == 1:
            if text and _canonical_guid(text, allowed) is None:
                raise GuidReplaceError(_GUID_MISMATCH)
            return _canonical_guid(text, allowed) or allowed[0], False
        if text:
            raise GuidReplaceError(_NO_NUMBER)
        return None, False

    def _allowed_guids(self, kind: str, mark: str) -> list[str]:
        conn = sqlite3.connect(self.pb_db_path)
        try:
            if kind == "plate":
                from core.kp_db_nomenclature import plate_card_guids

                return plate_card_guids(conn.cursor(), mark)
            return _non_plate_guids(conn, kind, mark)
        finally:
            conn.close()

    def _plate_is_locked(self, info: dict, matched: list[dict]) -> bool:
        wanted = {str(line.get("line_id") or "").strip() for line in matched}
        for plate in info.get("plates") or []:
            line_id = str(plate.get("line_id") or "").strip()
            if line_id not in wanted:
                continue
            status = str(plate.get("status") or "").strip()
            plan_id = str(plate.get("plan_id") or "").strip()
            if status in _PROTECTED_PLATE_STATUSES or plan_id:
                return True
        return False

    @staticmethod
    def _stamp_plate_grades(info: dict, order: list[dict]) -> None:
        by_line = {
            str(plate.get("line_id") or "").strip(): plate
            for plate in info.get("plates") or []
        }
        for line in order:
            if str(line.get("concrete_grade") or "").strip():
                continue
            src = by_line.get(str(line.get("line_id") or "").strip())
            if src is None:
                continue
            grade = str(src.get("concrete_grade") or "").strip()
            if grade:
                line["concrete_grade"] = grade

    def _total(self, kp_id: int) -> float:
        with sqlite3.connect(self.plita_db_path) as conn:
            row = conn.execute(
                "SELECT total_amount FROM KP_offers WHERE kp_id = ?",
                (kp_id,),
            ).fetchone()
        return float(row[0] or 0.0) if row else 0.0
