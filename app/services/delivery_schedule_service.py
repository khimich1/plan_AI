"""CRUD графика поставки + живой светофор (GET/PUT) + XLSX import/template + документ."""

from __future__ import annotations

import logging
import sqlite3
import tempfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Literal

from app.core.settings import get_settings
from app.domain.enums import KpStatus, PlateStatus, PlateTransitionReason
from app.repositories.plan_repository import PlanRepository
from app.schemas.delivery_schedule import (
    BatchDraftItemOut,
    BatchDraftOut,
    BatchItemOut,
    BatchOut,
    DeliverySchedulePut,
    DeliveryScheduleView,
    DemandPositionOut,
    ImportDraftResponse,
    UnmatchedRowOut,
)
from app.security.offer_access import assert_offer_read_access, assert_offer_write_access
from app.services.capacity_gate_service import (
    CapacityGateBlockedError,
    assert_capacity_allows_save,
    build_multi_batch_gate,
    tomorrow_iso,
)
from app.services.kp_readiness_service import KpReadinessService
from app.services.plan_distribution_service import PlanDistributionService
from core.delivery_schedule_check import BatchInput, BatchItemInput, check_batches
from core.delivery_schedule_pdf import build_document as build_pdf_document
from core.delivery_schedule_xlsx import (
    build_document as build_xlsx_document,
    build_template,
    parse_template,
)
from core.kp_db_common import _connect
from core.kp_db_schema import ensure_schema
from core.work_calendar import is_working_day, load_extra_workdays, load_holidays

logger = logging.getLogger(__name__)


def load_produced_by_plate_id_for_kp(db_path: str, kp_id: int) -> dict[int, int]:
    """Светофор и гейт: on_sgp на ключ спроса с потолком текущего живого qty.

    После send_to_sgp ``kp_plates.qty`` уже уменьшен. Повторное вычитание полного
    выпуска закрыло бы ещё нужный остаток, поэтому здесь produced режется текущим qty.
    Разнос identity→ключ спроса идёт по списанной потребности, не по уже уменьшенному остатку.
    """
    service = DeliveryScheduleService(db_path=db_path)
    plates = service._load_plates_meta(kp_id)
    return service._load_produced_by_plate_id(kp_id, plates)


def load_output_by_plate_id_for_kp(db_path: str, kp_id: int) -> dict[int, int]:
    """Срочные и подложки: фактический on_sgp без потолка текущего qty.

    Ключи — живые ``plate_id`` строк «в производстве», чтобы совпасть с backlog.
    Сам выпуск берётся с ключа спроса, в том числе после purge и разреза плана.
    Объём, уже лежащий в плане, закрывает ранние партии так же, как выпуск:
    иначе после разреза до СГП остаток снова получает раннюю дату.
    """
    service = DeliveryScheduleService(db_path=db_path)
    plates = service._load_plates_meta(kp_id)
    produced_by_demand = service._load_produced_by_plate_id(
        kp_id, plates, cap_to_remaining_qty=False
    )
    planned_by_demand = service._load_planned_qty_by_demand_id(kp_id)
    covered = {
        demand_id: int(produced_by_demand.get(demand_id, 0))
        + int(planned_by_demand.get(demand_id, 0))
        for demand_id in set(produced_by_demand) | set(planned_by_demand)
    }
    return service._map_demand_qty_to_live_plate_ids(kp_id, covered)

ALLOWED_EDIT_KP_STATUSES: tuple[str, ...] = (
    KpStatus.IN_WORK.value,
    KpStatus.ON_SGP.value,
)

DocumentFmt = Literal["xlsx", "pdf"]

# Горизонт workdays для симуляции светофора (плюс запас за max produce_by).
_WORKDAYS_HORIZON_DAYS = 400
_WORKDAYS_AFTER_PRODUCE_BY = 60

# Ожидаемые сбои источников светофора (readiness / calendar / workdays / БД).
# Прочие исключения (TypeError и т.п.) не глотаем — пусть уходят в 500.
_TRAFFIC_LIGHT_SOURCE_ERRORS = (OSError, RuntimeError, sqlite3.Error, ConnectionError)


class DeliveryScheduleError(Exception):
    """Базовое исключение сервиса графика поставки."""


class DeliveryScheduleNotFoundError(DeliveryScheduleError):
    """График или КП не найдены."""


class DeliveryScheduleValidationError(DeliveryScheduleError):
    """Ошибка валидации бизнес-правил (маппится в 422)."""


class DeliveryScheduleService:
    """Upsert партий (PUT) и чтение графика (GET) со светофором."""

    def __init__(
        self,
        *,
        db_path: str,
        outputs_dir: Path | None = None,
    ) -> None:
        settings = get_settings()
        self.db_path = db_path
        self.outputs_dir = Path(outputs_dir or settings.outputs_dir)
        self.outputs_dir.mkdir(parents=True, exist_ok=True)
        # Для детерминированных тестов: ISO YYYY-MM-DD.
        self._today_override: str | None = None

    def get(self, kp_id: int, *, user: dict, today: str | None = None) -> DeliveryScheduleView:
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            conn.row_factory = sqlite3.Row
            cur = conn.cursor()
            offer = self._fetch_offer(cur, kp_id)
            if offer is None:
                raise DeliveryScheduleNotFoundError(f"КП №{kp_id} не найдено")
            assert_offer_read_access(user, offer)
            schedule = self._fetch_schedule(cur, kp_id)
            if schedule is None:
                raise DeliveryScheduleNotFoundError(
                    f"График поставки для КП №{kp_id} не найден"
                )
            view = self._build_view(cur, schedule)
        finally:
            conn.close()

        return self._enrich_with_traffic_light(view, kp_id, today=today)

    def replace(
        self,
        kp_id: int,
        payload: DeliverySchedulePut,
        user: dict,
        *,
        today: str | None = None,
    ) -> DeliveryScheduleView:
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            conn.row_factory = sqlite3.Row
            cur = conn.cursor()

            offer = self._fetch_offer(cur, kp_id)
            if offer is None:
                raise DeliveryScheduleNotFoundError(f"КП №{kp_id} не найдено")
            assert_offer_write_access(user, offer)

            status = (offer.get("status") or "").strip()
            if status not in ALLOWED_EDIT_KP_STATUSES:
                raise DeliveryScheduleValidationError(
                    "График поставки можно редактировать только у КП "
                    "со статусом «в работе» или «На СГП»"
                )

            plate_qty = self._load_plate_qty_map(cur, kp_id)
            save_ceiling = self._demand_save_ceiling(kp_id, plate_qty)
            self._validate_batches_against_plates(payload, plate_qty, save_ceiling)
            schedule = self._fetch_schedule(cur, kp_id)
            schedule_id_for_ids = int(schedule["id"]) if schedule is not None else None
            self._validate_batch_ids(cur, schedule_id_for_ids, payload)
            self._enforce_capacity_gate(
                kp_id=kp_id,
                payload=payload,
                plate_qty=plate_qty,
                today=today,
            )

            now = datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
            schedule_id = self._upsert_schedule_header(cur, kp_id, payload, now)
            self._upsert_batches(cur, schedule_id, payload)
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

        return self.get(kp_id, user=user, today=today)

    def _enforce_capacity_gate(
        self,
        *,
        kp_id: int,
        payload: DeliverySchedulePut,
        plate_qty: dict[int, dict[str, Any]],
        today: str | None,
    ) -> None:
        """Любая партия red → reject до записи в БД."""
        if not payload.batches:
            return
        today_iso = self._resolve_today(today)
        start = tomorrow_iso(today_iso)
        plates_meta = self._load_plates_meta(kp_id)
        produced = self._load_produced_by_plate_id(kp_id, plates_meta)
        occupancy = self._load_occupancy()
        workdays = self._collect_workdays(
            today_iso=today_iso,
            produce_by_dates=[b.produce_by for b in payload.batches],
        )

        batch_inputs: list[BatchInput] = []
        for idx, batch in enumerate(payload.batches):
            items_in: list[BatchItemInput] = []
            for item in batch.items:
                meta = plates_meta.get(int(item.plate_id))
                length_m = float(meta["length_m"] or 0.0) if meta is not None else 0.0
                pq = plate_qty.get(int(item.plate_id), {})
                max_qty = int(pq.get("qty") or 0)
                check_qty = min(int(item.qty), max_qty) if max_qty >= 0 else 0
                items_in.append(
                    BatchItemInput(
                        plate_id=int(item.plate_id),
                        qty=max(0, check_qty),
                        length_m=length_m,
                    )
                )
            batch_inputs.append(
                BatchInput(
                    id=int(batch.id) if batch.id is not None else f"unsaved:{idx}",
                    name=batch.name,
                    produce_by=batch.produce_by,
                    items=items_in,
                )
            )

        gate = build_multi_batch_gate(
            batches=batch_inputs,
            occupancy=occupancy,
            workdays=workdays,
            produced=produced,
            today=today_iso,
            start_date=start,
        )
        try:
            assert_capacity_allows_save(gate)
        except CapacityGateBlockedError as exc:
            raise DeliveryScheduleValidationError(str(exc)) from exc

    def build_template_bytes(self, kp_id: int, *, user: dict) -> bytes:
        """XLSX-шаблон: сохранённые партии сверху, остаток КП снизу."""
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            conn.row_factory = sqlite3.Row
            cur = conn.cursor()
            offer = self._fetch_offer(cur, kp_id)
            if offer is None:
                raise DeliveryScheduleNotFoundError(f"КП №{kp_id} не найдено")
            assert_offer_read_access(user, offer)
            kp_plates = self._load_kp_plates_for_import(kp_id)
            schedule = self._fetch_schedule(cur, kp_id)
            batches: list[dict] = []
            if schedule is not None:
                view = self._build_view(cur, schedule)
                batches = [
                    {
                        "name": batch.name,
                        "deliver_from": batch.deliver_from,
                        "deliver_to": batch.deliver_to,
                        "produce_by": batch.produce_by,
                        "items": [
                            {
                                "plate_id": item.plate_id,
                                "plate_name": item.plate_name,
                                "qty": item.qty,
                            }
                            for item in batch.items
                        ],
                    }
                    for batch in view.batches
                ]
        finally:
            conn.close()

        with tempfile.TemporaryDirectory() as tmpdir:
            path = build_template(
                Path(tmpdir) / "delivery_schedule_template.xlsx",
                plates=kp_plates,
                batches=batches,
            )
            return path.read_bytes()

    def import_draft(
        self, kp_id: int, file_bytes: bytes, *, user: dict
    ) -> ImportDraftResponse:
        """Разбор XLSX → черновик партий; в БД ничего не пишет."""
        if not file_bytes:
            raise DeliveryScheduleValidationError("Пустой файл импорта")

        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            conn.row_factory = sqlite3.Row
            cur = conn.cursor()
            offer = self._fetch_offer(cur, kp_id)
            if offer is None:
                raise DeliveryScheduleNotFoundError(f"КП №{kp_id} не найдено")
            assert_offer_read_access(user, offer)
            kp_plates = self._load_kp_plates_for_import(kp_id)
        finally:
            conn.close()

        try:
            drafts, unmatched = parse_template(file_bytes, kp_plates)
        except RuntimeError:
            raise
        except Exception as exc:
            raise DeliveryScheduleValidationError(
                "Не удалось разобрать XLSX-шаблон. Проверьте формат файла."
            ) from exc

        return ImportDraftResponse(
            batches=[
                BatchDraftOut(
                    name=draft.name,
                    deliver_from=draft.deliver_from,
                    deliver_to=draft.deliver_to,
                    produce_by=draft.produce_by,
                    items=[
                        BatchDraftItemOut(
                            plate_id=item.plate_id,
                            plate_name=item.plate_name,
                            qty=item.qty,
                        )
                        for item in draft.items
                    ],
                )
                for draft in drafts
            ],
            unmatched_rows=[
                UnmatchedRowOut(
                    row_number=row.row_number,
                    reason=row.reason,
                    raw=row.raw,
                )
                for row in unmatched
            ],
        )

    def generate_document(
        self,
        kp_id: int,
        fmt: DocumentFmt,
        user: dict,
    ) -> Path:
        """Генерирует XLSX/PDF графика в ``outputs_dir``; существующие не затирает."""
        if fmt not in ("xlsx", "pdf"):
            raise DeliveryScheduleValidationError(
                f"Неподдерживаемый формат документа: {fmt}"
            )

        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            conn.row_factory = sqlite3.Row
            cur = conn.cursor()
            offer = self._fetch_offer(cur, kp_id)
            if offer is None:
                raise DeliveryScheduleNotFoundError(f"КП №{kp_id} не найдено")
            assert_offer_read_access(user, offer)

            schedule = self._fetch_schedule(cur, kp_id)
            if schedule is None:
                raise DeliveryScheduleNotFoundError(
                    f"График поставки для КП №{kp_id} не найден"
                )
            view = self._build_view(cur, schedule)
            customer_name = (offer.get("customer_name") or None)
        finally:
            conn.close()

        payload = view.model_dump()
        if customer_name:
            payload["customer_name"] = str(customer_name).strip() or None

        target = self._unique_document_path(kp_id, fmt)
        if fmt == "xlsx":
            return build_xlsx_document(payload, target)
        return build_pdf_document(payload, target)

    def _unique_document_path(self, kp_id: int, ext: str) -> Path:
        """Имя ``График_КП{id}_ред_YYYY-MM-DD.{ext}``; при коллизии — ``_HHmmss``."""
        today = date.today().isoformat()
        stem = f"График_КП{kp_id}_ред_{today}"
        candidate = self.outputs_dir / f"{stem}.{ext}"
        if not candidate.exists():
            return candidate

        stamp = datetime.now().strftime("%H%M%S")
        candidate = self.outputs_dir / f"{stem}_{stamp}.{ext}"
        if not candidate.exists():
            return candidate

        n = 2
        while True:
            candidate = self.outputs_dir / f"{stem}_{stamp}_{n}.{ext}"
            if not candidate.exists():
                return candidate
            n += 1

    # ------------------------------------------------------------------
    # traffic light
    # ------------------------------------------------------------------

    def _resolve_today(self, today: str | None) -> str:
        if today is not None:
            return date.fromisoformat(today).isoformat()
        if self._today_override is not None:
            return date.fromisoformat(self._today_override).isoformat()
        return date.today().isoformat()

    def _enrich_with_traffic_light(
        self,
        view: DeliveryScheduleView,
        kp_id: int,
        *,
        today: str | None = None,
    ) -> DeliveryScheduleView:
        """Считает светофор; при сбое источников — statuses null + degraded flag."""
        if not view.batches:
            return view

        try:
            today_iso = self._resolve_today(today)
            plates = self._load_plates_meta(kp_id)
            produced = self._load_produced_by_plate_id(kp_id, plates)
            occupancy = self._load_occupancy()
            workdays = self._collect_workdays(
                today_iso=today_iso,
                produce_by_dates=[b.produce_by for b in view.batches],
            )

            batch_inputs: list[BatchInput] = []
            item_flags: list[list[bool]] = []

            for batch in view.batches:
                items_in: list[BatchItemInput] = []
                flags: list[bool] = []
                for item in batch.items:
                    meta = plates.get(int(item.plate_id))
                    plate_qty = int(meta["qty"]) if meta is not None else 0
                    length_m = float(meta["length_m"] or 0.0) if meta is not None else 0.0
                    # R4: позиция КП уменьшилась — не падаем, помечаем changed.
                    changed = int(item.qty) > plate_qty
                    flags.append(changed)
                    check_qty = min(int(item.qty), plate_qty) if plate_qty >= 0 else 0
                    items_in.append(
                        BatchItemInput(
                            plate_id=int(item.plate_id),
                            qty=max(0, check_qty),
                            length_m=length_m,
                        )
                    )
                item_flags.append(flags)
                batch_inputs.append(
                    BatchInput(
                        id=int(batch.id),
                        name=batch.name,
                        produce_by=batch.produce_by,
                        items=items_in,
                    )
                )

            checks = check_batches(
                batches=batch_inputs,
                occupancy=occupancy,
                workdays=workdays,
                produced=produced,
                today=today_iso,
                start_date=tomorrow_iso(today_iso),
            )
        except _TRAFFIC_LIGHT_SOURCE_ERRORS:
            logger.exception(
                "Светофор графика поставки недоступен для КП %s — отдаём без status",
                kp_id,
            )
            cleared = [
                batch.model_copy(
                    update={"status": None, "ready_date": None, "hint": None}
                )
                for batch in view.batches
            ]
            return view.model_copy(
                update={"batches": cleared, "traffic_light_degraded": True}
            )

        enriched: list[BatchOut] = []
        for batch, check, flags in zip(view.batches, checks, item_flags, strict=True):
            new_items = [
                item.model_copy(update={"changed": flags[idx]})
                for idx, item in enumerate(batch.items)
            ]
            batch_changed = any(flags)
            enriched.append(
                batch.model_copy(
                    update={
                        "items": new_items,
                        "status": check.status,
                        "ready_date": check.ready_date,
                        "hint": check.hint,
                        "changed": batch_changed,
                    }
                )
            )
        return view.model_copy(
            update={"batches": enriched, "traffic_light_degraded": False}
        )

    def _load_plates_meta(self, kp_id: int) -> dict[int, dict[str, Any]]:
        """Метаданные ключей спроса: живой qty суммируется по origin_plate_id."""
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            conn.row_factory = sqlite3.Row
            cur = conn.cursor()
            cur.execute(
                """
                SELECT id, origin_plate_id, plate_name, qty, length_m, width_m, load_class
                FROM kp_plates
                WHERE kp_id = ?
                """,
                (int(kp_id),),
            )
            result: dict[int, dict[str, Any]] = {}
            for row in cur.fetchall():
                demand_id = self._demand_plate_id(row["id"], row["origin_plate_id"])
                qty = int(row["qty"] or 0)
                current = result.get(demand_id)
                if current is None:
                    result[demand_id] = {
                        "plate_name": row["plate_name"],
                        "qty": qty,
                        "length_m": row["length_m"],
                        "width_m": row["width_m"],
                        "load_class": row["load_class"],
                    }
                else:
                    current["qty"] = int(current["qty"]) + qty
            self._ensure_historical_demand_meta(cur, kp_id, result)
            return result
        finally:
            conn.close()

    def _ensure_historical_demand_meta(
        self,
        cur: sqlite3.Cursor,
        kp_id: int,
        result: dict[int, dict[str, Any]],
    ) -> None:
        """Ключи спроса из партий и журнала остаются в мете после purge строки."""
        cur.execute(
            """
            SELECT DISTINCT i.plate_id
            FROM delivery_batch_item i
            JOIN delivery_batch b ON b.id = i.batch_id
            JOIN delivery_schedule s ON s.id = b.schedule_id
            WHERE s.kp_id = ?
            """,
            (int(kp_id),),
        )
        demand_ids = {int(row[0]) for row in cur.fetchall()}
        cur.execute(
            """
            SELECT plate_id, origin_plate_id, plate_name, length_m, width_m, load_class
            FROM plate_status_log
            WHERE kp_id = ?
              AND reason = ?
            """,
            (int(kp_id), PlateTransitionReason.SGP_SEND.value),
        )
        log_names: dict[int, str] = {}
        journal_identity: dict[int, tuple[Any, Any, Any]] = {}
        for plate_id, origin_plate_id, plate_name, length_m, width_m, load_class in cur.fetchall():
            demand_id = self._demand_plate_id(plate_id, origin_plate_id)
            demand_ids.add(demand_id)
            if plate_name and demand_id not in log_names:
                log_names[demand_id] = str(plate_name)
            if demand_id not in journal_identity and self._dims_known(
                length_m, width_m, load_class
            ):
                journal_identity[demand_id] = (length_m, width_m, load_class)
        warehouse_by_origin: dict[int, tuple[Any, Any, Any, Any]] = {}
        cur.execute(
            """
            SELECT origin_plate_id, plate_name, length_m, width_m, load_class
            FROM completed_plates
            WHERE kp_id = ?
            """,
            (int(kp_id),),
        )
        warehouse_rows = cur.fetchall()
        for origin_plate_id, plate_name, length_m, width_m, load_class in warehouse_rows:
            if origin_plate_id is not None and str(origin_plate_id).strip() != "":
                warehouse_by_origin[int(origin_plate_id)] = (
                    plate_name,
                    length_m,
                    width_m,
                    load_class,
                )
        for demand_id in demand_ids:
            if demand_id in result:
                continue
            plate_name = log_names.get(demand_id)
            length_m, width_m, load_class = (None, None, None)
            if demand_id in journal_identity:
                length_m, width_m, load_class = journal_identity[demand_id]
            elif demand_id in warehouse_by_origin:
                warehouse_name, length_m, width_m, load_class = warehouse_by_origin[
                    demand_id
                ]
                if not plate_name and warehouse_name:
                    plate_name = str(warehouse_name)
            if not self._dims_known(length_m, width_m, load_class):
                unique = self._unique_warehouse_identity_for_name(
                    warehouse_rows, plate_name
                )
                if unique is not None:
                    length_m, width_m, load_class = unique
            result[demand_id] = {
                "plate_name": plate_name,
                "qty": 0,
                "length_m": length_m,
                "width_m": width_m,
                "load_class": load_class,
            }

    def _load_produced_by_plate_id(
        self,
        kp_id: int,
        plates: dict[int, dict[str, Any]],
        *,
        cap_to_remaining_qty: bool = True,
    ) -> dict[int, int]:
        """produced[demand_plate_id]: on_sgp по identity, разложенный на ключ спроса.

        ``completed_plates`` хранит только identity, без ``plate_id``. Живой
        ``send_to_sgp`` пишет списанную строку в ``plate_status_log`` (``sgp_send``),
        включая уже удалённые ``plate_id``. Вес ключа — net-журнал
        ``Σ sgp_send − Σ sgp_unlink + Σ sgp_relink``: после возврата одной строки выпуск не
        делится по историческим отправкам соседней потребности, а relink снова
        открывает лот того же ключа.

        Если журнал марки уже есть, текущий остаток qty не используется как вес.
        Если журнала нет (seed без списания), остаётся пропорциональный разнос
        по текущему qty живых ключей спроса.

        Светофор (cap_to_remaining_qty=True): после разноса produced режется
        текущим живым qty потребности, чтобы не вычесть полный выпуск повторно.
        Срочные/подложки (False): фактический on_sgp без этого потолка.
        """
        try:
            positions = KpReadinessService(db_path=self.db_path).list_positions(kp_id)
        except _TRAFFIC_LIGHT_SOURCE_ERRORS:
            raise
        except Exception as exc:
            raise RuntimeError(
                f"KpReadinessService.list_positions недоступен для КП {kp_id}"
            ) from exc

        by_identity: dict[tuple[Any, ...], int] = {}
        for pos in positions:
            key = self._plate_identity_key(
                pos.plate_name, pos.length_m, pos.width_m, pos.load_class
            )
            by_identity[key] = int(pos.on_sgp or 0)

        sgp_send = self._load_sgp_net_qty_by_demand_id(kp_id)
        journal_identities = self._load_sgp_send_identities(kp_id)

        groups: dict[tuple[Any, ...], list[tuple[int, int]]] = {}
        for plate_id, meta in plates.items():
            key = self._plate_identity_key(
                meta.get("plate_name"),
                meta.get("length_m"),
                meta.get("width_m"),
                meta.get("load_class"),
            )
            qty = int(meta.get("qty") or 0)
            groups.setdefault(key, []).append((int(plate_id), qty))

        produced: dict[int, int] = {}
        for key, members in groups.items():
            on_sgp = by_identity.get(key, 0)
            remaining_qtys = [q for _, q in members]
            log_weights = [int(sgp_send.get(pid, 0)) for pid, _ in members]
            journal_exists = key in journal_identities or sum(log_weights) > 0
            if journal_exists:
                allocated = self._allocate_largest_remainder(
                    on_sgp, log_weights, cap_to_weights=False
                )
            elif cap_to_remaining_qty:
                allocated = self._allocate_largest_remainder(on_sgp, remaining_qtys)
            else:
                weights = (
                    remaining_qtys
                    if sum(remaining_qtys) > 0
                    else [1] * len(members)
                )
                allocated = self._allocate_largest_remainder(
                    on_sgp, weights, cap_to_weights=False
                )
            for (plate_id, qty), alloc in zip(members, allocated, strict=True):
                value = int(alloc)
                if cap_to_remaining_qty:
                    value = min(value, int(qty))
                produced[plate_id] = value
        return produced

    def _load_sgp_net_qty_by_demand_id(self, kp_id: int) -> dict[int, int]:
        """Сколько штук ключа спроса ещё лежит на СГП: send минус unlink плюс relink."""
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT plate_id, origin_plate_id, reason, COALESCE(SUM(qty), 0)
                FROM plate_status_log
                WHERE kp_id = ?
                  AND reason IN (?, ?, ?)
                  AND plate_id IS NOT NULL
                GROUP BY plate_id, origin_plate_id, reason
                """,
                (
                    int(kp_id),
                    PlateTransitionReason.SGP_SEND.value,
                    PlateTransitionReason.SGP_UNLINK.value,
                    PlateTransitionReason.SGP_RELINK.value,
                ),
            )
            totals: dict[int, int] = {}
            for plate_id, origin_plate_id, reason, qty in cur.fetchall():
                demand_id = self._demand_plate_id(plate_id, origin_plate_id)
                delta = int(qty or 0)
                if str(reason) == PlateTransitionReason.SGP_UNLINK.value:
                    delta = -delta
                totals[demand_id] = totals.get(demand_id, 0) + delta
            return {
                demand_id: max(0, qty) for demand_id, qty in totals.items()
            }
        finally:
            conn.close()

    def _load_sgp_send_identities(self, kp_id: int) -> set[tuple[Any, ...]]:
        """Марки, по которым журнал sgp_send уже есть, даже если строка удалена."""
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            conn.row_factory = sqlite3.Row
            cur = conn.cursor()
            plates = {}
            cur.execute(
                """
                SELECT id, origin_plate_id, plate_name, length_m, width_m, load_class
                FROM kp_plates
                WHERE kp_id = ?
                """,
                (int(kp_id),),
            )
            for row in cur.fetchall():
                demand_id = self._demand_plate_id(row["id"], row["origin_plate_id"])
                plates[demand_id] = row
            cur.execute(
                """
                SELECT plate_id, origin_plate_id, plate_name, length_m, width_m, load_class
                FROM plate_status_log
                WHERE kp_id = ?
                  AND reason = ?
                """,
                (int(kp_id), PlateTransitionReason.SGP_SEND.value),
            )
            log_rows = cur.fetchall()
            cur.execute(
                """
                SELECT origin_plate_id, plate_name, length_m, width_m, load_class
                FROM completed_plates
                WHERE kp_id = ?
                """,
                (int(kp_id),),
            )
            completed_rows = cur.fetchall()
            warehouse_by_origin = {
                int(origin): (name, length_m, width_m, load_class)
                for origin, name, length_m, width_m, load_class in completed_rows
                if origin is not None and str(origin).strip() != ""
            }
            identities: set[tuple[Any, ...]] = set()
            for plate_id, origin_plate_id, plate_name, log_length, log_width, log_load in log_rows:
                demand_id = self._demand_plate_id(plate_id, origin_plate_id)
                live = plates.get(demand_id)
                if live is not None:
                    identities.add(
                        self._plate_identity_key(
                            live["plate_name"],
                            live["length_m"],
                            live["width_m"],
                            live["load_class"],
                        )
                    )
                    continue
                length_m, width_m, load_class = (log_length, log_width, log_load)
                if not self._dims_known(length_m, width_m, load_class):
                    warehouse = warehouse_by_origin.get(demand_id)
                    if warehouse is not None:
                        warehouse_name, length_m, width_m, load_class = warehouse
                        if not plate_name and warehouse_name:
                            plate_name = warehouse_name
                if not self._dims_known(length_m, width_m, load_class):
                    unique = self._unique_warehouse_identity_for_name(
                        completed_rows, plate_name
                    )
                    if unique is not None:
                        length_m, width_m, load_class = unique
                identities.add(
                    self._plate_identity_key(
                        plate_name, length_m, width_m, load_class
                    )
                )
            return identities
        finally:
            conn.close()

    def _map_demand_qty_to_live_plate_ids(
        self,
        kp_id: int,
        produced_by_demand: dict[int, int],
    ) -> dict[int, int]:
        """Переносит выпуск ключа спроса на живые plate_id backlog.

        Владелец — строка «в производстве», если она есть: после разреза
        исходный ключ может остаться в плане, а срочные читают остаток.
        """
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT id, origin_plate_id, status
                FROM kp_plates
                WHERE kp_id = ?
                """,
                (int(kp_id),),
            )
            live_rows = [
                (
                    int(plate_id),
                    self._demand_plate_id(plate_id, origin_plate_id),
                    str(status or ""),
                )
                for plate_id, origin_plate_id, status in cur.fetchall()
            ]
        finally:
            conn.close()

        in_production = PlateStatus.IN_PRODUCTION.value
        owner_by_demand: dict[int, int] = {}
        for plate_id, demand_id, status in live_rows:
            current = owner_by_demand.get(demand_id)
            if current is None:
                owner_by_demand[demand_id] = plate_id
                continue
            current_status = next(
                row_status
                for row_id, _demand, row_status in live_rows
                if row_id == current
            )
            challenger_prod = status == in_production
            current_prod = current_status == in_production
            if challenger_prod and not current_prod:
                owner_by_demand[demand_id] = plate_id
            elif challenger_prod == current_prod and (
                plate_id == demand_id
                or (current != demand_id and plate_id < current)
            ):
                owner_by_demand[demand_id] = plate_id

        mapped: dict[int, int] = {}
        for plate_id, demand_id, _status in live_rows:
            if owner_by_demand.get(demand_id) == plate_id:
                mapped[plate_id] = int(produced_by_demand.get(demand_id, 0))
            else:
                mapped[plate_id] = 0
        return mapped

    def _load_planned_qty_by_demand_id(self, kp_id: int) -> dict[int, int]:
        """Сколько штук ключа спроса уже лежит в плане и ещё не ушло на СГП."""
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        try:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT id, origin_plate_id, qty
                FROM kp_plates
                WHERE kp_id = ?
                  AND status = ?
                  AND plan_id IS NOT NULL
                  AND plan_id != ''
                """,
                (int(kp_id), PlateStatus.IN_PLAN.value),
            )
            totals: dict[int, int] = {}
            for plate_id, origin_plate_id, qty in cur.fetchall():
                demand_id = self._demand_plate_id(plate_id, origin_plate_id)
                totals[demand_id] = totals.get(demand_id, 0) + int(qty or 0)
            return totals
        finally:
            conn.close()

    def _demand_save_ceiling(
        self,
        kp_id: int,
        plate_qty: dict[int, dict[str, Any]],
    ) -> dict[int, int]:
        """Потолок PUT: живой qty ключа плюс текущий on_sgp того же ключа."""
        plates_meta = self._load_plates_meta(kp_id)
        on_sgp = self._load_produced_by_plate_id(
            kp_id, plates_meta, cap_to_remaining_qty=False
        )
        ceiling: dict[int, int] = {}
        demand_ids = set(plate_qty) | set(plates_meta) | set(on_sgp)
        for demand_id in demand_ids:
            live = int((plate_qty.get(demand_id) or {}).get("qty") or 0)
            ceiling[int(demand_id)] = live + int(on_sgp.get(demand_id, 0))
        return ceiling

    @staticmethod
    def _demand_plate_id(plate_id: Any, origin_plate_id: Any) -> int:
        if origin_plate_id is not None and str(origin_plate_id).strip() != "":
            return int(origin_plate_id)
        return int(plate_id)

    @staticmethod
    def _allocate_largest_remainder(
        total: int,
        weights: list[int],
        *,
        cap_to_weights: bool = True,
    ) -> list[int]:
        """Пропорциональное целое распределение.

        При cap_to_weights Σ result = min(total, Σ weights); иначе Σ result = total,
        если Σ weights > 0.
        """
        n = len(weights)
        if n == 0:
            return []
        sum_w = sum(weights)
        if total <= 0 or sum_w <= 0:
            return [0] * n
        capped = min(int(total), sum_w) if cap_to_weights else int(total)
        exact = [capped * w / sum_w for w in weights]
        floors = [int(x) for x in exact]
        leftover = capped - sum(floors)
        order = sorted(
            range(n),
            key=lambda i: (-(exact[i] - floors[i]), i),
        )
        for i in order[:leftover]:
            floors[i] += 1
        return floors

    @staticmethod
    def _dims_known(length_m: Any, width_m: Any, load_class: Any) -> bool:
        return length_m is not None and width_m is not None and load_class is not None

    @staticmethod
    def _unique_warehouse_identity_for_name(
        warehouse_rows: list[Any],
        plate_name: Any,
    ) -> tuple[Any, Any, Any] | None:
        """Одна известная identity марки на складе; две длины не выбираем."""
        target = str(plate_name or "")
        if not target:
            return None
        identities: dict[tuple[Any, ...], tuple[Any, Any, Any]] = {}
        for row in warehouse_rows:
            name = row[1]
            length_m, width_m, load_class = row[2], row[3], row[4]
            if str(name or "") != target:
                continue
            if not DeliveryScheduleService._dims_known(length_m, width_m, load_class):
                continue
            try:
                key = (
                    round(float(length_m), 3),
                    round(float(width_m), 3),
                    int(load_class),
                )
            except (TypeError, ValueError):
                continue
            identities[key] = (length_m, width_m, load_class)
        if len(identities) == 1:
            return next(iter(identities.values()))
        return None

    @staticmethod
    def _plate_identity_key(
        plate_name: Any,
        length_m: Any,
        width_m: Any,
        load_class: Any,
    ) -> tuple[Any, ...]:
        try:
            length_key = round(float(length_m or 0), 3)
        except (TypeError, ValueError):
            length_key = 0.0
        try:
            width_key = round(float(width_m or 0), 3)
        except (TypeError, ValueError):
            width_key = 0.0
        return (str(plate_name or ""), length_key, width_key, load_class)

    def _load_occupancy(self) -> dict[str, dict]:
        """days_info из production-календаря той же БД, что и график."""
        try:
            calendar = PlanDistributionService().get_global_calendar_info(
                PlanRepository(db_path=self.db_path)
            )
        except _TRAFFIC_LIGHT_SOURCE_ERRORS:
            raise
        except Exception as exc:
            raise RuntimeError("get_global_calendar_info недоступен") from exc
        if not calendar:
            return {}
        days_info = calendar.get("days_info") or {}
        if not isinstance(days_info, dict):
            return {}
        return days_info

    @staticmethod
    def _collect_workdays(
        *,
        today_iso: str,
        produce_by_dates: list[str],
    ) -> set[str]:
        today_d = date.fromisoformat(today_iso)
        end = today_d + timedelta(days=_WORKDAYS_HORIZON_DAYS)
        for raw in produce_by_dates:
            try:
                pb = date.fromisoformat(raw)
            except ValueError:
                continue
            end = max(end, pb + timedelta(days=_WORKDAYS_AFTER_PRODUCE_BY))

        holidays = load_holidays()
        extra_workdays = load_extra_workdays()
        workdays: set[str] = set()
        current = today_d
        while current <= end:
            if is_working_day(current, holidays, extra_workdays):
                workdays.add(current.isoformat())
            current += timedelta(days=1)
        return workdays

    # ------------------------------------------------------------------
    # validation / DB helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _fetch_offer(cur: sqlite3.Cursor, kp_id: int) -> dict[str, Any] | None:
        cur.execute(
            """
            SELECT
                ko.kp_id,
                ko.customer_name,
                ko.manager_name,
                m.status,
                m.owner_user_id
            FROM KP_offers ko
            LEFT JOIN kp_meta m ON ko.kp_id = m.kp_id
            WHERE ko.kp_id = ?
            """,
            (int(kp_id),),
        )
        row = cur.fetchone()
        return dict(row) if row else None

    @staticmethod
    def _fetch_schedule(cur: sqlite3.Cursor, kp_id: int) -> sqlite3.Row | None:
        cur.execute(
            """
            SELECT id, kp_id, invoice_number, contract_number, status,
                   created_at, updated_at
            FROM delivery_schedule
            WHERE kp_id = ?
            """,
            (int(kp_id),),
        )
        return cur.fetchone()

    @staticmethod
    def _load_plate_qty_map(cur: sqlite3.Cursor, kp_id: int) -> dict[int, dict[str, Any]]:
        cur.execute(
            """
            SELECT id, origin_plate_id, plate_name, qty
            FROM kp_plates
            WHERE kp_id = ?
            """,
            (int(kp_id),),
        )
        result: dict[int, dict[str, Any]] = {}
        for row in cur.fetchall():
            demand_id = DeliveryScheduleService._demand_plate_id(
                row["id"], row["origin_plate_id"]
            )
            current = result.get(demand_id)
            if current is None:
                result[demand_id] = {
                    "plate_name": row["plate_name"],
                    "qty": int(row["qty"]),
                }
            else:
                current["qty"] = int(current["qty"]) + int(row["qty"])
        cur.execute(
            """
            SELECT DISTINCT i.plate_id
            FROM delivery_batch_item i
            JOIN delivery_batch b ON b.id = i.batch_id
            JOIN delivery_schedule s ON s.id = b.schedule_id
            WHERE s.kp_id = ?
            """,
            (int(kp_id),),
        )
        for (plate_id,) in cur.fetchall():
            demand_id = int(plate_id)
            result.setdefault(
                demand_id,
                {"plate_name": None, "qty": 0},
            )
        return result

    def _load_demand_positions(self, kp_id: int) -> list[dict[str, Any]]:
        """Позиции спроса: живые ключи ∪ исторические после purge; qty = live + on_sgp."""
        plates_meta = self._load_plates_meta(kp_id)
        on_sgp = self._load_produced_by_plate_id(
            kp_id, plates_meta, cap_to_remaining_qty=False
        )
        demand_ids = sorted(set(plates_meta) | set(on_sgp))
        positions: list[dict[str, Any]] = []
        for demand_id in demand_ids:
            meta = plates_meta.get(demand_id) or {}
            live = int(meta.get("qty") or 0)
            qty = live + int(on_sgp.get(demand_id, 0))
            plate_name = meta.get("plate_name")
            positions.append(
                {
                    "id": int(demand_id),
                    "plate_name": plate_name,
                    "name": plate_name or "",
                    "qty": qty,
                    "length_m": meta.get("length_m"),
                    "width_m": meta.get("width_m"),
                    "load_class": meta.get("load_class"),
                }
            )
        return positions

    def _load_kp_plates_for_import(self, kp_id: int) -> list[dict[str, Any]]:
        """Позиции КП для шаблона и импорта: ключ спроса и потолок D18."""
        return self._load_demand_positions(kp_id)

    @staticmethod
    def _validate_batches_against_plates(
        payload: DeliverySchedulePut,
        plate_qty: dict[int, dict[str, Any]],
        save_ceiling: dict[int, int] | None = None,
    ) -> None:
        totals: dict[int, int] = {}
        for batch in payload.batches:
            for item in batch.items:
                plate_id = int(item.plate_id)
                if plate_id not in plate_qty:
                    raise DeliveryScheduleValidationError(
                        f"Позиция plate_id={plate_id} не принадлежит этому КП"
                    )
                totals[plate_id] = totals.get(plate_id, 0) + int(item.qty)

        for plate_id, total in totals.items():
            live = int(plate_qty[plate_id]["qty"])
            allowed = (
                int(save_ceiling[plate_id])
                if save_ceiling is not None and plate_id in save_ceiling
                else live
            )
            if total > allowed:
                name = plate_qty[plate_id]["plate_name"] or f"#{plate_id}"
                raise DeliveryScheduleValidationError(
                    f"Сумма по позиции «{name}» (plate_id={plate_id}): "
                    f"{total} шт. превышает количество в КП ({allowed} шт.)"
                )

    @staticmethod
    def _upsert_schedule_header(
        cur: sqlite3.Cursor,
        kp_id: int,
        payload: DeliverySchedulePut,
        now: str,
    ) -> int:
        cur.execute(
            "SELECT id FROM delivery_schedule WHERE kp_id = ?",
            (int(kp_id),),
        )
        row = cur.fetchone()
        invoice = payload.invoice_number
        contract = payload.contract_number
        if row is not None:
            schedule_id = int(row["id"])
            cur.execute(
                """
                UPDATE delivery_schedule
                SET invoice_number = ?,
                    contract_number = ?,
                    updated_at = ?
                WHERE id = ?
                """,
                (invoice, contract, now, schedule_id),
            )
            return schedule_id

        cur.execute(
            """
            INSERT INTO delivery_schedule (
                kp_id, invoice_number, contract_number, status,
                created_at, updated_at
            ) VALUES (?, ?, ?, 'draft', ?, ?)
            """,
            (int(kp_id), invoice, contract, now, now),
        )
        return int(cur.lastrowid)

    @staticmethod
    def _existing_batch_ids(cur: sqlite3.Cursor, schedule_id: int | None) -> set[int]:
        if schedule_id is None:
            return set()
        cur.execute(
            "SELECT id FROM delivery_batch WHERE schedule_id = ?",
            (int(schedule_id),),
        )
        return {int(row["id"] if isinstance(row, sqlite3.Row) else row[0]) for row in cur.fetchall()}

    @classmethod
    def _validate_batch_ids(
        cls,
        cur: sqlite3.Cursor,
        schedule_id: int | None,
        payload: DeliverySchedulePut,
    ) -> None:
        existing = cls._existing_batch_ids(cur, schedule_id)
        seen: set[int] = set()
        for batch in payload.batches:
            if batch.id is None:
                continue
            batch_id = int(batch.id)
            if batch_id in seen:
                raise DeliveryScheduleValidationError("повтор номера партии")
            if batch_id not in existing:
                raise DeliveryScheduleValidationError(
                    "партия не принадлежит этому графику"
                )
            seen.add(batch_id)

    @staticmethod
    def _insert_batch_items(
        cur: sqlite3.Cursor,
        batch_id: int,
        batch: Any,
    ) -> None:
        for item in batch.items:
            cur.execute(
                """
                INSERT INTO delivery_batch_item (batch_id, plate_id, qty)
                VALUES (?, ?, ?)
                """,
                (batch_id, int(item.plate_id), int(item.qty)),
            )

    @classmethod
    def _upsert_batches(
        cls,
        cur: sqlite3.Cursor,
        schedule_id: int,
        payload: DeliverySchedulePut,
    ) -> None:
        kept_ids: list[int] = []
        for index, batch in enumerate(payload.batches):
            sort_order = int(batch.sort_order) if batch.sort_order is not None else index
            if batch.id is not None:
                batch_id = int(batch.id)
                cur.execute(
                    """
                    UPDATE delivery_batch
                    SET name = ?,
                        deliver_from = ?,
                        deliver_to = ?,
                        produce_by = ?,
                        sort_order = ?
                    WHERE id = ? AND schedule_id = ?
                    """,
                    (
                        batch.name,
                        batch.deliver_from,
                        batch.deliver_to,
                        batch.produce_by,
                        sort_order,
                        batch_id,
                        int(schedule_id),
                    ),
                )
                if cur.rowcount != 1:
                    raise DeliveryScheduleValidationError(
                        "партия не принадлежит этому графику"
                    )
                cur.execute(
                    """
                    DELETE FROM delivery_batch_item
                    WHERE batch_id = ?
                      AND EXISTS (
                          SELECT 1 FROM delivery_batch
                          WHERE id = ? AND schedule_id = ?
                      )
                    """,
                    (batch_id, batch_id, int(schedule_id)),
                )
                cls._insert_batch_items(cur, batch_id, batch)
                kept_ids.append(batch_id)
                continue

            cur.execute(
                """
                INSERT INTO delivery_batch (
                    schedule_id, name, deliver_from, deliver_to,
                    produce_by, sort_order
                ) VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    int(schedule_id),
                    batch.name,
                    batch.deliver_from,
                    batch.deliver_to,
                    batch.produce_by,
                    sort_order,
                ),
            )
            batch_id = int(cur.lastrowid)
            cls._insert_batch_items(cur, batch_id, batch)
            kept_ids.append(batch_id)

        if kept_ids:
            placeholders = ",".join("?" for _ in kept_ids)
            cur.execute(
                f"""
                DELETE FROM delivery_batch
                WHERE schedule_id = ? AND id NOT IN ({placeholders})
                """,
                (int(schedule_id), *kept_ids),
            )
        else:
            cur.execute(
                "DELETE FROM delivery_batch WHERE schedule_id = ?",
                (int(schedule_id),),
            )

    def _build_view(
        self,
        cur: sqlite3.Cursor,
        schedule: sqlite3.Row,
    ) -> DeliveryScheduleView:
        schedule_id = int(schedule["id"])
        cur.execute(
            """
            SELECT id, name, deliver_from, deliver_to, produce_by, sort_order
            FROM delivery_batch
            WHERE schedule_id = ?
            ORDER BY sort_order ASC, id ASC
            """,
            (schedule_id,),
        )
        batch_rows = cur.fetchall()
        batches: list[BatchOut] = []
        for brow in batch_rows:
            batch_id = int(brow["id"])
            cur.execute(
                """
                SELECT
                    i.plate_id,
                    i.qty,
                    COALESCE(
                        p.plate_name,
                        (
                            SELECT p2.plate_name
                            FROM kp_plates p2
                            WHERE p2.origin_plate_id = i.plate_id
                            LIMIT 1
                        ),
                        (
                            SELECT l.plate_name
                            FROM plate_status_log l
                            WHERE l.plate_id = i.plate_id
                               OR l.origin_plate_id = i.plate_id
                            ORDER BY l.id DESC
                            LIMIT 1
                        )
                    ) AS plate_name
                FROM delivery_batch_item i
                LEFT JOIN kp_plates p ON p.id = i.plate_id
                WHERE i.batch_id = ?
                ORDER BY i.id ASC
                """,
                (batch_id,),
            )
            items = [
                BatchItemOut(
                    plate_id=int(irow["plate_id"]),
                    qty=int(irow["qty"]),
                    plate_name=irow["plate_name"],
                    changed=False,
                )
                for irow in cur.fetchall()
            ]
            batches.append(
                BatchOut(
                    id=batch_id,
                    name=str(brow["name"]),
                    deliver_from=str(brow["deliver_from"]),
                    deliver_to=str(brow["deliver_to"]),
                    produce_by=str(brow["produce_by"]),
                    items=items,
                    sort_order=int(brow["sort_order"] or 0),
                    status=None,
                    ready_date=None,
                    hint=None,
                    changed=False,
                )
            )

        kp_id = int(schedule["kp_id"])
        positions = [
            DemandPositionOut(
                id=int(item["id"]),
                name=str(item.get("name") or item.get("plate_name") or ""),
                qty=int(item.get("qty") or 0),
            )
            for item in self._load_demand_positions(kp_id)
        ]
        return DeliveryScheduleView(
            id=schedule_id,
            kp_id=kp_id,
            invoice_number=schedule["invoice_number"],
            contract_number=schedule["contract_number"],
            status=schedule["status"] or "draft",
            batches=batches,
            updated_at=str(schedule["updated_at"]),
            positions=positions,
        )
