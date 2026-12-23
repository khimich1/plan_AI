from __future__ import annotations

import sqlite3
from collections import defaultdict
from collections.abc import Sequence
from datetime import datetime

from app.core.settings import get_settings
from app.domain.enums import PlateStatus
from app.repositories.kp_offers_repository import KpOffersRepository
from core.kp import offers_write


def _plate_candidate_dict(plate: dict) -> dict:
    return {
        "id": int(plate["id"]),
        "plate_name": plate.get("plate_name") or "",
        "length_m": float(plate.get("length_m") or 0.0),
        "width_m": float(plate.get("width_m") or 0.0),
        "load_class": (
            int(plate["load_class"]) if plate.get("load_class") is not None else None
        ),
        "qty": int(plate.get("qty") or 0),
    }


class KpRepository:
    def __init__(self, db_path: str | None = None) -> None:
        settings = get_settings()
        self.db_path = db_path or str(settings.plita_db_path)
        self._offers = KpOffersRepository(self.db_path)

    def save_offer(
        self,
        *,
        customer_name: str,
        manager_name: str,
        creation_date: str | None = None,
        discount_percent: float = 0.0,
        logistics_cost: float = 0.0,
        delivery_conditions: str = "",
        payment_conditions: str = "",
        execution_terms: str = "",
        status: str = "в работе",
        order_data: Sequence[dict] | None = None,
        xlsx_path: str | None = None,
        owner_user_id: int | None = None,
        product_type: str = "plates",
        pile_logistics_cost: float = 0.0,
        pile_trip_overrides: dict | None = None,
        counterparty_id: int | None = None,
        customer_inn: str | None = None,
        customer_kpp: str | None = None,
        fbs_lm_delivery_enabled: bool = False,
        long_pile_delivery_enabled: bool = False,
        long_pile_delivery: dict | None = None,
        delivery_sum_enabled: bool = False,
        delivery_sum_rub: float = 0,
    ) -> int:
        return offers_write.save_kp_to_db(
            creation_date=creation_date or datetime.now().strftime("%d.%m.%Y"),
            order_data=list(order_data or []),
            xlsx_file_path=xlsx_path,
            customer_name=customer_name,
            manager_name=manager_name,
            discount_percent=discount_percent,
            logistics_cost=logistics_cost,
            delivery_conditions=delivery_conditions,
            payment_conditions=payment_conditions,
            execution_terms=execution_terms,
            status=status,
            owner_user_id=owner_user_id,
            product_type=product_type,
            db_path=self.db_path,
            pile_logistics_cost=pile_logistics_cost,
            pile_trip_overrides=pile_trip_overrides,
            counterparty_id=counterparty_id,
            customer_inn=customer_inn,
            customer_kpp=customer_kpp,
            fbs_lm_delivery_enabled=fbs_lm_delivery_enabled,
            long_pile_delivery_enabled=long_pile_delivery_enabled,
            long_pile_delivery=long_pile_delivery,
            delivery_sum_enabled=delivery_sum_enabled,
            delivery_sum_rub=delivery_sum_rub,
        )

    def update_offer_from_order_data(
        self,
        kp_id: int,
        order_data: Sequence[dict] | None = None,
        *,
        customer_name: str | None = None,
        manager_name: str | None = None,
        discount_percent: float | None = None,
        logistics_cost: float | None = None,
        delivery_conditions: str | None = None,
        payment_conditions: str | None = None,
        execution_terms: str | None = None,
        xlsx_path: str | None = None,
        product_type: str = "plates",
        pile_logistics_cost: float | None = None,
        pile_trip_overrides: dict | None = None,
        fbs_lm_delivery_enabled: bool | None = None,
        long_pile_delivery_enabled: bool | None = None,
        long_pile_delivery: dict | None = None,
        delivery_sum_enabled: bool | None = None,
        delivery_sum_rub: float | None = None,
        _external_conn: sqlite3.Connection | None = None,
        changed_by: str | None = None,
        history_source: str = "edit",
    ) -> int:
        """Append/update existing KP by ``line_id`` (same ``kp_id``)."""
        return offers_write.update_kp_from_order_data(
            kp_id,
            list(order_data or []),
            xlsx_file_path=xlsx_path,
            customer_name=customer_name,
            manager_name=manager_name,
            discount_percent=discount_percent,
            logistics_cost=logistics_cost,
            delivery_conditions=delivery_conditions,
            payment_conditions=payment_conditions,
            execution_terms=execution_terms,
            product_type=product_type,
            db_path=self.db_path,
            pile_logistics_cost=pile_logistics_cost,
            pile_trip_overrides=pile_trip_overrides,
            fbs_lm_delivery_enabled=fbs_lm_delivery_enabled,
            long_pile_delivery_enabled=long_pile_delivery_enabled,
            long_pile_delivery=long_pile_delivery,
            delivery_sum_enabled=delivery_sum_enabled,
            delivery_sum_rub=delivery_sum_rub,
            _external_conn=_external_conn,
            changed_by=changed_by,
            history_source=history_source,
        )

    def list_offers_grouped(self, **list_filters) -> dict[str, list[dict]]:
        return self._offers.list_grouped(**list_filters)

    def list_offers(self, limit: int = 100) -> list[dict]:
        query = """
        SELECT o.kp_id, o.creation_date, o.customer_name, o.manager_name,
               o.discount_percent, o.subtotal, o.vat_amount, o.total_amount,
               o.counterparty_id, o.customer_inn, o.customer_kpp,
               COALESCE(m.status, 'в работе') AS status
        FROM KP_offers o
        LEFT JOIN kp_meta m ON m.kp_id = o.kp_id
        ORDER BY o.kp_id DESC
        LIMIT ?
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.cursor()
            cursor.execute(query, (limit,))
            return [dict(row) for row in cursor.fetchall()]

    def get_offer(self, kp_id: int) -> dict | None:
        return self._offers.get_by_id(kp_id)

    def update_offer_counterparty(
        self,
        kp_id: int,
        *,
        counterparty_id: int,
        customer_name: str,
        customer_inn: str | None,
        customer_kpp: str | None,
    ) -> bool:
        return offers_write.update_kp_counterparty(
            kp_id,
            counterparty_id=counterparty_id,
            customer_name=customer_name,
            customer_inn=customer_inn,
            customer_kpp=customer_kpp,
            db_path=self.db_path,
        )

    def update_offer_discount(self, kp_id: int, discount_percent: float) -> bool:
        return offers_write.update_kp_discount(kp_id, discount_percent, self.db_path)

    def update_offer_logistics_cost(self, kp_id: int, logistics_cost: float) -> bool:
        return offers_write.update_kp_logistics_cost(kp_id, logistics_cost, self.db_path)

    def update_offer_status(self, kp_id: int, status: str) -> bool:
        return offers_write.update_kp_status(kp_id, status, self.db_path)

    def update_offer_execution_date(self, kp_id: int, execution_date: str) -> bool:
        return offers_write.update_kp_execution_date(kp_id, execution_date, self.db_path)

    def delete_offer(self, kp_id: int) -> bool:
        return offers_write.delete_kp_by_id(kp_id, self.db_path)

    def get_completion_percentage(self, kp_id: int) -> dict:
        return self._offers.get_completion_percentage(kp_id)

    def list_production_candidates(self, limit: int = 500) -> list[dict]:
        query = """
        SELECT kp_id, id, plate_name, length_m, width_m, load_class, qty,
               status, plan_id, length_dm_raw, nomenclature_id
        FROM kp_plates
        WHERE status IN ('в производстве', 'в плане')
        ORDER BY kp_id DESC, id ASC
        LIMIT ?
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.cursor()
            cursor.execute(query, (limit,))
            return [dict(row) for row in cursor.fetchall()]

    def list_kps_in_production(self) -> list[dict]:
        """Возвращает список КП со статусом 'в работе' с метриками выполнения."""
        # Include mono plates and mixed-with-plates; exclude non-plate KPs
        # (piles/FBS/etc.) via presence of kp_plates rows, not product_type alone.
        query = """
        SELECT o.kp_id, o.customer_name, o.creation_date, o.execution_terms,
               o.order_number_1c,
               EXISTS (
                   SELECT 1
                   FROM delivery_schedule s
                   JOIN delivery_batch b ON b.schedule_id = s.id
                   WHERE s.kp_id = o.kp_id
               ) AS has_delivery_batch
        FROM KP_offers o
        JOIN kp_meta m ON m.kp_id = o.kp_id
        WHERE m.status = 'в работе'
          AND EXISTS (
              SELECT 1 FROM kp_plates p WHERE p.kp_id = o.kp_id
          )
        ORDER BY o.kp_id ASC
        """
        result: list[dict] = []
        plates_by_kp: dict[int, list[dict]] = defaultdict(list)
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.cursor()
            cursor.execute(query)
            rows = [dict(row) for row in cursor.fetchall()]

            if rows:
                kp_ids = [int(r["kp_id"]) for r in rows]
                placeholders = ",".join("?" * len(kp_ids))
                plates_query = f"""
                SELECT kp_id, id, plate_name, length_m, width_m, load_class, qty
                FROM kp_plates
                WHERE status = ? AND kp_id IN ({placeholders})
                ORDER BY kp_id ASC, position_number, id
                """
                cursor.execute(
                    plates_query,
                    (PlateStatus.IN_PRODUCTION.value, *kp_ids),
                )
                for plate_row in cursor.fetchall():
                    plate = dict(plate_row)
                    plates_by_kp[int(plate["kp_id"])].append(_plate_candidate_dict(plate))

        qty_by_kp = self._fetch_qty_breakdown([int(r["kp_id"]) for r in rows]) if rows else {}

        for row in rows:
            kp_id = int(row["kp_id"])
            completion = self._offers.get_completion_percentage(kp_id)
            in_plan = self._offers.get_plates_in_plan_percentage(kp_id)
            total_length_m = self._offers.get_total_length(kp_id)
            qty = qty_by_kp.get(kp_id) or {
                "remaining_qty": 0,
                "in_plan_qty": 0,
                "on_sgp_qty": 0,
            }

            invoice = str(row.get("order_number_1c") or "").strip()
            result.append(
                {
                    "kp_id": kp_id,
                    "customer_name": row.get("customer_name") or "",
                    "creation_date": row.get("creation_date") or "",
                    "execution_terms": row.get("execution_terms") or "",
                    "order_number_1c": invoice or None,
                    "has_delivery_batch": bool(row.get("has_delivery_batch")),
                    "total_plates": int(completion.get("total_plates", 0)),
                    "completed_plates": int(completion.get("completed_plates", 0)),
                    "completion_pct": float(completion.get("percentage", 0.0)),
                    "in_plan_pct": float(in_plan.get("percentage", 0.0)),
                    "total_length_m": round(float(total_length_m), 2),
                    "remaining_qty": qty["remaining_qty"],
                    "in_plan_qty": qty["in_plan_qty"],
                    "on_sgp_qty": qty["on_sgp_qty"],
                    "plates": plates_by_kp.get(kp_id, []),
                }
            )
        return result

    def fetch_plates_in_statuses(
        self,
        kp_ids: Sequence[int],
        statuses: Sequence[str],
    ) -> dict[int, list[dict]]:
        """Плиты ``kp_plates`` для набора КП и статусов (не меняет ``list_kps_in_production``)."""
        out: dict[int, list[dict]] = defaultdict(list)
        ids = [int(kid) for kid in kp_ids]
        status_list = [str(s) for s in statuses]
        if not ids or not status_list:
            return out
        id_ph = ",".join("?" * len(ids))
        st_ph = ",".join("?" * len(status_list))
        query = f"""
        SELECT kp_id, id, plate_name, length_m, width_m, load_class, qty
        FROM kp_plates
        WHERE kp_id IN ({id_ph}) AND status IN ({st_ph}) AND qty > 0
        ORDER BY kp_id ASC, position_number, id
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.cursor()
            cursor.execute(query, (*ids, *status_list))
            for plate_row in cursor.fetchall():
                plate = dict(plate_row)
                out[int(plate["kp_id"])].append(_plate_candidate_dict(plate))
        return out

    def _fetch_qty_breakdown(self, kp_ids: Sequence[int]) -> dict[int, dict[str, int]]:
        ids = [int(kid) for kid in kp_ids]
        out = {
            kid: {"remaining_qty": 0, "in_plan_qty": 0, "on_sgp_qty": 0} for kid in ids
        }
        if not ids:
            return out
        placeholders = ",".join("?" * len(ids))
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(
                f"""
                SELECT kp_id, status, COALESCE(SUM(qty), 0)
                FROM kp_plates
                WHERE kp_id IN ({placeholders})
                GROUP BY kp_id, status
                """,
                ids,
            )
            for kp_id, status, qty in cursor.fetchall():
                bucket = out[int(kp_id)]
                if status == PlateStatus.IN_PRODUCTION.value:
                    bucket["remaining_qty"] = int(qty or 0)
                elif status == PlateStatus.IN_PLAN.value:
                    bucket["in_plan_qty"] = int(qty or 0)
            cursor.execute(
                f"""
                SELECT kp_id, COALESCE(SUM(qty), 0)
                FROM completed_plates
                WHERE kp_id IN ({placeholders})
                GROUP BY kp_id
                """,
                ids,
            )
            for kp_id, qty in cursor.fetchall():
                if kp_id is None:
                    continue
                out[int(kp_id)]["on_sgp_qty"] = int(qty or 0)
        return out

    def get_plate_qty_remaining(self, plate_id: int) -> int:
        """Unplanned remaining qty for a single ``kp_plates`` row.

        Formula (per-row)::

            qty − Σ(qty WHERE id=plate_id AND status='в плане' AND plan_id IS NOT NULL)

        After the split model this is the row ``qty`` when the plate is still in
        production or stuck ``в плане`` without ``plan_id``; actively planned
        rows (``в плане`` + ``plan_id``) yield ``0``. Missing ``plate_id``
        returns ``0``.
        """
        query = """
        SELECT
            p.qty - COALESCE((
                SELECT SUM(q.qty)
                FROM kp_plates q
                WHERE q.id = p.id
                  AND q.status = ?
                  AND q.plan_id IS NOT NULL
            ), 0) AS qty_remaining
        FROM kp_plates p
        WHERE p.id = ?
        """
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(query, (PlateStatus.IN_PLAN.value, plate_id))
            row = cursor.fetchone()
            if row is None:
                return 0
            return int(row[0] or 0)

    def list_delivery_batch_items_for_in_production_plates(self) -> list[dict]:
        """Cross-KP delivery batch lines for plates still ``в производстве``.

        Returns dicts with keys ``plate_id``, ``batch_id``, ``produce_by``,
        ``qty``, ``batch_name``. SQL stays in the repository so services stay I/O-thin.
        """
        items_query = """
        SELECT
            i.plate_id AS demand_plate_id,
            s.kp_id AS kp_id,
            b.id AS batch_id,
            b.produce_by AS produce_by,
            i.qty AS qty,
            b.name AS batch_name
        FROM delivery_batch_item i
        JOIN delivery_batch b ON b.id = i.batch_id
        JOIN delivery_schedule s ON s.id = b.schedule_id
        ORDER BY i.plate_id ASC, b.produce_by ASC, b.id ASC, i.id ASC
        """
        plates_query = """
        SELECT id, kp_id, origin_plate_id
        FROM kp_plates
        WHERE status = ?
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.cursor()
            cursor.execute(plates_query, (PlateStatus.IN_PRODUCTION.value,))
            live_by_demand: dict[tuple[int, int], list[int]] = defaultdict(list)
            for row in cursor.fetchall():
                demand_id = (
                    int(row["origin_plate_id"])
                    if row["origin_plate_id"] is not None
                    else int(row["id"])
                )
                live_by_demand[(int(row["kp_id"]), demand_id)].append(int(row["id"]))

            cursor.execute(items_query)
            result: list[dict] = []
            for row in cursor.fetchall():
                demand_id = int(row["demand_plate_id"])
                kp_id = int(row["kp_id"])
                live_ids = live_by_demand.get((kp_id, demand_id)) or []
                if not live_ids:
                    continue
                owner_id = demand_id if demand_id in live_ids else min(live_ids)
                result.append(
                    {
                        "plate_id": owner_id,
                        "batch_id": int(row["batch_id"]),
                        "produce_by": row["produce_by"],
                        "qty": int(row["qty"]),
                        "batch_name": row["batch_name"],
                    }
                )
            return result
