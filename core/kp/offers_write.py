"""Write/admin SQL for commercial offers (KP) — extracted from kp_db_offers (A5 slice 5)."""

from __future__ import annotations

import sqlite3
import traceback
from dataclasses import dataclass
from typing import Dict, List, Optional

from core.destructive_db_guard import require_destructive_db_reset
from core.kp_db_common import DEFAULT_DB, _connect


@dataclass(frozen=True, slots=True)
class MovePromisePayload:
    """Promise journal write for ``commit_move_to_production`` (same SQLite tx)."""

    tracks_total: int
    promised_date: str
    allocations: tuple[tuple[str, int], ...]
    created_by: str
    created_at: str
    convert_hold_id: int | None = None
    due_date: str | None = None


def save_kp_to_db(
    creation_date: str,
    order_data: List[Dict],
    xlsx_file_path: Optional[str] = None,
    customer_name: Optional[str] = None,
    manager_name: Optional[str] = None,
    discount_percent: float = 0,
    delivery_conditions: Optional[str] = None,
    payment_conditions: Optional[str] = None,
    execution_terms: Optional[str] = None,
    status: str = "в работе",
    logistics_cost: float = 0.0,
    owner_user_id: int | None = None,
    product_type: str = "plates",
    db_path: str = DEFAULT_DB,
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
    """Сохраняет КП в базу.

    Оркестрация — :class:`core.kp_persistence_service.KpPersistenceService`.
    """
    from core.kp_persistence_service import KpPersistenceService

    return KpPersistenceService.save_kp_to_db(
        creation_date,
        order_data,
        xlsx_file_path,
        customer_name,
        manager_name,
        discount_percent,
        delivery_conditions,
        payment_conditions,
        execution_terms,
        status,
        logistics_cost,
        owner_user_id,
        product_type,
        db_path,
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


def update_kp_from_order_data(
    kp_id: int,
    order_data: List[Dict],
    xlsx_file_path: Optional[str] = None,
    customer_name: Optional[str] = None,
    manager_name: Optional[str] = None,
    discount_percent: float | None = None,
    delivery_conditions: Optional[str] = None,
    payment_conditions: Optional[str] = None,
    execution_terms: Optional[str] = None,
    logistics_cost: float | None = None,
    product_type: str = "plates",
    db_path: str = DEFAULT_DB,
    pile_logistics_cost: float | None = None,
    pile_trip_overrides: dict | None = None,
    fbs_lm_delivery_enabled: bool | None = None,
    long_pile_delivery_enabled: bool | None = None,
    long_pile_delivery: dict | None = None,
    delivery_sum_enabled: bool | None = None,
    delivery_sum_rub: float | None = None,
    _external_conn: Optional[sqlite3.Connection] = None,
    changed_by: Optional[str] = None,
    history_source: str = "edit",
) -> int:
    """Обновляет существующее КП (sync по line_id). Тот же ``kp_id``.

    Оркестрация — :class:`core.kp_persistence_service.KpPersistenceService`.
    ``_external_conn``: транзакция вызывающего, без commit/rollback/close.
    """
    from core.kp_persistence_service import KpPersistenceService

    return KpPersistenceService.update_kp_from_order_data(
        kp_id,
        order_data,
        xlsx_file_path=xlsx_file_path,
        customer_name=customer_name,
        manager_name=manager_name,
        discount_percent=discount_percent,
        delivery_conditions=delivery_conditions,
        payment_conditions=payment_conditions,
        execution_terms=execution_terms,
        logistics_cost=logistics_cost,
        product_type=product_type,
        db_path=db_path,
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


def update_kp_counterparty(
    kp_id: int,
    *,
    counterparty_id: int,
    customer_name: str,
    customer_inn: str | None,
    customer_kpp: str | None,
    db_path: str = DEFAULT_DB,
) -> bool:
    """Перезаписывает FK и снапшот контрагента у КП. Файлы не трогает."""
    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE KP_offers
            SET counterparty_id = ?, customer_name = ?, customer_inn = ?, customer_kpp = ?
            WHERE kp_id = ?
            """,
            (int(counterparty_id), customer_name, customer_inn, customer_kpp, int(kp_id)),
        )
        if cur.rowcount <= 0:
            conn.rollback()
            return False
        conn.commit()
        return True
    except Exception:
        conn.rollback()
        return False
    finally:
        conn.close()


def unbind_kp_counterparty(
    kp_id: int,
    *,
    customer_name: str,
    db_path: str = DEFAULT_DB,
) -> bool:
    """Пишет имя и снимает FK с реквизитами. ``counterparty_id`` становится SQL NULL.

    Запись проходит только если статус ещё «в архиве» и привязка ещё есть.
    """
    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE KP_offers
            SET counterparty_id = NULL,
                customer_name = ?,
                customer_inn = NULL,
                customer_kpp = NULL
            WHERE kp_id = ?
              AND counterparty_id IS NOT NULL
              AND EXISTS (
                SELECT 1 FROM kp_meta
                WHERE kp_meta.kp_id = KP_offers.kp_id
                  AND kp_meta.status = ?
              )
            """,
            (customer_name, int(kp_id), "в архиве"),
        )
        if cur.rowcount <= 0:
            conn.rollback()
            return False
        conn.commit()
        return True
    except Exception:
        conn.rollback()
        return False
    finally:
        conn.close()


def set_kp_counterparty_id(
    kp_id: int,
    counterparty_id: int,
    db_path: str = DEFAULT_DB,
) -> bool:
    """Пишет только пустой ``counterparty_id``. Имя и ИНН карточки не меняет."""
    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE KP_offers
            SET counterparty_id = ?
            WHERE kp_id = ? AND counterparty_id IS NULL
            """,
            (int(counterparty_id), int(kp_id)),
        )
        if cur.rowcount <= 0:
            conn.rollback()
            return False
        conn.commit()
        return True
    except Exception:
        conn.rollback()
        return False
    finally:
        conn.close()


def _write_line_discount_prices(
    cur: sqlite3.Cursor,
    kp_info: dict,
    *,
    current_discount: float,
    new_discount: float,
) -> None:
    """Пишет новую цену со скидкой во все таблицы строк, которые уже есть у КП."""
    from core.kp_order_data import _restore_unit_price, discount_percent_in_range
    from core.kp_persistence_service import _LINE_TABLE_BY_TYPE

    factor = 1.0 - float(new_discount) / 100.0
    for line_type, table in _LINE_TABLE_BY_TYPE.items():
        for row in kp_info.get(line_type) or []:
            row_id = row.get("id")
            if row_id is None:
                continue
            unit_price = _restore_unit_price(row, current_discount)
            cur.execute(
                f"UPDATE {table} SET discounted_price = ?, unit_price = ?, discount_percent = ? WHERE id = ?",
                (unit_price * factor, unit_price, float(new_discount), int(row_id)),
            )


def update_kp_discount(kp_id: int, new_discount: float, db_path: str = DEFAULT_DB) -> bool:
    """
    Обновляет процент скидки КП и пересчитывает итог.

    Скидка только на изделия во всех таблицах строк. Сохранённые поля доставки
    входят в итог как есть: ручная сумма не масштабируется, галочка здесь не
    снимается. Один процент пишется в шапку и в каждую существующую строку.
    Пустой заказ и скидка вне −100…100 возвращают False.
    """
    from core.kp_order_data import discount_percent_in_range

    if not discount_percent_in_range(new_discount):
        return False
    try:
        from core.commercial_pricing import (
            calculate_total_cost,
            coerce_delivery_sum_enabled,
            coerce_fbs_lm_delivery_enabled,
            coerce_long_pile_delivery_enabled,
        )
        from core.kp.offers_read import get_kp_by_id
        from core.kp_order_data import order_data_from_kp_info
        from core.kp_persistence_service import _clamp_delivery_sum_rub
        from core.pile_trip_pricing import coerce_pile_trip_overrides
    except ImportError:
        return False

    try:
        kp_info = get_kp_by_id(kp_id, db_path)
        if not kp_info:
            return False
        order_data = order_data_from_kp_info(kp_info)
        if not order_data:
            return False
        order_data = [{**item, "discount_percent": new_discount} for item in order_data]

        current_discount = float(kp_info.get("discount_percent") or 0.0)
        logistics_saved = max(0.0, float(kp_info.get("logistics_cost") or 0.0))
        pile_trip = max(0.0, float(kp_info.get("pile_logistics_cost") or 0.0))
        totals = calculate_total_cost(
            order_data,
            new_discount,
            logistics_cost=logistics_saved,
            db_path=db_path,
            require_all_priced=False,
            pile_logistics_cost=pile_trip,
            pile_trip_overrides=coerce_pile_trip_overrides(
                kp_info.get("pile_trip_overrides_json")
            ),
            pile_catalog_db_path=db_path,
            fbs_lm_delivery_enabled=coerce_fbs_lm_delivery_enabled(
                kp_info.get("fbs_lm_delivery_enabled")
            ),
            weight_catalog_db_path=db_path,
            long_pile_delivery_enabled=coerce_long_pile_delivery_enabled(
                kp_info.get("long_pile_delivery_enabled")
            ),
            long_pile_delivery=kp_info.get("long_pile_delivery_json"),
            delivery_sum_enabled=coerce_delivery_sum_enabled(
                kp_info.get("delivery_sum_enabled")
            ),
            delivery_sum_rub=_clamp_delivery_sum_rub(kp_info.get("delivery_sum_rub")),
            kp_id=kp_id,
        )
    except Exception:
        return False

    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE KP_offers SET discount_percent = ?, subtotal = ?, vat_amount = ?, total_amount = ?
            WHERE kp_id = ?
            """,
            (
                new_discount,
                totals["subtotal"],
                totals["vat_amount"],
                totals["total_with_vat"],
                kp_id,
            ),
        )
        _write_line_discount_prices(
            cur,
            kp_info,
            current_discount=current_discount,
            new_discount=new_discount,
        )
        conn.commit()
        return True
    except Exception:
        conn.rollback()
        return False
    finally:
        conn.close()


def update_kp_line_discount(
    kp_id: int,
    line_id: str,
    new_discount: float,
    db_path: str = DEFAULT_DB,
) -> bool:
    """Пишет процент одной строки и пересчитывает итог. Шапка и остальные строки не меняются."""
    from core.kp_order_data import _restore_unit_price, discount_percent_in_range

    if not discount_percent_in_range(new_discount):
        return False
    wanted = str(line_id or "").strip()
    if not wanted:
        return False
    try:
        from core.commercial_pricing import (
            calculate_total_cost,
            coerce_delivery_sum_enabled,
            coerce_fbs_lm_delivery_enabled,
            coerce_long_pile_delivery_enabled,
        )
        from core.kp.offers_read import get_kp_by_id
        from core.kp_order_data import order_data_from_kp_info
        from core.kp_persistence_service import _LINE_TABLE_BY_TYPE, _clamp_delivery_sum_rub
        from core.pile_trip_pricing import coerce_pile_trip_overrides
    except ImportError:
        return False

    try:
        kp_info = get_kp_by_id(kp_id, db_path)
        if not kp_info:
            return False
        located: tuple[str, dict] | None = None
        for line_type, table in _LINE_TABLE_BY_TYPE.items():
            for row in kp_info.get(line_type) or []:
                if str(row.get("line_id") or "").strip() == wanted:
                    located = (table, row)
                    break
            if located is not None:
                break
        if located is None:
            return False
        table, row = located
        row_id = row.get("id")
        if row_id is None:
            return False
        header = float(kp_info.get("discount_percent") or 0.0)
        order_data = order_data_from_kp_info(kp_info)
        if not order_data:
            return False
        matched = False
        for item in order_data:
            if str(item.get("line_id") or "").strip() == wanted:
                item["discount_percent"] = float(new_discount)
                matched = True
                break
        if not matched:
            return False
        logistics_saved = max(0.0, float(kp_info.get("logistics_cost") or 0.0))
        pile_trip = max(0.0, float(kp_info.get("pile_logistics_cost") or 0.0))
        totals = calculate_total_cost(
            order_data,
            header,
            logistics_cost=logistics_saved,
            db_path=db_path,
            require_all_priced=False,
            pile_logistics_cost=pile_trip,
            pile_trip_overrides=coerce_pile_trip_overrides(
                kp_info.get("pile_trip_overrides_json")
            ),
            pile_catalog_db_path=db_path,
            fbs_lm_delivery_enabled=coerce_fbs_lm_delivery_enabled(
                kp_info.get("fbs_lm_delivery_enabled")
            ),
            weight_catalog_db_path=db_path,
            long_pile_delivery_enabled=coerce_long_pile_delivery_enabled(
                kp_info.get("long_pile_delivery_enabled")
            ),
            long_pile_delivery=kp_info.get("long_pile_delivery_json"),
            delivery_sum_enabled=coerce_delivery_sum_enabled(
                kp_info.get("delivery_sum_enabled")
            ),
            delivery_sum_rub=_clamp_delivery_sum_rub(kp_info.get("delivery_sum_rub")),
            kp_id=kp_id,
        )
        unit_price = _restore_unit_price(row, header)
        discounted_price = unit_price * (1.0 - float(new_discount) / 100.0)
    except Exception:
        return False

    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.cursor()
        cur.execute(
            f"UPDATE {table} SET discount_percent = ?, discounted_price = ?, unit_price = ? "
            "WHERE id = ? AND kp_id = ?",
            (float(new_discount), discounted_price, unit_price, int(row_id), kp_id),
        )
        if cur.rowcount != 1:
            conn.rollback()
            return False
        cur.execute(
            """
            UPDATE KP_offers SET subtotal = ?, vat_amount = ?, total_amount = ?
            WHERE kp_id = ?
            """,
            (
                totals["subtotal"],
                totals["vat_amount"],
                totals["total_with_vat"],
                kp_id,
            ),
        )
        conn.commit()
        return True
    except Exception:
        conn.rollback()
        return False
    finally:
        conn.close()


def update_kp_logistics_cost(
    kp_id: int,
    logistics_cost: float,
    db_path: str = DEFAULT_DB,
    *,
    pile_logistics_cost: float | None = None,
    pile_trip_overrides: dict | None = None,
    long_pile_delivery: dict | None = None,
    delivery_sum_enabled: bool | None = None,
    delivery_sum_rub: float | None = None,
) -> bool:
    """
    Обновляет тариф(ы) рейса и пересчитывает суммы KP_offers.
    PDF не перегенерируется (как раньше для плит).
    """
    trip = max(0.0, float(logistics_cost or 0.0))
    try:
        from core.commercial_pricing import (
            calculate_total_cost,
            coerce_delivery_sum_enabled,
            coerce_fbs_lm_delivery_enabled,
            coerce_long_pile_delivery_enabled,
        )
        from core.kp_persistence_service import _clamp_delivery_sum_rub
        from core.kp.offers_read import get_kp_by_id
        from core.kp_order_data import order_data_from_kp_info
        from core.pile_trip_pricing import (
            coerce_pile_trip_overrides,
            dumps_long_pile_delivery,
            dumps_pile_trip_overrides,
        )
    except ImportError:
        return False

    kp_info = get_kp_by_id(kp_id, db_path)
    if not kp_info:
        return False
    order_data = order_data_from_kp_info(kp_info)
    if not order_data:
        return False

    current_discount = float(kp_info.get("discount_percent") or 0.0)
    existing_pile_trip = max(0.0, float(kp_info.get("pile_logistics_cost") or 0.0))
    pile_trip = (
        existing_pile_trip
        if pile_logistics_cost is None
        else max(0.0, float(pile_logistics_cost or 0.0))
    )
    existing_overrides = coerce_pile_trip_overrides(kp_info.get("pile_trip_overrides_json"))
    resolved_overrides = (
        coerce_pile_trip_overrides(pile_trip_overrides)
        if pile_trip_overrides is not None
        else existing_overrides
    )
    resolved_long_pile = (
        kp_info.get("long_pile_delivery_json")
        if long_pile_delivery is None
        else long_pile_delivery
    )
    existing_delivery_sum = coerce_delivery_sum_enabled(kp_info.get("delivery_sum_enabled"))
    resolved_delivery_sum = (
        existing_delivery_sum
        if delivery_sum_enabled is None
        else coerce_delivery_sum_enabled(delivery_sum_enabled)
    )
    existing_delivery_rub = _clamp_delivery_sum_rub(kp_info.get("delivery_sum_rub"))
    resolved_delivery_rub = (
        existing_delivery_rub
        if delivery_sum_rub is None
        else _clamp_delivery_sum_rub(delivery_sum_rub)
    )

    totals = calculate_total_cost(
        order_data,
        current_discount,
        logistics_cost=trip,
        db_path=db_path,
        require_all_priced=False,
        pile_logistics_cost=pile_trip,
        pile_trip_overrides=resolved_overrides,
        pile_catalog_db_path=db_path,
        fbs_lm_delivery_enabled=coerce_fbs_lm_delivery_enabled(
            kp_info.get("fbs_lm_delivery_enabled")
        ),
        weight_catalog_db_path=db_path,
        long_pile_delivery_enabled=coerce_long_pile_delivery_enabled(
            kp_info.get("long_pile_delivery_enabled")
        ),
        long_pile_delivery=resolved_long_pile,
        delivery_sum_enabled=resolved_delivery_sum,
        delivery_sum_rub=resolved_delivery_rub,
        kp_id=kp_id,
    )

    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE KP_offers
            SET logistics_cost = ?, pile_logistics_cost = ?,
                subtotal = ?, vat_amount = ?, total_amount = ?
            WHERE kp_id = ?
            """,
            (
                trip,
                pile_trip,
                totals["subtotal"],
                totals["vat_amount"],
                totals["total_with_vat"],
                kp_id,
            ),
        )
        meta_assignments = [
            "pile_trip_overrides_json = ?",
            "long_pile_delivery_json = ?",
            "delivery_sum_enabled = ?",
        ]
        meta_params: list = [
            dumps_pile_trip_overrides(resolved_overrides),
            dumps_long_pile_delivery(resolved_long_pile),
            1 if resolved_delivery_sum else 0,
        ]
        if resolved_delivery_sum:
            meta_assignments.append("delivery_sum_rub = ?")
            meta_params.append(resolved_delivery_rub)
        meta_params.append(kp_id)
        cur.execute(
            f"UPDATE kp_meta SET {', '.join(meta_assignments)} WHERE kp_id = ?",
            meta_params,
        )
        conn.commit()
        return True
    except Exception:
        traceback.print_exc()
        return False
    finally:
        conn.close()


def update_kp_status(
    kp_id: int,
    new_status: str,
    db_path: str = DEFAULT_DB,
    *,
    _external_conn: Optional[sqlite3.Connection] = None,
) -> bool:
    """
    Обновляет статус КП.

    Простыми словами:
    - Меняет статус КП (например, с "в работе" на "выполнено")

    Аргументы:
        kp_id: порядковый номер КП
        new_status: новый статус ("выполнено", "отклонено", "в работе", "в ожидании")
        _external_conn: если задано — работает в транзакции переданного соединения
            (без commit/rollback/close)

    Возвращает:
        True если успешно, False если КП не найдено
    """
    own_conn = _external_conn is None
    if own_conn:
        conn = _connect(db_path)
    else:
        conn = _external_conn
    try:
        if own_conn:
            conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE kp_meta
            SET status = ?
            WHERE kp_id = ?
        """,
            (new_status, kp_id),
        )

        if own_conn:
            conn.commit()
        return cur.rowcount > 0

    finally:
        if own_conn:
            conn.close()


def commit_invoice_snapshot(
    kp_id: int,
    snapshot_hash: str,
    db_path: str = DEFAULT_DB,
    *,
    status: str | None = None,
    warehouse: str | None = None,
    counterparty_id: int | None = None,
) -> None:
    """Пишет хеш снимка и, если задан, статус. Одна транзакция после файла.

    ``counterparty_id`` — клиент этого файла. Без аргумента колонка не меняется.
    """
    conn = _connect(db_path)
    try:
        cur = conn.cursor()
        assignments = ["invoice_snapshot_hash = ?"]
        params: list[object] = [snapshot_hash]
        if warehouse is not None:
            assignments.append("invoice_warehouse = ?")
            params.append(warehouse)
        if counterparty_id is not None:
            assignments.append("invoice_sent_counterparty_id = ?")
            params.append(int(counterparty_id))
        params.append(kp_id)
        cur.execute(
            f"UPDATE KP_offers SET {', '.join(assignments)} WHERE kp_id = ?",
            params,
        )
        if cur.rowcount == 0:
            raise ValueError("kp_missing")
        if status is not None and not update_kp_status(
            kp_id, status, db_path, _external_conn=conn
        ):
            raise ValueError("status_missing")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def remember_invoice_sent_counterparty_if_empty(
    kp_id: int,
    counterparty_id: int,
    db_path: str = DEFAULT_DB,
) -> None:
    """Пишет клиента последнего файла, только если колонка ещё пустая."""
    conn = _connect(db_path)
    try:
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE KP_offers
            SET invoice_sent_counterparty_id = ?
            WHERE kp_id = ? AND invoice_sent_counterparty_id IS NULL
            """,
            (int(counterparty_id), int(kp_id)),
        )
        if cur.rowcount == 0:
            exists = cur.execute(
                "SELECT 1 FROM KP_offers WHERE kp_id = ?",
                (int(kp_id),),
            ).fetchone()
            if exists is None:
                raise ValueError("kp_missing")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def set_kp_specification_json(
    kp_id: int,
    specification_json: str | None,
    db_path: str = DEFAULT_DB,
) -> bool:
    """Заменяет документ спецификации. None очищает колонку."""
    conn = _connect(db_path)
    try:
        cur = conn.cursor()
        cur.execute(
            "UPDATE KP_offers SET specification_json = ? WHERE kp_id = ?",
            (specification_json, kp_id),
        )
        conn.commit()
        return cur.rowcount > 0
    finally:
        conn.close()


def set_kp_paid_at(
    kp_id: int,
    paid_at: str | None,
    db_path: str = DEFAULT_DB,
) -> bool:
    conn = _connect(db_path)
    try:
        cur = conn.cursor()
        cur.execute(
            "UPDATE kp_meta SET paid_at = ? WHERE kp_id = ?",
            (paid_at, kp_id),
        )
        conn.commit()
        return cur.rowcount > 0
    finally:
        conn.close()


def save_xlsx_file(kp_id: int, xlsx_file_path: str, db_path: str = DEFAULT_DB) -> bool:
    """
    Сохраняет файл XLSX в базу данных (обновляет или создаёт запись).

    Простыми словами:
    - Читает файл XLSX с диска
    - Сохраняет его в базу данных как двоичные данные
    - Также сохраняет путь к файлу

    Возвращает:
        True если успешно, False если ошибка
    """
    from core.kp_file_paths import resolve_kp_xlsx_path_for_read

    resolved_xlsx = resolve_kp_xlsx_path_for_read(xlsx_file_path)
    if resolved_xlsx is None:
        return False

    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        with open(resolved_xlsx, "rb") as f:
            xlsx_blob = f.read()

        safe_path = str(resolved_xlsx)
        cur = conn.cursor()
        cur.execute("SELECT id FROM kp_files WHERE kp_id = ?", (kp_id,))
        exists = cur.fetchone()

        if exists:
            cur.execute(
                """
                UPDATE kp_files
                SET xlsx_file = ?, file_path = ?
                WHERE kp_id = ?
                """,
                (xlsx_blob, safe_path, kp_id),
            )
        else:
            cur.execute(
                """
                INSERT INTO kp_files (kp_id, xlsx_file, file_path)
                VALUES (?, ?, ?)
                """,
                (kp_id, xlsx_blob, safe_path),
            )

        conn.commit()
        return True

    finally:
        conn.close()


def delete_kp_by_id(kp_id: int, db_path: str = DEFAULT_DB) -> bool:
    """
    Удаляет КП из базы данных по порядковому номеру.

    Простыми словами:
    - Ищет КП по номеру
    - Удаляет его из базы (включая все плиты, файлы, метаданные)
    - Благодаря CASCADE DELETE удаляются все связанные записи автоматически

    Аргументы:
        kp_id: порядковый номер КП для удаления
        db_path: путь к базе данных

    Возвращает:
        True если КП был найден и удалён, False если КП не найдено
    """
    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")

        cur = conn.cursor()

        cur.execute("SELECT kp_id FROM KP_offers WHERE kp_id = ?", (kp_id,))
        if not cur.fetchone():
            return False

        cur.execute("DELETE FROM KP_offers WHERE kp_id = ?", (kp_id,))

        conn.commit()
        print(f"[DB] ✅ КП #{kp_id} успешно удалено из базы данных")
        return True

    except Exception as e:
        print(f"[DB] ❌ Ошибка при удалении КП #{kp_id}: {e}")
        return False

    finally:
        conn.close()


def clear_all_plates_data(db_path: str = DEFAULT_DB) -> Dict[str, int]:
    """
    Полностью очищает ВСЕ данные о плитах из базы данных.

    ⚠️ ВНИМАНИЕ: Это необратимая операция!

    Возвращает:
        Словарь с количеством удалённых записей из каждой таблицы
    """
    require_destructive_db_reset()
    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")

        cur = conn.cursor()

        cur.execute("SELECT COUNT(*) FROM KP_offers")
        kp_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM kp_plates")
        plates_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM completed_plates")
        completed_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM plate_rests")
        rests_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM kp_files")
        files_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM kp_meta")
        meta_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM plate_status_log")
        status_log_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM shipments")
        shipments_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM shipment_items")
        shipment_items_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM shipment_orders")
        shipment_orders_count = cur.fetchone()[0]

        cur.execute("DELETE FROM plate_status_log")
        # shipment_items.completed_plate_id → completed_plates без ON DELETE CASCADE
        cur.execute("DELETE FROM shipments")
        cur.execute("DELETE FROM kp_plates")
        cur.execute("DELETE FROM completed_plates")
        cur.execute("DELETE FROM plate_rests")
        cur.execute("DELETE FROM kp_files")
        cur.execute("DELETE FROM kp_meta")
        cur.execute("DELETE FROM KP_offers")

        cur.execute(
            """
            DELETE FROM sqlite_sequence
            WHERE name IN ('KP_offers', 'kp_plates', 'completed_plates',
                          'plate_rests', 'kp_files', 'kp_meta',
                          'plate_status_log', 'shipments', 'shipment_items',
                          'shipment_orders')
        """
        )

        conn.commit()

        result = {
            "kp_offers": kp_count,
            "kp_plates": plates_count,
            "completed_plates": completed_count,
            "plate_rests": rests_count,
            "kp_files": files_count,
            "kp_meta": meta_count,
            "plate_status_log": status_log_count,
            "shipments": shipments_count,
            "shipment_items": shipment_items_count,
            "shipment_orders": shipment_orders_count,
            "total": (
                kp_count
                + plates_count
                + completed_count
                + rests_count
                + files_count
                + meta_count
                + status_log_count
                + shipments_count
                + shipment_items_count
                + shipment_orders_count
            ),
        }

        print("[DB] ✅ ПОЛНАЯ ОЧИСТКА ВСЕХ ДАННЫХ О ПЛИТАХ:")
        print(f"  - Удалено КП: {kp_count}")
        print(f"  - Удалено плит в работе: {plates_count}")
        print(f"  - Удалено выполненных плит: {completed_count}")
        print(f"  - Удалено остатков: {rests_count}")
        print(f"  - Удалено файлов: {files_count}")
        print(f"  - Удалено метаданных: {meta_count}")
        print(f"  - Удалено записей журнала статусов: {status_log_count}")
        print(f"  - Удалено рейсов: {shipments_count}")
        print(f"  - Удалено позиций рейсов: {shipment_items_count}")
        print(f"  - Удалено заказов рейсов: {shipment_orders_count}")
        print(f"  - ВСЕГО ЗАПИСЕЙ: {result['total']}")

        return result

    except Exception as e:
        print(f"[DB] ❌ Ошибка при полной очистке БД: {e}")
        traceback.print_exc()
        conn.rollback()
        raise

    finally:
        conn.close()


def clear_all_kp(db_path: str = DEFAULT_DB) -> Dict[str, int]:
    """
    Полностью очищает все таблицы с КП из базы данных.

    Возвращает:
        Словарь с количеством удалённых записей из каждой таблицы
    """
    require_destructive_db_reset()
    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON")

        cur = conn.cursor()

        cur.execute("SELECT COUNT(*) FROM KP_offers")
        kp_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM kp_plates")
        plates_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM kp_files")
        files_count = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM kp_meta")
        meta_count = cur.fetchone()[0]

        cur.execute("DELETE FROM kp_plates")
        cur.execute("DELETE FROM kp_files")
        cur.execute("DELETE FROM kp_meta")
        cur.execute("DELETE FROM KP_offers")

        cur.execute(
            "DELETE FROM sqlite_sequence WHERE name IN (?, ?, ?, ?)",
            ("KP_offers", "kp_plates", "kp_files", "kp_meta"),
        )

        conn.commit()

        result = {
            "kp_offers": kp_count,
            "kp_plates": plates_count,
            "kp_files": files_count,
            "kp_meta": meta_count,
        }

        print("[DB] ✅ Полная очистка БД завершена:")
        print(f"  - Удалено КП: {kp_count}")
        print(f"  - Удалено записей плит: {plates_count}")
        print(f"  - Удалено файлов: {files_count}")
        print(f"  - Удалено метаданных: {meta_count}")

        return result

    except Exception as e:
        print(f"[DB] ❌ Ошибка при полной очистке БД: {e}")
        traceback.print_exc()
        raise

    finally:
        conn.close()


def commit_move_to_production(
    kp_id: int,
    execution_terms: str,
    db_path: str = DEFAULT_DB,
    promise: MovePromisePayload | None = None,
    *,
    _external_conn: sqlite3.Connection | None = None,
) -> int:
    """Atomically set execution terms, status «в работе», freeze M, write promise.

    Returns frozen ``ordered_qty``. Raises on any step failure after ROLLBACK.
    ``promise`` is written on the same connection (no nested commit).
    """
    from core.kp_db_plates_completion import freeze_ordered_qty_if_needed

    own_conn = _external_conn is None
    conn = _connect(db_path) if own_conn else _external_conn
    try:
        if own_conn:
            conn.execute("PRAGMA foreign_keys = ON")
        if not update_kp_execution_date(
            kp_id, execution_terms, db_path, _external_conn=conn
        ):
            raise ValueError("update_execution_date_failed")
        if not update_kp_status(kp_id, "в работе", db_path, _external_conn=conn):
            raise ValueError("update_status_failed")
        ordered = freeze_ordered_qty_if_needed(conn.cursor(), kp_id)
        if ordered is None:
            raise ValueError("freeze_ordered_qty_failed")
        _mark_empty_plates_in_production(conn, kp_id)
        if promise is not None:
            _write_move_promise(conn, kp_id, promise)
        if own_conn:
            conn.commit()
        return int(ordered)
    except Exception:
        if own_conn:
            conn.rollback()
        raise
    finally:
        if own_conn:
            conn.close()


def _mark_empty_plates_in_production(conn: sqlite3.Connection, kp_id: int) -> None:
    """Stamp unsigned, unplanned rows in the caller's transaction (no commit)."""
    conn.execute(
        """
        UPDATE kp_plates
        SET status = 'в производстве'
        WHERE kp_id = ?
          AND (status IS NULL OR TRIM(status) = '')
          AND (plan_id IS NULL OR TRIM(plan_id) = '')
        """,
        (int(kp_id),),
    )


def _write_move_promise(
    conn: sqlite3.Connection,
    kp_id: int,
    promise: MovePromisePayload,
) -> None:
    """Insert promise+alloc or convert hold→promise on the caller's connection."""
    if promise.convert_hold_id is not None:
        cur = conn.execute(
            """
            UPDATE kp_promise
            SET kind = 'promise', expires_at = NULL,
                promised_date = ?, tracks_total = ?
            WHERE id = ? AND kp_id = ? AND kind = 'hold' AND status = 'active'
            """,
            (
                promise.promised_date,
                int(promise.tracks_total),
                int(promise.convert_hold_id),
                int(kp_id),
            ),
        )
        if cur.rowcount != 1:
            raise ValueError("convert_hold_failed")
        if promise.due_date:
            conn.execute(
                """
                UPDATE kp_promise_alloc
                SET due_date = ?, tracks = ?
                WHERE promise_id = ? AND status = 'active'
                """,
                (
                    promise.due_date,
                    int(promise.tracks_total),
                    int(promise.convert_hold_id),
                ),
            )
        return

    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO kp_promise (
            kp_id, tracks_total, promised_date, kind, status,
            created_by, created_at, expires_at
        ) VALUES (?, ?, ?, 'promise', 'active', ?, ?, NULL)
        """,
        (
            int(kp_id),
            int(promise.tracks_total),
            promise.promised_date,
            promise.created_by,
            promise.created_at,
        ),
    )
    promise_id = int(cur.lastrowid)
    for week_start, tracks in promise.allocations:
        cur.execute(
            """
            INSERT INTO kp_promise_alloc (
                promise_id, week_start, tracks, status, due_date
            ) VALUES (?, ?, ?, 'active', ?)
            """,
            (promise_id, week_start, int(tracks), promise.due_date),
        )


def update_kp_execution_date(
    kp_id: int,
    new_date: str,
    db_path: str = DEFAULT_DB,
    *,
    _external_conn: Optional[sqlite3.Connection] = None,
) -> bool:
    """
    Обновляет дату выполнения для КП.

    Args:
        kp_id: номер КП
        new_date: новая дата в формате "DD.MM.YYYY"
        db_path: путь к базе данных
        _external_conn: если задано — работает в транзакции переданного соединения
            (без commit/rollback/close)

    Returns:
        True при успехе, False при ошибке
    """
    own_conn = _external_conn is None
    if own_conn:
        conn = _connect(db_path)
    else:
        conn = _external_conn

    try:
        cur = conn.cursor()

        cur.execute(
            """
            UPDATE KP_offers
            SET execution_terms = ?
            WHERE kp_id = ?
        """,
            (new_date, kp_id),
        )

        if own_conn:
            conn.commit()

        return cur.rowcount > 0

    except Exception:
        if own_conn:
            conn.rollback()
        return False

    finally:
        if own_conn:
            conn.close()
