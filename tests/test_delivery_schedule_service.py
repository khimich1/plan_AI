"""T4/T5: CRUD DeliveryScheduleService + живой светофор на get/replace."""

from __future__ import annotations

import sqlite3
from datetime import date as date_cls, timedelta
from pathlib import Path
from typing import Any

import pytest
from pydantic import ValidationError

from app.domain.enums import KpStatus
from app.schemas.delivery_schedule import (
    BatchIn,
    BatchItemIn,
    DeliverySchedulePut,
)
from app.services.delivery_schedule_service import (
    DeliveryScheduleNotFoundError,
    DeliveryScheduleService,
    DeliveryScheduleValidationError,
)
from core import kp_db_schema
from core.delivery_schedule_check import _day_free_capacity
from core.kp_db_common import _connect
from core.production_capacity import MAX_TRACK_LENGTH_M
from core.production_capacity import MAX_TRACK_LENGTH_M

ADMIN = {"id": 1, "role": "admin"}
MANAGER = {"id": 10, "role": "manager"}
MANAGER_B = {"id": 20, "role": "manager"}

_TRAFFIC_STATUSES = frozenset({"green", "yellow", "red"})
_TODAY = "2026-08-07"


def _fresh_db(tmp_path: Path, name: str = "plita.db") -> str:
    db_path = str(tmp_path / name)
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    return db_path


def _seed_kp(
    db_path: str,
    *,
    kp_id: int = 1,
    status: str = KpStatus.IN_WORK.value,
    owner_user_id: int | None = 1,
    plate_qty: int = 10,
    plate_name: str = "ПБ 60-12-8п",
    length_m: float | None = None,
    width_m: float | None = None,
    load_class: int | None = None,
) -> int:
    """КП + meta + одна позиция. Возвращает plate_id."""
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date, customer_name) "
            "VALUES (?, '2026-08-07', 'ООО Тест')",
            (kp_id,),
        )
        cur.execute(
            "INSERT INTO kp_meta (kp_id, status, owner_user_id, product_type) "
            "VALUES (?, ?, ?, 'plates')",
            (kp_id, status, owner_user_id),
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (?, 1, ?, ?, ?, ?, ?)
            """,
            (kp_id, plate_name, plate_qty, length_m, width_m, load_class),
        )
        plate_id = int(cur.lastrowid)
        conn.commit()
    return plate_id


def _seed_completed_plates(
    db_path: str,
    *,
    kp_id: int,
    plate_name: str,
    qty: int,
    length_m: float | None = 6.0,
    width_m: float | None = 1.2,
    load_class: int | None = 800,
) -> None:
    """Минимальный seed СГП для produced через KpReadinessService."""
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO completed_plates (
                kp_id, plate_name, length_m, width_m, load_class,
                qty, completed_date, production_day, plan_id
            ) VALUES (?, ?, ?, ?, ?, ?, '07.08.2026', 1, 'plan-t5')
            """,
            (kp_id, plate_name, length_m, width_m, load_class, qty),
        )
        conn.commit()


def _seed_sgp_send_log(
    db_path: str,
    *,
    kp_id: int,
    plate_id: int,
    plate_name: str,
    qty: int,
) -> None:
    """Живой send_to_sgp пишет plate_id списанной строки в plate_status_log."""
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO plate_status_log (
                plate_id, kp_id, plate_name, from_status, to_status, qty, reason
            ) VALUES (?, ?, ?, 'в плане', 'on_sgp', ?, 'sgp_send')
            """,
            (plate_id, kp_id, plate_name, qty),
        )
        conn.commit()


def _patch_empty_occupancy(monkeypatch: pytest.MonkeyPatch) -> None:
    """days_info={} → все даты свободны (R2-дефолт в check_batches)."""
    monkeypatch.setattr(
        "app.services.delivery_schedule_service.PlanDistributionService.get_global_calendar_info",
        lambda self, repo: {"days_info": {}},
    )


def _patch_occupancy(
    monkeypatch: pytest.MonkeyPatch,
    days_info: dict[str, dict[str, Any]],
) -> None:
    monkeypatch.setattr(
        "app.services.delivery_schedule_service.PlanDistributionService.get_global_calendar_info",
        lambda self, repo: {"days_info": days_info},
    )


def _batch(
    *,
    plate_id: int,
    qty: int = 3,
    name: str = "1 этаж",
    deliver_from: str = "2026-09-01",
    deliver_to: str = "2026-09-10",
    produce_by: str = "2026-08-25",
    sort_order: int = 0,
    batch_id: int | None = None,
) -> BatchIn:
    payload: dict[str, Any] = {
        "name": name,
        "deliver_from": deliver_from,
        "deliver_to": deliver_to,
        "produce_by": produce_by,
        "items": [BatchItemIn(plate_id=plate_id, qty=qty)],
        "sort_order": sort_order,
    }
    if batch_id is not None:
        payload["id"] = batch_id
    return BatchIn(**payload)


def _payload(
    plate_id: int,
    *,
    qty: int = 3,
    invoice_number: str | None = "СЧ-101",
    contract_number: str | None = "Д-5",
    batches: list[BatchIn] | None = None,
) -> DeliverySchedulePut:
    return DeliverySchedulePut(
        invoice_number=invoice_number,
        contract_number=contract_number,
        batches=batches if batches is not None else [_batch(plate_id=plate_id, qty=qty)],
    )


def _payload_from_view(
    view: Any,
    *,
    qty_by_batch_id: dict[int, int] | None = None,
    drop_ids: set[int] | None = None,
    extra_batches: list[BatchIn] | None = None,
    include_ids: bool = True,
) -> DeliverySchedulePut:
    batches: list[BatchIn] = []
    for batch in view.batches:
        if drop_ids and int(batch.id) in drop_ids:
            continue
        qty = (
            qty_by_batch_id[int(batch.id)]
            if qty_by_batch_id and int(batch.id) in qty_by_batch_id
            else int(batch.items[0].qty)
        )
        batches.append(
            _batch(
                plate_id=int(batch.items[0].plate_id),
                qty=qty,
                name=batch.name,
                deliver_from=batch.deliver_from,
                deliver_to=batch.deliver_to,
                produce_by=batch.produce_by,
                sort_order=batch.sort_order,
                batch_id=int(batch.id) if include_ids else None,
            )
        )
    if extra_batches:
        batches.extend(extra_batches)
    return DeliverySchedulePut(
        invoice_number=view.invoice_number,
        contract_number=view.contract_number,
        batches=batches,
    )


def _batch_ids(db_path: str) -> list[int]:
    with _connect(db_path) as conn:
        rows = conn.execute(
            "SELECT id FROM delivery_batch ORDER BY id ASC"
        ).fetchall()
    return [int(row[0]) for row in rows]


def _batch_content(view: Any) -> list[dict[str, Any]]:
    """Логическое содержимое партий (без id — replace пересоздаёт строки)."""
    result: list[dict[str, Any]] = []
    for batch in view.batches:
        result.append(
            {
                "name": batch.name,
                "deliver_from": batch.deliver_from,
                "deliver_to": batch.deliver_to,
                "produce_by": batch.produce_by,
                "sort_order": batch.sort_order,
                "items": [
                    {"plate_id": item.plate_id, "qty": item.qty}
                    for item in batch.items
                ],
            }
        )
    return result


def test_get_raises_not_found_when_no_schedule(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    _seed_kp(db_path, kp_id=1)
    service = DeliveryScheduleService(db_path=db_path)

    with pytest.raises(DeliveryScheduleNotFoundError, match="не найден"):
        service.get(1, user=ADMIN)


def test_get_raises_not_found_when_kp_missing(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    service = DeliveryScheduleService(db_path=db_path)

    with pytest.raises(DeliveryScheduleNotFoundError, match="не найдено"):
        service.get(999, user=ADMIN)


def test_get_foreign_manager_allowed(tmp_path: Path) -> None:
    """Managers share the commercial archive, including another owner's schedule."""
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, owner_user_id=MANAGER["id"])
    service = DeliveryScheduleService(db_path=db_path)
    service.replace(1, _payload(plate_id, qty=1), MANAGER)

    view = service.get(1, user=MANAGER_B)
    assert view.kp_id == 1
    assert view.batches[0].items[0].plate_id == plate_id


def test_import_draft_foreign_manager_passes_acl(tmp_path: Path) -> None:
    """Shared archive ACL: another manager is not 403'd before XLSX parse."""
    db_path = _fresh_db(tmp_path)
    _seed_kp(db_path, kp_id=1, owner_user_id=MANAGER["id"])
    service = DeliveryScheduleService(db_path=db_path)

    with pytest.raises(DeliveryScheduleValidationError, match="шаблон"):
        service.import_draft(1, b"PK\x03\x04", user=MANAGER_B)


def test_replace_creates_schedule_and_is_idempotent_by_content(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, plate_qty=10)
    service = DeliveryScheduleService(db_path=db_path)
    payload = _payload(plate_id, qty=4, invoice_number="СЧ-200")

    first = service.replace(1, payload, ADMIN)
    assert first.kp_id == 1
    assert first.status == "draft"
    assert first.invoice_number == "СЧ-200"
    assert first.contract_number == "Д-5"
    assert len(first.batches) == 1
    assert first.batches[0].name == "1 этаж"
    assert first.batches[0].items[0].plate_id == plate_id
    assert first.batches[0].items[0].qty == 4
    assert first.batches[0].items[0].plate_name == "ПБ 60-12-8п"

    # R7: повтор без id создаёт партии заново; содержимое совпадает.
    second = service.replace(1, payload, ADMIN)
    assert second.kp_id == first.kp_id
    assert second.id == first.id  # upsert header — тот же schedule_id
    assert second.invoice_number == first.invoice_number
    assert second.contract_number == first.contract_number
    assert second.status == first.status
    assert _batch_content(second) == _batch_content(first)

    with _connect(db_path) as conn:
        n_schedules = conn.execute(
            "SELECT COUNT(*) FROM delivery_schedule WHERE kp_id = 1"
        ).fetchone()[0]
        n_batches = conn.execute("SELECT COUNT(*) FROM delivery_batch").fetchone()[0]
    assert n_schedules == 1
    assert n_batches == 1


def test_replace_rejects_qty_sum_exceeding_kp_plate(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, plate_qty=5)
    service = DeliveryScheduleService(db_path=db_path)
    payload = DeliverySchedulePut(
        invoice_number="СЧ-1",
        batches=[
            _batch(plate_id=plate_id, qty=3, name="A", sort_order=0),
            _batch(plate_id=plate_id, qty=3, name="B", sort_order=1),
        ],
    )

    with pytest.raises(DeliveryScheduleValidationError, match="превышает"):
        service.replace(1, payload, ADMIN)


def test_batch_rejects_deliver_from_after_deliver_to() -> None:
    with pytest.raises(ValidationError):
        BatchIn(
            name="партия",
            deliver_from="2026-09-15",
            deliver_to="2026-09-01",
            produce_by="2026-08-25",
            items=[BatchItemIn(plate_id=1, qty=1)],
        )


@pytest.mark.parametrize("bad_qty", [0, -1])
def test_batch_item_rejects_qty_less_than_one(bad_qty: int) -> None:
    with pytest.raises(ValidationError):
        BatchItemIn(plate_id=1, qty=bad_qty)


@pytest.mark.parametrize(
    "status",
    [KpStatus.ARCHIVED.value, KpStatus.DONE.value],
)
def test_replace_rejects_kp_status_not_editable(tmp_path: Path, status: str) -> None:
    db_path = _fresh_db(tmp_path, f"status_{status}.db")
    plate_id = _seed_kp(db_path, kp_id=1, status=status)
    service = DeliveryScheduleService(db_path=db_path)

    with pytest.raises(DeliveryScheduleValidationError, match="в работе"):
        service.replace(1, _payload(plate_id), ADMIN)


def test_replace_allows_on_sgp_status(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, status=KpStatus.ON_SGP.value)
    service = DeliveryScheduleService(db_path=db_path)

    view = service.replace(1, _payload(plate_id, qty=2), ADMIN)
    assert view.kp_id == 1
    assert len(view.batches) == 1


def test_replace_updates_invoice_number(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1)
    service = DeliveryScheduleService(db_path=db_path)

    first = service.replace(
        1, _payload(plate_id, invoice_number="СЧ-OLD", qty=2), ADMIN
    )
    assert first.invoice_number == "СЧ-OLD"

    updated = service.replace(
        1, _payload(plate_id, invoice_number="СЧ-NEW", qty=2), ADMIN
    )
    assert updated.invoice_number == "СЧ-NEW"
    assert updated.id == first.id

    loaded = service.get(1, user=ADMIN)
    assert loaded.invoice_number == "СЧ-NEW"


def test_replace_rejects_foreign_plate_id(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(db_path, kp_id=1, plate_qty=10)
    plate_b = _seed_kp(db_path, kp_id=2, plate_qty=10, plate_name="ПБ 72-12-8п")
    service = DeliveryScheduleService(db_path=db_path)

    # КП №1, но plate_id принадлежит КП №2
    payload = _payload(plate_b, qty=1)
    with pytest.raises(DeliveryScheduleValidationError, match="не принадлежит"):
        service.replace(1, payload, ADMIN)

    # sanity: свой plate_id проходит
    ok = service.replace(1, _payload(plate_a, qty=1), ADMIN)
    assert ok.batches[0].items[0].plate_id == plate_a


def test_replace_not_found_for_missing_kp(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    service = DeliveryScheduleService(db_path=db_path)
    payload = DeliverySchedulePut(
        batches=[
            BatchIn(
                name="x",
                deliver_from="2026-09-01",
                deliver_to="2026-09-10",
                produce_by="2026-08-25",
                items=[],
            )
        ]
    )

    with pytest.raises(DeliveryScheduleNotFoundError, match="не найдено"):
        service.replace(999, payload, ADMIN)


def test_manager_can_replace_own_kp(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, owner_user_id=MANAGER["id"])
    service = DeliveryScheduleService(db_path=db_path)

    view = service.replace(1, _payload(plate_id, qty=1), MANAGER)
    assert view.kp_id == 1
    assert view.batches[0].items[0].qty == 1


# ---------------------------------------------------------------------------
# T5: живой светофор (enrich на get / replace)
# ---------------------------------------------------------------------------


def test_replace_and_get_set_traffic_status_green_when_capacity_free(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Пустая occupancy + далёкий produce_by → status green (и ∈ {g,y,r})."""
    _patch_empty_occupancy(monkeypatch)
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY

    payload = DeliverySchedulePut(
        invoice_number="СЧ-TL",
        batches=[
            _batch(
                plate_id=plate_id,
                qty=2,
                produce_by="2026-12-01",
                deliver_from="2026-12-05",
                deliver_to="2026-12-15",
            )
        ],
    )
    replaced = service.replace(1, payload, ADMIN)
    assert replaced.batches[0].status in _TRAFFIC_STATUSES
    assert replaced.batches[0].status == "green"

    loaded = service.get(1, user=ADMIN)
    assert loaded.batches[0].status in _TRAFFIC_STATUSES
    assert loaded.batches[0].status == "green"
    assert loaded.traffic_light_degraded is False


def test_get_marks_changed_when_kp_plate_qty_drops_below_batch(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """R4: qty позиции КП < qty в партии → get не падает, changed=True."""
    _patch_empty_occupancy(monkeypatch)
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY

    service.replace(1, _payload(plate_id, qty=5), ADMIN)

    with _connect(db_path) as conn:
        conn.execute("UPDATE kp_plates SET qty = 2 WHERE id = ?", (plate_id,))
        conn.commit()

    view = service.get(1, user=ADMIN)
    assert view.batches[0].changed is True
    assert view.batches[0].items[0].changed is True
    assert view.batches[0].status in _TRAFFIC_STATUSES


def test_get_green_when_completed_plates_cover_batch(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """produced закрывает партию → green, ready_date=None (tracks_needed=0)."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY

    batch_qty = 3
    service.replace(1, _payload(plate_id, qty=batch_qty), ADMIN)
    _seed_completed_plates(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=batch_qty,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
    )

    view = service.get(1, user=ADMIN)
    assert view.batches[0].status == "green"
    # Полностью закрытая партия: tracks_needed=0 → ready_date/hint пустые.
    assert view.batches[0].ready_date is None
    assert view.batches[0].hint is None


def test_produced_splits_on_sgp_across_same_identity_plates(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Две строки одной марки: on_sgp не дублируется на каждый plate_id."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 10, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    plates = service._load_plates_meta(1)
    assert plate_a in plates and plate_b in plates

    _seed_completed_plates(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=10,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
    )

    produced = service._load_produced_by_plate_id(1, plates)
    assert produced[plate_a] == 5
    assert produced[plate_b] == 5
    assert produced[plate_a] + produced[plate_b] == 10


def test_traffic_light_degraded_when_calendar_raises(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Ожидаемый сбой calendar → degraded=True, status=None; TypeError не глотаем."""
    _patch_empty_occupancy(monkeypatch)
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    service.replace(1, _payload(plate_id, qty=2), ADMIN)

    monkeypatch.setattr(
        "app.services.delivery_schedule_service.PlanDistributionService.get_global_calendar_info",
        lambda self, repo: (_ for _ in ()).throw(RuntimeError("calendar down")),
    )
    view = service.get(1, user=ADMIN)
    assert view.traffic_light_degraded is True
    assert view.batches[0].status is None
    assert view.batches[0].ready_date is None
    assert view.batches[0].hint is None

    _patch_empty_occupancy(monkeypatch)
    monkeypatch.setattr(
        "app.services.delivery_schedule_service.check_batches",
        lambda **_kwargs: (_ for _ in ()).throw(TypeError("bug in check")),
    )
    with pytest.raises(TypeError, match="bug in check"):
        service.get(1, user=ADMIN)


def test_load_occupancy_uses_capacity_override_max_not_hardcoded_five(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T14/D7: max из PlanDistributionService (override 3/0), не hard-coded 5."""
    day = "2026-08-12"
    _patch_occupancy(
        monkeypatch,
        {
            day: {
                "occupied": 1,
                "max": 3,
                "completed": False,
                "day_number": 1,
            },
            "2026-08-13": {
                "occupied": 0,
                "max": 0,
                "completed": False,
                "day_number": 2,
            },
        },
    )
    db_path = _fresh_db(tmp_path)
    occupancy = DeliveryScheduleService(db_path=db_path)._load_occupancy()
    assert occupancy[day]["max"] == 3
    assert occupancy[day]["occupied"] == 1
    assert occupancy["2026-08-13"]["max"] == 0

    # Светофор: free = max − occupied, не дефолт 5.
    assert _day_free_capacity(day, occupancy) == 2.0
    assert _day_free_capacity("2026-08-13", occupancy) == 0.0


def test_load_occupancy_opens_service_db_not_live(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Q42: occupancy читает БД сервиса, а не live plita.db."""
    from app.repositories.plan_repository import PlanRepository

    db_path = _fresh_db(tmp_path)
    seen: list[str | None] = []

    class _SpyPlanRepository(PlanRepository):
        def __init__(self, db_path: str | None = None) -> None:
            seen.append(db_path)
            super().__init__(db_path)

    monkeypatch.setattr(
        "app.services.delivery_schedule_service.PlanRepository",
        _SpyPlanRepository,
    )
    monkeypatch.setattr(
        "app.services.delivery_schedule_service.PlanDistributionService.get_global_calendar_info",
        lambda self, repo: {"days_info": {}},
    )
    DeliveryScheduleService(db_path=db_path)._load_occupancy()
    assert seen == [db_path]


def test_traffic_light_sees_override_max_zero_as_no_capacity(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """max=0 на горизонте → нет свободных дорожек → PUT rejected (red gate)."""
    start = date_cls.fromisoformat(_TODAY)
    days_info = {
        (start + timedelta(days=n)).isoformat(): {
            "occupied": 0,
            "max": 0,
            "completed": False,
            "day_number": n + 1,
        }
        for n in range(60)
    }
    _patch_occupancy(monkeypatch, days_info)

    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY

    payload = DeliverySchedulePut(
        invoice_number="СЧ-MAX0",
        batches=[
            _batch(
                plate_id=plate_id,
                qty=2,
                produce_by="2026-08-25",
                deliver_from="2026-09-01",
                deliver_to="2026-09-10",
            )
        ],
    )
    with pytest.raises(DeliveryScheduleValidationError, match="нужно"):
        service.replace(1, payload, ADMIN)

    # График не сохранён.
    with pytest.raises(DeliveryScheduleNotFoundError):
        service.get(1, user=ADMIN)


def test_put_allows_yellow_near_deadline(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Yellow (готово к дедлайну без slack) — сохранить можно."""
    _patch_empty_occupancy(monkeypatch)
    db_path = _fresh_db(tmp_path)
    # Четверг → завтра пятница (раб.день); 1 дорожка к пятнице → yellow.
    today = "2026-08-06"
    tomorrow = "2026-08-07"
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        length_m=MAX_TRACK_LENGTH_M / 1.15,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = today

    payload = DeliverySchedulePut(
        invoice_number="СЧ-YEL",
        batches=[
            _batch(
                plate_id=plate_id,
                qty=1,
                produce_by=tomorrow,
                deliver_from="2026-09-01",
                deliver_to="2026-09-10",
            )
        ],
    )
    view = service.replace(1, payload, ADMIN)
    assert view.batches[0].status == "yellow"


def test_build_template_bytes_prefills_plates_from_kp(tmp_path: Path) -> None:
    pytest.importorskip("openpyxl")
    from io import BytesIO

    from openpyxl import load_workbook

    db_path = _fresh_db(tmp_path)
    _seed_kp(db_path, kp_id=1, plate_name="ПБ 60-12-8п", plate_qty=40)
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO kp_plates (kp_id, position_number, plate_name, qty)
            VALUES (1, 2, 'ПБ 45-10,8-8п', 4)
            """
        )
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    data = service.build_template_bytes(1, user=ADMIN)

    wb = load_workbook(BytesIO(data))
    ws = wb.active
    assert ws.cell(row=1, column=5).value == "Марка"
    assert ws.cell(row=2, column=1).value == "Остаток"
    assert ws.cell(row=3, column=5).value == "ПБ 60-12-8п"
    assert ws.cell(row=3, column=6).value == 40
    assert ws.cell(row=4, column=5).value == "ПБ 45-10,8-8п"
    assert ws.cell(row=4, column=6).value == 4
    assert ws.cell(row=3, column=1).value is None
    assert ws.cell(row=3, column=2).value is None


def test_build_template_bytes_two_band_from_saved_schedule(tmp_path: Path) -> None:
    pytest.importorskip("openpyxl")
    from io import BytesIO

    from openpyxl import load_workbook

    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, plate_name="ПБ 60-12-8п", plate_qty=40)
    service = DeliveryScheduleService(db_path=db_path)
    service.replace(
        1,
        _payload(
            plate_id,
            qty=12,
            batches=[
                _batch(
                    plate_id=plate_id,
                    qty=12,
                    name="Партия 1",
                    deliver_from="2026-04-01",
                    deliver_to="2026-04-10",
                    produce_by="2026-03-25",
                )
            ],
        ),
        ADMIN,
    )

    data = service.build_template_bytes(1, user=ADMIN)

    wb = load_workbook(BytesIO(data))
    ws = wb.active
    assert ws.cell(row=2, column=1).value == "Уже в поставках"
    assert ws.cell(row=3, column=1).value == "Партия 1"
    assert ws.cell(row=3, column=2).value == "01.04.2026"
    assert ws.cell(row=3, column=5).value == "ПБ 60-12-8п"
    assert ws.cell(row=3, column=6).value == 12
    assert ws.cell(row=4, column=1).value == "Остаток"
    assert ws.cell(row=5, column=5).value == "ПБ 60-12-8п"
    assert ws.cell(row=5, column=6).value == 28


def test_build_template_bytes_raises_when_kp_missing(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    service = DeliveryScheduleService(db_path=db_path)
    with pytest.raises(DeliveryScheduleNotFoundError, match="не найдено"):
        service.build_template_bytes(999, user=ADMIN)


def test_second_put_with_returned_ids_keeps_batch_ids(tmp_path: Path) -> None:
    """T1: два PUT с возвращёнными id оставляют те же delivery_batch.id."""
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, plate_qty=10)
    service = DeliveryScheduleService(db_path=db_path)
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(plate_id=plate_id, qty=3, name="ранняя", sort_order=0),
                _batch(
                    plate_id=plate_id,
                    qty=5,
                    name="поздняя",
                    sort_order=1,
                    produce_by="2026-08-28",
                ),
            ]
        ),
        ADMIN,
    )
    first_ids = [batch.id for batch in first.batches]
    assert len(first_ids) == 2

    second = service.replace(1, _payload_from_view(first), ADMIN)
    assert [batch.id for batch in second.batches] == first_ids
    assert _batch_ids(db_path) == sorted(first_ids)


def test_second_put_without_ids_creates_new_batch_ids(tmp_path: Path) -> None:
    """T2: второй PUT без id создаёт новые номера (R7)."""
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, plate_qty=10)
    service = DeliveryScheduleService(db_path=db_path)
    first = service.replace(1, _payload(plate_id, qty=4), ADMIN)
    first_ids = [batch.id for batch in first.batches]

    second = service.replace(1, _payload(plate_id, qty=4), ADMIN)
    second_ids = [batch.id for batch in second.batches]
    assert second_ids != first_ids
    assert _batch_content(second) == _batch_content(first)


def test_put_duplicate_batch_id_rejected_and_keeps_old_batches(tmp_path: Path) -> None:
    """Повтор одного id в одном PUT → 422, старые партии на месте."""
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, plate_qty=10)
    service = DeliveryScheduleService(db_path=db_path)
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(plate_id=plate_id, qty=3, name="A", sort_order=0),
                _batch(plate_id=plate_id, qty=4, name="B", sort_order=1),
            ]
        ),
        ADMIN,
    )
    old_ids = [batch.id for batch in first.batches]
    dup_id = int(old_ids[0])

    with pytest.raises(DeliveryScheduleValidationError, match="повтор"):
        service.replace(
            1,
            DeliverySchedulePut(
                batches=[
                    _batch(plate_id=plate_id, qty=3, name="A", batch_id=dup_id),
                    _batch(
                        plate_id=plate_id,
                        qty=4,
                        name="B",
                        sort_order=1,
                        batch_id=dup_id,
                    ),
                ]
            ),
            ADMIN,
        )

    loaded = service.get(1, user=ADMIN)
    assert [batch.id for batch in loaded.batches] == old_ids
    assert [batch.items[0].qty for batch in loaded.batches] == [3, 4]


def test_batch_in_rejects_id_less_than_one() -> None:
    """PUT с id < 1 → ошибка схемы (HTTP 422)."""
    with pytest.raises(ValidationError):
        BatchIn(
            id=0,
            name="партия",
            deliver_from="2026-09-01",
            deliver_to="2026-09-10",
            produce_by="2026-08-25",
            items=[BatchItemIn(plate_id=1, qty=1)],
        )


def test_upsert_update_missing_row_does_not_wipe_foreign_items(tmp_path: Path) -> None:
    """UPDATE без строки → ошибка, items чужого графика не стираются."""
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(db_path, kp_id=1, plate_qty=10)
    plate_b = _seed_kp(db_path, kp_id=2, plate_qty=10, plate_name="ПБ 72-12-8п")
    service = DeliveryScheduleService(db_path=db_path)
    first = service.replace(1, _payload(plate_a, qty=3), ADMIN)
    other = service.replace(2, _payload(plate_b, qty=3), ADMIN)
    foreign_id = int(other.batches[0].id)
    schedule_id = int(first.id)

    conn = _connect(db_path)
    try:
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        with pytest.raises(DeliveryScheduleValidationError, match="не принадлежит"):
            service._upsert_batches(
                cur,
                schedule_id,
                DeliverySchedulePut(
                    batches=[
                        _batch(
                            plate_id=plate_a,
                            qty=3,
                            batch_id=foreign_id,
                        )
                    ]
                ),
            )
        conn.rollback()
    finally:
        conn.close()

    with _connect(db_path) as check:
        foreign_items = check.execute(
            "SELECT qty FROM delivery_batch_item WHERE batch_id = ?",
            (foreign_id,),
        ).fetchall()
    assert [int(row[0]) for row in foreign_items] == [3]


def test_put_foreign_batch_id_rejected_and_keeps_old_batches(tmp_path: Path) -> None:
    """T3: PUT с чужим id → ошибка, старые партии на месте."""
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(db_path, kp_id=1, plate_qty=10)
    plate_b = _seed_kp(db_path, kp_id=2, plate_qty=10, plate_name="ПБ 72-12-8п")
    service = DeliveryScheduleService(db_path=db_path)
    first = service.replace(1, _payload(plate_a, qty=3), ADMIN)
    other = service.replace(2, _payload(plate_b, qty=3), ADMIN)
    old_ids = [batch.id for batch in first.batches]

    with pytest.raises(DeliveryScheduleValidationError, match="не принадлежит"):
        service.replace(
            1,
            DeliverySchedulePut(
                batches=[
                    _batch(
                        plate_id=plate_a,
                        qty=3,
                        batch_id=int(other.batches[0].id),
                    )
                ]
            ),
            ADMIN,
        )

    loaded = service.get(1, user=ADMIN)
    assert [batch.id for batch in loaded.batches] == old_ids
    assert loaded.batches[0].items[0].qty == 3


def test_put_drops_removed_batch_and_keeps_remaining_id(tmp_path: Path) -> None:
    """T4: удалили одну из двух партий — номер оставшейся тот же."""
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, plate_qty=10)
    service = DeliveryScheduleService(db_path=db_path)
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(plate_id=plate_id, qty=3, name="A", sort_order=0),
                _batch(plate_id=plate_id, qty=4, name="B", sort_order=1),
            ]
        ),
        ADMIN,
    )
    keep_id = int(first.batches[0].id)
    drop_id = int(first.batches[1].id)

    second = service.replace(
        1, _payload_from_view(first, drop_ids={drop_id}), ADMIN
    )
    assert [batch.id for batch in second.batches] == [keep_id]
    assert _batch_ids(db_path) == [keep_id]


def test_put_adds_new_batch_without_id_keeps_saved_id(tmp_path: Path) -> None:
    """T5: новая партия без id рядом с сохранённой."""
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(db_path, kp_id=1, plate_qty=10)
    service = DeliveryScheduleService(db_path=db_path)
    first = service.replace(1, _payload(plate_id, qty=3), ADMIN)
    saved_id = int(first.batches[0].id)

    second = service.replace(
        1,
        _payload_from_view(
            first,
            extra_batches=[
                _batch(
                    plate_id=plate_id,
                    qty=2,
                    name="новая",
                    sort_order=1,
                    produce_by="2026-08-28",
                )
            ],
        ),
        ADMIN,
    )
    ids = [batch.id for batch in second.batches]
    assert saved_id in ids
    assert len(ids) == 2
    assert ids[1] != saved_id


def test_get_after_partial_sgp_does_not_close_late_batch(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T10: GET после seed СГП на 3 при партиях 3+5 — поздняя не закрыта."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=MAX_TRACK_LENGTH_M / 1.15,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_id,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_id,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
            ]
        ),
        ADMIN,
    )
    _seed_completed_plates(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        length_m=MAX_TRACK_LENGTH_M / 1.15,
        width_m=1.2,
        load_class=800,
    )

    view = service.get(1, user=ADMIN)
    early, late = view.batches
    assert early.ready_date is None
    assert early.status == "green"
    # Честный остаток поздней = 5 дорожек; ложный остаток 2 тоже не закрыт,
    # поэтому отличаем по tracks через ready_date/status и повторный расчёт ниже.
    assert late.ready_date is not None
    produced = service._load_produced_by_plate_id(1, service._load_plates_meta(1))
    assert produced[plate_id] == 3
    from core.delivery_schedule_check import BatchInput, BatchItemInput, check_batches

    checks = check_batches(
        batches=[
            BatchInput(
                id=int(early.id),
                name=early.name,
                produce_by=early.produce_by,
                items=[
                    BatchItemInput(
                        plate_id=plate_id,
                        qty=3,
                        length_m=MAX_TRACK_LENGTH_M / 1.15,
                    )
                ],
            ),
            BatchInput(
                id=int(late.id),
                name=late.name,
                produce_by=late.produce_by,
                items=[
                    BatchItemInput(
                        plate_id=plate_id,
                        qty=5,
                        length_m=MAX_TRACK_LENGTH_M / 1.15,
                    )
                ],
            ),
        ],
        occupancy={},
        workdays=set(),
        produced=produced,
        today=_TODAY,
        start_date="2026-08-08",
    )
    by_id = {row.batch_id: row for row in checks}
    assert by_id[int(early.id)].remaining_qty == 0
    assert by_id[int(late.id)].remaining_qty == 5
    assert late.status == by_id[int(late.id)].status


def test_put_gate_uses_same_remainder_as_get(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T11: гейт PUT с теми же id использует тот же остаток, что GET."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = "2026-08-06"
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_id,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_id,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
            ]
        ),
        ADMIN,
    )
    _seed_completed_plates(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    # Завтра 2026-08-07: 3 свободные дорожки. Остаток 2 проходит, остаток 5 — red.
    _patch_occupancy(
        monkeypatch,
        {
            "2026-08-07": {
                "occupied": 0,
                "max": 3,
                "completed": False,
                "day_number": 1,
            }
        },
    )

    tight = _payload_from_view(first)
    tight = DeliverySchedulePut(
        invoice_number=tight.invoice_number,
        contract_number=tight.contract_number,
        batches=[
            batch.model_copy(update={"produce_by": "2026-08-07"})
            for batch in tight.batches
        ],
    )
    with pytest.raises(DeliveryScheduleValidationError, match="нужно"):
        service.replace(1, tight, ADMIN)

    view = service.get(1, user=ADMIN)
    assert view.batches[1].produce_by == "2026-12-12"

    loaded = service.get(1, user=ADMIN)
    assert [batch.id for batch in loaded.batches] == [batch.id for batch in first.batches]


def test_put_gate_same_produce_by_closes_saved_batch_before_unsaved(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """D6: сохранённая партия и новая без id, один produce_by — выпуск закрывает сохранённую."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = "2026-08-06"
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_id,
                    qty=3,
                    name="сохранённая",
                    produce_by="2026-08-07",
                    deliver_from="2026-08-10",
                    deliver_to="2026-08-12",
                    sort_order=0,
                )
            ]
        ),
        ADMIN,
    )
    saved_id = int(first.batches[0].id)
    _seed_completed_plates(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    _patch_occupancy(
        monkeypatch,
        {
            "2026-08-07": {
                "occupied": 0,
                "max": 3,
                "completed": False,
                "day_number": 1,
            }
        },
    )

    mixed = DeliverySchedulePut(
        batches=[
            _batch(
                plate_id=plate_id,
                qty=5,
                name="новая",
                produce_by="2026-08-07",
                deliver_from="2026-08-10",
                deliver_to="2026-08-12",
                sort_order=0,
            ),
            _batch(
                plate_id=plate_id,
                qty=3,
                name="сохранённая",
                produce_by="2026-08-07",
                deliver_from="2026-08-10",
                deliver_to="2026-08-12",
                sort_order=1,
                batch_id=saved_id,
            ),
        ]
    )
    captured: dict[str, Any] = {}
    import app.services.capacity_gate_service as gate_mod

    real_check = gate_mod.check_batches

    def _spy_check(**kwargs: Any):
        result = real_check(**kwargs)
        captured["batches"] = kwargs["batches"]
        captured["checks"] = result
        return result

    monkeypatch.setattr(gate_mod, "check_batches", _spy_check)
    with pytest.raises(DeliveryScheduleValidationError, match="нужно"):
        service.replace(1, mixed, ADMIN)

    checks = {check.batch_id: check for check in captured["checks"]}
    assert checks[saved_id].remaining_qty == 0
    assert checks["unsaved:0"].remaining_qty == 5

    loaded = service.get(1, user=ADMIN)
    assert [batch.id for batch in loaded.batches] == [saved_id]


def test_get_after_live_sgp_keeps_late_remainder(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Живой СГП: qty уже уменьшен, светофор не вычитает полный выпуск повторно."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_id,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_id,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
            ]
        ),
        ADMIN,
    )
    with _connect(db_path) as conn:
        conn.execute("UPDATE kp_plates SET qty = 2 WHERE id = ?", (plate_id,))
        conn.commit()
    _seed_completed_plates(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=6,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )

    view = service.get(1, user=ADMIN)
    early, late = view.batches
    produced = service._load_produced_by_plate_id(1, service._load_plates_meta(1))
    assert produced[plate_id] == 2
    from core.delivery_schedule_check import BatchInput, BatchItemInput, check_batches

    checks = check_batches(
        batches=[
            BatchInput(
                id=int(early.id),
                name=early.name,
                produce_by=early.produce_by,
                items=[
                    BatchItemInput(
                        plate_id=plate_id,
                        qty=2,
                        length_m=unit_length,
                    )
                ],
            ),
            BatchInput(
                id=int(late.id),
                name=late.name,
                produce_by=late.produce_by,
                items=[
                    BatchItemInput(
                        plate_id=plate_id,
                        qty=2,
                        length_m=unit_length,
                    )
                ],
            ),
        ],
        occupancy={},
        workdays=set(),
        produced=produced,
        today=_TODAY,
        start_date="2026-08-08",
    )
    by_id = {row.batch_id: row for row in checks}
    assert by_id[int(early.id)].remaining_qty == 0
    assert by_id[int(late.id)].remaining_qty == 2
    assert late.ready_date is not None
    assert [batch.id for batch in view.batches] == [batch.id for batch in first.batches]


def test_get_after_two_row_live_sgp_keeps_late_remainder(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Две строки одной марки: после СГП чужой выпуск не закрывает позднюю партию."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_a,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_a,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
            ]
        ),
        ADMIN,
    )
    with _connect(db_path) as conn:
        conn.execute("UPDATE kp_plates SET qty = 2 WHERE id = ?", (plate_a,))
        conn.commit()
    _seed_completed_plates(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=6,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    _seed_sgp_send_log(
        db_path,
        kp_id=1,
        plate_id=plate_a,
        plate_name=plate_name,
        qty=6,
    )

    produced = service._load_produced_by_plate_id(1, service._load_plates_meta(1))
    assert produced[plate_a] == 2
    assert produced[plate_b] == 0

    view = service.get(1, user=ADMIN)
    early, late = view.batches
    from core.delivery_schedule_check import BatchInput, BatchItemInput, check_batches

    checks = check_batches(
        batches=[
            BatchInput(
                id=int(early.id),
                name=early.name,
                produce_by=early.produce_by,
                items=[
                    BatchItemInput(
                        plate_id=plate_a,
                        qty=2,
                        length_m=unit_length,
                    )
                ],
            ),
            BatchInput(
                id=int(late.id),
                name=late.name,
                produce_by=late.produce_by,
                items=[
                    BatchItemInput(
                        plate_id=plate_a,
                        qty=2,
                        length_m=unit_length,
                    )
                ],
            ),
        ],
        occupancy={},
        workdays=set(),
        produced=produced,
        today=_TODAY,
        start_date="2026-08-08",
    )
    by_id = {row.batch_id: row for row in checks}
    assert by_id[int(early.id)].remaining_qty == 0
    assert by_id[int(late.id)].remaining_qty == 2
    assert late.ready_date is not None
    assert [batch.id for batch in view.batches] == [batch.id for batch in first.batches]


def _live_plan_and_send(
    db_path: str,
    *,
    kp_id: int,
    plate_name: str,
    qty: int,
    length_m: float,
    width_m: float,
    load_class: int = 800,
    plan_id: str = "plan-live-sgp",
    kp_plate_id: int | None = None,
    plan_qty: int | None = None,
) -> int:
    """Живой путь: план → move_plates_to_completed (списание + purge qty=0)."""
    from core.kp_db_plates_planning import mark_plates_as_planned
    from core.plate_completion_service import PlateCompletionService

    planned = mark_plates_as_planned(
        kp_id,
        plate_name,
        int(plan_qty if plan_qty is not None else qty),
        plan_id,
        db_path,
        day_number=1,
    )
    assert planned["success"], planned
    send_id = kp_plate_id
    if send_id is None:
        updated = planned.get("updated_ids") or []
        assert updated, planned
        send_id = int(updated[0])
    moved = PlateCompletionService.move_plates_to_completed(
        kp_id,
        [
            {
                "plate_name": plate_name,
                "qty": qty,
                "length_m": length_m,
                "width_m": width_m,
                "load_class": load_class,
                "kp_plate_id": int(send_id),
            }
        ],
        production_day=1,
        db_path=db_path,
        plan_ids=[plan_id],
    )
    assert int(moved) == qty
    return int(send_id)


def _remaining_by_batch_id(service: DeliveryScheduleService, view: Any) -> dict[int, int]:
    from core.delivery_schedule_check import BatchInput, BatchItemInput, check_batches

    plates = service._load_plates_meta(1)
    produced = service._load_produced_by_plate_id(1, plates)
    batch_inputs = []
    for batch in view.batches:
        items = []
        for item in batch.items:
            meta = plates.get(int(item.plate_id)) or {}
            plate_qty = int(meta.get("qty") or 0)
            items.append(
                BatchItemInput(
                    plate_id=int(item.plate_id),
                    qty=min(int(item.qty), plate_qty) if plate_qty >= 0 else 0,
                    length_m=float(meta.get("length_m") or 0.0),
                )
            )
        batch_inputs.append(
            BatchInput(
                id=int(batch.id),
                name=batch.name,
                produce_by=batch.produce_by,
                items=items,
            )
        )
    checks = check_batches(
        batches=batch_inputs,
        occupancy={},
        workdays=set(),
        produced=produced,
        today=_TODAY,
        start_date="2026-08-08",
    )
    return {int(row.batch_id): int(row.remaining_qty) for row in checks}


def _save_two_batches(
    service: DeliveryScheduleService,
    plate_id: int,
    *,
    early_qty: int = 3,
    late_qty: int = 5,
) -> Any:
    return service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_id,
                    qty=early_qty,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_id,
                    qty=late_qty,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
            ]
        ),
        ADMIN,
    )


def test_live_sgp_send_keeps_late_remainder_and_batch_items(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T39: живой СГП 3 при партиях 3+5 оставляет поздний остаток 5 и состав GET."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_batches(service, plate_id)
    first_ids = [batch.id for batch in first.batches]

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    view = service.get(1, user=ADMIN)
    assert [batch.id for batch in view.batches] == first_ids
    assert all(batch.items for batch in view.batches)
    remaining = _remaining_by_batch_id(service, view)
    early, late = view.batches
    assert remaining[int(early.id)] == 0
    assert remaining[int(late.id)] == 5
    assert late.ready_date is not None


def test_live_sgp_send_six_does_not_double_subtract_traffic_light(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Живой СГП 6 из 8: светофор не вычитает полный выпуск из уже уменьшенного qty."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    _save_two_batches(service, plate_id)

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=6,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late = view.batches
    produced = service._load_produced_by_plate_id(1, service._load_plates_meta(1))
    assert produced[plate_id] == 2
    assert remaining[int(early.id)] == 0
    assert remaining[int(late.id)] == 2
    assert late.ready_date is not None


def test_live_sgp_after_plan_split_keeps_late_remainder(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T40: разрез 3 из 8 и живой СГП плановых 3 → поздняя партия должна 5."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_batches(service, plate_id)

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    with _connect(db_path) as conn:
        leftover = conn.execute(
            "SELECT id, qty, origin_plate_id FROM kp_plates WHERE kp_id = 1"
        ).fetchall()
    assert leftover, "остаток после разреза должен остаться живой строкой"
    assert all(int(row[2]) == plate_id for row in leftover)
    assert sum(int(row[1]) for row in leftover) == 5
    view = service.get(1, user=ADMIN)
    assert all(batch.items for batch in view.batches)
    remaining = _remaining_by_batch_id(service, view)
    early, late = view.batches
    assert remaining[int(early.id)] == 0
    assert remaining[int(late.id)] == 5
    assert [batch.id for batch in view.batches] == [batch.id for batch in first.batches]


def test_full_live_send_of_one_line_does_not_empty_or_paint_neighbor_green(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T41: полное закрытие одной строки не опустошает GET и не закрывает соседа."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_a,
                    qty=8,
                    name="первая строка",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_b,
                    qty=8,
                    name="вторая строка",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
            ]
        ),
        ADMIN,
    )

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_a,
    )

    view = service.get(1, user=ADMIN)
    first_batch, neighbor = view.batches
    assert first_batch.items, "полное закрытие строки не должно опустошать состав партии"
    assert neighbor.items
    remaining = _remaining_by_batch_id(service, view)
    assert remaining[int(first_batch.id)] == 0
    assert remaining[int(neighbor.id)] == 8
    assert neighbor.ready_date is not None
    assert [batch.id for batch in view.batches] == [batch.id for batch in first.batches]


def test_two_rows_live_sgp_does_not_steal_neighbor_output(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T42: две строки одной марки, живой СГП первой не меняет остаток соседа."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_a,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_a,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
                _batch(
                    plate_id=plate_b,
                    qty=8,
                    name="сосед",
                    produce_by="2026-12-20",
                    deliver_from="2026-12-22",
                    deliver_to="2026-12-24",
                    sort_order=2,
                ),
            ]
        ),
        ADMIN,
    )

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_a,
    )

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late, neighbor = view.batches
    assert remaining[int(early.id)] == 0
    assert remaining[int(late.id)] == 5
    assert remaining[int(neighbor.id)] == 8
    produced = service._load_produced_by_plate_id(1, service._load_plates_meta(1))
    assert produced.get(plate_b, 0) == 0
    assert [batch.id for batch in view.batches] == [batch.id for batch in first.batches]


def _linked_sgp_id(db_path: str, kp_id: int = 1) -> int:
    with _connect(db_path) as conn:
        row = conn.execute(
            """
            SELECT id FROM completed_plates
            WHERE kp_id = ? AND qty > 0
            ORDER BY id DESC LIMIT 1
            """,
            (kp_id,),
        ).fetchone()
    assert row is not None
    return int(row[0])


def _linked_sgp_ids(db_path: str, kp_id: int = 1) -> list[int]:
    with _connect(db_path) as conn:
        rows = conn.execute(
            """
            SELECT id FROM completed_plates
            WHERE kp_id = ? AND qty > 0
            ORDER BY id
            """,
            (kp_id,),
        ).fetchall()
    return [int(row[0]) for row in rows]


def test_put_after_live_sgp_accepts_get_composition(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T45: после живого СГП 3 из 8 PUT того же состава GET 3+5 проходит."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_batches(service, plate_id)

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late = view.batches
    assert remaining[int(early.id)] == 0
    assert remaining[int(late.id)] == 5
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]
    assert [item.qty for batch in saved.batches for item in batch.items] == [3, 5]


def test_full_sgp_eight_get_put_keeps_composition(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Полный СГП 8 одной строки: produced 8, PUT состава GET 3+5 проходит."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_batches(service, plate_id)

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    produced = service._load_produced_by_plate_id(
        1, service._load_plates_meta(1), cap_to_remaining_qty=False
    )
    assert produced.get(plate_id, 0) == 8
    view = service.get(1, user=ADMIN)
    assert [item.qty for batch in view.batches for item in batch.items] == [3, 5]
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]
    assert [item.qty for batch in saved.batches for item in batch.items] == [3, 5]


def test_unlink_after_full_sgp_returns_qty_to_original_demand(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T46: полный СГП 8 и unlink 8 сажает возврат на исходный ключ спроса."""
    from app.services.sgp_service import SgpService

    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_batches(service, plate_id)

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )
    SgpService(db_path=db_path).unlink(_linked_sgp_id(db_path), 8, actor="test")

    with _connect(db_path) as conn:
        rows = conn.execute(
            "SELECT id, qty, origin_plate_id FROM kp_plates WHERE kp_id = 1"
        ).fetchall()
        items = conn.execute(
            "SELECT plate_id, qty FROM delivery_batch_item ORDER BY id"
        ).fetchall()
    assert rows, "возврат должен вернуть живую потребность"
    demand_ids = {
        int(row[2]) if row[2] is not None else int(row[0]) for row in rows
    }
    assert demand_ids == {plate_id}
    assert sum(int(row[1]) for row in rows) == 8
    assert [(int(item[0]), int(item[1])) for item in items] == [
        (plate_id, 3),
        (plate_id, 5),
    ]

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late = view.batches
    assert remaining[int(early.id)] == 3
    assert remaining[int(late.id)] == 5
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]


def test_unlink_after_partial_sgp_without_split_keeps_demand_key(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T47: частичный СГП 3 из 8 без разреза, unlink не создаёт origin NULL."""
    from app.services.sgp_service import SgpService

    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    _save_two_batches(service, plate_id)

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )
    SgpService(db_path=db_path).unlink(_linked_sgp_id(db_path), 3, actor="test")

    with _connect(db_path) as conn:
        rows = conn.execute(
            "SELECT id, qty, origin_plate_id, status FROM kp_plates WHERE kp_id = 1"
        ).fetchall()
    demand_ids = {
        int(row[2]) if row[2] is not None else int(row[0]) for row in rows
    }
    assert demand_ids == {plate_id}
    assert sum(int(row[1]) for row in rows) == 8
    independent_null = [
        row for row in rows if row[2] is None and int(row[0]) != plate_id
    ]
    assert independent_null == []

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late = view.batches
    assert remaining[int(early.id)] == 3
    assert remaining[int(late.id)] == 5
    service.replace(1, _payload_from_view(view), ADMIN)


def test_unlink_one_of_two_same_mark_rows_returns_original_demand(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T55: две строки одной марки на СГП, unlink первой возвращает её ключ."""
    from app.services.sgp_service import SgpService

    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_a,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_a,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
                _batch(
                    plate_id=plate_b,
                    qty=8,
                    name="сосед",
                    produce_by="2026-12-20",
                    deliver_from="2026-12-22",
                    deliver_to="2026-12-24",
                    sort_order=2,
                ),
            ]
        ),
        ADMIN,
    )

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_a,
        plan_id="plan-same-mark",
    )
    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_b,
        plan_id="plan-same-mark",
    )

    warehouse_ids = _linked_sgp_ids(db_path)
    assert len(warehouse_ids) == 2
    SgpService(db_path=db_path).unlink(warehouse_ids[0], 8, actor="test")

    with _connect(db_path) as conn:
        rows = conn.execute(
            "SELECT id, qty, origin_plate_id FROM kp_plates WHERE kp_id = 1"
        ).fetchall()
        neighbor_on_sgp = conn.execute(
            """
            SELECT COALESCE(SUM(qty), 0) FROM completed_plates
            WHERE kp_id = 1 AND qty > 0
            """
        ).fetchone()
    demand_qty: dict[int, int] = {}
    for row_id, qty, origin in rows:
        demand_id = int(origin) if origin is not None else int(row_id)
        demand_qty[demand_id] = demand_qty.get(demand_id, 0) + int(qty)
    assert demand_qty.get(plate_a) == 8
    assert demand_qty.get(plate_b, 0) == 0
    assert int(neighbor_on_sgp[0]) == 8

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late, neighbor = view.batches
    assert remaining[int(early.id)] == 3
    assert remaining[int(late.id)] == 5
    assert remaining[int(neighbor.id)] == 0
    produced = service._load_produced_by_plate_id(
        1, service._load_plates_meta(1), cap_to_remaining_qty=False
    )
    assert produced.get(plate_a, 0) == 0
    assert produced.get(plate_b, 0) == 8
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]
    assert [item.qty for batch in saved.batches for item in batch.items] == [3, 5, 8]


def _plan_all_named_plates(
    db_path: str,
    *,
    kp_id: int,
    plate_name: str,
    qty: int,
    plan_id: str,
) -> None:
    from core.kp_db_plates_planning import mark_plates_as_planned

    planned = mark_plates_as_planned(
        kp_id,
        plate_name,
        qty,
        plan_id,
        db_path,
        day_number=1,
    )
    assert planned["success"], planned


def _send_planned_plate(
    db_path: str,
    *,
    kp_id: int,
    plate_name: str,
    qty: int,
    length_m: float,
    width_m: float,
    kp_plate_id: int,
    plan_id: str,
    load_class: int = 800,
) -> None:
    from core.plate_completion_service import PlateCompletionService

    moved = PlateCompletionService.move_plates_to_completed(
        kp_id,
        [
            {
                "plate_name": plate_name,
                "qty": qty,
                "length_m": length_m,
                "width_m": width_m,
                "load_class": load_class,
                "kp_plate_id": int(kp_plate_id),
            }
        ],
        production_day=1,
        db_path=db_path,
        plan_ids=[plan_id],
    )
    assert int(moved) == qty


def _demand_qty_by_key(db_path: str, kp_id: int = 1) -> dict[int, int]:
    with _connect(db_path) as conn:
        rows = conn.execute(
            "SELECT id, qty, origin_plate_id FROM kp_plates WHERE kp_id = ?",
            (kp_id,),
        ).fetchall()
    demand_qty: dict[int, int] = {}
    for row_id, qty, origin in rows:
        demand_id = int(origin) if origin is not None else int(row_id)
        demand_qty[demand_id] = demand_qty.get(demand_id, 0) + int(qty)
    return demand_qty


def _save_two_row_schedule(
    service: DeliveryScheduleService,
    plate_a: int,
    plate_b: int,
) -> Any:
    return service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_a,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_a,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
                _batch(
                    plate_id=plate_b,
                    qty=8,
                    name="сосед",
                    produce_by="2026-12-20",
                    deliver_from="2026-12-22",
                    deliver_to="2026-12-24",
                    sort_order=2,
                ),
            ]
        ),
        ADMIN,
    )


def test_full_sgp_same_mark_different_lengths_keeps_identity_before_unlink(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """До unlink: две длины одной марки на СГП не склеиваются, GET/PUT честные."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    length_a = 87.826
    length_b = 87.326
    plan_id = "plan-same-mark"
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=length_a,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, length_b),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_row_schedule(service, plate_a, plate_b)

    _plan_all_named_plates(
        db_path, kp_id=1, plate_name=plate_name, qty=16, plan_id=plan_id
    )
    _send_planned_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        length_m=length_b,
        width_m=1.2,
        kp_plate_id=plate_b,
        plan_id=plan_id,
    )
    _send_planned_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        length_m=length_a,
        width_m=1.2,
        kp_plate_id=plate_a,
        plan_id=plan_id,
    )

    meta = service._load_plates_meta(1)
    assert meta[plate_a]["length_m"] == pytest.approx(length_a)
    assert meta[plate_b]["length_m"] == pytest.approx(length_b)
    produced = service._load_produced_by_plate_id(
        1, meta, cap_to_remaining_qty=False
    )
    assert produced.get(plate_a, 0) == 8
    assert produced.get(plate_b, 0) == 8
    view = service.get(1, user=ADMIN)
    assert [item.qty for batch in view.batches for item in batch.items] == [3, 5, 8]
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]
    assert [item.qty for batch in saved.batches for item in batch.items] == [3, 5, 8]


def test_get_fallback_uses_unique_warehouse_identity_when_journal_dims_missing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Старый журнал без размеров: уникальная складская identity марки читается GET."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = 6.0
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_batches(service, plate_id)
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO plate_status_log (
                plate_id, kp_id, plate_name, plan_id, from_status, to_status,
                qty, reason, origin_plate_id
            ) VALUES (?, 1, ?, 'plan-legacy', 'в плане', 'on_sgp', 8, 'sgp_send', ?)
            """,
            (plate_id, plate_name, plate_id),
        )
        conn.execute(
            """
            INSERT INTO completed_plates (
                kp_id, plate_name, length_m, width_m, load_class,
                qty, completed_date, production_day, plan_id
            ) VALUES (1, ?, ?, 1.2, 800, 8, '07.08.2026', 1, 'plan-legacy')
            """,
            (plate_name, unit_length),
        )
        conn.execute("DELETE FROM kp_plates WHERE id = ?", (plate_id,))
        conn.commit()

    meta = service._load_plates_meta(1)
    assert meta[plate_id]["length_m"] == pytest.approx(unit_length)
    produced = service._load_produced_by_plate_id(
        1, meta, cap_to_remaining_qty=False
    )
    assert produced.get(plate_id, 0) == 8
    view = service.get(1, user=ADMIN)
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]


def test_get_fallback_does_not_pick_first_warehouse_identity_for_two_lengths(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Две складские длины одной марки: GET не берёт первую identity по имени."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    length_a = 87.826
    length_b = 87.326
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=length_a,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, length_b),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    _save_two_row_schedule(service, plate_a, plate_b)
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO plate_status_log (
                plate_id, kp_id, plate_name, plan_id, from_status, to_status,
                qty, reason, origin_plate_id
            ) VALUES (?, 1, ?, 'plan-legacy', 'в плане', 'on_sgp', 8, 'sgp_send', ?)
            """,
            (plate_a, plate_name, plate_a),
        )
        conn.execute(
            """
            INSERT INTO plate_status_log (
                plate_id, kp_id, plate_name, plan_id, from_status, to_status,
                qty, reason, origin_plate_id
            ) VALUES (?, 1, ?, 'plan-legacy', 'в плане', 'on_sgp', 8, 'sgp_send', ?)
            """,
            (plate_b, plate_name, plate_b),
        )
        conn.execute(
            """
            INSERT INTO completed_plates (
                kp_id, plate_name, length_m, width_m, load_class,
                qty, completed_date, production_day, plan_id
            ) VALUES (1, ?, ?, 1.2, 800, 8, '07.08.2026', 1, 'plan-legacy')
            """,
            (plate_name, length_a),
        )
        conn.execute(
            """
            INSERT INTO completed_plates (
                kp_id, plate_name, length_m, width_m, load_class,
                qty, completed_date, production_day, plan_id
            ) VALUES (1, ?, ?, 1.2, 800, 8, '07.08.2026', 1, 'plan-legacy')
            """,
            (plate_name, length_b),
        )
        conn.execute("DELETE FROM kp_plates WHERE id IN (?, ?)", (plate_a, plate_b))
        conn.commit()

    meta = service._load_plates_meta(1)
    assert meta[plate_a]["length_m"] is None
    assert meta[plate_b]["length_m"] is None


def test_unlink_same_mark_different_lengths_returns_unlinked_row_demand(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T56: одна марка, разные длины, один план: send B затем A, unlink A."""
    from app.services.sgp_service import SgpService

    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    length_a = 87.826
    length_b = 87.326
    plan_id = "plan-same-mark"
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=length_a,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, length_b),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_row_schedule(service, plate_a, plate_b)

    _plan_all_named_plates(
        db_path, kp_id=1, plate_name=plate_name, qty=16, plan_id=plan_id
    )
    _send_planned_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        length_m=length_b,
        width_m=1.2,
        kp_plate_id=plate_b,
        plan_id=plan_id,
    )
    _send_planned_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        length_m=length_a,
        width_m=1.2,
        kp_plate_id=plate_a,
        plan_id=plan_id,
    )

    with _connect(db_path) as conn:
        warehouse_a = conn.execute(
            """
            SELECT id FROM completed_plates
            WHERE kp_id = 1 AND qty > 0
              AND ABS(COALESCE(length_m, 0) - ?) < 0.005
            ORDER BY id
            """,
            (length_a,),
        ).fetchone()
    assert warehouse_a is not None
    SgpService(db_path=db_path).unlink(int(warehouse_a[0]), 8, actor="test")

    demand_qty = _demand_qty_by_key(db_path)
    assert demand_qty.get(plate_a) == 8
    assert demand_qty.get(plate_b, 0) == 0
    with _connect(db_path) as conn:
        neighbor_on_sgp = conn.execute(
            """
            SELECT COALESCE(SUM(qty), 0) FROM completed_plates
            WHERE kp_id = 1 AND qty > 0
              AND ABS(COALESCE(length_m, 0) - ?) < 0.005
            """,
            (length_b,),
        ).fetchone()
    assert int(neighbor_on_sgp[0]) == 8

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late, neighbor = view.batches
    assert remaining[int(early.id)] == 3
    assert remaining[int(late.id)] == 5
    assert remaining[int(neighbor.id)] == 0
    produced = service._load_produced_by_plate_id(
        1, service._load_plates_meta(1), cap_to_remaining_qty=False
    )
    assert produced.get(plate_a, 0) == 0
    assert produced.get(plate_b, 0) == 8
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]


def test_unlink_after_relink_two_identical_rows_returns_original_demand(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T57: две одинаковые строки, unlink A, relink, unlink снова — ключ A."""
    from app.services.sgp_service import SgpService

    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    plan_id = "plan-same-mark"
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_row_schedule(service, plate_a, plate_b)

    _plan_all_named_plates(
        db_path, kp_id=1, plate_name=plate_name, qty=16, plan_id=plan_id
    )
    _send_planned_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_a,
        plan_id=plan_id,
    )
    _send_planned_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_b,
        plan_id=plan_id,
    )

    warehouse_ids = _linked_sgp_ids(db_path)
    assert len(warehouse_ids) == 2
    sgp = SgpService(db_path=db_path)
    sgp.unlink(warehouse_ids[0], 8, actor="test")
    free_id = sgp.list_plates(filter="unlinked").items[0].id
    sgp.relink(free_id, target_kp_id=1, qty=8, actor="test")
    sgp.unlink(warehouse_ids[0], 8, actor="test")

    demand_qty = _demand_qty_by_key(db_path)
    assert demand_qty.get(plate_a) == 8
    assert demand_qty.get(plate_b, 0) == 0
    with _connect(db_path) as conn:
        neighbor_on_sgp = conn.execute(
            """
            SELECT COALESCE(SUM(qty), 0) FROM completed_plates
            WHERE kp_id = 1 AND qty > 0
            """
        ).fetchone()
        returned_origins = conn.execute(
            """
            SELECT origin_plate_id FROM kp_plates
            WHERE kp_id = 1 AND qty > 0
            """
        ).fetchall()
    assert int(neighbor_on_sgp[0]) == 8
    assert returned_origins
    assert all(
        (int(row[0]) if row[0] is not None else None) == plate_a
        or row[0] is None
        for row in returned_origins
    )
    assert plate_a in demand_qty and demand_qty[plate_a] == 8

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late, neighbor = view.batches
    assert remaining[int(early.id)] == 3
    assert remaining[int(late.id)] == 5
    assert remaining[int(neighbor.id)] == 0
    produced = service._load_produced_by_plate_id(
        1, service._load_plates_meta(1), cap_to_remaining_qty=False
    )
    assert produced.get(plate_a, 0) == 0
    assert produced.get(plate_b, 0) == 8
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]


def test_unlink_after_relink_one_row_preserves_origin_and_reopens_batches(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T58: одна строка, полный СГП, unlink, relink, unlink: origin не маскирует backfill."""
    from app.services.sgp_service import SgpService

    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = _save_two_batches(service, plate_id)

    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )
    sgp = SgpService(db_path=db_path)
    sgp_id = _linked_sgp_id(db_path)
    sgp.unlink(sgp_id, 8, actor="test")
    free_id = sgp.list_plates(filter="unlinked").items[0].id
    sgp.relink(free_id, target_kp_id=1, qty=8, actor="test")
    sgp.unlink(sgp_id, 8, actor="test")

    # Читаем origin сразу после возврата, без GET/ensure_schema.
    with sqlite3.connect(db_path) as conn:
        rows = conn.execute(
            "SELECT id, qty, origin_plate_id FROM kp_plates WHERE kp_id = 1"
        ).fetchall()
    assert rows, "повторный возврат должен вернуть живую потребность"
    demand_ids = {
        int(row[2]) if row[2] is not None else int(row[0]) for row in rows
    }
    assert demand_ids == {plate_id}
    assert all(row[2] is not None or int(row[0]) == plate_id for row in rows)
    independent_null = [
        row for row in rows if row[2] is None and int(row[0]) != plate_id
    ]
    assert independent_null == []
    assert sum(int(row[1]) for row in rows) == 8

    view = service.get(1, user=ADMIN)
    remaining = _remaining_by_batch_id(service, view)
    early, late = view.batches
    assert remaining[int(early.id)] == 3
    assert remaining[int(late.id)] == 5
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]


def _filled_schedule_xlsx(tmp_path: Path, rows: list[tuple]) -> bytes:
    pytest.importorskip("openpyxl")
    from openpyxl import load_workbook

    from core.delivery_schedule_xlsx import build_template

    path = tmp_path / "filled_schedule.xlsx"
    build_template(path)
    wb = load_workbook(path)
    ws = wb.active
    for r_idx, values in enumerate(rows, start=2):
        for c_idx, value in enumerate(values, start=1):
            ws.cell(row=r_idx, column=c_idx, value=value)
    wb.save(path)
    return path.read_bytes()


def test_template_after_plan_split_does_not_treat_remainder_as_unallocated(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T53: после разреза 3 из 8 шаблон не показывает остаток 5, если партии уже 3+5."""
    pytest.importorskip("openpyxl")
    from io import BytesIO

    from openpyxl import load_workbook

    from core.kp_db_plates_planning import mark_plates_as_planned

    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    _save_two_batches(service, plate_id)
    planned = mark_plates_as_planned(
        1, plate_name, 3, "plan-split-template", db_path, day_number=1
    )
    assert planned["success"], planned

    data = service.build_template_bytes(1, user=ADMIN)
    wb = load_workbook(BytesIO(data))
    ws = wb.active
    remainder_qtys = []
    in_remainder = False
    for row in ws.iter_rows(min_row=2, max_col=6, values_only=True):
        if row[0] == "Остаток":
            in_remainder = True
            continue
        if in_remainder and row[4] == plate_name:
            remainder_qtys.append(int(row[5] or 0))
    assert remainder_qtys == []


def test_import_after_plan_split_and_live_sgp_uses_demand_key(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T54: после разреза и живого СГП импорт кладёт plate_id исходного ключа спроса."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    _save_two_batches(service, plate_id)
    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    file_bytes = _filled_schedule_xlsx(
        tmp_path,
        [
            ("ранняя", "05.12.2026", "10.12.2026", "01.12.2026", plate_name, 3),
            ("поздняя", "15.12.2026", "18.12.2026", "12.12.2026", plate_name, 5),
        ],
    )
    draft = service.import_draft(1, file_bytes, user=ADMIN)
    imported_ids = {
        int(item.plate_id) for batch in draft.batches for item in batch.items
    }
    assert imported_ids == {plate_id}

    saved = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=int(item.plate_id),
                    qty=int(item.qty),
                    name=batch.name,
                    deliver_from=batch.deliver_from,
                    deliver_to=batch.deliver_to,
                    produce_by=batch.produce_by,
                    sort_order=idx,
                )
                for idx, batch in enumerate(draft.batches)
                for item in batch.items
            ]
        ),
        ADMIN,
    )
    assert [item.plate_id for batch in saved.batches for item in batch.items] == [
        plate_id,
        plate_id,
    ]
    assert [item.qty for batch in saved.batches for item in batch.items] == [3, 5]


def _template_remainder_qtys(data: bytes, plate_name: str) -> list[int]:
    from io import BytesIO

    from openpyxl import load_workbook

    wb = load_workbook(BytesIO(data))
    ws = wb.active
    remainder_qtys: list[int] = []
    in_remainder = False
    for row in ws.iter_rows(min_row=2, max_col=6, values_only=True):
        if row[0] == "Остаток":
            in_remainder = True
            continue
        if in_remainder and row[4] == plate_name:
            remainder_qtys.append(int(row[5] or 0))
    return remainder_qtys


def test_template_after_partial_sgp_keeps_demand_ceiling_tail(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """SA-001: спрос 10, партии 3+5, живой СГП 3 → шаблон показывает хвост 2."""
    pytest.importorskip("openpyxl")
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    _save_two_batches(service, plate_id)
    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        plan_qty=10,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    data = service.build_template_bytes(1, user=ADMIN)
    assert _template_remainder_qtys(data, plate_name) == [2]


def test_import_after_full_sgp_keeps_original_demand_key(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """SA-001: полный СГП 8 одной строки — импорт 3+5 не unknown mark."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    _save_two_batches(service, plate_id)
    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    file_bytes = _filled_schedule_xlsx(
        tmp_path,
        [
            ("ранняя", "05.12.2026", "10.12.2026", "01.12.2026", plate_name, 3),
            ("поздняя", "15.12.2026", "18.12.2026", "12.12.2026", plate_name, 5),
        ],
    )
    draft = service.import_draft(1, file_bytes, user=ADMIN)
    assert draft.unmatched_rows == []
    imported_ids = {
        int(item.plate_id) for batch in draft.batches for item in batch.items
    }
    assert imported_ids == {plate_id}

    saved = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=int(item.plate_id),
                    qty=int(item.qty),
                    name=batch.name,
                    deliver_from=batch.deliver_from,
                    deliver_to=batch.deliver_to,
                    produce_by=batch.produce_by,
                    sort_order=idx,
                )
                for idx, batch in enumerate(draft.batches)
                for item in batch.items
            ]
        ),
        ADMIN,
    )
    assert [item.plate_id for batch in saved.batches for item in batch.items] == [
        plate_id,
        plate_id,
    ]


def test_import_after_full_sgp_of_one_same_mark_row_does_not_steal_neighbor(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """SA-001: полный СГП первой из двух строк одной марки не сажает партии на соседа."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_a,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_a,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
                _batch(
                    plate_id=plate_b,
                    qty=8,
                    name="сосед",
                    produce_by="2026-12-20",
                    deliver_from="2026-12-22",
                    deliver_to="2026-12-24",
                    sort_order=2,
                ),
            ]
        ),
        ADMIN,
    )
    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_a,
        plan_id="plan-same-mark-import",
    )

    file_bytes = _filled_schedule_xlsx(
        tmp_path,
        [
            ("ранняя", "05.12.2026", "10.12.2026", "01.12.2026", plate_name, 3),
            ("поздняя", "15.12.2026", "18.12.2026", "12.12.2026", plate_name, 5),
        ],
    )
    draft = service.import_draft(1, file_bytes, user=ADMIN)
    imported_ids = {
        int(item.plate_id) for batch in draft.batches for item in batch.items
    }
    assert plate_b not in imported_ids
    assert plate_a not in imported_ids
    assert draft.unmatched_rows
    assert all(row.reason == "ambiguous mark" for row in draft.unmatched_rows)


def test_get_after_partial_and_full_sgp_returns_demand_positions(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """SA-001/SA-003: GET отдаёт ключ спроса и потолок D18 после частичного и полного СГП."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_id = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=10,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    _save_two_batches(service, plate_id)
    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=3,
        plan_qty=10,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_id,
        plan_id="plan-partial-positions",
    )
    view = service.get(1, user=ADMIN)
    positions = view.positions
    assert positions, "GET должен отдавать позиции спроса"
    by_id = {int(item.id): item for item in positions}
    assert plate_id in by_id
    assert by_id[plate_id].name == plate_name
    assert int(by_id[plate_id].qty) == 10

    db_full = _fresh_db(tmp_path, "full.db")
    plate_full = _seed_kp(
        db_full,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    service_full = DeliveryScheduleService(db_path=db_full)
    service_full._today_override = _TODAY
    _save_two_batches(service_full, plate_full)
    _live_plan_and_send(
        db_full,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_full,
        plan_id="plan-full-positions",
    )
    full_view = service_full.get(1, user=ADMIN)
    full_positions = full_view.positions
    assert full_positions, "GET после полного СГП должен сохранить ключ спроса"
    full_by_id = {int(item.id): item for item in full_positions}
    assert plate_full in full_by_id
    assert full_by_id[plate_full].name == plate_name
    assert int(full_by_id[plate_full].qty) == 8
    assert [item.plate_id for batch in full_view.batches for item in batch.items] == [
        plate_full,
        plate_full,
    ]


def test_get_two_same_mark_rows_are_two_demand_positions(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """SA-003: две строки одной марки остаются двумя позициями спроса."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()
    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(plate_id=plate_a, qty=8, name="A", sort_order=0),
                _batch(plate_id=plate_b, qty=8, name="B", sort_order=1),
            ]
        ),
        ADMIN,
    )
    view = service.get(1, user=ADMIN)
    positions = view.positions
    assert positions
    ids = {int(item.id) for item in positions}
    assert ids == {plate_a, plate_b}


def test_second_ensure_schema_after_full_sgp_keeps_neighbor_independent(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T70: повторный ensure_schema после полного СГП не клеит соседа другой позиции."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=2,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        conn.execute(
            "UPDATE kp_plates SET position_number = 77 WHERE id = ?",
            (plate_a,),
        )
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 78, ?, 4, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    first = service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(plate_id=plate_a, qty=2, name="первая", sort_order=0),
                _batch(plate_id=plate_b, qty=4, name="сосед", sort_order=1),
            ]
        ),
        ADMIN,
    )
    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=2,
        plan_qty=2,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_a,
        plan_id="plan-kp368",
    )

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        neighbor_origin = conn.execute(
            "SELECT origin_plate_id FROM kp_plates WHERE id = ?",
            (plate_b,),
        ).fetchone()
        live_ids = {
            int(row[0])
            for row in conn.execute("SELECT id FROM kp_plates WHERE kp_id = 1")
        }
        journal_pos = conn.execute(
            """
            SELECT position_number FROM plate_status_log
            WHERE plate_id = ? AND reason = 'sgp_send'
            """,
            (plate_a,),
        ).fetchone()
    assert live_ids == {plate_b}
    assert neighbor_origin is not None
    assert neighbor_origin[0] is None

    view = service.get(1, user=ADMIN)
    positions = view.positions
    assert positions
    ids = {int(item.id) for item in positions}
    assert ids == {plate_a, plate_b}
    saved = service.replace(1, _payload_from_view(view), ADMIN)
    assert [batch.id for batch in saved.batches] == [batch.id for batch in first.batches]
    assert {
        int(item.plate_id) for batch in saved.batches for item in batch.items
    } == {plate_a, plate_b}
    assert journal_pos is not None
    assert int(journal_pos[0]) == 77


def test_import_after_full_sgp_and_second_ensure_schema_stays_ambiguous(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T76: после purge одной строки и повторного ensure_schema импорт не садится на соседа."""
    _patch_empty_occupancy(monkeypatch)
    plate_name = "ПБ 60-12-8п"
    unit_length = MAX_TRACK_LENGTH_M / 1.15
    db_path = _fresh_db(tmp_path)
    plate_a = _seed_kp(
        db_path,
        kp_id=1,
        plate_qty=8,
        plate_name=plate_name,
        length_m=unit_length,
        width_m=1.2,
        load_class=800,
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, unit_length),
        )
        plate_b = int(cur.lastrowid)
        conn.commit()

    service = DeliveryScheduleService(db_path=db_path)
    service._today_override = _TODAY
    service.replace(
        1,
        DeliverySchedulePut(
            batches=[
                _batch(
                    plate_id=plate_a,
                    qty=3,
                    name="ранняя",
                    produce_by="2026-12-01",
                    deliver_from="2026-12-05",
                    deliver_to="2026-12-10",
                    sort_order=0,
                ),
                _batch(
                    plate_id=plate_a,
                    qty=5,
                    name="поздняя",
                    produce_by="2026-12-12",
                    deliver_from="2026-12-15",
                    deliver_to="2026-12-18",
                    sort_order=1,
                ),
                _batch(
                    plate_id=plate_b,
                    qty=8,
                    name="сосед",
                    produce_by="2026-12-20",
                    deliver_from="2026-12-22",
                    deliver_to="2026-12-24",
                    sort_order=2,
                ),
            ]
        ),
        ADMIN,
    )
    _live_plan_and_send(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        qty=8,
        plan_qty=8,
        length_m=unit_length,
        width_m=1.2,
        kp_plate_id=plate_a,
        plan_id="plan-same-mark-import-reensure",
    )

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    file_bytes = _filled_schedule_xlsx(
        tmp_path,
        [
            ("ранняя", "05.12.2026", "10.12.2026", "01.12.2026", plate_name, 3),
            ("поздняя", "15.12.2026", "18.12.2026", "12.12.2026", plate_name, 5),
        ],
    )
    draft = service.import_draft(1, file_bytes, user=ADMIN)
    imported_ids = {
        int(item.plate_id) for batch in draft.batches for item in batch.items
    }
    assert plate_b not in imported_ids
    assert plate_a not in imported_ids
    assert draft.unmatched_rows
    assert all(row.reason == "ambiguous mark" for row in draft.unmatched_rows)
