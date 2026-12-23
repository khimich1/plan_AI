"""ProductionUrgentService (orch-2026-08-12-podlozhki Task 6)."""

from __future__ import annotations

import sqlite3
from datetime import date, datetime
from pathlib import Path
from unittest.mock import MagicMock

import pytest

from app.domain.enums import PlateStatus
from app.services import production_urgent_service as urgent_svc_mod
from app.services.production_urgent_service import (
    ProductionUrgentService,
    UrgentPosition,
)
from core.production.urgent import UrgentPosition as CoreUrgentPosition
from tests.helpers import kp_db_fixtures as fx

FIXED_NOW = datetime(2026, 8, 1, 12, 0, 0)
_TS = "2026-08-01T12:00:00"


def _service(tmp_path: Path) -> ProductionUrgentService:
    return ProductionUrgentService(db_path=fx.make_iso_db(tmp_path))


def _set_execution_terms(db_path: str, kp_id: int, terms: str) -> None:
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE KP_offers SET execution_terms = ? WHERE kp_id = ?",
            (terms, kp_id),
        )
        conn.commit()


def _seed_delivery_batch(
    db_path: str,
    *,
    kp_id: int,
    plate_id: int,
    produce_by: str,
    qty: int,
    batch_name: str = "П1",
) -> None:
    with sqlite3.connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO delivery_schedule (
                kp_id, invoice_number, contract_number, status, created_at, updated_at
            ) VALUES (?, 'СЧ-1', 'Д-1', 'draft', ?, ?)
            """,
            (kp_id, _TS, _TS),
        )
        schedule_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by, sort_order
            ) VALUES (?, ?, '2026-09-01', '2026-09-10', ?, 1)
            """,
            (schedule_id, batch_name, produce_by),
        )
        batch_id = int(cur.lastrowid)
        cur.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (?, ?, ?)",
            (batch_id, plate_id, qty),
        )
        conn.commit()


def _seed_two_batches(
    db_path: str,
    *,
    kp_id: int,
    plate_id: int,
    early_qty: int,
    late_qty: int,
    early_produce_by: str,
    late_produce_by: str,
) -> tuple[int, int]:
    with sqlite3.connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO delivery_schedule (
                kp_id, invoice_number, contract_number, status, created_at, updated_at
            ) VALUES (?, 'СЧ-1', 'Д-1', 'draft', ?, ?)
            """,
            (kp_id, _TS, _TS),
        )
        schedule_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by, sort_order
            ) VALUES (?, 'ранняя', '2026-09-01', '2026-09-10', ?, 0)
            """,
            (schedule_id, early_produce_by),
        )
        early_id = int(cur.lastrowid)
        cur.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (?, ?, ?)",
            (early_id, plate_id, early_qty),
        )
        cur.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by, sort_order
            ) VALUES (?, 'поздняя', '2026-09-15', '2026-09-20', ?, 1)
            """,
            (schedule_id, late_produce_by),
        )
        late_id = int(cur.lastrowid)
        cur.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (?, ?, ?)",
            (late_id, plate_id, late_qty),
        )
        conn.commit()
    return early_id, late_id


def _seed_live_sgp(
    db_path: str,
    *,
    kp_id: int,
    plate_id: int,
    plate_name: str,
    produced: int,
    remaining: int,
    length_m: float,
    width_m: float,
    load_class: int = 800,
) -> None:
    """Живой СГП: completed_plates + уменьшение kp_plates.qty + plate_id в журнале."""
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE kp_plates SET qty = ? WHERE id = ?",
            (remaining, plate_id),
        )
        conn.execute(
            """
            INSERT INTO completed_plates (
                kp_id, plate_name, length_m, width_m, load_class,
                qty, completed_date, production_day, plan_id
            ) VALUES (?, ?, ?, ?, ?, ?, '07.08.2026', 1, 'plan-live-sgp')
            """,
            (kp_id, plate_name, length_m, width_m, load_class, produced),
        )
        conn.execute(
            """
            INSERT INTO plate_status_log (
                plate_id, kp_id, plate_name, from_status, to_status, qty, reason
            ) VALUES (?, ?, ?, 'в плане', 'on_sgp', ?, 'sgp_send')
            """,
            (plate_id, kp_id, plate_name, produced),
        )
        conn.commit()


def test_urgent_position_reexported_from_core() -> None:
    assert UrgentPosition is CoreUrgentPosition


def test_batch_driven_urgent_included(tmp_path: Path) -> None:
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 1)
    _set_execution_terms(svc.db_path, 1, "31.12.2026")
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=1,
        plate_name="ПБ 60",
        length_m=6.0,
        width_m=1.2,
        qty=5,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _seed_delivery_batch(
        svc.db_path,
        kp_id=1,
        plate_id=plate_id,
        produce_by="2026-08-10",
        qty=2,
        batch_name="1 этаж",
    )

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 12, 31),
        now=FIXED_NOW,
    )

    # T17: партия 2 при строке 5 больше не кладёт весь остаток на срок партии.
    assert len(result) == 2
    batch_slice, tail = result
    assert isinstance(batch_slice, UrgentPosition)
    assert batch_slice.plate_id == plate_id
    assert batch_slice.kp_id == 1
    assert batch_slice.deadline == date(2026, 8, 10)
    assert batch_slice.deadline_source == "delivery_batch"
    assert batch_slice.qty_remaining == 2
    assert any(d.get("batch_name") == "1 этаж" for d in batch_slice.deadline_details)
    assert tail.qty_remaining == 3
    assert tail.deadline == date(2026, 12, 31)
    assert tail.deadline_source == "execution_terms"


def test_terms_only_urgent_included(tmp_path: Path) -> None:
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 2)
    _set_execution_terms(svc.db_path, 2, "10.08.2026")
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=2,
        plate_name="ПБ 50",
        length_m=5.0,
        width_m=1.2,
        qty=3,
        status=PlateStatus.IN_PRODUCTION.value,
    )

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 15),
        now=FIXED_NOW,
    )

    assert len(result) == 1
    pos = result[0]
    assert pos.plate_id == plate_id
    assert pos.deadline == date(2026, 8, 10)
    assert pos.deadline_source == "execution_terms"
    assert pos.qty_remaining == 3


def test_planned_plate_excluded(tmp_path: Path) -> None:
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 3)
    _set_execution_terms(svc.db_path, 3, "05.08.2026")
    fx.seed_plate(
        svc.db_path,
        kp_id=3,
        plate_name="ПБ 40",
        length_m=4.0,
        width_m=1.2,
        qty=4,
        status=PlateStatus.IN_PLAN.value,
        plan_id="plan-1",
    )

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 20),
        now=FIXED_NOW,
    )
    assert result == []


def test_qty_remaining_reflects_planned_split(tmp_path: Path) -> None:
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 4)
    _set_execution_terms(svc.db_path, 4, "08.08.2026")
    planned_id = fx.seed_plate(
        svc.db_path,
        kp_id=4,
        plate_name="ПК 60.15",
        length_m=6.0,
        width_m=1.5,
        qty=2,
        status=PlateStatus.IN_PLAN.value,
        plan_id="plan-split",
        position_number=1,
    )
    remainder_id = fx.seed_plate(
        svc.db_path,
        kp_id=4,
        plate_name="ПК 60.15",
        length_m=6.0,
        width_m=1.5,
        qty=3,
        status=PlateStatus.IN_PRODUCTION.value,
        position_number=2,
    )

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 20),
        now=FIXED_NOW,
    )

    assert len(result) == 1
    pos = result[0]
    assert pos.plate_id == remainder_id
    assert pos.qty_remaining == 3
    assert planned_id not in {p.plate_id for p in result}


def test_empty_backlog_returns_empty(tmp_path: Path) -> None:
    svc = _service(tmp_path)
    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 20),
        now=FIXED_NOW,
    )
    assert result == []


def test_terms_beyond_deadline_excluded(tmp_path: Path) -> None:
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 5)
    _set_execution_terms(svc.db_path, 5, "30.09.2026")
    fx.seed_plate(
        svc.db_path,
        kp_id=5,
        plate_name="ПБ 55",
        length_m=5.5,
        width_m=1.2,
        qty=1,
        status=PlateStatus.IN_PRODUCTION.value,
    )

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 20),
        now=FIXED_NOW,
    )
    assert result == []


def test_qty_remaining_wired_from_repository(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """AC: qty_remaining must come from KpRepository.get_plate_qty_remaining."""
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 6)
    _set_execution_terms(svc.db_path, 6, "12.08.2026")
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=6,
        plate_name="ПБ 62",
        length_m=6.2,
        width_m=1.2,
        qty=4,
        status=PlateStatus.IN_PRODUCTION.value,
    )

    called: list[int] = []

    def fake_qty_remaining(pid: int) -> int:
        called.append(pid)
        return 99

    monkeypatch.setattr(
        svc.kp_repository, "get_plate_qty_remaining", fake_qty_remaining
    )

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 20),
        now=FIXED_NOW,
    )

    assert called == [plate_id]
    assert len(result) == 1
    assert result[0].qty_remaining == 99


def test_delegates_aggregation_to_core_collect(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """AC: service must aggregate via core.production.urgent.collect_urgent_positions."""
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 7)
    _set_execution_terms(svc.db_path, 7, "11.08.2026")
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=7,
        plate_name="ПБ 70",
        length_m=7.0,
        width_m=1.2,
        qty=2,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    deadline_until = date(2026, 8, 20)
    sentinel = MagicMock(name="urgent_from_core")
    collect = MagicMock(return_value=[sentinel])
    monkeypatch.setattr(urgent_svc_mod, "collect_urgent_positions", collect)

    result = svc.list_urgent_positions(
        deadline_until=deadline_until,
        now=FIXED_NOW,
    )

    collect.assert_called_once()
    args, kwargs = collect.call_args
    plates, batches_by_plate, kp_meta, until = args
    assert until == deadline_until
    assert kwargs.get("now") == FIXED_NOW
    assert any(int(p["plate_id"]) == plate_id for p in plates)
    assert 7 in kp_meta
    assert isinstance(batches_by_plate, dict)
    assert result == [sentinel]


def test_batch_query_passes_batch_id_to_collect(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T18: выборка партий доносит batch_id до collect_urgent_positions."""
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 8)
    _set_execution_terms(svc.db_path, 8, "11.08.2026")
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=8,
        plate_name="ПБ 70",
        length_m=7.0,
        width_m=1.2,
        qty=2,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _seed_delivery_batch(
        svc.db_path,
        kp_id=8,
        plate_id=plate_id,
        produce_by="2026-08-10",
        qty=2,
        batch_name="П1",
    )
    captured: dict[str, object] = {}
    real_collect = urgent_svc_mod.collect_urgent_positions

    def _wrap(*args, **kwargs):
        captured["batches"] = args[1]
        captured["kwargs"] = kwargs
        return real_collect(*args, **kwargs)

    monkeypatch.setattr(urgent_svc_mod, "collect_urgent_positions", _wrap)
    svc.list_urgent_positions(deadline_until=date(2026, 8, 20), now=FIXED_NOW)

    rows = captured["batches"][plate_id]
    assert rows
    assert "batch_id" in rows[0]
    assert int(rows[0]["batch_id"]) >= 1
    produced = captured["kwargs"].get("produced_by_plate")
    assert isinstance(produced, dict)


def test_batch_query_passes_nonzero_produced_after_sgp(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """T18: сервис передаёт ненулевой produced после seed СГП."""
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 8)
    _set_execution_terms(svc.db_path, 8, "11.08.2026")
    plate_name = "ПБ 70"
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=8,
        plate_name=plate_name,
        length_m=7.0,
        width_m=1.2,
        qty=2,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _seed_delivery_batch(
        svc.db_path,
        kp_id=8,
        plate_id=plate_id,
        produce_by="2026-08-10",
        qty=2,
        batch_name="П1",
    )
    _seed_live_sgp(
        svc.db_path,
        kp_id=8,
        plate_id=plate_id,
        plate_name=plate_name,
        produced=1,
        remaining=1,
        length_m=7.0,
        width_m=1.2,
    )
    captured: dict[str, object] = {}
    real_collect = urgent_svc_mod.collect_urgent_positions

    def _wrap(*args, **kwargs):
        captured["kwargs"] = kwargs
        return real_collect(*args, **kwargs)

    monkeypatch.setattr(urgent_svc_mod, "collect_urgent_positions", _wrap)
    svc.list_urgent_positions(deadline_until=date(2026, 8, 20), now=FIXED_NOW)

    produced = captured["kwargs"].get("produced_by_plate")
    assert isinstance(produced, dict)
    assert int(produced.get(plate_id, 0)) == 1


def test_live_sgp_produce_six_leaves_only_late_slice(tmp_path: Path) -> None:
    """После живого СГП выпуск 6 при партиях 3+5 оставляет только поздний срез qty 2."""
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 9)
    _set_execution_terms(svc.db_path, 9, "30.08.2026")
    plate_name = "ПБ 60"
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=9,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _early_id, late_id = _seed_two_batches(
        svc.db_path,
        kp_id=9,
        plate_id=plate_id,
        early_qty=3,
        late_qty=5,
        early_produce_by="2026-08-10",
        late_produce_by="2026-08-20",
    )
    _seed_live_sgp(
        svc.db_path,
        kp_id=9,
        plate_id=plate_id,
        plate_name=plate_name,
        produced=6,
        remaining=2,
        length_m=6.0,
        width_m=1.2,
    )

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 30),
        now=FIXED_NOW,
    )
    assert len(result) == 1
    assert result[0].plate_id == plate_id
    assert result[0].batch_id == late_id
    assert result[0].qty_remaining == 2
    assert result[0].deadline == date(2026, 8, 20)
    assert result[0].deadline_source == "delivery_batch"
    assert all(pos.deadline != date(2026, 8, 10) for pos in result)


def test_two_same_mark_rows_live_sgp_keeps_output_on_deducted_plate(
    tmp_path: Path,
) -> None:
    """Две строки одной марки: выпуск 6 остаётся на списанной строке, не инвертируется."""
    from app.services.delivery_schedule_service import load_output_by_plate_id_for_kp

    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 10)
    _set_execution_terms(svc.db_path, 10, "30.08.2026")
    plate_name = "ПБ 60"
    plate_a = fx.seed_plate(
        svc.db_path,
        kp_id=10,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
        position_number=1,
    )
    plate_b = fx.seed_plate(
        svc.db_path,
        kp_id=10,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
        position_number=2,
    )
    _early_id, late_id = _seed_two_batches(
        svc.db_path,
        kp_id=10,
        plate_id=plate_a,
        early_qty=3,
        late_qty=5,
        early_produce_by="2026-08-10",
        late_produce_by="2026-08-20",
    )
    _seed_live_sgp(
        svc.db_path,
        kp_id=10,
        plate_id=plate_a,
        plate_name=plate_name,
        produced=6,
        remaining=2,
        length_m=6.0,
        width_m=1.2,
    )

    output = load_output_by_plate_id_for_kp(svc.db_path, 10)
    assert output[plate_a] == 6
    assert output[plate_b] == 0

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 30),
        now=FIXED_NOW,
    )
    first_row = [pos for pos in result if pos.plate_id == plate_a]
    assert len(first_row) == 1
    assert first_row[0].batch_id == late_id
    assert first_row[0].qty_remaining == 2
    assert first_row[0].deadline == date(2026, 8, 20)
    assert all(pos.deadline != date(2026, 8, 10) for pos in first_row)


def _live_plan_and_send(
    db_path: str,
    *,
    kp_id: int,
    plate_name: str,
    qty: int,
    length_m: float,
    width_m: float,
    kp_plate_id: int,
    load_class: int = 800,
    plan_id: str = "plan-live-sgp",
) -> None:
    from core.kp_db_plates_planning import mark_plates_as_planned
    from core.plate_completion_service import PlateCompletionService

    planned = mark_plates_as_planned(
        kp_id, plate_name, qty, plan_id, db_path, day_number=1
    )
    assert planned["success"], planned
    moved = PlateCompletionService.move_plates_to_completed(
        kp_id,
        [
            {
                "plate_name": plate_name,
                "qty": qty,
                "length_m": length_m,
                "width_m": width_m,
                "load_class": load_class,
                "kp_plate_id": kp_plate_id,
            }
        ],
        production_day=1,
        db_path=db_path,
        plan_ids=[plan_id],
    )
    assert int(moved) == qty


def test_live_move_after_plan_split_keeps_late_urgent_slice(tmp_path: Path) -> None:
    """T43: живой СГП после разреза 3 из 8 оставляет поздний срез qty 5."""
    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 11)
    _set_execution_terms(svc.db_path, 11, "30.08.2026")
    plate_name = "ПБ 60"
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=11,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _early_id, late_id = _seed_two_batches(
        svc.db_path,
        kp_id=11,
        plate_id=plate_id,
        early_qty=3,
        late_qty=5,
        early_produce_by="2026-08-10",
        late_produce_by="2026-08-20",
    )
    _live_plan_and_send(
        svc.db_path,
        kp_id=11,
        plate_name=plate_name,
        qty=3,
        length_m=6.0,
        width_m=1.2,
        kp_plate_id=plate_id,
    )

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 30),
        now=FIXED_NOW,
    )
    late_slices = [
        pos
        for pos in result
        if pos.batch_id == late_id and pos.deadline == date(2026, 8, 20)
    ]
    assert late_slices, result
    assert sum(pos.qty_remaining for pos in late_slices) == 5
    assert all(pos.deadline != date(2026, 8, 10) for pos in result)


def test_plan_split_before_sgp_keeps_remainder_on_late_batch(tmp_path: Path) -> None:
    """T48: разрез 3 из 8 до СГП оставляет остаток 5 целиком на поздней партии."""
    from core.kp_db_plates_planning import mark_plates_as_planned

    svc = _service(tmp_path)
    fx.seed_kp_offer(svc.db_path, 12)
    _set_execution_terms(svc.db_path, 12, "30.08.2026")
    plate_name = "ПБ 60"
    plate_id = fx.seed_plate(
        svc.db_path,
        kp_id=12,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _early_id, late_id = _seed_two_batches(
        svc.db_path,
        kp_id=12,
        plate_id=plate_id,
        early_qty=3,
        late_qty=5,
        early_produce_by="2026-08-10",
        late_produce_by="2026-08-20",
    )
    planned = mark_plates_as_planned(
        12, plate_name, 3, "plan-split-before-sgp", svc.db_path, day_number=1
    )
    assert planned["success"], planned

    result = svc.list_urgent_positions(
        deadline_until=date(2026, 8, 30),
        now=FIXED_NOW,
    )
    remainder = [pos for pos in result if pos.kp_id == 12]
    assert remainder, result
    assert sum(pos.qty_remaining for pos in remainder) == 5
    assert all(pos.batch_id == late_id for pos in remainder)
    assert all(pos.deadline == date(2026, 8, 20) for pos in remainder)
    assert all(pos.deadline != date(2026, 8, 10) for pos in remainder)
