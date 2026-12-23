"""ProductionSubstrateService (orch-2026-08-12-podlozhki Task 7)."""

from __future__ import annotations

import sqlite3
from datetime import date, datetime
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest

from app.domain.enums import PlateStatus
from app.services.production_substrate_service import (
    ProductionSubstrateError,
    ProductionSubstrateService,
    SubstrateRecommendation,
)
from tests.helpers import kp_db_fixtures as fx
from core.production.substrate import (
    SubstrateRecommendation as CoreSubstrateRecommendation,
    extract_substrate_recommendations,
)

FIXED_NOW = datetime(2026, 8, 1, 12, 0, 0)
FIRST_FILL = date(2026, 8, 12)
DEADLINE_UNTIL = date(2026, 8, 20)


def _plate(
    *,
    plate_id: int,
    kp_id: int,
    plate_name: str,
    length_m: float = 5.7,
    width_m: float = 0.72,
    load_class: int = 800,
    qty_remaining: int = 3,
    execution_terms: str = "05.09.2026",
) -> dict:
    return {
        "plate_id": plate_id,
        "kp_id": kp_id,
        "plate_name": plate_name,
        "length_m": length_m,
        "width_m": width_m,
        "load_class": load_class,
        "qty_remaining": qty_remaining,
        "execution_terms": execution_terms,
    }


def _repo_from_backlog(backlog: list[dict]) -> MagicMock:
    """Fake KpRepository shaped like list_kps_in_production + qty_remaining."""
    by_kp: dict[int, list[dict]] = {}
    qty_by_id: dict[int, int] = {}
    terms_by_kp: dict[int, str] = {}
    for p in backlog:
        kp_id = int(p["kp_id"])
        by_kp.setdefault(kp_id, []).append(
            {
                "id": int(p["plate_id"]),
                "plate_name": p["plate_name"],
                "length_m": p["length_m"],
                "width_m": p["width_m"],
                "load_class": p["load_class"],
                "qty": int(p["qty_remaining"]),
            }
        )
        qty_by_id[int(p["plate_id"])] = int(p["qty_remaining"])
        terms_by_kp[kp_id] = str(p.get("execution_terms") or "")

    repo = MagicMock()
    repo.db_path = ":memory:"
    repo.list_kps_in_production.return_value = [
        {
            "kp_id": kp_id,
            "execution_terms": terms_by_kp.get(kp_id, ""),
            "plates": plates,
        }
        for kp_id, plates in sorted(by_kp.items())
    ]
    repo.get_plate_qty_remaining.side_effect = lambda pid: qty_by_id.get(int(pid), 0)
    repo.list_delivery_batch_items_for_in_production_plates.return_value = []
    return repo


def _opt_ok(
    *,
    primary_cuts: list[dict],
    secondary_cuts: list[dict],
) -> dict:
    return {
        "_opt_status": "ok",
        "primary_cuts": primary_cuts,
        "secondary_cuts": secondary_cuts,
    }


def _service(backlog: list[dict]) -> ProductionSubstrateService:
    svc = ProductionSubstrateService(kp_repository=_repo_from_backlog(backlog))
    # Мок-репозиторий не поднимает SQLite; без выпуска produced = 0.
    svc._produced_by_plate_for_kps = lambda kp_ids: {}  # type: ignore[method-assign]
    return svc


def test_substrate_recommendation_reexported_from_core() -> None:
    assert SubstrateRecommendation is CoreSubstrateRecommendation


@patch(
    "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts"
)
def test_cross_kp_match_one_recommendation(mock_opt: MagicMock) -> None:
    urgent = _plate(
        plate_id=10,
        kp_id=1,
        plate_name="ПБ 57-7,2",
        width_m=0.72,
        execution_terms="15.08.2026",
    )
    late = _plate(
        plate_id=20,
        kp_id=2,
        plate_name="ПБ 57-4,8",
        width_m=0.48,
        execution_terms="05.09.2026",
    )
    mock_opt.return_value = _opt_ok(
        primary_cuts=[
            {
                "primary_instance_id": "prim-1",
                "kp_id": 1,
                "plate_name": "ПБ 57-7,2",
                "rest": 480,
                "lengths": [5.7],
                "width": 720,
            }
        ],
        secondary_cuts=[
            {
                "parent_instance_id": "prim-1",
                "kp_id": 2,
                "plate_name": "ПБ 57-4,8",
                "cuts": [480],
                "qty": 1,
                "lengths": [5.7],
            }
        ],
    )

    result = _service([urgent, late]).find_substrate_recommendations(
        urgent_plate_ids=[10],
        deadline_until=DEADLINE_UNTIL,
        first_fill_target_date=FIRST_FILL,
        now=FIXED_NOW,
    )

    assert len(result) == 1
    rec = result[0]
    assert rec.plate_id == 20
    assert rec.kp_id == 2
    assert rec.plate_name == "ПБ 57-4,8"
    assert rec.qty_recommended == 1
    assert rec.under_plate_id == 10
    assert rec.under_kp_id == 1
    assert rec.under_plate_name == "ПБ 57-7,2"
    assert rec.needed_by == date(2026, 9, 5)
    assert rec.storage_days == (date(2026, 9, 5) - FIRST_FILL).days
    assert rec.saving_mm == 480
    assert rec.saving_m == pytest.approx(480 * 5.7 / 1000)
    mock_opt.assert_called_once()
    kwargs = mock_opt.call_args.kwargs
    assert "orders_2d" in kwargs
    assert len(kwargs["orders_2d"]) == 2


@patch(
    "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts"
)
def test_same_kp_secondary_excluded(mock_opt: MagicMock) -> None:
    a = _plate(plate_id=10, kp_id=1, plate_name="A", execution_terms="15.08.2026")
    b = _plate(plate_id=11, kp_id=1, plate_name="B", execution_terms="05.09.2026")
    mock_opt.return_value = _opt_ok(
        primary_cuts=[
            {
                "primary_instance_id": "prim-1",
                "kp_id": 1,
                "plate_name": "A",
                "rest": 400,
                "lengths": [5.0],
            }
        ],
        secondary_cuts=[
            {
                "parent_instance_id": "prim-1",
                "kp_id": 1,
                "plate_name": "B",
                "qty": 1,
            }
        ],
    )

    result = _service([a, b]).find_substrate_recommendations(
        urgent_plate_ids=[10],
        deadline_until=DEADLINE_UNTIL,
        first_fill_target_date=FIRST_FILL,
        now=FIXED_NOW,
    )
    assert result == []


@patch(
    "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts"
)
def test_primary_not_in_urgent_excluded(mock_opt: MagicMock) -> None:
    urgent_other = _plate(
        plate_id=99, kp_id=9, plate_name="Other", execution_terms="15.08.2026"
    )
    primary = _plate(
        plate_id=10, kp_id=1, plate_name="A", execution_terms="15.08.2026"
    )
    late = _plate(
        plate_id=20, kp_id=2, plate_name="B", execution_terms="05.09.2026"
    )
    mock_opt.return_value = _opt_ok(
        primary_cuts=[
            {
                "primary_instance_id": "prim-1",
                "kp_id": 1,
                "plate_name": "A",
                "rest": 400,
                "lengths": [5.0],
            }
        ],
        secondary_cuts=[
            {
                "parent_instance_id": "prim-1",
                "kp_id": 2,
                "plate_name": "B",
                "qty": 1,
            }
        ],
    )

    result = _service([urgent_other, primary, late]).find_substrate_recommendations(
        urgent_plate_ids=[99],  # primary 10 not urgent
        deadline_until=DEADLINE_UNTIL,
        first_fill_target_date=FIRST_FILL,
        now=FIXED_NOW,
    )
    assert result == []


@patch(
    "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts"
)
def test_qty_recommended_counts_multiple_secondaries(mock_opt: MagicMock) -> None:
    urgent = _plate(
        plate_id=10, kp_id=1, plate_name="A", execution_terms="15.08.2026"
    )
    late = _plate(
        plate_id=20, kp_id=2, plate_name="B", execution_terms="05.09.2026"
    )
    mock_opt.return_value = _opt_ok(
        primary_cuts=[
            {
                "primary_instance_id": "prim-1",
                "kp_id": 1,
                "plate_name": "A",
                "rest": 300,
                "lengths": [6.0],
            },
            {
                "primary_instance_id": "prim-2",
                "kp_id": 1,
                "plate_name": "A",
                "rest": 500,
                "lengths": [6.0],
            },
        ],
        secondary_cuts=[
            {
                "parent_instance_id": "prim-1",
                "kp_id": 2,
                "plate_name": "B",
                "qty": 1,
            },
            {
                "parent_instance_id": "prim-2",
                "kp_id": 2,
                "plate_name": "B",
                "qty": 1,
            },
            {
                "parent_instance_id": "prim-2",
                "kp_id": 2,
                "plate_name": "B",
                "qty": 1,
            },
        ],
    )

    result = _service([urgent, late]).find_substrate_recommendations(
        urgent_plate_ids=[10],
        deadline_until=DEADLINE_UNTIL,
        first_fill_target_date=FIRST_FILL,
        now=FIXED_NOW,
    )

    assert len(result) == 1
    assert result[0].qty_recommended == 3
    # Aggregation keeps max saving_mm among cuts (500 > 300)
    assert result[0].saving_mm == 500
    assert result[0].saving_m == pytest.approx(500 * 6.0 / 1000)


@patch(
    "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts"
)
def test_storage_days_and_saving_m_math(mock_opt: MagicMock) -> None:
    urgent = _plate(
        plate_id=10,
        kp_id=1,
        plate_name="Urgent",
        length_m=5.2,
        execution_terms="15.08.2026",
    )
    late = _plate(
        plate_id=20,
        kp_id=2,
        plate_name="Late",
        length_m=5.2,
        execution_terms="01.09.2026",
    )
    rest_mm = 480
    length_m = 5.2
    mock_opt.return_value = _opt_ok(
        primary_cuts=[
            {
                "primary_instance_id": "prim-1",
                "kp_id": 1,
                "plate_name": "Urgent",
                "rest": rest_mm,
                "lengths": [length_m],
            }
        ],
        secondary_cuts=[
            {
                "parent_instance_id": "prim-1",
                "kp_id": 2,
                "plate_name": "Late",
                "qty": 1,
            }
        ],
    )

    first_fill = date(2026, 8, 10)
    result = _service([urgent, late]).find_substrate_recommendations(
        urgent_plate_ids=[10],
        deadline_until=DEADLINE_UNTIL,
        first_fill_target_date=first_fill,
        now=FIXED_NOW,
    )

    assert len(result) == 1
    rec = result[0]
    assert rec.needed_by == date(2026, 9, 1)
    assert rec.storage_days == (date(2026, 9, 1) - first_fill).days
    assert rec.storage_days == 22
    assert rec.saving_mm == rest_mm
    assert rec.saving_m == pytest.approx(rest_mm * length_m / 1000)


@patch(
    "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts"
)
def test_empty_backlog_returns_empty(mock_opt: MagicMock) -> None:
    result = _service([]).find_substrate_recommendations(
        urgent_plate_ids=[1],
        deadline_until=DEADLINE_UNTIL,
        first_fill_target_date=FIRST_FILL,
        now=FIXED_NOW,
    )
    assert result == []
    mock_opt.assert_not_called()


@patch(
    "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts"
)
def test_optimizer_error_raises_domain_error(mock_opt: MagicMock) -> None:
    urgent = _plate(plate_id=10, kp_id=1, plate_name="A")
    late = _plate(plate_id=20, kp_id=2, plate_name="B")
    mock_opt.return_value = {
        "_opt_status": "error",
        "_opt_error_code": "solver_infeasible",
        "_opt_error_message": "infeasible",
    }

    with pytest.raises(ProductionSubstrateError, match="infeasible"):
        _service([urgent, late]).find_substrate_recommendations(
            urgent_plate_ids=[10],
            deadline_until=DEADLINE_UNTIL,
            first_fill_target_date=FIRST_FILL,
            now=FIXED_NOW,
        )


@patch(
    "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts"
)
def test_needed_by_uses_produce_by_over_execution_terms(mock_opt: MagicMock) -> None:
    """AC: needed_by = deadline of late plate (produce_by or execution_terms)."""
    urgent = _plate(
        plate_id=10,
        kp_id=1,
        plate_name="Urgent",
        execution_terms="15.08.2026",
    )
    late = _plate(
        plate_id=20,
        kp_id=2,
        plate_name="Late",
        execution_terms="05.09.2026",  # later than produce_by
    )
    mock_opt.return_value = _opt_ok(
        primary_cuts=[
            {
                "primary_instance_id": "prim-1",
                "kp_id": 1,
                "plate_name": "Urgent",
                "rest": 400,
                "lengths": [5.7],
            }
        ],
        secondary_cuts=[
            {
                "parent_instance_id": "prim-1",
                "kp_id": 2,
                "plate_name": "Late",
                "qty": 1,
            }
        ],
    )
    svc = _service([urgent, late])
    svc.kp_repository.list_delivery_batch_items_for_in_production_plates.return_value = [
        {
            "plate_id": 20,
            "batch_id": 9,
            "produce_by": "2026-08-25",
            "qty": 3,
            "batch_name": "Этаж 2",
        }
    ]

    result = svc.find_substrate_recommendations(
        urgent_plate_ids=[10],
        deadline_until=DEADLINE_UNTIL,
        first_fill_target_date=FIRST_FILL,
        now=FIXED_NOW,
    )

    assert len(result) == 1
    assert result[0].needed_by == date(2026, 8, 25)
    assert result[0].storage_days == (date(2026, 8, 25) - FIRST_FILL).days


def test_deadline_by_plate_id_uses_earliest_open_slice() -> None:
    """T19: при двух срезах берётся ранний срок; после закрытия раннего — срок хвоста."""
    late = _plate(
        plate_id=20,
        kp_id=2,
        plate_name="Late",
        qty_remaining=5,
        execution_terms="05.09.2026",
    )
    svc = _service([late])
    svc.kp_repository.list_delivery_batch_items_for_in_production_plates.return_value = [
        {
            "plate_id": 20,
            "batch_id": 1,
            "produce_by": "2026-08-10",
            "qty": 2,
            "batch_name": "ранняя",
        },
    ]
    backlog = svc._load_backlog_plates()
    open_deadlines = svc._deadline_by_plate_id(backlog, now=FIXED_NOW)
    assert open_deadlines[20] == date(2026, 8, 10)

    svc._produced_by_plate_for_kps = lambda kp_ids: {20: 2}  # type: ignore[method-assign]
    closed_early = svc._deadline_by_plate_id(backlog, now=FIXED_NOW)
    assert closed_early[20] == date(2026, 9, 5)


def _seed_substrate_schedule(
    db_path: str,
    *,
    kp_id: int,
    plate_id: int,
) -> None:
    ts = "2026-08-01T12:00:00"
    with sqlite3.connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO delivery_schedule (
                kp_id, invoice_number, contract_number, status, created_at, updated_at
            ) VALUES (?, 'СЧ-1', 'Д-1', 'draft', ?, ?)
            """,
            (kp_id, ts, ts),
        )
        schedule_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by, sort_order
            ) VALUES (?, 'ранняя', '2026-09-01', '2026-09-10', '2026-08-10', 0)
            """,
            (schedule_id,),
        )
        early_id = int(cur.lastrowid)
        cur.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (?, ?, 3)",
            (early_id, plate_id),
        )
        cur.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by, sort_order
            ) VALUES (?, 'поздняя', '2026-09-15', '2026-09-20', '2026-08-20', 1)
            """,
            (schedule_id,),
        )
        late_id = int(cur.lastrowid)
        cur.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (?, ?, 5)",
            (late_id, plate_id),
        )
        conn.commit()


def test_deadline_uses_real_produced_without_stub(tmp_path: Path) -> None:
    """Интеграция без заглушки produced: после живого СГП ранний срок закрыт."""
    db_path = fx.make_iso_db(tmp_path)
    fx.seed_kp_offer(db_path, 1)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE KP_offers SET execution_terms = ? WHERE kp_id = ?",
            ("30.08.2026", 1),
        )
        conn.commit()
    plate_name = "ПБ 60"
    plate_id = fx.seed_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _seed_substrate_schedule(db_path, kp_id=1, plate_id=plate_id)
    with sqlite3.connect(db_path) as conn:
        conn.execute("UPDATE kp_plates SET qty = 2 WHERE id = ?", (plate_id,))
        conn.execute(
            """
            INSERT INTO completed_plates (
                kp_id, plate_name, length_m, width_m, load_class,
                qty, completed_date, production_day, plan_id
            ) VALUES (1, ?, 6.0, 1.2, 800, 6, '07.08.2026', 1, 'plan-live-sgp')
            """,
            (plate_name,),
        )
        conn.commit()

    svc = ProductionSubstrateService(db_path=db_path)
    backlog = svc._load_backlog_plates()
    deadlines = svc._deadline_by_plate_id(backlog, now=FIXED_NOW)
    assert deadlines[plate_id] == date(2026, 8, 20)


def test_deadline_two_same_mark_rows_uses_late_batch_after_live_sgp(
    tmp_path: Path,
) -> None:
    """Две строки одной марки: выпуск 6 не переезжает на соседнюю строку."""
    db_path = fx.make_iso_db(tmp_path)
    fx.seed_kp_offer(db_path, 1)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE KP_offers SET execution_terms = ? WHERE kp_id = ?",
            ("30.08.2026", 1),
        )
        conn.commit()
    plate_name = "ПБ 60"
    plate_a = fx.seed_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
        position_number=1,
    )
    fx.seed_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
        position_number=2,
    )
    _seed_substrate_schedule(db_path, kp_id=1, plate_id=plate_a)
    with sqlite3.connect(db_path) as conn:
        conn.execute("UPDATE kp_plates SET qty = 2 WHERE id = ?", (plate_a,))
        conn.execute(
            """
            INSERT INTO completed_plates (
                kp_id, plate_name, length_m, width_m, load_class,
                qty, completed_date, production_day, plan_id
            ) VALUES (1, ?, 6.0, 1.2, 800, 6, '07.08.2026', 1, 'plan-live-sgp')
            """,
            (plate_name,),
        )
        conn.execute(
            """
            INSERT INTO plate_status_log (
                plate_id, kp_id, plate_name, from_status, to_status, qty, reason
            ) VALUES (?, 1, ?, 'в плане', 'on_sgp', 6, 'sgp_send')
            """,
            (plate_a, plate_name),
        )
        conn.commit()

    svc = ProductionSubstrateService(db_path=db_path)
    backlog = svc._load_backlog_plates()
    deadlines = svc._deadline_by_plate_id(backlog, now=FIXED_NOW)
    assert deadlines[plate_a] == date(2026, 8, 20)


def test_deadline_after_live_move_and_plan_split_uses_late_batch(
    tmp_path: Path,
) -> None:
    """T44: после живого СГП разрезанной строки срок остатка — поздняя партия."""
    from core.kp_db_plates_planning import mark_plates_as_planned
    from core.plate_completion_service import PlateCompletionService

    db_path = fx.make_iso_db(tmp_path)
    fx.seed_kp_offer(db_path, 1)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE KP_offers SET execution_terms = ? WHERE kp_id = ?",
            ("30.08.2026", 1),
        )
        conn.commit()
    plate_name = "ПБ 60"
    plate_id = fx.seed_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _seed_substrate_schedule(db_path, kp_id=1, plate_id=plate_id)
    planned = mark_plates_as_planned(
        1, plate_name, 3, "plan-live-sgp", db_path, day_number=1
    )
    assert planned["success"], planned
    moved = PlateCompletionService.move_plates_to_completed(
        1,
        [
            {
                "plate_name": plate_name,
                "qty": 3,
                "length_m": 6.0,
                "width_m": 1.2,
                "load_class": 800,
                "kp_plate_id": plate_id,
            }
        ],
        production_day=1,
        db_path=db_path,
        plan_ids=["plan-live-sgp"],
    )
    assert int(moved) == 3

    svc = ProductionSubstrateService(db_path=db_path)
    backlog = svc._load_backlog_plates()
    assert backlog, "остаток после разреза должен остаться в backlog"
    deadlines = svc._deadline_by_plate_id(backlog, now=FIXED_NOW)
    remainder_ids = [int(row["plate_id"]) for row in backlog]
    assert any(deadlines.get(pid) == date(2026, 8, 20) for pid in remainder_ids)
    assert all(deadlines.get(pid) != date(2026, 8, 10) for pid in remainder_ids)


def test_deadline_after_plan_split_before_sgp_uses_late_batch(
    tmp_path: Path,
) -> None:
    """T49: разрез 3 из 8 до СГП — срок остатка поздняя партия, не ранняя."""
    from core.kp_db_plates_planning import mark_plates_as_planned

    db_path = fx.make_iso_db(tmp_path)
    fx.seed_kp_offer(db_path, 1)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE KP_offers SET execution_terms = ? WHERE kp_id = ?",
            ("30.08.2026", 1),
        )
        conn.commit()
    plate_name = "ПБ 60"
    plate_id = fx.seed_plate(
        db_path,
        kp_id=1,
        plate_name=plate_name,
        length_m=6.0,
        width_m=1.2,
        qty=8,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _seed_substrate_schedule(db_path, kp_id=1, plate_id=plate_id)
    planned = mark_plates_as_planned(
        1, plate_name, 3, "plan-split-before-sgp", db_path, day_number=1
    )
    assert planned["success"], planned

    svc = ProductionSubstrateService(db_path=db_path)
    backlog = svc._load_backlog_plates()
    assert backlog, "остаток после разреза должен остаться в backlog"
    deadlines = svc._deadline_by_plate_id(backlog, now=FIXED_NOW)
    remainder_ids = [int(row["plate_id"]) for row in backlog]
    assert any(deadlines.get(pid) == date(2026, 8, 20) for pid in remainder_ids)
    assert all(deadlines.get(pid) != date(2026, 8, 10) for pid in remainder_ids)


def test_deadline_raises_when_readiness_unavailable(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Сбой readiness не маскируется produced=0 и не уходит сырым RuntimeError."""
    db_path = fx.make_iso_db(tmp_path)
    fx.seed_kp_offer(db_path, 1)
    plate_id = fx.seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ 60",
        length_m=6.0,
        width_m=1.2,
        qty=3,
        status=PlateStatus.IN_PRODUCTION.value,
    )
    _seed_substrate_schedule(db_path, kp_id=1, plate_id=plate_id)

    def _boom(*_args, **_kwargs):
        raise RuntimeError("KpReadinessService.list_positions недоступен")

    monkeypatch.setattr(
        "app.services.production_substrate_service.load_output_by_plate_id_for_kp",
        _boom,
    )
    svc = ProductionSubstrateService(db_path=db_path)
    backlog = svc._load_backlog_plates()
    with pytest.raises(ProductionSubstrateError, match="выпуск"):
        svc._deadline_by_plate_id(backlog, now=FIXED_NOW)


def test_extract_skips_orphan_secondary_and_missing_deadline() -> None:
    plate_map = {(1, "A"): 10, (2, "B"): 20, (3, "C"): 30}
    result = extract_substrate_recommendations(
        {
            "primary_cuts": [
                {
                    "primary_instance_id": "prim-1",
                    "kp_id": 1,
                    "plate_name": "A",
                    "rest": 400,
                    "lengths": [5.0],
                }
            ],
            "secondary_cuts": [
                {
                    "parent_instance_id": "missing",
                    "kp_id": 2,
                    "plate_name": "B",
                    "qty": 1,
                },
                {
                    "parent_instance_id": "prim-1",
                    "kp_id": 3,
                    "plate_name": "C",
                    "qty": 1,
                },
            ],
        },
        plate_id_by_kp_name=plate_map,
        urgent_plate_ids=[10],
        deadline_by_plate_id={20: date(2026, 9, 1)},  # C has no deadline
        first_fill_target_date=FIRST_FILL,
    )
    assert result == []


def test_extract_sorts_by_saving_m_descending() -> None:
    plate_map = {(1, "A"): 10, (2, "B"): 20, (3, "C"): 30}
    result = extract_substrate_recommendations(
        {
            "primary_cuts": [
                {
                    "primary_instance_id": "prim-small",
                    "kp_id": 1,
                    "plate_name": "A",
                    "rest": 200,
                    "lengths": [5.0],
                },
                {
                    "primary_instance_id": "prim-large",
                    "kp_id": 1,
                    "plate_name": "A",
                    "rest": 500,
                    "lengths": [5.0],
                },
            ],
            "secondary_cuts": [
                {
                    "parent_instance_id": "prim-small",
                    "kp_id": 2,
                    "plate_name": "B",
                    "qty": 1,
                },
                {
                    "parent_instance_id": "prim-large",
                    "kp_id": 3,
                    "plate_name": "C",
                    "qty": 1,
                },
            ],
        },
        plate_id_by_kp_name=plate_map,
        urgent_plate_ids=[10],
        deadline_by_plate_id={
            20: date(2026, 9, 1),
            30: date(2026, 9, 5),
        },
        first_fill_target_date=FIRST_FILL,
    )

    assert [r.plate_id for r in result] == [30, 20]
    assert result[0].saving_mm == 500
    assert result[1].saving_mm == 200
