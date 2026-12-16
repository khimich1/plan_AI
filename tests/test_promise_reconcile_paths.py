"""Пути возврата плит вызывают общий пересчёт обещания."""

from __future__ import annotations

import json
import sqlite3
from datetime import date

import pytest

from app.repositories.kp_repository import KpRepository
from app.repositories.plan_repository import PlanRepository
from app.services.plan_distribution_service import PlanDistributionService
from app.services.production_planning_service import ProductionPlanningService
from app.services.production_service import ProductionService
from app.services.promise_service import PromiseService
from tests.helpers.kp_db_fixtures import make_iso_db, seed_kp_offer, seed_plate

TODAY = date(2026, 12, 1)
PAST = "2026-11-20"
SLOT = "2026-12-02"


def _promises(db_path: str) -> PromiseService:
    return PromiseService(
        db_path=db_path,
        today=TODAY,
        is_workday=lambda day: day.weekday() < 5,
        occupancy_loader=lambda: {},
    )


def _production(db_path: str, promises: PromiseService) -> ProductionService:
    repo = PlanRepository(db_path=db_path)
    return ProductionService(
        kp_repository=KpRepository(db_path=db_path),
        plan_repository=repo,
        planning_service=ProductionPlanningService(
            plita_db_path=db_path,
            plan_repository=repo,
        ),
        promise_service=promises,
    )


def _promise(
    db_path: str,
    *,
    kp_id: int,
    due: str,
    status: str,
    tracks: int,
    actor: str = "7",
) -> None:
    from datetime import timedelta

    day = date.fromisoformat(due)
    week = (day - timedelta(days=day.weekday())).isoformat()
    with sqlite3.connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_promise (
                kp_id, tracks_total, promised_date, kind, status,
                created_by, created_at
            ) VALUES (?, ?, ?, 'promise', ?, ?, '2026-11-01T12:00:00')
            """,
            (kp_id, tracks, due, status, actor),
        )
        promise_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_promise_alloc (
                promise_id, week_start, tracks, status, due_date
            ) VALUES (?, ?, ?, ?, ?)
            """,
            (promise_id, week, tracks, status, due),
        )
        conn.commit()


def _plate_state(db_path: str, kp_id: int) -> tuple:
    with sqlite3.connect(db_path) as conn:
        return conn.execute(
            "SELECT status, plan_id FROM kp_plates WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()


def _promise_state(db_path: str, kp_id: int) -> tuple:
    with sqlite3.connect(db_path) as conn:
        return conn.execute(
            """
            SELECT p.status, p.promised_date, p.risk_state, a.status, a.due_date
            FROM kp_promise p
            JOIN kp_promise_alloc a ON a.promise_id = p.id
            WHERE p.kp_id = ?
            """,
            (kp_id,),
        ).fetchone()


def test_delete_plan_reopens_promise_and_keeps_a_past_date(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Возврат", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в плане",
        plan_id="plan-del",
    )
    _promise(db_path, kp_id=1, due=PAST, status="consumed", tracks=1)
    PlanRepository(db_path=db_path).create(
        {"id": "plan-del", "name": "del", "start_date": PAST, "days": {}}
    )
    promises = _promises(db_path)
    result = _production(db_path, promises).delete_plan("plan-del")

    assert result["deleted"] is True
    assert _plate_state(db_path, 1) == ("в производстве", None)
    assert _promise_state(db_path, 1) == (
        "active",
        PAST,
        None,
        "active",
        PAST,
    )
    assert promises.promise_threat_label(1) == "срок под угрозой"
    assert promises.reserve(1) == 1


def test_delete_plan_marks_capacity_without_moving_the_date(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Возврат", status="в работе")
    seed_kp_offer(db_path, 2, customer_name="Сосед", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=303.0,
        width_m=1.2,
        qty=1,
        status="в плане",
        plan_id="plan-del",
    )
    seed_plate(
        db_path,
        kp_id=2,
        plate_name="ПБ",
        length_m=303.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
        position_number=1,
    )
    _promise(db_path, kp_id=1, due=SLOT, status="consumed", tracks=3, actor="7")
    _promise(db_path, kp_id=2, due=SLOT, status="active", tracks=3, actor="8")
    PlanRepository(db_path=db_path).create(
        {"id": "plan-del", "name": "del", "start_date": SLOT, "days": {}}
    )
    promises = _promises(db_path)
    _production(db_path, promises).delete_plan("plan-del")

    state = _promise_state(db_path, 1)
    assert state[0] == "active"
    assert state[1] == SLOT
    assert state[2] == "capacity"
    assert state[3] == "active"
    with sqlite3.connect(db_path) as conn:
        notes = conn.execute(
            "SELECT kind, payload_json FROM notifications ORDER BY id"
        ).fetchall()
    own = [json.loads(payload) for kind, payload in notes if json.loads(payload)["kp_id"] == 1]
    assert len(own) == 1
    assert notes[0][0] == "promise_at_risk"


def test_remove_track_reopens_promise_on_the_same_date(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Дорожка", status="в работе")
    plate_id = seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в плане",
        plan_id="plan-track",
    )
    _promise(db_path, kp_id=1, due=PAST, status="consumed", tracks=1)
    repo = PlanRepository(db_path=db_path)
    repo.create(
        {
            "id": "plan-track",
            "name": "track",
            "start_date": SLOT,
            "days": {
                SLOT: {
                    "completed": False,
                    "tracks": [
                        {
                            "items": [
                                {
                                    "kp_plate_id": plate_id,
                                    "kp_id": 1,
                                    "plate_name": "ПБ",
                                }
                            ]
                        }
                    ],
                }
            },
        }
    )
    promises = _promises(db_path)
    result = PlanDistributionService().remove_track_from_plan(
        repo,
        "plan-track",
        SLOT,
        0,
        db_path=db_path,
        promise_service=promises,
    )

    assert result["plates_returned"] == 1
    assert _plate_state(db_path, 1) == ("в производстве", None)
    assert _promise_state(db_path, 1)[:2] == ("active", PAST)
    assert _promise_state(db_path, 1)[3] != "overdue"


DAY = "2026-04-21"
DAY_PLATE = "ПБ 60-12-8п"


def _day_plan(db_path: str, plan_id: str) -> PlanRepository:
    repo = PlanRepository(db_path=db_path)
    repo.create(
        {
            "id": plan_id,
            "name": plan_id,
            "start_date": DAY,
            "days": {DAY: {"day_number": 1, "completed": False, "tracks": []}},
        }
    )
    return repo


def _fake_day_view(plan_id: str) -> dict:
    return {
        "date": DAY,
        "plans": [
            {
                "plan_id": plan_id,
                "plan_name": plan_id,
                "completed": False,
                "tracks": [
                    {
                        "track_number": 1,
                        "plates_info": [
                            {
                                "plate_name": DAY_PLATE,
                                "length_m": 6.0,
                                "width_mm": 1200,
                                "qty": 1,
                                "load_code": 8,
                                "load_class": 800,
                                "kp_id": 1,
                            }
                        ],
                    }
                ],
            }
        ],
        "plans_count": 1,
        "total_tracks": 1,
    }


def _completion(db_path: str, monkeypatch, promises: PromiseService, plan_id: str):
    from app.services.production_completion_service import ProductionCompletionService

    monkeypatch.setattr(
        "app.services.production_completion_service.build_day_view_detail",
        lambda _date, **_kwargs: _fake_day_view(plan_id),
    )
    return ProductionCompletionService(
        db_path=db_path,
        plan_repository=_day_plan(db_path, plan_id),
        promise_service=promises,
    )


def _seed_day_plate(db_path: str, plan_id: str) -> None:
    seed_kp_offer(db_path, 1, customer_name="День", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name=DAY_PLATE,
        length_m=6.0,
        width_m=1.2,
        load_class=800,
        qty=1,
        status="в плане",
        plan_id=plan_id,
        day_number=1,
    )


def test_complete_day_with_defect_reopens_promise(tmp_path, monkeypatch) -> None:
    db_path = make_iso_db(tmp_path)
    _seed_day_plate(db_path, "plan-defect")
    _promise(db_path, kp_id=1, due=PAST, status="consumed", tracks=1)
    promises = _promises(db_path)
    result = _completion(db_path, monkeypatch, promises, "plan-defect").complete_day(
        plan_id="plan-defect",
        target_date=DAY,
        rejected_plates=[{"track_number": 1, "plate_index": 0, "qty": 1}],
    )

    assert result["completed"] is True
    assert result["rejected_returned"] == 1
    assert _plate_state(db_path, 1)[0] == "в производстве"
    assert _promise_state(db_path, 1)[:2] == ("active", PAST)
    assert _promise_state(db_path, 1)[3] != "overdue"


def test_complete_day_without_defect_calls_reconcile(tmp_path, monkeypatch) -> None:
    db_path = make_iso_db(tmp_path)
    _seed_day_plate(db_path, "plan-clean")
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)
    promises = _promises(db_path)
    result = _completion(db_path, monkeypatch, promises, "plan-clean").complete_day(
        plan_id="plan-clean",
        target_date=DAY,
    )

    assert result["completed"] is True
    assert result["moved_plates"] == 1
    assert _promise_state(db_path, 1)[0] == "consumed"
    assert _promise_state(db_path, 1)[1] == SLOT


def test_reconcile_failure_does_not_roll_back_day_close(tmp_path, monkeypatch) -> None:
    db_path = make_iso_db(tmp_path)
    _seed_day_plate(db_path, "plan-fail")
    _promise(db_path, kp_id=1, due=PAST, status="consumed", tracks=1)
    promises = _promises(db_path)
    calls: list[str] = []

    def boom(*_args, **_kwargs):
        calls.append("reconcile")
        raise RuntimeError("reconcile down")

    monkeypatch.setattr(promises, "reconcile", boom)
    result = _completion(db_path, monkeypatch, promises, "plan-fail").complete_day(
        plan_id="plan-fail",
        target_date=DAY,
        rejected_plates=[{"track_number": 1, "plate_index": 0, "qty": 1}],
    )

    assert calls == ["reconcile"]
    assert result["completed"] is True
    plan = PlanRepository(db_path=db_path).load_plan("plan-fail")
    assert plan["days"][DAY]["completed"] is True
    assert _plate_state(db_path, 1)[0] == "в производстве"


def test_recover_stuck_plates_reopens_promise(tmp_path) -> None:
    from pathlib import Path

    from app.core.settings import Settings
    from app.services.admin_service import AdminService

    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Застряла", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в плане",
        plan_id="plan-stuck",
    )
    _promise(db_path, kp_id=1, due=PAST, status="consumed", tracks=1)
    plans_dir = tmp_path / "plans"
    plans_dir.mkdir()
    archived = tmp_path / "archived"
    archived.mkdir()
    settings = Settings(
        app_secret_key="test-secret-key-for-pytest-must-be-32-chars-min",
        plita_db_path=Path(db_path),
        plans_dir=plans_dir,
        plans_metadata_path=tmp_path / "plans_metadata.json",
        current_plan_path=tmp_path / "current_plan.json",
        work_calendar_path=tmp_path / "work_calendar.json",
        archived_data_dir=archived,
    )
    promises = _promises(db_path)
    result = AdminService(
        settings=settings,
        plan_repository=PlanRepository(db_path=db_path),
        promise_service=promises,
    ).recover_stuck_plates()

    assert result.recovered_records == 1
    assert _plate_state(db_path, 1) == ("в производстве", None)
    assert _promise_state(db_path, 1)[:2] == ("active", PAST)
    assert _promise_state(db_path, 1)[3] != "overdue"


def test_settle_closes_zero_reserve_on_the_write_connection(tmp_path, monkeypatch) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Запись", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в плане",
        plan_id="plan-write",
    )
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)

    def forbid_r4(*_args, **_kwargs):
        raise AssertionError("R4 inside settle_plan_commit")

    monkeypatch.setattr("app.services.promise_service.check_issue", forbid_r4)
    promises = _promises(db_path)
    conn = sqlite3.connect(db_path)
    try:
        conn.execute("BEGIN")
        promises.settle_plan_commit(
            entered_kp_ids=[1],
            covered_weeks=[date(2026, 11, 30)],
            _external_conn=conn,
        )
        status = conn.execute(
            "SELECT status, risk_state FROM kp_promise WHERE kp_id = 1"
        ).fetchone()
        assert status == ("consumed", None)
        conn.rollback()
    finally:
        conn.close()

    assert _promise_state(db_path, 1)[0] == "active"


def test_settle_keeps_promise_when_production_meters_remain(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Остаток", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)
    _promises(db_path).settle_plan_commit(
        entered_kp_ids=[1],
        covered_weeks=[date(2026, 11, 30)],
    )
    assert _promise_state(db_path, 1)[0] == "active"
    assert _promise_state(db_path, 1)[2] != "plan_late"


def test_build_plan_reconciles_after_persist_and_skips_plan_late(tmp_path, monkeypatch) -> None:
    from core.production.dto import LoadResult, OptimizeResult, PersistResult
    from core.production.errors import PlanBuildError

    db_path = make_iso_db(tmp_path)
    service = ProductionPlanningService(plita_db_path=db_path, pb_db_path=db_path)
    order: list[str] = []
    load = LoadResult([], [], [], {}, {})
    opt = OptimizeResult(all_tracks_list=[{"items": []}])

    def pipeline(**_kwargs):
        return load, opt

    def fake_persist(*_args, **_kwargs):
        order.append("persist")
        return PersistResult(plan={"id": "plan-built", "days": {}}, stats={}, summary={})

    def spy_reconcile(_self, kp_ids=None, reason="", conn=None):
        order.append(f"reconcile:{kp_ids}:{reason}")
        assert "plan_late" not in reason

    monkeypatch.setattr(service, "run_planning_pipeline", pipeline)
    monkeypatch.setattr("app.services.production_planning_service.persist", fake_persist)
    monkeypatch.setattr(PromiseService, "reconcile", spy_reconcile)

    result = service.build_plan(start_date=DAY, tracks_count=3, filter_method="all")

    assert result["plan"]["id"] == "plan-built"
    assert order == ["persist", "reconcile:None:build_plan"]

    def failing_persist(*_args, **_kwargs):
        order.append("persist-fail")
        raise PlanBuildError("нет плит")

    monkeypatch.setattr(
        "app.services.production_planning_service.persist",
        failing_persist,
    )
    from app.services.production_planning_service import ProductionPlanBuildError

    with pytest.raises(ProductionPlanBuildError):
        service.build_plan(start_date=DAY, tracks_count=3, filter_method="all")
    assert order == ["persist", "reconcile:None:build_plan", "persist-fail"]


ADMIN = {"id": 7, "role": "admin", "username": "admin"}


def _terms(db_path: str, kp_id: int, terms: str | None = None) -> str | None:
    with sqlite3.connect(db_path) as conn:
        if terms is not None:
            conn.execute(
                "UPDATE KP_offers SET execution_terms = ? WHERE kp_id = ?",
                (terms, kp_id),
            )
            conn.commit()
        row = conn.execute(
            "SELECT execution_terms FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    return None if row is None else row[0]


def test_edit_keeps_date_and_names_one_blocker(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Правка", status="в работе")
    seed_kp_offer(db_path, 2, customer_name="Сосед", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=303.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    seed_plate(
        db_path,
        kp_id=2,
        plate_name="ПБ",
        length_m=303.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
        position_number=1,
    )
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)
    _promise(db_path, kp_id=2, due=SLOT, status="active", tracks=3, actor="8")
    _terms(db_path, 1, "02.12.2026")
    promises = _promises(db_path)

    check = promises.review_after_edit(1)

    assert _promise_state(db_path, 1)[1] == SLOT
    assert _terms(db_path, 1) == "02.12.2026"
    assert check["blocker"].startswith("Мешает: КП Сосед")
    assert "02.12" in check["blocker"]
    assert "Правка" not in check["blocker"]
    with sqlite3.connect(db_path) as conn:
        kinds = [row[0] for row in conn.execute("SELECT kind FROM notifications")]
    assert "promised_date_shifted" not in kinds


def test_edit_check_error_does_not_fail_the_save(tmp_path, monkeypatch) -> None:
    from app.services.commercial_draft_lifecycle import recalc_promise_after_edit

    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Правка", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=303.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)
    _terms(db_path, 1, "02.12.2026")

    def boom(*_args, **_kwargs):
        raise RuntimeError("check down")

    monkeypatch.setattr("app.services.promise_service.check_issue", boom)
    result = recalc_promise_after_edit(db_path, 1)

    assert result["needs_review"] is True
    assert result["message"] == "срок требует проверки"
    assert _promise_state(db_path, 1)[1] == SLOT
    assert _terms(db_path, 1) == "02.12.2026"
    with sqlite3.connect(db_path) as conn:
        flag = conn.execute(
            "SELECT needs_review FROM kp_promise WHERE kp_id = 1"
        ).fetchone()[0]
    assert int(flag) == 1


def test_reschedule_writes_date_and_terms_together(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Перенос", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)
    _terms(db_path, 1, "02.12.2026")
    promises = _promises(db_path)
    from app.services.promise_service import PromiseNoRoomError

    with pytest.raises(PromiseNoRoomError):
        promises.reschedule_promise(1, date(2026, 12, 5), user=ADMIN)
    assert _promise_state(db_path, 1)[1] == SLOT
    assert _terms(db_path, 1) == "02.12.2026"

    promises.reschedule_promise(1, date(2026, 12, 4), user=ADMIN)
    assert _promise_state(db_path, 1)[1] == "2026-12-04"
    assert _terms(db_path, 1) == "04.12.2026"


def test_keep_sets_capacity_without_moving_the_date(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Оставить", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)
    promises = _promises(db_path)
    promises.keep_promise_date(1, user=ADMIN)
    promises.keep_promise_date(1, user=ADMIN)

    assert _promise_state(db_path, 1)[1] == SLOT
    assert _promise_state(db_path, 1)[2] == "capacity"
    with sqlite3.connect(db_path) as conn:
        notes = conn.execute("SELECT kind FROM notifications").fetchall()
    assert notes == [("promise_at_risk",)]


def _saved_plan(day: str, kp_id: int = 1) -> dict:
    return {
        "id": "plan-saved",
        "days": {
            day: {
                "tracks": [
                    {"items": [{"kp_id": kp_id, "kp_plate_id": 1, "plate_name": "ПБ"}]}
                ]
            }
        },
    }


def test_saved_plan_later_than_promise_sets_plan_late(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Позже", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)
    promises = _promises(db_path)
    promises.apply_saved_plan_lateness(_saved_plan("2026-12-04"))
    promises.apply_saved_plan_lateness(_saved_plan("2026-12-04"))

    assert _promise_state(db_path, 1)[1] == SLOT
    assert _promise_state(db_path, 1)[2] == "plan_late"
    assert promises.promise_card_label(1) == "в плане позже даты"
    with sqlite3.connect(db_path) as conn:
        notes = conn.execute("SELECT kind FROM notifications").fetchall()
    assert notes == [("promise_at_risk",)]


def test_saved_plan_not_later_has_no_late_label(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Вовремя", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    _promise(db_path, kp_id=1, due=SLOT, status="active", tracks=1)
    promises = _promises(db_path)
    promises.apply_saved_plan_lateness(_saved_plan(SLOT))

    assert _promise_state(db_path, 1)[1] == SLOT
    assert _promise_state(db_path, 1)[2] != "plan_late"
    assert promises.promise_card_label(1) != "в плане позже даты"


def test_card_reads_past_threat_and_hides_it_when_reserve_is_zero(tmp_path) -> None:
    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Прошло", status="в работе")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    _promise(db_path, kp_id=1, due=PAST, status="active", tracks=1)
    promises = _promises(db_path)

    assert promises.promise_card_label(1) == "срок под угрозой"
    assert _promise_state(db_path, 1)[3] != "overdue"

    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE kp_plates SET status = 'На СГП' WHERE kp_id = 1"
        )
        conn.commit()
    assert promises.promise_card_label(1) is None


def test_plan_commit_signature_and_file_stay_put() -> None:
    import inspect
    from pathlib import Path

    from core.plan_commit import commit_plan_plates

    params = list(inspect.signature(commit_plan_plates).parameters)
    assert params[-2:] == ["settle_fn", "_external_conn"]
    text = Path("core/plan_commit.py").read_text(encoding="utf-8")
    assert ".reconcile(" not in text
    assert "plan_late" not in text
