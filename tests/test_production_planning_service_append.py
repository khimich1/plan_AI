"""Оркестрация дописи. Оптимизатор подменяется готовыми дорожками."""

from __future__ import annotations

import json
import sqlite3

import pytest

from app.planning.plan_distribution import AppendWriteError
from app.repositories.plan_errors import PlanVersionConflict
from app.repositories.plan_repository import PlanRepository
from app.services.production_planning_service import ProductionPlanningService
from app.services.production_service import ProductionService
from app.services.promise_service import PromiseService
from core import kp_db

PLAN_ID = "plan-append"
DAY = "2026-12-02"
PLATE = "Плита 1"


def _db(tmp_path) -> str:
    path = str(tmp_path / "plita.db")
    kp_db.init_schema(path)
    PlanRepository(path)
    return path


def _seed_plate(conn, *, name: str, position: int, status: str = "в производстве") -> None:
    conn.execute(
        "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-12-01') "
        "ON CONFLICT(kp_id) DO NOTHING"
    )
    conn.execute(
        """
        INSERT INTO kp_plates (
            kp_id, position_number, plate_name, length_m, width_m,
            load_class, qty, status
        ) VALUES (1, ?, ?, 6.0, 1.2, 800, 1, ?)
        """,
        (position, name, status),
    )


def _plan(db_path: str, *, label: str | None = None, length: float = 90.0) -> None:
    item = {
        "length": length,
        "width": 1200,
        "mode": "solid",
        "kp_id": 9,
        "plate_name": "хвост",
        "load_code": 8,
        "reinforcement": 10,
        "concrete_grade": "М400",
        "kp_plate_id": 1,
    }
    track = {"items": [item], "label": label} if label else {"items": [item]}
    PlanRepository(db_path).create(
        {
            "id": PLAN_ID,
            "name": "План",
            "created_at": "2026-12-01 10:00:00",
            "start_date": DAY,
            "tracks_count": 3,
            "days": {
                DAY: {
                    "date": DAY,
                    "day_number": 1,
                    "tracks": [track],
                    "saved_tracks_count": 1,
                    "total_tracks_count": 3,
                    "completed": False,
                }
            },
            "orders_2d": [],
            "optimization_result": {"marker": "old"},
            "completed_days": [],
            "plate_lookup_exact": {},
            "plate_lookup_by_length": {},
        }
    )


def _service(db_path: str) -> ProductionPlanningService:
    return ProductionPlanningService(
        plita_db_path=db_path,
        pb_db_path=db_path,
        plan_repository=PlanRepository(db_path),
    )


def _track(name: str, length: float = 20.0) -> dict:
    return {
        "items": [
            {
                "length": length,
                "width": 1200,
                "mode": "solid",
                "kp_id": 1,
                "plate_name": name,
                "load_code": 8,
                "reinforcement": 10,
                "concrete_grade": "М400",
            }
        ]
    }


def _bind(service, tracks_for_call):
    calls = {"n": 0, "order": None}

    def fake(orders_2d, layout_reinforcement_order="asc"):
        calls["n"] += 1
        calls["order"] = layout_reinforcement_order
        index = min(calls["n"], len(tracks_for_call)) - 1
        return tracks_for_call[index]

    service._append_new_tracks = fake
    return calls


def _append(service, **kwargs):
    payload = {
        "plan_id": PLAN_ID,
        "expected_version": 1,
        "fill_targets": [{"date": DAY, "tracks": 1}],
        "orders_2d": [{"kp_id": 1, "plate_name": PLATE, "qty": 1}],
        "layout_reinforcement_order": "desc",
    }
    payload.update(kwargs)
    return service.append_to_plan(**payload)


def test_live_tail_without_answer_does_not_run_optimizer(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    service = _service(db_path)
    calls = _bind(service, [[_track(PLATE)]])
    result = _append(service, tail_top_up=None)
    assert result["status"] == "needs_tail_answer"
    assert result["tail"]["date"] == DAY
    assert calls["n"] == 0
    assert "token" not in json.dumps(result)
    assert PlanRepository(db_path).get(PLAN_ID)["version"] == 1


def test_false_answer_keeps_the_tail_and_writes_new_tracks(tmp_path, monkeypatch):
    db_path = _db(tmp_path)
    _plan(db_path)
    with sqlite3.connect(db_path) as conn:
        _seed_plate(conn, name=PLATE, position=1)
        conn.commit()
    service = _service(db_path)
    calls = _bind(service, [[_track(PLATE)]])
    late = []
    monkeypatch.setattr(PromiseService, "apply_saved_plan_lateness", lambda self, plan: late.append(plan))
    result = _append(service, tail_top_up=False)
    assert result["status"] == "written"
    assert calls["n"] == 1
    assert calls["order"] == "desc"
    saved = PlanRepository(db_path).get(PLAN_ID)
    tail_items = saved["payload"]["days"][DAY]["tracks"][0]["items"]
    assert [item["plate_name"] for item in tail_items] == ["хвост"]
    assert saved["payload"]["days"][DAY]["tracks"][1]["items"][0]["plate_name"] == PLATE
    assert saved["payload"]["optimization_result"] == {"marker": "old"}
    assert late == []


def test_zero_moved_plates_wait_for_confirm_and_then_write_the_same_snapshot(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    with sqlite3.connect(db_path) as conn:
        _seed_plate(conn, name=PLATE, position=1)
        conn.commit()
    service = _service(db_path)
    calls = _bind(service, [[_track(PLATE)], [_track("Другая")]])
    preview = _append(service, tail_top_up=True)
    assert preview["status"] == "needs_confirm"
    assert preview["top_up"]["moved_plates"] == 0
    assert calls["n"] == 1
    assert PlanRepository(db_path).get(PLAN_ID)["version"] == 1

    written = _append(
        service,
        tail_top_up=True,
        confirm={"not_fit_plates": preview["not_fit"]["plates"] if preview.get("not_fit") else 0, "moved_plates": 0},
    )
    assert written["status"] == "written"
    assert calls["n"] == 1
    saved = PlanRepository(db_path).get(PLAN_ID)
    assert saved["payload"]["days"][DAY]["tracks"][1]["items"][0]["plate_name"] == PLATE
    assert saved["payload"]["days"][DAY]["tracks"][0]["items"][0]["plate_name"] == "хвост"


def test_failed_cheap_check_discards_snapshot_and_does_not_write(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    with sqlite3.connect(db_path) as conn:
        _seed_plate(conn, name=PLATE, position=1)
        conn.commit()
    service = _service(db_path)
    calls = _bind(service, [[_track(PLATE)], [_track("Другая")]])
    preview = _append(service, tail_top_up=True)
    assert preview["status"] == "needs_confirm"

    repository = PlanRepository(db_path)
    stored = repository.get(PLAN_ID)
    payload = stored["payload"]
    payload["days"][DAY]["tracks"][0]["items"][0]["length"] = 95
    raw = json.dumps(payload, ensure_ascii=False)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE production_plans SET payload_json = ? WHERE id = ?",
            (raw, PLAN_ID),
        )
        conn.commit()

    again = _append(
        service,
        tail_top_up=True,
        confirm={"not_fit_plates": 0, "moved_plates": 0},
    )
    assert again["status"] == "needs_confirm"
    assert calls["n"] == 2
    saved = PlanRepository(db_path).get(PLAN_ID)
    assert saved["version"] == 1
    assert len(saved["payload"]["days"][DAY]["tracks"]) == 1


def test_stale_version_before_preview_does_not_run_optimizer(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    service = _service(db_path)
    calls = _bind(service, [[_track(PLATE)]])
    with pytest.raises(PlanVersionConflict):
        _append(service, expected_version=9, tail_top_up=False)
    assert calls["n"] == 0


def test_missing_version_fill_or_plates_is_422(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    service = _service(db_path)
    calls = _bind(service, [[_track(PLATE)]])
    with pytest.raises(AppendWriteError):
        _append(service, expected_version=None, tail_top_up=False)
    with pytest.raises(AppendWriteError):
        _append(service, fill_targets=None, tail_top_up=False)
    with pytest.raises(AppendWriteError):
        _append(service, orders_2d=[], tail_top_up=False)
    with pytest.raises(AppendWriteError):
        _append(
            service,
            fill_targets=[{"date": "2026-12-01", "tracks": 1}],
            tail_top_up=False,
        )
    assert calls["n"] == 0


def test_rescue_track_is_not_a_tail_and_new_tracks_can_be_written(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path, label="РЕСКЬЮ", length=50)
    with sqlite3.connect(db_path) as conn:
        _seed_plate(conn, name=PLATE, position=1)
        conn.commit()
    service = _service(db_path)
    calls = _bind(service, [[_track(PLATE)]])
    result = _append(service, tail_top_up=None)
    assert result["status"] == "written"
    assert calls["n"] == 1
    assert "РЕСКЬЮ" in (result.get("top_up_skipped_reason") or "")
    saved = PlanRepository(db_path).get(PLAN_ID)
    assert saved["payload"]["days"][DAY]["tracks"][0]["items"][0]["plate_name"] == "хвост"
    assert saved["payload"]["days"][DAY]["tracks"][1]["items"][0]["plate_name"] == PLATE


MIXED_DAY = "2026-12-04"


def _side_plan(db_path: str, plan_id: str, *, completed: bool, created_at: str) -> None:
    PlanRepository(db_path).create(
        {
            "id": plan_id,
            "name": plan_id,
            "created_at": created_at,
            "start_date": MIXED_DAY,
            "tracks_count": 1,
            "days": {
                MIXED_DAY: {
                    "date": MIXED_DAY,
                    "day_number": 2,
                    "tracks": [{"items": [{"length": 40.0, "kp_id": 9, "plate_name": plan_id}]}],
                    "saved_tracks_count": 1,
                    "total_tracks_count": 3,
                    "completed": completed,
                }
            },
            "orders_2d": [],
            "optimization_result": {},
            "completed_days": [2] if completed else [],
            "plate_lookup_exact": {},
            "plate_lookup_by_length": {},
        }
    )


def test_mixed_day_accepts_the_remaining_slot(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    _side_plan(db_path, "plan-done", completed=True, created_at="2026-12-02 10:00:00")
    _side_plan(db_path, "plan-open", completed=False, created_at="2026-12-03 10:00:00")
    with sqlite3.connect(db_path) as conn:
        _seed_plate(conn, name=PLATE, position=1)
        conn.commit()
    service = _service(db_path)
    _bind(service, [[_track(PLATE)]])

    result = _append(
        service,
        fill_targets=[{"date": MIXED_DAY, "tracks": 1}],
        tail_top_up=False,
    )

    assert result["status"] == "written"
    saved = PlanRepository(db_path).get(PLAN_ID)
    assert saved["payload"]["days"][MIXED_DAY]["tracks"][0]["items"][0]["plate_name"] == PLATE
    assert saved["payload"]["days"][DAY]["completed"] is False


def test_wholly_closed_day_still_rejects_append(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    _side_plan(db_path, "plan-done", completed=True, created_at="2026-12-02 10:00:00")
    with sqlite3.connect(db_path) as conn:
        _seed_plate(conn, name=PLATE, position=1)
        conn.commit()
    service = _service(db_path)
    _bind(service, [[_track(PLATE)]])

    with pytest.raises(AppendWriteError, match="Слоты в закрытый день"):
        _append(
            service,
            fill_targets=[{"date": MIXED_DAY, "tracks": 1}],
            tail_top_up=False,
        )
    assert PlanRepository(db_path).get(PLAN_ID)["version"] == 1


OTHER_DAY = "2026-12-03"


def _start(service, **kwargs):
    payload = {
        "fill_targets": [{"date": DAY, "tracks": 1}],
        "orders_2d": [{"kp_id": 1, "plate_name": PLATE, "qty": 1}],
        "layout_reinforcement_order": "desc",
        "tail_top_up": True,
    }
    payload.update(kwargs)
    return service.start_plan(**payload)


def test_start_on_empty_db_writes_tracks_only_on_fill_dates(tmp_path):
    db_path = _db(tmp_path)
    with sqlite3.connect(db_path) as conn:
        _seed_plate(conn, name=PLATE, position=1)
        _seed_plate(conn, name="Плита 2", position=2)
        conn.commit()
    service = _service(db_path)
    _bind(service, [[_track(PLATE), _track("Плита 2")]])
    result = _start(
        service,
        fill_targets=[
            {"date": DAY, "tracks": 1},
            {"date": OTHER_DAY, "tracks": 1},
        ],
        orders_2d=[
            {"kp_id": 1, "plate_name": PLATE, "qty": 1},
            {"kp_id": 1, "plate_name": "Плита 2", "qty": 1},
        ],
    )
    assert result["status"] == "written"
    assert result["plan_id"]
    assert result["version"] == 2
    plans = PlanRepository(db_path).list_all_plans()
    assert len(plans) == 1
    assert plans[0]["id"] == result["plan_id"]
    assert set(plans[0]["days"]) == {DAY, OTHER_DAY}
    assert plans[0]["days"][DAY]["tracks"][0]["items"][0]["plate_name"] == PLATE
    assert plans[0]["days"][OTHER_DAY]["tracks"][0]["items"][0]["plate_name"] == "Плита 2"


def test_second_start_reuses_the_empty_plan(tmp_path):
    db_path = _db(tmp_path)
    service = _service(db_path)
    _bind(service, [[_track(PLATE), _track(PLATE)], [_track(PLATE), _track(PLATE)]])
    first = _start(service, tail_top_up=None)
    assert first["status"] == "needs_confirm"
    assert first["version"] == 1
    saved = PlanRepository(db_path).get(first["plan_id"])
    assert saved["version"] == 1
    assert not any(
        (day.get("tracks") or [])
        for day in (saved["payload"].get("days") or {}).values()
        if isinstance(day, dict)
    )

    second = _start(service, tail_top_up=None)
    assert second["plan_id"] == first["plan_id"]
    assert second["version"] == 1
    assert len(PlanRepository(db_path).list_all_plans()) == 1


def test_start_appends_into_the_plan_that_already_has_tracks(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    with sqlite3.connect(db_path) as conn:
        _seed_plate(conn, name=PLATE, position=1)
        conn.commit()
    service = _service(db_path)
    _bind(service, [[_track(PLATE)]])
    result = _start(service, tail_top_up=False)
    assert result["status"] == "written"
    assert result["plan_id"] == PLAN_ID
    assert result["version"] == 2
    plans = PlanRepository(db_path).list_all_plans()
    assert [plan["id"] for plan in plans] == [PLAN_ID]
    saved = PlanRepository(db_path).get(PLAN_ID)
    assert len(saved["payload"]["days"][DAY]["tracks"]) == 2
    assert set(saved["payload"]["days"]) == {DAY}


def test_production_service_delegates_append(tmp_path):
    db_path = _db(tmp_path)
    _plan(db_path)
    planning = _service(db_path)
    seen = {}

    def fake(**kwargs):
        seen.update(kwargs)
        return {"status": "needs_tail_answer"}

    planning.append_to_plan = fake
    service = ProductionService(
        plan_repository=PlanRepository(db_path),
        planning_service=planning,
        kp_repository=type("Kp", (), {"db_path": db_path})(),
    )
    result = service.append_to_plan(plan_id=PLAN_ID, expected_version=1)
    assert result["status"] == "needs_tail_answer"
    assert seen["plan_id"] == PLAN_ID
