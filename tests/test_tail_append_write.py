"""Запись дописи в тот же документ. Оптимизатор подменяется снимком."""

from __future__ import annotations

import inspect
import sqlite3
from datetime import date

import pytest

from app.planning.plan_distribution import AppendWriteError, append_preview_to_plan
from app.repositories.plan_errors import PlanVersionConflict
from app.repositories.plan_repository import PlanRepository
from app.services.promise_service import PromiseService
from core import kp_db
from core.plan_commit import commit_plan_plates
from core.production.promise_buckets import iso_week_start

PLAN_ID = "plan-append"
TAIL_DAY = "2026-12-02"
NEXT_DAY = "2026-12-03"
CLOSED_DAY = "2026-12-01"
OLD_NAME = "ПБ 60-12-8п"
TAIL_NAME = "ПБ 30-12-8п"
CUT_NAME = "ПБ 20-12-8п"
LEFT_OUT = "ПБ 15-12-8п"


def _db(tmp_path) -> str:
    path = str(tmp_path / "plita.db")
    kp_db.init_schema(path)
    PlanRepository(path)
    return path


def _offer(conn: sqlite3.Connection, kp_id: int) -> None:
    conn.execute(
        "INSERT INTO KP_offers (kp_id, creation_date) VALUES (?, ?) "
        "ON CONFLICT(kp_id) DO NOTHING",
        (kp_id, "2026-12-01"),
    )


def _plate(
    conn: sqlite3.Connection,
    *,
    kp_id: int,
    plate_name: str,
    position: int,
    status: str,
    plan_id: str | None = None,
    day_number: int | None = None,
) -> int:
    _offer(conn, kp_id)
    cursor = conn.execute(
        """
        INSERT INTO kp_plates (
            kp_id, position_number, plate_name, length_m, width_m,
            load_class, qty, status, plan_id, day_number
        ) VALUES (?, ?, ?, 6.0, 1.2, 800, 1, ?, ?, ?)
        """,
        (kp_id, position, plate_name, status, plan_id, day_number),
    )
    return int(cursor.lastrowid)


def _item(kp_id: int, plate_name: str, **extra) -> dict:
    item = {
        "length": 6.0,
        "width": 1200,
        "mode": "solid",
        "kp_id": kp_id,
        "plate_name": plate_name,
        "load_code": 8,
        "concrete_grade": "М400",
    }
    item.update(extra)
    return item


def _seed(db_path: str) -> int:
    repository = PlanRepository(db_path)
    with sqlite3.connect(db_path) as conn:
        old_id = _plate(
            conn,
            kp_id=1,
            plate_name=OLD_NAME,
            position=1,
            status="в плане",
            plan_id=PLAN_ID,
            day_number=1,
        )
        _plate(conn, kp_id=1, plate_name=OLD_NAME, position=2, status="в производстве")
        _plate(conn, kp_id=2, plate_name=TAIL_NAME, position=1, status="в производстве")
        _plate(conn, kp_id=3, plate_name=CUT_NAME, position=1, status="в производстве")
        _plate(conn, kp_id=4, plate_name=LEFT_OUT, position=1, status="в производстве")
        conn.commit()
    old_item = _item(1, OLD_NAME, kp_plate_id=old_id)
    repository.create(
        {
            "id": PLAN_ID,
            "name": "План",
            "created_at": "2026-12-01 10:00:00",
            "start_date": CLOSED_DAY,
            "tracks_count": 3,
            "days": {
                CLOSED_DAY: {
                    "date": CLOSED_DAY,
                    "day_number": 0,
                    "tracks": [{"items": [_item(9, "закрытая")]}],
                    "saved_tracks_count": 1,
                    "total_tracks_count": 3,
                    "completed": True,
                },
                TAIL_DAY: {
                    "date": TAIL_DAY,
                    "day_number": 1,
                    "tracks": [{"items": [old_item], "length": 90.0}],
                    "saved_tracks_count": 1,
                    "total_tracks_count": 3,
                    "completed": False,
                },
            },
            "plate_lookup_exact": {"old": [1]},
            "plate_lookup_by_length": {},
            "orders_2d": [{"kp_id": 1, "plate_name": OLD_NAME, "qty": 1}],
            "optimization_result": {"marker": "old"},
            "completed_days": [],
        }
    )
    return old_id


def _snapshot() -> dict:
    cut = _item(3, CUT_NAME)
    root = _item(1, OLD_NAME, secondary_cuts=[cut])
    return {
        "tail": {
            "date": TAIL_DAY,
            "track_index": 0,
            "items": [_item(2, TAIL_NAME)],
        },
        "new_tracks_by_day": {
            NEXT_DAY: [{"items": [root], "length": 12.0}],
        },
        "orders_2d": [
            {"kp_id": 2, "plate_name": TAIL_NAME, "qty": 1},
            {"kp_id": 1, "plate_name": OLD_NAME, "qty": 1},
            {"kp_id": 3, "plate_name": CUT_NAME, "qty": 1},
            {"kp_id": 4, "plate_name": LEFT_OUT, "qty": 1},
        ],
        "plate_lookup_exact": {"new": [2]},
        "plate_lookup_by_length": {"6": [2]},
        "free_slots": {TAIL_DAY: 2, NEXT_DAY: 3},
    }


def _statuses(db_path: str, plate_name: str) -> list[tuple]:
    with sqlite3.connect(db_path) as conn:
        return conn.execute(
            """
            SELECT status, plan_id, day_number, id
            FROM kp_plates WHERE plate_name = ? ORDER BY id
            """,
            (plate_name,),
        ).fetchall()


def test_commit_without_added_plates_still_marks_the_whole_optimizer_result(tmp_path):
    db_path = _db(tmp_path)
    with sqlite3.connect(db_path) as conn:
        _plate(conn, kp_id=1, plate_name=OLD_NAME, position=1, status="в производстве")
        _plate(conn, kp_id=1, plate_name=OLD_NAME, position=2, status="в производстве")
        conn.commit()
    first = _item(1, OLD_NAME, production_day=1)
    second = _item(1, OLD_NAME, production_day=1)
    commit_plan_plates(
        plan_id=PLAN_ID,
        orders_2d=[{"kp_id": 1, "plate_name": OLD_NAME, "qty": 2}],
        optimization_result={
            "plate_assignments": [
                {"source": "primary", "kp_id": 1, "plate_name": OLD_NAME},
                {"source": "primary", "kp_id": 1, "plate_name": OLD_NAME},
            ]
        },
        all_tracks_list=[],
        db_path=db_path,
        tracks_by_day={TAIL_DAY: [{"production_day": 1, "items": [first, second]}]},
        day_number_by_date={TAIL_DAY: 1},
    )
    assert first.get("kp_plate_id")
    assert second.get("kp_plate_id")
    assert len(_statuses(db_path, OLD_NAME)) == 2
    assert all(row[0] == "в плане" for row in _statuses(db_path, OLD_NAME))


def test_added_plates_marks_only_those_plates(tmp_path):
    db_path = _db(tmp_path)
    with sqlite3.connect(db_path) as conn:
        old_id = _plate(
            conn,
            kp_id=1,
            plate_name=OLD_NAME,
            position=1,
            status="в плане",
            plan_id=PLAN_ID,
            day_number=1,
        )
        _plate(conn, kp_id=1, plate_name=OLD_NAME, position=2, status="в производстве")
        conn.commit()
    old_item = _item(1, OLD_NAME, kp_plate_id=old_id, production_day=1)
    added = _item(1, OLD_NAME, production_day=2)
    commit_plan_plates(
        plan_id=PLAN_ID,
        orders_2d=[{"kp_id": 1, "plate_name": OLD_NAME, "qty": 2}],
        optimization_result={
            "plate_assignments": [
                {"source": "primary", "kp_id": 1, "plate_name": OLD_NAME},
                {"source": "primary", "kp_id": 1, "plate_name": OLD_NAME},
            ]
        },
        all_tracks_list=[],
        db_path=db_path,
        tracks_by_day={
            TAIL_DAY: [{"production_day": 1, "items": [old_item]}],
            NEXT_DAY: [{"production_day": 2, "items": [added]}],
        },
        added_plates=[added],
    )
    assert old_item["kp_plate_id"] == old_id
    assert added["kp_plate_id"] not in (None, old_id)
    rows = _statuses(db_path, OLD_NAME)
    assert rows[0] == ("в плане", PLAN_ID, 1, old_id)
    assert rows[1][0] == "в плане"
    assert rows[1][2] == 2
    assert rows[1][3] == added["kp_plate_id"]


def test_settle_fn_signature_is_unchanged():
    signature = inspect.signature(commit_plan_plates)
    assert signature.parameters["added_plates"].default is None
    assert list(signature.parameters).index("settle_fn") < list(signature.parameters).index(
        "added_plates"
    )


def test_same_day_tail_plates_are_marked_when_new_tracks_share_that_day(tmp_path):
    """Хвост и новые дорожки одного дня оба уходят из «в производстве»."""
    db_path = _db(tmp_path)
    old_id = _seed(db_path)
    snapshot = _snapshot()
    snapshot["new_tracks_by_day"] = {
        TAIL_DAY: [{"items": [_item(1, OLD_NAME)], "length": 12.0}],
    }
    snapshot["free_slots"] = {TAIL_DAY: 2}

    written = append_preview_to_plan(
        repository=PlanRepository(db_path),
        db_path=db_path,
        plan_id=PLAN_ID,
        expected_version=1,
        snapshot=snapshot,
    )

    day = written["plan"]["days"][TAIL_DAY]
    assert [item["plate_name"] for item in day["tracks"][0]["items"]] == [OLD_NAME, TAIL_NAME]
    assert len(day["tracks"]) == 2
    assert day["tracks"][1]["items"][0]["plate_name"] == OLD_NAME

    tail_row = _statuses(db_path, TAIL_NAME)[0]
    assert tail_row[0] == "в плане"
    assert tail_row[1] == PLAN_ID
    assert tail_row[2] == 1

    added_row = _statuses(db_path, OLD_NAME)[1]
    assert added_row[0] == "в плане"
    assert added_row[1] == PLAN_ID
    assert added_row[2] == 1
    assert _statuses(db_path, OLD_NAME)[0] == ("в плане", PLAN_ID, 1, old_id)


def test_append_writes_snapshot_into_the_same_plan(tmp_path, monkeypatch):
    db_path = _db(tmp_path)
    old_id = _seed(db_path)
    late = []
    monkeypatch.setattr(
        PromiseService,
        "apply_saved_plan_lateness",
        lambda self, plan: late.append(plan),
    )
    seen = {}

    def settle_fn(*, entered_kp_ids, covered_weeks, _external_conn):
        seen["ids"] = set(entered_kp_ids)
        seen["weeks"] = covered_weeks
        seen["conn"] = _external_conn

    repository = PlanRepository(db_path)
    written = append_preview_to_plan(
        repository=repository,
        db_path=db_path,
        plan_id=PLAN_ID,
        expected_version=1,
        snapshot=_snapshot(),
        settle_fn=settle_fn,
    )
    assert written["plan"]["id"] == PLAN_ID
    assert written["version"] == 2
    assert written["plan"]["optimization_result"] == {"marker": "old"}
    assert written["plan"]["completed_days"] == []
    assert written["plan"]["days"][CLOSED_DAY]["tracks"][0]["items"][0]["plate_name"] == "закрытая"
    assert written["plan"]["days"][CLOSED_DAY]["completed"] is True

    tail_track = written["plan"]["days"][TAIL_DAY]["tracks"][0]
    tail_items = tail_track["items"]
    assert tail_items[0]["kp_plate_id"] == old_id
    assert tail_items[1]["plate_name"] == TAIL_NAME
    assert tail_items[1]["kp_plate_id"]
    assert tail_track["length"] == 12.0
    assert written["plan"]["days"][TAIL_DAY]["saved_tracks_count"] == 1

    new_day = written["plan"]["days"][NEXT_DAY]
    assert new_day["day_number"] == 2
    assert new_day["saved_tracks_count"] == 1
    assert "total_tracks_count" in new_day
    root = new_day["tracks"][0]["items"][0]
    assert root["kp_plate_id"]
    assert root["kp_plate_id"] != old_id
    assert root["secondary_cuts"][0]["kp_plate_id"]
    assert root["secondary_cuts"][0]["kp_plate_id"] != root["kp_plate_id"]

    names = [order["plate_name"] for order in written["plan"]["orders_2d"]]
    assert LEFT_OUT not in names
    assert TAIL_NAME in names
    assert written["plan"]["plate_lookup_exact"]["old"] == [1]
    assert written["plan"]["plate_lookup_exact"]["new"] == [2]
    assert "integrity" in written["plan"]

    old_rows = _statuses(db_path, OLD_NAME)
    assert old_rows[0] == ("в плане", PLAN_ID, 1, old_id)
    assert old_rows[1][2] == 2
    left_out = _statuses(db_path, LEFT_OUT)
    assert left_out[0][0] == "в производстве"
    assert left_out[0][1] is None
    assert left_out[0][2] is None

    assert seen["ids"] == {1, 2, 3}
    assert seen["weeks"] == (iso_week_start(date.fromisoformat(TAIL_DAY)),)
    assert seen["conn"] is not None
    assert late == []


def test_missing_expected_version_does_not_read_a_substitute(tmp_path):
    db_path = _db(tmp_path)
    _seed(db_path)
    with pytest.raises(AppendWriteError):
        append_preview_to_plan(
            repository=PlanRepository(db_path),
            db_path=db_path,
            plan_id=PLAN_ID,
            expected_version=None,
            snapshot=_snapshot(),
        )
    loaded = PlanRepository(db_path).get(PLAN_ID)
    assert loaded is not None
    assert loaded["version"] == 1
    assert len(loaded["payload"]["days"][TAIL_DAY]["tracks"][0]["items"]) == 1
    assert _statuses(db_path, TAIL_NAME)[0][0] == "в производстве"


def test_stale_expected_version_rolls_back_nothing_new(tmp_path):
    db_path = _db(tmp_path)
    _seed(db_path)
    repository = PlanRepository(db_path)
    stored = repository.get(PLAN_ID)
    assert stored is not None
    repository.save(stored["payload"], expected_version=1)
    with pytest.raises(PlanVersionConflict):
        append_preview_to_plan(
            repository=repository,
            db_path=db_path,
            plan_id=PLAN_ID,
            expected_version=1,
            snapshot=_snapshot(),
        )
    loaded = repository.get(PLAN_ID)
    assert loaded is not None
    assert loaded["version"] == 2
    assert len(loaded["payload"]["days"][TAIL_DAY]["tracks"][0]["items"]) == 1
    assert _statuses(db_path, TAIL_NAME)[0][0] == "в производстве"


def test_second_writer_with_the_same_version_is_rejected(tmp_path):
    db_path = _db(tmp_path)
    _seed(db_path)
    repository = PlanRepository(db_path)
    append_preview_to_plan(
        repository=repository,
        db_path=db_path,
        plan_id=PLAN_ID,
        expected_version=1,
        snapshot=_snapshot(),
    )
    with pytest.raises(PlanVersionConflict):
        append_preview_to_plan(
            repository=repository,
            db_path=db_path,
            plan_id=PLAN_ID,
            expected_version=1,
            snapshot=_snapshot(),
        )
    loaded = repository.get(PLAN_ID)
    assert loaded is not None
    assert loaded["version"] == 2
    assert len(loaded["payload"]["days"][NEXT_DAY]["tracks"]) == 1
    assert len(_statuses(db_path, TAIL_NAME)) == 1


def test_save_failure_returns_added_plates_to_production(tmp_path):
    db_path = _db(tmp_path)
    _seed(db_path)
    repository = PlanRepository(db_path)

    def fail_save(*args, **kwargs):
        raise RuntimeError("обрыв записи")

    repository.save = fail_save
    with pytest.raises(RuntimeError, match="обрыв записи"):
        append_preview_to_plan(
            repository=repository,
            db_path=db_path,
            plan_id=PLAN_ID,
            expected_version=1,
            snapshot=_snapshot(),
        )
    loaded = PlanRepository(db_path).get(PLAN_ID)
    assert loaded is not None
    assert loaded["version"] == 1
    assert _statuses(db_path, TAIL_NAME)[0][0] == "в производстве"
    assert _statuses(db_path, OLD_NAME)[1][0] == "в производстве"


def test_changed_free_slots_write_nothing(tmp_path):
    db_path = _db(tmp_path)
    _seed(db_path)
    PlanRepository(db_path).create(
        {
            "id": "plan-other",
            "name": "Другой",
            "created_at": "2026-12-01 11:00:00",
            "start_date": NEXT_DAY,
            "tracks_count": 3,
            "days": {
                NEXT_DAY: {
                    "date": NEXT_DAY,
                    "day_number": 1,
                    "tracks": [{}, {}, {}],
                    "saved_tracks_count": 3,
                    "total_tracks_count": 3,
                    "completed": False,
                }
            },
            "orders_2d": [],
            "optimization_result": {},
            "completed_days": [],
        }
    )
    with pytest.raises(AppendWriteError):
        append_preview_to_plan(
            repository=PlanRepository(db_path),
            db_path=db_path,
            plan_id=PLAN_ID,
            expected_version=1,
            snapshot=_snapshot(),
        )
    loaded = PlanRepository(db_path).get(PLAN_ID)
    assert loaded is not None
    assert loaded["version"] == 1
    assert NEXT_DAY not in loaded["payload"]["days"]
    assert _statuses(db_path, TAIL_NAME)[0][0] == "в производстве"
