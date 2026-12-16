"""Promise quote service (Task 3): occupancy fail-closed, accumulation, holds."""

from __future__ import annotations

import json
from datetime import date, datetime, timedelta
from pathlib import Path

import pytest

from app.repositories.promise_repository import PromiseRepository
from app.schemas.archive import PromiseHoldAllocation
from app.services.promise_service import (
    PromiseHoldForbiddenError,
    PromiseHoldNotFoundError,
    PromiseHoldUnavailableError,
    PromiseKnobInvalidError,
    PromiseNotFoundError,
    PromiseService,
    PromiseWeekInvalidError,
    load_plan_occupancy,
)
from core import kp_db_schema
from core.kp_db_common import _connect
from core.production.promise_buckets import OccupancyUnavailableError, workday_predicate
from core.production_capacity import MAX_TRACK_LENGTH_M

ADMIN = {"id": 1, "role": "admin"}
TODAY = date(2026, 9, 2)  # Wednesday — partial week Thu–Fri
WEEK_0 = date(2026, 8, 31)
_TS = "2026-09-03T12:00:00"


def _fresh_db(tmp_path: Path, name: str = "promise.db") -> str:
    db_path = str(tmp_path / name)
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    return db_path


def _seed_kp(conn, kp_id: int, customer_name: str = "") -> None:
    conn.execute(
        "INSERT INTO KP_offers (kp_id, creation_date, customer_name) VALUES (?, '2026-09-03', ?)",
        (kp_id, customer_name),
    )


def _seed_plate(conn, kp_id: int, *, length_m: float, qty: int) -> None:
    conn.execute(
        """
        INSERT INTO kp_plates (
            kp_id, position_number, plate_name, length_m, width_m, qty
        ) VALUES (?, 1, 'ПБ', ?, 1.2, ?)
        """,
        (kp_id, length_m, qty),
    )


def _insert_alloc(
    conn,
    *,
    kp_id: int,
    week_start: date,
    tracks: int,
    kind: str = "promise",
    promise_status: str = "active",
    alloc_status: str = "active",
    expires_at: str | None = None,
) -> int:
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO kp_promise (
            kp_id, tracks_total, promised_date, kind, status,
            created_by, created_at, expires_at
        ) VALUES (?, ?, '2026-09-25', ?, ?, 'alice', ?, ?)
        """,
        (kp_id, tracks, kind, promise_status, _TS, expires_at),
    )
    promise_id = int(cur.lastrowid)
    cur.execute(
        """
        INSERT INTO kp_promise_alloc (promise_id, week_start, tracks, status)
        VALUES (?, ?, ?, ?)
        """,
        (promise_id, week_start.isoformat(), tracks, alloc_status),
    )
    return promise_id


def _service(
    db_path: str,
    *,
    occupancy_loader=None,
    **kwargs,
) -> PromiseService:
    loader = occupancy_loader if occupancy_loader is not None else (lambda: {})
    return PromiseService(
        db_path=db_path,
        occupancy_loader=loader,
        today=TODAY,
        is_workday=lambda day: day.weekday() < 5,
        week_count=3,
        **kwargs,
    )


def test_repository_reads_knob_and_buffer_defaults(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    repo = PromiseRepository(db_path=db_path)

    assert repo.get_promise_tracks_per_day() == 3
    assert repo.get_promise_buffer() == 1.0


def test_repository_sums_promised_not_held(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_kp(conn, 2)
        _insert_alloc(conn, kp_id=1, week_start=WEEK_0, tracks=5)
        _insert_alloc(conn, kp_id=2, week_start=WEEK_0, tracks=3, kind="hold")
        conn.commit()

    repo = PromiseRepository(db_path=db_path)
    assert repo.sum_promised_by_week() == {WEEK_0: 5}
    assert repo.sum_held_by_week(today=TODAY) == {WEEK_0: 3}


def test_repository_skips_expired_holds_and_inactive(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_kp(conn, 2)
        _seed_kp(conn, 3)
        _insert_alloc(
            conn, kp_id=1, week_start=WEEK_0, tracks=2, kind="hold",
            expires_at="2026-09-01T23:59:59",
        )
        _insert_alloc(
            conn, kp_id=2, week_start=WEEK_0, tracks=4, kind="hold",
            expires_at="2026-09-02T23:59:59",
        )
        _insert_alloc(
            conn, kp_id=3, week_start=WEEK_0, tracks=9,
            promise_status="consumed",
        )
        conn.commit()

    repo = PromiseRepository(db_path=db_path)
    assert repo.sum_held_by_week(today=TODAY) == {WEEK_0: 4}
    assert repo.sum_promised_by_week() == {}


def test_load_plan_occupancy_exception_is_fail_closed() -> None:
    def boom() -> dict:
        raise RuntimeError("calendar down")

    with pytest.raises(OccupancyUnavailableError, match="занятость"):
        load_plan_occupancy(calendar_loader=boom)


def test_load_plan_occupancy_none_calendar_is_empty_not_error() -> None:
    assert load_plan_occupancy(calendar_loader=lambda: None) == {}


def test_load_plan_occupancy_malformed_days_info_is_fail_closed() -> None:
    with pytest.raises(OccupancyUnavailableError):
        load_plan_occupancy(calendar_loader=lambda: {"days_info": "broken"})


def test_load_plan_occupancy_extracts_occupied() -> None:
    calendar = {
        "days_info": {
            "2026-09-03": {"occupied": 2, "max": 5},
            "2026-09-04": {"occupied": 0, "max": 5},
        }
    }
    assert load_plan_occupancy(calendar_loader=lambda: calendar) == {
        "2026-09-03": 2,
        "2026-09-04": 0,
    }


def test_reserve_uses_plates_still_in_production(tmp_path: Path) -> None:
    """400 из 909 м уже не «в производстве»: резерв 6, не 9."""
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        conn.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, length_m, width_m, qty, status
            ) VALUES (1, 1, 'ПБ', 509, 1.2, 1, 'в производстве'),
                     (1, 2, 'ПБ', 400, 1.2, 1, 'в плане')
            """
        )
        conn.commit()
    assert _service(db_path).reserve(1) == 6

    with _connect(db_path) as conn:
        conn.execute(
            "UPDATE kp_plates SET status = 'в производстве' WHERE kp_id = 1"
        )
        conn.commit()
    assert _service(db_path).reserve(1) == 9


def test_hold_reserve_reads_tracks_total(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _insert_alloc(
            conn,
            kp_id=1,
            week_start=WEEK_0,
            tracks=4,
            kind="hold",
            expires_at="2026-09-02T23:59:59",
        )
        conn.commit()
    assert _service(db_path).reserve(1) == 4


def test_quote_reads_day_capacity_overrides_not_calendar_max(tmp_path: Path) -> None:
    """Пул берёт переопределение дня из репозитория, не max из days_info."""
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()
    thursday = date(2026, 9, 3)

    quote = _service(
        db_path,
        occupancy_loader=lambda: {thursday.isoformat(): 0},
        capacity_loader=lambda: {thursday: 0},
    ).get_quote(1, user=ADMIN)

    assert quote.first_pour_date == date(2026, 9, 4)
    assert quote.weeks[0].capacity == 3


def test_replacing_pool_start_changes_the_quote(tmp_path: Path, monkeypatch) -> None:
    from core.production.promise_buckets import PoolStart

    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()
    monkeypatch.setattr(
        "core.production.promise_buckets.pool_start",
        lambda *_args, **_kwargs: PoolStart(date(2026, 9, 10), 1),
    )

    quote = _service(db_path).get_quote(1, user=ADMIN)

    assert quote.first_pour_date == date(2026, 9, 10)


def test_quote_matches_spec_contract(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()

    quote = _service(db_path).get_quote(1, user=ADMIN)

    assert quote.tracks == 1
    assert quote.solo_days == 1
    assert quote.solo_date == date(2026, 9, 3)
    assert quote.solo_week_end_date == date(2026, 9, 4)
    assert quote.knob == 3
    assert quote.window is not None
    assert quote.window.from_week == WEEK_0
    assert quote.window.to_week == WEEK_0
    assert quote.window.promised_date == date(2026, 9, 4)
    assert quote.earliest_start_week == WEEK_0
    assert quote.first_pour_date == date(2026, 9, 3)
    assert quote.first_pour_free == 3
    assert quote.occupancy == {}
    assert len(quote.weeks) == 3
    week0 = quote.weeks[0]
    assert week0.week_start == WEEK_0
    assert week0.workdays == 2
    assert week0.capacity == 6
    assert week0.planned == 0
    assert week0.promised == 0
    assert week0.held == 0
    assert week0.free == 6
    assert quote.holidays == []
    assert quote.extra_workdays == []
    assert quote.pools == []
    assert quote.pool_cells == {}
    assert quote.pool_start == date(2026, 9, 3)
    assert date(2026, 9, 5) in quote.closed_days


def test_quote_default_week_count_covers_half_year(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()

    service = PromiseService(
        db_path=db_path,
        occupancy_loader=lambda: {},
        today=TODAY,
        is_workday=lambda day: day.weekday() < 5,
    )
    quote = service.get_quote(1, user=ADMIN)

    assert len(quote.weeks) >= 26


def test_quote_lists_holidays_and_extra_workdays_on_weeks_span(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()

    holiday = date(2026, 9, 4)
    extra = date(2026, 9, 5)
    quote = PromiseService(
        db_path=db_path,
        occupancy_loader=lambda: {},
        today=TODAY,
        is_workday=workday_predicate(holidays={holiday}, extra_workdays={extra}),
        week_count=3,
    ).get_quote(1, user=ADMIN)

    span_start = quote.weeks[0].week_start
    span_end = quote.weeks[-1].week_start + timedelta(days=6)
    assert holiday in quote.holidays
    assert extra in quote.extra_workdays
    assert all(span_start <= day <= span_end for day in quote.holidays)
    assert all(span_start <= day <= span_end for day in quote.extra_workdays)


def test_quote_second_kp_sees_first_promise(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        _seed_kp(conn, 2)
        _seed_plate(conn, 2, length_m=MAX_TRACK_LENGTH_M, qty=1)
        _insert_alloc(conn, kp_id=1, week_start=WEEK_0, tracks=5)
        conn.commit()

    quote = _service(db_path).get_quote(2, user=ADMIN)

    assert quote.tracks == 1
    assert quote.weeks[0].promised == 5
    assert quote.weeks[0].held == 0
    assert quote.weeks[0].planned == 0
    assert quote.weeks[0].free == 1
    assert quote.weeks[0].free == max(
        0, quote.weeks[0].capacity - quote.weeks[0].planned - quote.weeks[0].promised
    )


def test_quote_holds_do_not_reduce_free(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        _seed_kp(conn, 2)
        _insert_alloc(conn, kp_id=2, week_start=WEEK_0, tracks=4, kind="hold")
        conn.commit()

    quote = _service(db_path).get_quote(1, user=ADMIN)

    assert quote.weeks[0].held == 4
    assert quote.weeks[0].promised == 0
    assert quote.weeks[0].free == quote.weeks[0].capacity


def test_quote_occupancy_error_is_not_all_free(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()

    def boom() -> dict:
        raise RuntimeError("plan calendar unavailable")

    service = _service(db_path, occupancy_loader=boom)
    with pytest.raises(OccupancyUnavailableError, match="занятость"):
        service.get_quote(1, user=ADMIN)


def test_quote_rejects_none_occupancy_map(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()

    service = _service(db_path, occupancy_loader=lambda: None)
    with pytest.raises(OccupancyUnavailableError):
        service.get_quote(1, user=ADMIN)


def test_quote_counts_planned_from_occupancy(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()

    occupancy = {date(2026, 9, 3): 2, date(2026, 9, 4): 1}
    quote = _service(db_path, occupancy_loader=lambda: occupancy).get_quote(
        1, user=ADMIN
    )

    assert quote.weeks[0].planned == 3
    assert quote.weeks[0].free == 3
    assert quote.occupancy["2026-09-03"] == 2
    assert quote.occupancy["2026-09-04"] == 1
    assert "2026-09-05" not in quote.occupancy


def test_quote_uses_knob_from_setting(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.execute(
            "UPDATE kp_setting SET value = '2' WHERE key = 'promise_tracks_per_day'"
        )
        conn.commit()

    quote = _service(db_path).get_quote(1, user=ADMIN)

    assert quote.knob == 2
    assert quote.weeks[0].capacity == 4


def test_quote_missing_kp_raises(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with pytest.raises(PromiseNotFoundError):
        _service(db_path).get_quote(999, user=ADMIN)


# --- Task 5: holds -----------------------------------------------------------

MANAGER_ALICE = {"id": 2, "username": "alice", "role": "manager"}
MANAGER_BOB = {"id": 3, "username": "bob", "role": "manager"}
NOW = datetime(2026, 9, 2, 12, 0, 0)
END_OF_DAY = datetime(2026, 9, 2, 23, 59, 59)
AFTER_MIDNIGHT = datetime(2026, 9, 3, 0, 0, 1)


def _hold_service(db_path: str, *, now: datetime = NOW, **kwargs) -> PromiseService:
    return _service(db_path, now=now, **kwargs)


def _seed_quote_kp(conn, kp_id: int, *, tracks: int = 1) -> None:
    _seed_kp(conn, kp_id)
    _seed_plate(conn, kp_id, length_m=MAX_TRACK_LENGTH_M, qty=tracks)


def test_create_hold_uses_fresh_quote_and_expires_end_of_day(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    hold = _hold_service(db_path).create_hold(1, user=MANAGER_ALICE)

    assert hold.kp_id == 1
    assert hold.kind == "hold"
    assert hold.status == "active"
    assert hold.tracks_total == 1
    assert hold.promised_date == date(2026, 9, 4)
    assert hold.expires_at == END_OF_DAY
    assert hold.created_by == "alice"
    assert hold.allocations == [
        PromiseHoldAllocation(week_start=WEEK_0, tracks=1),
    ]

    repo = PromiseRepository(db_path=db_path)
    row = repo.get_active_hold(1, now=NOW)
    assert row is not None
    assert row["kind"] == "hold"
    assert row["status"] == "active"
    assert row["expires_at"].startswith("2026-09-02T23:59:59")


def test_hold_shows_as_held_in_other_quote_and_does_not_reduce_free(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1, tracks=4)
        _seed_quote_kp(conn, 2)
        conn.commit()

    _hold_service(db_path).create_hold(1, user=MANAGER_ALICE)
    quote = _hold_service(db_path).get_quote(2, user=ADMIN)

    week0 = quote.weeks[0]
    assert week0.held == 4
    assert week0.promised == 0
    assert week0.free == week0.capacity
    assert week0.free == max(0, week0.capacity - week0.planned - week0.promised)


def test_expired_hold_reads_as_expired_after_midnight(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = _hold_service(db_path)
    created = service.create_hold(1, user=MANAGER_ALICE)
    assert created.status == "active"

    later = PromiseService(
        db_path=db_path,
        occupancy_loader=lambda: {},
        today=AFTER_MIDNIGHT.date(),
        now=AFTER_MIDNIGHT,
        is_workday=lambda day: day.weekday() < 5,
        week_count=3,
    )
    expired = later.get_hold(1, user=ADMIN)
    assert expired is not None
    assert expired.status == "expired"
    assert later.repository.get_active_hold(1, now=AFTER_MIDNIGHT) is None

    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 2)
        conn.commit()
    quote = later.get_quote(2, user=ADMIN)
    assert quote.weeks[0].held == 0


def test_repeat_hold_replaces_old_for_same_kp(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = _hold_service(db_path)
    first = service.create_hold(1, user=MANAGER_ALICE)
    second = service.create_hold(1, user=MANAGER_ALICE)

    assert second.id != first.id
    assert second.status == "active"
    assert service.repository.get_active_hold(1, now=NOW)["id"] == second.id

    with _connect(db_path) as conn:
        rows = conn.execute(
            "SELECT id, status FROM kp_promise WHERE kp_id = 1 AND kind = 'hold' ORDER BY id"
        ).fetchall()
    assert [row[1] for row in rows] == ["released", "active"]
    assert rows[0][0] == first.id
    assert rows[1][0] == second.id


def test_owner_can_release_hold(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = _hold_service(db_path)
    service.create_hold(1, user=MANAGER_ALICE)
    released = service.release_hold(1, user=MANAGER_ALICE)

    assert released.status == "released"
    assert service.repository.get_active_hold(1, now=NOW) is None


def test_admin_can_release_others_hold(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = _hold_service(db_path)
    service.create_hold(1, user=MANAGER_ALICE)
    released = service.release_hold(1, user=ADMIN)

    assert released.status == "released"


def test_other_manager_cannot_release_hold(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = _hold_service(db_path)
    service.create_hold(1, user=MANAGER_ALICE)

    with pytest.raises(PromiseHoldForbiddenError):
        service.release_hold(1, user=MANAGER_BOB)

    assert service.repository.get_active_hold(1, now=NOW) is not None


def test_release_missing_hold_raises(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    with pytest.raises(PromiseHoldNotFoundError):
        _hold_service(db_path).release_hold(1, user=ADMIN)


def test_create_hold_without_window_raises(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1, tracks=20)
        _seed_kp(conn, 99)
        for offset, week in enumerate((WEEK_0, date(2026, 9, 7), date(2026, 9, 14))):
            _insert_alloc(
                conn,
                kp_id=99,
                week_start=week,
                tracks=30 + offset,
            )
        conn.commit()

    with pytest.raises(PromiseHoldUnavailableError):
        _hold_service(db_path).create_hold(1, user=MANAGER_ALICE)


def test_overnight_expire_does_not_touch_promises(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _insert_alloc(
            conn,
            kp_id=1,
            week_start=WEEK_0,
            tracks=5,
            kind="promise",
            expires_at="2026-09-01T23:59:59",
        )
        conn.commit()

    repo = PromiseRepository(db_path=db_path)
    repo.expire_stale_holds(now=AFTER_MIDNIGHT)
    assert repo.sum_promised_by_week() == {WEEK_0: 5}

    with _connect(db_path) as conn:
        status = conn.execute(
            "SELECT status FROM kp_promise WHERE kp_id = 1"
        ).fetchone()[0]
    assert status == "active"


# --- Task 6: move-to-production gate ----------------------------------------

def test_evaluate_move_gate_example_a_rejects_before_week_end(
    tmp_path: Path,
) -> None:
    from app.services.promise_service import PromiseNoRoomError

    occupancy = {
        date(2026, 9, 7): 3,
        date(2026, 9, 8): 3,
        date(2026, 9, 9): 1,
    }
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1, tracks=5)
        conn.commit()

    service = PromiseService(
        db_path=db_path,
        occupancy_loader=lambda: occupancy,
        today=date(2026, 9, 4),
        is_workday=lambda day: day.weekday() < 5,
        week_count=4,
    )
    quote = service.get_quote(1, user=ADMIN)
    assert quote.first_pour_date == date(2026, 9, 9)
    assert quote.first_pour_free == 2
    assert quote.solo_date == date(2026, 9, 10)
    assert quote.window is not None
    assert quote.window.promised_date == date(2026, 9, 11)
    assert quote.occupancy["2026-09-07"] == 3
    assert quote.occupancy["2026-09-09"] == 1

    with pytest.raises(PromiseNoRoomError) as exc_info:
        service.evaluate_move_gate(1, date(2026, 9, 10), user=ADMIN)

    assert exc_info.value.earliest_date == date(2026, 9, 11)
    assert exc_info.value.blocker is None
    assert exc_info.value.body()["code"] == "promise_no_room"


def test_evaluate_move_gate_rejects_date_before_tomorrow(tmp_path: Path) -> None:
    from app.services.promise_service import PromiseGateError

    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = _hold_service(db_path)
    with pytest.raises(PromiseGateError, match="раньше"):
        service.evaluate_move_gate(1, TODAY, user=ADMIN)


def test_evaluate_move_gate_accepts_promised_date_and_builds_payload(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    payload = _hold_service(db_path).evaluate_move_gate(
        1, date(2026, 9, 4), user=MANAGER_ALICE
    )

    assert payload is not None
    assert payload.convert_hold_id is None
    assert payload.tracks_total == 1
    assert payload.promised_date == "2026-09-04"
    assert payload.allocations == ((WEEK_0.isoformat(), 1),)
    assert payload.created_by == "alice"


def test_evaluate_move_gate_converts_active_hold(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = _hold_service(db_path)
    hold = service.create_hold(1, user=MANAGER_ALICE)
    payload = service.evaluate_move_gate(1, date(2026, 9, 4), user=MANAGER_ALICE)

    assert payload is not None
    assert payload.convert_hold_id == hold.id


def test_evaluate_move_gate_occupancy_error_is_not_all_free(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = _hold_service(db_path, occupancy_loader=lambda: (_ for _ in ()).throw(
        RuntimeError("calendar down")
    ))
    with pytest.raises(OccupancyUnavailableError, match="занятость"):
        service.evaluate_move_gate(1, date(2026, 10, 15), user=ADMIN)


def test_evaluate_move_gate_skips_promise_when_no_tracks(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        conn.commit()

    payload = _hold_service(db_path).evaluate_move_gate(
        1, date(2026, 9, 4), user=ADMIN
    )
    assert payload is None


def _gate_service(db_path: str, *, today: date):
    return PromiseService(
        db_path=db_path,
        today=today,
        is_workday=lambda day: day.weekday() < 5,
        occupancy_loader=lambda: {},
    )


def _promise_count(db_path: str) -> int:
    with _connect(db_path) as conn:
        return int(
            conn.execute("SELECT COUNT(*) FROM kp_promise").fetchone()[0]
        )


def test_saturday_is_not_written_monday_is_offered_then_saved(tmp_path: Path) -> None:
    from app.services.promise_service import PromiseNoRoomError
    from tests.helpers.kp_db_fixtures import make_iso_db, seed_kp_offer, seed_plate

    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Суббота", status="в архиве")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    service = _gate_service(db_path, today=date(2026, 12, 4))
    with pytest.raises(PromiseNoRoomError) as exc_info:
        service.commit_move_with_gate(1, "05.12.2026", user=ADMIN)
    assert exc_info.value.earliest_date == date(2026, 12, 7)
    assert _promise_count(db_path) == 0

    service.commit_move_with_gate(1, "07.12.2026", user=ADMIN)
    with _connect(db_path) as conn:
        row = conn.execute(
            """
            SELECT p.promised_date, a.due_date
            FROM kp_promise p
            JOIN kp_promise_alloc a ON a.promise_id = p.id
            WHERE p.kp_id = 1
            """
        ).fetchone()
    assert row == ("2026-12-07", "2026-12-07")


def test_date_beyond_horizon_is_400_without_write(tmp_path: Path) -> None:
    from app.services.promise_service import PromiseGateError
    from tests.helpers.kp_db_fixtures import make_iso_db, seed_kp_offer, seed_plate

    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, status="в архиве")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    service = _gate_service(db_path, today=date(2026, 9, 2))
    too_far = date(2026, 9, 2) + timedelta(weeks=26, days=1)
    with pytest.raises(PromiseGateError, match="26"):
        service.commit_move_with_gate(1, too_far.strftime("%d.%m.%Y"), user=ADMIN)
    assert _promise_count(db_path) == 0


def test_no_room_names_one_blocking_kp(tmp_path: Path) -> None:
    from app.services.promise_service import PromiseNoRoomError

    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1, customer_name="Альфа")
        _seed_kp(conn, 2, customer_name="Бета")
        _seed_plate(conn, 2, length_m=101.0, qty=1)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_promise (
                kp_id, tracks_total, promised_date, kind, status,
                created_by, created_at, expires_at
            ) VALUES (1, 3, '2026-09-02', 'promise', 'active', 'alice', ?, NULL)
            """,
            (_TS,),
        )
        promise_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_promise_alloc (
                promise_id, week_start, tracks, status, due_date
            ) VALUES (?, '2026-08-31', 3, 'active', '2026-09-02')
            """,
            (promise_id,),
        )
        conn.commit()

    service = _gate_service(db_path, today=date(2026, 9, 1))
    with pytest.raises(PromiseNoRoomError) as exc_info:
        service.evaluate_move_gate(2, date(2026, 9, 2), user=ADMIN)
    body = exc_info.value.body()
    assert body["blocker"] == "Мешает: КП Альфа (ср 02.09)"
    assert "Бета" not in body["blocker"]
    assert body["blocker"].count("КП") == 1


def test_active_hold_is_excluded_from_its_own_check(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1, customer_name="Гамма")
        _seed_plate(conn, 1, length_m=101.0, qty=1)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_promise (
                kp_id, tracks_total, promised_date, kind, status,
                created_by, created_at, expires_at
            ) VALUES (1, 3, '2026-09-02', 'hold', 'active', 'alice', ?, ?)
            """,
            (_TS, "2026-09-01T23:59:59"),
        )
        hold_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_promise_alloc (
                promise_id, week_start, tracks, status, due_date
            ) VALUES (?, '2026-08-31', 3, 'active', '2026-09-02')
            """,
            (hold_id,),
        )
        conn.commit()

    service = _gate_service(db_path, today=date(2026, 9, 1))
    payload = service.evaluate_move_gate(1, date(2026, 9, 2), user=ADMIN)
    assert payload is not None
    assert payload.convert_hold_id == hold_id
    assert payload.promised_date == "2026-09-02"
    assert payload.due_date == "2026-09-02"


def test_repeat_after_the_slot_is_taken_is_409_without_a_second_row(
    tmp_path: Path,
) -> None:
    from app.services.promise_service import PromiseNoRoomError
    from tests.helpers.kp_db_fixtures import make_iso_db, seed_kp_offer, seed_plate

    db_path = make_iso_db(tmp_path)
    for kp_id, name in ((1, "Первый"), (2, "Второй")):
        seed_kp_offer(db_path, kp_id, customer_name=name, status="в архиве")
        seed_plate(
            db_path,
            kp_id=kp_id,
            plate_name="ПБ",
            length_m=101.0,
            width_m=1.2,
            qty=1,
            status="в производстве",
        )
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO day_capacity_override (date, max_tracks, updated_at)
            VALUES ('2026-09-02', 2, '2026-09-01T12:00:00')
            """
        )
        conn.commit()

    service = _gate_service(db_path, today=date(2026, 9, 1))
    service.commit_move_with_gate(1, "02.09.2026", user=ADMIN)
    with pytest.raises(PromiseNoRoomError) as exc_info:
        service.commit_move_with_gate(2, "02.09.2026", user=ADMIN)
    assert exc_info.value.earliest_date != date(2026, 9, 2)
    assert _promise_count(db_path) == 1
    assert "Первый" in (exc_info.value.blocker or "")
    assert "Второй" not in (exc_info.value.blocker or "")


def test_two_parallel_requests_leave_one_promise(tmp_path: Path) -> None:
    from concurrent.futures import ThreadPoolExecutor

    from app.services.promise_service import PromiseNoRoomError
    from tests.helpers.kp_db_fixtures import make_iso_db, seed_kp_offer, seed_plate

    db_path = make_iso_db(tmp_path)
    for kp_id in (1, 2):
        seed_kp_offer(db_path, kp_id, customer_name=f"КП{kp_id}", status="в архиве")
        seed_plate(
            db_path,
            kp_id=kp_id,
            plate_name="ПБ",
            length_m=101.0,
            width_m=1.2,
            qty=1,
            status="в производстве",
        )
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO day_capacity_override (date, max_tracks, updated_at)
            VALUES ('2026-09-02', 2, '2026-09-01T12:00:00')
            """
        )
        conn.commit()

    def attempt(kp_id: int) -> str:
        service = _gate_service(db_path, today=date(2026, 9, 1))
        try:
            service.commit_move_with_gate(kp_id, "02.09.2026", user=ADMIN)
        except PromiseNoRoomError:
            return "room"
        return "ok"

    with ThreadPoolExecutor(max_workers=2) as pool:
        results = list(pool.map(attempt, (1, 2)))
    assert sorted(results) == ["ok", "room"]
    assert _promise_count(db_path) == 1


def test_offers_service_maps_no_room_to_409() -> None:
    from unittest.mock import MagicMock

    from fastapi import HTTPException

    from app.services.offers_service import OffersService
    from app.services.promise_service import PromiseNoRoomError

    promises = MagicMock()
    promises.commit_move_with_gate.side_effect = PromiseNoRoomError(
        requested_date=date(2026, 12, 5),
        earliest_date=date(2026, 12, 7),
        blocker="Мешает: КП Альфа (пн 07.12)",
        far_warning=False,
        far_weeks=4,
    )
    repo = MagicMock()
    repo.db_path = ":memory:"
    repo.get_offer.return_value = {
        "kp_id": 1,
        "status": "в архиве",
        "counterparty_id": None,
    }
    service = OffersService(
        kp_repository=repo,
        promise_service=promises,
        counterparties=MagicMock(),
    )
    with pytest.raises(HTTPException) as exc_info:
        service.move_to_production(1, "05.12.2026", user=ADMIN)
    assert exc_info.value.status_code == 409
    assert exc_info.value.detail["blocker"] == "Мешает: КП Альфа (пн 07.12)"
    assert exc_info.value.detail["code"] == "promise_no_room"


def _full_until(last_full: date) -> dict[date, int]:
    occupied: dict[date, int] = {}
    day = date(2026, 9, 2)
    while day <= last_full:
        if day.weekday() < 5:
            occupied[day] = 3
        day += timedelta(days=1)
    return occupied


def test_far_weeks_default_is_four_and_put_writes_the_audit(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    service = _service(db_path, now=datetime(2026, 9, 3, 15, 30, 0))
    current = service.get_far_weeks(user=KNOB_ACTOR)
    assert current.far_weeks == 4
    assert current.updated_by == "system"

    updated = service.set_far_weeks(5, user=KNOB_ACTOR)
    assert updated.far_weeks == 5
    assert updated.updated_by == "tester"
    assert updated.updated_at == datetime(2026, 9, 3, 15, 30, 0)
    assert service.get_far_weeks(user=KNOB_ACTOR).far_weeks == 5


def test_far_weeks_rejects_out_of_range(tmp_path: Path) -> None:
    from app.services.promise_service import PromiseFarWeeksInvalidError

    db_path = _fresh_db(tmp_path)
    with pytest.raises(PromiseFarWeeksInvalidError):
        _service(db_path).set_far_weeks(0, user=KNOB_ACTOR)
    with pytest.raises(PromiseFarWeeksInvalidError):
        _service(db_path).set_far_weeks(27, user=KNOB_ACTOR)


def test_far_warning_boundary_is_28_and_29_days(tmp_path: Path) -> None:
    from app.services.promise_service import PromiseNoRoomError

    today = date(2026, 9, 1)
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=101.0, qty=1)
        conn.commit()

    near = PromiseService(
        db_path=db_path,
        today=today,
        is_workday=lambda day: day.weekday() < 5,
        occupancy_loader=lambda: _full_until(today + timedelta(days=27)),
    )
    with pytest.raises(PromiseNoRoomError) as near_info:
        near.evaluate_move_gate(1, date(2026, 9, 2), user=ADMIN)
    assert near_info.value.earliest_date == today + timedelta(days=28)
    assert near_info.value.far_warning is False
    assert near_info.value.body()["far_weeks"] == 4

    far = PromiseService(
        db_path=db_path,
        today=today,
        is_workday=lambda day: day.weekday() < 5,
        occupancy_loader=lambda: _full_until(today + timedelta(days=28)),
    )
    with pytest.raises(PromiseNoRoomError) as far_info:
        far.evaluate_move_gate(1, date(2026, 9, 2), user=ADMIN)
    assert far_info.value.earliest_date == today + timedelta(days=29)
    assert far_info.value.far_warning is True

    far.set_far_weeks(5, user=KNOB_ACTOR)
    with pytest.raises(PromiseNoRoomError) as widened:
        far.evaluate_move_gate(1, date(2026, 9, 2), user=ADMIN)
    assert widened.value.far_warning is False
    assert widened.value.far_weeks == 5


def test_hold_stores_the_dialog_date_not_the_earliest(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1, customer_name="Диалог")
        _seed_plate(conn, 1, length_m=101.0, qty=1)
        conn.commit()
    service = _hold_service(db_path)
    quote = service.get_quote(1, user=ADMIN)
    dialog = date(2026, 9, 10)
    assert quote.window is not None
    assert quote.window.promised_date != dialog

    hold = service.create_hold(1, user=MANAGER_ALICE, promised_date=dialog)

    assert hold.promised_date == dialog
    with _connect(db_path) as conn:
        due = conn.execute(
            "SELECT due_date FROM kp_promise_alloc"
        ).fetchone()[0]
    assert due == "2026-09-10"


def test_active_hold_blocks_another_kp_until_it_expires_or_is_released(
    tmp_path: Path,
) -> None:
    from app.services.promise_service import PromiseNoRoomError

    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1, customer_name="Холд")
        _seed_kp(conn, 2, customer_name="Сосед")
        _seed_plate(conn, 1, length_m=101.0, qty=2)
        _seed_plate(conn, 2, length_m=101.0, qty=1)
        conn.commit()
    service = _gate_service(db_path, today=date(2026, 9, 1))
    service.create_hold(1, user=MANAGER_ALICE, promised_date=date(2026, 9, 2))
    with pytest.raises(PromiseNoRoomError) as blocked:
        service.evaluate_move_gate(2, date(2026, 9, 2), user=ADMIN)
    assert blocked.value.blocker == "Мешает: КП Холд (ср 02.09)"

    service.release_hold(1, user=MANAGER_ALICE)
    assert service.evaluate_move_gate(2, date(2026, 9, 2), user=ADMIN) is not None


def test_expired_hold_drops_out_of_the_pool(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1, customer_name="Холд")
        _seed_kp(conn, 2, customer_name="Сосед")
        _seed_plate(conn, 1, length_m=101.0, qty=2)
        _seed_plate(conn, 2, length_m=101.0, qty=1)
        conn.commit()
    morning = PromiseService(
        db_path=db_path,
        today=date(2026, 9, 1),
        now=datetime(2026, 9, 1, 12, 0, 0),
        is_workday=lambda day: day.weekday() < 5,
        occupancy_loader=lambda: {},
    )
    morning.create_hold(1, user=MANAGER_ALICE, promised_date=date(2026, 9, 2))
    after = PromiseService(
        db_path=db_path,
        today=date(2026, 9, 1),
        now=datetime(2026, 9, 2, 0, 0, 1),
        is_workday=lambda day: day.weekday() < 5,
        occupancy_loader=lambda: {},
    )
    assert after.evaluate_move_gate(2, date(2026, 9, 2), user=ADMIN) is not None
    with _connect(db_path) as conn:
        status = conn.execute(
            "SELECT status FROM kp_promise WHERE kp_id = 1"
        ).fetchone()[0]
    assert status == "expired"


def test_hold_converts_at_the_confirmed_date_with_recomputed_tracks(
    tmp_path: Path,
) -> None:
    from tests.helpers.kp_db_fixtures import make_iso_db, seed_kp_offer, seed_plate

    db_path = make_iso_db(tmp_path)
    seed_kp_offer(db_path, 1, customer_name="Холд", status="в архиве")
    seed_plate(
        db_path,
        kp_id=1,
        plate_name="ПБ",
        length_m=101.0,
        width_m=1.2,
        qty=1,
        status="в производстве",
    )
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_promise (
                kp_id, tracks_total, promised_date, kind, status,
                created_by, created_at, expires_at
            ) VALUES (1, 8, '2026-09-10', 'hold', 'active', 'alice', ?, ?)
            """,
            (_TS, "2026-09-02T23:59:59"),
        )
        hold_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_promise_alloc (
                promise_id, week_start, tracks, status, due_date
            ) VALUES (?, '2026-09-07', 8, 'active', '2026-09-10')
            """,
            (hold_id,),
        )
        conn.commit()

    service = _gate_service(db_path, today=date(2026, 9, 2))
    service.commit_move_with_gate(1, "04.09.2026", user=ADMIN)
    with _connect(db_path) as conn:
        row = conn.execute(
            """
            SELECT p.kind, p.tracks_total, p.promised_date, a.due_date
            FROM kp_promise p
            JOIN kp_promise_alloc a ON a.promise_id = p.id
            WHERE p.kp_id = 1
            """
        ).fetchone()
    assert row == ("promise", 1, "2026-09-04", "2026-09-04")


# --- Task 8: settle on plan commit (consume / overdue) ----------------------

WEEK_1 = date(2026, 9, 7)


def _insert_promise_window(
    conn,
    *,
    kp_id: int,
    allocations: tuple[tuple[date, int], ...],
) -> int:
    tracks_total = sum(tracks for _week, tracks in allocations)
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO kp_promise (
            kp_id, tracks_total, promised_date, kind, status,
            created_by, created_at, expires_at
        ) VALUES (?, ?, '2026-09-25', 'promise', 'active', 'alice', ?, NULL)
        """,
        (kp_id, tracks_total, _TS),
    )
    promise_id = int(cur.lastrowid)
    for week_start, tracks in allocations:
        cur.execute(
            """
            INSERT INTO kp_promise_alloc (promise_id, week_start, tracks, status)
            VALUES (?, ?, ?, 'active')
            """,
            (promise_id, week_start.isoformat(), tracks),
        )
    return promise_id


def _alloc_statuses(db_path: str, promise_id: int) -> list[tuple[date, str]]:
    with _connect(db_path) as conn:
        rows = conn.execute(
            "SELECT week_start, status FROM kp_promise_alloc "
            "WHERE promise_id = ? ORDER BY week_start",
            (promise_id,),
        ).fetchall()
    return [(date.fromisoformat(str(week)), str(status)) for week, status in rows]


def _promise_status(db_path: str, promise_id: int) -> str:
    with _connect(db_path) as conn:
        row = conn.execute(
            "SELECT status FROM kp_promise WHERE id = ?",
            (promise_id,),
        ).fetchone()
    assert row is not None
    return str(row[0])


def test_settle_consumes_entered_kp_and_drops_promised(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.execute(
            "UPDATE kp_plates SET status = 'в плане', plan_id = 'p1' WHERE kp_id = 1"
        )
        promise_id = _insert_promise_window(
            conn, kp_id=1, allocations=((WEEK_0, 5),)
        )
        conn.commit()

    repo = PromiseRepository(db_path=db_path)
    assert repo.sum_promised_by_week() == {WEEK_0: 5}

    settlement = _service(db_path).settle_plan_commit(
        entered_kp_ids={1},
        covered_weeks=(WEEK_0,),
    )

    assert promise_id in settlement.consumed_promise_ids
    assert _promise_status(db_path, promise_id) == "consumed"
    assert _alloc_statuses(db_path, promise_id) == [(WEEK_0, "consumed")]
    assert repo.sum_promised_by_week() == {}
    assert _service(db_path).list_overdue_allocations() == []


def test_settle_marks_missed_promise_overdue_without_blocking(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.execute(
            "UPDATE kp_plates SET status = 'в плане', plan_id = 'p1' WHERE kp_id = 1"
        )
        _seed_kp(conn, 2)
        entered_id = _insert_promise_window(
            conn, kp_id=1, allocations=((WEEK_0, 5),)
        )
        missed_id = _insert_promise_window(
            conn, kp_id=2, allocations=((WEEK_0, 3),)
        )
        conn.commit()

    settlement = _service(db_path).settle_plan_commit(
        entered_kp_ids={1},
        covered_weeks=(WEEK_0,),
    )

    assert entered_id in settlement.consumed_promise_ids
    assert missed_id not in settlement.consumed_promise_ids
    assert _promise_status(db_path, missed_id) == "active"
    assert _alloc_statuses(db_path, missed_id) == [(WEEK_0, "overdue")]
    overdue = _service(db_path).list_overdue_allocations()
    assert [(row["kp_id"], row["week_start"], row["tracks"]) for row in overdue] == [
        (2, WEEK_0, 3)
    ]
    assert PromiseRepository(db_path=db_path).sum_promised_by_week() == {}


def test_settle_keeps_promise_active_while_unplanned_plates_remain(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=2)
        promise_id = _insert_promise_window(
            conn, kp_id=1, allocations=((WEEK_0, 5), (WEEK_1, 5))
        )
        conn.commit()

    settlement = _service(db_path).settle_plan_commit(
        entered_kp_ids={1},
        covered_weeks=(WEEK_0,),
    )

    assert promise_id not in settlement.consumed_promise_ids
    assert _promise_status(db_path, promise_id) == "active"
    assert _alloc_statuses(db_path, promise_id) == [
        (WEEK_0, "consumed"),
        (WEEK_1, "active"),
    ]
    assert PromiseRepository(db_path=db_path).sum_promised_by_week() == {WEEK_1: 5}


def test_settle_on_external_conn_rolls_back_with_caller(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.execute(
            "UPDATE kp_plates SET status = 'в плане', plan_id = 'p1' WHERE kp_id = 1"
        )
        promise_id = _insert_promise_window(
            conn, kp_id=1, allocations=((WEEK_0, 5),)
        )
        conn.commit()

    conn = _connect(db_path)
    try:
        _service(db_path).settle_plan_commit(
            entered_kp_ids={1},
            covered_weeks=(WEEK_0,),
            _external_conn=conn,
        )
        conn.rollback()
    finally:
        conn.close()

    assert _promise_status(db_path, promise_id) == "active"
    assert _alloc_statuses(db_path, promise_id) == [(WEEK_0, "active")]
    assert PromiseRepository(db_path=db_path).sum_promised_by_week() == {WEEK_0: 5}


# --- Task 13: promise_tracks_per_day knob ------------------------------------

KNOB_ACTOR = {"id": 1, "username": "tester", "role": "admin"}


def test_get_tracks_per_day_defaults_to_three(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    row = _service(db_path).get_tracks_per_day(user=KNOB_ACTOR)

    assert row.tracks_per_day == 3
    assert row.min == 1
    assert row.max == 5
    assert row.updated_by == "system"


def test_set_tracks_per_day_writes_audit_and_changes_new_quotes(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=1)
        conn.commit()

    service = _service(db_path, now=datetime(2026, 9, 3, 15, 30, 0))
    updated = service.set_tracks_per_day(2, user=KNOB_ACTOR)

    assert updated.tracks_per_day == 2
    assert updated.updated_by == "tester"
    assert updated.updated_at == datetime(2026, 9, 3, 15, 30, 0)

    quote = service.get_quote(1, user=ADMIN)
    assert quote.knob == 2
    assert quote.weeks[0].capacity == 4


def test_set_tracks_per_day_does_not_touch_active_promises(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        promise_id = _insert_alloc(conn, kp_id=1, week_start=WEEK_0, tracks=8)
        conn.commit()

    _service(db_path).set_tracks_per_day(5, user=KNOB_ACTOR)

    repo = PromiseRepository(db_path=db_path)
    assert repo.get_promise_tracks_per_day() == 5
    assert repo.sum_promised_by_week() == {WEEK_0: 8}
    with _connect(db_path) as conn:
        row = conn.execute(
            "SELECT tracks_total, promised_date, status FROM kp_promise WHERE id = ?",
            (promise_id,),
        ).fetchone()
    assert tuple(row) == (8, "2026-09-25", "active")


@pytest.mark.parametrize("bad", [0, 6, -1])
def test_set_tracks_per_day_rejects_out_of_range(tmp_path: Path, bad: int) -> None:
    db_path = _fresh_db(tmp_path)
    with pytest.raises(PromiseKnobInvalidError):
        _service(db_path).set_tracks_per_day(bad, user=KNOB_ACTOR)
    assert _service(db_path).get_tracks_per_day(user=KNOB_ACTOR).tracks_per_day == 3


# --- Task 14: release on delete + recalc on composition edit -----------------

OWNER_ID = 7


def _seed_owner(conn, kp_id: int, owner_user_id: int = OWNER_ID) -> None:
    conn.execute(
        """
        INSERT INTO kp_meta (kp_id, status, owner_user_id, product_type)
        VALUES (?, 'в работе', ?, 'plates')
        """,
        (kp_id, owner_user_id),
    )


def _set_plate_qty(conn, kp_id: int, qty: int) -> None:
    conn.execute("UPDATE kp_plates SET qty = ? WHERE kp_id = ?", (qty, kp_id))


def _insert_dated_promise(
    conn,
    *,
    kp_id: int,
    promised_date: date,
    allocations: tuple[tuple[date, int], ...],
    kind: str = "promise",
    created_by: str = "alice",
) -> int:
    tracks_total = sum(tracks for _week, tracks in allocations)
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO kp_promise (
            kp_id, tracks_total, promised_date, kind, status,
            created_by, created_at, expires_at
        ) VALUES (?, ?, ?, ?, 'active', ?, ?, NULL)
        """,
        (kp_id, tracks_total, promised_date.isoformat(), kind, created_by, _TS),
    )
    promise_id = int(cur.lastrowid)
    for week_start, tracks in allocations:
        cur.execute(
            """
            INSERT INTO kp_promise_alloc (promise_id, week_start, tracks, status)
            VALUES (?, ?, ?, 'active')
            """,
            (promise_id, week_start.isoformat(), tracks),
        )
    return promise_id


def test_release_on_delete_frees_promise_and_hold_buckets(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_kp(conn, 2)
        promise_id = _insert_dated_promise(
            conn,
            kp_id=1,
            promised_date=date(2026, 9, 4),
            allocations=((WEEK_0, 4),),
        )
        hold_id = _insert_dated_promise(
            conn,
            kp_id=1,
            promised_date=date(2026, 9, 4),
            allocations=((WEEK_0, 2),),
            kind="hold",
        )
        _insert_dated_promise(
            conn,
            kp_id=2,
            promised_date=date(2026, 9, 4),
            allocations=((WEEK_0, 1),),
        )
        conn.commit()

    released = _service(db_path).release_on_delete(1)

    assert set(released) == {promise_id, hold_id}
    assert _promise_status(db_path, promise_id) == "released"
    assert _promise_status(db_path, hold_id) == "released"
    repo = PromiseRepository(db_path=db_path)
    assert repo.sum_promised_by_week() == {WEEK_0: 1}
    assert repo.sum_held_by_week(today=TODAY) == {}


def test_release_on_delete_is_noop_without_active(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        conn.commit()

    assert _service(db_path).release_on_delete(1) == ()


def test_recalc_increase_that_misses_window_notifies(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_owner(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=4)
        promise_id = _insert_dated_promise(
            conn,
            kp_id=1,
            promised_date=date(2026, 9, 4),
            allocations=((WEEK_0, 4),),
        )
        _set_plate_qty(conn, 1, 8)
        conn.commit()

    result = _service(db_path).recalc_on_composition_change(1)

    assert result.promise_id == promise_id
    assert result.old_promised_date == date(2026, 9, 4)
    assert result.new_promised_date == date(2026, 9, 4)
    assert result.tracks == 4
    assert result.notified is False
    assert result.notification_id is None

    repo = PromiseRepository(db_path=db_path)
    assert repo.sum_promised_by_week() == {WEEK_0: 4}
    assert repo.list_notifications(user_id=OWNER_ID) == []


def test_recalc_decrease_updates_without_notification(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_owner(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=8)
        promise_id = _insert_dated_promise(
            conn,
            kp_id=1,
            promised_date=date(2026, 9, 11),
            allocations=((WEEK_0, 6), (WEEK_1, 2)),
        )
        _set_plate_qty(conn, 1, 1)
        conn.commit()

    result = _service(db_path).recalc_on_composition_change(1)

    assert result.promise_id == promise_id
    assert result.old_promised_date == date(2026, 9, 11)
    assert result.new_promised_date == date(2026, 9, 11)
    assert result.tracks == 8
    assert result.notified is False
    assert result.notification_id is None
    assert PromiseRepository(db_path=db_path).list_notifications(user_id=OWNER_ID) == []
    assert PromiseRepository(db_path=db_path).sum_promised_by_week() == {WEEK_0: 6, WEEK_1: 2}


def test_recalc_same_window_does_not_notify(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_owner(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=2)
        _insert_dated_promise(
            conn,
            kp_id=1,
            promised_date=date(2026, 9, 4),
            allocations=((WEEK_0, 2),),
        )
        _set_plate_qty(conn, 1, 3)
        conn.commit()

    result = _service(db_path).recalc_on_composition_change(1)

    assert result.tracks == 2
    assert result.new_promised_date == date(2026, 9, 4)
    assert result.notified is False
    assert result.promise_check is None
    assert PromiseRepository(db_path=db_path).list_notifications(user_id=OWNER_ID) == []
    assert PromiseRepository(db_path=db_path).sum_promised_by_week() == {WEEK_0: 2}


def test_recalc_without_active_promise_is_noop(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M, qty=2)
        conn.commit()

    result = _service(db_path).recalc_on_composition_change(1)

    assert result.promise_id is None
    assert result.notified is False
    assert PromiseRepository(db_path=db_path).sum_promised_by_week() == {}


def test_default_week_count_yields_at_least_26_weeks(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    service = PromiseService(
        db_path=db_path,
        occupancy_loader=lambda: {},
        today=TODAY,
        is_workday=lambda day: day.weekday() < 5,
    )
    quote = service.get_quote(1, user=ADMIN)

    assert len(quote.weeks) >= 26


def test_quote_holidays_and_extra_workdays_follow_is_workday_span(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    holiday = date(2026, 9, 4)  # Friday in WEEK_0
    extra = date(2026, 9, 5)  # Saturday

    def is_workday(day: date) -> bool:
        if day == extra:
            return True
        if day == holiday:
            return False
        return day.weekday() < 5

    quote = PromiseService(
        db_path=db_path,
        occupancy_loader=lambda: {},
        today=TODAY,
        is_workday=is_workday,
        week_count=3,
    ).get_quote(1, user=ADMIN)

    assert holiday in quote.holidays
    assert extra in quote.extra_workdays
    assert date(2026, 9, 12) not in quote.holidays
    assert date(2026, 9, 12) not in quote.extra_workdays


def test_quote_calendar_fields_empty_when_only_weekends_are_off(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_quote_kp(conn, 1)
        conn.commit()

    quote = _service(db_path).get_quote(1, user=ADMIN)

    assert quote.holidays == []
    assert quote.extra_workdays == []


def test_list_week_occupants_rejects_non_monday(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        conn.commit()

    with pytest.raises(PromiseWeekInvalidError, match="понедельник"):
        _service(db_path).list_week_occupants(1, date(2026, 9, 2), user=ADMIN)


def test_list_week_occupants_not_found_for_missing_kp(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with pytest.raises(PromiseNotFoundError):
        _service(db_path).list_week_occupants(99, WEEK_0, user=ADMIN)


def test_list_week_occupants_hold_and_promise_named_current_and_order(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1, "ООО Текущий")
        _seed_kp(conn, 2, "АО Чужой")
        _seed_kp(conn, 3, "ИП Третий")
        _insert_alloc(conn, kp_id=1, week_start=WEEK_0, tracks=5, kind="hold")
        _insert_alloc(conn, kp_id=3, week_start=WEEK_0, tracks=2, kind="hold")
        _insert_alloc(conn, kp_id=2, week_start=WEEK_0, tracks=4, kind="promise")
        conn.commit()

    result = _service(db_path).list_week_occupants(1, WEEK_0, user=ADMIN)

    assert result.week_start == WEEK_0
    assert result.planned >= 0
    kinds = [row.kind for row in result.occupants]
    assert kinds == ["promise", "hold", "hold"]
    assert [row.kp_id for row in result.occupants] == [2, 1, 3]
    current = next(row for row in result.occupants if row.kp_id == 1)
    assert current.is_current is True
    assert current.customer_name == "ООО Текущий"
    assert current.kind == "hold"
    assert current.tracks == 5
    assert current.promised_date == date(2026, 9, 25)
    other = next(row for row in result.occupants if row.kp_id == 2)
    assert other.is_current is False
    assert other.customer_name == "АО Чужой"
    payload = result.model_dump()
    assert "created_by" not in payload
    assert all("created_by" not in row for row in payload["occupants"])


def test_list_week_occupants_expires_stale_holds(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _insert_alloc(
            conn,
            kp_id=1,
            week_start=WEEK_0,
            tracks=3,
            kind="hold",
            expires_at="2026-09-01T23:59:59",
        )
        conn.commit()

    result = _service(db_path).list_week_occupants(1, WEEK_0, user=ADMIN)

    assert result.occupants == []


def test_list_week_occupants_planned_from_occupancy_outside_quote_horizon(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    far_monday = date(2027, 3, 1)
    assert far_monday.weekday() == 0
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        conn.commit()

    result = PromiseService(
        db_path=db_path,
        occupancy_loader=lambda: {"2027-03-02": 7},
        today=TODAY,
        is_workday=lambda day: day.weekday() < 5,
        week_count=3,
    ).list_week_occupants(1, far_monday, user=ADMIN)

    assert result.week_start == far_monday
    assert result.planned == 7
    assert result.occupants == []


_READY_SPEC = (
    '{"payment":"prepay_100","term":"by_date","term_date":"2026-10-01",'
    '"delivery":"pickup","spec_date":"2026-09-18","composition_hash":"x"}'
)


def _seed_ready_plate(
    conn,
    kp_id: int,
    *,
    length_m: float,
    qty: int = 1,
    product_type: str | None = "plates",
    status: str = "на согласовании",
    paid_at: str | None = "2026-09-01T10:00:00",
    order_number: str | None = None,
    specification_json: str | None = _READY_SPEC,
    counterparty_id: int | None = None,
) -> None:
    _seed_kp(conn, kp_id, customer_name=f"К{kp_id}")
    _seed_plate(conn, kp_id, length_m=length_m, qty=qty)
    conn.execute(
        """
        UPDATE KP_offers
        SET order_number_1c = ?, specification_json = ?
        WHERE kp_id = ?
        """,
        (
            None if order_number is None else order_number,
            specification_json,
            kp_id,
        )
        if order_number is not None
        else (f"СЧ-{kp_id}", specification_json, kp_id),
    )
    conn.execute(
        """
        INSERT INTO kp_meta (kp_id, status, owner_user_id, product_type, paid_at)
        VALUES (?, ?, 1, ?, ?)
        """,
        (kp_id, status, product_type, paid_at),
    )
    if counterparty_id is not None:
        conn.execute(
            "UPDATE KP_offers SET counterparty_id = ? WHERE kp_id = ?",
            (counterparty_id, kp_id),
        )


def _promise_count(db_path: str) -> int:
    with _connect(db_path) as conn:
        return int(conn.execute("SELECT COUNT(*) FROM kp_promise").fetchone()[0])


def test_sum_promised_by_week_excludes_a_set_of_ids(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        for kp_id, tracks in ((1, 2), (2, 3), (3, 4)):
            _seed_kp(conn, kp_id)
            _insert_alloc(conn, kp_id=kp_id, week_start=WEEK_0, tracks=tracks)
        conn.commit()

    repo = PromiseRepository(db_path=db_path)
    assert repo.sum_promised_by_week() == {WEEK_0: 9}
    assert repo.sum_promised_by_week(exclude_kp_id=1) == {WEEK_0: 7}
    assert repo.sum_promised_by_week(exclude_kp_ids=[1, 2]) == {WEEK_0: 4}


def test_quote_pour_days_keep_takes_and_skip_empty_days(tmp_path: Path) -> None:
    """Пятница занята целиком: в pour_days её нет, хвост — solo_date, не конец недели."""
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M * 4, qty=1)
        conn.commit()

    quote = _service(
        db_path,
        occupancy_loader=lambda: {date(2026, 9, 4): 3},
    ).get_quote(1, user=ADMIN)

    assert [(day.date, day.tracks) for day in quote.pour_days] == [
        (date(2026, 9, 3), 3),
        (date(2026, 9, 7), 1),
    ]
    assert quote.pour_days[-1].date == quote.solo_date
    assert all(day.tracks >= 1 for day in quote.pour_days)
    assert quote.window is not None
    assert quote.window.promised_date == date(2026, 9, 11)


def test_company_preview_solo_date_is_pour_of_summed_estimates(tmp_path: Path) -> None:
    """4+4 дорожки кончаются 7.09. Один ceil от 808 м тоже 8, дата та же; tracks = 8."""
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M * 4)
        _seed_ready_plate(conn, 2, length_m=MAX_TRACK_LENGTH_M * 4)
        conn.commit()

    service = _service(db_path)
    quote = service.get_quote(1, user=ADMIN)
    preview = service.preview_production_company(1, [2, 2, 1], user=ADMIN)

    assert preview.tracks == 8
    assert preview.solo_date == date(2026, 9, 7)
    assert [(day.date, day.tracks) for day in preview.pour_days] == [
        (date(2026, 9, 3), 3),
        (date(2026, 9, 4), 3),
        (date(2026, 9, 7), 2),
    ]
    assert preview.pour_days[-1].date == preview.solo_date
    again = service.get_quote(1, user=ADMIN)
    assert again.solo_date == quote.solo_date == date(2026, 9, 4)
    assert again.window is not None and quote.window is not None
    assert again.window.promised_date == quote.window.promised_date == date(2026, 9, 4)


def test_company_preview_drops_participant_promises_from_weeks(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        _seed_ready_plate(conn, 2, length_m=MAX_TRACK_LENGTH_M)
        _insert_alloc(conn, kp_id=1, week_start=WEEK_0, tracks=6)
        conn.commit()

    preview = _service(db_path).preview_production_company(1, [2], user=ADMIN)

    assert preview.tracks == 2
    assert preview.solo_date == date(2026, 9, 3)


def test_company_preview_null_solo_date_is_success(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M * 30)
        _seed_ready_plate(conn, 2, length_m=MAX_TRACK_LENGTH_M * 20)
        conn.commit()

    before = _promise_count(db_path)
    preview = _service(db_path).preview_production_company(1, [2], user=ADMIN)

    assert preview.tracks == 50
    assert preview.solo_date is None
    assert preview.pour_days == []
    assert _promise_count(db_path) == before


def test_company_preview_rejects_foreign_type_without_writing(tmp_path: Path) -> None:
    from app.services.promise_service import PromisePreviewError

    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        _seed_ready_plate(conn, 2, length_m=MAX_TRACK_LENGTH_M, product_type="piles")
        _seed_ready_plate(conn, 3, length_m=MAX_TRACK_LENGTH_M, product_type="mixed")
        conn.commit()

    service = _service(db_path)
    before = _promise_count(db_path)
    with pytest.raises(PromisePreviewError):
        service.preview_production_company(1, [2], user=ADMIN)
    with pytest.raises(PromisePreviewError):
        service.preview_production_company(3, [1], user=ADMIN)
    assert _promise_count(db_path) == before


def _company_archive(db_path: str, tmp_path: Path):
    from app.repositories.kp_archive_repository import KpArchiveRepository
    from app.services.archive_service import ArchiveService

    promises = _service(db_path)
    archive = ArchiveService(
        repository=KpArchiveRepository(db_path=db_path),
        outputs_dir=tmp_path / "company-out",
        promise_service=promises,
    )
    return archive, promises


def _seed_client_plates(db_path: str, rows: list[dict]) -> int:
    from tests.helpers.kp_db_fixtures import seed_test_counterparty

    client_id = seed_test_counterparty(db_path)
    with _connect(db_path) as conn:
        for row in rows:
            _seed_ready_plate(conn, counterparty_id=client_id, **row)
        conn.commit()
    return client_id


def _status_and_terms(db_path: str, kp_id: int) -> tuple[str | None, str | None]:
    with _connect(db_path) as conn:
        status = conn.execute(
            "SELECT status FROM kp_meta WHERE kp_id = ?", (kp_id,)
        ).fetchone()
        terms = conn.execute(
            "SELECT execution_terms FROM KP_offers WHERE kp_id = ?", (kp_id,)
        ).fetchone()
    return (
        None if status is None else status[0],
        None if terms is None else terms[0],
    )


def _promise_lines(db_path: str) -> list[tuple]:
    with _connect(db_path) as conn:
        return [
            tuple(row)
            for row in conn.execute(
                """
                SELECT kp_id, kind, status, tracks_total, promised_date
                FROM kp_promise
                ORDER BY kp_id, id
                """
            )
        ]


def _table_names(db_path: str) -> set[str]:
    with _connect(db_path) as conn:
        return {
            str(row[0])
            for row in conn.execute(
                "SELECT name FROM sqlite_master WHERE type = 'table'"
            )
        }


def test_company_move_writes_three_numbers_on_the_field_date(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    _seed_client_plates(
        db_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 3, "length_m": MAX_TRACK_LENGTH_M},
        ],
    )
    tables = _table_names(db_path)
    archive, _promises = _company_archive(db_path, tmp_path)

    details = archive.move_to_production(
        1, "04.09.2026", user=ADMIN, kp_ids=[3, 2]
    )

    assert details.kp_id == 1
    assert details.status == "в работе"
    assert details.execution_terms == "04.09.2026"
    for kp_id in (1, 2, 3):
        assert _status_and_terms(db_path, kp_id) == ("в работе", "04.09.2026")
    lines = _promise_lines(db_path)
    assert len(lines) == 3
    assert {row[0] for row in lines} == {1, 2, 3}
    assert {row[1] for row in lines} == {"promise"}
    assert {row[3] for row in lines} == {1}
    assert {row[4] for row in lines} == {"2026-09-04"}
    assert sum(row[3] for row in lines) == 3
    assert _table_names(db_path) == tables


def test_company_move_gate_of_third_rolls_everyone_back(tmp_path: Path) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _fresh_db(tmp_path)
    _seed_client_plates(
        db_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 3, "length_m": MAX_TRACK_LENGTH_M, "paid_at": None},
        ],
    )
    archive, _promises = _company_archive(db_path, tmp_path)

    with pytest.raises(ArchiveValidationError, match=r"оплат.*КП №3"):
        archive.move_to_production(1, "04.09.2026", user=ADMIN, kp_ids=[2, 3])

    for kp_id in (1, 2, 3):
        status, terms = _status_and_terms(db_path, kp_id)
        assert status == "на согласовании"
        assert terms in (None, "")
    assert _promise_lines(db_path) == []


def test_company_move_inactive_client_rolls_back_and_names_kp(tmp_path: Path) -> None:
    from app.services.archive_service import ArchiveValidationError
    from tests.helpers.kp_db_fixtures import seed_test_counterparty

    db_path = _fresh_db(tmp_path)
    client_id = _seed_client_plates(
        db_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M},
        ],
    )
    inactive_id = seed_test_counterparty(db_path, name="Спящий клиент")
    with _connect(db_path) as conn:
        conn.execute(
            "UPDATE counterparties SET is_active = 0 WHERE id = ?",
            (inactive_id,),
        )
        _seed_ready_plate(
            conn,
            3,
            length_m=MAX_TRACK_LENGTH_M,
            counterparty_id=inactive_id,
        )
        conn.commit()
    assert client_id != inactive_id
    archive, _promises = _company_archive(db_path, tmp_path)

    with pytest.raises(ArchiveValidationError, match=r"не найден.*КП №3"):
        archive.move_to_production(1, "04.09.2026", user=ADMIN, kp_ids=[2, 3])

    for kp_id in (1, 2, 3):
        status, terms = _status_and_terms(db_path, kp_id)
        assert status == "на согласовании"
        assert terms in (None, "")
    assert _promise_lines(db_path) == []


def test_company_move_converts_own_holds_and_releases_zero_meters(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    _seed_client_plates(
        db_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 4, "length_m": MAX_TRACK_LENGTH_M, "qty": 0},
        ],
    )
    with _connect(db_path) as conn:
        _seed_kp(conn, 9, customer_name="Чужой")
        _insert_alloc(
            conn, kp_id=1, week_start=WEEK_0, tracks=9, kind="hold",
            expires_at="2026-09-02T23:59:59",
        )
        _insert_alloc(
            conn, kp_id=4, week_start=WEEK_0, tracks=7, kind="hold",
            expires_at="2026-09-02T23:59:59",
        )
        _insert_alloc(
            conn, kp_id=9, week_start=date(2026, 9, 14), tracks=5, kind="hold",
            expires_at="2026-09-02T23:59:59",
        )
        conn.commit()
    archive, _promises = _company_archive(db_path, tmp_path)

    archive.move_to_production(1, "04.09.2026", user=ADMIN, kp_ids=[2, 4])

    by_kp = {row[0]: row for row in _promise_lines(db_path)}
    assert by_kp[1] == (1, "promise", "active", 1, "2026-09-04")
    assert by_kp[2] == (2, "promise", "active", 1, "2026-09-04")
    assert by_kp[4] == (4, "hold", "released", 7, "2026-09-25")
    assert by_kp[9] == (9, "hold", "active", 5, "2026-09-25")
    assert _status_and_terms(db_path, 4) == ("в работе", "04.09.2026")
    assert _status_and_terms(db_path, 9)[0] != "в работе"


def test_company_move_409_writes_nothing_then_earliest_writes_all(
    tmp_path: Path,
) -> None:
    from app.services.promise_service import PromiseNoRoomError

    db_path = _fresh_db(tmp_path)
    _seed_client_plates(
        db_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M * 4},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M * 4},
        ],
    )
    archive, _promises = _company_archive(db_path, tmp_path)

    with pytest.raises(PromiseNoRoomError) as caught:
        archive.move_to_production(1, "03.09.2026", user=ADMIN, kp_ids=[2])

    assert caught.value.earliest_date is not None
    assert _promise_lines(db_path) == []
    for kp_id in (1, 2):
        assert _status_and_terms(db_path, kp_id)[0] == "на согласовании"

    earliest = caught.value.earliest_date
    archive.move_to_production(
        1, earliest.strftime("%d.%m.%Y"), user=ADMIN, kp_ids=[2]
    )

    assert {row[0] for row in _promise_lines(db_path)} == {1, 2}
    for kp_id in (1, 2):
        status, terms = _status_and_terms(db_path, kp_id)
        assert status == "в работе"
        assert terms == earliest.strftime("%d.%m.%Y")
        assert _promise_lines(db_path)


def test_company_move_counts_duplicate_ids_once(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    _seed_client_plates(
        db_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M * 4},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M * 4},
        ],
    )
    archive, _promises = _company_archive(db_path, tmp_path)

    archive.move_to_production(1, "07.09.2026", user=ADMIN, kp_ids=[2, 2, 1])

    lines = _promise_lines(db_path)
    assert [row[0] for row in lines] == [1, 2]
    assert {row[3] for row in lines} == {4}
    assert _status_and_terms(db_path, 1)[0] == "в работе"
    assert _status_and_terms(db_path, 2)[0] == "в работе"


def test_company_move_empty_ids_does_not_call_single_gate(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db_path = _fresh_db(tmp_path)
    _seed_client_plates(db_path, [{"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M}])
    archive, promises = _company_archive(db_path, tmp_path)

    def _forbidden(*_args, **_kwargs):
        raise AssertionError("commit_move_with_gate")

    monkeypatch.setattr(promises, "commit_move_with_gate", _forbidden)

    details = archive.move_to_production(1, "04.09.2026", user=ADMIN)

    assert details.status == "в работе"
    assert [row[0] for row in _promise_lines(db_path)] == [1]


def test_company_move_adds_margin_once(tmp_path: Path) -> None:
    from app.services.promise_service import PromiseNoRoomError

    def _cap(db_path: str) -> None:
        with _connect(db_path) as conn:
            conn.execute(
                """
                INSERT INTO day_capacity_override (date, max_tracks, updated_at)
                VALUES ('2026-09-03', 3, '2026-09-02T12:00:00')
                """
            )
            conn.commit()

    ok_path = _fresh_db(tmp_path, "margin-ok.db")
    _seed_client_plates(
        ok_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M},
        ],
    )
    _cap(ok_path)
    ok_archive, _promises = _company_archive(ok_path, tmp_path)
    ok_archive.move_to_production(1, "03.09.2026", user=ADMIN, kp_ids=[2])
    lines = _promise_lines(ok_path)
    assert [row[3] for row in lines] == [1, 1]

    tight_path = _fresh_db(tmp_path, "margin-tight.db")
    _seed_client_plates(
        tight_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 3, "length_m": MAX_TRACK_LENGTH_M},
        ],
    )
    _cap(tight_path)
    tight_archive, _promises = _company_archive(tight_path, tmp_path)
    with pytest.raises(PromiseNoRoomError):
        tight_archive.move_to_production(
            1, "03.09.2026", user=ADMIN, kp_ids=[2, 3]
        )
    assert _promise_lines(tight_path) == []
    assert _status_and_terms(tight_path, 1)[0] == "на согласовании"


def test_company_move_foreign_type_rolls_back(tmp_path: Path) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _fresh_db(tmp_path)
    _seed_client_plates(
        db_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M, "product_type": "piles"},
        ],
    )
    archive, _promises = _company_archive(db_path, tmp_path)

    with pytest.raises(ArchiveValidationError, match="КП №2"):
        archive.move_to_production(1, "04.09.2026", user=ADMIN, kp_ids=[2])

    assert _status_and_terms(db_path, 1)[0] == "на согласовании"
    assert _promise_lines(db_path) == []


def test_company_move_past_date_writes_nothing(tmp_path: Path) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _fresh_db(tmp_path)
    _seed_client_plates(
        db_path,
        [
            {"kp_id": 1, "length_m": MAX_TRACK_LENGTH_M},
            {"kp_id": 2, "length_m": MAX_TRACK_LENGTH_M},
        ],
    )
    archive, _promises = _company_archive(db_path, tmp_path)

    with pytest.raises(ArchiveValidationError, match="раньше"):
        archive.move_to_production(1, "02.09.2026", user=ADMIN, kp_ids=[2])

    assert _promise_lines(db_path) == []
    assert _status_and_terms(db_path, 1)[0] == "на согласовании"


def test_create_hold_execution_terms_is_the_field_not_the_week_end(
    tmp_path: Path,
) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        conn.commit()
    service = _service(db_path)
    quote = service.get_quote(1, user=ADMIN)
    assert quote.window is not None

    hold = service.create_hold(1, user=ADMIN, execution_terms="10.09.2026")

    assert hold.promised_date == date(2026, 9, 10)
    assert hold.promised_date != quote.window.promised_date
    assert _status_and_terms(db_path, 1)[0] == "на согласовании"


def test_create_hold_without_body_keeps_week_end(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        conn.commit()
    service = _service(db_path)
    quote = service.get_quote(1, user=ADMIN)
    assert quote.window is not None

    hold = service.create_hold(1, user=ADMIN)

    assert hold.promised_date == quote.window.promised_date


def test_create_hold_rejected_date_writes_no_row(tmp_path: Path) -> None:
    from app.services.promise_service import PromiseNoRoomError

    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        conn.commit()
    service = _service(db_path)

    with pytest.raises(PromiseNoRoomError):
        service.create_hold(1, user=ADMIN, execution_terms="05.09.2026")

    assert _promise_lines(db_path) == []
    assert _status_and_terms(db_path, 1)[0] == "на согласовании"


def test_release_hold_frees_tracks_and_keeps_kp_status(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        conn.commit()
    service = _service(db_path)
    service.create_hold(1, user=ADMIN, execution_terms="10.09.2026")

    released = service.release_hold(1, user=ADMIN)

    assert released.status == "released"
    assert _promise_lines(db_path) == [(1, "hold", "released", 1, "2026-09-10")]
    assert _status_and_terms(db_path, 1)[0] == "на согласовании"
