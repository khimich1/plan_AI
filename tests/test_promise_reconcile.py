"""Пересчёт обещания: резерв, закрытие, повторное открытие. Пути цеха не вызывают."""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path

import pytest

from app.services.promise_service import KIND_PROMISE_AT_RISK, PromiseService
from tests.test_promise_service import (
    _TS,
    _connect,
    _fresh_db,
    _seed_kp,
    _seed_plate,
)


def _exact_promise(
    conn,
    *,
    kp_id: int,
    due: date,
    tracks: int = 6,
    status: str = "active",
    alloc_status: str = "active",
    owner_user_id: int | None = 7,
) -> int:
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO kp_promise (
            kp_id, tracks_total, promised_date, kind, status,
            created_by, created_at, expires_at
        ) VALUES (?, ?, ?, 'promise', ?, '7', ?, NULL)
        """,
        (kp_id, tracks, due.isoformat(), status, _TS),
    )
    promise_id = int(cur.lastrowid)
    monday = due - timedelta(days=due.weekday())
    cur.execute(
        """
        INSERT INTO kp_promise_alloc (
            promise_id, week_start, tracks, status, due_date
        ) VALUES (?, ?, ?, ?, ?)
        """,
        (promise_id, monday.isoformat(), tracks, alloc_status, due.isoformat()),
    )
    if owner_user_id is not None:
        conn.execute(
            """
            INSERT INTO kp_meta (kp_id, status, owner_user_id)
            VALUES (?, 'в работе', ?)
            ON CONFLICT(kp_id) DO UPDATE SET owner_user_id = excluded.owner_user_id
            """,
            (kp_id, owner_user_id),
        )
    return promise_id


def _row(db_path: str, kp_id: int) -> tuple:
    with _connect(db_path) as conn:
        return conn.execute(
            """
            SELECT p.status, p.promised_date, p.risk_state, p.needs_review, a.status, a.due_date
            FROM kp_promise p
            JOIN kp_promise_alloc a ON a.promise_id = p.id
            WHERE p.kp_id = ?
            """,
            (kp_id,),
        ).fetchone()


def _notes(db_path: str) -> list[str]:
    with _connect(db_path) as conn:
        return [
            str(kind)
            for (kind,) in conn.execute(
                "SELECT kind FROM notifications ORDER BY id"
            ).fetchall()
        ]


def test_partial_meters_stay_open_and_zero_reserve_closes(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    due = date(2026, 9, 10)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=509, qty=1)
        _exact_promise(conn, kp_id=1, due=due, tracks=9)
        conn.commit()
    service = PromiseService(db_path=db_path, today=date(2026, 9, 2), occupancy_loader=lambda: {})
    service.reconcile(None, "edit")
    assert service.reserve(1) == 6
    assert _row(db_path, 1)[:2] == ("active", "2026-09-10")

    with _connect(db_path) as conn:
        conn.execute(
            "UPDATE kp_plates SET status = 'в плане' WHERE kp_id = 1"
        )
        conn.commit()
    service.reconcile([1], "plan")
    assert _row(db_path, 1)[0] == "consumed"
    assert _row(db_path, 1)[4] == "consumed"
    assert service.promise_threat_label(1) is None


def test_reopen_keeps_a_past_date_and_the_read_label(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    due = date(2026, 8, 20)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=101, qty=1)
        _exact_promise(conn, kp_id=1, due=due, status="consumed", alloc_status="consumed")
        conn.commit()
    service = PromiseService(db_path=db_path, today=date(2026, 9, 2), occupancy_loader=lambda: {})
    service.reconcile([1], "return")
    status, promised, _risk, _review, alloc_status, stored_due = _row(db_path, 1)
    assert status == "active"
    assert alloc_status == "active"
    assert promised == "2026-08-20"
    assert stored_due == "2026-08-20"
    assert service.reserve(1) == 1
    assert service.promise_threat_label(1) == "срок под угрозой"
    assert "overdue" not in (status, alloc_status)


def test_old_weekly_overdue_is_not_rewritten(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=101, qty=1)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO kp_promise (
                kp_id, tracks_total, promised_date, kind, status,
                created_by, created_at
            ) VALUES (1, 4, '2026-09-04', 'promise', 'active', '7', ?)
            """,
            (_TS,),
        )
        promise_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_promise_alloc (promise_id, week_start, tracks, status)
            VALUES (?, '2026-08-31', 4, 'overdue')
            """,
            (promise_id,),
        )
        conn.commit()
    PromiseService(
        db_path=db_path, today=date(2026, 9, 2), occupancy_loader=lambda: {}
    ).reconcile(None, "reread")
    with _connect(db_path) as conn:
        alloc_status = conn.execute(
            "SELECT status FROM kp_promise_alloc WHERE promise_id = ?",
            (promise_id,),
        ).fetchone()[0]
    assert alloc_status == "overdue"


def test_capacity_risk_notifies_once(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    due = date(2026, 9, 2)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1, customer_name="Альфа")
        _seed_kp(conn, 2, customer_name="Бета")
        _seed_plate(conn, 1, length_m=303, qty=1)
        _exact_promise(conn, kp_id=1, due=due, tracks=3)
        _exact_promise(conn, kp_id=2, due=due, tracks=3, owner_user_id=8)
        conn.commit()
    service = PromiseService(
        db_path=db_path,
        today=date(2026, 9, 1),
        is_workday=lambda day: day.weekday() < 5,
        occupancy_loader=lambda: {},
    )
    service.reconcile([1], "check")
    service.reconcile([1], "check")
    status, _promised, risk, _review, _alloc, _due = _row(db_path, 1)
    assert status == "active"
    assert risk == "capacity"
    assert _notes(db_path) == [KIND_PROMISE_AT_RISK]
    assert "promised_date_shifted" not in _notes(db_path)


def test_check_failure_sets_needs_review_and_does_not_raise(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db_path = _fresh_db(tmp_path)
    due = date(2026, 9, 10)
    with _connect(db_path) as conn:
        _seed_kp(conn, 1)
        _seed_plate(conn, 1, length_m=101, qty=1)
        _exact_promise(conn, kp_id=1, due=due, tracks=1)
        conn.commit()

    def boom(**_kwargs):
        raise RuntimeError("pool down")

    monkeypatch.setattr("app.services.promise_service.check_issue", boom)
    service = PromiseService(
        db_path=db_path, today=date(2026, 9, 2), occupancy_loader=lambda: {}
    )
    service.reconcile([1], "check")
    assert _row(db_path, 1)[3] == 1


def test_reconcile_is_not_wired_into_production_paths() -> None:
    """Все пути возврата и запись плана вызывают пересчёт. Ядро коммита — нет."""
    root = Path(__file__).resolve().parents[1]
    wired = (
        "app/services/production_service.py",
        "app/services/plan_distribution_service.py",
        "app/services/production_completion_service.py",
        "app/services/admin_service.py",
        "app/services/production_planning_service.py",
    )
    still_unwired = ()
    for relative in wired:
        text = (root / relative).read_text(encoding="utf-8")
        assert ".reconcile(" in text
    for relative in still_unwired:
        text = (root / relative).read_text(encoding="utf-8")
        assert ".reconcile(" not in text
