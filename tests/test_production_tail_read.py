"""Лёгкое чтение плана на дописи: resolve, без оптимизатора и без записи."""

from __future__ import annotations

import json
import sqlite3

import pytest
from fastapi.testclient import TestClient

from tests.helpers import production_api_fixtures as paf

API_PREFIX = paf.API_PREFIX
_READ_URL = f"{API_PREFIX}/tail-read"
_TAIL_DAY = "2026-09-10"
_NEXT_DAY = "2026-09-11"
_CLOSED_CAPACITY_DAY = "2026-09-12"


def _insert_plan(
    db_path: str,
    plan_id: str,
    *,
    created_at: str,
    day: str,
    length_m: float,
    version: int,
    active: int = 0,
    completed: bool = False,
) -> None:
    day_payload: dict = {"tracks": [{"items": [{"length": length_m}]}]}
    if completed:
        day_payload["completed"] = True
    payload = {
        "id": plan_id,
        "created_at": created_at,
        "days": {day: day_payload},
    }
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO production_plans (id, payload_json, version, is_active)
            VALUES (?, ?, ?, ?)
            """,
            (plan_id, json.dumps(payload), version, active),
        )
        conn.commit()


def _stored_plans(db_path: str) -> list[tuple]:
    with sqlite3.connect(db_path) as conn:
        return conn.execute(
            "SELECT id, payload_json, version, is_active FROM production_plans ORDER BY id"
        ).fetchall()


def test_tail_read_without_plans_is_empty(
    production_api_client: TestClient,
    production_admin_cookie: dict[str, str],
) -> None:
    response = production_api_client.get(_READ_URL, cookies=production_admin_cookie)
    assert response.status_code == 200, response.text
    assert response.json() == {
        "plan_id": None,
        "version": None,
        "tail_day": None,
        "free_slots": {},
    }


def test_tail_read_uses_resolve_not_the_active_plan(
    production_api_client: TestClient,
    production_admin_cookie: dict[str, str],
    production_api_db: str,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import core.plan_tail as plan_tail

    _insert_plan(
        production_api_db,
        "plan-old",
        created_at="2026-09-01T10:00:00",
        day="2026-09-01",
        length_m=40.0,
        version=1,
        active=1,
    )
    _insert_plan(
        production_api_db,
        "plan-new",
        created_at="2026-09-03T10:00:00",
        day=_TAIL_DAY,
        length_m=40.0,
        version=4,
        active=0,
    )
    saved = production_api_client.put(
        f"{API_PREFIX}/day-capacity",
        json={"date": _CLOSED_CAPACITY_DAY, "max_tracks": 0},
        cookies=production_admin_cookie,
    )
    assert saved.status_code == 200, saved.text

    calls: list[object] = []
    real_resolve = plan_tail.resolve

    def spy(plans):
        calls.append(plans)
        return real_resolve(plans)

    def optimizer_must_not_run(*args, **kwargs):
        raise AssertionError("optimizer")

    monkeypatch.setattr(plan_tail, "resolve", spy)
    monkeypatch.setattr("core.production.planning.optimize", optimizer_must_not_run)
    monkeypatch.setattr(
        "app.services.production_substrate_service.optimize_with_cascading_longitudinal_cuts",
        optimizer_must_not_run,
    )
    before = _stored_plans(production_api_db)

    response = production_api_client.get(_READ_URL, cookies=production_admin_cookie)

    assert response.status_code == 200, response.text
    payload = response.json()
    assert set(payload) == {"plan_id", "version", "tail_day", "free_slots"}
    assert payload["plan_id"] == "plan-new"
    assert payload["version"] == 4
    assert payload["tail_day"] == _TAIL_DAY
    assert payload["free_slots"][_TAIL_DAY] == 2
    assert payload["free_slots"][_NEXT_DAY] == 3
    assert payload["free_slots"][_CLOSED_CAPACITY_DAY] == 0
    assert "2026-09-09" not in payload["free_slots"]
    assert len(calls) == 1
    assert _stored_plans(production_api_db) == before


def test_tail_read_reaches_the_launch_date(
    production_api_client: TestClient,
    production_admin_cookie: dict[str, str],
    production_api_db: str,
) -> None:
    from datetime import date, timedelta

    _insert_plan(
        production_api_db,
        "plan-new",
        created_at="2026-09-03T10:00:00",
        day=_TAIL_DAY,
        length_m=40.0,
        version=4,
    )
    launch = date.fromisoformat(_TAIL_DAY) + timedelta(days=80)
    response = production_api_client.get(
        _READ_URL,
        params={"until": launch.isoformat()},
        cookies=production_admin_cookie,
    )
    assert response.status_code == 200, response.text
    slots = response.json()["free_slots"]
    assert launch.isoformat() in slots
    assert slots[launch.isoformat()] == 3
    assert "2026-09-09" not in slots


def test_tail_read_without_a_plan_returns_the_asked_span(
    production_api_client: TestClient,
    production_admin_cookie: dict[str, str],
) -> None:
    response = production_api_client.get(
        _READ_URL,
        params={"since": "2026-09-02", "until": "2026-09-04"},
        cookies=production_admin_cookie,
    )
    assert response.status_code == 200, response.text
    payload = response.json()
    assert payload["plan_id"] is None
    assert payload["tail_day"] is None
    assert payload["free_slots"]["2026-09-02"] == 3
    assert payload["free_slots"]["2026-09-04"] == 3
    assert "2026-09-01" not in payload["free_slots"]
    assert "2026-09-05" not in payload["free_slots"]


def test_tail_read_mixed_day_keeps_one_slot_and_a_full_day_stays_zero(
    production_api_client: TestClient,
    production_admin_cookie: dict[str, str],
    production_api_db: str,
) -> None:
    """Одна выполненная и одна запланированная дорожка при ёмкости 3 оставляют 1 слот."""
    for index in range(3):
        _insert_plan(
            production_api_db,
            f"plan-full-{index}",
            created_at=f"2026-09-01T10:0{index}:00",
            day="2026-09-08",
            length_m=40.0,
            version=1,
        )
    _insert_plan(
        production_api_db,
        "plan-done",
        created_at="2026-09-02T10:00:00",
        day="2026-09-10",
        length_m=40.0,
        version=1,
        completed=True,
    )
    _insert_plan(
        production_api_db,
        "plan-open",
        created_at="2026-09-03T10:00:00",
        day="2026-09-10",
        length_m=40.0,
        version=1,
    )

    response = production_api_client.get(_READ_URL, cookies=production_admin_cookie)

    assert response.status_code == 200, response.text
    slots = response.json()["free_slots"]
    assert slots["2026-09-10"] == 1
    assert slots["2026-09-08"] == 0


def test_tail_read_manager_forbidden(
    production_api_client: TestClient,
    production_manager_cookie: dict[str, str],
) -> None:
    response = production_api_client.get(_READ_URL, cookies=production_manager_cookie)
    assert response.status_code == 403
