"""Чистые check_issue и find_earliest. Пример X/Y — с запасом на своей дате."""

from __future__ import annotations

import ast
from datetime import date, timedelta
from pathlib import Path

import pytest

from core.production.promise_pool import (
    POOL_MARGIN_TRACKS,
    Obligation,
    PoolCell,
    check_issue,
    find_earliest,
    layout_pools,
)

TODAY = date(2026, 11, 23)  # Monday; start is Tue 24.11
TUE = date(2026, 11, 24)
THU = date(2026, 11, 26)
FRI = date(2026, 11, 27)
MON = date(2026, 11, 30)
NEXT_TUE = date(2026, 12, 1)


def _weekdays(day: date) -> bool:
    return day.weekday() < 5


def _issue(**kwargs):
    base = dict(
        today=TODAY,
        occupancy={TUE: 2},
        knob=3,
        is_workday=_weekdays,
    )
    base.update(kwargs)
    return check_issue(**base)


def test_margin_constant_stays_one() -> None:
    assert POOL_MARGIN_TRACKS == 1


def test_example_x_fits_and_y_does_not_with_margin_on_its_own_date() -> None:
    booked = (
        Obligation(kp_id=1, tracks=7, due=FRI, label="A", issued_seq=1),
    )
    ok_x = _issue(due=THU, tracks=3, obligations=booked)
    assert ok_x.ok is True
    assert ok_x.blocker is None

    with_x = booked + (
        Obligation(kp_id=2, tracks=3, due=THU, label="X", issued_seq=2),
    )
    denied = _issue(due=THU, tracks=3, obligations=with_x)
    assert denied.ok is False
    assert denied.earliest == NEXT_TUE
    assert denied.blocker == "Мешает: КП A (пт 27.11)"
    assert "X" not in denied.blocker
    assert find_earliest(
        today=TODAY,
        tracks=3,
        obligations=with_x,
        occupancy={TUE: 2},
        knob=3,
        is_workday=_weekdays,
    ) == NEXT_TUE


def test_monday_after_the_example_still_has_no_room_for_y() -> None:
    obligations = (
        Obligation(kp_id=1, tracks=7, due=FRI, label="A", issued_seq=1),
        Obligation(kp_id=2, tracks=3, due=THU, label="X", issued_seq=2),
    )
    monday = _issue(due=MON, tracks=3, obligations=obligations)
    tuesday = _issue(due=NEXT_TUE, tracks=3, obligations=obligations)
    assert monday.ok is False
    assert tuesday.ok is True


def test_closed_day_is_not_a_candidate() -> None:
    wednesday = date(2026, 11, 25)
    decision = _issue(
        due=wednesday,
        tracks=1,
        obligations=(),
        day_capacity={wednesday: 0},
    )
    assert decision.ok is False
    assert decision.earliest == THU


def test_overfull_start_day_moves_the_earliest_date() -> None:
    decision = _issue(
        due=TUE,
        tracks=1,
        obligations=(),
        occupancy={TUE: 5},
        day_capacity={TUE: 5},
    )
    assert decision.ok is False
    assert decision.earliest == date(2026, 11, 25)


def test_hold_occupies_its_own_date() -> None:
    hold = Obligation(
        kp_id=4,
        tracks=7,
        due=THU,
        label="H",
        issued_seq=1,
        kind="hold",
    )
    decision = _issue(due=THU, tracks=3, obligations=(hold,))
    assert decision.ok is False
    assert "H" in (decision.blocker or "")


def test_weekly_row_sits_on_the_last_workday_not_the_whole_week() -> None:
    weekly = Obligation(
        kp_id=8,
        tracks=9,
        due=None,
        week_start=date(2026, 11, 23),
        label="W",
        issued_seq=1,
    )
    wednesday = date(2026, 11, 25)
    inside = _issue(due=wednesday, tracks=1, obligations=(weekly,))
    friday = _issue(due=FRI, tracks=1, obligations=(weekly,))
    assert inside.ok is True
    assert friday.ok is False


def test_date_beyond_26_weeks_is_rejected() -> None:
    too_far = TODAY + timedelta(weeks=26, days=1)
    decision = _issue(due=too_far, tracks=1, obligations=())
    assert decision.ok is False
    assert decision.earliest is None or decision.earliest <= TODAY + timedelta(weeks=26)


def test_requested_date_names_the_larger_existing_promise() -> None:
    small = Obligation(kp_id=1, tracks=2, due=THU, label="S", issued_seq=1)
    large = Obligation(kp_id=2, tracks=6, due=THU, label="L", issued_seq=2)
    decision = _issue(due=THU, tracks=3, obligations=(small, large), occupancy={})
    assert decision.ok is False
    assert decision.blocker == "Мешает: КП L (чт 26.11)"


def test_equal_tracks_name_the_earlier_issue() -> None:
    later = Obligation(kp_id=1, tracks=4, due=THU, label="Later", issued_seq=5)
    earlier = Obligation(kp_id=2, tracks=4, due=THU, label="Earlier", issued_seq=1)
    decision = _issue(
        due=THU, tracks=3, obligations=(later, earlier), occupancy={}
    )
    assert decision.blocker == "Мешает: КП Earlier (чт 26.11)"


def test_own_obligation_is_excluded() -> None:
    own = Obligation(kp_id=9, tracks=8, due=FRI, label="Self", issued_seq=1)
    decision = _issue(due=THU, tracks=3, obligations=(own,), exclude_kp_id=9)
    assert decision.ok is True


def test_company_excludes_both_ids_and_adds_margin_once() -> None:
    """Сумма двух КП вынимает оба id. Запас один: 6+1 влезает в 7, 6+2 нет."""
    own_a = Obligation(kp_id=9, tracks=8, due=FRI, label="A", issued_seq=1)
    own_b = Obligation(kp_id=10, tracks=8, due=FRI, label="B", issued_seq=2)
    company = _issue(
        due=THU,
        tracks=6,
        obligations=(own_a, own_b),
        exclude_kp_ids=(9, 10),
    )
    assert company.ok is True
    twice = _issue(
        due=THU,
        tracks=6,
        obligations=(own_a, own_b),
        exclude_kp_ids=(9, 10),
        margin=2,
    )
    assert twice.ok is False
    only_one = _issue(
        due=THU,
        tracks=6,
        obligations=(own_a, own_b),
        exclude_kp_id=9,
    )
    assert only_one.ok is False
    assert find_earliest(
        today=TODAY,
        tracks=6,
        obligations=(own_a, own_b),
        occupancy={TUE: 2},
        knob=3,
        is_workday=_weekdays,
        exclude_kp_ids=(9, 10),
    ) == THU


WED = date(2026, 11, 25)
SAT = date(2026, 11, 28)


def test_layout_packs_pools_by_date_and_skips_closed_days() -> None:
    obligations = (
        Obligation(kp_id=1, tracks=3, due=THU, label="Икс", issued_seq=2),
        Obligation(kp_id=2, tracks=7, due=FRI, label="Альфа", issued_seq=1),
    )
    laid = layout_pools(
        today=TODAY,
        obligations=obligations,
        occupancy={TUE: 2},
        knob=3,
        is_workday=_weekdays,
    )
    assert laid.pool_start == TUE
    assert [(row.due_date, row.tracks, row.kp_count) for row in laid.pools] == [
        (THU, 3, 1),
        (FRI, 7, 1),
    ]
    assert laid.cells["2026-11-24"] == (PoolCell(THU, 1),)
    assert laid.cells["2026-11-25"] == (PoolCell(THU, 2), PoolCell(FRI, 1))
    assert laid.cells["2026-11-26"] == (PoolCell(FRI, 3),)
    assert laid.cells["2026-11-27"] == (PoolCell(FRI, 3),)
    assert SAT in laid.closed_days
    assert "2026-11-28" not in laid.cells
    assert all(
        set(cell.__slots__) == {"due_date", "tracks"}
        for slices in laid.cells.values()
        for cell in slices
    )
    assert layout_pools(
        today=TODAY,
        obligations=obligations,
        occupancy={TUE: 2},
        knob=3,
        is_workday=_weekdays,
    ) == laid


def test_zero_capacity_day_is_closed_and_not_filled() -> None:
    laid = layout_pools(
        today=TODAY,
        obligations=(Obligation(kp_id=1, tracks=2, due=THU, label="Икс"),),
        occupancy={},
        knob=3,
        day_capacity={WED: 0},
        is_workday=_weekdays,
    )
    assert WED in laid.closed_days
    assert "2026-11-25" not in laid.cells
    assert laid.cells["2026-11-24"] == (PoolCell(THU, 2),)


def test_module_has_no_app_or_io() -> None:
    source = (
        Path(__file__).resolve().parents[1] / "core" / "production" / "promise_pool.py"
    ).read_text(encoding="utf-8")
    tree = ast.parse(source)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("app")
                assert alias.name != "sqlite3"
        elif isinstance(node, ast.ImportFrom):
            module = node.module or ""
            assert not module.startswith("app")
            assert module != "sqlite3"
        elif isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
            assert node.func.id != "open"
