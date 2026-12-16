"""T1: find_tail внутри одного плана и resolve по допущению 1."""

from __future__ import annotations

from pathlib import Path

import pytest

from core.config.constants import TRACK_LENGTH_M
from core.plan_tail import find_tail, resolve

_ROOT = Path(__file__).resolve().parents[1]
_SHORT = 40.0
_EARLIER = "2026-09-09"
_DAY = "2026-09-10"
_LATER = "2026-09-11"


def _track(*lengths: float, label: str | None = None) -> dict:
    track: dict = {"items": [{"length": length} for length in lengths]}
    if label is not None:
        track["label"] = label
    return track


def _day(*tracks: dict, completed: bool = False) -> dict:
    day: dict = {"tracks": list(tracks)}
    if completed:
        day["completed"] = True
    return day


def _plan(
    plan_id: int,
    *days: tuple[str, dict],
    created_at: str = "2026-09-01T10:00:00",
) -> dict:
    return {
        "id": plan_id,
        "created_at": created_at,
        "days": {date: day for date, day in days},
    }


def test_find_tail_and_resolve_do_not_touch_app_or_io() -> None:
    source = (_ROOT / "core" / "plan_tail.py").read_text(encoding="utf-8")
    assert "import app" not in source
    assert "from app" not in source
    assert "open(" not in source
    assert "sqlite3" not in source


def test_last_short_track_of_the_only_day_is_the_tail() -> None:
    plan = _plan(1, (_DAY, _day(_track(70.0), _track(_SHORT))))
    before = [id(item) for item in plan["days"][_DAY]["tracks"][0]["items"]]

    found = find_tail(plan)

    assert found.tail is not None
    assert found.slot_label is None
    assert found.tail["date"] == _DAY
    assert found.tail["index"] == 1
    assert found.tail["length_m"] == pytest.approx(_SHORT)
    assert found.tail["gap_m"] == pytest.approx(TRACK_LENGTH_M - _SHORT)
    assert [id(item) for item in plan["days"][_DAY]["tracks"][0]["items"]] == before


def test_length_is_recalculated_from_items() -> None:
    track = _track(30.0, 20.0)
    track["length"] = 200.0
    found = find_tail(_plan(1, (_DAY, _day(track))))
    assert found.tail is not None
    assert found.tail["length_m"] == pytest.approx(50.0)
    assert found.tail["gap_m"] == pytest.approx(TRACK_LENGTH_M - 50.0)


def test_full_last_track_is_not_a_tail() -> None:
    at_limit = TRACK_LENGTH_M - 0.01
    full = find_tail(_plan(1, (_DAY, _day(_track(TRACK_LENGTH_M)))))
    boundary = find_tail(_plan(1, (_DAY, _day(_track(at_limit)))))
    assert full.tail is None
    assert full.slot_label is None
    assert boundary.tail is None


def test_track_just_under_the_limit_is_a_tail() -> None:
    length = TRACK_LENGTH_M - 0.01 - 0.01
    found = find_tail(_plan(1, (_DAY, _day(_track(length)))))
    assert found.tail is not None
    assert found.tail["length_m"] == pytest.approx(length)


def test_completed_latest_day_hides_an_earlier_short_track() -> None:
    plan = _plan(
        1,
        (_EARLIER, _day(_track(_SHORT))),
        (_DAY, _day(_track(_SHORT), completed=True)),
    )
    found = find_tail(plan)
    assert found.tail is None
    assert found.slot_label is None


def test_several_short_tracks_keep_only_the_last() -> None:
    plan = _plan(1, (_DAY, _day(_track(10.0), _track(20.0), _track(30.0))))
    found = find_tail(plan)
    assert found.tail is not None
    assert found.tail["index"] == 2
    assert found.tail["length_m"] == pytest.approx(30.0)


def test_empty_plan_has_no_tail() -> None:
    assert find_tail({"id": 1, "days": {}}) .tail is None
    assert find_tail({"id": 1, "days": {_DAY: {"tracks": []}}}) .tail is None
    assert resolve([]) is None


@pytest.mark.parametrize("label", ["РЕСКЬЮ", "FALLBACK"])
def test_rescue_or_fallback_label_is_not_a_tail_and_stays_visible(label: str) -> None:
    plan = _plan(
        1,
        (_DAY, _day(_track(_SHORT), _track(15.0, label=label))),
    )
    found = find_tail(plan)
    assert found.tail is None
    assert found.slot_label == label


def test_ordinary_label_does_not_block_a_short_tail() -> None:
    plan = _plan(1, (_DAY, _day(_track(_SHORT, label="Нагрузка 8п"))))
    found = find_tail(plan)
    assert found.tail is not None
    assert found.slot_label is None


def test_day_closed_in_any_plan_is_not_a_candidate() -> None:
    older = _plan(
        1,
        (_EARLIER, _day(_track(_SHORT))),
        (_DAY, _day(_track(12.0))),
        created_at="2026-09-01T10:00:00",
    )
    newer = _plan(
        2,
        (_DAY, _day(_track(_SHORT), completed=True)),
        created_at="2026-09-02T10:00:00",
    )
    chosen = resolve([older, newer])
    assert chosen is not None
    assert chosen.date == _EARLIER
    assert chosen.plan_id == 1
    assert chosen.tail is not None
    assert chosen.tail["length_m"] == pytest.approx(_SHORT)


def test_newer_plan_wins_and_an_older_short_track_is_not_the_tail() -> None:
    older = _plan(
        1,
        (_DAY, _day(_track(_SHORT))),
        created_at="2026-09-01T10:00:00",
    )
    newer = _plan(
        2,
        (_DAY, _day(_track(TRACK_LENGTH_M))),
        created_at="2026-09-03T10:00:00",
    )
    chosen = resolve([newer, older])
    assert chosen is not None
    assert chosen.plan_id == 2
    assert chosen.date == _DAY
    assert chosen.tail is None
    own = find_tail(older)
    assert own.tail is not None
    assert own.tail["date"] == _DAY


def test_equal_created_at_picks_the_larger_id() -> None:
    first = _plan(1, (_DAY, _day(_track(11.0))), created_at="2026-09-02T10:00:00")
    second = _plan(2, (_DAY, _day(_track(22.0))), created_at="2026-09-02T10:00:00")
    chosen = resolve([first, second])
    assert chosen is not None
    assert chosen.plan_id == 2
    assert chosen.tail is not None
    assert chosen.tail["length_m"] == pytest.approx(22.0)


def test_resolve_reports_rescue_on_the_chosen_plan_without_a_tail() -> None:
    older = _plan(
        1,
        (_DAY, _day(_track(_SHORT))),
        created_at="2026-09-01T10:00:00",
    )
    newer = _plan(
        4,
        (_DAY, _day(_track(18.0, label="FALLBACK"))),
        created_at="2026-09-04T10:00:00",
    )
    chosen = resolve([older, newer])
    assert chosen is not None
    assert chosen.plan_id == 4
    assert chosen.tail is None
    assert chosen.slot_label == "FALLBACK"


def test_resolve_uses_the_chosen_day_not_a_later_full_day_of_the_same_plan() -> None:
    plan = _plan(
        7,
        (_DAY, _day(_track(_SHORT))),
        (_LATER, _day(_track(TRACK_LENGTH_M))),
    )
    other = _plan(
        8,
        (_LATER, _day(_track(10.0), completed=True)),
        created_at="2026-09-05T10:00:00",
    )
    chosen = resolve([plan, other])
    assert chosen is not None
    assert chosen.date == _DAY
    assert chosen.plan_id == 7
    assert chosen.tail is not None
    assert find_tail(plan).tail is None
