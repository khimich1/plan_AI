"""T4: свободные слоты всех планов и число плит, которым не хватило места."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest

from core.production.capacity import get_day_capacity
from core.production.tail_append import (
    TailSlotError,
    count_physical_plates,
    free_slots,
    require_fill_not_before,
)

_ROOT = Path(__file__).resolve().parents[1]
DAY = date(2026, 9, 10)
EARLIER = date(2026, 9, 9)


def test_free_slots_include_the_plan_being_edited() -> None:
    capacity = get_day_capacity(DAY, {DAY: 5})
    # В редактируемом плане уже 2 дорожки. Старый путь их вычел бы.
    assert free_slots(DAY, capacity=capacity, occupied=2, completed=False) == 3


def test_override_zero_and_two() -> None:
    assert get_day_capacity(DAY, {DAY: 0}) == 0
    assert free_slots(
        DAY, capacity=get_day_capacity(DAY, {DAY: 0}), occupied=0, completed=False
    ) == 0
    assert free_slots(
        DAY, capacity=get_day_capacity(DAY, {DAY: 2}), occupied=0, completed=False
    ) == 2


def test_completed_flag_does_not_zero_remaining_slots() -> None:
    """Завершение плана не обнуляет день: слоты = ёмкость минус занятость."""
    assert free_slots(DAY, capacity=3, occupied=2, completed=True) == 1
    assert free_slots(DAY, capacity=3, occupied=3, completed=False) == 0
    assert free_slots(DAY, capacity=3, occupied=0, completed=True) == 3


def test_fill_before_the_plan_last_day_is_422() -> None:
    with pytest.raises(TailSlotError) as exc:
        require_fill_not_before((EARLIER,), last_day=DAY)
    assert exc.value.status_code == 422
    require_fill_not_before((DAY,), last_day=DAY)


def test_physical_plate_count_includes_secondary_cuts() -> None:
    tracks = [
        {
            "items": [
                {"layout_uid": "root", "secondary_cuts": [{}, {}]},
                {"layout_uid": "whole"},
            ]
        }
    ]
    assert count_physical_plates(tracks) == 4


def test_new_slot_path_does_not_use_the_constant_or_exclude_plan() -> None:
    source = (_ROOT / "core" / "production" / "tail_append.py").read_text(encoding="utf-8")
    assert "exclude_plan_id" not in source
    assert "MAX_TRACKS_PER_DAY" not in source


def test_old_build_path_still_excludes_the_plan_being_edited() -> None:
    """C10 остаётся на старом пути: этот тест фиксирует его и путь не чинит."""
    source = (_ROOT / "core" / "production" / "planning.py").read_text(encoding="utf-8")
    assert "exclude_plan_id=config.active_plan_id" in source
