"""Нарезка остатка после дописи в сохранённый хвост.

Хвост не передаётся в ``top_up_tracks_from_following``. Второй ILP нет.
"""

from __future__ import annotations

import copy
from dataclasses import dataclass
from typing import Any

from core.config.constants import TRACK_LENGTH_M
from core.track_top_up import recalc_track, top_up_saved_tail, top_up_tracks_from_following
from core.visualization.layout import (
    LayoutIntegrityError,
    TrackLayoutInvariantError,
    split_sequence_into_tracks,
)

_SPLIT_ERRORS = (TrackLayoutInvariantError, LayoutIntegrityError)


class TailSlotError(Exception):
    """Слот дописи недоступен. API отдаёт 422."""

    status_code = 422


def free_slots(
    day: object,
    *,
    capacity: int,
    occupied: int,
    completed: bool,
) -> int:
    """Ёмкость минус все дорожки дня. Завершение одного плана слоты не обнуляет.

    День, закрытый целиком, допись отвергает отдельно: эта формула его не обнуляет.
    """
    del day, completed
    return max(0, int(capacity) - max(0, int(occupied)))


def require_fill_not_before(dates: list | tuple, *, last_day) -> None:
    """Дата ``fill_targets`` раньше последнего дня плана — 422."""
    for raw in dates:
        if raw < last_day:
            raise TailSlotError(
                "Дата слота раньше последнего дня плана."
            )


def count_physical_plates(tracks: list[dict[str, Any]]) -> int:
    """Физические плиты: корень и каждый элемент ``secondary_cuts``."""
    total = 0
    for track in tracks:
        if not isinstance(track, dict):
            continue
        for item in track.get("items") or []:
            if not isinstance(item, dict):
                continue
            total += 1
            cuts = item.get("secondary_cuts") or []
            if isinstance(cuts, list):
                total += sum(1 for cut in cuts if isinstance(cut, dict))
    return total


@dataclass(slots=True)
class TailAppendResult:
    moved_plates: int
    moved_m: float
    new_tracks: list[dict[str, Any]]
    top_up_skipped_reason: str | None = None


def resplit_remainder(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Один ``split_sequence_into_tracks(..., strict_layout_integrity=True)`` и ``recalc_track``."""
    if not items:
        return []
    tracks = split_sequence_into_tracks(
        list(items),
        TRACK_LENGTH_M,
        strict_layout_integrity=True,
    )
    ready: list[dict[str, Any]] = []
    for track in tracks or []:
        if not isinstance(track, dict):
            continue
        recalc_track(track)
        ready.append(track)
    return ready


def apply_saved_tail(
    tail_track: dict[str, Any],
    new_tracks: list[dict[str, Any]],
    *,
    top_up_from_following: bool | None = None,
) -> TailAppendResult:
    """Дописывает хвост и режет остаток. Отказ нарезки откатывает допись."""
    tail_snapshot = copy.deepcopy(tail_track)
    new_snapshot = copy.deepcopy(new_tracks)
    moved = top_up_saved_tail(tail_track, new_tracks)
    remaining = [
        item
        for track in new_tracks
        if isinstance(track, dict)
        for item in (track.get("items") or [])
        if isinstance(item, dict)
    ]
    try:
        resplit = resplit_remainder(remaining)
    except _SPLIT_ERRORS as exc:
        tail_track.clear()
        tail_track.update(copy.deepcopy(tail_snapshot))
        new_tracks[:] = copy.deepcopy(new_snapshot)
        return TailAppendResult(
            moved_plates=0,
            moved_m=0.0,
            new_tracks=new_tracks,
            top_up_skipped_reason=f"{type(exc).__name__}: {exc}",
        )

    if _following_enabled(top_up_from_following) and resplit:
        top_up_tracks_from_following(resplit)
        for track in resplit:
            recalc_track(track)
    new_tracks[:] = resplit
    return TailAppendResult(
        moved_plates=moved.moved_plates,
        moved_m=moved.moved_m,
        new_tracks=new_tracks,
        top_up_skipped_reason=None,
    )


def _following_enabled(flag: bool | None) -> bool:
    if flag is not None:
        return bool(flag)
    from core.config.settings import get_settings

    return bool(get_settings().track_top_up_from_following)


__all__ = [
    "TailAppendResult",
    "TailSlotError",
    "apply_saved_tail",
    "count_physical_plates",
    "free_slots",
    "require_fill_not_before",
    "resplit_remainder",
]
