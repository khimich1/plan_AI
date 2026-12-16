"""Хвост сохранённого плана: чистый поиск без чтения базы и без app.*.

``find_tail`` смотрит только переданный план. ``resolve`` выбирает день и план
по допущению 1 спеки добора. Путь append вызывает ``resolve``; этот модуль
сам план не выбирает по признаку «активный».
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import Any, Mapping

from core.config.constants import TRACK_LENGTH_M

_BLOCKED_LABELS = frozenset({"РЕСКЬЮ", "FALLBACK"})
_SHORT_LIMIT_M = TRACK_LENGTH_M - 0.01


@dataclass(frozen=True, slots=True)
class TailScan:
    """Хвост одного плана либо метка дорожки, которая стоит на его месте."""

    tail: dict[str, Any] | None
    slot_label: str | None = None


@dataclass(frozen=True, slots=True)
class ResolvedTail:
    """День и план, которые выбрал ``resolve``, и хвост этого дня."""

    plan_id: Any
    date: str
    tail: dict[str, Any] | None
    slot_label: str | None = None


def find_tail(plan: Mapping[str, Any]) -> TailScan:
    """Последняя короткая дорожка самого позднего дня с дорожками.

    День ``completed`` хвоста не даёт, даже если раньше есть короткая дорожка.
    Полная последняя дорожка — не хвост. ``РЕСКЬЮ`` и ``FALLBACK`` хвостом не
    возвращаются; их метка остаётся в ``slot_label``.
    """
    date = _latest_tracked_date(plan)
    if date is None:
        return TailScan(None, None)
    day = (plan.get("days") or {}).get(date)
    if not isinstance(day, dict) or day.get("completed"):
        return TailScan(None, None)
    return _scan_day(day, date)


def resolve(plans: list[Mapping[str, Any]]) -> ResolvedTail | None:
    """Самый поздний день, не закрытый ни в одном плане, и план этого дня.

    День, у которого ``completed`` хотя бы в одном плане, не кандидат.
    Среди планов, где этот день не закрыт и есть дорожки, берётся максимальный
    ``created_at``, при равенстве — больший ``id``. Хвост считается только на
    выбранном дне выбранного плана.
    """
    if not plans:
        return None
    present: set[str] = set()
    closed: set[str] = set()
    for plan in plans:
        if not isinstance(plan, Mapping):
            continue
        for key, day in (plan.get("days") or {}).items():
            date = _iso_date(key)
            if date is None or not isinstance(day, dict):
                continue
            present.add(date)
            if day.get("completed"):
                closed.add(date)
    open_dates = [
        date
        for date in present
        if date not in closed and any(_open_with_tracks(plan, date) for plan in plans)
    ]
    if not open_dates:
        return None
    date = max(open_dates)
    owners = [plan for plan in plans if _open_with_tracks(plan, date)]
    if not owners:
        return None
    chosen = max(owners, key=_plan_rank)
    day = (chosen.get("days") or {})[date]
    scan = _scan_day(day, date)
    return ResolvedTail(
        plan_id=chosen.get("id"),
        date=date,
        tail=scan.tail,
        slot_label=scan.slot_label,
    )


def _latest_tracked_date(plan: Mapping[str, Any]) -> str | None:
    dates = [
        date
        for key, day in (plan.get("days") or {}).items()
        if (date := _iso_date(key)) is not None
        and isinstance(day, dict)
        and bool(day.get("tracks"))
    ]
    if not dates:
        return None
    return max(dates)


def _open_with_tracks(plan: Mapping[str, Any], date: str) -> bool:
    if not isinstance(plan, Mapping):
        return False
    day = (plan.get("days") or {}).get(date)
    if not isinstance(day, dict) or day.get("completed"):
        return False
    return bool(day.get("tracks"))


def _plan_rank(plan: Mapping[str, Any]) -> tuple[str, tuple[int, int | str]]:
    return (str(plan.get("created_at") or ""), _id_key(plan.get("id")))


def _id_key(value: Any) -> tuple[int, int | str]:
    if isinstance(value, int) and not isinstance(value, bool):
        return (0, value)
    text = str(value)
    if text.isdigit():
        return (0, int(text))
    return (1, text)


def _scan_day(day: Mapping[str, Any], date: str) -> TailScan:
    tracks = list(day.get("tracks") or [])
    if not tracks:
        return TailScan(None, None)
    index = len(tracks) - 1
    track = tracks[index]
    if not isinstance(track, dict):
        return TailScan(None, None)
    label = track.get("label")
    if label in _BLOCKED_LABELS:
        return TailScan(None, str(label))
    length = _length_from_items(track)
    if not length < _SHORT_LIMIT_M:
        return TailScan(None, None)
    return TailScan(
        {
            "date": date,
            "index": index,
            "length_m": length,
            "gap_m": TRACK_LENGTH_M - length,
        },
        None,
    )


def _length_from_items(track: Mapping[str, Any]) -> float:
    total = 0.0
    for item in track.get("items") or []:
        if not isinstance(item, dict):
            continue
        raw = item.get("length")
        if raw is None:
            raw = item.get("target_length") or 0
        try:
            total += float(raw)
        except (TypeError, ValueError):
            continue
    return total


def _iso_date(value: Any) -> str | None:
    if not isinstance(value, str):
        return None
    try:
        datetime.strptime(value, "%Y-%m-%d")
    except ValueError:
        return None
    return value


__all__ = ["ResolvedTail", "TailScan", "find_tail", "resolve"]
