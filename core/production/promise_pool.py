"""Проверка выдачи обещания: чистые функции, без I/O и без app.*."""

from __future__ import annotations

from collections.abc import Callable, Collection, Mapping, Sequence
from dataclasses import dataclass
from datetime import date, timedelta

from core.production.capacity import get_day_capacity
from core.production.promise_buckets import (
    PoolStart,
    avail,
    day_free,
    last_workday_of_week,
    pool_start,
    slot_cap,
)

POOL_MARGIN_TRACKS = 1
_HORIZON_WEEKS = 26
_WEEKDAY = ("пн", "вт", "ср", "чт", "пт", "сб", "вс")


@dataclass(frozen=True, slots=True)
class Obligation:
    kp_id: int
    tracks: int
    due: date | None
    label: str
    issued_seq: int = 0
    week_start: date | None = None
    kind: str = "promise"


@dataclass(frozen=True, slots=True)
class IssueDecision:
    ok: bool
    earliest: date | None
    blocker: str | None


@dataclass(frozen=True, slots=True)
class PoolCell:
    due_date: date
    tracks: int


@dataclass(frozen=True, slots=True)
class PoolSummary:
    due_date: date
    tracks: int
    kp_count: int


@dataclass(frozen=True, slots=True)
class PoolLayout:
    pool_start: date | None
    pools: tuple[PoolSummary, ...]
    cells: dict[str, tuple[PoolCell, ...]]
    closed_days: tuple[date, ...]


def check_issue(
    *,
    today: date,
    due: date,
    tracks: int,
    obligations: Sequence[Obligation],
    occupancy: Mapping[date | str, int] | None = None,
    knob: int = 3,
    day_capacity: Mapping[date | str, int] | None = None,
    is_workday: Callable[[date], bool] | None = None,
    exclude_kp_id: int | None = None,
    exclude_kp_ids: Collection[int] | None = None,
    margin: int = POOL_MARGIN_TRACKS,
) -> IssueDecision:
    workday = is_workday or (lambda day: day.weekday() < 5)
    placed = _placed(
        obligations,
        is_workday=workday,
        exclude_kp_id=exclude_kp_id,
        exclude_kp_ids=exclude_kp_ids,
    )
    earliest = find_earliest(
        today=today,
        tracks=tracks,
        obligations=obligations,
        occupancy=occupancy,
        knob=knob,
        day_capacity=day_capacity,
        is_workday=workday,
        exclude_kp_id=exclude_kp_id,
        exclude_kp_ids=exclude_kp_ids,
        margin=margin,
    )
    if not _date_allowed(
        due,
        today=today,
        knob=knob,
        day_capacity=day_capacity,
        is_workday=workday,
    ):
        return IssueDecision(ok=False, earliest=earliest, blocker=None)
    start = _start(
        today,
        knob=knob,
        day_capacity=day_capacity,
        is_workday=workday,
        occupancy=occupancy or {},
    )
    if start is None or due < start.day:
        return IssueDecision(ok=False, earliest=earliest, blocker=None)
    failing = _failing_controls(
        due,
        tracks=tracks,
        placed=placed,
        start=start,
        knob=knob,
        day_capacity=day_capacity,
        is_workday=workday,
        occupancy=occupancy or {},
        margin=margin,
    )
    if not failing:
        return IssueDecision(ok=True, earliest=due, blocker=None)
    return IssueDecision(
        ok=False,
        earliest=earliest,
        blocker=_blocker(failing, due, placed),
    )


def find_earliest(
    *,
    today: date,
    tracks: int,
    obligations: Sequence[Obligation] = (),
    occupancy: Mapping[date | str, int] | None = None,
    knob: int = 3,
    day_capacity: Mapping[date | str, int] | None = None,
    is_workday: Callable[[date], bool] | None = None,
    exclude_kp_id: int | None = None,
    exclude_kp_ids: Collection[int] | None = None,
    margin: int = POOL_MARGIN_TRACKS,
    not_before: date | None = None,
) -> date | None:
    workday = is_workday or (lambda day: day.weekday() < 5)
    occ = occupancy or {}
    start = _start(
        today,
        knob=knob,
        day_capacity=day_capacity,
        is_workday=workday,
        occupancy=occ,
    )
    if start is None:
        return None
    placed = _placed(
        obligations,
        is_workday=workday,
        exclude_kp_id=exclude_kp_id,
        exclude_kp_ids=exclude_kp_ids,
    )
    limit = today + timedelta(weeks=_HORIZON_WEEKS)
    day = start.day
    if not_before is not None and not_before > day:
        day = not_before
    while day <= limit:
        if _date_allowed(
            day,
            today=today,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=workday,
        ) and not _failing_controls(
            day,
            tracks=tracks,
            placed=placed,
            start=start,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=workday,
            occupancy=occ,
            margin=margin,
        ):
            return day
        day += timedelta(days=1)
    return None


def _date_allowed(
    day: date,
    *,
    today: date,
    knob: int,
    day_capacity: Mapping[date | str, int] | None,
    is_workday: Callable[[date], bool],
) -> bool:
    if day > today + timedelta(weeks=_HORIZON_WEEKS):
        return False
    return slot_cap(
        day, is_workday=is_workday, knob=knob, day_capacity=day_capacity
    ) > 0


def _start(
    today: date,
    *,
    knob: int,
    day_capacity: Mapping[date | str, int] | None,
    is_workday: Callable[[date], bool],
    occupancy: Mapping[date | str, int],
) -> PoolStart | None:
    def _open(day: date) -> bool:
        return slot_cap(
            day, is_workday=is_workday, knob=knob, day_capacity=day_capacity
        ) > 0

    def _free(day: date) -> int:
        return _day_free(
            day,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=is_workday,
            occupancy=occupancy,
        )

    return pool_start(today, _open, _free)


def _day_free(
    day: date,
    *,
    knob: int,
    day_capacity: Mapping[date | str, int] | None,
    is_workday: Callable[[date], bool],
    occupancy: Mapping[date | str, int],
) -> int:
    return day_free(
        _occupied(occupancy, day),
        knob,
        day_capacity=get_day_capacity(day, day_capacity or {}),
        workday=bool(is_workday(day)),
    )


def _occupied(occupancy: Mapping[date | str, int], day: date) -> int:
    if day in occupancy:
        return int(occupancy[day])
    iso = day.isoformat()
    if iso in occupancy:
        return int(occupancy[iso])
    return 0


def _excluded_ids(
    exclude_kp_id: int | None,
    exclude_kp_ids: Collection[int] | None,
) -> frozenset[int]:
    excluded: set[int] = set()
    if exclude_kp_id is not None:
        excluded.add(int(exclude_kp_id))
    if exclude_kp_ids:
        excluded.update(int(item) for item in exclude_kp_ids)
    return frozenset(excluded)


def _placed(
    obligations: Sequence[Obligation],
    *,
    is_workday: Callable[[date], bool],
    exclude_kp_id: int | None,
    exclude_kp_ids: Collection[int] | None = None,
) -> tuple[Obligation, ...]:
    excluded = _excluded_ids(exclude_kp_id, exclude_kp_ids)
    placed: list[Obligation] = []
    for item in obligations:
        if item.kp_id in excluded:
            continue
        due = item.due
        if due is None and item.week_start is not None:
            due = last_workday_of_week(item.week_start, is_workday)
        if due is None or item.tracks <= 0:
            continue
        placed.append(
            Obligation(
                kp_id=item.kp_id,
                tracks=item.tracks,
                due=due,
                label=item.label,
                issued_seq=item.issued_seq,
                week_start=item.week_start,
                kind=item.kind,
            )
        )
    return tuple(placed)


def _failing_controls(
    due: date,
    *,
    tracks: int,
    placed: Sequence[Obligation],
    start: PoolStart,
    knob: int,
    day_capacity: Mapping[date | str, int] | None,
    is_workday: Callable[[date], bool],
    occupancy: Mapping[date | str, int],
    margin: int,
) -> tuple[date, ...]:
    controls = {due}
    for item in placed:
        if item.due is not None and item.due >= due:
            controls.add(item.due)
    failing: list[date] = []
    for control in sorted(controls):
        need = tracks + sum(
            item.tracks for item in placed if item.due is not None and item.due <= control
        )
        if control == due:
            need += margin
        if need > _avail_until(
            start,
            control,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=is_workday,
            occupancy=occupancy,
        ):
            failing.append(control)
    return tuple(failing)


def _avail_until(
    start: PoolStart,
    until: date,
    *,
    knob: int,
    day_capacity: Mapping[date | str, int] | None,
    is_workday: Callable[[date], bool],
    occupancy: Mapping[date | str, int],
) -> int:
    def _free(day: date) -> int:
        return _day_free(
            day,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=is_workday,
            occupancy=occupancy,
        )

    return avail(start, until, _free, is_workday)


def _blocker(
    failing: Sequence[date],
    due: date,
    placed: Sequence[Obligation],
) -> str | None:
    later = [day for day in failing if day > due]
    if later:
        control = min(later)
        pool = [item for item in placed if item.due == control]
        if not pool:
            pool = [
                item
                for item in placed
                if item.due is not None and item.due <= control
            ]
    else:
        pool = [
            item for item in placed if item.due is not None and item.due <= due
        ]
    chosen = _pick(pool)
    if chosen is None or chosen.due is None:
        return None
    return (
        f"Мешает: КП {chosen.label} "
        f"({_WEEKDAY[chosen.due.weekday()]} {chosen.due.strftime('%d.%m')})"
    )


def layout_pools(
    *,
    today: date,
    obligations: Sequence[Obligation] = (),
    occupancy: Mapping[date | str, int] | None = None,
    knob: int = 3,
    day_capacity: Mapping[date | str, int] | None = None,
    is_workday: Callable[[date], bool] | None = None,
) -> PoolLayout:
    """Пулы по возрастанию даты занимают свободные слоты от S. Имён КП нет."""
    workday = is_workday or (lambda day: day.weekday() < 5)
    occ = occupancy or {}
    placed = _placed(obligations, is_workday=workday, exclude_kp_id=None)
    grouped: dict[date, list[Obligation]] = {}
    for item in placed:
        if item.due is None:
            continue
        grouped.setdefault(item.due, []).append(item)
    pools = tuple(
        PoolSummary(
            due_date=due,
            tracks=sum(item.tracks for item in items),
            kp_count=len({item.kp_id for item in items}),
        )
        for due, items in sorted(grouped.items())
    )
    start = _start(
        today,
        knob=knob,
        day_capacity=day_capacity,
        is_workday=workday,
        occupancy=occ,
    )
    horizon = today + timedelta(weeks=_HORIZON_WEEKS)
    if start is None:
        return PoolLayout(pool_start=None, pools=pools, cells={}, closed_days=())
    remaining = [{"due": row.due_date, "left": row.tracks} for row in pools]
    cells: dict[str, tuple[PoolCell, ...]] = {}
    day = start.day
    while day <= horizon and any(row["left"] > 0 for row in remaining):
        free = _day_free(
            day,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=workday,
            occupancy=occ,
        )
        slices: list[PoolCell] = []
        if free > 0:
            for row in remaining:
                left = row["left"]
                if free <= 0:
                    break
                if left <= 0:
                    continue
                take = min(left, free)
                slices.append(PoolCell(due_date=row["due"], tracks=take))
                row["left"] = left - take
                free -= take
        if slices:
            cells[day.isoformat()] = tuple(slices)
        day += timedelta(days=1)
    closed: list[date] = []
    scan = start.day
    while scan <= horizon:
        if (
            slot_cap(
                scan,
                is_workday=workday,
                knob=knob,
                day_capacity=day_capacity,
            )
            <= 0
        ):
            closed.append(scan)
        scan += timedelta(days=1)
    return PoolLayout(
        pool_start=start.day,
        pools=pools,
        cells=cells,
        closed_days=tuple(closed),
    )


def _pick(pool: Sequence[Obligation]) -> Obligation | None:
    if not pool:
        return None
    return sorted(pool, key=lambda item: (-item.tracks, item.issued_seq))[0]


__all__ = [
    "POOL_MARGIN_TRACKS",
    "IssueDecision",
    "Obligation",
    "PoolCell",
    "PoolLayout",
    "PoolSummary",
    "check_issue",
    "layout_pools",
    "find_earliest",
]
