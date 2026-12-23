"""Pure urgent-position helpers for production planning (no I/O, no app imports).

Cuts each plate into batch slices and a tail. A batch slice keeps that batch
``produce_by`` and open qty after produced is allocated once (earlier
``produce_by``, then ``batch_id``). The uncovered tail uses KP
``execution_terms``, else ``now.date() + DEFAULT_EXECUTION_TERMS_DAYS``.
The +14 fallback is never used for conflict comparison.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Any, Mapping, Sequence

from core.execution_terms import (
    DEFAULT_EXECUTION_TERMS_DAYS,
    parse_execution_terms_to_datetime,
)

_CONFLICT_DAYS = 7


@dataclass(frozen=True, slots=True)
class UrgentPosition:
    plate_id: int
    kp_id: int
    plate_name: str
    qty_remaining: int
    deadline: date
    deadline_source: str  # "delivery_batch" | "execution_terms"
    deadline_details: list[dict[str, Any]]
    conflict: str | None  # "schedule_earlier" | "kp_earlier" | None
    batch_id: int | None = None


def _to_date(value: date | datetime | str) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if "T" in text:
        text = text.split("T", 1)[0]
    return date.fromisoformat(text)


def _plate_id(plate: Mapping[str, Any]) -> int:
    raw = plate.get("plate_id", plate.get("id"))
    if raw is None:
        raise KeyError("plate map must contain plate_id or id")
    return int(raw)


def _optional_batch_id(batch: Mapping[str, Any]) -> int | None:
    raw = batch.get("batch_id")
    if raw is None or raw == "":
        return None
    return int(raw)


def _dated_batches(
    batches: Sequence[Mapping[str, Any]],
) -> list[tuple[date, int, int | None, Mapping[str, Any]]]:
    result: list[tuple[date, int, int | None, Mapping[str, Any]]] = []
    for index, batch in enumerate(batches):
        raw = batch.get("produce_by")
        if raw is None or raw == "":
            continue
        batch_id = _optional_batch_id(batch)
        tie = batch_id if batch_id is not None else index
        result.append((_to_date(raw), tie, batch_id, batch))
    result.sort(key=lambda row: (row[0], row[1]))
    return result


def _conflict(
    slice_deadline: date | None,
    kp_deadline: date | None,
) -> str | None:
    if slice_deadline is None or kp_deadline is None:
        return None
    if abs((slice_deadline - kp_deadline).days) <= _CONFLICT_DAYS:
        return None
    if slice_deadline < kp_deadline:
        return "schedule_earlier"
    return "kp_earlier"


def _terms_deadline(
    *,
    kp_deadline: date | None,
    today: date,
    qty: int,
) -> tuple[date, list[dict[str, Any]]]:
    if kp_deadline is not None:
        return kp_deadline, [
            {
                "type": "execution_terms",
                "deadline": kp_deadline.isoformat(),
                "qty": qty,
            }
        ]
    fallback = today + timedelta(days=DEFAULT_EXECUTION_TERMS_DAYS)
    return fallback, [
        {
            "type": "execution_terms",
            "deadline": fallback.isoformat(),
            "qty": qty,
        }
    ]


def collect_urgent_positions(
    plates: Sequence[Mapping[str, Any]],
    batches_by_plate: Mapping[int, Sequence[Mapping[str, Any]]],
    kp_meta: Mapping[int, Mapping[str, Any]],
    deadline_until: date,
    *,
    now: datetime | None = None,
    produced_by_plate: Mapping[int, int] | None = None,
) -> list[UrgentPosition]:
    """Collect open batch slices and uncovered tails on or before ``deadline_until``.

    One plate may yield several ``UrgentPosition`` rows. Zero-qty slices are
    omitted. If ``produced_by_plate`` is missing, produced is treated as 0.
    """
    clock = now if now is not None else datetime.now()
    today = clock.date() if isinstance(clock, datetime) else clock
    produced_map = produced_by_plate or {}

    urgent: list[UrgentPosition] = []
    for plate in plates:
        pid = _plate_id(plate)
        kp_id = int(plate["kp_id"])
        plate_name = str(plate.get("plate_name") or "")
        qty_remaining = int(plate.get("qty_remaining") or 0)
        if qty_remaining <= 0:
            continue

        dated = _dated_batches(list(batches_by_plate.get(pid) or ()))
        meta = kp_meta.get(kp_id) or {}
        terms_raw = str(meta.get("execution_terms") or "")
        parsed_terms = parse_execution_terms_to_datetime(terms_raw, now=clock)
        kp_deadline = parsed_terms.date() if parsed_terms is not None else None

        slices: list[UrgentPosition] = []
        if not dated:
            deadline, details = _terms_deadline(
                kp_deadline=kp_deadline,
                today=today,
                qty=qty_remaining,
            )
            slices.append(
                UrgentPosition(
                    plate_id=pid,
                    kp_id=kp_id,
                    plate_name=plate_name,
                    qty_remaining=qty_remaining,
                    deadline=deadline,
                    deadline_source="execution_terms",
                    deadline_details=details,
                    conflict=None,
                    batch_id=None,
                )
            )
        else:
            left_produced = max(0, int(produced_map.get(pid, 0)))
            open_batches: list[tuple[date, int | None, Mapping[str, Any], int]] = []
            for batch_date, _tie, batch_id, batch in dated:
                batch_qty = max(0, int(batch.get("qty") or 0))
                take = min(batch_qty, left_produced)
                open_qty = batch_qty - take
                left_produced -= take
                open_batches.append((batch_date, batch_id, batch, open_qty))

            pool = qty_remaining
            for batch_date, batch_id, batch, open_qty in open_batches:
                take = min(open_qty, pool)
                if take <= 0:
                    continue
                details = [
                    {
                        "type": "delivery_batch",
                        "batch_name": batch.get("batch_name"),
                        "deadline": batch_date.isoformat(),
                        "qty": batch.get("qty"),
                    }
                ]
                if kp_deadline is not None:
                    details.append(
                        {
                            "type": "execution_terms",
                            "deadline": kp_deadline.isoformat(),
                            "qty": take,
                        }
                    )
                slices.append(
                    UrgentPosition(
                        plate_id=pid,
                        kp_id=kp_id,
                        plate_name=plate_name,
                        qty_remaining=take,
                        deadline=batch_date,
                        deadline_source="delivery_batch",
                        deadline_details=details,
                        conflict=_conflict(batch_date, kp_deadline),
                        batch_id=batch_id,
                    )
                )
                pool -= take

            if pool > 0:
                deadline, details = _terms_deadline(
                    kp_deadline=kp_deadline,
                    today=today,
                    qty=pool,
                )
                slices.append(
                    UrgentPosition(
                        plate_id=pid,
                        kp_id=kp_id,
                        plate_name=plate_name,
                        qty_remaining=pool,
                        deadline=deadline,
                        deadline_source="execution_terms",
                        deadline_details=details,
                        conflict=None,
                        batch_id=None,
                    )
                )

        for position in slices:
            if position.deadline > deadline_until:
                continue
            urgent.append(position)

    urgent.sort(
        key=lambda p: (
            p.deadline,
            p.kp_id,
            p.plate_id,
            p.batch_id is None,
            p.batch_id or 0,
        )
    )
    return urgent
