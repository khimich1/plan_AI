"""
Распределение дорожек по дням и добавление дорожек к планам.
"""
import logging
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Dict, List, Optional, Tuple

from core.production_capacity import TRACKS_PER_DAY_DEFAULT
from core.work_calendar import is_working_day, load_extra_workdays, load_holidays

from .plan_storage import (
    count_day_tracks,
    create_plan_id,
    load_plan,
    save_plan,
    set_active_plan,
    update_plan_metadata,
)

logger = logging.getLogger(__name__)


@dataclass
class PlateLookupTables:
    """Lookup-таблицы плит для добавления к плану."""

    plate_lookup_exact: dict
    plate_lookup_by_length: dict


@dataclass
class PlanTracksPayload:
    """Параметры дорожек и связанных данных для добавления к плану."""

    new_tracks_list: list
    start_date: str
    tracks_per_day: int
    plate_lookups: PlateLookupTables
    orders_2d: list
    optimization_result: dict


def distribute_tracks_by_days(
    tracks_list: list,
    start_date: str,
    tracks_per_day: int,
    global_occupancy: Optional[Dict[str, int]] = None,
    max_per_day: int = int(TRACKS_PER_DAY_DEFAULT),
) -> Dict[str, List]:
    """
    Разбивает список дорожек по дням с учётом глобальной занятости.
    """
    result: Dict[str, list] = {}

    try:
        current_date = datetime.strptime(start_date, '%Y-%m-%d')
    except ValueError:
        current_date = datetime.now()

    holidays = load_holidays()
    extra_workdays = load_extra_workdays()
    occupancy = global_occupancy or {}

    while not is_working_day(current_date.date(), holidays, extra_workdays):
        current_date += timedelta(days=1)

    track_index = 0
    while track_index < len(tracks_list):
        date_key = current_date.strftime('%Y-%m-%d')

        available = max_per_day - int(occupancy.get(date_key, 0) or 0)
        remaining = len(tracks_list) - track_index

        if available <= 0:
            logger.info(
                "[DISTRIBUTE] День %s заполнен (%s/%s) — пропускаем и ищем следующий рабочий",
                date_key,
                occupancy.get(date_key, 0),
                max_per_day,
            )
            current_date += timedelta(days=1)
            while not is_working_day(current_date.date(), holidays, extra_workdays):
                current_date += timedelta(days=1)
            continue

        chunk_size = min(tracks_per_day, available, remaining)
        if chunk_size > 0:
            result[date_key] = tracks_list[track_index:track_index + chunk_size]
            track_index += chunk_size

        current_date += timedelta(days=1)
        while not is_working_day(current_date.date(), holidays, extra_workdays):
            current_date += timedelta(days=1)

    return result


def _create_empty_plan(
    start_date: str,
    tracks_per_day: int,
    plan_name: Optional[str],
) -> Tuple[dict, str]:
    """Создаёт структуру нового плана и возвращает (plan, plan_id)."""
    plan_id = create_plan_id()

    if not plan_name:
        try:
            start_dt = datetime.strptime(start_date, '%Y-%m-%d')
            plan_name = f"План с {start_dt.strftime('%d.%m.%Y')}"
        except Exception:
            plan_name = f"План {datetime.now().strftime('%d.%m.%Y %H:%M')}"

    plan = {
        'id': plan_id,
        'name': plan_name,
        'created_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'start_date': start_date,
        'tracks_count': tracks_per_day,
        'days': {},
        'plate_lookup_exact': {},
        'plate_lookup_by_length': {},
        'orders_2d': [],
        'optimization_result': {},
        'completed_days': []
    }
    logger.info(f"Создан новый план: {plan_id}")
    return plan, plan_id


def _append_tracks_to_days(
    plan: dict,
    tracks_by_day: Dict[str, list],
    tracks_per_day: int,
) -> Tuple[List[dict], List[dict]]:
    """Добавляет дорожки к дням плана. Возвращает (days_updated, days_created)."""
    days_updated: List[dict] = []
    days_created: List[dict] = []
    day_number = len(plan['days']) + 1

    for date_key, day_tracks in tracks_by_day.items():
        if date_key in plan['days']:
            existing_day = plan['days'][date_key]
            old_count = count_day_tracks(existing_day)

            existing_day['tracks'].extend(day_tracks)
            existing_day['saved_tracks_count'] = len(existing_day['tracks'])

            days_updated.append({
                'date': date_key,
                'old_count': old_count,
                'new_count': existing_day['saved_tracks_count'],
                'total': existing_day['total_tracks_count']
            })
            logger.info(
                f"День {date_key}: добавлено {len(day_tracks)} дорожек "
                f"({old_count} -> {existing_day['saved_tracks_count']})"
            )
        else:
            plan['days'][date_key] = {
                'date': date_key,
                'day_number': day_number,
                'tracks': day_tracks,
                'saved_tracks_count': len(day_tracks),
                'total_tracks_count': tracks_per_day,
                'completed': False
            }

            days_created.append({
                'date': date_key,
                'count': len(day_tracks),
                'total': tracks_per_day
            })
            logger.info(f"Создан новый день {date_key}: {len(day_tracks)} дорожек")
            day_number += 1

    return days_updated, days_created


def _merge_lookup_into_plan(
    plan: dict,
    plate_lookup_exact: dict,
    plate_lookup_by_length: dict,
) -> None:
    """Объединяет lookup-таблицы и связанные данные в план."""
    for key, value in plate_lookup_exact.items():
        str_key = str(key)
        if str_key not in plan['plate_lookup_exact']:
            plan['plate_lookup_exact'][str_key] = value
        elif isinstance(value, list):
            if isinstance(plan['plate_lookup_exact'][str_key], list):
                plan['plate_lookup_exact'][str_key].extend(value)
            else:
                plan['plate_lookup_exact'][str_key] = value

    for key, value in plate_lookup_by_length.items():
        str_key = str(key)
        if str_key not in plan['plate_lookup_by_length']:
            plan['plate_lookup_by_length'][str_key] = value
        elif isinstance(value, list):
            if isinstance(plan['plate_lookup_by_length'][str_key], list):
                plan['plate_lookup_by_length'][str_key].extend(value)
            else:
                plan['plate_lookup_by_length'][str_key] = value


def add_tracks_to_plan(
    plan_id: Optional[str],
    new_tracks_list: list,
    start_date: str,
    tracks_per_day: int,
    plate_lookup_exact: dict,
    plate_lookup_by_length: dict,
    orders_2d: list,
    optimization_result: dict,
    plan_name: Optional[str] = None,
    auto_save: bool = True,
    global_occupancy: Optional[Dict[str, int]] = None,
    max_per_day: int = int(TRACKS_PER_DAY_DEFAULT),
    precomputed_tracks_by_day: Optional[Dict[str, list]] = None,
    existing_plan: Optional[dict] = None,
) -> Tuple[dict, dict]:
    """
    Добавляет дорожки к существующему плану или создаёт новый.
    """
    payload = PlanTracksPayload(
        new_tracks_list=new_tracks_list,
        start_date=start_date,
        tracks_per_day=tracks_per_day,
        plate_lookups=PlateLookupTables(
            plate_lookup_exact=plate_lookup_exact,
            plate_lookup_by_length=plate_lookup_by_length,
        ),
        orders_2d=orders_2d,
        optimization_result=optimization_result,
    )

    stats = {
        'days_updated': [],
        'days_created': [],
        'is_new_plan': False
    }

    plan = existing_plan
    if plan is None and plan_id:
        plan = load_plan(plan_id)

    if not plan:
        plan, plan_id = _create_empty_plan(
            payload.start_date,
            payload.tracks_per_day,
            plan_name,
        )
        stats['is_new_plan'] = True

    if precomputed_tracks_by_day is not None:
        tracks_by_day = precomputed_tracks_by_day
    else:
        tracks_by_day = distribute_tracks_by_days(
            payload.new_tracks_list,
            payload.start_date,
            payload.tracks_per_day,
            global_occupancy=global_occupancy,
            max_per_day=max_per_day,
        )

    days_updated, days_created = _append_tracks_to_days(
        plan,
        tracks_by_day,
        payload.tracks_per_day,
    )
    stats['days_updated'] = days_updated
    stats['days_created'] = days_created

    _merge_lookup_into_plan(
        plan,
        payload.plate_lookups.plate_lookup_exact,
        payload.plate_lookups.plate_lookup_by_length,
    )

    plan['orders_2d'].extend(payload.orders_2d)
    plan['optimization_result'] = payload.optimization_result

    if auto_save:
        save_plan(plan)
        update_plan_metadata(plan)
        set_active_plan(plan_id)

    return plan, stats


class AppendWriteError(Exception):
    """Запись дописи отклонена до изменения плана. API отдаёт 422."""

    status_code = 422


def append_preview_to_plan(
    *,
    repository,
    db_path: str,
    plan_id: str,
    expected_version: int | None,
    snapshot: dict,
    settle_fn=None,
    capacity_by_day: dict[str, int] | None = None,
) -> dict:
    """Пишет снимок превью в тот же план. ``optimization_result`` не меняет.

    ``commit_plan_plates`` получает только добавленные плиты. ``settle_fn``
    вызывается как сейчас, недели — по дням этих плит. ``plan_late`` не ставится.
    """
    if expected_version is None:
        raise AppendWriteError("expected_version обязателен")

    import json

    from app.repositories.plan_errors import PlanVersionConflict
    from core.plan_commit import commit_plan_plates
    from core.plan_integrity import build_integrity_report
    from core.production.capacity import get_day_capacity
    from core.production.tail_append import free_slots

    conn = repository._connect()
    conn.isolation_level = None
    try:
        conn.execute("BEGIN IMMEDIATE")
        row = conn.execute(
            "SELECT payload_json, version FROM production_plans WHERE id = ?",
            (plan_id,),
        ).fetchone()
        if row is None:
            raise AppendWriteError("План не найден")
        stored_version = int(row["version"])
        if stored_version != int(expected_version):
            raise PlanVersionConflict(plan_id, int(expected_version))

        plan = json.loads(row["payload_json"])
        _require_same_free_slots(
            conn,
            snapshot,
            capacity_by_day,
            free_slots=free_slots,
            day_capacity=get_day_capacity,
        )
        added_tracks = _write_snapshot_tracks(
            plan,
            snapshot,
            capacity_by_day,
            day_capacity=get_day_capacity,
        )
        added_plates = _added_physical_plates(added_tracks)
        plan.setdefault("orders_2d", [])
        plan.setdefault("plate_lookup_exact", {})
        plan.setdefault("plate_lookup_by_length", {})
        _keep_orders_of_added_plates(plan, snapshot.get("orders_2d") or [], added_plates)
        _merge_lookup_into_plan(
            plan,
            snapshot.get("plate_lookup_exact") or {},
            snapshot.get("plate_lookup_by_length") or {},
        )
        commit_plan_plates(
            plan_id=plan_id,
            orders_2d=plan.get("orders_2d") or [],
            optimization_result=plan.get("optimization_result") or {},
            all_tracks_list=[],
            db_path=db_path,
            tracks_by_day=added_tracks,
            settle_fn=settle_fn,
            _external_conn=conn,
            added_plates=added_plates,
        )
        plan["integrity"] = build_integrity_report(plan)
        saved = repository.save(
            plan,
            expected_version=int(expected_version),
            _external_conn=conn,
        )
        conn.execute("COMMIT")
        return {"plan": saved["payload"], "version": saved["version"]}
    except Exception:
        conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def _require_same_free_slots(conn, snapshot, capacity_by_day, *, free_slots, day_capacity) -> None:
    shown = snapshot.get("free_slots") or {}
    occupancy, completed = _occupancy_on(conn)
    fresh: dict[str, int] = {}
    for raw_day in shown:
        day = str(raw_day)
        capacity = _day_capacity(day, capacity_by_day, day_capacity)
        fresh[day] = free_slots(
            day,
            capacity=capacity,
            occupied=occupancy.get(day, 0),
            completed=day in completed,
        )
        if fresh[day] != int(shown[raw_day]):
            raise AppendWriteError("Свободные слоты уже другие.")
    for day, tracks in (snapshot.get("new_tracks_by_day") or {}).items():
        if len(tracks or []) > fresh.get(str(day), 0):
            raise AppendWriteError("Свободных слотов меньше, чем новых дорожек.")


def _occupancy_on(conn) -> tuple[dict[str, int], set[str]]:
    import json

    occupancy: dict[str, int] = {}
    completed: set[str] = set()
    rows = conn.execute("SELECT payload_json FROM production_plans").fetchall()
    for row in rows:
        payload = json.loads(row["payload_json"])
        for day_key, day_data in (payload.get("days") or {}).items():
            if not isinstance(day_data, dict):
                continue
            key = str(day_key)
            occupancy[key] = occupancy.get(key, 0) + count_day_tracks(day_data)
            if day_data.get("completed"):
                completed.add(key)
    return occupancy, completed


def _day_capacity(day: str, capacity_by_day, day_capacity) -> int:
    if capacity_by_day and day in capacity_by_day:
        return int(capacity_by_day[day])
    return int(day_capacity(day, {}))


def _write_snapshot_tracks(plan: dict, snapshot: dict, capacity_by_day, *, day_capacity) -> dict:
    import copy

    added: dict[str, list] = {}
    tail = snapshot.get("tail")
    if tail:
        day_key = str(tail["date"])
        day = (plan.get("days") or {}).get(day_key)
        if not isinstance(day, dict) or day.get("completed"):
            raise AppendWriteError("Хвост уже не на месте.")
        tracks = day.get("tracks") or []
        index = int(tail.get("track_index") or 0)
        if index < 0 or index >= len(tracks):
            raise AppendWriteError("Хвост уже не на месте.")
        items = [copy.deepcopy(item) for item in (tail.get("items") or [])]
        day_number = int(day.get("day_number") or 0)
        tracks[index].setdefault("items", []).extend(items)
        # Шапка дорожки читает length. Без пересчёта дописанные плиты
        # лежат в items, а в дровере остаётся длина хвоста до дописи.
        tracks[index]["length"] = _track_items_length_m(tracks[index])
        day["saved_tracks_count"] = len(tracks)
        added[day_key] = [{"production_day": day_number, "items": items}]

    next_number = _next_day_number(plan)
    for raw_day, tracks in (snapshot.get("new_tracks_by_day") or {}).items():
        day_key = str(raw_day)
        existing = (plan.get("days") or {}).get(day_key)
        if isinstance(existing, dict) and existing.get("completed"):
            raise AppendWriteError("День уже закрыт.")
        copied = [copy.deepcopy(track) for track in (tracks or [])]
        if isinstance(existing, dict):
            number = int(existing.get("day_number") or next_number)
            existing.setdefault("tracks", []).extend(copied)
            existing["saved_tracks_count"] = len(existing["tracks"])
        else:
            number = next_number
            next_number += 1
            plan.setdefault("days", {})[day_key] = {
                "date": day_key,
                "day_number": number,
                "tracks": copied,
                "saved_tracks_count": len(copied),
                "total_tracks_count": _day_capacity(day_key, capacity_by_day, day_capacity),
                "completed": False,
            }
        for track in copied:
            track["production_day"] = number
        # Допись хвоста уже лежит в added[день хвоста]. Новые дорожки того же
        # дня добавляются к ней, а не затирают плиты, которые надо пометить.
        added[day_key] = [*added.get(day_key, []), *copied]
    return added


def _track_items_length_m(track: dict) -> float:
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
    return round(total, 3)


def _next_day_number(plan: dict) -> int:
    numbers = [
        int(day.get("day_number") or 0)
        for day in (plan.get("days") or {}).values()
        if isinstance(day, dict)
    ]
    return max(numbers, default=0) + 1


def _added_physical_plates(added_tracks: dict) -> list[dict]:
    plates: list[dict] = []
    for tracks in added_tracks.values():
        for track in tracks:
            day_number = int(track.get("production_day") or 0)
            for item in track.get("items") or []:
                if not isinstance(item, dict):
                    continue
                item["production_day"] = day_number
                plates.append(item)
                for cut in item.get("secondary_cuts") or []:
                    if isinstance(cut, dict):
                        cut["production_day"] = day_number
                        plates.append(cut)
    return plates


def _keep_orders_of_added_plates(plan: dict, orders: list, plates: list[dict]) -> None:
    present = {
        (int(plate["kp_id"]), str(plate["plate_name"]))
        for plate in plates
        if plate.get("kp_id") and plate.get("plate_name")
    }
    kept = []
    seen: set[tuple[int, str]] = set()
    for order in orders:
        key = (int(order.get("kp_id") or 0), str(order.get("plate_name") or ""))
        if key in present and key not in seen:
            kept.append(order)
            seen.add(key)
    plan.setdefault("orders_2d", []).extend(kept)
