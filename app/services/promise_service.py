"""Promise quote and holds. Occupancy is fail-closed; holds do not reduce free."""

from __future__ import annotations

import logging
from collections.abc import Callable, Collection, Mapping, Sequence
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from typing import Any

from app.core.settings import get_settings
from app.repositories.kp_archive_repository import KpArchiveRepository
from app.repositories.plan_repository import PlanRepository
from app.repositories.day_capacity_repository import DayCapacityRepository
from app.repositories.promise_repository import PromiseRepository
from app.schemas.archive import (
    PromiseFarWeeksResponse,
    PromiseHoldAllocation,
    PromiseHoldResponse,
    PourDay,
    ProductionCompanyPreview,
    PromisePoolCell,
    PromisePoolRow,
    PromiseQuoteResponse,
    PromiseQuoteWeek,
    PromiseQuoteWindow,
    PromiseTracksPerDayResponse,
    PromiseWeekOccupant,
    PromiseWeekOccupantsResponse,
)
from app.security.offer_access import (
    assert_offer_read_access,
    assert_offer_write_access,
    is_admin,
)
from app.services.plan_distribution_service import PlanDistributionService
from core.kp.offers_write import MovePromisePayload, commit_move_to_production
from core.production.capacity import TRACKS_PER_DAY_HARD_CAP
from core.production.promise_buckets import (
    OccupancyUnavailableError,
    PourPlan,
    PromiseQuote,
    build_quote,
    build_weeks,
    estimate_tracks,
    pack_pour,
    slot_cap,
    sum_track_estimates,
    workday_predicate,
)
from core.production.promise_pool import (
    Obligation,
    check_issue,
    find_earliest,
    layout_pools,
)
from core.work_calendar import load_extra_workdays, load_holidays

logger = logging.getLogger(__name__)

_OCCUPANCY_UNAVAILABLE = (
    "Недоступна занятость плана — котировка остановлена (fail-closed)."
)

OccupancyLoader = Callable[[], Mapping[date | str, int] | None]
CalendarLoader = Callable[[], object]
KpLoader = Callable[[int], dict | None]
WorkdayFn = Callable[[date], bool]


class PromiseError(Exception):
    """Base error for promise quote and holds."""


class PromiseNotFoundError(PromiseError):
    """КП не найдено."""


class PromisePreviewError(PromiseError):
    """Сосед не проходит признак чистых плит. Ничего не записано."""


class PromiseHoldNotFoundError(PromiseError):
    """Активный холд не найден."""


class PromiseHoldForbiddenError(PromiseError):
    """Снять холд может только владелец или администратор."""


class PromiseHoldUnavailableError(PromiseError):
    """Нет окна корзин — холд закрепить нельзя."""


class PromiseGateError(PromiseError):
    """Дата раньше завтра или дальше 26 недель. Записи нет."""

    def __init__(self, message: str, *, earliest: date | None = None) -> None:
        super().__init__(message)
        self.earliest = earliest


_FAR_WEEKS = 4


class PromiseNoRoomError(PromiseError):
    """Пул или календарь не принял дату. Ничего не записано."""

    status_code = 409

    def __init__(
        self,
        *,
        requested_date: date,
        earliest_date: date | None,
        blocker: str | None,
        far_warning: bool,
        far_weeks: int = _FAR_WEEKS,
        message: str | None = None,
    ) -> None:
        self.code = "promise_no_room"
        self.requested_date = requested_date
        self.earliest_date = earliest_date
        self.blocker = blocker
        self.far_warning = far_warning
        self.far_weeks = far_weeks
        super().__init__(message or blocker or "Нет места на эту дату.")

    def body(self) -> dict[str, Any]:
        earliest = self.earliest_date
        return {
            "code": self.code,
            "requested_date": self.requested_date.isoformat(),
            "earliest_date": None if earliest is None else earliest.isoformat(),
            "blocker": self.blocker,
            "far_warning": self.far_warning,
            "far_weeks": self.far_weeks,
        }


class PromiseExclusionError(PromiseError):
    """Exclusion is missing a required reason (level 2 still allows the build)."""


class PromiseKnobInvalidError(PromiseError):
    """tracks_per_day must be 1..TRACKS_PER_DAY_HARD_CAP."""


class PromiseFarWeeksInvalidError(PromiseError):
    """Порог дальней даты: от 1 до 26 недель."""


class PromiseWeekInvalidError(PromiseError):
    """week_start must be an ISO Monday."""


@dataclass(frozen=True, slots=True)
class PlanExclusionRecord:
    """One journal row written with the plan commit (optional notification)."""

    exclusion_id: int
    notification_id: int | None
    kp_id: int
    week_start: date
    reason: str


@dataclass(frozen=True, slots=True)
class PlanCommitSettlement:
    """Result of consuming / marking overdue allocations after a plan commit."""

    consumed_alloc_ids: tuple[int, ...]
    overdue_alloc_ids: tuple[int, ...]
    consumed_promise_ids: tuple[int, ...]


KIND_PROMISED_DATE_SHIFTED = "promised_date_shifted"
KIND_PROMISE_AT_RISK = "promise_at_risk"


@dataclass(frozen=True, slots=True)
class PromiseRecalcResult:
    """Outcome of rewriting an active promise after KP composition edit."""

    promise_id: int | None
    old_promised_date: date | None
    new_promised_date: date | None
    tracks: int
    notified: bool
    notification_id: int | None
    promise_check: dict | None = None


def _last_plate_day_by_kp(plan: Mapping[str, Any]) -> dict[int, date]:
    """Последний день, где в сохранённом документе есть плита КП."""
    last: dict[int, date] = {}
    days = plan.get("days")
    if not isinstance(days, Mapping):
        return last
    for raw_day, payload in days.items():
        try:
            day = date.fromisoformat(str(raw_day)[:10])
        except ValueError:
            continue
        for kp_id in _kp_ids_in(payload):
            previous = last.get(kp_id)
            if previous is None or day > previous:
                last[kp_id] = day
    return last


def _kp_ids_in(node: Any) -> set[int]:
    found: set[int] = set()
    if isinstance(node, Mapping):
        raw = node.get("kp_id")
        if raw not in (None, ""):
            try:
                kp_id = int(raw)
            except (TypeError, ValueError):
                kp_id = 0
            if kp_id > 0:
                found.add(kp_id)
        for value in node.values():
            found.update(_kp_ids_in(value))
    elif isinstance(node, list):
        for item in node:
            found.update(_kp_ids_in(item))
    return found


def _review_failure() -> dict:
    return {
        "earliest_date": None,
        "blocker": None,
        "far_warning": False,
        "far_weeks": 4,
        "needs_review": True,
        "message": "срок требует проверки",
    }


def _occupied_int(info: object) -> int:
    raw = info.get("occupied", 0) if isinstance(info, Mapping) else info
    try:
        return int(raw)
    except (TypeError, ValueError) as exc:
        raise OccupancyUnavailableError(_OCCUPANCY_UNAVAILABLE) from exc


def _occupied_lookup(occupancy: Mapping[date | str, int], day: date) -> int:
    if day in occupancy:
        return int(occupancy[day])
    iso = day.isoformat()
    if iso in occupancy:
        return int(occupancy[iso])
    return 0


def occupancy_map_from_calendar(calendar: object) -> dict[str, int]:
    """Convert PlanDistributionService calendar to date→occupied.

    ``None`` calendar is a successful empty factory (no plans), not a loader
    failure. Malformed ``days_info`` is fail-closed.
    """
    if calendar is None:
        return {}
    if not isinstance(calendar, Mapping):
        raise OccupancyUnavailableError(_OCCUPANCY_UNAVAILABLE)
    days_info = calendar.get("days_info")
    if days_info is None:
        return {}
    if not isinstance(days_info, Mapping):
        raise OccupancyUnavailableError(_OCCUPANCY_UNAVAILABLE)
    return {str(day): _occupied_int(info) for day, info in days_info.items()}


def _default_calendar(db_path: str | None = None) -> object:
    return PlanDistributionService().get_global_calendar_info(
        PlanRepository(db_path=db_path)
    )


def load_plan_occupancy(
    *,
    calendar_loader: CalendarLoader | None = None,
    db_path: str | None = None,
) -> dict[str, int]:
    """Load plan occupancy. Loader exceptions become OccupancyUnavailableError."""
    loader = calendar_loader or (lambda: _default_calendar(db_path))
    try:
        calendar = loader()
    except OccupancyUnavailableError:
        raise
    except Exception as exc:
        logger.exception("promise quote: occupancy loader failed")
        raise OccupancyUnavailableError(_OCCUPANCY_UNAVAILABLE) from exc
    return occupancy_map_from_calendar(calendar)


def _date_from_execution_terms(raw: str) -> date:
    from core.execution_terms import parse_execution_terms

    try:
        formatted, _used_default = parse_execution_terms(raw, policy="strict")
    except ValueError as exc:
        raise PromiseGateError(str(exc)) from exc
    return datetime.strptime(formatted, "%d.%m.%Y").date()


def _company_member_ids(open_id: int, kp_ids: Sequence[int]) -> list[int]:
    members = [int(open_id)]
    seen = {int(open_id)}
    for raw_id in kp_ids:
        kp = int(raw_id)
        if kp in seen:
            continue
        seen.add(kp)
        members.append(kp)
    return members


def _is_pure_plates(raw: dict) -> bool:
    from app.services.archive_service import _plate_product_type

    return _plate_product_type(raw) == "plates"


def _row_is_production_companion(raw: dict) -> bool:
    from app.services.archive_service import STATUS_ON_APPROVAL, ArchiveService

    if not _is_pure_plates(raw):
        return False
    if str(raw.get("status") or "") != STATUS_ON_APPROVAL:
        return False
    if not str(raw.get("order_number_1c") or "").strip():
        return False
    if not str(raw.get("paid_at") or "").strip():
        return False
    saved, stale = ArchiveService._specification_flags(None, raw)  # type: ignore[arg-type]
    return bool(saved) and not stale


def _total_length_m(raw: dict) -> float:
    plates = raw.get("plates") or []
    total = 0.0
    for plate in plates:
        try:
            length_m = float(plate.get("length_m") or 0)
            qty = float(plate.get("qty") or 0)
        except (TypeError, ValueError):
            continue
        if length_m <= 0 or qty <= 0:
            continue
        total += length_m * qty
    return total


def _calendar_in_weeks_span(
    weeks: Sequence,
    is_workday: WorkdayFn,
) -> tuple[list[date], list[date]]:
    """Weekday holidays and weekend extras inside quote.weeks span."""
    if not weeks:
        return [], []
    start = weeks[0].week_start
    end = weeks[-1].week_start + timedelta(days=6)
    holidays: list[date] = []
    extra_workdays: list[date] = []
    day = start
    while day <= end:
        working = is_workday(day)
        if day.weekday() >= 5:
            if working:
                extra_workdays.append(day)
        elif not working:
            holidays.append(day)
        day += timedelta(days=1)
    return holidays, extra_workdays


def _occupancy_in_weeks_span(
    weeks: Sequence, occupancy: Mapping[date | str, int]
) -> dict[str, int]:
    """Occupied days on quote weeks span; omit zeros (client treats missing as 0)."""
    if not weeks:
        return {}
    start = weeks[0].week_start
    end = weeks[-1].week_start + timedelta(days=6)
    out: dict[str, int] = {}
    day = start
    while day <= end:
        occupied = _occupied_lookup(occupancy, day)
        if occupied:
            out[day.isoformat()] = occupied
        day += timedelta(days=1)
    return out


def _pour_days(pairs: Sequence[tuple[date, int]]) -> list[PourDay]:
    """Дни с take ≥ 1 в порядке pack_pour. Нулевые дни в сетку не входят."""
    return [
        PourDay(date=day, tracks=int(take))
        for day, take in pairs
        if int(take) >= 1
    ]


def _quote_to_response(
    quote: PromiseQuote,
    *,
    is_workday: WorkdayFn,
    occupancy: Mapping[date | str, int] | None = None,
) -> PromiseQuoteResponse:
    window = None
    if quote.window is not None:
        window = PromiseQuoteWindow(
            from_week=quote.window.from_week,
            to_week=quote.window.to_week,
            promised_date=quote.window.promised_date,
        )
    holidays, extra_workdays = _calendar_in_weeks_span(quote.weeks, is_workday)
    return PromiseQuoteResponse(
        tracks=quote.tracks,
        solo_days=quote.solo_days,
        solo_date=quote.solo_date,
        solo_week_end_date=quote.solo_week_end_date,
        earliest_start_week=quote.earliest_start_week,
        first_pour_date=quote.first_pour_date,
        first_pour_free=quote.first_pour_free,
        window=window,
        weeks=[
            PromiseQuoteWeek(
                week_start=week.week_start,
                workdays=week.workdays,
                capacity=week.capacity,
                planned=week.planned,
                promised=week.promised,
                held=week.held,
                free=week.free,
            )
            for week in quote.weeks
        ],
        knob=quote.knob,
        holidays=holidays,
        extra_workdays=extra_workdays,
        occupancy=_occupancy_in_weeks_span(quote.weeks, occupancy or {}),
        pour_days=_pour_days(quote.pour_days),
    )


def _actor(user: dict) -> str:
    username = user.get("username")
    if username:
        return str(username)
    user_id = user.get("id")
    return "" if user_id is None else str(user_id)


def _can_release_hold(user: dict, hold: Mapping) -> bool:
    if is_admin(user):
        return True
    actor = _actor(user)
    return bool(actor) and str(hold.get("created_by") or "") == actor


def _as_date(value: date | datetime | str) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return date.fromisoformat(str(value)[:10])


def _as_dt(value: datetime | str) -> datetime:
    if isinstance(value, datetime):
        return value
    return datetime.fromisoformat(str(value))


def _iso_dt(value: datetime) -> str:
    return value.isoformat(timespec="seconds")


def _parse_optional_dt(value: object) -> datetime | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value
    text = str(value).strip()
    if not text:
        return None
    return datetime.fromisoformat(text.replace(" ", "T", 1))


def _far_weeks_to_response(row: Mapping) -> PromiseFarWeeksResponse:
    updated = row.get("updated_at")
    return PromiseFarWeeksResponse(
        far_weeks=int(row["far_weeks"]),
        updated_by=None if row.get("updated_by") is None else str(row["updated_by"]),
        updated_at=None if updated is None else _as_dt(updated),
    )


def _knob_to_response(row: Mapping) -> PromiseTracksPerDayResponse:
    return PromiseTracksPerDayResponse(
        tracks_per_day=int(row["tracks_per_day"]),
        updated_by=row.get("updated_by"),
        updated_at=_parse_optional_dt(row.get("updated_at")),
        min=1,
        max=TRACKS_PER_DAY_HARD_CAP,
    )


def _hold_to_response(row: Mapping) -> PromiseHoldResponse:
    expires_raw = row.get("expires_at")
    if expires_raw is None:
        raise PromiseError("hold is missing expires_at")
    return PromiseHoldResponse(
        id=int(row["id"]),
        kp_id=int(row["kp_id"]),
        kind="hold",
        status=row["status"],
        tracks_total=int(row["tracks_total"]),
        promised_date=_as_date(row["promised_date"]),
        expires_at=_as_dt(expires_raw),
        created_by=row.get("created_by"),
        created_at=_as_dt(row["created_at"]),
        allocations=[
            PromiseHoldAllocation(week_start=_as_date(week_start), tracks=int(tracks))
            for week_start, tracks in row.get("allocations") or ()
        ],
    )


def end_of_local_day(day: date) -> datetime:
    return datetime.combine(day, time(23, 59, 59))


def _normalized_exclusions(
    exclusions: Sequence[Mapping[str, Any] | Any],
) -> list[tuple[int, date, str]]:
    unique: dict[tuple[int, date], str] = {}
    for item in exclusions:
        if isinstance(item, Mapping):
            kp_id = item.get("kp_id")
            week_start = item.get("week_start")
            reason = item.get("reason")
        else:
            kp_id = getattr(item, "kp_id", None)
            week_start = getattr(item, "week_start", None)
            reason = getattr(item, "reason", None)
        text = "" if reason is None else str(reason).strip()
        if not text:
            raise PromiseExclusionError("Причина снятия обещанного КП обязательна")
        if kp_id is None or week_start is None:
            raise PromiseExclusionError("Исключение должно содержать kp_id и week_start")
        unique[(int(kp_id), _as_date(week_start))] = text
    return [(kp_id, week, reason) for (kp_id, week), reason in unique.items()]


class PromiseService:
    """Quote weekly buckets and pin a same-day hold (not a KP status)."""

    def __init__(
        self,
        *,
        db_path: str | None = None,
        repository: PromiseRepository | None = None,
        kp_loader: KpLoader | None = None,
        occupancy_loader: OccupancyLoader | None = None,
        capacity_loader: Callable[[], Mapping[date | str, int]] | None = None,
        today: date | None = None,
        now: datetime | None = None,
        is_workday: WorkdayFn | None = None,
        week_count: int = 26,
    ) -> None:
        settings = get_settings()
        self.db_path = db_path or str(settings.plita_db_path)
        self.repository = repository or PromiseRepository(db_path=self.db_path)
        self._kp_loader = kp_loader
        self._occupancy_loader = occupancy_loader
        self._capacity_loader = capacity_loader
        self._now = now
        self._today = today
        self._is_workday = is_workday
        self._week_count = week_count

    def reserve(self, kp_id: int) -> int:
        """Резерв из плит «в производстве». У холда без таких плит — ``tracks_total``."""
        meters = self.repository.sum_production_meters(kp_id)
        if meters > 0:
            return estimate_tracks(meters)
        hold = self.repository.get_active_hold(kp_id, now=self._moment())
        if hold is None:
            return 0
        return int(hold["tracks_total"])

    def reconcile(
        self,
        kp_ids: Collection[int] | None = None,
        reason: str = "",
        conn=None,
    ) -> None:
        """Пересчёт резерва и риска. Дату не двигает и из цеха сам не вызывается."""
        own = conn is None
        connection = self.repository.connect_for_update() if own else conn
        failed: list[int] = []
        try:
            rows = self.repository.list_promises_for_reconcile(connection, kp_ids)
            for row in rows:
                reserve = self._apply_reserve_status(connection, row)
                try:
                    self._apply_capacity_risk(connection, row, reserve, reason)
                except Exception:
                    logger.exception(
                        "promise reconcile check failed for kp_id=%s",
                        row["kp_id"],
                    )
                    if own:
                        failed.append(int(row["id"]))
                    else:
                        self.repository.set_promise_needs_review_on(
                            connection, int(row["id"])
                        )
            if own:
                connection.commit()
        except Exception:
            if own:
                connection.rollback()
            raise
        finally:
            if own:
                connection.close()
        for promise_id in failed:
            self.repository.mark_promise_needs_review(promise_id)

    def promise_card_label(self, kp_id: int) -> str | None:
        """Надпись карточки рядом с датой. В базу не пишет."""
        if self.reserve(int(kp_id)) <= 0:
            return None
        if self.promise_threat_label(int(kp_id)):
            return "срок под угрозой"
        connection = self.repository._connect()
        try:
            rows = self.repository.list_promises_for_reconcile(connection, [int(kp_id)])
        finally:
            connection.close()
        for row in rows:
            if row["status"] == "active" and row["risk_state"] == "plan_late":
                return "в плане позже даты"
        return None

    def apply_saved_plan_lateness(self, plan: Mapping[str, Any]) -> None:
        """Последний день плит КП из сохранённого документа. Дату обещания не двигает."""
        last_day = _last_plate_day_by_kp(plan)
        if not last_day:
            return
        conn = self.repository.connect_for_update()
        try:
            rows = self.repository.list_promises_for_reconcile(conn, list(last_day))
            for row in rows:
                if row["status"] != "active":
                    continue
                dues = [
                    alloc["due"]
                    for alloc in row["allocs"]
                    if alloc["due"] is not None
                ]
                due = min(dues) if dues else _as_date(row["promised_date"])
                day = last_day.get(int(row["kp_id"]))
                if due is None or day is None:
                    continue
                promise_id = int(row["id"])
                if day > due:
                    if row["risk_state"] == "plan_late":
                        continue
                    self.repository.set_promise_risk_state(conn, promise_id, "plan_late")
                    owner = self.repository._promise_owner_user_id(
                        conn, int(row["kp_id"])
                    )
                    if owner is None:
                        continue
                    self.repository._insert_notification(
                        conn,
                        user_id=owner,
                        kind=KIND_PROMISE_AT_RISK,
                        payload={
                            "kp_id": int(row["kp_id"]),
                            "reason": "plan_late",
                            "due": due.isoformat(),
                        },
                        created_at=self._moment(),
                    )
                elif row["risk_state"] == "plan_late":
                    self.repository.set_promise_risk_state(conn, promise_id, None)
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def promise_threat_label(self, kp_id: int) -> str | None:
        """Надпись карточки при чтении. В базу не пишет и ночью не бегает."""
        if self.reserve(kp_id) <= 0:
            return None
        today = self._today or self._moment().date()
        connection = self.repository._connect()
        try:
            rows = self.repository.list_promises_for_reconcile(connection, [int(kp_id)])
        finally:
            connection.close()
        for row in rows:
            if row["status"] != "active":
                continue
            for alloc in row["allocs"]:
                due = alloc["due"]
                if due is not None and due < today:
                    return "срок под угрозой"
        return None

    def _apply_reserve_status(self, conn, row: dict) -> int:
        meters = self.repository.sum_production_meters(
            int(row["kp_id"]), _external_conn=conn
        )
        reserve = estimate_tracks(meters) if meters > 0 else 0
        exact = any(alloc["due"] is not None for alloc in row["allocs"])
        if reserve <= 0:
            if row["status"] == "active":
                self.repository.set_promise_consumed(conn, int(row["id"]))
                row["status"] = "consumed"
            return 0
        if exact and row["status"] == "consumed":
            self.repository.reopen_exact_promise(conn, int(row["id"]))
            row["status"] = "active"
        return reserve

    def _apply_capacity_risk(self, conn, row: dict, reserve: int, reason: str) -> None:
        if row["status"] != "active" or reserve <= 0:
            return
        dues = [alloc["due"] for alloc in row["allocs"] if alloc["due"] is not None]
        if not dues:
            return
        due = min(dues)
        today = self._today or self._moment().date()
        if due < today:
            return
        decision = check_issue(
            today=today,
            due=due,
            tracks=reserve,
            obligations=self._obligations(conn),
            occupancy=self._occupancy(),
            knob=self.repository.get_promise_tracks_per_day(),
            day_capacity=self._day_capacities(),
            is_workday=self._resolve_workday(),
            exclude_kp_id=int(row["kp_id"]),
        )
        if decision.ok:
            if row["risk_state"] == "capacity":
                self.repository.set_promise_risk_state(conn, int(row["id"]), None)
                row["risk_state"] = None
            return
        if row["risk_state"] == "capacity":
            return
        self.repository.set_promise_risk_state(conn, int(row["id"]), "capacity")
        row["risk_state"] = "capacity"
        owner = self.repository._promise_owner_user_id(conn, int(row["kp_id"]))
        if owner is None:
            return
        self.repository._insert_notification(
            conn,
            user_id=owner,
            kind=KIND_PROMISE_AT_RISK,
            payload={
                "kp_id": int(row["kp_id"]),
                "reason": reason,
                "due": due.isoformat(),
            },
            created_at=self._moment(),
        )

    def get_quote(self, kp_id: int, *, user: dict) -> PromiseQuoteResponse:
        raw = self._load_kp(kp_id)
        assert_offer_read_access(user, raw)
        occupancy = self._occupancy()
        quote = self._compute_quote(raw, exclude_kp_id=kp_id, occupancy=occupancy)
        response = _quote_to_response(
            quote, is_workday=self._resolve_workday(), occupancy=occupancy
        )
        return self._with_pool_layout(response, kp_id=kp_id, occupancy=occupancy)

    def preview_production_company(
        self,
        kp_id: int,
        kp_ids: Sequence[int],
        *,
        user: dict,
    ) -> ProductionCompanyPreview:
        """День конца заливки суммы оценок. В базу не пишет."""
        opened = self._load_kp(int(kp_id))
        assert_offer_read_access(user, opened)
        members = _company_member_ids(int(kp_id), kp_ids)
        extras = members[1:]
        if extras and not _is_pure_plates(opened):
            raise PromisePreviewError(
                f"КП №{kp_id} нельзя включить в совместную заливку"
            )
        for extra in extras:
            self._require_companion(extra)
        meters = [self.repository.sum_issue_meters(member) for member in members]
        tracks = sum_track_estimates(meters, self.repository.get_promise_buffer())
        pour = self._company_pour(tracks, exclude_kp_ids=members)
        return ProductionCompanyPreview(
            tracks=tracks,
            solo_date=None if pour is None else pour.solo_date,
            pour_days=_pour_days(() if pour is None else pour.allocations),
        )

    def _require_companion(self, kp_id: int) -> None:
        try:
            raw = self._load_kp(kp_id)
        except PromiseNotFoundError as exc:
            raise PromisePreviewError(
                f"КП №{kp_id} нельзя включить в совместную заливку"
            ) from exc
        if not _row_is_production_companion(raw):
            raise PromisePreviewError(
                f"КП №{kp_id} нельзя включить в совместную заливку"
            )

    def _company_pour(
        self,
        tracks: int,
        *,
        exclude_kp_ids: Sequence[int],
    ) -> PourPlan | None:
        """Один pack_pour на сумму компании: и solo_date, и pour_days."""
        if tracks <= 0:
            return None
        today = self._today or self._moment().date()
        occupancy = self._occupancy()
        knob = self.repository.get_promise_tracks_per_day()
        is_workday = self._resolve_workday()
        day_capacity = self._day_capacities()
        weeks = build_weeks(
            today,
            occupancy,
            promised_by_week=self.repository.sum_promised_by_week(
                exclude_kp_ids=exclude_kp_ids
            ),
            held_by_week=self.repository.sum_held_by_week(
                today=today,
                now=self._moment(),
            ),
            knob=knob,
            week_count=self._week_count,
            is_workday=is_workday,
            day_capacity=day_capacity,
        )
        return pack_pour(
            tracks,
            occupancy,
            weeks,
            today=today,
            knob=knob,
            is_workday=is_workday,
            day_capacity=day_capacity,
        )

    def _with_pool_layout(
        self,
        response: PromiseQuoteResponse,
        *,
        kp_id: int,
        occupancy: Mapping[date | str, int],
    ) -> PromiseQuoteResponse:
        today = self._today or self._moment().date()
        knob = response.knob
        day_capacity = self._day_capacities()
        is_workday = self._resolve_workday()
        conn = self.repository._connect()
        try:
            obligations = self._obligations(conn)
        finally:
            conn.close()
        laid = layout_pools(
            today=today,
            obligations=obligations,
            occupancy=occupancy,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=is_workday,
        )
        earliest = find_earliest(
            today=today,
            tracks=response.tracks,
            obligations=obligations,
            occupancy=occupancy,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=is_workday,
            exclude_kp_id=kp_id,
        )
        return response.model_copy(
            update={
                "earliest_date": earliest,
                "pool_start": laid.pool_start,
                "pools": [
                    PromisePoolRow(
                        due_date=row.due_date,
                        tracks=row.tracks,
                        kp_count=row.kp_count,
                    )
                    for row in laid.pools
                ],
                "pool_cells": {
                    iso: [
                        PromisePoolCell(due_date=cell.due_date, tracks=cell.tracks)
                        for cell in slices
                    ]
                    for iso, slices in laid.cells.items()
                },
                "far_weeks": self.repository.get_promise_far_weeks(),
                "closed_days": list(laid.closed_days),
            }
        )

    def list_week_occupants(
        self, kp_id: int, week_start: date, *, user: dict
    ) -> PromiseWeekOccupantsResponse:
        raw = self._load_kp(kp_id)
        assert_offer_read_access(user, raw)
        if week_start.weekday() != 0:
            raise PromiseWeekInvalidError("week_start должен быть понедельником.")
        moment = self._moment()
        self.repository.expire_stale_holds(now=moment)
        rows = self.repository.list_week_allocs(
            week_start, kinds=("promise", "hold"), now=moment
        )
        planned = self._planned_for_week(week_start)
        occupants = [
            PromiseWeekOccupant(
                kp_id=row["kp_id"],
                customer_name=self._customer_name(row["kp_id"]),
                kind=row["kind"],
                tracks=row["tracks"],
                promised_date=row["promised_date"],
                is_current=row["kp_id"] == kp_id,
            )
            for row in rows
        ]
        return PromiseWeekOccupantsResponse(
            week_start=week_start, planned=planned, occupants=occupants
        )

    def get_tracks_per_day(self, *, user: dict) -> PromiseTracksPerDayResponse:
        del user
        return _knob_to_response(self.repository.get_promise_tracks_per_day_row())

    def set_tracks_per_day(
        self, tracks_per_day: int, *, user: dict
    ) -> PromiseTracksPerDayResponse:
        value = int(tracks_per_day)
        if value < 1 or value > TRACKS_PER_DAY_HARD_CAP:
            raise PromiseKnobInvalidError(
                f"Дорожек в день: от 1 до {TRACKS_PER_DAY_HARD_CAP}."
            )
        row = self.repository.set_promise_tracks_per_day(
            value,
            updated_by=_actor(user),
            updated_at=self._moment(),
        )
        return _knob_to_response(row)

    def get_far_weeks(self, *, user: dict) -> PromiseFarWeeksResponse:
        del user
        return _far_weeks_to_response(self.repository.get_promise_far_weeks_row())

    def set_far_weeks(self, far_weeks: int, *, user: dict) -> PromiseFarWeeksResponse:
        value = int(far_weeks)
        if value < 1 or value > 26:
            raise PromiseFarWeeksInvalidError("Порог дальней даты: от 1 до 26 недель.")
        row = self.repository.set_promise_far_weeks(
            value,
            updated_by=_actor(user),
            updated_at=self._moment(),
        )
        return _far_weeks_to_response(row)

    def create_hold(
        self,
        kp_id: int,
        *,
        user: dict,
        promised_date: date | None = None,
        execution_terms: str | None = None,
    ) -> PromiseHoldResponse:
        raw = self._load_kp(kp_id)
        assert_offer_write_access(user, raw)
        moment = self._moment()
        if promised_date is None and execution_terms is not None:
            promised_date = _date_from_execution_terms(execution_terms)
        if promised_date is None:
            quote = self._compute_quote(raw, exclude_kp_id=kp_id)
            if quote.tracks <= 0 or quote.window is None:
                raise PromiseHoldUnavailableError(
                    "Нельзя закрепить срок: нет окна в недельных корзинах."
                )
            tracks = quote.tracks
            chosen = quote.window.promised_date
            allocations = quote.window.allocations
            due = None
        else:
            payload = self.evaluate_move_gate(
                kp_id, promised_date, user=user, raw=raw
            )
            if payload is None or payload.tracks_total <= 0:
                raise PromiseHoldUnavailableError(
                    "Нельзя закрепить срок: нет плит для резерва."
                )
            tracks = int(payload.tracks_total)
            chosen = promised_date
            monday = promised_date - timedelta(days=promised_date.weekday())
            allocations = ((monday, tracks),)
            due = promised_date
        row = self.repository.insert_hold(
            kp_id=int(kp_id),
            tracks_total=tracks,
            promised_date=chosen,
            allocations=allocations,
            created_by=_actor(user),
            created_at=moment,
            expires_at=end_of_local_day(moment.date()),
            now=moment,
            due_date=due,
        )
        return _hold_to_response(row)

    def release_hold(self, kp_id: int, *, user: dict) -> PromiseHoldResponse:
        raw = self._load_kp(kp_id)
        assert_offer_write_access(user, raw)
        moment = self._moment()
        current = self.repository.get_active_hold(kp_id, now=moment)
        if current is None:
            raise PromiseHoldNotFoundError("Активный холд не найден.")
        if not _can_release_hold(user, current):
            raise PromiseHoldForbiddenError(
                "Снять холд может только владелец или администратор."
            )
        released = self.repository.release_hold(kp_id, now=moment)
        if released is None:
            raise PromiseHoldNotFoundError("Активный холд не найден.")
        return _hold_to_response(released)

    def get_hold(self, kp_id: int, *, user: dict) -> PromiseHoldResponse | None:
        raw = self._load_kp(kp_id)
        assert_offer_read_access(user, raw)
        row = self.repository.get_latest_hold(kp_id, now=self._moment())
        return None if row is None else _hold_to_response(row)

    def evaluate_move_gate(
        self,
        kp_id: int,
        requested_date: date,
        *,
        user: dict,
        raw: dict | None = None,
    ) -> MovePromisePayload | None:
        """Проверка без записи. Повтор того же запроса — это и есть подтверждение."""
        return self._decide_move(
            kp_id, requested_date, user=user, raw=raw, conn=None
        )

    def commit_move_with_gate(
        self,
        kp_id: int,
        execution_terms: str,
        *,
        user: dict,
        raw: dict | None = None,
    ) -> int:
        """Проверка и запись в одном ``BEGIN IMMEDIATE``. Отказ ничего не пишет."""
        requested = datetime.strptime(execution_terms, "%d.%m.%Y").date()
        conn = self.repository.connect_for_update()
        try:
            payload = self._decide_move(
                kp_id, requested, user=user, raw=raw, conn=conn
            )
            ordered = commit_move_to_production(
                kp_id,
                execution_terms,
                self.db_path,
                promise=payload,
                _external_conn=conn,
            )
            conn.commit()
            return ordered
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def commit_company_move(
        self,
        kp_id: int,
        execution_terms: str,
        kp_ids: Sequence[int] = (),
        *,
        user: dict,
        gate: Callable[[int, Any], None] | None = None,
    ) -> None:
        """Вся компания в одном ``BEGIN IMMEDIATE``. Отказ не пишет никого.

        Ноль метров — 0 дорожек и отпуск холда на этом соединении.
        ``_issue_tracks`` здесь не вызывается: он подставил бы дорожки холда.
        ``commit_move_with_gate`` тоже не вызывается.
        """
        requested = datetime.strptime(execution_terms, "%d.%m.%Y").date()
        members = _company_member_ids(int(kp_id), kp_ids)
        buffer = self.repository.get_promise_buffer()
        conn = self.repository.connect_for_update()
        try:
            if gate is not None:
                for member in members:
                    gate(member, conn)
            self._reject_company_date(requested)
            tracks_by = {
                member: self._company_member_tracks(member, conn, buffer)
                for member in members
            }
            total = sum(tracks_by.values())
            if total > 0:
                self._reject_company_pool(conn, requested, total, members)
            moment = self._moment()
            for member in members:
                tracks = tracks_by[member]
                payload = None
                if tracks > 0:
                    payload = self._company_member_payload(
                        member,
                        requested,
                        tracks,
                        user=user,
                        moment=moment,
                        conn=conn,
                    )
                else:
                    self.repository.release_active_hold_on(
                        conn, member, now=moment
                    )
                commit_move_to_production(
                    member,
                    execution_terms,
                    self.db_path,
                    promise=payload,
                    _external_conn=conn,
                )
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _reject_company_date(self, requested: date) -> None:
        today = self._today or self._moment().date()
        if requested <= today:
            raise PromiseGateError(
                "Дата раньше первого рабочего дня после сегодня."
            )
        if requested > today + timedelta(weeks=26):
            raise PromiseGateError("Дата дальше 26 недель.")

    def _company_member_tracks(self, kp_id: int, conn, buffer: float) -> int:
        meters = self.repository.sum_issue_meters(int(kp_id), _external_conn=conn)
        if meters <= 0:
            return 0
        return estimate_tracks(meters, buffer)

    def _reject_company_pool(
        self,
        conn,
        requested: date,
        tracks: int,
        members: Sequence[int],
    ) -> None:
        today = self._today or self._moment().date()
        occupancy = self._occupancy()
        knob = self.repository.get_promise_tracks_per_day()
        day_capacity = self._day_capacities()
        is_workday = self._resolve_workday()
        obligations = self._obligations(conn)
        decision = check_issue(
            today=today,
            due=requested,
            tracks=tracks,
            obligations=obligations,
            occupancy=occupancy,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=is_workday,
            exclude_kp_ids=members,
        )
        if decision.ok:
            return
        earliest = find_earliest(
            today=today,
            tracks=tracks,
            obligations=obligations,
            occupancy=occupancy,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=is_workday,
            exclude_kp_ids=members,
            not_before=requested,
        )
        closed = slot_cap(
            requested,
            is_workday=is_workday,
            knob=knob,
            day_capacity=day_capacity,
        ) <= 0
        self._raise_no_room(
            today=today,
            requested=requested,
            earliest=earliest,
            blocker=None if closed else decision.blocker,
            message=(
                "Этот день выходной, праздник или без ёмкости."
                if closed
                else None
            ),
        )

    def _company_member_payload(
        self,
        kp_id: int,
        requested: date,
        tracks: int,
        *,
        user: dict,
        moment: datetime,
        conn,
    ) -> MovePromisePayload:
        monday = requested - timedelta(days=requested.weekday())
        hold = self.repository.get_active_hold(
            int(kp_id), now=moment, _external_conn=conn
        )
        return MovePromisePayload(
            tracks_total=tracks,
            promised_date=requested.isoformat(),
            allocations=((monday.isoformat(), tracks),),
            created_by=_actor(user),
            created_at=_iso_dt(moment),
            convert_hold_id=None if hold is None else int(hold["id"]),
            due_date=requested.isoformat(),
        )

    def _decide_move(
        self,
        kp_id: int,
        requested: date,
        *,
        user: dict,
        raw: dict | None,
        conn,
    ) -> MovePromisePayload | None:
        offer = raw if raw is not None else self._load_kp(kp_id)
        assert_offer_read_access(user, offer)
        today = self._today or self._moment().date()
        if requested <= today:
            raise PromiseGateError(
                "Дата раньше первого рабочего дня после сегодня."
            )
        if requested > today + timedelta(weeks=26):
            raise PromiseGateError("Дата дальше 26 недель.")
        tracks = self._issue_tracks(int(kp_id), conn=conn)
        if tracks <= 0:
            return None
        occupancy = self._occupancy()
        knob = self.repository.get_promise_tracks_per_day()
        day_capacity = self._day_capacities()
        is_workday = self._resolve_workday()
        obligations = self._obligations(conn)
        decision = check_issue(
            today=today,
            due=requested,
            tracks=tracks,
            obligations=obligations,
            occupancy=occupancy,
            knob=knob,
            day_capacity=day_capacity,
            is_workday=is_workday,
            exclude_kp_id=int(kp_id),
        )
        if not decision.ok:
            earliest = find_earliest(
                today=today,
                tracks=tracks,
                obligations=obligations,
                occupancy=occupancy,
                knob=knob,
                day_capacity=day_capacity,
                is_workday=is_workday,
                exclude_kp_id=int(kp_id),
                not_before=requested,
            )
            closed = slot_cap(
                requested,
                is_workday=is_workday,
                knob=knob,
                day_capacity=day_capacity,
            ) <= 0
            self._raise_no_room(
                today=today,
                requested=requested,
                earliest=earliest,
                blocker=None if closed else decision.blocker,
                message=(
                    "Этот день выходной, праздник или без ёмкости."
                    if closed
                    else None
                ),
            )
        moment = self._moment()
        monday = requested - timedelta(days=requested.weekday())
        hold = self.repository.get_active_hold(
            int(kp_id), now=moment, _external_conn=conn
        )
        return MovePromisePayload(
            tracks_total=tracks,
            promised_date=requested.isoformat(),
            allocations=((monday.isoformat(), tracks),),
            created_by=_actor(user),
            created_at=_iso_dt(moment),
            convert_hold_id=None if hold is None else int(hold["id"]),
            due_date=requested.isoformat(),
        )

    def _raise_no_room(
        self,
        *,
        today: date,
        requested: date,
        earliest: date | None,
        blocker: str | None,
        message: str | None,
    ) -> None:
        weeks = self.repository.get_promise_far_weeks()
        far = (
            earliest is not None and (earliest - today).days > weeks * 7
        )
        raise PromiseNoRoomError(
            requested_date=requested,
            earliest_date=earliest,
            blocker=blocker,
            far_warning=far,
            far_weeks=weeks,
            message=message,
        )

    def _issue_tracks(self, kp_id: int, *, conn) -> int:
        meters = self.repository.sum_issue_meters(kp_id, _external_conn=conn)
        if meters > 0:
            return estimate_tracks(meters)
        hold = self.repository.get_active_hold(
            kp_id, now=self._moment(), _external_conn=conn
        )
        if hold is None:
            return 0
        return int(hold["tracks_total"])

    def _obligations(self, conn) -> tuple[Obligation, ...]:
        rows = self.repository.list_open_obligations(
            now=self._moment(), _external_conn=conn
        )
        return tuple(
            Obligation(
                kp_id=int(row["kp_id"]),
                tracks=int(row["tracks"]),
                due=row["due"],
                label=str(row["label"]),
                issued_seq=int(row["issued_seq"]),
                week_start=row["week_start"],
                kind=str(row["kind"]),
            )
            for row in rows
        )

    def settle_plan_commit(
        self,
        *,
        entered_kp_ids: Collection[int],
        covered_weeks: Sequence[date],
        _external_conn: Any | None = None,
    ) -> PlanCommitSettlement:
        """Consume covered allocs of entered KPs; overdue missed ones (level 2).

        Does not raise on overdue — the commit continues. Write errors propagate
        so the caller can roll back the same connection.
        """
        own = _external_conn is None
        conn = self.repository.connect_for_update() if own else _external_conn
        try:
            raw = self.repository.apply_plan_commit_settlement(
                entered_kp_ids=entered_kp_ids,
                covered_weeks=covered_weeks,
                _external_conn=conn,
            )
            self._close_zero_reserve(conn, entered_kp_ids)
            if own:
                conn.commit()
        except Exception:
            if own:
                conn.rollback()
            raise
        finally:
            if own:
                conn.close()
        return PlanCommitSettlement(
            consumed_alloc_ids=raw["consumed_alloc_ids"],
            overdue_alloc_ids=raw["overdue_alloc_ids"],
            consumed_promise_ids=raw["consumed_promise_ids"],
        )

    def _close_zero_reserve(self, conn, kp_ids: Collection[int]) -> None:
        """Закрыть обещания без метров «в производстве». Проверку места не делает."""
        rows = self.repository.list_promises_for_reconcile(conn, kp_ids)
        for row in rows:
            if row["status"] != "active":
                continue
            meters = self.repository.sum_production_meters(
                int(row["kp_id"]), _external_conn=conn
            )
            if meters <= 0:
                self.repository.set_promise_consumed(conn, int(row["id"]))

    def list_overdue_allocations(self) -> list[dict]:
        """Overdue week allocations of promised KPs (readable after settle)."""
        return self.repository.list_overdue_allocations()

    def record_plan_exclusions(
        self,
        *,
        plan_id: str,
        exclusions: Sequence[Mapping[str, Any] | Any],
        excluded_by: str,
        user: Mapping[str, Any] | None = None,
        _external_conn: Any | None = None,
    ) -> list[PlanExclusionRecord]:
        """Journal promised-KP exclusions + notify the owner. Does not block build."""
        actor = excluded_by or (_actor(dict(user)) if user else "")
        items = _normalized_exclusions(exclusions)
        if not items:
            return []
        raw = self.repository.record_exclusions(
            plan_id=str(plan_id),
            items=items,
            excluded_by=actor,
            created_at=self._moment(),
            _external_conn=_external_conn,
        )
        return [
            PlanExclusionRecord(
                exclusion_id=int(row["exclusion_id"]),
                notification_id=row["notification_id"],
                kp_id=int(row["kp_id"]),
                week_start=_as_date(row["week_start"]),
                reason=str(row["reason"]),
            )
            for row in raw
        ]

    def list_plan_exclusions(
        self,
        *,
        plan_id: str | None = None,
        kp_id: int | None = None,
    ) -> list[dict]:
        """Read the exclusion journal written at plan build."""
        return self.repository.list_exclusions(plan_id=plan_id, kp_id=kp_id)

    def release_on_delete(
        self,
        kp_id: int,
        *,
        _external_conn: Any | None = None,
    ) -> tuple[int, ...]:
        """Release active promise and hold so delete frees weekly buckets."""
        return self.repository.release_active_for_kp(
            int(kp_id),
            _external_conn=_external_conn,
        )

    def recalc_on_composition_change(
        self,
        kp_id: int,
        *,
        raw: dict | None = None,
    ) -> PromiseRecalcResult:
        """Пересчёт после правки состава. Дату и срок сам не двигает."""
        _ = raw
        current = self.repository.get_active_promise(int(kp_id))
        old_date = None if current is None else _as_date(current["promised_date"])
        old_tracks = 0 if current is None else int(current["tracks_total"])
        check = self.review_after_edit(int(kp_id), previous_tracks=old_tracks)
        return PromiseRecalcResult(
            promise_id=None if current is None else int(current["id"]),
            old_promised_date=old_date,
            new_promised_date=old_date,
            tracks=old_tracks,
            notified=False,
            notification_id=None,
            promise_check=check,
        )

    def review_after_edit(
        self,
        kp_id: int,
        *,
        previous_tracks: int | None = None,
    ) -> dict | None:
        """Сверка резерва после правки. Дата остаётся. Диалог — только если N вырос и места нет."""
        stored = previous_tracks
        if stored is None:
            current = self.repository.get_active_promise(int(kp_id))
            stored = 0 if current is None else int(current["tracks_total"])
        try:
            self.reconcile([int(kp_id)], "kp_edit")
        except Exception:
            logger.exception("promise review after edit failed kp_id=%s", kp_id)
            self._mark_kp_needs_review(int(kp_id))
            return _review_failure()
        if self.reserve(int(kp_id)) <= int(stored):
            return None
        try:
            return self._promise_check_for(int(kp_id))
        except Exception:
            logger.exception("promise check after edit failed kp_id=%s", kp_id)
            self._mark_kp_needs_review(int(kp_id))
            return _review_failure()

    def reschedule_promise(self, kp_id: int, requested: date, *, user: dict) -> None:
        """Поставить выбранную дату и срок КП в одной транзакции."""
        conn = self.repository.connect_for_update()
        try:
            payload = self._decide_move(
                int(kp_id), requested, user=user, raw=None, conn=conn
            )
            if payload is None:
                raise PromiseGateError("Нет плит для нового срока.")
            self.repository.move_exact_promise_date(
                conn,
                int(kp_id),
                requested,
                requested.strftime("%d.%m.%Y"),
            )
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def keep_promise_date(self, kp_id: int, *, user: dict) -> None:
        """Оставить дату и пометить «срок под угрозой». Повтор уведомление не шлёт."""
        offer = self._load_kp(int(kp_id))
        assert_offer_write_access(user, offer)
        conn = self.repository.connect_for_update()
        try:
            row = conn.execute(
                """
                SELECT id, risk_state, promised_date
                FROM kp_promise
                WHERE kp_id = ? AND kind = 'promise' AND status = 'active'
                ORDER BY id DESC LIMIT 1
                """,
                (int(kp_id),),
            ).fetchone()
            if row is None:
                raise PromiseNotFoundError("Активное обещание не найдено.")
            if row[1] != "capacity":
                self.repository.set_promise_risk_state(conn, int(row[0]), "capacity")
                owner = self.repository._promise_owner_user_id(conn, int(kp_id))
                if owner is not None:
                    self.repository._insert_notification(
                        conn,
                        user_id=owner,
                        kind=KIND_PROMISE_AT_RISK,
                        payload={
                            "kp_id": int(kp_id),
                            "reason": "keep",
                            "due": str(row[2]),
                        },
                        created_at=self._moment(),
                    )
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _promise_check_for(self, kp_id: int) -> dict | None:
        connection = self.repository._connect()
        try:
            rows = self.repository.list_promises_for_reconcile(connection, [kp_id])
        finally:
            connection.close()
        active = next((row for row in rows if row["status"] == "active"), None)
        if active is None:
            return None
        dues = [alloc["due"] for alloc in active["allocs"] if alloc["due"] is not None]
        if not dues:
            return None
        due = min(dues)
        today = self._today or self._moment().date()
        if due < today:
            return None
        reserve = self.reserve(kp_id)
        conn = self.repository._connect()
        try:
            obligations = self._obligations(conn)
            occupancy = self._occupancy()
            knob = self.repository.get_promise_tracks_per_day()
            day_capacity = self._day_capacities()
            is_workday = self._resolve_workday()
            decision = check_issue(
                today=today,
                due=due,
                tracks=reserve,
                obligations=obligations,
                occupancy=occupancy,
                knob=knob,
                day_capacity=day_capacity,
                is_workday=is_workday,
                exclude_kp_id=kp_id,
            )
            if decision.ok:
                return None
            earliest = find_earliest(
                today=today,
                tracks=reserve,
                obligations=obligations,
                occupancy=occupancy,
                knob=knob,
                day_capacity=day_capacity,
                is_workday=is_workday,
                exclude_kp_id=kp_id,
                not_before=due,
            )
        finally:
            conn.close()
        weeks = self.repository.get_promise_far_weeks()
        far = earliest is not None and (earliest - today).days > weeks * 7
        return {
            "earliest_date": None if earliest is None else earliest.isoformat(),
            "blocker": decision.blocker,
            "far_warning": far,
            "far_weeks": weeks,
            "needs_review": False,
            "message": None,
        }

    def _mark_kp_needs_review(self, kp_id: int) -> None:
        connection = self.repository._connect()
        try:
            rows = self.repository.list_promises_for_reconcile(connection, [kp_id])
        finally:
            connection.close()
        for row in rows:
            self.repository.mark_promise_needs_review(int(row["id"]))

    def _compute_quote(
        self,
        raw: dict,
        *,
        exclude_kp_id: int | None,
        occupancy: Mapping[date | str, int] | None = None,
    ) -> PromiseQuote:
        today = self._today or self._moment().date()
        occ = occupancy if occupancy is not None else self._occupancy()
        knob = self.repository.get_promise_tracks_per_day()
        buffer = self.repository.get_promise_buffer()
        promised = self.repository.sum_promised_by_week(exclude_kp_id=exclude_kp_id)
        held = self.repository.sum_held_by_week(
            today=today,
            now=self._moment(),
            exclude_kp_id=exclude_kp_id,
        )
        is_workday = self._resolve_workday()
        day_capacity = self._day_capacities()
        weeks = build_weeks(
            today,
            occ,
            promised_by_week=promised,
            held_by_week=held,
            knob=knob,
            week_count=self._week_count,
            is_workday=is_workday,
            day_capacity=day_capacity,
        )
        return build_quote(
            _total_length_m(raw),
            weeks,
            today=today,
            knob=knob,
            buffer=buffer,
            is_workday=is_workday,
            occupancy=occ,
            day_capacity=day_capacity,
        )

    def _moment(self) -> datetime:
        if self._now is not None:
            return self._now
        if self._today is not None:
            return datetime.combine(self._today, time(12, 0, 0))
        return datetime.now()

    def _load_kp(self, kp_id: int) -> dict:
        if self._kp_loader is not None:
            raw = self._kp_loader(kp_id)
        else:
            raw = KpArchiveRepository(self.db_path).get_by_id(kp_id)
        if not raw:
            raise PromiseNotFoundError(f"КП №{kp_id} не найдено")
        return raw

    def _day_capacities(self) -> Mapping[date | str, int]:
        """Переопределения ёмкости дня. Не ``days_info``: тот обрывается на последнем плане."""
        if self._capacity_loader is not None:
            return self._capacity_loader()
        return DayCapacityRepository(db_path=self.db_path).list_overrides()

    def _occupancy(self) -> Mapping[date | str, int]:
        if self._occupancy_loader is None:
            return load_plan_occupancy(db_path=self.db_path)
        try:
            occupancy = self._occupancy_loader()
        except OccupancyUnavailableError:
            raise
        except Exception as exc:
            logger.exception("promise quote: occupancy loader failed")
            raise OccupancyUnavailableError(_OCCUPANCY_UNAVAILABLE) from exc
        if occupancy is None or not isinstance(occupancy, Mapping):
            raise OccupancyUnavailableError(_OCCUPANCY_UNAVAILABLE)
        return occupancy

    def _planned_for_week(self, week_start: date) -> int:
        occupancy = self._occupancy()
        is_workday = self._resolve_workday()
        today = self._today or self._moment().date()
        tomorrow = today + timedelta(days=1)
        sunday = week_start + timedelta(days=6)
        range_start = week_start if sunday < tomorrow else max(tomorrow, week_start)
        planned = 0
        day = range_start
        while day <= sunday:
            if is_workday(day):
                planned += _occupied_lookup(occupancy, day)
            day += timedelta(days=1)
        return planned

    def _customer_name(self, occupant_kp_id: int) -> str:
        try:
            raw = self._load_kp(occupant_kp_id)
        except PromiseNotFoundError:
            return ""
        name = raw.get("customer_name")
        if name is None:
            return ""
        text = str(name).strip()
        return text

    def _resolve_workday(self) -> WorkdayFn:
        if self._is_workday is not None:
            return self._is_workday
        return workday_predicate(load_holidays(), load_extra_workdays())
