"""Canonical orchestrator for production plan build/save flows (A10 / WP3).

Единая точка входа для web/bot адаптеров: validate → load → optimize → persist
через ``core.production.planning``. Распределение дорожек — в
``PlanDistributionService`` / ``app.planning.plan_*``; persist — ``PlanRepository`` CRUD;
только legacy-фасад для frozen bot paths.
"""
from __future__ import annotations

import logging
from datetime import date, datetime, timedelta
from typing import Any, Literal

from app.core.settings import get_settings
from app.planning.plan_storage import create_plan_id
from app.repositories.plan_repository import PlanRepository
from app.services.plan_distribution_service import (
    PlanDistributionService,
    PlanLoadAdapter,
    PlanPersistAdapter,
)
from app.services.production_capacity_service import ProductionCapacityService
from app.services.promise_service import PromiseService
from core import plan_tail
from core.production.tail_append import free_slots
from core.production_capacity import TRACKS_PER_DAY_DEFAULT
from core.production.dto import (
    LoadConfig,
    LoadResult,
    OptimizeConfig,
    OptimizeResult,
    PersistConfig,
    PlanBuildInput,
)
from core.production.errors import PlanBuildError
from core.plate_order_context import PlateOrderContext
from core.production.planning import load, optimize, persist
from core.rest_matching_service import RestMatchingService

logger = logging.getLogger(__name__)


def _inclusive_dates(start: date | None, end: date | None) -> list[date]:
    if start is None or end is None or end < start:
        return []
    return [start + timedelta(days=offset) for offset in range((end - start).days + 1)]


# Показанный снимок между ответом и подтверждением. Это не поле запроса и не токен.
_APPEND_SNAPSHOTS: dict[str, dict[str, Any]] = {}

FilterMethod = Literal["all", "kp"]
# Пол окна, когда дату запуска ещё не спросили. Если until позже — окно до неё.
_TAIL_READ_FLOOR_DAYS = 62


def _wholly_closed_dates(plans: list[dict[str, Any]]) -> set[str]:
    """Дата закрыта целиком: она есть у плана и у каждого такого плана день завершён."""
    present: dict[str, bool] = {}
    for plan in plans:
        for day_key, day_data in (plan.get("days") or {}).items():
            if not isinstance(day_data, dict):
                continue
            key = str(day_key)
            closed = bool(day_data.get("completed"))
            present[key] = closed if key not in present else present[key] and closed
    return {key for key, closed in present.items() if closed}


class ProductionPlanBuildError(RuntimeError):
    """Доменная ошибка сборки плана (валидное но нестроящееся состояние)."""


def _map_plan_build_error(exc: PlanBuildError) -> ProductionPlanBuildError:
    return ProductionPlanBuildError(str(exc))


class ProductionPlanningService:
    """Orchestrator: собирает вход, вызывает core-pipeline, делегирует persist в repository."""

    def __init__(
        self,
        *,
        plita_db_path: str | None = None,
        pb_db_path: str | None = None,
        plan_repository: PlanRepository | None = None,
    ) -> None:
        settings = get_settings()
        self.plita_db_path = str(plita_db_path or settings.plita_db_path)
        self.pb_db_path = str(pb_db_path or settings.pb_db_path)
        self.plan_repository = plan_repository or PlanRepository(
            db_path=self.plita_db_path
        )
        self.plan_distribution = PlanDistributionService()

    def find_matching_rests(
        self,
        *,
        length_m: float,
        width_mm: int,
        qty_needed: int,
        db_path: str | None = None,
    ) -> list[dict[str, Any]]:
        """Подбор остатков со склада для планирования."""
        return RestMatchingService.find_matching_rests(
            length_m=length_m,
            width_mm=width_mm,
            qty_needed=qty_needed,
            db_path=db_path or self.plita_db_path,
        )

    def run_planning_pipeline(
        self,
        *,
        plan_input: PlanBuildInput | None = None,
        load_result: LoadResult | None = None,
        layout_reinforcement_order: str = "asc",
        plate_order_ctx: PlateOrderContext | None = None,
    ) -> tuple[LoadResult, OptimizeResult]:
        """validate+load → optimize через core; без persist (bot preview / build_plan)."""
        if load_result is None:
            if plan_input is None:
                raise ValueError("Нужен plan_input или load_result.")
            try:
                load_result = load(
                    plan_input,
                    config=LoadConfig(
                        plita_db_path=self.plita_db_path,
                        pb_db_path=self.pb_db_path,
                    ),
                    plan_load=PlanLoadAdapter(self.plan_repository),
                )
            except PlanBuildError as exc:
                raise _map_plan_build_error(exc) from exc

        opt_raw = self._run_optimization_and_split(
            orders_2d=load_result.orders_2d,
            layout_reinforcement_order=layout_reinforcement_order,
            plate_order_ctx=plate_order_ctx,
        )
        if isinstance(opt_raw, tuple):
            all_tracks_list, optimization_result = opt_raw
            opt_result = OptimizeResult(
                all_tracks_list=all_tracks_list,
                optimization_result=optimization_result,
            )
        else:
            opt_result = opt_raw

        return load_result, opt_result

    def build_plan_structure(
        self,
        load_result: LoadResult,
        opt_result: OptimizeResult,
        *,
        start_date: str,
        tracks_count: int,
        layout_reinforcement_order: str = "asc",
    ) -> dict[str, Any]:
        """Собирает структуру плана без commit/persist (bot preview / parity)."""
        if not opt_result.all_tracks_list:
            raise ProductionPlanBuildError("Оптимизация не дала результата.")

        global_occupancy = self.plan_repository.get_global_occupancy()
        plan, stats = self.plan_distribution.build_plan_from_tracks(
            self.plan_repository,
            plan_id=None,
            new_tracks_list=opt_result.all_tracks_list,
            start_date=start_date,
            tracks_per_day=tracks_count,
            plate_lookup_exact=load_result.plate_lookup_exact,
            plate_lookup_by_length=load_result.plate_lookup_by_length,
            orders_2d=load_result.orders_2d,
            optimization_result=opt_result.optimization_result,
            auto_save=False,
            global_occupancy=global_occupancy,
        )
        plan["layout_reinforcement_order"] = layout_reinforcement_order
        return {"plan": plan, "stats": stats}

    def build_plan(
        self,
        *,
        start_date: str,
        tracks_count: int,
        filter_method: FilterMethod,
        selected_kp_ids: list[int] | None = None,
        selected_plate_ids: dict[int, list[int]] | None = None,
        selected_plate_qty: dict[int, dict[int, int]] | None = None,
        active_plan_id: str | None = None,
        plan_name: str | None = None,
        fill_targets: list[dict[str, Any]] | None = None,
        layout_reinforcement_order: str = "asc",
        plate_order_ctx: PlateOrderContext | None = None,
        before_commit: Any | None = None,
        expected_version: int | None = None,
    ) -> dict[str, Any]:
        """Собирает план по заданным фильтрам через core-pipeline."""
        plan_input = PlanBuildInput(
            start_date=start_date,
            tracks_count=tracks_count,
            filter_method=filter_method,
            selected_kp_ids=tuple(selected_kp_ids or ()),
            selected_plate_ids=selected_plate_ids,
            selected_plate_qty=selected_plate_qty,
            layout_reinforcement_order=layout_reinforcement_order,  # type: ignore[arg-type]
        )

        try:
            load_result, opt_result = self.run_planning_pipeline(
                plan_input=plan_input,
                layout_reinforcement_order=layout_reinforcement_order,
                plate_order_ctx=plate_order_ctx,
            )

            day_capacity_pairs: tuple[tuple[str, int], ...] | None = None
            if fill_targets:
                from app.services.production_capacity_service import (
                    ProductionCapacityService,
                )

                capacity_svc = ProductionCapacityService(db_path=self.plita_db_path)
                capacity_map = capacity_svc.get_capacity_map(
                    [str(t["date"]) for t in fill_targets]
                )
                day_capacity_pairs = tuple(
                    (day.isoformat(), int(max_tracks))
                    for day, max_tracks in sorted(capacity_map.items())
                )

            persist_port = PlanPersistAdapter(
                self.plan_repository,
                self.plan_distribution,
            )
            persist_result = persist(
                load_result,
                opt_result,
                PersistConfig(
                    plita_db_path=self.plita_db_path,
                    start_date=start_date,
                    tracks_count=tracks_count,
                    layout_reinforcement_order=layout_reinforcement_order,  # type: ignore[arg-type]
                    active_plan_id=active_plan_id,
                    plan_name=plan_name,
                    fill_targets=tuple(fill_targets or ()),
                    max_tracks_per_day=int(TRACKS_PER_DAY_DEFAULT),
                    day_capacity=day_capacity_pairs,
                    expected_version=expected_version,
                ),
                persist_port,
                ensure_unique_plan_id=create_plan_id,
                settle_fn=PromiseService(
                    db_path=self.plita_db_path
                ).settle_plan_commit,
                before_commit=before_commit,
            )
        except PlanBuildError as exc:
            raise _map_plan_build_error(exc) from exc

        self._reconcile_after_persist()
        self._mark_saved_plan_late(persist_result.plan)
        return {
            "plan": persist_result.plan,
            "stats": persist_result.stats,
            "summary": persist_result.summary,
        }

    def _reconcile_after_persist(self) -> None:
        """Полный пересчёт после уже сохранённого плана."""
        try:
            PromiseService(db_path=self.plita_db_path).reconcile(None, "build_plan")
        except Exception:
            logger.exception("promise reconcile after build_plan failed")

    def _mark_saved_plan_late(self, plan: dict[str, Any]) -> None:
        """Надпись по последнему дню плит в уже сохранённом документе."""
        try:
            PromiseService(db_path=self.plita_db_path).apply_saved_plan_lateness(plan)
        except Exception:
            logger.exception("promise plan_late after build_plan failed")

    def read_tail_without_layout(
        self,
        *,
        since: date | None = None,
        until: date | None = None,
    ) -> dict[str, Any]:
        """План, версия, день хвоста и свободные слоты. Оптимизатор и запись не вызываются.

        Окно дотягивается до ``until`` (дата запуска). Без плана слоты — только
        на спрошенный отрезок ``since``…``until``.
        """
        plans = self.plan_repository.list_all_plans()
        chosen = plan_tail.resolve(plans)
        if chosen is None:
            dates = _inclusive_dates(since, until) if since is not None and until is not None else []
            return {
                "plan_id": None,
                "version": None,
                "tail_day": None,
                "free_slots": self._free_slots_on(dates, plans) if dates else {},
            }
        plan_id = str(chosen.plan_id)
        record = self.plan_repository.get(plan_id)
        version = int(record["version"]) if record is not None else None
        tail_raw = chosen.date
        tail_day = (
            tail_raw if isinstance(tail_raw, date) else date.fromisoformat(str(tail_raw))
        )
        end = tail_day + timedelta(days=_TAIL_READ_FLOOR_DAYS - 1)
        if until is not None and until > end:
            end = until
        return {
            "plan_id": plan_id,
            "version": version,
            "tail_day": tail_day,
            "free_slots": self._free_slots_on(_inclusive_dates(tail_day, end), plans),
        }

    def _free_slots_on(self, dates: list[date], plans: list[dict[str, Any]]) -> dict[str, int]:
        del plans  # слоты считают все дорожки, не флаг completed плана
        occupancy = self.plan_repository.get_global_occupancy()
        capacity_map = ProductionCapacityService(
            db_path=self.plan_repository.db_path
        ).get_capacity_map(dates)
        slots: dict[str, int] = {}
        for day in dates:
            iso = day.isoformat()
            slots[iso] = free_slots(
                day,
                capacity=int(capacity_map[day]),
                occupied=int(occupancy.get(iso, 0)),
                completed=False,
            )
        return slots

    def _run_optimization_and_split(
        self,
        *,
        orders_2d: list[dict[str, Any]],
        layout_reinforcement_order: str = "asc",
        plate_order_ctx: PlateOrderContext | None = None,
    ):
        """Делегирует в core.optimize; оставлен для подмены в тестах."""
        from core.production.dto import LoadResult, OptimizeConfig

        load_result = LoadResult(
            kp_list=[],
            selected_plates=[],
            orders_2d=orders_2d,
            plate_lookup_exact={},
            plate_lookup_by_length={},
        )
        return optimize(
            load_result,
            config=OptimizeConfig(
                pb_db_path=self.pb_db_path,
                layout_reinforcement_order=layout_reinforcement_order,  # type: ignore[arg-type]
                track_top_up_from_following=get_settings().track_top_up_from_following,
            ),
            plate_order_ctx=plate_order_ctx,
        )

    def start_plan(
        self,
        *,
        fill_targets: list[dict[str, Any]] | None = None,
        tail_top_up: bool | None = None,
        confirm: dict[str, Any] | None = None,
        orders_2d: list[dict[str, Any]] | None = None,
        layout_reinforcement_order: str = "asc",
        filter_method: FilterMethod = "all",
        selected_kp_ids: list[int] | None = None,
        selected_plate_ids: dict[int, list[int]] | None = None,
        selected_plate_qty: dict[int, dict[int, int]] | None = None,
    ) -> dict[str, Any]:
        """Первый план тем же превью, что допись. Оптимизатор сюда не копируется.

        Если план с дорожками уже нашёлся, допись идёт в него. Пустой документ
        без дорожек переиспользуется. ``tail_top_up`` на пустом плане — false,
        чтобы полная укладка записалась сразу.
        """
        plan_id, version, top_up = self._plan_for_start(tail_top_up)
        result = self.append_to_plan(
            plan_id=plan_id,
            expected_version=version,
            fill_targets=fill_targets,
            tail_top_up=top_up,
            confirm=confirm,
            orders_2d=orders_2d,
            layout_reinforcement_order=layout_reinforcement_order,
            filter_method=filter_method,
            selected_kp_ids=selected_kp_ids,
            selected_plate_ids=selected_plate_ids,
            selected_plate_qty=selected_plate_qty,
        )
        if result.get("status") == "written":
            saved = (result.get("stats") or {}).get("version")
            if saved is not None:
                version = int(saved)
        result["plan_id"] = plan_id
        result["version"] = version
        return result

    def _plan_for_start(
        self, tail_top_up: bool | None
    ) -> tuple[str, int, bool | None]:
        from app.planning.plan_distribution import AppendWriteError

        plans = self.plan_repository.list_all_plans()
        chosen = plan_tail.resolve(plans)
        if chosen is not None:
            plan_id = str(chosen.plan_id)
            record = self.plan_repository.get(plan_id)
            if record is None:
                raise AppendWriteError("План не найден")
            return plan_id, int(record["version"]), tail_top_up
        return (*self._reuse_or_create_empty(plans), False)

    def _reuse_or_create_empty(self, plans: list[dict[str, Any]]) -> tuple[str, int]:
        empty = _latest_plan_without_tracks(plans)
        if empty is not None:
            plan_id = str(empty["id"])
            record = self.plan_repository.get(plan_id)
            if record is not None:
                return plan_id, int(record["version"])
        record = self.plan_repository.create(
            {
                "id": create_plan_id(),
                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "days": {},
            }
        )
        return str(record["payload"]["id"]), int(record["version"])

    def append_to_plan(
        self,
        *,
        plan_id: str,
        expected_version: int | None,
        fill_targets: list[dict[str, Any]] | None = None,
        tail_top_up: bool | None = None,
        confirm: dict[str, Any] | None = None,
        orders_2d: list[dict[str, Any]] | None = None,
        layout_reinforcement_order: str = "asc",
        filter_method: FilterMethod = "all",
        selected_kp_ids: list[int] | None = None,
        selected_plate_ids: dict[int, list[int]] | None = None,
        selected_plate_qty: dict[int, dict[int, int]] | None = None,
    ) -> dict[str, Any]:
        """Вопрос про хвост, одно превью, запись ровно этого снимка.

        Поля токена нет. ``plan_late`` здесь не ставится.
        """
        from app.planning.plan_distribution import AppendWriteError
        from app.repositories.plan_errors import PlanVersionConflict
        from core.production.tail_append import TailSlotError, require_fill_not_before

        if expected_version is None:
            raise AppendWriteError("expected_version обязателен")
        if not fill_targets:
            raise AppendWriteError("fill_targets обязателен")

        record = self.plan_repository.get(plan_id)
        if record is None:
            raise AppendWriteError("План не найден")
        plan = record["payload"]
        version = int(record["version"])
        chosen = plan_tail.resolve(self.plan_repository.list_all_plans())
        scan = plan_tail.find_tail(plan)
        # Пустой документ resolve не видит. Это не чужой план и не пропавший хвост.
        open_plan_missing = chosen is None and _plan_has_tracks(plan)
        wrong_plan = chosen is not None and str(chosen.plan_id) != str(plan_id)
        if confirm is None and (
            version != int(expected_version) or open_plan_missing or wrong_plan
        ):
            raise PlanVersionConflict(plan_id, int(expected_version))
        if confirm is None and scan.tail is not None and tail_top_up is None:
            return self._tail_answer(plan, scan.tail)

        if orders_2d is None:
            orders_2d = self._load_append_orders(
                fill_targets=fill_targets,
                filter_method=filter_method,
                selected_kp_ids=selected_kp_ids,
                selected_plate_ids=selected_plate_ids,
                selected_plate_qty=selected_plate_qty,
                layout_reinforcement_order=layout_reinforcement_order,
            )
        if not orders_2d:
            raise AppendWriteError("Нет плит.")
        try:
            require_fill_not_before(
                [str(item.get("date") or "") for item in fill_targets],
                last_day=_last_plan_day(plan),
            )
        except TailSlotError as exc:
            raise AppendWriteError(str(exc)) from exc
        self._reject_closed_fill_days(fill_targets)

        if confirm is not None:
            stored = _APPEND_SNAPSHOTS.get(str(plan_id))
            if stored is not None and self._preview_still_holds(
                stored,
                plan,
                version=version,
                expected_version=int(expected_version),
                confirm=confirm,
            ):
                written = self._write_snapshot(plan_id, int(expected_version), stored)
                _APPEND_SNAPSHOTS.pop(str(plan_id), None)
                return written
            _APPEND_SNAPSHOTS.pop(str(plan_id), None)
            preview = self._make_preview(
                plan,
                orders_2d=orders_2d,
                fill_targets=fill_targets,
                tail_top_up=tail_top_up,
                scan=scan,
                layout_reinforcement_order=layout_reinforcement_order,
            )
            _APPEND_SNAPSHOTS[str(plan_id)] = preview
            return self._preview_response(preview, status="needs_confirm")

        preview = self._make_preview(
            plan,
            orders_2d=orders_2d,
            fill_targets=fill_targets,
            tail_top_up=tail_top_up,
            scan=scan,
            layout_reinforcement_order=layout_reinforcement_order,
        )
        if _preview_needs_confirm(preview, tail_top_up):
            _APPEND_SNAPSHOTS[str(plan_id)] = preview
            return self._preview_response(preview, status="needs_confirm")
        return self._write_snapshot(plan_id, int(expected_version), preview)

    def _append_new_tracks(
        self,
        orders_2d: list[dict[str, Any]],
        layout_reinforcement_order: str = "asc",
    ) -> list[dict[str, Any]]:
        raw = self._run_optimization_and_split(
            orders_2d=orders_2d,
            layout_reinforcement_order=layout_reinforcement_order,
        )
        if isinstance(raw, tuple):
            return list(raw[0] or [])
        return list(getattr(raw, "all_tracks_list", []) or [])

    def _load_append_orders(
        self,
        *,
        fill_targets: list[dict[str, Any]],
        filter_method: FilterMethod,
        selected_kp_ids: list[int] | None,
        selected_plate_ids: dict[int, list[int]] | None,
        selected_plate_qty: dict[int, dict[int, int]] | None,
        layout_reinforcement_order: str,
    ) -> list[dict[str, Any]]:
        plan_input = PlanBuildInput(
            start_date=str(fill_targets[0].get("date") or ""),
            tracks_count=sum(int(item.get("tracks") or 0) for item in fill_targets),
            filter_method=filter_method,
            selected_kp_ids=tuple(selected_kp_ids or ()),
            selected_plate_ids=selected_plate_ids,
            selected_plate_qty=selected_plate_qty,
            layout_reinforcement_order=layout_reinforcement_order,  # type: ignore[arg-type]
        )
        try:
            loaded = load(
                plan_input,
                config=LoadConfig(
                    plita_db_path=self.plita_db_path,
                    pb_db_path=self.pb_db_path,
                ),
                plan_load=PlanLoadAdapter(self.plan_repository),
            )
        except PlanBuildError as exc:
            raise _map_plan_build_error(exc) from exc
        self._append_lookups = (
            loaded.plate_lookup_exact,
            loaded.plate_lookup_by_length,
        )
        return list(loaded.orders_2d)

    def _tail_answer(self, plan: dict[str, Any], tail: dict[str, Any]) -> dict[str, Any]:
        day = (plan.get("days") or {}).get(tail["date"]) or {}
        tracks = day.get("tracks") or []
        index = int(tail["index"])
        plates = 0
        if 0 <= index < len(tracks):
            plates = _physical_count(tracks[index].get("items"))
        return {
            "status": "needs_tail_answer",
            "tail": {
                "date": tail["date"],
                "track_index": index,
                "length_m": tail["length_m"],
                "gap_m": tail["gap_m"],
                "plates_count": plates,
            },
            "top_up": None,
            "top_up_skipped_reason": None,
            "new_tracks": None,
            "free_slots": None,
            "not_fit": None,
            "plan": None,
            "stats": None,
            "summary": None,
        }

    def _make_preview(
        self,
        plan: dict[str, Any],
        *,
        orders_2d: list[dict[str, Any]],
        fill_targets: list[dict[str, Any]],
        tail_top_up: bool | None,
        scan,
        layout_reinforcement_order: str,
    ) -> dict[str, Any]:
        import copy

        from core.production.tail_append import apply_saved_tail

        tracks = [
            copy.deepcopy(track)
            for track in self._append_new_tracks(orders_2d, layout_reinforcement_order)
            if isinstance(track, dict)
        ]
        moved = 0
        moved_m = 0.0
        skipped = None
        tail_after = None
        added_items: list[dict[str, Any]] = []
        tail = scan.tail
        if tail is not None and tail_top_up is True:
            day = (plan.get("days") or {}).get(tail["date"]) or {}
            current = (day.get("tracks") or [])[int(tail["index"])]
            original = len(current.get("items") or [])
            tail_copy = copy.deepcopy(current)
            result = apply_saved_tail(tail_copy, tracks, top_up_from_following=False)
            moved = int(result.moved_plates)
            moved_m = float(result.moved_m)
            skipped = result.top_up_skipped_reason
            tracks = [track for track in result.new_tracks if isinstance(track, dict)]
            added_items = [
                item
                for item in (tail_copy.get("items") or [])[original:]
                if isinstance(item, dict)
            ]
            tail_after = _items_length(tail_copy.get("items"))
        elif scan.slot_label:
            skipped = (
                f"На месте хвоста появилась дорожка {scan.slot_label}, "
                "допись в неё не делается."
            )

        free = self._free_slots_for(fill_targets)
        placed, leftover = _place_tracks(tracks, fill_targets, free)
        not_fit_plates = sum(_physical_count(track.get("items")) for track in leftover)
        lookups = getattr(self, "_append_lookups", ({}, {}))
        shown_tail = None
        if tail is not None:
            shown_tail = {
                "date": tail["date"],
                "track_index": int(tail["index"]),
                "length_m": tail["length_m"],
                "gap_m": tail["gap_m"],
                "plates_count": _physical_count(
                    ((plan.get("days") or {}).get(tail["date"]) or {})
                    .get("tracks", [{}])[int(tail["index"])]
                    .get("items")
                ),
            }
        return {
            "tail": (
                {
                    "date": tail["date"],
                    "track_index": int(tail["index"]),
                    "items": added_items,
                }
                if tail is not None and added_items
                else None
            ),
            "shown_tail": shown_tail,
            "tail_date": None if tail is None else tail["date"],
            "tail_index": None if tail is None else int(tail["index"]),
            "tail_length": None if tail is None else float(tail["length_m"]),
            "new_tracks_by_day": placed,
            "orders_2d": orders_2d,
            "plate_lookup_exact": lookups[0],
            "plate_lookup_by_length": lookups[1],
            "free_slots": free,
            "moved_plates": moved,
            "moved_m": moved_m,
            "tail_length_after_m": tail_after,
            "not_fit_plates": not_fit_plates,
            "not_fit_tracks": len(leftover),
            "not_fit_by_kp": _plates_by_kp(leftover),
            "top_up_skipped_reason": skipped,
        }

    def _preview_still_holds(
        self,
        snapshot: dict[str, Any],
        plan: dict[str, Any],
        *,
        version: int,
        expected_version: int,
        confirm: dict[str, Any],
    ) -> bool:
        if version != expected_version:
            return False
        if int(confirm.get("moved_plates") or 0) != int(snapshot["moved_plates"]):
            return False
        if int(confirm.get("not_fit_plates") or 0) != int(snapshot["not_fit_plates"]):
            return False
        if snapshot.get("tail_date") is not None:
            day = (plan.get("days") or {}).get(snapshot["tail_date"])
            tracks = (day or {}).get("tracks") or []
            index = int(snapshot.get("tail_index") or 0)
            if not isinstance(day, dict) or day.get("completed") or index >= len(tracks):
                return False
            current = _items_length(tracks[index].get("items"))
            if abs(current - float(snapshot["tail_length"])) > 0.01:
                return False
        if not self._added_plates_in_production(snapshot):
            return False
        fresh = self._free_slots_for(
            [{"date": day, "tracks": 0} for day in (snapshot.get("free_slots") or {})]
        )
        return fresh == {
            str(day): int(slots) for day, slots in (snapshot.get("free_slots") or {}).items()
        }

    def _added_plates_in_production(self, snapshot: dict[str, Any]) -> bool:
        import sqlite3
        from collections import Counter

        counts: Counter[tuple[int, str]] = Counter()
        for plate in _snapshot_plates(snapshot):
            if plate.get("kp_id") and plate.get("plate_name"):
                counts[(int(plate["kp_id"]), str(plate["plate_name"]))] += 1
        if not counts:
            return True
        conn = sqlite3.connect(self.plita_db_path)
        try:
            for (kp_id, plate_name), qty in counts.items():
                row = conn.execute(
                    """
                    SELECT COALESCE(SUM(qty), 0) FROM kp_plates
                    WHERE kp_id = ? AND plate_name = ? AND status = 'в производстве'
                    """,
                    (kp_id, plate_name),
                ).fetchone()
                if row is None or int(row[0]) < qty:
                    return False
        finally:
            conn.close()
        return True

    def _free_slots_for(self, fill_targets: list[dict[str, Any]]) -> dict[str, int]:
        dates = []
        for item in fill_targets:
            raw = item.get("date")
            if raw:
                dates.append(date.fromisoformat(str(raw)[:10]))
        if not dates:
            return {}
        occupancy = self.plan_repository.get_global_occupancy()
        capacity_map = ProductionCapacityService(db_path=self.plita_db_path).get_capacity_map(
            dates
        )
        slots: dict[str, int] = {}
        for day in dates:
            iso = day.isoformat()
            slots[iso] = free_slots(
                day,
                capacity=int(capacity_map[day]),
                occupied=int(occupancy.get(iso, 0)),
                completed=False,
            )
        return slots

    def _reject_closed_fill_days(self, fill_targets: list[dict[str, Any]]) -> None:
        from app.planning.plan_distribution import AppendWriteError

        closed = _wholly_closed_dates(self.plan_repository.list_all_plans())
        for item in fill_targets:
            if str(item.get("date") or "") in closed:
                raise AppendWriteError("Слоты в закрытый день.")

    def _write_snapshot(
        self,
        plan_id: str,
        expected_version: int,
        snapshot: dict[str, Any],
    ) -> dict[str, Any]:
        from app.planning.plan_distribution import append_preview_to_plan

        saved = append_preview_to_plan(
            repository=self.plan_repository,
            db_path=self.plita_db_path,
            plan_id=plan_id,
            expected_version=expected_version,
            snapshot=snapshot,
            settle_fn=PromiseService(db_path=self.plita_db_path).settle_plan_commit,
        )
        body = self._preview_response(snapshot, status="written")
        body["plan"] = saved["plan"]
        body["stats"] = {"version": saved["version"]}
        return body

    def _preview_response(self, snapshot: dict[str, Any], *, status: str) -> dict[str, Any]:
        not_fit = None
        if int(snapshot.get("not_fit_plates") or 0) > 0:
            not_fit = {
                "plates": int(snapshot["not_fit_plates"]),
                "tracks": int(snapshot.get("not_fit_tracks") or 0),
                "by_kp": snapshot.get("not_fit_by_kp") or [],
            }
        top_up = {
            "moved_plates": int(snapshot.get("moved_plates") or 0),
            "moved_m": float(snapshot.get("moved_m") or 0),
            "tail_length_after_m": snapshot.get("tail_length_after_m"),
        }
        return {
            "status": status,
            "tail": snapshot.get("shown_tail"),
            "top_up": top_up,
            "top_up_skipped_reason": snapshot.get("top_up_skipped_reason"),
            "new_tracks": sum(
                len(tracks) for tracks in (snapshot.get("new_tracks_by_day") or {}).values()
            ),
            "free_slots": snapshot.get("free_slots"),
            "not_fit": not_fit,
            "plan": None,
            "stats": None,
            "summary": None,
        }


def _plan_has_tracks(plan: dict[str, Any]) -> bool:
    for day in (plan.get("days") or {}).values():
        if isinstance(day, dict) and day.get("tracks"):
            return True
    return False


def _latest_plan_without_tracks(plans: list[dict[str, Any]]) -> dict[str, Any] | None:
    empties = [
        plan
        for plan in plans
        if isinstance(plan, dict) and plan.get("id") and not _plan_has_tracks(plan)
    ]
    if not empties:
        return None
    return max(
        empties,
        key=lambda plan: (str(plan.get("created_at") or ""), str(plan.get("id"))),
    )


def _last_plan_day(plan: dict[str, Any]) -> str:
    dates = [
        str(key)
        for key, day in (plan.get("days") or {}).items()
        if isinstance(day, dict) and day.get("tracks")
    ]
    return max(dates) if dates else ""


def _items_length(items) -> float:
    total = 0.0
    for item in items or []:
        if isinstance(item, dict):
            total += float(item.get("length") or 0)
    return total


def _physical_count(items) -> int:
    total = 0
    for item in items or []:
        if not isinstance(item, dict):
            continue
        total += 1
        total += sum(1 for cut in (item.get("secondary_cuts") or []) if isinstance(cut, dict))
    return total


def _place_tracks(
    tracks: list[dict[str, Any]],
    fill_targets: list[dict[str, Any]],
    free: dict[str, int],
) -> tuple[dict[str, list], list[dict[str, Any]]]:
    remaining = list(tracks)
    placed: dict[str, list] = {}
    for target in fill_targets:
        day = str(target.get("date") or "")
        room = min(int(target.get("tracks") or 0), int(free.get(day, 0)))
        take = remaining[:room]
        remaining = remaining[room:]
        if take:
            placed.setdefault(day, []).extend(take)
    return placed, remaining


def _plates_by_kp(tracks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    rows = []
    for track in tracks:
        for item in track.get("items") or []:
            if isinstance(item, dict):
                rows.append(
                    {
                        "kp_id": item.get("kp_id"),
                        "plate_name": item.get("plate_name"),
                        "qty": 1,
                    }
                )
    return rows


def _snapshot_plates(snapshot: dict[str, Any]) -> list[dict[str, Any]]:
    plates: list[dict[str, Any]] = []
    tail = snapshot.get("tail") or {}
    plates.extend(item for item in (tail.get("items") or []) if isinstance(item, dict))
    for tracks in (snapshot.get("new_tracks_by_day") or {}).values():
        for track in tracks:
            for item in track.get("items") or []:
                if isinstance(item, dict):
                    plates.append(item)
                    for cut in item.get("secondary_cuts") or []:
                        if isinstance(cut, dict):
                            plates.append(cut)
    return plates


def _preview_needs_confirm(snapshot: dict[str, Any], tail_top_up: bool | None) -> bool:
    if int(snapshot.get("not_fit_plates") or 0) > 0:
        return True
    return tail_top_up is True and int(snapshot.get("moved_plates") or 0) == 0
