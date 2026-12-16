import { useEffect, useMemo, useRef, useState } from "react";
import { useQueryClient } from "@tanstack/react-query";
import { httpClient } from "@/shared/api/httpClient";
import { getErrorMessage } from "@/shared/lib/apiError";
import { isPlanVersionConflict } from "@/shared/lib/planConflict";
import {
  productionKeys,
  useAnalyzeSubstratesMutation,
  useBuildPlanMutation,
  useGlobalCalendarQuery,
  useKpCandidatesQuery,
  usePlansListQuery,
  useTailReadQuery,
  useWorkCalendarQuery,
} from "@/features/production/hooks/useProductionQueries";
import { useSgpFreePlatesQuery } from "@/features/production/hooks/useSgpQueries";
import {
  freeQtyForPlate,
  pickFreeReservations,
} from "@/features/production/lib/sgpFreeMatch";
import {
  getBasketKind,
  type BasketDayKind,
} from "@/features/production/lib/basketDayKind";
import { columnDue, localIso } from "@/features/production/lib/dueColumn";
import {
  applicableStartDay,
  buildLaunchBasket,
  launchCellPreview,
  startDayForRead,
  tailReadRange,
} from "@/features/production/lib/launchBasket";
import { planNameFromDates } from "@/features/production/lib/planNameFromDates";
import {
  allPlatesLengthM,
  estimateFromLengthM,
  estimateKpSelection,
  selectedLengthM,
  type ProductionEstimate,
} from "@/features/production/lib/productionEstimate";
import type {
  AnalyzeSubstratesResponse,
  CapacityOption,
  FillTargetItem,
  FilterMethod,
  KpCandidateItem,
  KpCandidatePlateItem,
  PendingPromiseExclusion,
  PromiseExclusion,
  SgpReservationItem,
  SubstrateRecommendation,
  UrgentPosition,
} from "@/features/production/types/production";
import { formatRu } from "@/features/production/components/create-plan-wizard/utils";

type AppendTail = {
  date: string;
  length_m: number;
  gap_m: number;
  plates_count: number;
};

export type AppendDialog =
  | { status: "needs_tail_answer"; tail: AppendTail }
  | {
      status: "needs_confirm";
      notFitPlates: number;
      movedPlates: number;
      skippedReason: string | null;
    };

type AppendResponse = {
  status: "needs_tail_answer" | "needs_confirm" | "written";
  plan_id?: string | null;
  version?: number | null;
  tail?: AppendTail | null;
  top_up?: { moved_plates: number } | null;
  top_up_skipped_reason?: string | null;
  not_fit?: { plates: number } | null;
};

const shortDue = (iso: string): string => {
  const [, month, day] = iso.split("-");
  return `${day}.${month}`;
};

const isoFromDate = (day: Date): string => {
  const month = String(day.getMonth() + 1).padStart(2, "0");
  const date = String(day.getDate()).padStart(2, "0");
  return `${day.getFullYear()}-${month}-${date}`;
};

const daysStrictlyBetween = (start: string, end: string): string[] => {
  const cursor = new Date(`${start}T00:00:00`);
  const limit = new Date(`${end}T00:00:00`);
  cursor.setDate(cursor.getDate() + 1);
  const out: string[] = [];
  while (cursor < limit) {
    out.push(isoFromDate(cursor));
    cursor.setDate(cursor.getDate() + 1);
  }
  return out;
};

const isWorkingIso = (
  iso: string,
  holidays: ReadonlySet<string>,
  extraWorkdays: ReadonlySet<string>,
): boolean => {
  const [year, month, day] = iso.split("-").map(Number);
  const weekday = new Date(year, month - 1, day).getDay();
  if (holidays.has(iso)) return false;
  if ((weekday === 0 || weekday === 6) && !extraWorkdays.has(iso)) return false;
  return true;
};

const FREE_GAP_WARNING =
  "Между хвостом и днём старта есть свободные дни. Этот запуск их не заливает.";
const LATE_START_WARNING =
  "День старта позже самой ранней даты отмеченных КП. В корзину входит только выбранный день.";

export type UseCreatePlanWizardStateOptions = {
  onCreated?: () => void;
  fillRequest?: FillTargetItem[] | null;
  onFillRequestConsumed?: () => void;
  onCancelFill?: () => void;
  /** День старта этого запуска. Пусто — начало хвост. */
  startDay?: string | null;
  /**
   * Ёмкость, которую клетка показывает мастеру.
   * Ключ есть — это переопределение. Нет ключа — не закрытый день.
   */
  dayCapacity?: Readonly<Record<string, number>>;
};

export const useCreatePlanWizardState = ({
  onCreated,
  fillRequest,
  onFillRequestConsumed,
  onCancelFill,
  startDay = null,
  dayCapacity,
}: UseCreatePlanWizardStateOptions) => {
  const queryClient = useQueryClient();
  const [filterMethod, setFilterMethod] = useState<FilterMethod>("all");
  const [selectedPlatesByKp, setSelectedPlatesByKp] = useState<
    Record<number, number[]>
  >({});
  const [selectedPlateQtyByKp, setSelectedPlateQtyByKp] = useState<
    Record<number, Record<number, number>>
  >({});
  const [expandedKpIds, setExpandedKpIds] = useState<Set<number>>(new Set());
  const [planName, setPlanName] = useState<string>("");
  const [fillTargets, setFillTargets] = useState<FillTargetItem[] | null>(null);
  const [basketKind, setBasketKind] = useState<BasketDayKind | null>(null);
  const [sgpReservations, setSgpReservations] = useState<SgpReservationItem[]>([]);
  const [pendingClose, setPendingClose] = useState<{
    kp: KpCandidateItem;
    plate: KpCandidatePlateItem;
    freeQty: number;
    closeQty: number;
  } | null>(null);
  const [analyzeResult, setAnalyzeResult] =
    useState<AnalyzeSubstratesResponse | null>(null);
  const [analyzedSignature, setAnalyzedSignature] = useState<string | null>(null);
  const [exclusionByKp, setExclusionByKp] = useState<
    Record<number, PromiseExclusion>
  >({});
  const [pendingExclusion, setPendingExclusion] =
    useState<PendingPromiseExclusion | null>(null);
  const [appendDialog, setAppendDialog] = useState<AppendDialog | null>(null);
  const [appendPending, setAppendPending] = useState(false);
  const [appendError, setAppendError] = useState<string | null>(null);
  const tailTopUp = useRef<boolean | null>(null);
  const startedPlan = useRef<{ planId: string; version: number } | null>(null);

  const calendarQuery = useGlobalCalendarQuery();
  const workCalendarQuery = useWorkCalendarQuery();
  const plansQuery = usePlansListQuery();
  const candidatesQuery = useKpCandidatesQuery(true);
  const freePlatesQuery = useSgpFreePlatesQuery(true);
  const buildMutation = useBuildPlanMutation();
  const analyzeMutation = useAnalyzeSubstratesMutation();

  const daysInfo = calendarQuery.data?.days_info ?? {};
  const readRange = useMemo(() => {
    if (fillTargets !== null && fillTargets.length > 0) return undefined;
    const items = candidatesQuery.data?.items ?? [];
    const byId = new Map(items.map((kp) => [kp.kp_id, kp]));
    let launchDate: string | null = null;
    for (const [kpIdStr, plateIds] of Object.entries(selectedPlatesByKp)) {
      if (plateIds.length === 0) continue;
      const kp = byId.get(Number(kpIdStr));
      if (!kp) continue;
      const due = columnDue(kp).iso;
      if (!due) continue;
      if (launchDate === null || due < launchDate) launchDate = due;
    }
    const holidays = workCalendarQuery.data?.extra_holidays ?? [];
    const extraWorkdays = workCalendarQuery.data?.extra_workdays ?? [];
    return tailReadRange(
      localIso(new Date()),
      launchDate,
      Object.keys(daysInfo),
      holidays,
      extraWorkdays,
      startDayForRead(startDay, launchDate, holidays, extraWorkdays, dayCapacity),
    );
  }, [
    fillTargets,
    candidatesQuery.data,
    selectedPlatesByKp,
    daysInfo,
    workCalendarQuery.data,
    startDay,
    dayCapacity,
  ]);
  const tailReadQuery = useTailReadQuery(readRange);

  useEffect(() => {
    if (fillRequest && fillRequest.length > 0) {
      setFillTargets(fillRequest);
      setPlanName(planNameFromDates(fillRequest.map((t) => t.date)));
      onFillRequestConsumed?.();
    }
  }, [fillRequest, onFillRequestConsumed]);

  useEffect(() => {
    if (fillTargets && fillTargets.length > 0) {
      setBasketKind(getBasketKind(fillTargets, daysInfo));
    }
  }, [fillTargets, daysInfo]);

  /** Выбор плиты по id+kp+qty без полного KpCandidateItem (срочные / подложки). */
  const setPlateSelectionById = (
    kpId: number,
    plateId: number,
    qty: number,
    selected: boolean,
  ) => {
    setSelectedPlatesByKp((prev) => {
      const next = { ...prev };
      const current = next[kpId] ?? [];
      if (selected) {
        if (!current.includes(plateId)) {
          next[kpId] = [...current, plateId];
        }
      } else {
        const filtered = current.filter((id) => id !== plateId);
        if (filtered.length === 0) {
          delete next[kpId];
        } else {
          next[kpId] = filtered;
        }
      }
      return next;
    });
    setSelectedPlateQtyByKp((prev) => {
      const next = { ...prev };
      if (selected) {
        next[kpId] = { ...(next[kpId] ?? {}), [plateId]: qty };
      } else {
        const per = { ...(next[kpId] ?? {}) };
        delete per[plateId];
        if (Object.keys(per).length === 0) {
          delete next[kpId];
        } else {
          next[kpId] = per;
        }
      }
      return next;
    });
  };

  const {
    mutate: analyzeSubstrates,
    reset: resetAnalyze,
    isPending: analyzePending,
    isError: analyzeIsError,
    error: analyzeError,
  } = analyzeMutation;

  const markedForAnalyze = () => {
    const items = candidatesQuery.data?.items ?? [];
    const byId = new Map(items.map((kp) => [kp.kp_id, kp]));
    const marked = Object.entries(selectedPlatesByKp)
      .map(([kpId, plateIds]) => ({
        kp_id: Number(kpId),
        plate_ids: [...plateIds].sort((left, right) => left - right),
      }))
      .filter((row) => row.plate_ids.length > 0)
      .sort((left, right) => left.kp_id - right.kp_id);
    let launchDate: string | null = null;
    for (const row of marked) {
      const kp = byId.get(row.kp_id);
      if (!kp) continue;
      const iso = columnDue(kp).iso;
      if (!iso) continue;
      if (launchDate === null || iso < launchDate) launchDate = iso;
    }
    const signature = `${launchDate ?? ""}|${marked
      .map((row) => `${row.kp_id}:${row.plate_ids.join(",")}`)
      .join(";")}`;
    return { marked, launchDate, signature };
  };

  /** Кнопка «Найти подложки». Само при смене выбора не стартует. */
  const runAnalyzeSubstrates = () => {
    const { marked, launchDate, signature } = markedForAnalyze();
    analyzeSubstrates(
      { marked_kps: marked, launch_date: launchDate },
      {
        onSuccess: (data) => {
          setAnalyzeResult(data);
          setAnalyzedSignature(signature);
        },
      },
    );
  };

  const substratesStale =
    analyzedSignature !== null && analyzedSignature !== markedForAnalyze().signature;

  const substrateOrphanWarning = (analyzeResult?.substrate_recommendations ?? []).some(
    (rec) => {
      const substrateMarked = (selectedPlatesByKp[rec.kp_id] ?? []).includes(rec.plate_id);
      const primaryMarked = (selectedPlatesByKp[rec.under_kp_id] ?? []).includes(
        rec.under_plate_id,
      );
      return substrateMarked && !primaryMarked;
    },
  );

  const toggleUrgentPosition = (pos: UrgentPosition) => {
    const selected = (selectedPlatesByKp[pos.kp_id] ?? []).includes(pos.plate_id);
    setFilterMethod("kp");
    setPlateSelectionById(pos.kp_id, pos.plate_id, pos.qty_remaining, !selected);
  };

  /**
   * Применяет выбранный option из capacity_deficit к fill_targets.
   * Не вызывает PUT /day-capacity — только bump fill или добавление дня.
   */
  const applyCapacityOption = (option: CapacityOption) => {
    if (!fillTargets || option.add_tracks <= 0) return;
    const { date, add_tracks: addTracks } = option;

    setFillTargets((prev) => {
      if (!prev) return prev;
      const hasDate = prev.some((t) => t.date === date);
      if (!hasDate) {
        return [...prev, { date, tracks: addTracks }].sort((a, b) =>
          a.date.localeCompare(b.date),
        );
      }
      return prev.map((t) =>
        t.date === date ? { ...t, tracks: t.tracks + addTracks } : t,
      );
    });
  };

  const toggleSubstrateRecommendation = (rec: SubstrateRecommendation) => {
    const selected = (selectedPlatesByKp[rec.kp_id] ?? []).includes(rec.plate_id);
    setFilterMethod("kp");
    setPlateSelectionById(
      rec.kp_id,
      rec.plate_id,
      rec.qty_recommended,
      !selected,
    );
  };

  const defaultQtyMap = (kp: KpCandidateItem, plateIds: number[]) => {
    const map: Record<number, number> = {};
    for (const plate of kp.plates) {
      if (plateIds.includes(plate.id)) {
        map[plate.id] = plate.qty;
      }
    }
    return map;
  };

  const addWholeKps = (kps: KpCandidateItem[]) => {
    if (kps.length === 0) return;
    setFilterMethod("kp");
    setSelectedPlatesByKp((prev) => {
      const next = { ...prev };
      for (const kp of kps) {
        const ids = kp.plates.map((plate) => plate.id);
        next[kp.kp_id] = [...new Set([...(next[kp.kp_id] ?? []), ...ids])];
      }
      return next;
    });
    setSelectedPlateQtyByKp((prev) => {
      const next = { ...prev };
      for (const kp of kps) {
        const ids = kp.plates.map((plate) => plate.id);
        next[kp.kp_id] = { ...(next[kp.kp_id] ?? {}), ...defaultQtyMap(kp, ids) };
      }
      return next;
    });
  };

  const markAllUntil = (boundaryIso: string | null) => {
    const items = candidatesQuery.data?.items ?? [];
    let boundary = boundaryIso?.trim() || null;
    if (boundaryIso === null) {
      let latest: string | null = null;
      for (const kp of items) {
        if ((selectedPlatesByKp[kp.kp_id] ?? []).length === 0) continue;
        const iso = columnDue(kp).iso;
        if (!iso) continue;
        if (latest === null || iso > latest) latest = iso;
      }
      boundary = latest;
    }
    if (!boundary) return;
    addWholeKps(
      items.filter((kp) => {
        const iso = columnDue(kp).iso;
        return iso !== null && iso <= boundary;
      }),
    );
  };

  const exclusions = useMemo(
    () => Object.values(exclusionByKp),
    [exclusionByKp],
  );

  const deselectKp = (kpId: number) => {
    setSelectedPlatesByKp((prev) => {
      const next = { ...prev };
      delete next[kpId];
      return next;
    });
    setSelectedPlateQtyByKp((qty) => {
      const next = { ...qty };
      delete next[kpId];
      return next;
    });
  };

  const deselectPlate = (kpId: number, plateId: number) => {
    setSelectedPlatesByKp((prev) => {
      const next = { ...prev };
      const current = next[kpId] ?? [];
      const filtered = current.filter((id) => id !== plateId);
      if (filtered.length === 0) {
        delete next[kpId];
      } else {
        next[kpId] = filtered;
      }
      return next;
    });
    setSelectedPlateQtyByKp((qty) => {
      const perKp = { ...(qty[kpId] ?? {}) };
      delete perKp[plateId];
      if (Object.keys(perKp).length === 0) {
        const next = { ...qty };
        delete next[kpId];
        return next;
      }
      return { ...qty, [kpId]: perKp };
    });
  };

  const toggleKp = (kp: KpCandidateItem) => {
    setFilterMethod("kp");
    const selected = (selectedPlatesByKp[kp.kp_id] ?? []).length > 0;
    if (selected && kp.promise && !exclusionByKp[kp.kp_id]) {
      setPendingExclusion({
        kpId: kp.kp_id,
        weekStart: kp.promise.week_start,
        kind: "whole",
      });
      return;
    }
    if (!selected && exclusionByKp[kp.kp_id]) {
      setExclusionByKp((prev) => {
        const next = { ...prev };
        delete next[kp.kp_id];
        return next;
      });
    }
    setSelectedPlatesByKp((prev) => {
      const next = { ...prev };
      if (kp.kp_id in next) {
        delete next[kp.kp_id];
        setSelectedPlateQtyByKp((q) => {
          const qn = { ...q };
          delete qn[kp.kp_id];
          return qn;
        });
      } else {
        const ids = kp.plates.map((p) => p.id);
        next[kp.kp_id] = ids;
        setSelectedPlateQtyByKp((q) => ({
          ...q,
          [kp.kp_id]: defaultQtyMap(kp, ids),
        }));
      }
      return next;
    });
  };

  const togglePlate = (kp: KpCandidateItem, plateId: number) => {
    setFilterMethod("kp");
    const currentIds = selectedPlatesByKp[kp.kp_id];
    const isRemoving = currentIds !== undefined && currentIds.includes(plateId);
    if (isRemoving && kp.promise && !exclusionByKp[kp.kp_id]) {
      setPendingExclusion({
        kpId: kp.kp_id,
        weekStart: kp.promise.week_start,
        kind: "partial",
        plateId,
      });
      return;
    }
    const plate = kp.plates.find((p) => p.id === plateId);
    setSelectedPlatesByKp((prev) => {
      const next = { ...prev };
      const current = next[kp.kp_id];
      if (current === undefined) {
        next[kp.kp_id] = [plateId];
        if (plate) {
          setSelectedPlateQtyByKp((q) => ({
            ...q,
            [kp.kp_id]: { ...(q[kp.kp_id] ?? {}), [plateId]: plate.qty },
          }));
        }
      } else if (current.includes(plateId)) {
        const filtered = current.filter((id) => id !== plateId);
        if (filtered.length === 0) {
          delete next[kp.kp_id];
          setSelectedPlateQtyByKp((q) => {
            const qn = { ...q };
            delete qn[kp.kp_id];
            return qn;
          });
        } else {
          next[kp.kp_id] = filtered;
          setSelectedPlateQtyByKp((q) => {
            const perKp = { ...(q[kp.kp_id] ?? {}) };
            delete perKp[plateId];
            return { ...q, [kp.kp_id]: perKp };
          });
        }
      } else {
        next[kp.kp_id] = [...current, plateId];
        if (plate) {
          setSelectedPlateQtyByKp((q) => ({
            ...q,
            [kp.kp_id]: { ...(q[kp.kp_id] ?? {}), [plateId]: plate.qty },
          }));
        }
      }
      return next;
    });
  };

  const setPlateQty = (kp: KpCandidateItem, plateId: number, rawQty: number) => {
    const plate = kp.plates.find((p) => p.id === plateId);
    if (!plate) {
      return;
    }
    const clamped = Math.max(1, Math.min(plate.qty, Math.round(rawQty) || 1));
    setSelectedPlateQtyByKp((prev) => ({
      ...prev,
      [kp.kp_id]: {
        ...(prev[kp.kp_id] ?? {}),
        [plateId]: clamped,
      },
    }));
  };

  const toggleExpand = (kpId: number) => {
    setExpandedKpIds((prev) => {
      const next = new Set(prev);
      if (next.has(kpId)) {
        next.delete(kpId);
      } else {
        next.add(kpId);
      }
      return next;
    });
  };

  const isFillMode = fillTargets !== null && fillTargets.length > 0;

  const tracksPerDay =
    isFillMode && fillTargets
      ? Math.max(...fillTargets.map((t) => t.tracks))
      : 1;
  const tracksPerDaySource = "календарь" as const;

  const selectionEstimate = useMemo((): ProductionEstimate | null => {
    const items = candidatesQuery.data?.items;
    if (!items?.length) {
      return null;
    }
    if (filterMethod === "all") {
      const length = items.reduce((sum, kp) => sum + allPlatesLengthM(kp), 0);
      if (length <= 0) {
        return null;
      }
      return estimateFromLengthM(length, tracksPerDay);
    }
    let totalLength = 0;
    for (const kp of items) {
      const ids = selectedPlatesByKp[kp.kp_id];
      if (!ids?.length) {
        continue;
      }
      totalLength += selectedLengthM(
        kp,
        ids,
        selectedPlateQtyByKp[kp.kp_id] ?? {},
      );
    }
    if (totalLength <= 0) {
      return null;
    }
    return estimateFromLengthM(totalLength, tracksPerDay);
  }, [
    candidatesQuery.data,
    filterMethod,
    selectedPlatesByKp,
    selectedPlateQtyByKp,
    tracksPerDay,
  ]);

  const estimateByKpId = useMemo(() => {
    const map = new Map<number, ProductionEstimate | null>();
    const items = candidatesQuery.data?.items;
    if (!items) {
      return map;
    }
    for (const kp of items) {
      const ids = selectedPlatesByKp[kp.kp_id] ?? [];
      map.set(
        kp.kp_id,
        estimateKpSelection(
          kp,
          ids,
          selectedPlateQtyByKp[kp.kp_id] ?? {},
          tracksPerDay,
        ),
      );
    }
    return map;
  }, [
    candidatesQuery.data,
    selectedPlatesByKp,
    selectedPlateQtyByKp,
    tracksPerDay,
  ]);

  const hasAnyPlateSelected =
    filterMethod === "all" ||
    Object.values(selectedPlatesByKp).some((ids) => ids.length > 0) ||
    sgpReservations.length > 0;
  const canSubmit =
    isFillMode &&
    hasAnyPlateSelected &&
    !buildMutation.isPending &&
    !buildMutation.isSuccess &&
    pendingExclusion === null;

  const fillTotalTracks = fillTargets
    ? fillTargets.reduce((acc, t) => acc + t.tracks, 0)
    : 0;
  const fillSubtitle = fillTargets
    ? `${fillTotalTracks} дор. на ${fillTargets.length} ` +
      `${fillTargets.length === 1 ? "день" : "днях"}: ` +
      fillTargets.map((t) => `${formatRu(t.date)} (${t.tracks})`).join(", ") +
      ". Лишние плиты остаются «в производстве»."
    : undefined;

  const freeItems = freePlatesQuery.data?.items ?? [];

  const freeQtyByPlateKey = useMemo(() => {
    const map = new Map<string, number>();
    const candidates = candidatesQuery.data?.items ?? [];
    for (const kp of candidates) {
      for (const plate of kp.plates) {
        const key = `${kp.kp_id}:${plate.id}`;
        map.set(key, freeQtyForPlate(plate, freeItems));
      }
    }
    return map;
  }, [candidatesQuery.data, freeItems]);

  const resetSelection = () => {
    setSelectedPlatesByKp({});
    setSelectedPlateQtyByKp({});
    setExpandedKpIds(new Set());
    setPlanName("");
    setFillTargets(null);
    setBasketKind(null);
    setSgpReservations([]);
    setPendingClose(null);
    setAnalyzeResult(null);
    setFilterMethod("all");
    setExclusionByKp({});
    setPendingExclusion(null);
    resetAnalyze();
  };

  const confirmExclusion = (reason: string) => {
    const trimmed = reason.trim();
    if (!pendingExclusion || !trimmed) {
      return;
    }
    const pending = pendingExclusion;
    setExclusionByKp((prev) => ({
      ...prev,
      [pending.kpId]: {
        kp_id: pending.kpId,
        week_start: pending.weekStart,
        reason: trimmed,
      },
    }));
    setPendingExclusion(null);
    if (pending.kind === "whole") {
      deselectKp(pending.kpId);
      return;
    }
    if (pending.plateId != null) {
      deselectPlate(pending.kpId, pending.plateId);
    }
  };

  const cancelExclusion = () => setPendingExclusion(null);

  const proposeCloseFromSgp = (kp: KpCandidateItem, plate: KpCandidatePlateItem) => {
    const freeQty = freeQtyByPlateKey.get(`${kp.kp_id}:${plate.id}`) ?? 0;
    const selectedQty =
      selectedPlateQtyByKp[kp.kp_id]?.[plate.id] ?? plate.qty;
    const closeQty = Math.min(freeQty, selectedQty, plate.qty);
    if (closeQty <= 0) return;
    setPendingClose({ kp, plate, freeQty, closeQty });
  };

  const confirmCloseFromSgp = () => {
    if (!pendingClose) return;
    const { kp, plate, closeQty } = pendingClose;
    const picks = pickFreeReservations(plate, freeItems, closeQty);
    if (picks.length === 0) {
      setPendingClose(null);
      return;
    }
    const reservedQty = picks.reduce((s, p) => s + p.qty, 0);
    setSgpReservations((prev) => [
      ...prev,
      ...picks.map((p) => ({
        sgp_id: p.sgp_id,
        target_kp_id: kp.kp_id,
        qty: p.qty,
      })),
    ]);
    // If manual KP selection is active, reduce selected production qty.
    if (filterMethod === "kp") {
      setSelectedPlateQtyByKp((q) => {
        const current = q[kp.kp_id]?.[plate.id] ?? plate.qty;
        const nextQty = Math.max(0, current - reservedQty);
        const kpMap = { ...(q[kp.kp_id] ?? {}) };
        if (nextQty > 0) {
          kpMap[plate.id] = nextQty;
        } else {
          delete kpMap[plate.id];
        }
        return { ...q, [kp.kp_id]: kpMap };
      });
      setSelectedPlatesByKp((prev) => {
        const current = prev[kp.kp_id] ?? [];
        const nextQty =
          (selectedPlateQtyByKp[kp.kp_id]?.[plate.id] ?? plate.qty) - reservedQty;
        let nextIds = current.includes(plate.id)
          ? [...current]
          : [...current, plate.id];
        if (nextQty <= 0) {
          nextIds = nextIds.filter((id) => id !== plate.id);
        }
        return { ...prev, [kp.kp_id]: nextIds };
      });
    }
    setPendingClose(null);
  };

  const cancelCloseFromSgp = () => setPendingClose(null);

  const handleSubmit = (order: "asc" | "desc" = "asc") => {
    if (!fillTargets || fillTargets.length === 0) return;
    if (pendingExclusion) return;

    const selectedKpIds = Array.from(
      new Set([
        ...Object.entries(selectedPlatesByKp)
          .filter(([, ids]) => ids.length > 0)
          .map(([kpId]) => Number(kpId)),
        ...sgpReservations.map((r) => r.target_kp_id),
      ]),
    );

    let partialPlateIds: Record<number, number[]> | undefined;
    if (filterMethod === "kp" && candidatesQuery.data) {
      const candidatesByKp = new Map(
        candidatesQuery.data.items.map((kp) => [kp.kp_id, kp]),
      );
      const partial: Record<number, number[]> = {};
      for (const [kpIdStr, plateIds] of Object.entries(selectedPlatesByKp)) {
        const kpId = Number(kpIdStr);
        const kp = candidatesByKp.get(kpId);
        if (!kp || plateIds.length === 0) {
          continue;
        }
        if (plateIds.length < kp.plates.length) {
          partial[kpId] = plateIds;
        }
      }
      if (Object.keys(partial).length > 0) {
        partialPlateIds = partial;
      }
    }

    let selectedPlateQty: Record<number, Record<number, number>> | undefined;
    if (filterMethod === "kp" && candidatesQuery.data) {
      const candidatesByKp = new Map(
        candidatesQuery.data.items.map((kp) => [kp.kp_id, kp]),
      );
      const qtyPayload: Record<number, Record<number, number>> = {};
      for (const [kpIdStr, plateIds] of Object.entries(selectedPlatesByKp)) {
        if (plateIds.length === 0) {
          continue;
        }
        const kpId = Number(kpIdStr);
        const kp = candidatesByKp.get(kpId);
        if (!kp) {
          continue;
        }
        const perPlate: Record<number, number> = {};
        for (const plateId of plateIds) {
          const plate = kp.plates.find((p) => p.id === plateId);
          if (!plate) {
            continue;
          }
          perPlate[plateId] =
            selectedPlateQtyByKp[kpId]?.[plateId] ?? plate.qty;
        }
        if (Object.keys(perPlate).length > 0) {
          qtyPayload[kpId] = perPlate;
        }
      }
      if (Object.keys(qtyPayload).length > 0) {
        selectedPlateQty = qtyPayload;
      }
    }

    const autoName = planNameFromDates(fillTargets.map((t) => t.date));
    const fillStart = fillTargets[0].date;
    const fillTracks = Math.max(...fillTargets.map((t) => t.tracks));

    const activePlanId = plansQuery.data?.active_plan_id ?? undefined;
    const activePlanVersion =
      activePlanId &&
      plansQuery.data?.plans.find((plan) => plan.id === activePlanId)?.version;

    buildMutation.mutate(
      {
        start_date: fillStart,
        tracks_count: fillTracks,
        filter_method: filterMethod,
        selected_kp_ids: filterMethod === "kp" ? selectedKpIds : undefined,
        selected_plate_ids: partialPlateIds,
        selected_plate_qty: selectedPlateQty,
        active_plan_id: activePlanId,
        expected_version:
          typeof activePlanVersion === "number" ? activePlanVersion : undefined,
        plan_name: autoName,
        fill_targets: fillTargets,
        layout_reinforcement_order: order,
        sgp_reservations:
          sgpReservations.length > 0 ? sgpReservations : undefined,
        exclusions:
          filterMethod === "kp" && exclusions.length > 0
            ? exclusions
            : undefined,
      },
      {
        onSuccess: () => {
          resetSelection();
          onCreated?.();
        },
      },
    );
  };

  const handleCancelFill = () => {
    resetSelection();
    onCancelFill?.();
  };

  const launchBasket = useMemo(() => {
    const items = candidatesQuery.data?.items ?? [];
    const byId = new Map(items.map((kp) => [kp.kp_id, kp]));
    let launchDate: string | null = null;
    for (const [kpIdStr, plateIds] of Object.entries(selectedPlatesByKp)) {
      if (plateIds.length === 0) continue;
      const kp = byId.get(Number(kpIdStr));
      if (!kp) continue;
      const due = columnDue(kp).iso;
      if (!due) continue;
      if (launchDate === null || due < launchDate) launchDate = due;
    }
    const metersFor = (due: string | null): number => {
      let total = 0;
      for (const [kpIdStr, plateIds] of Object.entries(selectedPlatesByKp)) {
        const kp = byId.get(Number(kpIdStr));
        if (!kp || plateIds.length === 0) continue;
        const iso = columnDue(kp).iso;
        if (due === null ? Boolean(iso) : iso !== due) continue;
        for (const plateId of plateIds) {
          const plate = kp.plates.find((item) => item.id === plateId);
          if (!plate) continue;
          const qty = selectedPlateQtyByKp[kp.kp_id]?.[plateId] ?? plate.qty;
          total += plate.length_m * qty;
        }
      }
      return total;
    };
    return buildLaunchBasket({
      tailDay: tailReadQuery.data?.tail_day ?? null,
      launchDate,
      startDay,
      freeSlots: tailReadQuery.data?.free_slots ?? {},
      openDays: Object.keys(daysInfo),
      holidays: workCalendarQuery.data?.extra_holidays ?? [],
      extraWorkdays: workCalendarQuery.data?.extra_workdays ?? [],
      earlyMeters: launchDate ? metersFor(launchDate) : 0,
      undatedMeters: metersFor(null),
      dayCapacity,
      today: localIso(new Date()),
    });
  }, [
    candidatesQuery.data,
    selectedPlatesByKp,
    selectedPlateQtyByKp,
    tailReadQuery.data,
    workCalendarQuery.data,
    daysInfo,
    startDay,
    dayCapacity,
  ]);

  const hasMarkedPlates = Object.values(selectedPlatesByKp).some((ids) => ids.length > 0);
  const launchPreview = useMemo(
    () => (isFillMode || !hasMarkedPlates ? {} : launchCellPreview(launchBasket)),
    [isFillMode, hasMarkedPlates, launchBasket],
  );
  const launchDates = useMemo(() => {
    if (isFillMode || !hasMarkedPlates) return [];
    return launchBasket.fillTargets.map((target) => target.date).slice().sort();
  }, [isFillMode, hasMarkedPlates, launchBasket]);

  const launchHold = useMemo(() => {
    const items = candidatesQuery.data?.items ?? [];
    const byId = new Map(items.map((kp) => [kp.kp_id, kp]));
    const marked: KpCandidateItem[] = [];
    let launchDate: string | null = null;
    for (const [kpIdStr, plateIds] of Object.entries(selectedPlatesByKp)) {
      if (plateIds.length === 0) continue;
      const kp = byId.get(Number(kpIdStr));
      if (!kp) continue;
      marked.push(kp);
      const due = columnDue(kp).iso;
      if (due && (launchDate === null || due < launchDate)) launchDate = due;
    }
    const tailDay = tailReadQuery.data?.tail_day ?? null;
    const holidays = new Set(workCalendarQuery.data?.extra_holidays ?? []);
    const extraWorkdays = new Set(workCalendarQuery.data?.extra_workdays ?? []);
    const appliedStart = applicableStartDay({
      startDay,
      tailDay,
      launchDate,
      today: localIso(new Date()),
      holidays,
      extraWorkdays,
      dayCapacity,
    });
    if (launchDate && tailDay && launchDate < tailDay && !appliedStart) {
      return "Календарь позже срока";
    }
    if (marked.length > 0 && marked.every((kp) => !columnDue(kp).iso) && !tailDay) {
      return "У отмеченных нет срока";
    }
    return null;
  }, [
    candidatesQuery.data,
    selectedPlatesByKp,
    tailReadQuery.data,
    workCalendarQuery.data,
    dayCapacity,
    startDay,
  ]);

  const launchSelection = useMemo(() => {
    const items = candidatesQuery.data?.items ?? [];
    const byId = new Map(items.map((kp) => [kp.kp_id, kp]));
    const marked: KpCandidateItem[] = [];
    for (const [kpIdStr, plateIds] of Object.entries(selectedPlatesByKp)) {
      if (plateIds.length === 0) continue;
      const kp = byId.get(Number(kpIdStr));
      if (kp) marked.push(kp);
    }
    let launchDate: string | null = null;
    let latest: string | null = null;
    const laterLabels: string[] = [];
    const undatedLines: string[] = [];
    for (const kp of marked) {
      const due = columnDue(kp);
      if (!due.iso) {
        undatedLines.push(`КП №${kp.kp_id}, срок не задан`);
        continue;
      }
      if (launchDate === null || due.iso < launchDate) launchDate = due.iso;
      if (latest === null || due.iso > latest) latest = due.iso;
    }
    for (const kp of marked) {
      const due = columnDue(kp);
      if (due.iso && launchDate && due.iso > launchDate) laterLabels.push(due.label);
    }
    const warnings: string[] = [];
    if (latest) {
      for (const kp of items) {
        if ((selectedPlatesByKp[kp.kp_id] ?? []).length > 0) continue;
        const due = columnDue(kp);
        if (!due.iso || due.iso >= latest) continue;
        warnings.push(
          `Не отмечено КП №${kp.kp_id}, срок ${shortDue(due.iso)}. Запустить без него?`,
        );
      }
    }
    warnings.push(...undatedLines);
    const thisRun = marked.filter((kp) => {
      const iso = columnDue(kp).iso;
      return iso === null || iso === launchDate;
    });
    return {
      laterMarkedLabel: laterLabels.join(", "),
      launchWarnings: warnings,
      thisRun,
      launchDate,
    };
  }, [candidatesQuery.data, selectedPlatesByKp]);

  const launchWarnings = useMemo(() => {
    const warnings = [...launchSelection.launchWarnings];
    const tailDay = tailReadQuery.data?.tail_day ?? null;
    const freeSlots = tailReadQuery.data?.free_slots ?? {};
    const holidays = new Set(workCalendarQuery.data?.extra_holidays ?? []);
    const extraWorkdays = new Set(workCalendarQuery.data?.extra_workdays ?? []);
    const applied = applicableStartDay({
      startDay,
      tailDay,
      launchDate: launchSelection.launchDate,
      today: localIso(new Date()),
      holidays,
      extraWorkdays,
      dayCapacity,
    });
    if (applied && tailDay && applied > tailDay) {
      const freeBetween = daysStrictlyBetween(tailDay, applied).some((iso) => {
        if (!Object.prototype.hasOwnProperty.call(freeSlots, iso)) return false;
        const slots = freeSlots[iso];
        return Number.isFinite(slots) && slots > 0 && isWorkingIso(iso, holidays, extraWorkdays);
      });
      if (freeBetween) warnings.push(FREE_GAP_WARNING);
    }
    if (applied && launchSelection.launchDate && applied > launchSelection.launchDate) {
      warnings.push(LATE_START_WARNING);
    }
    return warnings;
  }, [
    launchSelection,
    tailReadQuery.data,
    workCalendarQuery.data,
    dayCapacity,
    startDay,
  ]);

  const canLaunch =
    !isFillMode &&
    launchBasket.starts &&
    launchBasket.fillTargets.length > 0 &&
    launchSelection.thisRun.length > 0 &&
    pendingExclusion === null &&
    !appendPending;

  const postAppend = async (
    topUp: boolean | null,
    confirm: { not_fit_plates: number; moved_plates: number } | null,
  ) => {
    if (isFillMode) return;
    const readPlanId = tailReadQuery.data?.plan_id;
    const readVersion = tailReadQuery.data?.version;
    const readHasPlan = Boolean(readPlanId) && typeof readVersion === "number";
    const remembered = startedPlan.current;
    const planId = readHasPlan ? readPlanId : remembered?.planId;
    const version = readHasPlan ? readVersion : remembered?.version;
    const starting = !planId || typeof version !== "number";
    if (!launchBasket.starts || launchBasket.fillTargets.length === 0) return;
    if (launchSelection.thisRun.length === 0) return;

    const tailTopUpBody = starting && topUp == null ? false : topUp;
    if (starting) tailTopUp.current = tailTopUpBody;

    const body: Record<string, unknown> = {
      filter_method: "kp",
      selected_kp_ids: launchSelection.thisRun.map((kp) => kp.kp_id),
      layout_reinforcement_order: "desc",
      fill_targets: launchBasket.fillTargets,
      tail_top_up: tailTopUpBody,
    };
    if (!starting) body.expected_version = version;
    const partial: Record<number, number[]> = {};
    const qtyPayload: Record<number, Record<number, number>> = {};
    for (const kp of launchSelection.thisRun) {
      const plateIds = selectedPlatesByKp[kp.kp_id] ?? [];
      if (plateIds.length === 0) continue;
      if (plateIds.length < kp.plates.length) partial[kp.kp_id] = plateIds;
      const perPlate: Record<number, number> = {};
      for (const plateId of plateIds) {
        const plate = kp.plates.find((item) => item.id === plateId);
        if (!plate) continue;
        perPlate[plateId] = selectedPlateQtyByKp[kp.kp_id]?.[plateId] ?? plate.qty;
      }
      if (Object.keys(perPlate).length > 0) qtyPayload[kp.kp_id] = perPlate;
    }
    if (Object.keys(partial).length > 0) body.selected_plate_ids = partial;
    if (Object.keys(qtyPayload).length > 0) body.selected_plate_qty = qtyPayload;
    if (confirm) body.confirm = confirm;

    setAppendError(null);
    setAppendPending(true);
    try {
      const url = starting
        ? "/api/v1/production/plans/start"
        : `/api/v1/production/plans/${encodeURIComponent(planId ?? "")}/append`;
      const response = await httpClient.post<AppendResponse>(
        url,
        JSON.stringify(body),
        { "Content-Type": "application/json" },
      );
      if (response.plan_id && typeof response.version === "number") {
        startedPlan.current = { planId: response.plan_id, version: response.version };
      }
      if (response.status !== "written") void tailReadQuery.refetch();
      if (response.status === "needs_tail_answer") {
        setAppendDialog({
          status: "needs_tail_answer",
          tail: response.tail ?? {
            date: "",
            length_m: 0,
            gap_m: 0,
            plates_count: 0,
          },
        });
        return;
      }
      if (response.status === "needs_confirm") {
        setAppendDialog({
          status: "needs_confirm",
          notFitPlates: response.not_fit?.plates ?? 0,
          movedPlates: response.top_up?.moved_plates ?? 0,
          skippedReason: response.top_up_skipped_reason ?? null,
        });
        return;
      }
      if (response.status === "written") {
        // Календарь на экране читает react-query и сам не узнает о записи плана.
        void queryClient.invalidateQueries({ queryKey: productionKeys.all });
      }
      setAppendDialog(null);
      startedPlan.current = null;
      resetSelection();
      onCreated?.();
    } catch (error) {
      if (isPlanVersionConflict(error)) {
        startedPlan.current = null;
        setAppendDialog(null);
        void tailReadQuery.refetch();
      } else {
        setAppendError(getErrorMessage(error));
      }
    } finally {
      setAppendPending(false);
    }
  };

  const launch = () => {
    tailTopUp.current = launchBasket.tailTopUp;
    return postAppend(launchBasket.tailTopUp, null);
  };

  const answerTail = (topUp: boolean) => {
    tailTopUp.current = topUp;
    return postAppend(topUp, null);
  };

  const confirmAppend = () => {
    if (appendDialog?.status !== "needs_confirm") return;
    return postAppend(tailTopUp.current, {
      not_fit_plates: appendDialog.notFitPlates,
      moved_plates: appendDialog.movedPlates,
    });
  };

  const cardTitle =
    basketKind === "empty" ? "Начать планирование" : "Дозаполнение дней";
  const cardSubtitle = fillSubtitle;

  const buildErrorMessage =
    buildMutation.isError && !isPlanVersionConflict(buildMutation.error)
      ? getErrorMessage(buildMutation.error)
      : null;

  const analyzeErrorMessage = analyzeIsError
    ? getErrorMessage(analyzeError)
    : null;

  /** HTTP-ошибка analyze или error_message из analysis_meta (status=error). */
  const substrateErrorMessage =
    analyzeErrorMessage ??
    (analyzeResult?.analysis_meta.optimization_status === "error"
      ? analyzeResult.analysis_meta.error_message ||
        "Ошибка анализа подложек"
      : null);

  return {
    filterMethod,
    setFilterMethod,
    planName,
    selectedPlatesByKp,
    selectedPlateQtyByKp,
    expandedKpIds,
    isFillMode,
    canSubmit,
    selectionEstimate,
    estimateByKpId,
    tracksPerDay,
    tracksPerDaySource,
    candidatesQuery,
    buildMutation,
    buildErrorMessage,
    cardTitle,
    cardSubtitle,
    basketKind,
    freeQtyByPlateKey,
    sgpReservations,
    pendingClose,
    proposeCloseFromSgp,
    confirmCloseFromSgp,
    cancelCloseFromSgp,
    toggleKp,
    togglePlate,
    markAllUntil,
    setPlateQty,
    toggleExpand,
    handleSubmit,
    handleCancelFill,
    fillTargets,
    launchFillTargets: launchBasket.fillTargets,
    launchFits: launchBasket.fits,
    launchStarts: launchBasket.starts,
    launchPreview,
    launchDates,
    launchHold,
    appendError,
    laterMarkedLabel: launchSelection.laterMarkedLabel,
    launchWarnings,
    canLaunch,
    appendPending,
    appendDialog,
    launch,
    answerTail,
    confirmAppend,
    analyzeResult,
    analyzePending,
    analyzeErrorMessage,
    substrateErrorMessage,
    substratesStale,
    substrateOrphanWarning,
    runAnalyzeSubstrates,
    toggleUrgentPosition,
    toggleSubstrateRecommendation,
    setPlateSelectionById,
    applyCapacityOption,
    pendingExclusion,
    exclusions,
    confirmExclusion,
    cancelExclusion,
  };
};
