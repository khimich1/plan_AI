import { useMemo } from "react";
import { useQueries } from "@tanstack/react-query";
import { productionApi } from "@/features/production/api/productionApi";
import type {
  DayInfo,
  DayPlateInfo,
  DayTrackDetail,
  DayViewResponse,
} from "@/features/production/types/production";

/** Плита записанной дорожки. Номер счёта пустой не заменяется на kpId. */
export type RecordedPlate = {
  kpId: number;
  meters: number;
  orderNumber: string | null;
};

export type RecordedDayLayers = {
  completed: RecordedPlate[][];
  planned: RecordedPlate[][];
};

export type MonthRecordedTracks = {
  completedTracksByDate: Record<string, RecordedPlate[][]>;
  plannedTracksByDate: Record<string, RecordedPlate[][]>;
};

const ISO_DAY = /^(\d{4})-(\d{2})-(\d{2})$/;

/**
 * Тот же ключ, что `productionKeys.day`.
 * Дровер и сетка делят один ответ `GET /production/days/{date}`.
 */
export const dayViewQueryKey = (date: string) =>
  ["production", "day", date] as const;

/** Дни открытого месяца, где календарь месяца уже показывает занятость. */
export function occupiedDatesOfMonth(
  daysInfo: Record<string, DayInfo>,
  month: Date,
): string[] {
  const year = month.getFullYear();
  const monthNumber = month.getMonth() + 1;
  const dates: string[] = [];
  for (const [iso, info] of Object.entries(daysInfo)) {
    if (!(info.occupied > 0)) continue;
    const match = ISO_DAY.exec(iso);
    if (!match) continue;
    if (Number(match[1]) !== year || Number(match[2]) !== monthNumber) continue;
    dates.push(iso);
  }
  dates.sort();
  return dates;
}

const roundMeters = (value: number): number => Math.round(value * 1000) / 1000;

const metersOfPlate = (plate: DayPlateInfo): { kpId: number; meters: number } | null => {
  const kpId = plate.kp_id;
  if (typeof kpId !== "number" || !Number.isInteger(kpId) || kpId <= 0) return null;
  if (!Number.isFinite(plate.length_m) || plate.length_m < 0) return null;
  if (!Number.isFinite(plate.qty) || plate.qty <= 0) return null;
  return { kpId, meters: plate.length_m * plate.qty };
};

const orderNumberOf = (plate: DayPlateInfo): string | null => {
  const raw = plate.order_number_1c;
  if (typeof raw !== "string") return null;
  const trimmed = raw.trim();
  return trimmed.length > 0 ? trimmed : null;
};

/** КП на дорожке в порядке ответа. Метры одного КП складываются. */
export function platesOfTrack(track: DayTrackDetail): RecordedPlate[] {
  const totals = new Map<number, { meters: number; orderNumber: string | null }>();
  const order: number[] = [];
  for (const plate of track.plates_info ?? []) {
    const row = metersOfPlate(plate);
    if (!row) continue;
    const orderNumber = orderNumberOf(plate);
    const existing = totals.get(row.kpId);
    if (!existing) {
      order.push(row.kpId);
      totals.set(row.kpId, { meters: row.meters, orderNumber });
      continue;
    }
    existing.meters += row.meters;
    if (existing.orderNumber == null) existing.orderNumber = orderNumber;
  }
  return order.map((kpId) => {
    const row = totals.get(kpId);
    return {
      kpId,
      meters: roundMeters(row?.meters ?? 0),
      orderNumber: row?.orderNumber ?? null,
    };
  });
}

/**
 * План с признаком завершения — «выполнено».
 * План без него — «запланировано». Флаг дня календаря месяца сюда не входит.
 */
export function splitRecordedDay(day: DayViewResponse): RecordedDayLayers {
  const completed: RecordedPlate[][] = [];
  const planned: RecordedPlate[][] = [];
  for (const plan of day.plans ?? []) {
    const target = plan.completed === true ? completed : planned;
    for (const track of plan.tracks ?? []) {
      target.push(platesOfTrack(track));
    }
  }
  return { completed, planned };
}

/**
 * Нет ответа дня — дата не попадает в слои.
 * Число occupied само по себе дорожки не создаёт.
 */
export function layersFromDayResponses(
  dates: readonly string[],
  days: readonly (DayViewResponse | undefined)[],
): MonthRecordedTracks {
  const completedTracksByDate: Record<string, RecordedPlate[][]> = {};
  const plannedTracksByDate: Record<string, RecordedPlate[][]> = {};
  dates.forEach((date, index) => {
    const day = days[index];
    if (!day) return;
    const split = splitRecordedDay(day);
    if (split.completed.length > 0) completedTracksByDate[date] = split.completed;
    if (split.planned.length > 0) plannedTracksByDate[date] = split.planned;
  });
  return { completedTracksByDate, plannedTracksByDate };
}

export function useMonthRecordedTracks(
  month: Date,
  daysInfo: Record<string, DayInfo>,
): MonthRecordedTracks {
  const dates = useMemo(
    () => occupiedDatesOfMonth(daysInfo, month),
    [daysInfo, month],
  );
  const results = useQueries({
    queries: dates.map((date) => ({
      queryKey: dayViewQueryKey(date),
      queryFn: () => productionApi.getDayView(date),
      staleTime: 15_000,
      refetchOnWindowFocus: false,
    })),
  });
  return layersFromDayResponses(
    dates,
    results.map((result) => result.data),
  );
}
