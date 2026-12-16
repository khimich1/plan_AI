import type { FillTargetItem } from "@/features/production/types/production";

const TRACK_LENGTH_M = 101;
const SLOT_CAP = 5;

export type LaunchBasketInput = {
  /** День хвоста из чтения. Нет календаря — null. */
  tailDay: string | null;
  /** Самая ранняя отмеченная дата колонки. Нет ни одной — null. */
  launchDate: string | null;
  /**
   * Отметка дня старта. Нет отметки — начало хвост.
   * Раньше хвоста, выходной и ёмкость 0 не применяются.
   */
  startDay?: string | null;
  /**
   * Свободные слоты чтения: ёмкость минус занятость.
   * Дня нет в ответе — слот не выдумывается.
   * 0 не входит. Выше 5 режется до 5.
   */
  freeSlots: Readonly<Record<string, number>>;
  /** Уже открытые дни. Без даты колонки новые дни не добавляются. */
  openDays: readonly string[];
  holidays: readonly string[];
  extraWorkdays: readonly string[];
  /** Метры КП ранней даты. КП без срока и поздние даты сюда не входят. */
  earlyMeters: number;
  /** Метры КП без срока. Конец корзины и «хватает» не двигают. */
  undatedMeters?: number;
  /**
   * Явная ёмкость дня. Ключ со значением 0 — день закрыт, отметка не ставится.
   * Нет ключа — это не ёмкость 0. Занятость отсюда не читается.
   */
  dayCapacity?: Readonly<Record<string, number>>;
  /** Опора «следующего рабочего дня», когда календаря нет. */
  today: string;
};

export type LaunchBasket = {
  fillTargets: FillTargetItem[];
  fits: boolean;
  starts: boolean;
  /**
   * null — отметки нет или старт в день хвоста, сервер сам спросит про добор.
   * false — старт позже хвоста, добор прежнего хвоста вне корзины не пишется.
   */
  tailTopUp: boolean | null;
  /** Один ceil((ранние метры + метры без срока) / 101). Ноль метров — 0. */
  previewTracks: number;
};

const parseIso = (iso: string): Date => {
  const [year, month, day] = iso.split("-").map(Number);
  return new Date(year, month - 1, day);
};

const formatIso = (day: Date): string => {
  const month = String(day.getMonth() + 1).padStart(2, "0");
  const date = String(day.getDate()).padStart(2, "0");
  return `${day.getFullYear()}-${month}-${date}`;
};

const addDays = (iso: string, amount: number): string => {
  const next = parseIso(iso);
  next.setDate(next.getDate() + amount);
  return formatIso(next);
};

const isWeekend = (iso: string): boolean => {
  const day = parseIso(iso).getDay();
  return day === 0 || day === 6;
};

const isWorkingDay = (
  iso: string,
  holidays: ReadonlySet<string>,
  extraWorkdays: ReadonlySet<string>,
): boolean => {
  if (holidays.has(iso)) return false;
  if (isWeekend(iso) && !extraWorkdays.has(iso)) return false;
  return true;
};

const datesFromThrough = (start: string, end: string): string[] => {
  if (start > end) return [];
  const out: string[] = [];
  let cursor = start;
  while (cursor <= end) {
    out.push(cursor);
    cursor = addDays(cursor, 1);
  }
  return out;
};

const nextWorkingDay = (
  today: string,
  holidays: ReadonlySet<string>,
  extraWorkdays: ReadonlySet<string>,
): string => {
  let cursor = addDays(today, 1);
  for (let step = 0; step < 14; step += 1) {
    if (isWorkingDay(cursor, holidays, extraWorkdays)) return cursor;
    cursor = addDays(cursor, 1);
  }
  return cursor;
};

const slotsOn = (iso: string, freeSlots: Readonly<Record<string, number>>): number => {
  if (!Object.prototype.hasOwnProperty.call(freeSlots, iso)) return 0;
  const raw = freeSlots[iso];
  if (!Number.isFinite(raw) || raw <= 0) return 0;
  return Math.min(SLOT_CAP, Math.floor(raw));
};

const isClosedDay = (
  iso: string,
  dayCapacity: Readonly<Record<string, number>> | undefined,
): boolean => {
  if (!dayCapacity || !Object.prototype.hasOwnProperty.call(dayCapacity, iso)) return false;
  const value = dayCapacity[iso];
  return !Number.isFinite(value) || value <= 0;
};

const emptyBasket = (): LaunchBasket => ({
  fillTargets: [],
  fits: false,
  starts: false,
  tailTopUp: null,
  previewTracks: 0,
});

const previewTrackCount = (earlyMeters: number, undatedMeters: number): number => {
  const meters = Math.max(0, earlyMeters) + Math.max(0, undatedMeters);
  if (meters <= 0) return 0;
  return Math.ceil(meters / TRACK_LENGTH_M);
};

/** Отметка, которую корзина применяет. Неприменимая — null, как будто её нет. */
export const applicableStartDay = (input: {
  startDay?: string | null;
  tailDay: string | null;
  launchDate: string | null;
  today: string;
  holidays: ReadonlySet<string>;
  extraWorkdays: ReadonlySet<string>;
  dayCapacity?: Readonly<Record<string, number>>;
}): string | null => {
  const start = input.startDay ?? null;
  if (!start || !input.launchDate) return null;
  if (!isWorkingDay(start, input.holidays, input.extraWorkdays)) return null;
  if (isClosedDay(start, input.dayCapacity)) return null;
  const floor =
    input.tailDay ?? nextWorkingDay(input.today, input.holidays, input.extraWorkdays);
  if (start < floor) return null;
  return start;
};

/**
 * Старт позже ранней даты удлиняет чтение до этого дня.
 * Раньше или в тот же день until не сжимает: промежуток до старта остаётся в ответе.
 */
export const startDayForRead = (
  startDay: string | null,
  launchDate: string | null,
  holidays: readonly string[],
  extraWorkdays: readonly string[],
  dayCapacity?: Readonly<Record<string, number>>,
): string | null => {
  if (!startDay || !launchDate || startDay <= launchDate) return null;
  const holidaySet = new Set(holidays);
  const extraSet = new Set(extraWorkdays);
  if (!isWorkingDay(startDay, holidaySet, extraSet)) return null;
  if (isClosedDay(startDay, dayCapacity)) return null;
  return startDay;
};

type BasketBounds = {
  start: string;
  end: string;
  openOnly: boolean;
};

const boundsOf = (
  input: LaunchBasketInput,
  holidays: ReadonlySet<string>,
  extraWorkdays: ReadonlySet<string>,
  openDays: ReadonlySet<string>,
  applied: string | null,
): BasketBounds | null => {
  if (input.launchDate) {
    if (applied && applied > input.launchDate) {
      return { start: applied, end: applied, openOnly: false };
    }
    const start =
      applied ??
      input.tailDay ??
      nextWorkingDay(input.today, holidays, extraWorkdays);
    if (start > input.launchDate) return null;
    return { start, end: input.launchDate, openOnly: false };
  }
  if (!input.tailDay) return null;
  const openAfterTail = [...openDays].filter((day) => day >= input.tailDay!).sort();
  if (openAfterTail.length === 0) return null;
  return {
    start: input.tailDay,
    end: openAfterTail[openAfterTail.length - 1],
    openOnly: true,
  };
};

const targetsBetween = (
  bounds: BasketBounds,
  holidays: ReadonlySet<string>,
  extraWorkdays: ReadonlySet<string>,
  openDays: ReadonlySet<string>,
  freeSlots: Readonly<Record<string, number>>,
  dayCapacity: Readonly<Record<string, number>> | undefined,
): FillTargetItem[] => {
  const span = bounds.openOnly
    ? [...openDays].filter((day) => day >= bounds.start && day <= bounds.end)
    : datesFromThrough(bounds.start, bounds.end);
  return span
    .filter((day) => isWorkingDay(day, holidays, extraWorkdays) && !isClosedDay(day, dayCapacity))
    .map((day) => ({ date: day, tracks: slotsOn(day, freeSlots) }))
    .filter((item) => item.tracks > 0)
    .sort((left, right) => left.date.localeCompare(right.date));
};

/** Корзина этого запуска и признак «хватает». План не выбирает, чтение не делает. */
export const buildLaunchBasket = (input: LaunchBasketInput): LaunchBasket => {
  const holidays = new Set(input.holidays);
  const extraWorkdays = new Set(input.extraWorkdays);
  const openDays = new Set(input.openDays);
  if (input.tailDay) openDays.add(input.tailDay);
  const applied = applicableStartDay({
    startDay: input.startDay,
    tailDay: input.tailDay,
    launchDate: input.launchDate,
    today: input.today,
    holidays,
    extraWorkdays,
    dayCapacity: input.dayCapacity,
  });
  const bounds = boundsOf(input, holidays, extraWorkdays, openDays, applied);
  if (!bounds) return emptyBasket();

  const fillTargets = targetsBetween(
    bounds,
    holidays,
    extraWorkdays,
    openDays,
    input.freeSlots,
    input.dayCapacity,
  );
  if (fillTargets.length === 0) return emptyBasket();

  const needed = input.earlyMeters <= 0 ? 0 : Math.ceil(input.earlyMeters / TRACK_LENGTH_M);
  const available = fillTargets.reduce((sum, item) => sum + item.tracks, 0);
  const tailTopUp = applied && input.tailDay && applied > input.tailDay ? false : null;
  return {
    fillTargets,
    fits: needed <= available,
    starts: true,
    tailTopUp,
    previewTracks: previewTrackCount(input.earlyMeters, input.undatedMeters ?? 0),
  };
};

export type LaunchCellPreview = {
  volumeTracks: number;
  fits: boolean;
};

/** Один объём запуска по свободным слотам корзины. Имён КП нет. */
export const launchCellPreview = (basket: LaunchBasket): Record<string, LaunchCellPreview> => {
  if (!basket.starts || basket.previewTracks <= 0) return {};
  const preview: Record<string, LaunchCellPreview> = {};
  let remaining = basket.previewTracks;
  for (const item of basket.fillTargets) {
    if (remaining <= 0) break;
    const take = Math.min(item.tracks, remaining);
    if (take <= 0) continue;
    preview[item.date] = { volumeTracks: take, fits: basket.fits };
    remaining -= take;
  }
  return preview;
};

/** Горизонт чтения: до даты запуска, а при позднем старте — до этого дня. */
export const tailReadRange = (
  today: string,
  launchDate: string | null,
  openDays: readonly string[],
  holidays: readonly string[],
  extraWorkdays: readonly string[],
  startDay?: string | null,
): { since: string | null; until: string | null } => {
  const openEnd = openDays.length > 0 ? [...openDays].sort().at(-1) ?? null : null;
  let until = launchDate ?? openEnd;
  if (launchDate && startDay && startDay > launchDate) until = startDay;
  if (!until) return { since: null, until: null };
  return {
    since: nextWorkingDay(today, new Set(holidays), new Set(extraWorkdays)),
    until,
  };
};
