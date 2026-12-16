/** Кружок залитой дорожки. */
export const PIP_COMPLETED = "#067647";
/** Заливка кружка в плане. */
export const PIP_PLANNED = "#fedf89";
/** Контур пунктира этого запуска. Заливки нет. */
export const PIP_LAUNCH = "#175cd3";
/** Контур пустой дорожки. */
export const PIP_FREE = "#98a2b3";

const TRACKS_PER_DAY_HARD_CAP = 5;

const RU_MONTHS = [
  "января",
  "февраля",
  "марта",
  "апреля",
  "мая",
  "июня",
  "июля",
  "августа",
  "сентября",
  "октября",
  "ноября",
  "декабря",
];

export type PipKind = "completed" | "planned" | "launch" | "free";

export type CellPresentation = "none" | "dash" | "pips";

/** Плита слоя, из которой собирается строка счёта. */
export type ReadoutPlate = {
  kpId: number;
  meters: number;
  orderNumber?: string | null;
};

export type CellReadout = {
  presentation: CellPresentation;
  pips: PipKind[];
  dateLine: string;
  /** «день закрыт, ёмкость 0», иначе строки нет. */
  capacityLine: string | null;
  launchLine: string | null;
  pouredLines: string[];
  plannedLines: string[];
};

export type CellReadoutInput = {
  iso: string;
  capacity: number;
  workingDay: boolean;
  isStart: boolean;
  completedTracks: readonly (readonly ReadoutPlate[])[];
  plannedTracks: readonly (readonly ReadoutPlate[])[];
  /** null — записи предпросмотра нет, пунктир не рисуется. */
  volumeTracks: number | null;
};

const repeatKind = (kind: PipKind, count: number): PipKind[] =>
  Array.from({ length: count }, () => kind);

const normalizeCapacity = (value: number): number => {
  if (!Number.isFinite(value)) return 0;
  return Math.max(0, Math.min(TRACKS_PER_DAY_HARD_CAP, Math.trunc(value)));
};

/** Крайние пробелы сняты. Пустая строка — нет номера. */
export const cleanOrderNumber = (value: string | null | undefined): string | null => {
  if (typeof value !== "string") return null;
  const trimmed = value.trim();
  return trimmed.length > 0 ? trimmed : null;
};

/** Русская запись метров без хвостовых нулей: 17, 3,4. */
export const formatTrackMeters = (meters: number): string => {
  const rounded = Math.round(meters * 1000) / 1000;
  const negative = rounded < 0;
  const text = Math.abs(rounded)
    .toFixed(3)
    .replace(/\.?0+$/, "")
    .replace(".", ",");
  return `${negative ? "-" : ""}${text}`;
};

/** «18 марта». Неразобранная дата остаётся как пришла. */
export const formatCalendarDay = (iso: string): string => {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!match) return iso;
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (month < 1 || month > 12 || day < 1 || day > 31) return iso;
  return `${day} ${RU_MONTHS[month - 1]}`;
};

/**
 * Строки одного слоя.
 * Один непустой номер — одна строка, метры сложены.
 * Пустой номер разных КП не склеивается.
 */
export const layerInvoiceLines = (
  tracks: readonly (readonly ReadoutPlate[])[],
): string[] => {
  const groups: { number: string | null; meters: number }[] = [];
  const indexByKey = new Map<string, number>();
  for (const track of tracks) {
    for (const plate of track) {
      const number = cleanOrderNumber(plate.orderNumber);
      const key = number != null ? `n:${number}` : `e:${plate.kpId}`;
      const found = indexByKey.get(key);
      if (found == null) {
        indexByKey.set(key, groups.length);
        groups.push({ number, meters: plate.meters });
      } else {
        groups[found].meters += plate.meters;
      }
    }
  }
  return groups.map(
    (group) => `${group.number ?? "—"} · ${formatTrackMeters(group.meters)} м`,
  );
};

const pipsForDay = (
  input: CellReadoutInput,
  capacity: number,
): { presentation: CellPresentation; pips: PipKind[]; dashed: number } => {
  const completedCount = input.completedTracks.length;
  const plannedCount = input.plannedTracks.length;
  const occupied = completedCount + plannedCount;
  const recorded = [
    ...repeatKind("completed", completedCount),
    ...repeatKind("planned", plannedCount),
  ];

  if (!input.workingDay) {
    if (occupied === 0) return { presentation: "none", pips: [], dashed: 0 };
    return { presentation: "pips", pips: recorded, dashed: 0 };
  }
  if (capacity === 0 && occupied === 0) {
    return { presentation: "dash", pips: [], dashed: 0 };
  }
  if (occupied > capacity) {
    return { presentation: "pips", pips: recorded, dashed: 0 };
  }

  const freeSlots = capacity - occupied;
  const requested =
    input.volumeTracks == null ? 0 : Math.max(0, Math.trunc(input.volumeTracks));
  const dashed = Math.min(requested, freeSlots);
  const empty = freeSlots - dashed;
  return {
    presentation: "pips",
    pips: [...recorded, ...repeatKind("launch", dashed), ...repeatKind("free", empty)],
    dashed,
  };
};

/** Кружки и строки карточки. Серый фон, пустые кружки и легенда в текст не дублируются. */
export const buildCellReadout = (input: CellReadoutInput): CellReadout => {
  const capacity = normalizeCapacity(input.capacity);
  const occupied = input.completedTracks.length + input.plannedTracks.length;
  const { presentation, pips, dashed } = pipsForDay(input, capacity);
  const dayLabel = formatCalendarDay(input.iso);
  const dateLine = input.isStart ? `${dayLabel} · старт этого запуска` : dayLabel;

  return {
    presentation,
    pips,
    dateLine,
    capacityLine: capacity === 0 && occupied === 0 ? "день закрыт, ёмкость 0" : null,
    launchLine: dashed > 0 ? `этот запуск займёт ${dashed}` : null,
    pouredLines: layerInvoiceLines(input.completedTracks),
    plannedLines: layerInvoiceLines(input.plannedTracks),
  };
};
