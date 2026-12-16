import { useEffect, useMemo, useRef, useState, type CSSProperties, type MouseEvent } from "react";
import { Button } from "@/shared/ui/Button";
import type { DayInfo } from "@/features/production/types/production";
import {
  PIP_COMPLETED,
  PIP_FREE,
  PIP_LAUNCH,
  PIP_PLANNED,
  buildCellReadout,
  type CellReadout,
  type PipKind,
} from "@/features/production/lib/calendarCellReadout";

const WEEK_DAYS = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"];

/** Hard factory cap: day max tracks cannot exceed this. */
const TRACKS_PER_DAY_HARD_CAP = 5;
/** День без записи в карте переопределений. Не max ячейки и не константа ядра. */
const UNSET_DAY_CAPACITY = 3;
/** Карточка ждёт, пока указатель побудет на ячейке. Фокус клавиатуры не ждёт. */
export const TOOLTIP_HOVER_DELAY_MS = 300;
/** Суббота и воскресенье: карточка слева, у правого края сетки. */
const TOOLTIP_LEADING_COLUMN = 5;

const CALENDAR_LEGEND =
  "Серый — позади заливки. Синий — день этого запуска. Рамка — старт. Зелёный кружок — залито. Жёлтый — в плане. Пунктир — займёт этот запуск. Пустой — свободно.";

const BEHIND_FILL = "#f2f4f7";
const MONTH_DAY_FILL = "#ffffff";

const clampCapacityTracks = (value: number): number =>
  Math.max(0, Math.min(TRACKS_PER_DAY_HARD_CAP, value));

const formatISO = (d: Date) => {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
};

const addDays = (d: Date, days: number) => {
  const next = new Date(d);
  next.setDate(next.getDate() + days);
  return next;
};

const startOfMonth = (d: Date) => new Date(d.getFullYear(), d.getMonth(), 1);
const endOfMonth = (d: Date) => new Date(d.getFullYear(), d.getMonth() + 1, 0);

/** Фон дня этого запуска. Сетка сама дни корзины не считает. */
export const PREVIEW_LAYER_COLOR = "#e7f3ff";

export type CellPreview = {
  volumeTracks: number;
  fits: boolean;
};

export type LaidPlate = {
  kpId: number;
  meters: number;
  orderNumber?: string | null;
};

/** Строка `pool_cells` контракта обещания: дата обещания и число дорожек. */
export type PoolCell = {
  due_date: string;
  tracks: number;
};

/**
 * Цвет резерва только от даты обещания (R14). Не от КП и не от дня ячейки.
 * Один и тот же день обещания даёт один и тот же цвет.
 */
export function poolDateColor(dueDate: string): string {
  let hash = 2166136261;
  for (let index = 0; index < dueDate.length; index += 1) {
    hash ^= dueDate.charCodeAt(index);
    hash = Math.imul(hash, 16777619);
  }
  const hue = (hash >>> 0) % 360;
  const saturation = 0.42;
  const lightness = 0.86;
  const chroma = (1 - Math.abs(2 * lightness - 1)) * saturation;
  const huePrime = hue / 60;
  const x = chroma * (1 - Math.abs((huePrime % 2) - 1));
  const match = lightness - chroma / 2;
  let red = 0;
  let green = 0;
  let blue = 0;
  if (huePrime < 1) {
    red = chroma;
    green = x;
  } else if (huePrime < 2) {
    red = x;
    green = chroma;
  } else if (huePrime < 3) {
    green = chroma;
    blue = x;
  } else if (huePrime < 4) {
    green = x;
    blue = chroma;
  } else if (huePrime < 5) {
    red = x;
    blue = chroma;
  } else {
    red = chroma;
    blue = x;
  }
  const channel = (value: number) =>
    Math.round((value + match) * 255)
      .toString(16)
      .padStart(2, "0");
  return `#${channel(red)}${channel(green)}${channel(blue)}`;
}

const pipStyle = (kind: PipKind): CSSProperties => {
  const shared: CSSProperties = {
    width: 8,
    height: 8,
    borderRadius: 999,
    boxSizing: "border-box",
    display: "inline-block",
  };
  if (kind === "completed") return { ...shared, backgroundColor: PIP_COMPLETED };
  if (kind === "planned") return { ...shared, backgroundColor: PIP_PLANNED };
  if (kind === "launch") {
    return {
      ...shared,
      backgroundColor: "transparent",
      borderStyle: "dashed",
      borderWidth: "1.5px",
      borderColor: PIP_LAUNCH,
    };
  }
  return {
    ...shared,
    backgroundColor: "transparent",
    borderStyle: "solid",
    borderWidth: "1.5px",
    borderColor: PIP_FREE,
  };
};

const stopEvent = (event: MouseEvent) => {
  event.preventDefault();
  event.stopPropagation();
};

const DayPips = ({
  presentation,
  pips,
}: {
  presentation: CellReadout["presentation"];
  pips: readonly PipKind[];
}) => {
  if (presentation === "none") return null;
  if (presentation === "dash") {
    return (
      <span className="prod-calendar__pip-dash" data-pip="dash" aria-hidden="true">
        —
      </span>
    );
  }
  return (
    <span className="prod-calendar__pips" aria-hidden="true">
      {pips.map((kind, index) => (
        <span
          key={`${kind}-${index}`}
          data-pip={kind}
          className={`prod-calendar__pip prod-calendar__pip--${kind}`}
          style={pipStyle(kind)}
        />
      ))}
    </span>
  );
};

type CapacityEditorProps = {
  iso: string;
  draftTracks: number;
  capacitySaving: boolean;
  onDraft: (value: number) => void;
  onCommit: () => void;
  onCancel: () => void;
};

const CapacityEditor = ({
  iso,
  draftTracks,
  capacitySaving,
  onDraft,
  onCommit,
  onCancel,
}: CapacityEditorProps) => (
  <span
    className="prod-calendar__capacity-edit"
    onMouseDown={(event) => event.stopPropagation()}
    onClick={(event) => event.stopPropagation()}
  >
    <button
      type="button"
      className="prod-calendar__capacity-step"
      aria-label="Уменьшить ёмкость"
      disabled={capacitySaving || draftTracks <= 0}
      onClick={() => onDraft(Math.max(0, draftTracks - 1))}
    >
      −
    </button>
    <input
      type="number"
      min={0}
      max={TRACKS_PER_DAY_HARD_CAP}
      step={1}
      className="prod-calendar__capacity-input"
      aria-label={`Ёмкость ${iso}`}
      value={draftTracks}
      disabled={capacitySaving}
      onChange={(event) => {
        const next = Number(event.target.value);
        onDraft(Number.isFinite(next) ? clampCapacityTracks(next) : 0);
      }}
      onKeyDown={(event) => {
        if (event.key === "Enter") {
          event.preventDefault();
          onCommit();
        }
        if (event.key === "Escape") {
          event.preventDefault();
          onCancel();
        }
      }}
      autoFocus
    />
    <button
      type="button"
      className="prod-calendar__capacity-step"
      aria-label="Увеличить ёмкость"
      disabled={capacitySaving || draftTracks >= TRACKS_PER_DAY_HARD_CAP}
      onClick={() => onDraft(clampCapacityTracks(draftTracks + 1))}
    >
      +
    </button>
    <button
      type="button"
      className="prod-calendar__capacity-save"
      aria-label="Сохранить ёмкость"
      disabled={capacitySaving}
      onClick={onCommit}
    >
      ✓
    </button>
  </span>
);

type DayTooltipProps = {
  iso: string;
  readout: CellReadout;
  placeLeading: boolean;
  showStart: boolean;
  startLabel: string;
  onStart: () => void;
  onCapacity: () => void;
  onDetails: () => void;
};

const InvoiceBlock = ({ title, lines }: { title: string; lines: readonly string[] }) => {
  if (lines.length === 0) return null;
  return (
    <div>
      <div>{title}</div>
      {lines.map((line, index) => (
        <div key={`${line}-${index}`} className="prod-calendar__tooltip-invoice">
          {line}
        </div>
      ))}
    </div>
  );
};

const DayTooltip = ({
  iso,
  readout,
  placeLeading,
  showStart,
  startLabel,
  onStart,
  onCapacity,
  onDetails,
}: DayTooltipProps) => (
  <div
    className={
      placeLeading
        ? "prod-calendar__tooltip prod-calendar__tooltip--leading"
        : "prod-calendar__tooltip"
    }
    role="tooltip"
    data-testid={`calendar-tooltip-${iso}`}
    onMouseDown={stopEvent}
  >
    <div>{readout.dateLine}</div>
    {readout.capacityLine ? <div>{readout.capacityLine}</div> : null}
    {readout.launchLine ? <div>{readout.launchLine}</div> : null}
    <InvoiceBlock title="залито" lines={readout.pouredLines} />
    <InvoiceBlock title="в плане" lines={readout.plannedLines} />
    <div className="prod-calendar__tooltip-actions">
      {showStart ? (
        <button
          type="button"
          className="prod-calendar__tooltip-action"
          onMouseDown={stopEvent}
          onClick={(event) => {
            stopEvent(event);
            onStart();
          }}
        >
          {startLabel}
        </button>
      ) : null}
      <button
        type="button"
        className="prod-calendar__tooltip-action"
        onMouseDown={stopEvent}
        onClick={(event) => {
          stopEvent(event);
          onCapacity();
        }}
      >
        Ёмкость
      </button>
      <button
        type="button"
        className="prod-calendar__tooltip-action"
        onMouseDown={stopEvent}
        onClick={(event) => {
          stopEvent(event);
          onDetails();
        }}
      >
        Подробнее
      </button>
    </div>
  </div>
);

export type MonthCalendarGridProps = {
  daysInfo: Record<string, DayInfo>;
  holidays: Set<string>;
  extraWorkdays: Set<string>;
  month: Date;
  onMonthChange: (next: Date) => void;
  selectedDate: string | null;
  /** «Подробнее» в подсказке — открыть DayDrawer. */
  onOpenDay?: (iso: string) => void;
  /** Переопределения max_tracks. Дня нет в карте — на экране ёмкость 3. */
  dayCapacity?: Record<string, number>;
  /** Сохранить override ёмкости. */
  onSaveDayCapacity?: (date: string, maxTracks: number) => void | Promise<void>;
  capacitySaving?: boolean;
  /** До раскладки: объём корзины и хватает ли слотов. Имён КП нет. Ячейку не красит. */
  previewByDate?: Record<string, CellPreview>;
  /** Уже выполненные дорожки. Не закрашивают клетку и соседний слой. */
  completedTracksByDate?: Record<string, LaidPlate[][]>;
  /** Уже запланированные дорожки. */
  plannedTracksByDate?: Record<string, LaidPlate[][]>;
  /** Прежнее имя списка запланированных дорожек. */
  laidTracksByDate?: Record<string, LaidPlate[][]>;
  /** День хвоста. Раньше него отметку поставить нельзя. */
  tailDay?: string | null;
  /** Отметка дня старта этого запуска. Одна. */
  startDay?: string | null;
  /** Поставить отметку или снять её повторным кликом. */
  onStartDayChange?: (iso: string | null) => void;
  /** Даты этого запуска. Пустой список — синего фона нет. Сетка его не считает. */
  launchDates?: readonly string[];
  /** `pool_cells` как отдал контракт обещания. Сетка дни не перекладывает. */
  poolCells?: Record<string, PoolCell[]>;
};

/**
 * Сетка месяца: клик по ячейке ставит старт.
 * Ёмкость открывается из подсказки и сохраняется тем же вызовом.
 */
export const MonthCalendarGrid = ({
  daysInfo,
  holidays,
  extraWorkdays,
  month,
  onMonthChange,
  selectedDate,
  onOpenDay,
  dayCapacity,
  onSaveDayCapacity,
  capacitySaving = false,
  previewByDate,
  completedTracksByDate,
  plannedTracksByDate,
  laidTracksByDate,
  tailDay = null,
  startDay = null,
  onStartDayChange,
  launchDates,
  poolCells,
}: MonthCalendarGridProps) => {
  void daysInfo;
  const plannedByDate = plannedTracksByDate ?? laidTracksByDate;
  const launchDateSet = useMemo(() => new Set(launchDates ?? []), [launchDates]);
  const [editingDate, setEditingDate] = useState<string | null>(null);
  const [draftTracks, setDraftTracks] = useState(0);
  const [hoverIso, setHoverIso] = useState<string | null>(null);
  const [focusIso, setFocusIso] = useState<string | null>(null);
  const hoverTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const monthStart = startOfMonth(month);
  const monthEnd = endOfMonth(month);
  const gridStartOffset = (monthStart.getDay() + 6) % 7;
  const totalCells = Math.ceil((gridStartOffset + monthEnd.getDate()) / 7) * 7;
  const gridStart = addDays(monthStart, -gridStartOffset);

  const clearHoverTimer = () => {
    if (hoverTimerRef.current != null) {
      clearTimeout(hoverTimerRef.current);
      hoverTimerRef.current = null;
    }
  };

  useEffect(() => {
    return () => {
      if (hoverTimerRef.current != null) clearTimeout(hoverTimerRef.current);
    };
  }, []);

  useEffect(() => {
    setEditingDate(null);
    if (hoverTimerRef.current != null) {
      clearTimeout(hoverTimerRef.current);
      hoverTimerRef.current = null;
    }
    setHoverIso(null);
    setFocusIso(null);
  }, [month]);

  useEffect(() => {
    if (!startDay || !onStartDayChange || dayCapacity == null) return;
    if (!Object.prototype.hasOwnProperty.call(dayCapacity, startDay)) return;
    const value = dayCapacity[startDay];
    if (!Number.isFinite(value) || value <= 0) onStartDayChange(null);
  }, [startDay, dayCapacity, onStartDayChange]);

  const beginEdit = (iso: string, current: number) => {
    setEditingDate(iso);
    setDraftTracks(clampCapacityTracks(current));
  };

  const commitEdit = async () => {
    if (!editingDate || !onSaveDayCapacity) {
      setEditingDate(null);
      return;
    }
    const value = clampCapacityTracks(Math.floor(Number(draftTracks)));
    if (!Number.isFinite(value)) {
      setEditingDate(null);
      return;
    }
    await onSaveDayCapacity(editingDate, value);
    setEditingDate(null);
  };

  const shownCapacity = (iso: string): number => {
    if (dayCapacity != null && Object.prototype.hasOwnProperty.call(dayCapacity, iso)) {
      return dayCapacity[iso];
    }
    return UNSET_DAY_CAPACITY;
  };

  const dayIsWorking = (iso: string): boolean => {
    const [year, monthNumber, dayNumber] = iso.split("-").map(Number);
    const weekday = new Date(year, monthNumber - 1, dayNumber).getDay();
    if (holidays.has(iso)) return false;
    if ((weekday === 0 || weekday === 6) && !extraWorkdays.has(iso)) return false;
    return true;
  };

  const canMarkStart = (iso: string): boolean => {
    if (tailDay && iso < tailDay) return false;
    if (!dayIsWorking(iso)) return false;
    return shownCapacity(iso) > 0;
  };

  const toggleStart = (iso: string) => {
    if (!onStartDayChange) return;
    if (startDay === iso) {
      onStartDayChange(null);
      return;
    }
    if (!canMarkStart(iso)) return;
    onStartDayChange(iso);
  };

  const cells = Array.from({ length: totalCells }, (_, index) => {
    const date = addDays(gridStart, index);
    const iso = formatISO(date);
    const disabled = date.getMonth() !== month.getMonth();
    return { date, iso, disabled };
  });

  return (
    <>
      <div
        style={{
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          marginBottom: "1rem",
        }}
      >
        <div style={{ display: "flex", gap: "0.5rem" }}>
          <Button
            variant="secondary"
            onClick={() => onMonthChange(new Date(month.getFullYear(), month.getMonth() - 1, 1))}
          >
            ← Месяц
          </Button>
          <Button variant="secondary" onClick={() => onMonthChange(new Date())}>
            Сегодня
          </Button>
          <Button
            variant="secondary"
            onClick={() => onMonthChange(new Date(month.getFullYear(), month.getMonth() + 1, 1))}
          >
            Месяц →
          </Button>
        </div>
        <strong style={{ fontSize: "1.1rem" }}>
          {month.toLocaleDateString("ru-RU", { month: "long", year: "numeric" })}
        </strong>
      </div>

      <div className="prod-calendar">
        <div className="prod-calendar__week-header">
          {WEEK_DAYS.map((w) => (
            <div key={w} className="prod-calendar__week-header-cell">
              {w}
            </div>
          ))}
        </div>
        <div className="prod-calendar__grid" style={{ alignItems: "start" }}>
          {cells.map(({ date, iso, disabled }, index) => {
            const capacityValue = shownCapacity(iso);
            const isEditing = !disabled && editingDate === iso;
            const completedTracks = completedTracksByDate?.[iso] ?? [];
            const plannedTracks = plannedByDate?.[iso] ?? [];
            const reserves = poolCells?.[iso] ?? [];
            const behindTail = !disabled && tailDay != null && iso < tailDay;
            const isStart = !disabled && startDay === iso;
            const inLaunch = !disabled && !behindTail && launchDateSet.has(iso);
            const background = behindTail ? BEHIND_FILL : inLaunch ? PREVIEW_LAYER_COLOR : MONTH_DAY_FILL;
            const readout = buildCellReadout({
              iso,
              capacity: capacityValue,
              workingDay: dayIsWorking(iso),
              isStart,
              completedTracks,
              plannedTracks,
              volumeTracks: previewByDate?.[iso]?.volumeTracks ?? null,
            });
            const ariaLabel = [
              iso,
              isStart ? "старт" : null,
              behindTail ? "день уже позади заливки" : null,
            ]
              .filter(Boolean)
              .join(" ");
            const tipOpen = !disabled && (hoverIso === iso || focusIso === iso);
            const placeLeading = index % 7 >= TOOLTIP_LEADING_COLUMN;
            const className = [
              "prod-calendar__day",
              disabled ? "prod-calendar__day--outside" : "",
              !disabled && selectedDate === iso ? "prod-calendar__day--selected" : "",
            ]
              .filter(Boolean)
              .join(" ");

            return (
              <div
                key={iso}
                className={
                  tipOpen ? "prod-calendar__day-wrap prod-calendar__day-wrap--tip" : "prod-calendar__day-wrap"
                }
                data-testid={`calendar-cell-${iso}`}
                onMouseEnter={() => {
                  if (disabled) return;
                  clearHoverTimer();
                  setHoverIso((current) => (current === iso ? current : null));
                  hoverTimerRef.current = setTimeout(() => {
                    hoverTimerRef.current = null;
                    setHoverIso(iso);
                  }, TOOLTIP_HOVER_DELAY_MS);
                }}
                onMouseLeave={() => {
                  clearHoverTimer();
                  setHoverIso((current) => (current === iso ? null : current));
                }}
                onFocus={() => {
                  if (!disabled) setFocusIso(iso);
                }}
                onBlur={(event) => {
                  const next = event.relatedTarget;
                  if (next instanceof Node && event.currentTarget.contains(next)) return;
                  setFocusIso((current) => (current === iso ? null : current));
                }}
              >
                {disabled ? (
                  <div
                    className={className}
                    data-testid={`calendar-day-surface-${iso}`}
                    aria-disabled="true"
                  >
                    <span className="prod-calendar__date-number">{date.getDate()}</span>
                  </div>
                ) : (
                  <button
                    type="button"
                    className={className}
                    data-testid={`calendar-day-surface-${iso}`}
                    aria-label={ariaLabel}
                    aria-pressed={isStart}
                    onClick={() => toggleStart(iso)}
                    style={{
                      backgroundColor: background,
                      height: "auto",
                      overflow: "visible",
                      ...(isStart
                        ? { borderColor: "#175cd3", borderWidth: 2, borderStyle: "solid" }
                        : {}),
                    }}
                  >
                    <span className="prod-calendar__date-number">{date.getDate()}</span>
                    <DayPips presentation={readout.presentation} pips={readout.pips} />
                  </button>
                )}
                {isEditing ? (
                  <CapacityEditor
                    iso={iso}
                    draftTracks={draftTracks}
                    capacitySaving={capacitySaving}
                    onDraft={setDraftTracks}
                    onCommit={() => void commitEdit()}
                    onCancel={() => setEditingDate(null)}
                  />
                ) : null}
                {tipOpen ? (
                  <DayTooltip
                    iso={iso}
                    readout={readout}
                    placeLeading={placeLeading}
                    showStart={canMarkStart(iso)}
                    startLabel={isStart ? "Снять старт" : "Отметить старт"}
                    onStart={() => toggleStart(iso)}
                    onCapacity={() => beginEdit(iso, capacityValue)}
                    onDetails={() => onOpenDay?.(iso)}
                  />
                ) : null}
                {!disabled &&
                  reserves.map((row, index) => (
                    <div
                      key={`${row.due_date}-${index}`}
                      data-testid="calendar-reserve-row"
                      data-reserve-date={row.due_date}
                      style={{ backgroundColor: poolDateColor(row.due_date) }}
                    >
                      {row.tracks} дор. это резерв места, а не обещание дня
                    </div>
                  ))}
              </div>
            );
          })}
        </div>
        <div className="prod-calendar__legend">{CALENDAR_LEGEND}</div>
      </div>
    </>
  );
};
