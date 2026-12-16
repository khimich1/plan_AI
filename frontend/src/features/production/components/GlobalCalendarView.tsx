import { useEffect, useMemo, useState } from "react";
import { Alert } from "@/shared/ui/Alert";
import { Card } from "@/shared/ui/Card";
import { Spinner } from "@/shared/ui/Spinner";
import { DayDrawer } from "@/features/production/components/DayDrawer";
import {
  MonthCalendarGrid,
  type CellPreview,
  type LaidPlate,
  type PoolCell,
} from "@/features/production/components/MonthCalendarGrid";
import {
  useDayCapacityQuery,
  useGlobalCalendarQuery,
  useSaveDayCapacityMutation,
  useTailReadQuery,
  useWorkCalendarQuery,
} from "@/features/production/hooks/useProductionQueries";
import { useMonthRecordedTracks } from "@/features/production/lib/recordedDayLayers";
import type { DayInfo } from "@/features/production/types/production";

const startOfMonth = (d: Date) => new Date(d.getFullYear(), d.getMonth(), 1);
const endOfMonth = (d: Date) => new Date(d.getFullYear(), d.getMonth() + 1, 0);

const EMPTY_DAYS: Record<string, DayInfo> = {};

const formatISO = (d: Date) => {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
};

export type GlobalCalendarViewProps = {
  /** daysInfo с родителя; иначе из query. */
  daysInfo?: Record<string, DayInfo>;
  /** До раскладки. Календарь объём не выдумывает. */
  previewByDate?: Record<string, CellPreview>;
  /** Даты корзины. Пустой список — синего фона нет. Сетка их не считает. */
  launchDates?: readonly string[];
  /** Выполненные дорожки. Нет пропа — из ответа дня, только occupied > 0. */
  completedTracksByDate?: Record<string, LaidPlate[][]>;
  /** Запланированные дорожки. Нет пропа — из ответа того же дня. */
  plannedTracksByDate?: Record<string, LaidPlate[][]>;
  /** Прежнее имя списка запланированных дорожек. */
  laidTracksByDate?: Record<string, LaidPlate[][]>;
  /** Отметка дня старта. Одна на запуск. */
  startDay?: string | null;
  onStartDayChange?: (iso: string | null) => void;
  /** `pool_cells` контракта обещания. Раскладку пула экран не считает. */
  poolCells?: Record<string, PoolCell[]>;
  /** Карта, которую клетка показывает мастеру. Корзина читает её же. */
  onDayCapacity?: (capacity: Record<string, number> | undefined) => void;
};

export const GlobalCalendarView = ({
  daysInfo: daysInfoProp,
  previewByDate,
  launchDates,
  completedTracksByDate,
  plannedTracksByDate,
  laidTracksByDate,
  startDay = null,
  onStartDayChange,
  poolCells,
  onDayCapacity,
}: GlobalCalendarViewProps = {}) => {
  const [month, setMonth] = useState(() => startOfMonth(new Date()));
  const [selectedDate, setSelectedDate] = useState<string | null>(null);

  const calendarQuery = useGlobalCalendarQuery();
  const workCalendar = useWorkCalendarQuery();
  const tailRead = useTailReadQuery();

  const monthFrom = formatISO(startOfMonth(month));
  const monthTo = formatISO(endOfMonth(month));
  const capacityQuery = useDayCapacityQuery(monthFrom, monthTo);
  const saveCapacityMutation = useSaveDayCapacityMutation();

  useEffect(() => {
    onDayCapacity?.(capacityQuery.data?.capacity);
  }, [capacityQuery.data, onDayCapacity]);

  const daysInfo = daysInfoProp ?? calendarQuery.data?.days_info ?? EMPTY_DAYS;
  const holidays = useMemo(
    () => new Set(workCalendar.data?.extra_holidays ?? []),
    [workCalendar.data],
  );
  const extraWorkdays = useMemo(
    () => new Set(workCalendar.data?.extra_workdays ?? []),
    [workCalendar.data],
  );
  const recordedTracks = useMonthRecordedTracks(month, daysInfo);

  const isLoading = calendarQuery.isLoading || workCalendar.isLoading;
  const selectedInfo: DayInfo | undefined = selectedDate
    ? (daysInfo[selectedDate] ?? {
        occupied: 0,
        max: 3,
        completed: false,
        day_number: 0,
      })
    : undefined;

  return (
    <Card
      title="Календарный план"
      subtitle="Синий день входит в этот запуск. Кружок — дорожка. Рамка — старт."
    >
      {isLoading && (
        <div style={{ display: "flex", alignItems: "center", gap: "0.5rem" }}>
          <Spinner /> Загрузка календаря…
        </div>
      )}

      {calendarQuery.isError && (
        <Alert tone="error">Не удалось загрузить календарь производства.</Alert>
      )}

      {capacityQuery.isError && (
        <Alert tone="error">Не удалось загрузить ёмкость дней.</Alert>
      )}

      {capacityQuery.isLoading && !capacityQuery.data && (
        <div style={{ display: "flex", alignItems: "center", gap: "0.5rem", marginBottom: "0.5rem" }}>
          <Spinner /> Загрузка ёмкости…
        </div>
      )}

      {!isLoading && (
        <MonthCalendarGrid
          daysInfo={daysInfo}
          holidays={holidays}
          extraWorkdays={extraWorkdays}
          month={month}
          onMonthChange={setMonth}
          selectedDate={selectedDate}
          dayCapacity={capacityQuery.data?.capacity}
          capacitySaving={saveCapacityMutation.isPending}
          onSaveDayCapacity={async (date, maxTracks) => {
            await saveCapacityMutation.mutateAsync({ date, max_tracks: maxTracks });
          }}
          onOpenDay={(iso) => {
            setSelectedDate(iso);
          }}
          previewByDate={previewByDate}
          launchDates={launchDates}
          completedTracksByDate={
            completedTracksByDate ?? recordedTracks.completedTracksByDate
          }
          plannedTracksByDate={
            plannedTracksByDate ??
            laidTracksByDate ??
            recordedTracks.plannedTracksByDate
          }
          tailDay={tailRead.data?.tail_day ?? null}
          startDay={startDay}
          onStartDayChange={onStartDayChange}
          poolCells={poolCells}
        />
      )}

      <DayDrawer
        date={selectedDate}
        summary={selectedInfo}
        basketKind={null}
        onClose={() => setSelectedDate(null)}
      />
    </Card>
  );
};
