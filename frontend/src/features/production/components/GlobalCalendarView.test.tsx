import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import { cleanup, fireEvent, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { ReactElement } from "react";
import { GlobalCalendarView } from "@/features/production/components/GlobalCalendarView";

const idleQuery = {
  data: { days_info: {}, extra_holidays: [], extra_workdays: [], capacity: {} },
  isLoading: false,
  isError: false,
  error: null,
};

vi.mock("@/features/production/hooks/useProductionQueries", () => ({
  useGlobalCalendarQuery: () => idleQuery,
  useWorkCalendarQuery: () => idleQuery,
  useDayCapacityQuery: () => idleQuery,
  useTailReadQuery: () => ({
    ...idleQuery,
    data: { plan_id: "plan-1", version: 1, tail_day: "2026-08-03", free_slots: {} },
    refetch: vi.fn(),
  }),
  useSaveDayCapacityMutation: () => ({
    mutateAsync: vi.fn(),
    isPending: false,
  }),
  useDayViewQuery: () => idleQuery,
  usePlansListQuery: () => ({ ...idleQuery, data: { plans: [] } }),
  useCompleteDayMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  useDeleteTrackMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  useDayDocumentMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
}));

function renderCalendar(ui: ReactElement = <GlobalCalendarView />) {
  const client = new QueryClient({
    defaultOptions: { queries: { retry: false } },
  });
  return render(<QueryClientProvider client={client}>{ui}</QueryClientProvider>);
}

function dayInOpenMonth(day: number): string {
  const now = new Date();
  const month = String(now.getMonth() + 1).padStart(2, "0");
  const date = String(day).padStart(2, "0");
  return `${now.getFullYear()}-${month}-${date}`;
}

describe("GlobalCalendarView", () => {
  afterEach(() => {
    cleanup();
  });

  it("does not show the day basket, the brush, or a capacity mode switch", () => {
    renderCalendar();

    expect(screen.queryByRole("region", { name: "Корзина планирования" })).not.toBeInTheDocument();
    expect(screen.queryByLabelText("Пресет дорожек кисти")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /Дозаполнить/ })).not.toBeInTheDocument();
    expect(screen.queryByRole("tab", { name: "Ёмкость" })).not.toBeInTheDocument();
    expect(screen.queryByRole("tab", { name: "Планирование" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /Изменить ёмкость/ })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /Открыть день/ })).not.toBeInTheDocument();
    expect(screen.getByText(/Серый — позади заливки/)).toBeInTheDocument();
    expect(
      screen.getByText("Синий день входит в этот запуск. Кружок — дорожка. Рамка — старт."),
    ).toBeInTheDocument();
    expect(screen.queryByTestId("calendar-reserve-row")).not.toBeInTheDocument();
  });

  it("shows the cell from the passed layout and does not invent pool rows", () => {
    const open = dayInOpenMonth(10);
    const laid = dayInOpenMonth(11);

    renderCalendar(
      <GlobalCalendarView
        previewByDate={{ [open]: { volumeTracks: 2, fits: true } }}
        laidTracksByDate={{
          [laid]: [
            [
              { kpId: 12, meters: 70 },
              { kpId: 15, meters: 31 },
            ],
          ],
        }}
        poolCells={{
          [laid]: [{ due_date: "2026-09-10", tracks: 2 }],
        }}
      />,
    );

    const before = screen.getByTestId(`calendar-cell-${open}`);
    const openWeekday = new Date(`${open}T12:00:00`).getDay();
    const openWorking = openWeekday !== 0 && openWeekday !== 6;
    expect(before.querySelectorAll("[data-pip='launch']")).toHaveLength(openWorking ? 2 : 0);
    expect(before.textContent).not.toMatch(/хватает/);
    expect(before.textContent).not.toMatch(/КП/);
    expect(screen.getByTestId(`calendar-day-surface-${laid}`).textContent).not.toMatch(/КП/);
    expect(screen.getByTestId(`calendar-cell-${laid}`).querySelector("[data-pip='planned']")).toBeTruthy();
    const reserve = screen.getByTestId("calendar-reserve-row");
    expect(reserve).toHaveTextContent("2 дор.");
    expect(reserve).toHaveTextContent("это резерв места, а не обещание дня");
    expect(reserve.textContent).not.toMatch(/КП/);
    expect(reserve.getAttribute("data-reserve-date")).toBe("2026-09-10");
  });

  it("shows completed and planned tracks beside the preview on the same day", () => {
    const day = dayInOpenMonth(12);
    const onStartDayChange = vi.fn();

    renderCalendar(
      <GlobalCalendarView
        previewByDate={{ [day]: { volumeTracks: 1, fits: true } }}
        completedTracksByDate={{ [day]: [[{ kpId: 12, meters: 70 }]] }}
        plannedTracksByDate={{ [day]: [[{ kpId: 15, meters: 31 }]] }}
        startDay={null}
        onStartDayChange={onStartDayChange}
      />,
    );

    const cell = screen.getByTestId(`calendar-cell-${day}`);
    expect(cell.querySelector("[data-pip='completed']")).toBeTruthy();
    expect(cell.querySelector("[data-pip='planned']")).toBeTruthy();
    expect(cell.textContent).not.toMatch(/хватает/);
    expect(screen.getByTestId(`calendar-day-surface-${day}`).textContent).not.toMatch(/КП/);
    const weekday = new Date(`${day}T12:00:00`).getDay();
    const working = weekday !== 0 && weekday !== 6;
    fireEvent.click(screen.getByTestId(`calendar-day-surface-${day}`));
    if (working) expect(onStartDayChange).toHaveBeenCalledWith(day);
    else expect(onStartDayChange).not.toHaveBeenCalled();
    onStartDayChange.mockClear();
    fireEvent.focus(screen.getByTestId(`calendar-day-surface-${day}`));
    fireEvent.click(screen.getByRole("button", { name: "Ёмкость" }));
    expect(onStartDayChange).not.toHaveBeenCalled();
    expect(screen.getByRole("spinbutton", { name: `Ёмкость ${day}` })).toBeInTheDocument();
  });

  it("paints only the launch dates it is given, including a day with no preview volume", () => {
    const painted = dayInOpenMonth(14);
    const quiet = dayInOpenMonth(15);
    const outside = dayInOpenMonth(16);

    renderCalendar(<GlobalCalendarView launchDates={[painted, quiet]} />);

    expect(screen.getByTestId(`calendar-day-surface-${painted}`)).toHaveStyle({
      backgroundColor: "#e7f3ff",
    });
    expect(screen.getByTestId(`calendar-day-surface-${quiet}`)).toHaveStyle({
      backgroundColor: "#e7f3ff",
    });
    expect(screen.getByTestId(`calendar-cell-${quiet}`).querySelector("[data-pip='launch']")).toBeNull();
    expect(screen.getByTestId(`calendar-day-surface-${outside}`)).toHaveStyle({
      backgroundColor: "#ffffff",
    });
  });
});
