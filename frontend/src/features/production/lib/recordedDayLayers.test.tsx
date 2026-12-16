import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import { cleanup, fireEvent, render, screen, waitFor } from "@testing-library/react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { ComponentProps } from "react";
import { GlobalCalendarView } from "@/features/production/components/GlobalCalendarView";
import { productionKeys } from "@/features/production/hooks/useProductionQueries";
import {
  dayViewQueryKey,
  layersFromDayResponses,
  occupiedDatesOfMonth,
  splitRecordedDay,
} from "@/features/production/lib/recordedDayLayers";
import type {
  DayInfo,
  DayPlanBlock,
  DayPlateInfo,
  DayTrackDetail,
  DayViewResponse,
} from "@/features/production/types/production";

const { getDayView } = vi.hoisted(() => ({
  getDayView: vi.fn(),
}));

vi.mock("@/features/production/api/productionApi", () => ({
  productionApi: {
    getDayView,
  },
}));

vi.mock("@/features/production/hooks/useProductionQueries", async () => {
  const actual = await vi.importActual<
    typeof import("@/features/production/hooks/useProductionQueries")
  >("@/features/production/hooks/useProductionQueries");
  const idleQuery = {
    data: {
      days_info: {},
      extra_holidays: [],
      extra_workdays: [],
      capacity: {},
      plans: [],
    },
    isLoading: false,
    isError: false,
    error: null,
  };
  return {
    ...actual,
    useGlobalCalendarQuery: () => idleQuery,
    useWorkCalendarQuery: () => idleQuery,
    useDayCapacityQuery: () => idleQuery,
    useTailReadQuery: () => ({
      ...idleQuery,
      data: { plan_id: null, version: null, tail_day: null, free_slots: {} },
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
  };
});

const pad = (value: number) => String(value).padStart(2, "0");

const isoOn = (monthDate: Date, day: number): string =>
  `${monthDate.getFullYear()}-${pad(monthDate.getMonth() + 1)}-${pad(day)}`;

const dayInfo = (occupied: number, completed = false): DayInfo => ({
  occupied,
  max: 5,
  completed,
  day_number: occupied,
});

function plate(
  kpId: number | null,
  lengthM: number,
  qty = 1,
  orderNumber: string | null = null,
): DayPlateInfo {
  return {
    customer: "клиент",
    plate_name: "ПБ",
    kp_date: "2026-12-01",
    kp_id: kpId,
    order_number_1c: orderNumber,
    length_m: lengthM,
    width_mm: 1200,
    qty,
    reinforcement: 0,
    load_code: null,
  };
}

function track(plates: DayPlateInfo[]): DayTrackDetail {
  return {
    track_number: 1,
    plan_track_index: 0,
    length: null,
    max_reinforcement: 0,
    label: null,
    source_plan_id: "plan",
    source_plan_name: "plan",
    plates_info: plates,
  };
}

function planBlock(
  id: string,
  completed: boolean,
  tracks: DayTrackDetail[],
): DayPlanBlock {
  return { plan_id: id, plan_name: id, completed, tracks };
}

function dayResponse(date: string, plans: DayPlanBlock[]): DayViewResponse {
  return {
    date,
    plans,
    plans_count: plans.length,
    total_tracks: plans.reduce((sum, plan) => sum + plan.tracks.length, 0),
  };
}

const emptyDay = (date: string): DayViewResponse => dayResponse(date, []);

function requestedDates(): string[] {
  return getDayView.mock.calls.map((call) => String(call[0]));
}

function renderCalendar(
  props: ComponentProps<typeof GlobalCalendarView> = {},
) {
  const client = new QueryClient({
    defaultOptions: { queries: { retry: false, gcTime: Infinity } },
  });
  return render(
    <QueryClientProvider client={client}>
      <GlobalCalendarView {...props} />
    </QueryClientProvider>,
  );
}

describe("recorded day layers", () => {
  beforeEach(() => {
    getDayView.mockReset();
    getDayView.mockImplementation(async (date: string) => emptyDay(date));
  });

  afterEach(() => {
    cleanup();
  });

  it("keeps the existing day query key", () => {
    expect(dayViewQueryKey("2026-12-10")).toEqual(productionKeys.day("2026-12-10"));
  });

  it("lists only dates of the open month with occupied greater than zero", () => {
    const dates = occupiedDatesOfMonth(
      {
        "2026-12-01": dayInfo(0, true),
        "2026-12-02": dayInfo(1),
        "2026-11-30": dayInfo(2),
        "2027-01-03": dayInfo(2),
        "not-a-day": dayInfo(4),
      },
      new Date(2026, 11, 1),
    );
    expect(dates).toEqual(["2026-12-02"]);
  });

  it("splits a completed plan from a planned plan and sums KP meters", () => {
    const split = splitRecordedDay(
      dayResponse("2026-12-10", [
        planBlock("done", true, [
          track([
            plate(12, 40),
            plate(12, 30),
            plate(15, 15.5, 2),
            plate(null, 9),
          ]),
        ]),
        planBlock("open", false, [track([plate(4, 10)])]),
      ]),
    );

    expect(split.completed).toEqual([
      [
        { kpId: 12, meters: 70, orderNumber: null },
        { kpId: 15, meters: 31, orderNumber: null },
      ],
    ]);
    expect(split.planned).toEqual([[{ kpId: 4, meters: 10, orderNumber: null }]]);
  });

  it("keeps the invoice number and does not replace an empty one with the kp id", () => {
    const split = splitRecordedDay(
      dayResponse("2026-12-10", [
        planBlock("open", false, [
          track([
            plate(12, 10, 1, " 469 "),
            plate(12, 7, 1, "469"),
            plate(15, 3.4, 1, "   "),
            plate(16, 1, 1, null),
          ]),
        ]),
      ]),
    );

    expect(split.planned).toEqual([
      [
        { kpId: 12, meters: 17, orderNumber: "469" },
        { kpId: 15, meters: 3.4, orderNumber: null },
        { kpId: 16, meters: 1, orderNumber: null },
      ],
    ]);
  });

  it("does not build tracks for a day response that did not arrive", () => {
    const layers = layersFromDayResponses(
      ["2026-12-10", "2026-12-11"],
      [
        undefined,
        dayResponse("2026-12-11", [
          planBlock("open", false, [track([plate(4, 10)])]),
        ]),
      ],
    );

    expect(layers.completedTracksByDate["2026-12-10"]).toBeUndefined();
    expect(layers.plannedTracksByDate["2026-12-10"]).toBeUndefined();
    expect(layers.plannedTracksByDate["2026-12-11"]).toEqual([
      [{ kpId: 4, meters: 10, orderNumber: null }],
    ]);
  });

  it("does not request an empty day", async () => {
    const open = new Date();
    const occupied = isoOn(open, 10);
    const empty = isoOn(open, 11);
    const completedEmpty = isoOn(open, 12);
    const next = new Date(open.getFullYear(), open.getMonth() + 1, 1);
    const nextOccupied = isoOn(next, 8);

    renderCalendar({
      daysInfo: {
        [occupied]: dayInfo(2),
        [empty]: dayInfo(0),
        [completedEmpty]: dayInfo(0, true),
        [nextOccupied]: dayInfo(3, true),
      },
    });

    await waitFor(() => {
      expect(requestedDates()).toContain(occupied);
    });
    const dates = new Set(requestedDates());
    expect(dates.has(empty)).toBe(false);
    expect(dates.has(completedEmpty)).toBe(false);
    expect(dates.has(nextOccupied)).toBe(false);
  });

  it("paints both layers of a mixed day beside the preview", async () => {
    const open = new Date();
    const mixed = isoOn(open, 10);
    const empty = isoOn(open, 11);
    getDayView.mockImplementation(async (date: string) => {
      if (date !== mixed) return emptyDay(date);
      return dayResponse(date, [
        planBlock("done", true, [
          track([
            plate(12, 40),
            plate(12, 15, 2),
            plate(15, 31),
            plate(null, 9),
          ]),
        ]),
        planBlock("open", false, [track([plate(4, 10)])]),
      ]);
    });

    renderCalendar({
      daysInfo: {
        [mixed]: dayInfo(2, true),
        [empty]: dayInfo(0, true),
      },
      previewByDate: { [mixed]: { volumeTracks: 1, fits: true } },
    });

    const cell = await screen.findByTestId(`calendar-cell-${mixed}`);
    await waitFor(() => {
      expect(cell.querySelector("[data-pip='completed']")).toBeTruthy();
    });
    const surface = screen.getByTestId(`calendar-day-surface-${mixed}`);
    expect(cell.querySelector("[data-pip='planned']")).toBeTruthy();
    expect(surface.textContent).not.toMatch(/КП/);
    expect(surface.textContent).not.toMatch(/хватает/);
    expect(surface.textContent).not.toMatch(/дор/);
    const weekday = new Date(`${mixed}T12:00:00`).getDay();
    const working = weekday !== 0 && weekday !== 6;
    expect(cell.querySelector("[data-pip='launch']") != null).toBe(working);
    fireEvent.focus(surface);
    const tip = screen.getByRole("tooltip");
    expect(tip).toHaveTextContent("— · 70 м");
    expect(tip).toHaveTextContent("— · 31 м");
    expect(tip).toHaveTextContent("— · 10 м");
    expect(tip).toHaveTextContent("залито");
    expect(tip).toHaveTextContent("в плане");
    expect(tip.textContent).not.toMatch(/хватает/);
    expect(tip.textContent).not.toMatch(/КП/);
    expect(surface.querySelector("[data-pip='completed']")).toHaveStyle({
      backgroundColor: "#067647",
    });
    expect(requestedDates()).toContain(mixed);
    expect(requestedDates()).not.toContain(empty);
  });

  it("does not draw tracks when a day response fails", async () => {
    const open = new Date();
    const ok = isoOn(open, 10);
    const failing = isoOn(open, 14);
    const errorSpy = vi.spyOn(console, "error").mockImplementation(() => {});
    getDayView.mockImplementation(async (date: string) => {
      if (date === failing) throw new Error("day unavailable");
      return dayResponse(date, [
        planBlock("done", true, [track([plate(12, 70)])]),
      ]);
    });

    try {
      renderCalendar({
        daysInfo: {
          [ok]: dayInfo(1),
          [failing]: dayInfo(4, true),
        },
      });

      await waitFor(() => {
        expect(
          screen.getByTestId(`calendar-cell-${ok}`).querySelector("[data-pip='completed']"),
        ).toBeTruthy();
      });
      await waitFor(() => {
        expect(requestedDates()).toContain(failing);
      });

      const failedCell = screen.getByTestId(`calendar-cell-${failing}`);
      expect(failedCell.querySelector("[data-pip='completed']")).toBeNull();
      expect(failedCell.querySelector("[data-pip='planned']")).toBeNull();
      expect(failedCell.textContent).not.toMatch(/КП/);
      expect(failedCell.textContent).not.toMatch(/4 дор/);
      fireEvent.focus(screen.getByTestId(`calendar-day-surface-${failing}`));
      expect(screen.getByRole("tooltip").textContent).not.toMatch(/свободно сейчас|из 3/);
    } finally {
      errorSpy.mockRestore();
    }
  });

  it("requests occupied days after the month changes", async () => {
    const open = new Date();
    const currentOccupied = isoOn(open, 10);
    const currentEmpty = isoOn(open, 11);
    const next = new Date(open.getFullYear(), open.getMonth() + 1, 1);
    const nextOccupied = isoOn(next, 8);
    const nextEmpty = isoOn(next, 9);
    getDayView.mockImplementation(async (date: string) => {
      if (date === currentOccupied) {
        return dayResponse(date, [
          planBlock("done", true, [track([plate(12, 70)])]),
        ]);
      }
      if (date === nextOccupied) {
        return dayResponse(date, [
          planBlock("open", false, [track([plate(9, 12)])]),
        ]);
      }
      return emptyDay(date);
    });

    renderCalendar({
      daysInfo: {
        [currentOccupied]: dayInfo(1),
        [currentEmpty]: dayInfo(0),
        [nextOccupied]: dayInfo(1),
        [nextEmpty]: dayInfo(0, true),
      },
    });

    await waitFor(() => {
      expect(
        screen
          .getByTestId(`calendar-cell-${currentOccupied}`)
          .querySelector("[data-pip='completed']"),
      ).toBeTruthy();
    });
    expect(requestedDates()).not.toContain(nextOccupied);
    expect(requestedDates()).not.toContain(currentEmpty);

    fireEvent.click(screen.getByRole("button", { name: "Месяц →" }));

    await waitFor(() => {
      expect(
        screen.getByTestId(`calendar-cell-${nextOccupied}`).querySelector("[data-pip='planned']"),
      ).toBeTruthy();
    });
    expect(screen.queryByTestId(`calendar-cell-${currentOccupied}`)).not.toBeInTheDocument();
    const dates = new Set(requestedDates());
    expect(dates.has(nextOccupied)).toBe(true);
    expect(dates.has(nextEmpty)).toBe(false);
    expect(dates.has(currentEmpty)).toBe(false);
  });
});
