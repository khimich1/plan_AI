import { act, cleanup, renderHook } from "@testing-library/react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ApiError } from "@/shared/lib/apiError";
import { buildLaunchBasket, launchCellPreview, tailReadRange } from "@/features/production/lib/launchBasket";
import { productionKeys } from "@/features/production/hooks/useProductionQueries";
import type { KpCandidateItem } from "@/features/production/types/production";
import { useCreatePlanWizardState } from "./useCreatePlanWizardState";

const { mockPost, mockRefetch, mockBuildMutate, mockInvalidateQueries } = vi.hoisted(() => ({
  mockPost: vi.fn(),
  mockRefetch: vi.fn(),
  mockBuildMutate: vi.fn(),
  mockInvalidateQueries: vi.fn(),
}));

vi.mock("@/shared/api/httpClient", () => ({
  httpClient: {
    post: (...args: unknown[]) => mockPost(...args),
  },
}));

vi.mock("@tanstack/react-query", async (importOriginal) => {
  const actual = await importOriginal<typeof import("@tanstack/react-query")>();
  return {
    ...actual,
    useQueryClient: () => ({
      invalidateQueries: mockInvalidateQueries,
    }),
  };
});

const calendar = {
  holidays: [] as string[],
  extraWorkdays: [] as string[],
  today: "2026-09-01",
};

describe("buildLaunchBasket", () => {
  it("fills working days from the tail through the launch date and compares meters", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-12",
      freeSlots: {
        "2026-09-08": 2,
        "2026-09-09": 0,
        "2026-09-10": 8,
        "2026-09-12": 3,
        "2026-09-13": 3,
      },
      openDays: [],
      ...calendar,
      holidays: ["2026-09-11"],
      earlyMeters: 202,
    });

    expect(basket.fillTargets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-10", tracks: 5 },
    ]);
    expect(basket.starts).toBe(true);
    expect(basket.fits).toBe(true);
  });

  it("does not invent slots for a working day missing from the tail read", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-10",
      freeSlots: {
        "2026-09-08": 2,
        "2026-09-10": 1,
      },
      openDays: [],
      ...calendar,
      earlyMeters: 0,
    });

    expect(basket.fillTargets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-10", tracks: 1 },
    ]);
  });

  it("does not invent tracks when the tail read is empty", () => {
    const basket = buildLaunchBasket({
      tailDay: null,
      launchDate: "2026-09-04",
      freeSlots: {},
      openDays: [],
      ...calendar,
      earlyMeters: 101,
    });

    expect(basket.fillTargets).toEqual([]);
    expect(basket.starts).toBe(false);
  });

  it("does not fit when early-date meters need more slots than the basket", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-08",
      freeSlots: { "2026-09-08": 1 },
      openDays: [],
      ...calendar,
      earlyMeters: 202,
    });

    expect(basket.fits).toBe(false);
  });

  it("includes an extra workday and skips a plain weekend", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-12",
      launchDate: "2026-09-13",
      freeSlots: { "2026-09-12": 2, "2026-09-13": 2 },
      openDays: [],
      ...calendar,
      extraWorkdays: ["2026-09-12"],
      earlyMeters: 0,
    });

    expect(basket.fillTargets).toEqual([{ date: "2026-09-12", tracks: 2 }]);
  });

  it("does not open days before the tail when the launch date is earlier", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-10",
      launchDate: "2026-09-08",
      freeSlots: { "2026-09-08": 3, "2026-09-09": 3, "2026-09-10": 3 },
      openDays: ["2026-09-08", "2026-09-09", "2026-09-10"],
      ...calendar,
      earlyMeters: 10,
    });

    expect(basket.fillTargets).toEqual([]);
    expect(basket.starts).toBe(false);
    expect(basket.fits).toBe(false);
  });

  it("starts on the next working day using only slots the read returned", () => {
    const basket = buildLaunchBasket({
      tailDay: null,
      launchDate: "2026-09-04",
      freeSlots: {
        "2026-09-02": 3,
        "2026-09-03": 2,
        "2026-09-04": 1,
      },
      openDays: [],
      ...calendar,
      earlyMeters: 101,
    });

    expect(basket.fillTargets).toEqual([
      { date: "2026-09-02", tracks: 3 },
      { date: "2026-09-03", tracks: 2 },
      { date: "2026-09-04", tracks: 1 },
    ]);
    expect(basket.fits).toBe(true);
  });

  it("asks the read to reach the launch date and previews volume without KP names", () => {
    expect(tailReadRange("2026-09-01", "2026-11-20", [], [], [])).toEqual({
      since: "2026-09-02",
      until: "2026-11-20",
    });
    expect(tailReadRange("2026-09-01", null, ["2026-09-03", "2026-09-08"], [], [])).toEqual({
      since: "2026-09-02",
      until: "2026-09-08",
    });
    expect(tailReadRange("2026-09-01", null, [], [], [])).toEqual({
      since: null,
      until: null,
    });

    const preview = launchCellPreview(
      buildLaunchBasket({
        tailDay: "2026-09-08",
        launchDate: "2026-09-08",
        freeSlots: { "2026-09-08": 1 },
        openDays: [],
        ...calendar,
        earlyMeters: 101,
      }),
    );
    expect(preview).toEqual({
      "2026-09-08": { volumeTracks: 1, fits: true },
    });
    expect(JSON.stringify(preview)).not.toMatch(/КП/);
  });

  it("keeps only already open days from the tail when no column date exists", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: null,
      freeSlots: {
        "2026-09-07": 3,
        "2026-09-08": 2,
        "2026-09-09": 4,
        "2026-09-10": 3,
      },
      openDays: ["2026-09-07", "2026-09-09"],
      ...calendar,
      earlyMeters: 700,
    });

    expect(basket.fillTargets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-09", tracks: 4 },
    ]);
    expect(basket.fits).toBe(false);
  });

  it("includes working days between the tail and the early date", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-07",
      launchDate: "2026-09-09",
      freeSlots: {
        "2026-09-07": 1,
        "2026-09-08": 2,
        "2026-09-09": 3,
      },
      openDays: [],
      ...calendar,
      earlyMeters: 10,
    });

    expect(basket.fillTargets).toEqual([
      { date: "2026-09-07", tracks: 1 },
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-09", tracks: 3 },
    ]);
  });

  it("paints one ceil of early and undated meters, not a ceil per KP", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-10",
      freeSlots: { "2026-09-08": 4, "2026-09-09": 2, "2026-09-10": 2, "2026-09-15": 3 },
      openDays: [],
      ...calendar,
      earlyMeters: 50,
      undatedMeters: 50,
    });
    const preview = launchCellPreview(basket);

    expect(preview).toEqual({
      "2026-09-08": { volumeTracks: 1, fits: true },
    });
    expect(preview["2026-09-15"]).toBeUndefined();
    expect(basket.fits).toBe(true);
  });

  it("caps the preview at each day's slots and ignores undated meters for fits", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-09",
      freeSlots: { "2026-09-08": 2, "2026-09-09": 2 },
      openDays: [],
      ...calendar,
      earlyMeters: 50,
      undatedMeters: 200,
    });

    expect(basket.fits).toBe(true);
    expect(launchCellPreview(basket)).toEqual({
      "2026-09-08": { volumeTracks: 2, fits: true },
      "2026-09-09": { volumeTracks: 1, fits: true },
    });
  });

  it("gives zero preview tracks when early and undated meters are zero", () => {
    const preview = launchCellPreview(
      buildLaunchBasket({
        tailDay: "2026-09-08",
        launchDate: "2026-09-08",
        freeSlots: { "2026-09-08": 3 },
        openDays: [],
        ...calendar,
        earlyMeters: 0,
        undatedMeters: 0,
      }),
    );

    expect(Object.values(preview).reduce((sum, cell) => sum + cell.volumeTracks, 0)).toBe(0);
  });

  it("drops days between the tail and a start mark that is not later than the early date", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-07",
      launchDate: "2026-09-10",
      startDay: "2026-09-09",
      freeSlots: {
        "2026-09-07": 2,
        "2026-09-08": 2,
        "2026-09-09": 2,
        "2026-09-10": 1,
      },
      openDays: [],
      ...calendar,
      earlyMeters: 10,
    });

    expect(basket.fillTargets).toEqual([
      { date: "2026-09-09", tracks: 2 },
      { date: "2026-09-10", tracks: 1 },
    ]);
    expect(basket.tailTopUp).toBe(false);
  });

  it("keeps only the marked day when the start is after the early date", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-07",
      launchDate: "2026-09-09",
      startDay: "2026-09-11",
      freeSlots: {
        "2026-09-07": 3,
        "2026-09-08": 3,
        "2026-09-09": 3,
        "2026-09-10": 3,
        "2026-09-11": 1,
        "2026-09-14": 3,
      },
      openDays: [],
      ...calendar,
      earlyMeters: 50,
    });

    expect(basket.fillTargets).toEqual([{ date: "2026-09-11", tracks: 1 }]);
    expect(basket.fits).toBe(true);
    expect(launchCellPreview(basket)).toEqual({
      "2026-09-11": { volumeTracks: 1, fits: true },
    });
  });

  it("judges fits by the marked day alone when that day is past the early date", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-07",
      launchDate: "2026-09-09",
      startDay: "2026-09-11",
      freeSlots: { "2026-09-07": 5, "2026-09-09": 5, "2026-09-11": 1 },
      openDays: [],
      ...calendar,
      earlyMeters: 202,
    });

    expect(basket.fillTargets).toEqual([{ date: "2026-09-11", tracks: 1 }]);
    expect(basket.fits).toBe(false);
  });

  it("does not let a start mark change the open-day basket when no column date exists", () => {
    const input = {
      tailDay: "2026-09-08",
      launchDate: null,
      freeSlots: {
        "2026-09-08": 2,
        "2026-09-09": 4,
        "2026-09-10": 3,
      },
      openDays: ["2026-09-09"],
      ...calendar,
      earlyMeters: 0,
      undatedMeters: 101,
    };
    const without = buildLaunchBasket(input);
    const withMark = buildLaunchBasket({ ...input, startDay: "2026-09-10" });

    expect(withMark.fillTargets).toEqual(without.fillTargets);
    expect(withMark.fillTargets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-09", tracks: 4 },
    ]);
    expect(launchCellPreview(withMark)).toEqual({
      "2026-09-08": { volumeTracks: 1, fits: true },
    });
  });

  it("ignores a start before the tail, on a weekend, on a holiday, or on capacity 0", () => {
    const base = {
      tailDay: "2026-09-08",
      launchDate: "2026-09-10",
      freeSlots: {
        "2026-09-07": 3,
        "2026-09-08": 2,
        "2026-09-09": 2,
        "2026-09-10": 2,
        "2026-09-11": 2,
        "2026-09-12": 2,
      },
      openDays: [],
      ...calendar,
      earlyMeters: 10,
    };
    const fromTail = buildLaunchBasket(base).fillTargets;

    expect(buildLaunchBasket({ ...base, startDay: "2026-09-07" }).fillTargets).toEqual(fromTail);
    expect(buildLaunchBasket({ ...base, startDay: "2026-09-12" }).fillTargets).toEqual(fromTail);
    expect(
      buildLaunchBasket({
        ...base,
        startDay: "2026-09-11",
        holidays: ["2026-09-11"],
      }).fillTargets,
    ).toEqual(fromTail);
    const zeroCapacity = buildLaunchBasket({
      ...base,
      startDay: "2026-09-09",
      dayCapacity: { "2026-09-09": 0 },
      earlyMeters: 505,
    });
    expect(zeroCapacity.fillTargets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-10", tracks: 2 },
    ]);
    expect(zeroCapacity.fillTargets.map((item) => item.date)).not.toContain("2026-09-09");
    expect(launchCellPreview(zeroCapacity)["2026-09-09"]).toBeUndefined();
    expect(zeroCapacity.fits).toBe(false);
    expect(buildLaunchBasket({ ...base, earlyMeters: 505 }).fits).toBe(true);
    const onTail = buildLaunchBasket({ ...base, startDay: "2026-09-08" });
    expect(onTail.fillTargets).toEqual(fromTail);
    expect(onTail.tailTopUp).toBeNull();
  });

  it("applies a full working day as the start and does not invent a free slot", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-10",
      startDay: "2026-09-09",
      freeSlots: { "2026-09-08": 2, "2026-09-09": 0, "2026-09-10": 3 },
      dayCapacity: { "2026-09-09": 3 },
      openDays: [],
      ...calendar,
      earlyMeters: 10,
    });

    expect(basket.fillTargets).toEqual([{ date: "2026-09-10", tracks: 3 }]);
  });

  it("does not invent slots for a start day missing from the tail read", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-10",
      startDay: "2026-09-09",
      freeSlots: { "2026-09-08": 2, "2026-09-10": 1 },
      openDays: [],
      ...calendar,
      earlyMeters: 10,
    });

    expect(basket.fillTargets).toEqual([{ date: "2026-09-10", tracks: 1 }]);
  });

  it("accepts an extra workday as the start", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-14",
      startDay: "2026-09-12",
      freeSlots: {
        "2026-09-08": 2,
        "2026-09-12": 2,
        "2026-09-14": 1,
      },
      openDays: [],
      ...calendar,
      extraWorkdays: ["2026-09-12"],
      earlyMeters: 10,
    });

    expect(basket.fillTargets).toEqual([
      { date: "2026-09-12", tracks: 2 },
      { date: "2026-09-14", tracks: 1 },
    ]);
  });

  it("extends the read only until a start that is later than the early date", () => {
    expect(tailReadRange("2026-09-01", "2026-09-10", [], [], [], "2026-09-15")).toEqual({
      since: "2026-09-02",
      until: "2026-09-15",
    });
    expect(tailReadRange("2026-09-01", "2026-09-10", [], [], [], "2026-09-09")).toEqual({
      since: "2026-09-02",
      until: "2026-09-10",
    });
  });

  it("does not add a rescue or fallback slot beyond the free slots", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-08",
      launchDate: "2026-09-08",
      freeSlots: { "2026-09-08": 2 },
      openDays: [],
      ...calendar,
      earlyMeters: 10,
    });

    expect(basket.fillTargets).toEqual([{ date: "2026-09-08", tracks: 2 }]);
    expect(basket.tailTopUp).toBeNull();
  });

  it("does not start when the open-day basket is empty", () => {
    const basket = buildLaunchBasket({
      tailDay: "2026-09-12",
      launchDate: null,
      freeSlots: { "2026-09-12": 3 },
      openDays: ["2026-09-12"],
      ...calendar,
      earlyMeters: 0,
    });

    expect(basket.fillTargets).toEqual([]);
    expect(basket.starts).toBe(false);
  });
});

const mockUseGlobalCalendarQuery = vi.fn();
const mockUsePlansListQuery = vi.fn();
const mockUseKpCandidatesQuery = vi.fn();
const mockUseTailReadQuery = vi.fn();
const mockUseWorkCalendarQuery = vi.fn();

vi.mock("@/features/production/hooks/useProductionQueries", async (importOriginal) => {
  const actual = await importOriginal<
    typeof import("@/features/production/hooks/useProductionQueries")
  >();
  return {
    productionKeys: actual.productionKeys,
    useGlobalCalendarQuery: () => mockUseGlobalCalendarQuery(),
    usePlansListQuery: () => mockUsePlansListQuery(),
    useKpCandidatesQuery: () => mockUseKpCandidatesQuery(),
    useBuildPlanMutation: () => ({
      mutate: mockBuildMutate,
      isPending: false,
      isSuccess: false,
      isError: false,
      error: null,
    }),
    useAnalyzeSubstratesMutation: () => ({
      mutate: vi.fn(),
      reset: vi.fn(),
      isPending: false,
      isSuccess: false,
      isError: false,
      error: null,
    }),
    useTailReadQuery: (range?: { since?: string | null; until?: string | null }) =>
      mockUseTailReadQuery(range),
    useWorkCalendarQuery: () => mockUseWorkCalendarQuery(),
  };
});

vi.mock("@/features/production/hooks/useSgpQueries", () => ({
  useSgpFreePlatesQuery: () => ({ data: { items: [], count: 0 }, isLoading: false }),
}));

function candidate(
  kpId: number,
  promised: string | null,
  meters: number,
): KpCandidateItem {
  return {
    kp_id: kpId,
    customer_name: `Клиент ${kpId}`,
    creation_date: "2026-08-01",
    execution_terms: "",
    total_plates: 1,
    completed_plates: 0,
    completion_pct: 0,
    in_plan_pct: 0,
    total_length_m: meters,
    plates: [
      {
        id: kpId * 10,
        plate_name: "ПБ",
        length_m: meters,
        width_m: 1.2,
        load_class: 800,
        qty: 1,
      },
    ],
    promise: promised
      ? {
          promised_date: promised,
          week_start: "2026-09-07",
          status: "active",
          tracks: 1,
        }
      : null,
  };
}

describe("useCreatePlanWizardState launch basket", () => {
  const early = candidate(12, "2026-09-10", 50);
  const later = candidate(15, "2026-09-20", 80);
  const undated = candidate(20, null, 90);

  beforeEach(() => {
    mockUseGlobalCalendarQuery.mockReturnValue({
      data: {
        days_info: {
          "2026-09-08": { occupied: 1, max: 5, completed: false, day_number: 1 },
          "2026-09-09": { occupied: 0, max: 5, completed: false, day_number: 2 },
        },
      },
      isLoading: false,
    });
    mockUsePlansListQuery.mockReturnValue({
      data: { plans: [], active_plan_id: "plan-active" },
      isLoading: false,
    });
    mockUseKpCandidatesQuery.mockReturnValue({
      data: { items: [early, later, undated] },
      isLoading: false,
    });
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: "plan-new",
        version: 4,
        tail_day: "2026-09-08",
        free_slots: {
          "2026-09-08": 2,
          "2026-09-09": 3,
          "2026-09-10": 3,
          "2026-09-11": 3,
        },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    mockUseWorkCalendarQuery.mockReturnValue({
      data: { extra_holidays: [], extra_workdays: [] },
      isLoading: false,
    });
  });

  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("builds one basket up to the earliest marked date and leaves the rest marked", () => {
    const { result } = renderHook(() => useCreatePlanWizardState({}));

    act(() => {
      result.current.toggleKp(early);
      result.current.toggleKp(later);
      result.current.toggleKp(undated);
    });

    expect(result.current.launchFillTargets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-09", tracks: 3 },
      { date: "2026-09-10", tracks: 3 },
    ]);
    expect(result.current.launchFits).toBe(true);
    expect(result.current.launchStarts).toBe(true);
    expect(result.current.selectedPlatesByKp[15]).toEqual([150]);
    expect(result.current.selectedPlatesByKp[20]).toEqual([200]);
    expect(result.current.launchFillTargets?.some((item) => item.date > "2026-09-10")).toBe(
      false,
    );
  });

  it("does not move the basket end for a KP without a date and does not count its meters", () => {
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: "plan-new",
        version: 4,
        tail_day: "2026-09-10",
        free_slots: { "2026-09-10": 1 },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    const { result } = renderHook(() => useCreatePlanWizardState({}));

    act(() => {
      result.current.toggleKp(early);
      result.current.toggleKp(undated);
    });

    expect(result.current.launchFillTargets).toEqual([{ date: "2026-09-10", tracks: 1 }]);
    expect(result.current.launchFits).toBe(true);
  });

  it("launches one append with the basket, the read plan and desc", async () => {
    const skipped = candidate(7, "2026-09-01", 10);
    mockUseKpCandidatesQuery.mockReturnValue({
      data: { items: [skipped, early, later, undated] },
      isLoading: false,
    });
    mockPost.mockResolvedValue({
      status: "needs_tail_answer",
      tail: {
        date: "2026-09-08",
        track_index: 0,
        length_m: 90,
        gap_m: 11,
        plates_count: 1,
      },
    });
    const { result } = renderHook(() => useCreatePlanWizardState({}));

    act(() => {
      result.current.toggleKp(early);
      result.current.toggleKp(later);
      result.current.toggleKp(undated);
    });

    expect(result.current.launchWarnings).toEqual([
      "Не отмечено КП №7, срок 01.09. Запустить без него?",
      "КП №20, срок не задан",
    ]);
    expect(result.current.laterMarkedLabel).toContain("20.09.2026");
    expect(result.current.canLaunch).toBe(true);
    expect(result.current.substrateOrphanWarning).toBe(false);

    act(() => {
      result.current.setFilterMethod("all");
    });

    await act(async () => {
      await result.current.launch();
    });

    expect(mockBuildMutate).not.toHaveBeenCalled();
    expect(mockPost).toHaveBeenCalledTimes(1);
    const [url, raw] = mockPost.mock.calls[0];
    expect(url).toBe("/api/v1/production/plans/plan-new/append");
    expect(url).not.toContain("plan-active");
    const body = JSON.parse(raw as string);
    expect(body.layout_reinforcement_order).toBe("desc");
    expect(body.filter_method).toBe("kp");
    expect(body.expected_version).toBe(4);
    expect(body.fill_targets).toEqual(result.current.launchFillTargets);
    expect(body.selected_kp_ids).toEqual(expect.arrayContaining([12, 20]));
    expect(body.selected_kp_ids).not.toContain(15);
    expect(body.selected_kp_ids).not.toContain(7);
    expect(body.tail_top_up).toBeNull();
    expect(body).not.toHaveProperty("active_plan_id");
    expect(body).not.toHaveProperty("token");
    expect(body).not.toHaveProperty("confirm");
    expect(body).not.toHaveProperty("start_day");
    expect(Object.keys(body).sort()).toEqual(
      [
        "expected_version",
        "fill_targets",
        "filter_method",
        "layout_reinforcement_order",
        "selected_kp_ids",
        "selected_plate_qty",
        "tail_top_up",
      ].sort(),
    );
    expect(result.current.selectedPlatesByKp[15]).toEqual([150]);
    expect(result.current.appendDialog?.status).toBe("needs_tail_answer");
    expect(mockRefetch).toHaveBeenCalled();
  });

  it("starts the first plan when the read has none and confirms into append", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date(2026, 8, 1, 12, 0, 0));
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: null,
        version: null,
        tail_day: null,
        free_slots: { "2026-09-10": 3 },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    mockPost
      .mockResolvedValueOnce({
        status: "needs_confirm",
        plan_id: "plan-first",
        version: 1,
        not_fit: { plates: 1 },
        top_up: { moved_plates: 0 },
      })
      .mockResolvedValueOnce({ status: "written", plan: { version: 2 } });
    try {
      const { result } = renderHook(() => useCreatePlanWizardState({}));
      act(() => {
        result.current.toggleKp(early);
      });

      expect(result.current.canLaunch).toBe(true);

      await act(async () => {
        await result.current.launch();
      });

      expect(mockBuildMutate).not.toHaveBeenCalled();
      expect(mockPost).toHaveBeenCalledTimes(1);
      const [url, raw] = mockPost.mock.calls[0];
      expect(url).toBe("/api/v1/production/plans/start");
      const body = JSON.parse(raw as string);
      expect(body).not.toHaveProperty("expected_version");
      expect(body.tail_top_up).toBe(false);
      expect(body.layout_reinforcement_order).toBe("desc");
      expect(body.filter_method).toBe("kp");
      expect(body.fill_targets).toEqual(result.current.launchFillTargets);
      expect(body.selected_kp_ids).toEqual([12]);
      expect(result.current.appendDialog).toMatchObject({
        status: "needs_confirm",
        notFitPlates: 1,
        movedPlates: 0,
      });

      await act(async () => {
        await result.current.confirmAppend();
      });

      const [confirmUrl, confirmRaw] = mockPost.mock.calls[1];
      expect(confirmUrl).toBe("/api/v1/production/plans/plan-first/append");
      const confirmBody = JSON.parse(confirmRaw as string);
      expect(confirmBody.expected_version).toBe(1);
      expect(confirmBody.confirm).toEqual({ not_fit_plates: 1, moved_plates: 0 });
      expect(confirmBody).not.toHaveProperty("token");
      expect(mockBuildMutate).not.toHaveBeenCalled();
    } finally {
      vi.useRealTimers();
    }
  });

  it("shows a start error in appendError", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date(2026, 8, 1, 12, 0, 0));
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: null,
        version: null,
        tail_day: null,
        free_slots: { "2026-09-10": 3 },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    mockPost.mockRejectedValue(new ApiError("bad", 422, "Нет плит."));
    try {
      const { result } = renderHook(() => useCreatePlanWizardState({}));
      act(() => {
        result.current.toggleKp(early);
      });

      await act(async () => {
        await result.current.launch();
      });

      expect(mockPost.mock.calls[0][0]).toBe("/api/v1/production/plans/start");
      expect(mockBuildMutate).not.toHaveBeenCalled();
      expect(result.current.appendDialog).toBeNull();
      expect(result.current.appendError).toBe("Нет плит.");
    } finally {
      vi.useRealTimers();
    }
  });

  it("does not write when the version is already different and repeats the read", async () => {
    mockPost.mockRejectedValue(
      new ApiError("conflict", 409, "План изменён", "plan_version_conflict"),
    );
    const { result } = renderHook(() => useCreatePlanWizardState({}));
    act(() => {
      result.current.toggleKp(early);
    });

    await act(async () => {
      await result.current.launch();
    });

    expect(mockBuildMutate).not.toHaveBeenCalled();
    expect(result.current.appendDialog).toBeNull();
    expect(result.current.appendError).toBeNull();
    expect(mockRefetch).toHaveBeenCalled();
    expect(result.current.selectedPlatesByKp[12]).toEqual([120]);
  });

  it("shows an append error other than a version conflict and does not write", async () => {
    mockPost.mockRejectedValue(
      new ApiError("bad", 422, "Дата слота раньше последнего дня плана."),
    );
    const onCreated = vi.fn();
    const { result } = renderHook(() => useCreatePlanWizardState({ onCreated }));
    act(() => {
      result.current.toggleKp(early);
    });

    await act(async () => {
      await result.current.launch();
    });

    expect(onCreated).not.toHaveBeenCalled();
    expect(mockBuildMutate).not.toHaveBeenCalled();
    expect(result.current.appendDialog).toBeNull();
    expect(result.current.selectedPlatesByKp[12]).toEqual([120]);
    expect(result.current.appendError).toBe("Дата слота раньше последнего дня плана.");
  });

  it("shows a network failure and does not write", async () => {
    mockPost.mockRejectedValue(new TypeError("Failed to fetch"));
    const onCreated = vi.fn();
    const { result } = renderHook(() => useCreatePlanWizardState({ onCreated }));
    act(() => {
      result.current.toggleKp(early);
    });

    await act(async () => {
      await result.current.launch();
    });

    expect(onCreated).not.toHaveBeenCalled();
    expect(result.current.selectedPlatesByKp[12]).toEqual([120]);
    expect(result.current.appendError).toMatch(/Сервер недоступен/);
  });

  it("warns about free days between the tail and the start and still launches", async () => {
    const skipped = candidate(7, "2026-09-01", 10);
    mockUseKpCandidatesQuery.mockReturnValue({
      data: { items: [skipped, early, later, undated] },
      isLoading: false,
    });
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: "plan-new",
        version: 4,
        tail_day: "2026-09-08",
        free_slots: {
          "2026-09-08": 2,
          "2026-09-09": 3,
          "2026-09-10": 0,
          "2026-09-11": 3,
        },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    mockPost.mockResolvedValue({ status: "written", plan: { version: 5 } });
    const { result } = renderHook(() => useCreatePlanWizardState({ startDay: "2026-09-11" }));

    act(() => {
      result.current.toggleKp(early);
      result.current.toggleKp(later);
    });

    expect(result.current.launchFillTargets).toEqual([{ date: "2026-09-11", tracks: 3 }]);
    expect(result.current.launchDates).toEqual(["2026-09-11"]);
    expect(result.current.launchPreview["2026-09-09"]).toBeUndefined();
    expect(result.current.launchPreview["2026-09-10"]).toBeUndefined();
    expect(result.current.launchWarnings).toEqual(
      expect.arrayContaining([
        "Не отмечено КП №7, срок 01.09. Запустить без него?",
        "Между хвостом и днём старта есть свободные дни. Этот запуск их не заливает.",
        "День старта позже самой ранней даты отмеченных КП. В корзину входит только выбранный день.",
      ]),
    );
    expect(result.current.canLaunch).toBe(true);

    await act(async () => {
      await result.current.launch();
    });

    const urls = mockPost.mock.calls.map((call) => String(call[0]));
    expect(urls).toEqual(["/api/v1/production/plans/plan-new/append"]);
    expect(urls.join(" ")).not.toMatch(/promise/i);
    expect(mockBuildMutate).not.toHaveBeenCalled();
  });

  it("does not call a missing read day free and ignores a weekend gap", () => {
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: "plan-new",
        version: 4,
        tail_day: "2026-09-11",
        free_slots: {
          "2026-09-11": 2,
          "2026-09-12": 3,
          "2026-09-13": 3,
          "2026-09-14": 2,
        },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    const monday = candidate(14, "2026-09-14", 40);
    mockUseKpCandidatesQuery.mockReturnValue({
      data: { items: [monday] },
      isLoading: false,
    });
    const { result } = renderHook(() => useCreatePlanWizardState({ startDay: "2026-09-14" }));

    act(() => {
      result.current.toggleKp(monday);
    });

    expect(result.current.launchWarnings).not.toEqual(
      expect.arrayContaining([expect.stringMatching(/свободные дни/)]),
    );
    expect(result.current.canLaunch).toBe(true);
  });

  it("does not warn about a gap day the tail read did not return", () => {
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: "plan-new",
        version: 4,
        tail_day: "2026-09-08",
        free_slots: {
          "2026-09-08": 2,
          "2026-09-10": 3,
        },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    const { result } = renderHook(() => useCreatePlanWizardState({ startDay: "2026-09-10" }));

    act(() => {
      result.current.toggleKp(early);
    });

    expect(result.current.launchFillTargets).toEqual([{ date: "2026-09-10", tracks: 3 }]);
    expect(result.current.launchWarnings).toEqual([]);
    expect(result.current.canLaunch).toBe(true);
  });

  it("tells the master the calendar is later than the deadline", () => {
    const beforeTail = candidate(8, "2026-09-08", 40);
    mockUseKpCandidatesQuery.mockReturnValue({
      data: { items: [beforeTail] },
      isLoading: false,
    });
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: "plan-new",
        version: 4,
        tail_day: "2026-09-10",
        free_slots: { "2026-09-10": 2 },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    const { result } = renderHook(() => useCreatePlanWizardState({}));
    act(() => {
      result.current.toggleKp(beforeTail);
    });

    expect(result.current.launchHold).toBe("Календарь позже срока");
    expect(result.current.canLaunch).toBe(false);
    expect(result.current.launchStarts).toBe(false);
  });

  it("does not start and names the missing deadline when the calendar is empty", () => {
    mockUseGlobalCalendarQuery.mockReturnValue({
      data: {
        days_info: {
          "2026-09-08": { occupied: 1, max: 5, completed: false, day_number: 1 },
        },
      },
      isLoading: false,
    });
    mockUseTailReadQuery.mockReturnValue({
      data: { plan_id: null, version: null, tail_day: null, free_slots: {} },
      isLoading: false,
      refetch: mockRefetch,
    });
    const { result } = renderHook(() => useCreatePlanWizardState({}));
    act(() => {
      result.current.toggleKp(undated);
    });

    expect(result.current.launchHold).toBe("У отмеченных нет срока");
    expect(result.current.canLaunch).toBe(false);
    expect(result.current.launchStarts).toBe(false);
  });

  it("asks the tail read to cover the launch date", () => {
    const { result } = renderHook(() => useCreatePlanWizardState({}));
    act(() => {
      result.current.toggleKp(early);
    });

    expect(mockUseTailReadQuery).toHaveBeenCalledWith(
      expect.objectContaining({ until: "2026-09-10" }),
    );
    expect(result.current.launchPreview).toEqual({
      "2026-09-08": { volumeTracks: 1, fits: true },
    });
    expect(result.current.launchDates).toEqual(["2026-09-08", "2026-09-09", "2026-09-10"]);
  });

  it("does not preview until a KP is marked", () => {
    const { result } = renderHook(() => useCreatePlanWizardState({}));

    expect(result.current.launchPreview).toEqual({});
    expect(result.current.launchDates).toEqual([]);
  });

  it("spreads one ceil of the early date plus an undated KP and does not move the end", () => {
    const { result } = renderHook(() => useCreatePlanWizardState({}));

    act(() => {
      result.current.toggleKp(early);
      result.current.toggleKp(undated);
    });

    expect(result.current.launchFillTargets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-09", tracks: 3 },
      { date: "2026-09-10", tracks: 3 },
    ]);
    expect(result.current.launchFits).toBe(true);
    expect(result.current.launchPreview).toEqual({
      "2026-09-08": { volumeTracks: 2, fits: true },
    });
    expect(result.current.launchDates).toEqual(["2026-09-08", "2026-09-09", "2026-09-10"]);
    expect(Object.keys(result.current.launchPreview)).not.toEqual(result.current.launchDates);
  });

  it("keeps tail_top_up null and still asks about the tail when the start mark is the tail day", async () => {
    mockPost.mockResolvedValue({
      status: "needs_tail_answer",
      tail: { date: "2026-09-08", length_m: 90, gap_m: 11, plates_count: 1 },
    });
    const { result } = renderHook(() => useCreatePlanWizardState({ startDay: "2026-09-08" }));

    act(() => {
      result.current.toggleKp(early);
    });

    const targets = result.current.launchFillTargets;
    await act(async () => {
      await result.current.launch();
    });

    const body = JSON.parse(mockPost.mock.calls[0][1] as string);
    expect(body.tail_top_up).toBeNull();
    expect(body.fill_targets).toEqual(targets);
    expect(body.fill_targets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-09", tracks: 3 },
      { date: "2026-09-10", tracks: 3 },
    ]);
    expect(body).not.toHaveProperty("start_day");
    expect(result.current.appendDialog?.status).toBe("needs_tail_answer");
    expect(mockBuildMutate).not.toHaveBeenCalled();
  });

  it("sends tail_top_up false and only the marked day when the start is the early date", async () => {
    mockPost.mockResolvedValue({ status: "written", plan: { version: 5 } });
    const { result } = renderHook(() => useCreatePlanWizardState({ startDay: "2026-09-10" }));

    act(() => {
      result.current.toggleKp(early);
    });

    expect(result.current.launchFillTargets).toEqual([{ date: "2026-09-10", tracks: 3 }]);
    expect(result.current.launchDates).toEqual(["2026-09-10"]);
    expect(result.current.launchDates).not.toContain("2026-09-08");
    expect(result.current.launchDates).not.toContain("2026-09-09");
    expect(result.current.canLaunch).toBe(true);

    await act(async () => {
      await result.current.launch();
    });

    const [url, raw] = mockPost.mock.calls[0];
    expect(url).toBe("/api/v1/production/plans/plan-new/append");
    const body = JSON.parse(raw as string);
    expect(body.tail_top_up).toBe(false);
    expect(body.fill_targets).toEqual([{ date: "2026-09-10", tracks: 3 }]);
    expect(result.current.appendDialog).toBeNull();
    expect(body.layout_reinforcement_order).toBe("desc");
    expect(body.filter_method).toBe("kp");
    expect(body.expected_version).toBe(4);
    expect(body).not.toHaveProperty("active_plan_id");
    expect(body).not.toHaveProperty("token");
    expect(body).not.toHaveProperty("start_day");
    expect(Object.keys(body).sort()).toEqual(
      [
        "expected_version",
        "fill_targets",
        "filter_method",
        "layout_reinforcement_order",
        "selected_kp_ids",
        "selected_plate_qty",
        "tail_top_up",
      ].sort(),
    );
    expect(mockBuildMutate).not.toHaveBeenCalled();
  });

  it("drops a marked day once the shown capacity is 0 and does not launch it", async () => {
    mockPost.mockResolvedValue({ status: "written", plan: { version: 5 } });
    const { result } = renderHook(() =>
      useCreatePlanWizardState({
        startDay: "2026-09-09",
        dayCapacity: { "2026-09-09": 0 },
      }),
    );

    act(() => {
      result.current.toggleKp(early);
    });

    expect(result.current.launchFillTargets).toEqual([
      { date: "2026-09-08", tracks: 2 },
      { date: "2026-09-10", tracks: 3 },
    ]);
    expect(result.current.launchPreview["2026-09-09"]).toBeUndefined();
    expect(result.current.launchFits).toBe(true);

    await act(async () => {
      await result.current.launch();
    });

    const body = JSON.parse(mockPost.mock.calls[0][1] as string);
    expect(body.fill_targets.map((item: { date: string }) => item.date)).not.toContain(
      "2026-09-09",
    );
  });

  it("asks the tail read to reach a start later than the early date", () => {
    const { result } = renderHook(() => useCreatePlanWizardState({ startDay: "2026-09-15" }));

    act(() => {
      result.current.toggleKp(early);
    });

    expect(mockUseTailReadQuery).toHaveBeenCalledWith(
      expect.objectContaining({ until: "2026-09-15" }),
    );
    expect(result.current.launchFillTargets).toEqual([]);
    expect(result.current.launchDates).toEqual([]);
    expect(result.current.launchStarts).toBe(false);
  });

  it("asks about the tail, then writes only the shown preview", async () => {
    mockPost
      .mockResolvedValueOnce({
        status: "needs_tail_answer",
        tail: {
          date: "2026-09-08",
          track_index: 0,
          length_m: 90,
          gap_m: 11,
          plates_count: 1,
        },
      })
      .mockResolvedValueOnce({
        status: "needs_confirm",
        not_fit: { plates: 2, tracks: 1, by_kp: [] },
        top_up: { moved_plates: 0, moved_m: 0, tail_length_after_m: 90 },
        top_up_skipped_reason:
          "На месте хвоста появилась дорожка РЕСКЬЮ, допись в неё не делается.",
      })
      .mockResolvedValueOnce({ status: "written", plan: { version: 5 } });
    const onCreated = vi.fn();
    const { result } = renderHook(() => useCreatePlanWizardState({ onCreated }));
    act(() => {
      result.current.toggleKp(early);
    });

    await act(async () => {
      await result.current.launch();
    });
    expect(result.current.appendDialog?.status).toBe("needs_tail_answer");

    await act(async () => {
      await result.current.answerTail(true);
    });
    expect(result.current.appendDialog).toMatchObject({
      status: "needs_confirm",
      notFitPlates: 2,
      movedPlates: 0,
      skippedReason:
        "На месте хвоста появилась дорожка РЕСКЬЮ, допись в неё не делается.",
    });
    expect(result.current.launchWarnings.join(" ")).not.toMatch(/РЕСКЬЮ|FALLBACK/);
    expect(onCreated).not.toHaveBeenCalled();

    await act(async () => {
      await result.current.confirmAppend();
    });

    const confirmBody = JSON.parse(mockPost.mock.calls[2][1] as string);
    expect(confirmBody.confirm).toEqual({ not_fit_plates: 2, moved_plates: 0 });
    expect(confirmBody.tail_top_up).toBe(true);
    expect(confirmBody).not.toHaveProperty("token");
    expect(confirmBody.layout_reinforcement_order).toBe("desc");
    expect(mockPost).toHaveBeenCalledTimes(3);
    expect(mockBuildMutate).not.toHaveBeenCalled();
    expect(onCreated).toHaveBeenCalledTimes(1);
    expect(result.current.appendDialog).toBeNull();
  });

  it("keeps launch busy while the start request is in flight", async () => {
    let resolvePost: (value: unknown) => void = () => {};
    mockPost.mockImplementation(
      () =>
        new Promise((resolve) => {
          resolvePost = resolve;
        }),
    );
    const { result } = renderHook(() => useCreatePlanWizardState({}));
    act(() => {
      result.current.toggleKp(early);
    });
    expect(result.current.canLaunch).toBe(true);
    expect(result.current.appendPending).toBe(false);

    let flight: Promise<unknown> = Promise.resolve();
    act(() => {
      flight = result.current.launch();
    });
    expect(result.current.appendPending).toBe(true);
    expect(result.current.canLaunch).toBe(false);

    await act(async () => {
      resolvePost({ status: "written", plan_id: "plan-new", version: 5 });
      await flight;
    });
    expect(result.current.appendPending).toBe(false);
  });

  it("invalidates production queries after a written start", async () => {
    for (const key of [
      productionKeys.calendar(),
      productionKeys.plans(),
      productionKeys.day("2026-09-10"),
      productionKeys.tailRead(null, null),
    ]) {
      expect(key.slice(0, productionKeys.all.length)).toEqual([...productionKeys.all]);
    }

    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date(2026, 8, 1, 12, 0, 0));
    mockUseTailReadQuery.mockReturnValue({
      data: {
        plan_id: null,
        version: null,
        tail_day: null,
        free_slots: { "2026-09-10": 3 },
      },
      isLoading: false,
      refetch: mockRefetch,
    });
    mockPost.mockResolvedValue({ status: "written", plan_id: "plan-first", version: 1 });
    try {
      const { result } = renderHook(() => useCreatePlanWizardState({}));
      act(() => {
        result.current.toggleKp(early);
      });

      await act(async () => {
        await result.current.launch();
      });

      expect(mockPost.mock.calls[0][0]).toBe("/api/v1/production/plans/start");
      expect(mockInvalidateQueries).toHaveBeenCalledTimes(1);
      expect(mockInvalidateQueries).toHaveBeenCalledWith({ queryKey: productionKeys.all });
    } finally {
      vi.useRealTimers();
    }
  });

  it("invalidates production queries only after a written append", async () => {
    mockPost
      .mockResolvedValueOnce({
        status: "needs_tail_answer",
        tail: { date: "2026-09-08", length_m: 90, gap_m: 11, plates_count: 1 },
      })
      .mockResolvedValueOnce({
        status: "needs_confirm",
        not_fit: { plates: 1 },
        top_up: { moved_plates: 0 },
      })
      .mockResolvedValueOnce({ status: "written", plan_id: "plan-new", version: 5 });

    const { result } = renderHook(() => useCreatePlanWizardState({}));
    act(() => {
      result.current.toggleKp(early);
    });

    await act(async () => {
      await result.current.launch();
    });
    expect(mockPost.mock.calls[0][0]).toBe("/api/v1/production/plans/plan-new/append");
    expect(result.current.appendDialog?.status).toBe("needs_tail_answer");
    expect(mockInvalidateQueries).not.toHaveBeenCalled();

    await act(async () => {
      await result.current.answerTail(false);
    });
    expect(result.current.appendDialog?.status).toBe("needs_confirm");
    expect(mockInvalidateQueries).not.toHaveBeenCalled();

    await act(async () => {
      await result.current.confirmAppend();
    });
    expect(mockPost.mock.calls[2][0]).toBe("/api/v1/production/plans/plan-new/append");
    expect(mockInvalidateQueries).toHaveBeenCalledTimes(1);
    expect(mockInvalidateQueries).toHaveBeenCalledWith({ queryKey: productionKeys.all });
  });

  it("does not append from the old day-basket wizard", async () => {
    const fillRequest = [{ date: "2026-09-10", tracks: 2 }];
    const { result } = renderHook(() => useCreatePlanWizardState({ fillRequest }));
    act(() => {
      result.current.toggleKp(early);
    });

    await act(async () => {
      await result.current.launch();
    });

    expect(mockPost).not.toHaveBeenCalled();
    expect(result.current.canLaunch).toBe(false);
    expect(result.current.launchPreview).toEqual({});
    expect(result.current.launchDates).toEqual([]);
  });
});
