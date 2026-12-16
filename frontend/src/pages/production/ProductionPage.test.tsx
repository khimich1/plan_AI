import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import { cleanup, render, screen, waitFor } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { MemoryRouter } from "react-router";
import { ProductionPage } from "@/pages/production/ProductionPage";

const { idleQuery, idleMutation } = vi.hoisted(() => {
  const idleQuery = {
    data: {
      days_info: {},
      items: [],
      plans: [],
      extra_holidays: [],
      extra_workdays: [],
      capacity: {},
    },
    isLoading: false,
    isError: false,
    error: null,
  };
  const idleMutation = () => ({
    mutate: vi.fn(),
    mutateAsync: vi.fn(),
    reset: vi.fn(),
    isPending: false,
    isError: false,
    isSuccess: false,
    error: null,
  });
  return { idleQuery, idleMutation };
});

vi.mock("@/features/production/hooks/useProductionQueries", () => ({
  useGlobalCalendarQuery: () => idleQuery,
  useWorkCalendarQuery: () => idleQuery,
  useDayCapacityQuery: () => idleQuery,
  useSaveDayCapacityMutation: idleMutation,
  useDayViewQuery: () => idleQuery,
  usePlansListQuery: () => idleQuery,
  useKpCandidatesQuery: () => idleQuery,
  useCompleteDayMutation: idleMutation,
  useDeleteTrackMutation: idleMutation,
  useDayDocumentMutation: idleMutation,
  useAnalyzeSubstratesMutation: idleMutation,
  useBuildPlanMutation: idleMutation,
  useTailReadQuery: () => ({
    data: { plan_id: null, version: null, tail_day: null, free_slots: {} },
    isLoading: false,
    isError: false,
    error: null,
    refetch: vi.fn(),
  }),
}));

vi.mock("@/features/production/hooks/useSgpQueries", () => ({
  useSgpFreePlatesQuery: () => idleQuery,
}));

describe("ProductionPage", () => {
  afterEach(() => {
    cleanup();
  });

  it("shows the calendar without a brush, a day basket, or the paint-first hint", async () => {
    const client = new QueryClient({
      defaultOptions: { queries: { retry: false } },
    });
    render(
      <QueryClientProvider client={client}>
        <MemoryRouter initialEntries={["/?tab=calendar"]}>
          <ProductionPage />
        </MemoryRouter>
      </QueryClientProvider>,
    );

    expect(screen.queryByText("Сначала выберите дни на календаре.")).not.toBeInTheDocument();
    expect(screen.queryByLabelText("Пресет дорожек кисти")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /Дозаполнить/ })).not.toBeInTheDocument();
    expect(screen.queryByRole("tab", { name: "Ёмкость" })).not.toBeInTheDocument();
    await waitFor(() => {
      expect(screen.getByRole("heading", { name: "Календарный план" })).toBeInTheDocument();
    });
    expect(screen.getByRole("tab", { name: /Календарный план/ })).toHaveAttribute(
      "aria-selected",
      "true",
    );
  });
});
