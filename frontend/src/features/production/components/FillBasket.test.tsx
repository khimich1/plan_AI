import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import { cleanup, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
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
  useTailReadQuery: () => idleQuery,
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

describe("day basket and brush on the master calendar", () => {
  afterEach(() => {
    cleanup();
  });

  it("does not show Дозаполнить or the brush preset", () => {
    const client = new QueryClient({
      defaultOptions: { queries: { retry: false } },
    });
    render(
      <QueryClientProvider client={client}>
        <GlobalCalendarView />
      </QueryClientProvider>,
    );

    expect(screen.queryByRole("button", { name: /Дозаполнить/ })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /Начать планирование/ })).not.toBeInTheDocument();
    expect(screen.queryByLabelText("Пресет дорожек кисти")).not.toBeInTheDocument();
  });
});
