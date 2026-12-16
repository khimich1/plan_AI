import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import { fireEvent, render, screen, waitFor } from "@testing-library/react";
import type { ReactNode } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  useSaveDayCapacityMutation,
  useTailReadQuery,
} from "@/features/production/hooks/useProductionQueries";

const mocks = vi.hoisted(() => ({
  getTailRead: vi.fn(),
  saveDayCapacity: vi.fn(),
}));

vi.mock("@/features/production/api/productionApi", () => ({
  productionApi: {
    getTailRead: (...args: unknown[]) => mocks.getTailRead(...args),
    saveDayCapacity: (...args: unknown[]) => mocks.saveDayCapacity(...args),
  },
}));

const oldRead = {
  plan_id: "plan-1",
  version: 1,
  tail_day: "2026-09-08",
  free_slots: { "2026-09-09": 3 },
};

function Probe() {
  const read = useTailReadQuery();
  const save = useSaveDayCapacityMutation();
  return (
    <>
      <div data-testid="slots">{JSON.stringify(read.data?.free_slots ?? null)}</div>
      <button
        type="button"
        onClick={() => void save.mutate({ date: "2026-09-09", max_tracks: 0 })}
      >
        Сохранить
      </button>
    </>
  );
}

function renderProbe() {
  const client = new QueryClient({
    defaultOptions: { queries: { retry: false }, mutations: { retry: false } },
  });
  const wrapper = ({ children }: { children: ReactNode }) => (
    <QueryClientProvider client={client}>{children}</QueryClientProvider>
  );
  return render(<Probe />, { wrapper });
}

describe("useSaveDayCapacityMutation", () => {
  afterEach(() => {
    vi.clearAllMocks();
  });

  it("asks for a fresh tail read and does not keep the previous free slots", async () => {
    let releaseFresh: (value: typeof oldRead) => void = () => undefined;
    mocks.getTailRead
      .mockResolvedValueOnce(oldRead)
      .mockImplementationOnce(
        () =>
          new Promise<typeof oldRead>((resolve) => {
            releaseFresh = resolve;
          }),
      );
    mocks.saveDayCapacity.mockResolvedValue({ date: "2026-09-09", max_tracks: 0 });

    renderProbe();

    await waitFor(() => {
      expect(screen.getByTestId("slots")).toHaveTextContent('"2026-09-09":3');
    });

    fireEvent.click(screen.getByRole("button", { name: "Сохранить" }));

    await waitFor(() => {
      expect(screen.getByTestId("slots")).toHaveTextContent("null");
    });
    expect(mocks.getTailRead).toHaveBeenCalledTimes(2);

    releaseFresh({
      ...oldRead,
      free_slots: { "2026-09-09": 0 },
    });

    await waitFor(() => {
      expect(screen.getByTestId("slots")).toHaveTextContent('"2026-09-09":0');
    });
  });
});
