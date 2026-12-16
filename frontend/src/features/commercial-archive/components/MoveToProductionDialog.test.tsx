import { afterEach, describe, expect, it, vi } from "vitest";
import { cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import type { ReactNode } from "react";
import { MoveToProductionDialog } from "@/features/commercial-archive/components/MoveToProductionDialog";
import { PromiseShiftDialog } from "@/features/commercial-archive/components/PromiseShiftDialog";
import type { PourDay, PromiseHold, PromiseNoRoom, PromiseQuote } from "@/features/factory-capacity/api/promiseQuote";
import type { ProductionCompanion } from "@/features/commercial-archive/types/archive";
import { ApiError } from "@/shared/lib/apiError";

afterEach(() => {
  cleanup();
  quoteState.isPending = false;
  quoteState.isError = false;
  quoteState.error = null;
  quoteState.data = sampleQuote;
  holdState.data = null;
  holdState.isPending = false;
  companionsState.data = [];
  previewState.data = undefined;
  previewState.isPending = false;
  previewState.isError = false;
  previewState.error = null;
  createHoldMutate.mockReset();
  releaseMutate.mockReset();
  moveMutate.mockReset();
  rescheduleMutate.mockReset();
});

const sampleQuote: PromiseQuote = {
  tracks: 2,
  solo_days: 1,
  solo_date: "2026-09-04",
  solo_week_end_date: "2026-09-06",
  earliest_start_week: "2026-08-31",
  first_pour_date: "2026-09-03",
  first_pour_free: 3,
  window: {
    from_week: "2026-08-31",
    to_week: "2026-08-31",
    promised_date: "2026-09-04",
  },
  weeks: [
    {
      week_start: "2026-08-31",
      workdays: 2,
      capacity: 6,
      planned: 0,
      promised: 0,
      held: 1,
      free: 6,
    },
  ],
  knob: 3,
  occupancy: { "2026-09-03": 0 },
  pour_days: [
    { date: "2026-09-03", tracks: 2 },
    { date: "2026-09-04", tracks: 2 },
  ],
};

const quoteState = {
  isPending: false,
  isError: false,
  error: null as Error | null,
  data: sampleQuote as PromiseQuote | undefined,
};

const sampleHold: PromiseHold = {
  id: 7,
  kp_id: 42,
  kind: "hold",
  status: "active",
  tracks_total: 2,
  promised_date: "2026-09-04",
  expires_at: "2026-09-03T23:59:59",
  created_by: "alice",
  created_at: "2026-09-03T12:00:00",
  allocations: [{ week_start: "2026-08-31", tracks: 2 }],
};

const holdState = {
  data: null as PromiseHold | null,
  isPending: false,
};

const companionsState = {
  data: [] as ProductionCompanion[],
  isPending: false,
};

const previewState = {
  data: undefined as {
    tracks: number;
    solo_date: string | null;
    pour_days?: PourDay[];
  } | undefined,
  isPending: false,
  isError: false,
  error: null as Error | null,
};

const createHoldMutate = vi.fn();
const releaseMutate = vi.fn();
const moveMutate = vi.fn();
const rescheduleMutate = vi.fn();

const noRoom = (overrides: Partial<PromiseNoRoom> = {}): ApiError => {
  const body: PromiseNoRoom = {
    code: "promise_no_room",
    requested_date: "2026-11-26",
    earliest_date: "2026-12-01",
    blocker: "Мешает: КП A (пт 27.11)",
    far_warning: false,
    far_weeks: 4,
    ...overrides,
  };
  return new ApiError("Нет места на эту дату.", 409, "Нет места на эту дату.", body.code, body);
};

vi.mock("@/features/commercial-archive/hooks/useArchiveQueries", () => ({
  archiveKeys: {
    companions: (kpId: number) => ["archive", "production-companions", kpId],
  },
  useMoveToProductionMutation: () => ({
    mutateAsync: moveMutate,
    isPending: false,
    isError: false,
    error: null,
    reset: vi.fn(),
  }),
  useProductionCompanionsQuery: () => companionsState,
  useProductionCompanyPreviewQuery: () => previewState,
}));

vi.mock("@/features/factory-capacity/api/promiseQuote", async () => {
  const actual = await vi.importActual<typeof import("@/features/factory-capacity/api/promiseQuote")>(
    "@/features/factory-capacity/api/promiseQuote",
  );
  return {
    ...actual,
    usePromiseQuoteQuery: () => quoteState,
    usePromiseHoldQuery: () => holdState,
    useCreatePromiseHoldMutation: () => ({
      mutateAsync: createHoldMutate,
      isPending: false,
      isError: false,
      error: null,
      reset: vi.fn(),
    }),
    useReleasePromiseHoldMutation: () => ({
      mutate: releaseMutate,
      isPending: false,
    }),
    usePromiseWeekOccupantsQuery: () => ({
      isPending: false,
      isError: false,
      error: null,
      data: { week_start: "2026-08-31", planned: 0, occupants: [] },
    }),
    useReschedulePromiseMutation: () => ({
      mutateAsync: rescheduleMutate,
      isPending: false,
      isError: false,
      error: null,
      reset: vi.fn(),
    }),
  };
});

const wrap = (ui: ReactNode) => {
  const client = new QueryClient({ defaultOptions: { queries: { retry: false } } });
  const view = render(<QueryClientProvider client={client}>{ui}</QueryClientProvider>);
  return {
    ...view,
    rerender(next: ReactNode) {
      view.rerender(<QueryClientProvider client={client}>{next}</QueryClientProvider>);
    },
  };
};

describe("MoveToProductionDialog capacity gate", () => {
  it("keeps manufacturing terms field for archive → production", () => {
    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    expect(screen.getByText("Срок выполнения")).toBeInTheDocument();
    expect(screen.getByRole("button", { name: /Перевести в производство/i })).toBeInTheDocument();
  });

  it("shows quote and pour-day grid instead of the yellow band", () => {
    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    const block = screen.getByTestId("promise-quote-block");
    expect(block).toHaveTextContent("~2 дорожек");
    expect(block).toHaveTextContent("КП №42: 2");
    expect(block).toHaveTextContent(/Обещать к 4\.09/);
    expect(block).toHaveTextContent(/Начало:\s*3\.09\s*·\s*остаток 3 дор\./);
    expect(block).toHaveTextContent(/Если только его:\s*4\.09/);
    expect(block).toHaveTextContent(/Соло \+ до конца недели:\s*6\.09/);
    expect(block).toHaveTextContent("дата клиенту 4.09");
    const grid = screen.getByTestId("promise-pour-days");
    expect(grid).toHaveTextContent("3.09 – 4.09");
    expect(grid).toHaveTextContent("условная заливка");
    expect(screen.getByTestId("promise-pour-day-2026-09-03")).toHaveTextContent("2");
    expect(screen.getByTestId("promise-pour-day-2026-09-04")).toHaveTextContent("2");
    expect(grid).not.toHaveTextContent("дата клиенту");
    expect(screen.queryByTestId("promise-window-band")).not.toBeInTheDocument();
    expect(screen.queryByTestId("promise-week-strip")).not.toBeInTheDocument();
    expect(screen.queryByText(/Оценка производства/)).not.toBeInTheDocument();
    expect(
      block.compareDocumentPosition(grid) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
  });

  it("prefills the pour end, not the week-end, when the card has none", () => {
    quoteState.data = {
      ...sampleQuote,
      solo_date: "2026-01-07",
      solo_week_end_date: "2026-01-08",
      window: { ...sampleQuote.window, promised_date: "2026-01-08" },
    };

    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);

    expect(screen.getByRole("textbox")).toHaveValue("07.01.2026");
    const block = screen.getByTestId("promise-quote-block");
    expect(block).toHaveTextContent("Обещать к 7.01");
    expect(block).toHaveTextContent("дата клиенту 7.01");
    expect(block).toHaveTextContent("Соло + до конца недели: 8.01");
    expect(screen.getByRole("textbox")).not.toHaveValue("08.01.2026");
  });

  it("does not block submit on capacity-snapshot; period calendar is already open", () => {
    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    expect(screen.queryByText(/нужно \+8 дорожек/)).not.toBeInTheDocument();
    expect(screen.queryByTestId("factory-capacity-panel")).not.toBeInTheDocument();
    expect(screen.queryByTestId("factory-mini-calendar")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /^Ёмкость$/i })).not.toBeInTheDocument();
    const submit = screen.getByRole("button", { name: /Перевести в производство/i });
    expect(submit).toBeEnabled();

    expect(screen.getByText("Ёмкость завода")).toBeInTheDocument();
    expect(screen.getByTestId("promise-period-calendar")).toBeInTheDocument();
    expect(screen.getByTestId("promise-week-occupants")).toBeInTheDocument();
    expect(screen.getByTestId("promise-knob-settings")).toBeInTheDocument();
    expect(screen.queryByTestId("promise-week-strip")).not.toBeInTheDocument();
    expect(screen.queryByTestId("factory-mini-calendar")).not.toBeInTheDocument();
    expect(screen.queryByTestId("factory-capacity-panel")).not.toBeInTheDocument();
    expect(screen.getByRole("button", { name: /Закрепить срок/i })).toBeEnabled();
  });

  it("shows a short capacity status while the quote is loading", () => {
    quoteState.isPending = true;
    quoteState.data = undefined;

    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);

    expect(screen.getByText("Считаю загрузку завода…")).toBeInTheDocument();
    expect(screen.getByText("Считаю срок по корзинам…")).toBeInTheDocument();
    expect(screen.queryByTestId("promise-period-calendar")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /^Ёмкость$/i })).not.toBeInTheDocument();
  });

  it("shows occupancy error instead of an empty quote", () => {
    quoteState.isError = true;
    quoteState.error = new Error("Недоступна занятость плана — котировка остановлена (fail-closed).");
    quoteState.data = undefined;

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    expect(screen.getByText(/Недоступна занятость плана/)).toBeInTheDocument();
    expect(screen.getByText("Календарь недоступен, пока нет котировки.")).toBeInTheDocument();
    expect(screen.queryByTestId("promise-period-calendar")).not.toBeInTheDocument();
    expect(screen.queryByTestId("promise-quote-block")).not.toBeInTheDocument();
    expect(screen.queryByTestId("promise-week-strip")).not.toBeInTheDocument();
    expect(screen.queryByTestId("promise-window-band")).not.toBeInTheDocument();
  });

  it("Esc closes the capacity column and the form together", () => {
    const onClose = vi.fn();
    const view = wrap(
      <MoveToProductionDialog
        open
        onClose={onClose}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    expect(screen.getByText("Ёмкость завода")).toBeInTheDocument();
    expect(screen.getByRole("button", { name: /Перевести в производство/i })).toBeInTheDocument();

    fireEvent.keyDown(window, { key: "Escape" });

    expect(onClose).toHaveBeenCalledTimes(1);
    view.rerender(
      <MoveToProductionDialog open={false} onClose={onClose} kpId={42} initialExecutionTerms="20.03.2026" />,
    );
    expect(screen.queryByText("Ёмкость завода")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /Перевести в производство/i })).not.toBeInTheDocument();
  });

  it("closes the whole scene from the form close button and the backdrop", () => {
    const onClose = vi.fn();
    wrap(
      <MoveToProductionDialog
        open
        onClose={onClose}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    expect(screen.getAllByRole("button", { name: "Закрыть" })).toHaveLength(1);
    fireEvent.click(screen.getByRole("button", { name: "Закрыть" }));
    fireEvent.click(screen.getByRole("dialog"));

    expect(onClose).toHaveBeenCalledTimes(2);
    expect(screen.getByText("Ёмкость завода")).toBeInTheDocument();
  });
});

describe("MoveToProductionDialog promise hold", () => {
  it("shows Закрепить срок when quote is loaded", () => {
    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);

    expect(screen.getByRole("button", { name: /Закрепить срок/i })).toBeEnabled();
    expect(screen.queryByTestId("promise-hold-locked")).not.toBeInTheDocument();
  });

  it("creates a hold via Закрепить срок", async () => {
    createHoldMutate.mockResolvedValue(sampleHold);

    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);
    fireEvent.click(screen.getByRole("button", { name: /Закрепить срок/i }));

    expect(createHoldMutate).toHaveBeenCalledWith({
      kpId: 42,
      executionTerms: "04.09.2026",
    });
  });

  it("shows срок закреплён до сегодня when hold is active", () => {
    holdState.data = sampleHold;

    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);

    expect(screen.getByTestId("promise-hold-locked")).toHaveTextContent("Срок закреплён до сегодня");
    expect(screen.getByTestId("promise-hold-locked")).toHaveAttribute("title", "Закрепил: alice");
    expect(screen.getByRole("button", { name: /Закрепить срок/i })).toBeDisabled();
  });

  it("moves to production from an active hold without re-entering the date", async () => {
    holdState.data = sampleHold;
    moveMutate.mockResolvedValue({ kp_id: 42 });

    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);

    expect(screen.getByRole("textbox")).toHaveValue("04.09.2026");
    const submit = screen.getByRole("button", { name: /Перевести в производство/i });
    expect(submit).toBeEnabled();
    fireEvent.click(submit);

    expect(moveMutate).toHaveBeenCalledWith({
      kpId: 42,
      executionTerms: "04.09.2026",
      kpIds: [],
    });
  });

  it("does not show week-strip cards in the dialog after the pour grid", () => {
    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);
    expect(screen.getByTestId("promise-pour-days")).toBeInTheDocument();
    expect(screen.queryByTestId("promise-window-band")).not.toBeInTheDocument();
    expect(screen.queryByTestId("promise-week-strip")).not.toBeInTheDocument();
  });

  it("clicking a calendar day selects the week and does not change execution terms", () => {
    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    const field = screen.getByRole("textbox");
    expect(field).toHaveValue("20.03.2026");
    fireEvent.click(screen.getByTestId("promise-cal-day-2026-09-04"));
    expect(field).toHaveValue("20.03.2026");
    expect(screen.getByTestId("promise-week-day-line")).toHaveTextContent("4.09: свободно 3");
    expect(screen.getByTestId("promise-week-free")).toHaveTextContent("Свободно: 6 из 6");
  });

  it("opens the later field month in Ёмкость even past quote weeks", () => {
    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2027"
      />,
    );

    expect(screen.getByTestId("promise-period-calendar")).toHaveTextContent("март 2027");
  });
});

const shiftDialog = () => screen.getByTestId("promise-shift-dialog");

describe("MoveToProductionDialog confirmation", () => {
  it("shows the 409 dialog, repeats the same request, and leaves the date on cancel", async () => {
    const onClose = vi.fn();
    moveMutate.mockRejectedValueOnce(noRoom());

    wrap(
      <MoveToProductionDialog
        open
        onClose={onClose}
        kpId={42}
        initialExecutionTerms="26.11.2026"
      />,
    );

    fireEvent.click(screen.getByRole("button", { name: /Перевести в производство/i }));
    expect(await screen.findByTestId("promise-shift-dialog")).toBeInTheDocument();
    expect(shiftDialog()).toHaveTextContent("Мешает: КП A (пт 27.11)");
    expect(shiftDialog().textContent?.match(/Мешает/g)).toHaveLength(1);
    expect(shiftDialog()).toHaveTextContent("вт 1.12");
    expect(shiftDialog().textContent ?? "").not.toMatch(/хвост|пул/i);
    expect(screen.queryByRole("button", { name: /пятниц/i })).not.toBeInTheDocument();
    expect(screen.queryByText(/влезает, запас/i)).not.toBeInTheDocument();
    expect(screen.queryByText(/в очереди/i)).not.toBeInTheDocument();
    expect(screen.getByRole("textbox")).toHaveValue("26.11.2026");

    fireEvent.click(within(shiftDialog()).getByRole("button", { name: "Отмена" }));
    expect(moveMutate).toHaveBeenCalledTimes(1);
    expect(screen.getByRole("textbox")).toHaveValue("26.11.2026");
    expect(screen.queryByTestId("promise-shift-dialog")).not.toBeInTheDocument();
    expect(onClose).not.toHaveBeenCalled();

    moveMutate.mockRejectedValueOnce(noRoom());
    fireEvent.click(screen.getByRole("button", { name: /Перевести в производство/i }));
    expect(await screen.findByTestId("promise-shift-dialog")).toBeInTheDocument();
    moveMutate.mockResolvedValueOnce({ kp_id: 42 });
    fireEvent.click(within(shiftDialog()).getByRole("button", { name: "Поставить" }));

    expect(moveMutate).toHaveBeenLastCalledWith({
      kpId: 42,
      executionTerms: "01.12.2026",
      kpIds: [],
    });
    expect(rescheduleMutate).not.toHaveBeenCalled();
  });

  it("Esc closes only the date confirmation and leaves the scene open", async () => {
    const onClose = vi.fn();
    moveMutate.mockRejectedValueOnce(noRoom());

    wrap(
      <MoveToProductionDialog
        open
        onClose={onClose}
        kpId={42}
        initialExecutionTerms="26.11.2026"
      />,
    );

    fireEvent.click(screen.getByRole("button", { name: /Перевести в производство/i }));
    expect(await screen.findByTestId("promise-shift-dialog")).toBeInTheDocument();

    fireEvent.keyDown(window, { key: "Escape" });

    expect(onClose).not.toHaveBeenCalled();
    expect(screen.queryByTestId("promise-shift-dialog")).not.toBeInTheDocument();
    expect(screen.getByText("Ёмкость завода")).toBeInTheDocument();
    expect(screen.getByRole("button", { name: /Перевести в производство/i })).toBeInTheDocument();
  });

  it("keeps the button when the offered date is far and replaces it after another 409", async () => {
    moveMutate
      .mockRejectedValueOnce(
        noRoom({
          earliest_date: "2027-01-15",
          far_warning: true,
        }),
      )
      .mockRejectedValueOnce(
        noRoom({
          requested_date: "2027-01-15",
          earliest_date: "2027-01-22",
          blocker: "Мешает: КП B (пт 22.01)",
          far_warning: true,
        }),
      );

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="26.11.2026"
      />,
    );

    fireEvent.click(screen.getByRole("button", { name: /Перевести в производство/i }));
    expect(await screen.findByTestId("promise-shift-dialog")).toHaveTextContent("завод сильно загружен");
    expect(screen.getByRole("button", { name: "Поставить" })).toBeEnabled();

    fireEvent.click(within(shiftDialog()).getByRole("button", { name: "Поставить" }));
    expect(await screen.findByText("Мешает: КП B (пт 22.01)")).toBeInTheDocument();
    expect(shiftDialog()).toHaveTextContent("пт 22.01");
    expect(moveMutate).toHaveBeenNthCalledWith(2, {
      kpId: 42,
      executionTerms: "15.01.2027",
      kpIds: [],
    });
    expect(screen.getByRole("textbox")).toHaveValue("26.11.2026");
  });

  it("offers Monday 7.12 for Saturday 5.12 and does not write the Saturday", async () => {
    moveMutate.mockRejectedValueOnce(
      noRoom({
        requested_date: "2026-12-05",
        earliest_date: "2026-12-07",
        blocker: null,
      }),
    );

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="05.12.2026"
      />,
    );

    fireEvent.click(screen.getByRole("button", { name: /Перевести в производство/i }));
    expect(await screen.findByTestId("promise-shift-dialog")).toHaveTextContent(
      "Этот день выходной, праздник или без ёмкости.",
    );
    expect(shiftDialog()).toHaveTextContent("пн 7.12");
    expect(shiftDialog()).not.toHaveTextContent("сб 5.12");
    expect(screen.getByRole("textbox")).toHaveValue("05.12.2026");

    moveMutate.mockResolvedValueOnce({ kp_id: 42 });
    fireEvent.click(within(shiftDialog()).getByRole("button", { name: "Поставить" }));
    expect(moveMutate).toHaveBeenLastCalledWith({
      kpId: 42,
      executionTerms: "07.12.2026",
      kpIds: [],
    });
    expect(moveMutate.mock.calls.map((call) => call[0].executionTerms)).not.toContain("04.12.2026");
  });

  it("uses the same dialog after a KP edit and cancel changes nothing", () => {
    const onPlace = vi.fn();
    const onCancel = vi.fn();
    const check: PromiseNoRoom = {
      earliest_date: "2026-12-07",
      blocker: "Мешает: КП A (пт 27.11)",
      far_warning: false,
      far_weeks: 4,
    };

    render(<PromiseShiftDialog open shift={check} onPlace={onPlace} onCancel={onCancel} />);

    expect(screen.getByTestId("promise-shift-dialog")).toHaveTextContent("Мешает: КП A (пт 27.11)");
    expect(screen.getByTestId("promise-shift-dialog")).toHaveTextContent("пн 7.12");
    expect(screen.getByRole("button", { name: "Поставить" })).toBeEnabled();
    expect(screen.queryByRole("button", { name: /пятниц/i })).not.toBeInTheDocument();
    fireEvent.click(screen.getByRole("button", { name: "Отмена" }));
    expect(onCancel).toHaveBeenCalledTimes(1);
    expect(onPlace).not.toHaveBeenCalled();
  });
});

const plateCompanion = (
  kpId: number,
  locked: boolean,
): ProductionCompanion => ({
  kp_id: kpId,
  customer_name: `Клиент ${kpId}`,
  order_number_1c: `СЧ-${kpId}`,
  tracks: 1,
  locked,
});

describe("MoveToProductionDialog company", () => {
  it("keeps the open offer checked and moves only that number", () => {
    companionsState.data = [plateCompanion(42, true), plateCompanion(7, false)];
    moveMutate.mockResolvedValue({ kp_id: 42 });

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    const openBox = screen.getByRole("checkbox", { name: "КП №42" });
    expect(openBox).toBeChecked();
    expect(openBox).toBeDisabled();
    expect(screen.getByRole("button", { name: /Закрепить срок/i })).toBeEnabled();
    fireEvent.click(screen.getByRole("button", { name: /Перевести в производство/i }));
    expect(moveMutate).toHaveBeenCalledWith({
      kpId: 42,
      executionTerms: "20.03.2026",
      kpIds: [],
    });
  });

  it("does not overwrite a card date and shows the joint pour day beside it", () => {
    companionsState.data = [plateCompanion(42, true), plateCompanion(7, false)];
    previewState.data = { tracks: 4, solo_date: "2026-09-07" };

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    fireEvent.click(screen.getByRole("checkbox", { name: "КП №7" }));

    expect(screen.getByRole("textbox")).toHaveValue("20.03.2026");
    expect(screen.getByTestId("joint-pour-day")).toHaveTextContent("Совместная заливка: 7.09");
    expect(screen.getByTestId("promise-quote-block")).toHaveTextContent("Обещать к 7.09");
    expect(screen.getByTestId("promise-quote-block")).toHaveTextContent("Если только его: 4.09");
    expect(screen.getByRole("button", { name: /Закрепить срок/i })).toBeDisabled();
  });

  it("fills an empty field with the sum pour day", () => {
    companionsState.data = [plateCompanion(42, true), plateCompanion(7, false)];
    previewState.data = { tracks: 4, solo_date: "2026-09-07" };

    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);
    expect(screen.getByRole("textbox")).toHaveValue("04.09.2026");

    fireEvent.click(screen.getByRole("checkbox", { name: "КП №7" }));

    expect(screen.getByRole("textbox")).toHaveValue("07.09.2026");
    expect(screen.queryByTestId("joint-pour-day")).not.toBeInTheDocument();
  });

  it("does not overwrite a manual edit or a hold", () => {
    companionsState.data = [plateCompanion(42, true), plateCompanion(7, false)];
    previewState.data = { tracks: 4, solo_date: "2026-09-07" };

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );
    fireEvent.change(screen.getByRole("textbox"), { target: { value: "11.11.2026" } });
    fireEvent.click(screen.getByRole("checkbox", { name: "КП №7" }));
    expect(screen.getByRole("textbox")).toHaveValue("11.11.2026");
    expect(screen.getByTestId("joint-pour-day")).toBeInTheDocument();
  });

  it("sends the field date for the checked company and repeats it on Поставить", async () => {
    companionsState.data = [plateCompanion(42, true), plateCompanion(7, false)];
    previewState.data = { tracks: 4, solo_date: "2026-09-07" };
    moveMutate.mockRejectedValueOnce(noRoom());

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );
    fireEvent.click(screen.getByRole("checkbox", { name: "КП №7" }));
    fireEvent.click(screen.getByRole("button", { name: /Перевести в производство/i }));
    expect(await screen.findByTestId("promise-shift-dialog")).toBeInTheDocument();
    expect(moveMutate).toHaveBeenCalledWith({
      kpId: 42,
      executionTerms: "20.03.2026",
      kpIds: [7],
    });

    moveMutate.mockResolvedValueOnce({ kp_id: 42 });
    fireEvent.click(within(shiftDialog()).getByRole("button", { name: "Поставить" }));
    expect(moveMutate).toHaveBeenLastCalledWith({
      kpId: 42,
      executionTerms: "01.12.2026",
      kpIds: [7],
    });
  });

  it("shows a hold refusal in the dialog and does not open Поставить", async () => {
    createHoldMutate.mockRejectedValueOnce(noRoom());

    wrap(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);
    fireEvent.click(screen.getByRole("button", { name: /Закрепить срок/i }));

    expect(await screen.findByText(/Нет места на эту дату/)).toBeInTheDocument();
    expect(screen.queryByTestId("promise-shift-dialog")).not.toBeInTheDocument();
    expect(createHoldMutate).toHaveBeenCalledWith({
      kpId: 42,
      executionTerms: "04.09.2026",
    });
  });

  it("returns the field to the card after Снять when the manager did not edit it", () => {
    holdState.data = { ...sampleHold, promised_date: "2026-09-10" };
    const ui = (
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />
    );
    const view = wrap(ui);
    expect(screen.getByRole("textbox")).toHaveValue("10.09.2026");
    expect(screen.getByRole("button", { name: "Снять" })).toBeInTheDocument();

    fireEvent.click(screen.getByRole("button", { name: "Снять" }));
    expect(releaseMutate).toHaveBeenCalledWith(42);

    holdState.data = null;
    view.rerender(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );
    expect(screen.getByRole("textbox")).toHaveValue("20.03.2026");
  });

  it("returns an empty card to the current pour day after Снять", () => {
    holdState.data = { ...sampleHold, promised_date: "2026-09-10" };
    const ui = <MoveToProductionDialog open onClose={() => undefined} kpId={42} />;
    const view = wrap(ui);
    expect(screen.getByRole("textbox")).toHaveValue("10.09.2026");

    fireEvent.click(screen.getByRole("button", { name: "Снять" }));
    holdState.data = null;
    view.rerender(<MoveToProductionDialog open onClose={() => undefined} kpId={42} />);
    expect(screen.getByRole("textbox")).toHaveValue("04.09.2026");
  });

  it("does not block a card date when the selection pour day is null", () => {
    companionsState.data = [plateCompanion(42, true), plateCompanion(7, false)];
    previewState.data = { tracks: 50, solo_date: null };
    moveMutate.mockResolvedValue({ kp_id: 42 });

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );
    fireEvent.click(screen.getByRole("checkbox", { name: "КП №7" }));

    expect(screen.getByTestId("promise-quote-block")).toHaveTextContent("Обещать к —");
    expect(screen.getByTestId("promise-quote-block")).toHaveTextContent("дата клиенту —");
    expect(screen.getByTestId("promise-pour-days")).toHaveTextContent("не помещается");
    const submit = screen.getByRole("button", { name: /Перевести в производство/i });
    expect(submit).toBeEnabled();
    fireEvent.click(submit);
    expect(moveMutate).toHaveBeenCalledWith({
      kpId: 42,
      executionTerms: "20.03.2026",
      kpIds: [7],
    });
  });

  it("uses the preview pour grid and names who is included", () => {
    quoteState.data = {
      ...sampleQuote,
      tracks: 26,
      pour_days: [{ date: "2026-09-04", tracks: 26 }],
    };
    companionsState.data = [
      { kp_id: 10, customer_name: "А", order_number_1c: "1", tracks: 26, locked: true },
      { kp_id: 5, customer_name: "Б", order_number_1c: "2", tracks: 15, locked: false },
    ];
    previewState.data = {
      tracks: 41,
      solo_date: "2026-09-07",
      pour_days: [
        { date: "2026-09-03", tracks: 3 },
        { date: "2026-09-04", tracks: 0 },
        { date: "2026-09-07", tracks: 2 },
      ],
    };

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={10}
        initialExecutionTerms="20.03.2026"
      />,
    );

    expect(screen.getByTestId("promise-tracks-head")).toHaveTextContent("~26 дорожек · КП №10: 26");
    fireEvent.click(screen.getByRole("checkbox", { name: "КП №5" }));

    const block = screen.getByTestId("promise-quote-block");
    const grid = screen.getByTestId("promise-pour-days");
    const list = screen.getByTestId("production-companions");
    const field = screen.getByText("Срок выполнения");
    expect(screen.getByTestId("promise-tracks-head")).toHaveTextContent(
      "~41 дорожек · КП №10: 26 + КП №5: 15",
    );
    expect(block).toHaveTextContent("Обещать к 7.09");
    expect(grid).toHaveTextContent("3.09 – 7.09");
    expect(grid).toHaveTextContent("условная заливка");
    expect(screen.getByTestId("promise-pour-day-2026-09-03")).toHaveTextContent("3");
    expect(screen.getByTestId("promise-pour-day-2026-09-07")).toHaveTextContent("2");
    expect(screen.queryByTestId("promise-pour-day-2026-09-04")).not.toBeInTheDocument();
    expect(screen.queryByTestId("promise-pour-day-2026-09-05")).not.toBeInTheDocument();
    expect(screen.queryByTestId("promise-pour-day-2026-09-06")).not.toBeInTheDocument();
    expect(screen.getByRole("textbox")).toHaveValue("20.03.2026");
    expect(screen.queryByTestId("promise-window-band")).not.toBeInTheDocument();
    expect(block.compareDocumentPosition(grid) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
    expect(grid.compareDocumentPosition(list) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
    expect(list.compareDocumentPosition(field) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
  });

  it("keeps the pour grid when the execution field changes", () => {
    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "11.11.2026" } });

    expect(screen.getByRole("textbox")).toHaveValue("11.11.2026");
    expect(screen.getByTestId("promise-pour-day-2026-09-03")).toHaveTextContent("2");
    expect(screen.getByTestId("promise-pour-day-2026-09-04")).toHaveTextContent("2");
    expect(screen.getByTestId("promise-quote-block")).toHaveTextContent("Обещать к 4.09");
    expect(screen.getByTestId("promise-pour-days")).not.toHaveTextContent("11.11");
  });

  it("refreshes the companion list when the preview answers 400", () => {
    const spy = vi.spyOn(QueryClient.prototype, "invalidateQueries");
    previewState.isError = true;
    previewState.error = new ApiError("сосед", 400, "сосед");
    companionsState.data = [plateCompanion(42, true), plateCompanion(7, false)];

    wrap(
      <MoveToProductionDialog
        open
        onClose={() => undefined}
        kpId={42}
        initialExecutionTerms="20.03.2026"
      />,
    );
    fireEvent.click(screen.getByRole("checkbox", { name: "КП №7" }));

    expect(spy).toHaveBeenCalledWith({
      queryKey: ["archive", "production-companions", 42],
    });
    spy.mockRestore();
  });
});
