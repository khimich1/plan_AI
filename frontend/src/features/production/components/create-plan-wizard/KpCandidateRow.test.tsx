import { cleanup, render, screen, within } from "@testing-library/react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { KpCandidateRow } from "@/features/production/components/create-plan-wizard/KpCandidateRow";
import { sortCandidatesByDue } from "@/features/production/lib/dueColumn";
import type { KpCandidateItem } from "@/features/production/types/production";

const TODAY = new Date(2026, 7, 1);

function plate(lengthM: number, qty = 1) {
  return {
    id: 1,
    plate_name: "ПБ",
    length_m: lengthM,
    width_m: 1.2,
    load_class: 800,
    qty,
  };
}

function makeKp(overrides: Partial<KpCandidateItem> = {}): KpCandidateItem {
  return {
    kp_id: 12,
    customer_name: "Завод",
    creation_date: "01.08.2026",
    execution_terms: "",
    total_plates: 1,
    completed_plates: 0,
    completion_pct: 0,
    in_plan_pct: 0,
    total_length_m: 0,
    plates: [plate(70)],
    order_number_1c: null,
    has_delivery_batch: false,
    ...overrides,
  };
}

function renderRow(kp: KpCandidateItem, peers: KpCandidateItem[] = [kp]) {
  return render(
    <table>
      <tbody>
        <KpCandidateRow
          kp={kp}
          peers={peers}
          isExpanded={false}
          isChecked={false}
          isIndeterminate={false}
          selectedQty={0}
          totalQty={1}
          selectedIds={[]}
          plateQtyById={{}}
          freeQtyByPlateId={{}}
          rowEstimate={null}
          onToggleKp={vi.fn()}
          onToggleExpand={vi.fn()}
          onTogglePlate={vi.fn()}
          onSetPlateQty={vi.fn()}
          onProposeCloseFromSgp={vi.fn()}
        />
      </tbody>
    </table>,
  );
}

describe("KpCandidateRow due column", () => {
  beforeEach(() => {
    vi.useFakeTimers();
    vi.setSystemTime(TODAY);
  });

  afterEach(() => {
    vi.useRealTimers();
    cleanup();
  });

  it("shows the promised date and keeps the KP term in the tooltip", () => {
    renderRow(
      makeKp({
        promise: {
          promised_date: "2026-09-10",
          week_start: "2026-09-07",
          status: "active",
          tracks: 1,
        },
        execution_terms: "25.09.2026",
      }),
    );

    const due = screen.getByLabelText("Выполнить до");
    expect(due).toHaveTextContent("10.09.2026");
    expect(due).not.toHaveTextContent("25.09.2026");
    expect(due).toHaveAttribute("title", "25.09.2026");
  });

  it("shows only the parsed KP term when there is no promised date", () => {
    renderRow(makeKp({ execution_terms: "25.09.2026" }));

    expect(screen.getByLabelText("Выполнить до")).toHaveTextContent("25.09.2026");
    expect(screen.getByLabelText("Выполнить до")).not.toHaveAttribute("title");
  });

  it("reads a relative KP term as a date and does not invent today plus 14", () => {
    renderRow(makeKp({ execution_terms: "10 дней" }));
    expect(screen.getByLabelText("Выполнить до")).toHaveTextContent("11.08.2026");

    cleanup();
    renderRow(makeKp({ execution_terms: "партия без даты" }));
    expect(screen.getByLabelText("Выполнить до")).toHaveTextContent("срок не задан");
    expect(screen.getByLabelText("Выполнить до")).not.toHaveTextContent("15.08.2026");
  });

  it("shows срок не задан beside the batch mark and does not use the batch as a date", () => {
    renderRow(
      makeKp({
        execution_terms: "",
        has_delivery_batch: true,
      }),
    );

    const due = screen.getByLabelText("Выполнить до");
    expect(due).toHaveTextContent("срок не задан");
    expect(screen.getByLabelText("Партия поставки")).toBeInTheDocument();
    expect(due).not.toHaveTextContent(/\d{2}\.\d{2}\.\d{4}/);
  });

  it("shows a dash when the 1C invoice is empty and the number when it is set", () => {
    renderRow(makeKp({ order_number_1c: null }));
    expect(screen.getByLabelText("Счёт 1С")).toHaveTextContent("—");

    cleanup();
    renderRow(makeKp({ order_number_1c: "  ЯР-1  " }));
    expect(screen.getByLabelText("Счёт 1С")).toHaveTextContent("ЯР-1");
    expect(screen.getByLabelText("Счёт 1С")).not.toHaveTextContent("СЧ-");
  });

  it("highlights a column date before today and leaves an unset term plain", () => {
    renderRow(
      makeKp({
        promise: {
          promised_date: "2026-07-15",
          week_start: "2026-07-13",
          status: "overdue",
          tracks: 1,
        },
      }),
    );
    expect(screen.getByLabelText("Выполнить до")).toHaveAttribute("data-overdue", "true");

    cleanup();
    renderRow(makeKp({ execution_terms: "" }));
    const unset = screen.getByLabelText("Выполнить до");
    expect(unset).toHaveTextContent("срок не задан");
    expect(unset).toHaveAttribute("data-overdue", "false");
  });

  it("estimates tracks as ceil of in-production meters over 101, including zero", () => {
    renderRow(makeKp({ plates: [plate(0, 3)] }));
    expect(screen.getByLabelText("Оценка дорожек")).toHaveTextContent("0");

    cleanup();
    renderRow(makeKp({ plates: [plate(50.5, 2), plate(101)] }));
    expect(screen.getByLabelText("Оценка дорожек")).toHaveTextContent("2");
  });

  it("names other KPs with the same column date and skips pool and tail words", () => {
    const early = makeKp({
      kp_id: 12,
      promise: {
        promised_date: "2026-09-10",
        week_start: "2026-09-07",
        status: "active",
        tracks: 1,
      },
    });
    const same = makeKp({
      kp_id: 15,
      promise: {
        promised_date: "2026-09-10",
        week_start: "2026-09-07",
        status: "active",
        tracks: 1,
      },
    });
    const later = makeKp({
      kp_id: 18,
      execution_terms: "01.10.2026",
    });
    const unset = makeKp({ kp_id: 20, execution_terms: "" });

    renderRow(early, [early, same, later, unset]);

    expect(screen.getByText("Заливается вместе с КП 15")).toBeInTheDocument();
    expect(screen.queryByText(/хвост|пул/i)).not.toBeInTheDocument();
  });

  it("does not attach a together-label when nobody else shares the date", () => {
    const lone = makeKp({ execution_terms: "25.09.2026" });
    renderRow(lone, [lone, makeKp({ kp_id: 15, execution_terms: "" })]);
    expect(screen.queryByText(/Заливается вместе с/)).not.toBeInTheDocument();
  });
});

describe("sortCandidatesByDue", () => {
  it("puts an unset term last without treating it as overdue and keeps selection order on ties", () => {
    const items = [
      makeKp({ kp_id: 30, execution_terms: "" }),
      makeKp({ kp_id: 10, execution_terms: "01.09.2026" }),
      makeKp({ kp_id: 20, execution_terms: "01.09.2026" }),
      makeKp({
        kp_id: 5,
        promise: {
          promised_date: "2026-08-20",
          week_start: "2026-08-17",
          status: "active",
          tracks: 1,
        },
        execution_terms: "01.12.2026",
      }),
    ];

    const sorted = sortCandidatesByDue(items, TODAY);
    expect(sorted.map((item) => item.kp_id)).toEqual([5, 10, 20, 30]);
  });
});

describe("KpCandidatesTable due order", () => {
  beforeEach(() => {
    vi.useFakeTimers();
    vi.setSystemTime(TODAY);
  });

  afterEach(() => {
    vi.useRealTimers();
    cleanup();
  });

  it("renders candidates in column-date order with the unset term last", async () => {
    const { KpCandidatesTable } = await import(
      "@/features/production/components/create-plan-wizard/KpCandidatesTable"
    );
    const items = [
      makeKp({ kp_id: 30, execution_terms: "партия", has_delivery_batch: true }),
      makeKp({ kp_id: 10, execution_terms: "01.09.2026" }),
      makeKp({ kp_id: 20, execution_terms: "01.08.2026" }),
    ];
    render(
      <KpCandidatesTable
        loading={false}
        error={false}
        candidates={items}
        estimateByKpId={new Map()}
        selectedPlatesByKp={{}}
        selectedPlateQtyByKp={{}}
        expandedKpIds={new Set()}
        freeQtyByPlateKey={new Map()}
        onToggleKp={vi.fn()}
        onToggleExpand={vi.fn()}
        onTogglePlate={vi.fn()}
        onSetPlateQty={vi.fn()}
        onProposeCloseFromSgp={vi.fn()}
      />,
    );

    const rows = screen.getAllByRole("row").slice(1);
    const ids = rows.map((row) => within(row).getByText(/^(10|20|30)$/).textContent);
    expect(ids).toEqual(["20", "10", "30"]);
    expect(within(rows[2]).getByLabelText("Выполнить до")).toHaveTextContent("срок не задан");
    expect(within(rows[2]).getByLabelText("Выполнить до")).toHaveAttribute(
      "data-overdue",
      "false",
    );
  });
});
