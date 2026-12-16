import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { cleanup, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { CreatePlanWizard } from "@/features/production/components/CreatePlanWizard";

const wizardState = vi.hoisted(() => ({
  cardTitle: "Новый план",
  cardSubtitle: "корзина",
  isFillMode: true,
  promisedBlockItems: [
    {
      kp_id: 12,
      customer_name: "Север",
      promised_date: "2026-09-10",
      week_start: "2026-09-07",
      status: "active" as const,
      tracks: 2,
    },
  ],
  selectedPlatesByKp: {},
  pendingExclusion: null,
  togglePromisedKp: vi.fn(),
  confirmExclusion: vi.fn(),
  cancelExclusion: vi.fn(),
  filterMethod: "all" as const,
  setFilterMethod: vi.fn(),
  candidatesQuery: { isLoading: false, isError: false, data: { items: [] } },
  selectionEstimate: null,
  tracksPerDay: 3,
  tracksPerDaySource: "default",
  estimateByKpId: {},
  selectedPlateQtyByKp: {},
  expandedKpIds: new Set<number>(),
  freeQtyByPlateKey: new Map<string, number>(),
  sgpReservations: [],
  pendingClose: null,
  buildMutation: { isPending: false, isSuccess: false },
  buildErrorMessage: null,
  canSubmit: false,
  analyzeResult: null,
  analyzePending: false,
  analyzeErrorMessage: null,
  substratesStale: false,
  substrateOrphanWarning: false,
  substrateErrorMessage: null,
  toggleKp: vi.fn(),
  markAllUntil: vi.fn(),
  toggleExpand: vi.fn(),
  togglePlate: vi.fn(),
  setPlateQty: vi.fn(),
  proposeCloseFromSgp: vi.fn(),
  confirmCloseFromSgp: vi.fn(),
  cancelCloseFromSgp: vi.fn(),
  toggleUrgentPosition: vi.fn(),
  runAnalyzeSubstrates: vi.fn(),
  toggleSubstrateRecommendation: vi.fn(),
  applyCapacityOption: vi.fn(),
  handleCancelFill: vi.fn(),
  handleSubmit: vi.fn(),
  launchMode: false,
  canLaunch: false,
  laterMarkedLabel: "",
  launchWarnings: [] as string[],
  appendDialog: null as
    | { status: "needs_tail_answer"; tail: { date: string; length_m: number; gap_m: number } }
    | {
        status: "needs_confirm";
        notFitPlates: number;
        movedPlates: number;
        skippedReason: string | null;
      }
    | null,
  answerTail: vi.fn(),
  confirmAppend: vi.fn(),
  launch: vi.fn(),
  launchPreview: {} as Record<string, { volumeTracks: number; fits: boolean }>,
  launchDates: [] as string[],
}));

vi.mock("@/features/production/hooks/useCreatePlanWizardState", () => ({
  useCreatePlanWizardState: () => wizardState,
}));

vi.mock(
  "@/features/production/components/create-plan-wizard/Step3KpPlateSelection",
  () => ({
    Step3KpPlateSelection: () => <div data-testid="step3" />,
  }),
);

const here = dirname(fileURLToPath(import.meta.url));

describe("CreatePlanWizard week", () => {
  afterEach(() => {
    cleanup();
    wizardState.isFillMode = true;
    wizardState.appendDialog = null;
    wizardState.launchPreview = {};
    wizardState.launchDates = [];
  });

  it("does not mount the promised week on the wizard, even in fill mode", () => {
    render(<CreatePlanWizard fillRequest={[{ date: "2026-09-10", tracks: 2 }]} />);

    expect(screen.queryByTestId("promised-week-block")).not.toBeInTheDocument();
    expect(screen.queryByText("Обещано на эту неделю")).not.toBeInTheDocument();
    expect(screen.queryByText("В производство")).not.toBeInTheDocument();
    expect(screen.getByTestId("step3")).toBeInTheDocument();
  });

  it("does not mark KPs from the basket week and keeps week_start", () => {
    const wizardSource = readFileSync(resolve(here, "CreatePlanWizard.tsx"), "utf8");
    const hookSource = readFileSync(
      resolve(here, "../hooks/useCreatePlanWizardState.ts"),
      "utf8",
    );
    const typesSource = readFileSync(resolve(here, "../types/production.ts"), "utf8");

    expect(wizardSource).not.toContain("PromisedWeekBlock");
    expect(hookSource).not.toContain("applyPromiseDefaults");
    expect(hookSource).not.toContain("isoWeekStart");
    expect(hookSource).not.toContain("promisedBlockItems");
    expect(hookSource).toContain("week_start");
    expect(typesSource).toContain("week_start");
  });

  it("shows the tail question and the preview over the same list", () => {
    wizardState.isFillMode = false;
    wizardState.appendDialog = {
      status: "needs_tail_answer",
      tail: { date: "2026-09-08", length_m: 90, gap_m: 11 },
    };
    const { rerender } = render(<CreatePlanWizard />);

    expect(screen.getByTestId("step3")).toBeInTheDocument();
    expect(screen.getByRole("dialog", { name: "Хвост" })).toHaveTextContent(
      "Хвост ещё не залит? Дописать?",
    );
    expect(screen.getByText("2026-09-08")).toBeInTheDocument();

    wizardState.appendDialog = {
      status: "needs_confirm",
      notFitPlates: 2,
      movedPlates: 0,
      skippedReason: "На месте хвоста появилась дорожка РЕСКЬЮ, допись в неё не делается.",
    };
    rerender(<CreatePlanWizard />);

    expect(screen.getByTestId("step3")).toBeInTheDocument();
    const preview = screen.getByRole("dialog", { name: "Превью" });
    expect(preview).toHaveTextContent(
      "На месте хвоста появилась дорожка РЕСКЬЮ, допись в неё не делается.",
    );
    expect(preview).toHaveTextContent("2");
    expect(screen.getByRole("button", { name: "Записать" })).toBeInTheDocument();
    expect(screen.queryByRole("dialog", { name: "Хвост" })).not.toBeInTheDocument();
  });

  it("does not put the tail dialog on the old wizard", () => {
    wizardState.isFillMode = true;
    wizardState.appendDialog = {
      status: "needs_tail_answer",
      tail: { date: "2026-09-08", length_m: 90, gap_m: 11 },
    };
    render(<CreatePlanWizard fillRequest={[{ date: "2026-09-10", tracks: 2 }]} />);

    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
    expect(screen.getByTestId("step3")).toBeInTheDocument();
  });

  it("reports launch dates with the preview, and an empty list in fill mode", () => {
    const onLaunchPreview = vi.fn();
    const onLaunchDates = vi.fn();
    wizardState.isFillMode = false;
    wizardState.launchPreview = { "2026-09-10": { volumeTracks: 2, fits: true } };
    wizardState.launchDates = ["2026-09-10", "2026-09-11"];

    const { rerender } = render(
      <CreatePlanWizard onLaunchPreview={onLaunchPreview} onLaunchDates={onLaunchDates} />,
    );

    expect(onLaunchPreview).toHaveBeenCalledWith({
      "2026-09-10": { volumeTracks: 2, fits: true },
    });
    expect(onLaunchDates).toHaveBeenCalledWith(["2026-09-10", "2026-09-11"]);

    wizardState.isFillMode = true;
    rerender(
      <CreatePlanWizard onLaunchPreview={onLaunchPreview} onLaunchDates={onLaunchDates} />,
    );

    expect(onLaunchPreview).toHaveBeenLastCalledWith({});
    expect(onLaunchDates).toHaveBeenLastCalledWith([]);
  });

});
