import { cleanup, fireEvent, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Step3KpPlateSelection } from "./Step3KpPlateSelection";

const base = {
  filterMethod: "kp" as const,
  candidatesLoading: false,
  candidatesError: false,
  candidates: [],
  selectionEstimate: null,
  tracksPerDay: 3,
  tracksPerDaySource: "календарь" as const,
  estimateByKpId: new Map(),
  selectedPlatesByKp: {},
  selectedPlateQtyByKp: {},
  expandedKpIds: new Set<number>(),
  freeQtyByPlateKey: new Map<string, number>(),
  sgpReservationsCount: 0,
  pendingClose: null,
  buildPending: false,
  buildSuccess: false,
  buildErrorMessage: null,
  canSubmit: true,
  urgentPositions: [],
  substrateRecommendations: [],
  capacityDeficit: null,
  analyzePending: false,
  analyzeErrorMessage: null,
  substrateErrorMessage: null,
  onFilterMethodChange: vi.fn(),
  onToggleKp: vi.fn(),
  onMarkAllUntil: vi.fn(),
  onToggleExpand: vi.fn(),
  onTogglePlate: vi.fn(),
  onSetPlateQty: vi.fn(),
  onProposeCloseFromSgp: vi.fn(),
  onConfirmCloseFromSgp: vi.fn(),
  onCancelCloseFromSgp: vi.fn(),
  onToggleUrgentPosition: vi.fn(),
  onAnalyzeSubstrates: vi.fn(),
  onToggleSubstrateRecommendation: vi.fn(),
  onApplyCapacityOption: vi.fn(),
  onCancelFill: vi.fn(),
  onSubmit: vi.fn(),
};

describe("Step3KpPlateSelection launch", () => {
  afterEach(() => {
    cleanup();
  });

  it("offers one Запустить button and keeps the warnings from blocking it", () => {
    const onLaunch = vi.fn();
    render(
      <Step3KpPlateSelection
        {...base}
        isFillMode={false}
        launchMode
        canLaunch
        laterMarkedLabel="20.09.2026"
        launchWarnings={[
          "Не отмечено КП №7, срок 01.09. Запустить без него?",
          "КП №20, срок не задан",
          "Между хвостом и днём старта есть свободные дни. Этот запуск их не заливает.",
          "День старта позже самой ранней даты отмеченных КП. В корзину входит только выбранный день.",
        ]}
        substrateOrphanWarning
        onLaunch={onLaunch}
      />,
    );

    const launch = screen.getByRole("button", { name: /Запустить/ });
    expect(launch).toBeEnabled();
    expect(launch).toHaveTextContent("20.09.2026");
    expect(screen.getAllByRole("button", { name: /Запустить/ })).toHaveLength(1);
    expect(screen.queryByRole("button", { name: /сильные первыми/ })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Запустить планирование" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Запустить дозаполнение" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Начать планирование" })).not.toBeInTheDocument();
    expect(screen.getByText("Не отмечено КП №7, срок 01.09. Запустить без него?")).toBeInTheDocument();
    expect(screen.getByText("КП №20, срок не задан")).toBeInTheDocument();
    expect(
      screen.getByText(
        "Между хвостом и днём старта есть свободные дни. Этот запуск их не заливает.",
      ),
    ).toBeInTheDocument();
    expect(
      screen.getByText(
        "День старта позже самой ранней даты отмеченных КП. В корзину входит только выбранный день.",
      ),
    ).toBeInTheDocument();
    expect(screen.getByText("подложка без своей плиты")).toBeInTheDocument();
    expect(screen.queryByText("Все КП в работе")).not.toBeInTheDocument();
    expect(screen.queryByText(/дор\.\/день/)).not.toBeInTheDocument();
    launch.click();
    expect(onLaunch).toHaveBeenCalledTimes(1);
    expect(base.onSubmit).not.toHaveBeenCalled();
  });

  it("keeps the old wizard buttons and does not ask about the tail", () => {
    render(<Step3KpPlateSelection {...base} isFillMode />);

    expect(screen.getByText("Все КП в работе")).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Запустить дозаполнение" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Дозаполнение: сильные первыми" })).toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Запустить" })).not.toBeInTheDocument();
    expect(screen.queryByText("Хвост ещё не залит? Дописать?")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Записать" })).not.toBeInTheDocument();
  });

  it("shows find-substrates on the master screen without starting it", () => {
    const onAnalyze = vi.fn();
    render(
      <Step3KpPlateSelection
        {...base}
        isFillMode={false}
        launchMode
        substratesStale
        onAnalyzeSubstrates={onAnalyze}
      />,
    );

    expect(onAnalyze).not.toHaveBeenCalled();
    fireEvent.click(screen.getByRole("button", { name: "результат устарел, пересчитать" }));
    expect(onAnalyze).toHaveBeenCalledTimes(1);
  });

  it("shows whether the basket fits and not the one-track-per-day estimate", () => {
    render(
      <Step3KpPlateSelection
        {...base}
        isFillMode={false}
        launchMode
        launchStarted
        launchFits
        tracksPerDay={1}
        selectionEstimate={{
          total_length_m: 50,
          estimated_tracks: 1,
          estimated_days: 1,
        }}
      />,
    );

    expect(screen.getByText("хватает")).toBeInTheDocument();
    expect(screen.queryByText(/дор\.\/день/)).not.toBeInTheDocument();
    expect(screen.queryByText(/дорожек/)).not.toBeInTheDocument();
  });

  it("shows why launch stays off", () => {
    render(
      <Step3KpPlateSelection
        {...base}
        isFillMode={false}
        launchMode
        canLaunch={false}
        launchHold="У отмеченных нет срока"
        appendErrorMessage="Дата слота раньше последнего дня плана."
      />,
    );

    expect(screen.getByRole("button", { name: "Запустить" })).toBeDisabled();
    expect(screen.getByText("У отмеченных нет срока")).toBeInTheDocument();
    expect(screen.getByText("Дата слота раньше последнего дня плана.")).toBeInTheDocument();
  });

  it("shows the launch button as busy while the plan is being written", () => {
    const onLaunch = vi.fn();
    render(
      <Step3KpPlateSelection
        {...base}
        isFillMode={false}
        launchMode
        canLaunch
        launchPending
        laterMarkedLabel="11.12.2026"
        onLaunch={onLaunch}
      />,
    );

    const busy = screen.getByRole("button", { name: "Строим план…" });
    expect(busy).toBeDisabled();
    expect(screen.queryByRole("button", { name: /Запустить/ })).not.toBeInTheDocument();
    busy.click();
    expect(onLaunch).not.toHaveBeenCalled();
  });
});
