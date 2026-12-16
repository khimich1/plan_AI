import { useEffect } from "react";
import { Button } from "@/shared/ui/Button";
import { Card } from "@/shared/ui/Card";
import { Step3KpPlateSelection } from "@/features/production/components/create-plan-wizard/Step3KpPlateSelection";
import { useCreatePlanWizardState } from "@/features/production/hooks/useCreatePlanWizardState";
import type { FillTargetItem } from "@/features/production/types/production";

type Props = {
  onCreated?: () => void;
  /** Корзина с календаря — обязательный вход; без неё ProductionPage редиректит. */
  fillRequest?: FillTargetItem[] | null;
  /** Сигнализирует родителю, что fillRequest подхвачен и можно его очистить. */
  onFillRequestConsumed?: () => void;
  /** Возврат к календарю при отмене. */
  onCancelFill?: () => void;
  /** Объём корзины для календаря до раскладки. */
  onLaunchPreview?: (
    preview: Record<string, { volumeTracks: number; fits: boolean }>,
  ) => void;
  /** Даты корзины. Пустой список — синего нет. В дозаполнении тоже пусто. */
  onLaunchDates?: (dates: readonly string[]) => void;
  /** День старта этого запуска. Пусто — начало хвост. */
  startDay?: string | null;
  /** Ёмкость клетки. Ключ со значением 0 — день не день старта и не в корзине. */
  dayCapacity?: Readonly<Record<string, number>>;
};

export const CreatePlanWizard = ({
  onCreated,
  fillRequest,
  onFillRequestConsumed,
  onCancelFill,
  onLaunchPreview,
  onLaunchDates,
  startDay = null,
  dayCapacity,
}: Props) => {
  const wizard = useCreatePlanWizardState({
    onCreated,
    fillRequest,
    onFillRequestConsumed,
    onCancelFill,
    startDay,
    dayCapacity,
  });
  useEffect(() => {
    onLaunchPreview?.(wizard.isFillMode ? {} : wizard.launchPreview);
    onLaunchDates?.(wizard.isFillMode ? [] : wizard.launchDates);
  }, [
    onLaunchPreview,
    onLaunchDates,
    wizard.isFillMode,
    wizard.launchPreview,
    wizard.launchDates,
  ]);
  const dialog = wizard.isFillMode ? null : wizard.appendDialog;

  return (
    <Card title={wizard.cardTitle} subtitle={wizard.cardSubtitle}>
      <Step3KpPlateSelection
        isFillMode={wizard.isFillMode}
        filterMethod={wizard.filterMethod}
        candidatesLoading={wizard.candidatesQuery.isLoading}
        candidatesError={wizard.candidatesQuery.isError}
        candidates={wizard.candidatesQuery.data?.items}
        selectionEstimate={wizard.selectionEstimate}
        tracksPerDay={wizard.tracksPerDay}
        tracksPerDaySource={wizard.tracksPerDaySource}
        estimateByKpId={wizard.estimateByKpId}
        selectedPlatesByKp={wizard.selectedPlatesByKp}
        selectedPlateQtyByKp={wizard.selectedPlateQtyByKp}
        expandedKpIds={wizard.expandedKpIds}
        freeQtyByPlateKey={wizard.freeQtyByPlateKey}
        sgpReservationsCount={wizard.sgpReservations.length}
        pendingClose={wizard.pendingClose}
        buildPending={wizard.buildMutation.isPending}
        buildSuccess={wizard.buildMutation.isSuccess}
        buildErrorMessage={wizard.buildErrorMessage}
        canSubmit={wizard.canSubmit}
        urgentPositions={wizard.analyzeResult?.urgent_positions ?? []}
        substrateRecommendations={
          wizard.analyzeResult?.substrate_recommendations ?? []
        }
        capacityDeficit={wizard.analyzeResult?.capacity_deficit ?? null}
        analyzePending={wizard.analyzePending}
        analyzeErrorMessage={wizard.analyzeErrorMessage}
        substratesStale={wizard.substratesStale}
        substrateOrphanWarning={wizard.substrateOrphanWarning}
        substrateErrorMessage={wizard.substrateErrorMessage}
        onFilterMethodChange={wizard.setFilterMethod}
        onToggleKp={wizard.toggleKp}
        onMarkAllUntil={wizard.markAllUntil}
        onToggleExpand={wizard.toggleExpand}
        onTogglePlate={wizard.togglePlate}
        onSetPlateQty={wizard.setPlateQty}
        onProposeCloseFromSgp={(kp, plateId) => {
          const plate = kp.plates.find((p) => p.id === plateId);
          if (plate) wizard.proposeCloseFromSgp(kp, plate);
        }}
        onConfirmCloseFromSgp={wizard.confirmCloseFromSgp}
        onCancelCloseFromSgp={wizard.cancelCloseFromSgp}
        onToggleUrgentPosition={wizard.toggleUrgentPosition}
        onAnalyzeSubstrates={() => wizard.runAnalyzeSubstrates()}
        onToggleSubstrateRecommendation={wizard.toggleSubstrateRecommendation}
        onApplyCapacityOption={wizard.applyCapacityOption}
        onCancelFill={wizard.handleCancelFill}
        onSubmit={wizard.handleSubmit}
        launchMode={!wizard.isFillMode}
        canLaunch={wizard.canLaunch}
        launchPending={wizard.appendPending}
        launchStarted={wizard.launchStarts}
        launchFits={wizard.launchFits}
        launchHold={wizard.launchHold}
        appendErrorMessage={wizard.appendError}
        laterMarkedLabel={wizard.laterMarkedLabel}
        launchWarnings={wizard.launchWarnings}
        onLaunch={() => {
          void wizard.launch();
        }}
      />
      {dialog?.status === "needs_tail_answer" && (
        <div
          role="dialog"
          aria-label="Хвост"
          style={{
            position: "fixed",
            inset: 0,
            display: "grid",
            placeItems: "center",
            background: "rgba(15, 23, 42, 0.35)",
            zIndex: 20,
          }}
        >
          <div style={{ background: "#fff", padding: "1rem", display: "grid", gap: "0.75rem" }}>
            <p style={{ margin: 0 }}>Хвост ещё не залит? Дописать?</p>
            <p style={{ margin: 0 }}>{dialog.tail.date}</p>
            <div style={{ display: "flex", gap: "0.5rem" }}>
              <Button onClick={() => void wizard.answerTail(true)}>Дописать</Button>
              <Button variant="secondary" onClick={() => void wizard.answerTail(false)}>
                Не дописывать
              </Button>
            </div>
          </div>
        </div>
      )}
      {dialog?.status === "needs_confirm" && (
        <div
          role="dialog"
          aria-label="Превью"
          style={{
            position: "fixed",
            inset: 0,
            display: "grid",
            placeItems: "center",
            background: "rgba(15, 23, 42, 0.35)",
            zIndex: 20,
          }}
        >
          <div style={{ background: "#fff", padding: "1rem", display: "grid", gap: "0.75rem" }}>
            {dialog.skippedReason ? <p style={{ margin: 0 }}>{dialog.skippedReason}</p> : null}
            <p style={{ margin: 0 }}>Не влезло плит: {dialog.notFitPlates}</p>
            <p style={{ margin: 0 }}>Перенесено плит: {dialog.movedPlates}</p>
            <Button onClick={() => void wizard.confirmAppend()}>Записать</Button>
          </div>
        </div>
      )}
    </Card>
  );
};
