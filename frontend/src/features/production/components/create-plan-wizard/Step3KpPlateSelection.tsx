import { useState } from "react";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import { FieldWrapper, Input } from "@/shared/ui/Field";
import { Spinner } from "@/shared/ui/Spinner";
import type { ProductionEstimate } from "@/features/production/lib/productionEstimate";
import type {
  CapacityDeficit,
  CapacityOption,
  FilterMethod,
  KpCandidateItem,
  SubstrateRecommendation,
  UrgentPosition,
} from "@/features/production/types/production";
import { CapacityDeficitAlert } from "./CapacityDeficitAlert";
import { KpCandidatesTable } from "./KpCandidatesTable";
import { ProductionEstimateAlert } from "./ProductionEstimateAlert";
import { SubstrateRecommendationsBlock } from "./SubstrateRecommendationsBlock";
import { UrgentPositionsBlock } from "./UrgentPositionsBlock";

type Props = {
  isFillMode: boolean;
  filterMethod: FilterMethod;
  candidatesLoading: boolean;
  candidatesError: boolean;
  candidates: KpCandidateItem[] | undefined;
  selectionEstimate: ProductionEstimate | null;
  tracksPerDay: number;
  tracksPerDaySource: "календарь";
  estimateByKpId: Map<number, ProductionEstimate | null>;
  selectedPlatesByKp: Record<number, number[]>;
  selectedPlateQtyByKp: Record<number, Record<number, number>>;
  expandedKpIds: Set<number>;
  freeQtyByPlateKey: Map<string, number>;
  sgpReservationsCount: number;
  pendingClose: {
    kp: KpCandidateItem;
    plate: { id: number; plate_name: string };
    freeQty: number;
    closeQty: number;
  } | null;
  buildPending: boolean;
  buildSuccess: boolean;
  buildErrorMessage: string | null;
  canSubmit: boolean;
  urgentPositions: UrgentPosition[];
  substrateRecommendations: SubstrateRecommendation[];
  capacityDeficit: CapacityDeficit | null;
  analyzePending: boolean;
  analyzeErrorMessage: string | null;
  substratesStale?: boolean;
  substrateOrphanWarning?: boolean;
  /** Ошибка подложек: HTTP analyze или analysis_meta.error_message. */
  substrateErrorMessage: string | null;
  onFilterMethodChange: (method: FilterMethod) => void;
  onToggleKp: (kp: KpCandidateItem) => void;
  onMarkAllUntil: (boundaryIso: string | null) => void;
  onToggleExpand: (kpId: number) => void;
  onTogglePlate: (kp: KpCandidateItem, plateId: number) => void;
  onSetPlateQty: (kp: KpCandidateItem, plateId: number, qty: number) => void;
  onProposeCloseFromSgp: (kp: KpCandidateItem, plateId: number) => void;
  onConfirmCloseFromSgp: () => void;
  onCancelCloseFromSgp: () => void;
  onToggleUrgentPosition: (position: UrgentPosition) => void;
  onAnalyzeSubstrates: () => void;
  onToggleSubstrateRecommendation: (
    recommendation: SubstrateRecommendation,
  ) => void;
  onApplyCapacityOption: (option: CapacityOption) => void;
  onCancelFill: () => void;
  onSubmit: (order: "asc" | "desc") => void;
  launchMode?: boolean;
  canLaunch?: boolean;
  launchStarted?: boolean;
  launchFits?: boolean;
  launchHold?: string | null;
  appendErrorMessage?: string | null;
  laterMarkedLabel?: string;
  launchWarnings?: string[];
  onLaunch?: () => void;
  /** Идёт POST start/append. Кнопка занята, контракт дописи не меняется. */
  launchPending?: boolean;
};

export const Step3KpPlateSelection = ({
  isFillMode,
  filterMethod,
  candidatesLoading,
  candidatesError,
  candidates,
  selectionEstimate,
  tracksPerDay,
  tracksPerDaySource,
  estimateByKpId,
  selectedPlatesByKp,
  selectedPlateQtyByKp,
  expandedKpIds,
  freeQtyByPlateKey,
  sgpReservationsCount,
  pendingClose,
  buildPending,
  buildSuccess,
  buildErrorMessage,
  canSubmit,
  urgentPositions,
  substrateRecommendations,
  capacityDeficit,
  analyzePending,
  analyzeErrorMessage,
  substratesStale = false,
  substrateOrphanWarning = false,
  substrateErrorMessage,
  onFilterMethodChange,
  onToggleKp,
  onMarkAllUntil,
  onToggleExpand,
  onTogglePlate,
  onSetPlateQty,
  onProposeCloseFromSgp,
  onConfirmCloseFromSgp,
  onCancelCloseFromSgp,
  onToggleUrgentPosition,
  onAnalyzeSubstrates,
  onToggleSubstrateRecommendation,
  onApplyCapacityOption,
  onCancelFill,
  onSubmit,
  launchMode = false,
  canLaunch = false,
  launchStarted = false,
  launchFits = false,
  launchHold = null,
  appendErrorMessage = null,
  laterMarkedLabel = "",
  launchWarnings = [],
  onLaunch,
  launchPending = false,
}: Props) => {
  const [untilDate, setUntilDate] = useState("");
  return (
  <div style={{ display: "grid", gap: "1rem" }}>
    {!launchMode && (
      <FieldWrapper label="Какие КП включить в план">
        <div style={{ display: "flex", gap: "0.5rem", flexWrap: "wrap" }}>
          <Button
            variant={filterMethod === "all" ? "primary" : "secondary"}
            onClick={() => onFilterMethodChange("all")}
          >
            Все КП в работе
          </Button>
          <Button
            variant={filterMethod === "kp" ? "primary" : "secondary"}
            onClick={() => onFilterMethodChange("kp")}
          >
            Выбрать КП вручную
          </Button>
        </div>
      </FieldWrapper>
    )}

    <div style={{ display: "flex", gap: "0.5rem", flexWrap: "wrap", alignItems: "end" }}>
      <FieldWrapper label="Отметить всё до даты">
        <Input
          type="date"
          aria-label="Граница отметки"
          value={untilDate}
          onChange={(event) => setUntilDate(event.target.value)}
        />
      </FieldWrapper>
      <Button
        variant="secondary"
        onClick={() => {
          if (untilDate) onMarkAllUntil(untilDate);
        }}
      >
        Отметить всё до даты
      </Button>
      <Button variant="secondary" onClick={() => onMarkAllUntil(null)}>
        до самого позднего из отмеченных
      </Button>
    </div>

    {(isFillMode || launchMode) && (
      <SubstrateRecommendationsBlock
        recommendations={substrateRecommendations}
        selectedPlatesByKp={selectedPlatesByKp}
        loading={analyzePending}
        errorMessage={substrateErrorMessage}
        stale={substratesStale}
        orphanWarning={substrateOrphanWarning}
        onAnalyze={onAnalyzeSubstrates}
        onToggleRecommendation={onToggleSubstrateRecommendation}
      />
    )}

    {isFillMode && (
      <>
        <UrgentPositionsBlock
          positions={urgentPositions}
          selectedPlatesByKp={selectedPlatesByKp}
          loading={analyzePending}
          errorMessage={analyzeErrorMessage}
          onTogglePosition={onToggleUrgentPosition}
        />
        <CapacityDeficitAlert
          deficit={capacityDeficit}
          onApplyOption={onApplyCapacityOption}
        />
      </>
    )}

    {candidatesLoading && (
      <div style={{ display: "flex", gap: "0.5rem", alignItems: "center" }}>
        <Spinner /> Загрузка данных для оценки…
      </div>
    )}

    {!launchMode && selectionEstimate && (
      <ProductionEstimateAlert
        estimate={selectionEstimate}
        tracksPerDay={tracksPerDay}
        tracksPerDaySource={tracksPerDaySource}
        label={
          filterMethod === "all"
            ? "Оценка по всем КП в работе"
            : "Оценка выбранного"
        }
      />
    )}
    {launchMode && launchHold ? <Alert tone="warning">{launchHold}</Alert> : null}
    {launchMode && launchStarted && !launchHold ? (
      <Alert tone={launchFits ? "success" : "warning"}>
        {launchFits ? "хватает" : "не хватает"}
      </Alert>
    ) : null}
    {launchMode && appendErrorMessage ? (
      <Alert tone="error">{appendErrorMessage}</Alert>
    ) : null}

    {sgpReservationsCount > 0 && (
      <Alert tone="info">
        Со склада будет закрыто позиций: {sgpReservationsCount} (без дорожки).
      </Alert>
    )}

    {pendingClose && (
      <Alert tone="info">
        <div style={{ display: "grid", gap: "0.75rem" }}>
          <div>
            Закрыть со склада <strong>{pendingClose.closeQty}</strong> шт
            «{pendingClose.plate.plate_name}» для КП #{pendingClose.kp.kp_id}?
            (свободно на СГП: {pendingClose.freeQty})
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            <Button onClick={onConfirmCloseFromSgp}>Подтвердить</Button>
            <Button variant="secondary" onClick={onCancelCloseFromSgp}>
              Отмена
            </Button>
          </div>
        </div>
      </Alert>
    )}

    {(filterMethod === "kp" || (candidates && candidates.length > 0)) && (
      <KpCandidatesTable
        loading={candidatesLoading}
        error={candidatesError}
        candidates={candidates}
        estimateByKpId={estimateByKpId}
        selectedPlatesByKp={selectedPlatesByKp}
        selectedPlateQtyByKp={selectedPlateQtyByKp}
        expandedKpIds={expandedKpIds}
        freeQtyByPlateKey={freeQtyByPlateKey}
        onToggleKp={onToggleKp}
        onToggleExpand={onToggleExpand}
        onTogglePlate={onTogglePlate}
        onSetPlateQty={onSetPlateQty}
        onProposeCloseFromSgp={(kp, plateId) =>
          onProposeCloseFromSgp(kp, plateId)
        }
      />
    )}

    {buildErrorMessage && (
      <Alert tone="error">{buildErrorMessage}</Alert>
    )}
    {buildSuccess && (
      <Alert tone="success">
        План успешно создан. Переключаюсь на календарный план…
      </Alert>
    )}

    <div style={{ display: "flex", flexDirection: "column", gap: "0.5rem" }}>
      {launchMode ? (
        <>
          {launchWarnings.map((warning) => (
            <Alert key={warning} tone="warning">
              {warning}
            </Alert>
          ))}
          <div style={{ display: "flex", justifyContent: "flex-end" }}>
            <Button onClick={onLaunch} disabled={!canLaunch || launchPending}>
              {launchPending
                ? "Строим план…"
                : laterMarkedLabel
                  ? `Запустить Следующие: ${laterMarkedLabel}`
                  : "Запустить"}
            </Button>
          </div>
        </>
      ) : (
        <>
          <p style={{ margin: 0, fontSize: "0.85rem", color: "#667085" }}>
            Режим «сильные первыми»: сильные группы и первая плита первыми; перед каждой
            группой резов подбирается целая с ближайшей нагрузкой. Экспериментальный режим —
            возможен рост переармирования ранних дорожек.
          </p>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <Button variant="ghost" onClick={onCancelFill}>
              ← К календарю
            </Button>
            <div style={{ display: "flex", gap: "0.5rem" }}>
              <Button
                variant="secondary"
                onClick={() => onSubmit("desc")}
                disabled={!canSubmit}
              >
                {buildPending
                  ? "Строим план…"
                  : isFillMode
                    ? "Дозаполнение: сильные первыми"
                    : "Планирование: сильные первыми"}
              </Button>
              <Button onClick={() => onSubmit("asc")} disabled={!canSubmit}>
                {buildPending
                  ? "Строим план…"
                  : isFillMode
                    ? "Запустить дозаполнение"
                    : "Запустить планирование"}
              </Button>
            </div>
          </div>
        </>
      )}
    </div>
  </div>
  );
};
