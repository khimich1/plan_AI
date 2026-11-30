import { useEffect, useMemo, useRef, useState } from "react";
import type {
  BreakdownTable,
  CommercialDraftDetails,
  CommercialSaveResult,
  ProductType,
  SaveMode,
} from "@/features/commercial-offer/types/commercialOffer";
import { DownloadFilesSection } from "@/features/commercial-offer/components/DownloadFilesSection";
import { SaveOfferSection } from "@/features/commercial-offer/components/SaveOfferSection";
import { PlatePriceBreakdownModal } from "@/features/commercial-offer/components/PlatePriceBreakdownModal";
import { formatFrostPair } from "@/features/commercial-offer/lib/concreteSpec";
import { filterCompositionWarnings } from "@/features/commercial-offer/lib/compositionWarnings";
import { findBreakdownTable } from "@/features/commercial-offer/lib/findBreakdownTable";
import {
  baseProductsTotal,
  discountPercentFromTargetSum,
  formatDiscountPercentInput,
  goodsTotalAfterLineDiscounts,
  targetSumFromDiscountPercent,
} from "@/features/commercial-offer/lib/discountFromTargetSum";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import { Card } from "@/shared/ui/Card";
import { FieldWrapper, Input } from "@/shared/ui/Field";
import {
  formatOfferNumber,
  formatTotalsMoney,
  toNumber,
} from "@/features/commercial-offer/lib/formatOfferNumbers";
import {
  discountPercentInRange,
  discountedUnitPrice,
  lineDiscountedSum,
  resolvedLineDiscount,
} from "@/features/commercial-offer/lib/lineDiscountDisplay";
import { LineRowActions } from "@/features/commercial-offer/components/LineRowActions";
import { LineUndoToast } from "@/features/commercial-offer/components/LineUndoToast";
import { formatLineSourceText } from "@/features/commercial-offer/lib/formatLineSourceText";
import type { LineSavePayload, LineUndoToastState, LineRowErrorState } from "@/features/commercial-offer/lib/lineRowHandlers";
import { getProductTypeConfig, PRODUCT_TYPE_CONFIG } from "@/features/commercial-offer/lib/productTypeConfig";
import { estimateFromLengthM } from "@/features/production/lib/productionEstimate";
import { ProductionEstimateAlert } from "@/shared/ui/ProductionEstimateAlert";
import { StepLayout } from "@/shared/ui/StepLayout";
import { useDraftGuidExplainSource } from "@/features/commercial-offer/hooks/useDraftGuidExplainSource";
import { useGuidCheckQuery } from "@/features/commercial-offer/hooks/useGuidCheckQuery";
import { GuidExplainPanel } from "@/features/nomenclature/components/GuidExplainPanel";
import {
  collectLongPileTariffs,
  formatLongPileMeters,
  uniqueMarks,
} from "@/features/commercial-offer/lib/longPileDelivery";
import type { LongPileLengthQuote } from "@/features/commercial-offer/types/commercialOffer";

/** Default factory knob; days are approximate until archive quote. Tracks ignore this. */
const DEFAULT_TRACKS_PER_DAY = 3;

function isPlateOrderLine(item: Record<string, unknown>, isSimpleKpDraft: boolean): boolean {
  const productType = item.product_type;
  if (productType === "plates") {
    return true;
  }
  if (typeof productType === "string" && productType.length > 0) {
    return false;
  }
  return !isSimpleKpDraft;
}

function plateTotalLengthM(
  orderData: Array<Record<string, unknown>>,
  isSimpleKpDraft: boolean,
): number {
  return orderData.reduce((acc, item) => {
    if (!isPlateOrderLine(item, isSimpleKpDraft)) {
      return acc;
    }
    const length = toNumber(item.length_m);
    const qty = toNumber(item.qty) ?? 0;
    if (length === null || length <= 0 || qty <= 0) {
      return acc;
    }
    return acc + length * qty;
  }, 0);
}

const isOneoffPriceSource = (item: Record<string, unknown>): boolean =>
  String(item.price_source ?? "").trim() === "oneoff";

const formatProductTypeLabel = (productType: unknown): string => {
  if (typeof productType !== "string" || productType.length === 0) {
    return "—";
  }
  if (Object.prototype.hasOwnProperty.call(PRODUCT_TYPE_CONFIG, productType)) {
    return PRODUCT_TYPE_CONFIG[productType as ProductType].labels.nounPlural;
  }
  return productType;
};

const DISCOUNT_RANGE_ERROR = "Скидка должна быть числом от -100 до 100.";

const LineDiscountField = ({
  lineId,
  percent,
  onCommit,
}: {
  lineId: string | null;
  percent: number;
  onCommit: (next: number) => void;
}) => {
  const [draft, setDraft] = useState(formatDiscountPercentInput(percent));
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    setDraft(formatDiscountPercentInput(percent));
    setError(null);
  }, [percent]);

  const commit = () => {
    const parsed = toNumber(draft);
    if (parsed === null || !discountPercentInRange(parsed)) {
      setError(DISCOUNT_RANGE_ERROR);
      return;
    }
    setError(null);
    if (Math.abs(parsed - percent) < 0.0000001) {
      return;
    }
    onCommit(parsed);
  };

  return (
    <label style={{ display: "grid", gap: 4 }}>
      <input
        aria-label={lineId ? `Скидка строки ${lineId}` : "Скидка строки"}
        value={draft}
        inputMode="decimal"
        disabled={lineId === null}
        onChange={(event) => setDraft(event.target.value)}
        onBlur={commit}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            commit();
          }
        }}
        style={{ width: 88, border: "1px solid #d0d5dd", borderRadius: 8, padding: "0.25rem 0.4rem" }}
      />
      {error ? <span style={{ color: "#b42318", fontSize: "0.75rem" }}>{error}</span> : null}
    </label>
  );
};

const thStyle = { textAlign: "left" as const, padding: "0.75rem", borderBottom: "1px solid #e4e7ec" };
const tdStyle = { padding: "0.75rem", borderBottom: "1px solid #f2f4f7" };

type CalculationResultStepProps = {
  draft: CommercialDraftDetails;
  /** Resolved wizard product type (falls back to draft.metadata.product_type when omitted). */
  draftProductType?: ProductType;
  isSimpleKpDraft?: boolean;
  breakdownTables: BreakdownTable[];
  isBreakdownLoading: boolean;
  errorMessage: string | null;
  isGeneratingFiles: boolean;
  isGeneratingSchema: boolean;
  isSaving: boolean;
  lastSaveResult: CommercialSaveResult | null;
  onBack?: () => void;
  onCreateNew: () => void;
  onGenerateFiles: () => void;
  onGenerateSchema: () => void;
  onSave: (payload: { mode: SaveMode; executionTermsInput: string }) => Promise<void>;
  isUpdatingDiscount: boolean;
  onDiscountSubmit: (discountPercent: number) => Promise<void>;
  onLogisticsCostSubmit: (logisticsCost: number) => Promise<void>;
  onPileDeliverySubmit?: (payload: {
    pileLogisticsCost?: number;
    pileTripOverrides?: Record<string, number>;
    longPileDelivery?: Record<string, { trip_cost: number }>;
  }) => Promise<void>;
  onDeliverySumSubmit?: (payload: { enabled: boolean; sumRub?: number }) => Promise<void>;
  onAddOtherNomenclature?: () => void;
  onUndoLastBatch?: () => Promise<void> | void;
  onDeleteLine?: (lineId: string) => Promise<void> | void;
  onSaveLine?: (lineId: string, payload: LineSavePayload) => Promise<void> | void;
  onGuidReplaced?: () => void;
  lineUndoToast?: LineUndoToastState | null;
  lineRowError?: LineRowErrorState | null;
};

const formatDeliverySumDraft = (value: number | undefined): string => {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    return "";
  }
  return String(value).replace(".", ",");
};

const lineHasPositiveUnitPrice = (item: Record<string, unknown>): boolean => {
  const price = item.unit_price;
  if (typeof price === "number") {
    return Number.isFinite(price) && price > 0;
  }
  if (typeof price === "string" && price.trim() !== "") {
    const numeric = Number(price.replace(/\s/g, "").replace(",", "."));
    return Number.isFinite(numeric) && numeric > 0;
  }
  return false;
};

export const CalculationResultStep = ({
  draft,
  draftProductType,
  isSimpleKpDraft = false,
  breakdownTables,
  isBreakdownLoading,
  errorMessage,
  isGeneratingFiles,
  isGeneratingSchema,
  isSaving,
  lastSaveResult,
  onBack,
  onCreateNew,
  onGenerateFiles,
  onGenerateSchema,
  onSave,
  isUpdatingDiscount,
  onDiscountSubmit,
  onLogisticsCostSubmit,
  onPileDeliverySubmit,
  onDeliverySumSubmit,
  onAddOtherNomenclature,
  onUndoLastBatch,
  onDeleteLine,
  onSaveLine,
  onGuidReplaced,
  lineUndoToast = null,
  lineRowError = null,
}: CalculationResultStepProps) => {
  const [discountDraft, setDiscountDraft] = useState(String(draft.metadata.discount_percent ?? 0));
  const [targetSumDraft, setTargetSumDraft] = useState("");
  const [logisticsCostDraft, setLogisticsCostDraft] = useState(String(draft.metadata.logistics_cost ?? 0));
  const [pileLogisticsCostDraft, setPileLogisticsCostDraft] = useState(
    String(draft.metadata.pile_logistics_cost ?? 0),
  );
  const [pileOverrideDrafts, setPileOverrideDrafts] = useState<Record<string, string>>({});
  const [longTariffDrafts, setLongTariffDrafts] = useState<Record<string, string>>({});
  const [longTariffError, setLongTariffError] = useState<string | null>(null);
  const [deliverySumEnabled, setDeliverySumEnabled] = useState(
    Boolean(draft.metadata.delivery_sum_enabled),
  );
  const [deliverySumDraft, setDeliverySumDraft] = useState(
    formatDeliverySumDraft(draft.metadata.delivery_sum_rub),
  );
  const [deliverySumError, setDeliverySumError] = useState<string | null>(null);
  const [logisticsError, setLogisticsError] = useState<string | null>(null);
  const [pileLogisticsError, setPileLogisticsError] = useState<string | null>(null);
  const [discountError, setDiscountError] = useState<string | null>(null);
  const [targetSumError, setTargetSumError] = useState<string | null>(null);
  const [selectedPlateName, setSelectedPlateName] = useState<string | null>(null);
  const pendingSaveRef = useRef<{ mode: SaveMode; executionTermsInput: string } | null>(null);
  const guidCheck = useGuidCheckQuery(draft.draft_id);
  const guidMissing = guidCheck.data?.missing ?? [];
  const guidExplainSource = useDraftGuidExplainSource(draft.draft_id);
  const draftConfig = getProductTypeConfig(draftProductType ?? draft.metadata.product_type);
  const isGradeSimpleDraft = draftConfig.supportsGrades;
  const isStepsProduct = draftConfig.productType === "steps";
  const totalExcludesUnpriced = draft.order_data.some((item) => !lineHasPositiveUnitPrice(item));
  const unpricedSumNote = totalExcludesUnpriced ? " (сумма без позиций без цены)" : "";
  // Prefer live query rows: after line mutate draft.metadata.breakdown_tables_count is 0 until
  // draft refetch catches up, while GET /breakdown may already have regenerated tables.
  const breakdownAvailable =
    !isSimpleKpDraft &&
    (breakdownTables.length > 0 || (draft.metadata.breakdown_tables_count ?? 0) > 0);
  const selectedBreakdownTable = useMemo(
    () => (selectedPlateName ? findBreakdownTable(breakdownTables, selectedPlateName) : undefined),
    [breakdownTables, selectedPlateName],
  );
  const appendBatches = draft.metadata.append_batches ?? [];
  const distinctProductTypes = useMemo(() => {
    const types = new Set<string>();
    for (const item of draft.order_data) {
      if (typeof item.product_type === "string" && item.product_type.length > 0) {
        types.add(item.product_type);
      }
    }
    return types;
  }, [draft.order_data]);
  const showTypeColumn = distinctProductTypes.size > 1 || appendBatches.length > 1;
  const hasPlateLines = draft.order_data.some((item) => item.product_type === "plates");
  const plateEstimate = useMemo(() => {
    const totalLengthM = plateTotalLengthM(draft.order_data, isSimpleKpDraft);
    if (totalLengthM <= 0) {
      return null;
    }
    return estimateFromLengthM(totalLengthM, DEFAULT_TRACKS_PER_DAY);
  }, [draft.order_data, isSimpleKpDraft]);
  const hasPileLines = draft.order_data.some(
    (item) => item.product_type === "piles" || item.product_type === "bridge_piles",
  );
  const hasFbsLmLines = draft.order_data.some((item) => {
    const productType = String(item.product_type ?? "");
    const productKind = String(item.product_kind ?? "");
    return (
      productType === "fbs" ||
      productType === "steps" ||
      productType === "marches" ||
      productKind === "fbs" ||
      productKind === "step" ||
      productKind === "march"
    );
  });
  const mixedDelivery = hasPlateLines && hasPileLines;
  const tripCostDisabled = !hasPlateLines && !hasPileLines && !hasFbsLmLines;
  const longPileLengths: LongPileLengthQuote[] = (draft.totals.long_pile_lengths ?? []).filter(
    (row): row is LongPileLengthQuote =>
      Boolean(row) && typeof row.length_key === "number" && Number.isFinite(row.length_key),
  );
  const pendingPileMarks = uniqueMarks([
    ...(draft.totals.pile_trip_pending_marks ?? []),
    ...(draft.totals.long_pile_pending_marks ?? []),
  ]);
  const pendingFbsLmMarks = (draft.totals.fbs_lm_pending_marks ?? []).filter(
    (mark): mark is string => typeof mark === "string" && mark.length > 0,
  );
  const pileDeliveryReady = draft.totals.pile_delivery_ready !== false;
  const fbsLmDeliveryReady = draft.totals.fbs_lm_delivery_ready !== false;
  const pileTrips = draft.totals.pile_trips ?? 0;
  const fbsLmTrips = draft.totals.fbs_lm_trips ?? 0;
  const totalWeight = draft.order_data.reduce((acc, item) => acc + (toNumber(item.weight) ?? 0), 0);
  const serverSubtotal = draft.totals.subtotal;
  const serverVat = draft.totals.vat_amount;
  const serverTotalWithVat = draft.totals.total_with_vat;
  const baseProducts = useMemo(() => baseProductsTotal(draft.order_data), [draft.order_data]);
  const savedDiscountPercent = draft.metadata.discount_percent ?? 0;
  const derivedDelivery = useMemo(() => {
    if (typeof serverTotalWithVat !== "number" || !Number.isFinite(serverTotalWithVat) || baseProducts <= 0) {
      return null;
    }
    const goods = goodsTotalAfterLineDiscounts(draft.order_data, savedDiscountPercent);
    const delivery = serverTotalWithVat - goods;
    return delivery >= -0.01 ? Math.max(0, delivery) : null;
  }, [baseProducts, draft.order_data, savedDiscountPercent, serverTotalWithVat]);
  const savedTargetSum =
    typeof serverTotalWithVat === "number" && Number.isFinite(serverTotalWithVat) ? serverTotalWithVat : null;

  useEffect(() => {
    setDiscountDraft(String(draft.metadata.discount_percent ?? 0));
    setTargetSumDraft(savedTargetSum === null ? "" : String(savedTargetSum).replace(".", ","));
    setDiscountError(null);
    setTargetSumError(null);
  }, [draft.metadata.discount_percent, savedTargetSum]);

  useEffect(() => {
    setLogisticsCostDraft(String(draft.metadata.logistics_cost ?? 0).replace(".", ","));
  }, [draft.metadata.logistics_cost]);

  useEffect(() => {
    setDeliverySumEnabled(Boolean(draft.metadata.delivery_sum_enabled));
    setDeliverySumDraft(formatDeliverySumDraft(draft.metadata.delivery_sum_rub));
  }, [draft.metadata.delivery_sum_enabled, draft.metadata.delivery_sum_rub]);

  useEffect(() => {
    setPileLogisticsCostDraft(String(draft.metadata.pile_logistics_cost ?? 0).replace(".", ","));
  }, [draft.metadata.pile_logistics_cost]);

  useEffect(() => {
    const next: Record<string, string> = {};
    const saved = draft.metadata.pile_trip_overrides ?? {};
    for (const mark of pendingPileMarks) {
      const existing = saved[mark];
      next[mark] = existing === undefined ? "" : String(existing);
    }
    setPileOverrideDrafts(next);
  }, [draft.metadata.pile_trip_overrides, pendingPileMarks.join("|")]);

  const longTariffSeed = longPileLengths
    .map((row) => `${row.length_key}:${row.trip_cost ?? ""}`)
    .join("|");

  useEffect(() => {
    const next: Record<string, string> = {};
    const saved = draft.metadata.long_pile_delivery ?? {};
    for (const row of longPileLengths) {
      const key = String(row.length_key);
      const fromMeta = saved[key]?.trip_cost;
      const cost = fromMeta ?? row.trip_cost;
      next[key] = cost === null || cost === undefined ? "" : String(cost).replace(".", ",");
    }
    setLongTariffDrafts(next);
    setLongTariffError(null);
  }, [longTariffSeed, draft.metadata.long_pile_delivery]);

  const discardPendingSave = () => {
    pendingSaveRef.current = null;
  };

  const applyDiscount = async (discountPercent: number) => {
    const pendingSave = pendingSaveRef.current;
    try {
      await onDiscountSubmit(discountPercent);
    } catch {
      if (pendingSaveRef.current === pendingSave) {
        discardPendingSave();
      }
      return;
    }
    if (pendingSaveRef.current !== pendingSave) {
      return;
    }
    discardPendingSave();
    if (pendingSave) {
      await onSave(pendingSave);
    }
  };

  const requestDiscountApply = (discountPercent: number) => {
    void applyDiscount(discountPercent);
  };

  const handleDiscountSave = () => {
    const parsed = toNumber(discountDraft);
    if (parsed === null || !discountPercentInRange(parsed)) {
      discardPendingSave();
      setDiscountError(DISCOUNT_RANGE_ERROR);
      return;
    }
    setDiscountError(null);
    if (derivedDelivery === null || baseProducts <= 0) {
      discardPendingSave();
      setDiscountError("Не удалось определить стоимость доставки для расчёта целевой суммы.");
      return;
    }
    const target = targetSumFromDiscountPercent({
      discountPercent: parsed,
      baseProductsTotalWithVat: baseProducts,
      deliveryTotal: derivedDelivery,
    });
    if (target === null) {
      discardPendingSave();
      setDiscountError(DISCOUNT_RANGE_ERROR);
      return;
    }
    setTargetSumDraft(String(target).replace(".", ","));
    requestDiscountApply(parsed);
  };

  const handleSaveWithDiscount = async (payload: { mode: SaveMode; executionTermsInput: string }) => {
    const parsed = toNumber(discountDraft);
    if (parsed === null || Math.abs(parsed - savedDiscountPercent) < 0.0000001) {
      discardPendingSave();
      await onSave(payload);
      return;
    }
    pendingSaveRef.current = payload;
    handleDiscountSave();
  };

  const handleTargetSumChange = (value: string) => {
    setTargetSumDraft(value);
    const parsed = toNumber(value);
    if (parsed === null) {
      setTargetSumError(value.trim() ? "Введите корректную целевую сумму." : null);
      return;
    }
    if (derivedDelivery === null) {
      setTargetSumError("Не удалось определить стоимость доставки для расчёта целевой суммы.");
      return;
    }
    const result = discountPercentFromTargetSum({
      targetTotalWithVat: parsed,
      baseProductsTotalWithVat: baseProducts,
      deliveryTotal: derivedDelivery,
    });
    if (!result.ok) {
      setTargetSumError(result.error);
      return;
    }
    setTargetSumError(null);
    setDiscountError(null);
    setDiscountDraft(formatDiscountPercentInput(result.discountPercent));
  };

  const handleTargetSumSave = () => {
    const parsed = toNumber(targetSumDraft);
    if (parsed === null || derivedDelivery === null) {
      setTargetSumError("Введите корректную целевую сумму.");
      return;
    }
    const result = discountPercentFromTargetSum({
      targetTotalWithVat: parsed,
      baseProductsTotalWithVat: baseProducts,
      deliveryTotal: derivedDelivery,
    });
    if (!result.ok) {
      setTargetSumError(result.error);
      return;
    }
    setTargetSumError(null);
    setDiscountDraft(formatDiscountPercentInput(result.discountPercent));
    requestDiscountApply(result.discountPercent);
  };

  const handleDeliverySumToggle = (checked: boolean) => {
    setDeliverySumEnabled(checked);
    setDeliverySumError(null);
    if (!checked && draft.metadata.delivery_sum_enabled) {
      void onDeliverySumSubmit?.({ enabled: false });
    }
  };

  const handleApplyDeliverySum = async () => {
    const parsed = toNumber(deliverySumDraft);
    if (deliverySumDraft.trim() === "" || parsed === null || parsed < 0) {
      setDeliverySumError(
        parsed !== null && parsed < 0
          ? "Сумма доставки должна быть числом не меньше 0."
          : "Введите сумму доставки.",
      );
      return;
    }
    setDeliverySumError(null);
    await onDeliverySumSubmit?.({ enabled: true, sumRub: parsed });
    setDeliverySumDraft(String(parsed).replace(".", ","));
  };

  const handleApplyLogisticsCost = async () => {
    const parsed = toNumber(logisticsCostDraft);
    if (parsed === null || parsed < 0) {
      setLogisticsError("Стоимость рейса должна быть числом не меньше 0.");
      return;
    }
    setLogisticsError(null);
    if (!hasPlateLines && hasPileLines) {
      await onPileDeliverySubmit?.({ pileLogisticsCost: parsed });
    } else {
      await onLogisticsCostSubmit(parsed);
    }
    setLogisticsCostDraft(String(parsed).replace(".", ","));
  };

  const handleApplyPileLogisticsCost = async () => {
    const parsed = toNumber(pileLogisticsCostDraft);
    if (parsed === null || parsed < 0) {
      setPileLogisticsError("Стоимость рейса свай должна быть числом не меньше 0.");
      return;
    }
    setPileLogisticsError(null);
    await onPileDeliverySubmit?.({ pileLogisticsCost: parsed });
    setPileLogisticsCostDraft(String(parsed).replace(".", ","));
  };

  const handleApplyPileOverrides = async () => {
    const merged: Record<string, number> = { ...(draft.metadata.pile_trip_overrides ?? {}) };
    for (const mark of pendingPileMarks) {
      const parsed = toNumber(pileOverrideDrafts[mark] ?? "");
      if (parsed === null || parsed < 0 || !Number.isInteger(parsed)) {
        setPileLogisticsError("Число машин должно быть целым числом не меньше 0.");
        return;
      }
      merged[mark] = parsed;
    }
    setPileLogisticsError(null);
    await onPileDeliverySubmit?.({ pileTripOverrides: merged });
  };

  const handleApplyLongTariffs = async () => {
    const collected = collectLongPileTariffs(longPileLengths, longTariffDrafts);
    if (!collected.ok) {
      setLongTariffError(collected.error);
      return;
    }
    setLongTariffError(null);
    await onPileDeliverySubmit?.({ longPileDelivery: collected.tariffs });
  };

  const totalWithVat = formatTotalsMoney(serverTotalWithVat);
  const readinessWarnings = filterCompositionWarnings(draft.metadata.warnings);

  return (
    <StepLayout
    title="Шаг 3. Результат"
    description="Проверьте готовность КП, скачайте файлы и сохраните результат."
    footer={
      <div style={{ display: "flex", justifyContent: "space-between", gap: "0.75rem" }}>
        {onBack ? (
          <Button type="button" variant="ghost" onClick={onBack}>
            Назад
          </Button>
        ) : (
          <span />
        )}
        <Button type="button" variant="danger" onClick={onCreateNew}>
          Создать новое КП
        </Button>
      </div>
    }
  >
    {errorMessage && <Alert tone="error">{errorMessage}</Alert>}

    {guidMissing.length > 0 ? (
      <Alert tone="warning">
        <div data-testid="guid-missing-alert">
          <div>
            Счёт в 1С не уйдёт; экономист будет уведомлён при сохранении в архив.
          </div>
          <ul style={{ margin: "0.45rem 0 0", paddingLeft: "1.25rem" }}>
            {guidMissing.map((item) => (
              <li key={`${item.product_kind}-${item.mark}`}>
                {item.mark} — {item.reason}
                <GuidExplainPanel
                  source={guidExplainSource}
                  productKind={item.product_kind}
                  mark={item.mark}
                  onCommitted={onGuidReplaced}
                />
              </li>
            ))}
          </ul>
        </div>
      </Alert>
    ) : null}

    {plateEstimate ? (
      <div data-testid="result-tracks-estimate">
        <ProductionEstimateAlert
          estimatedTracks={plateEstimate.estimated_tracks}
          estimatedDays={plateEstimate.estimated_days}
          totalLengthM={plateEstimate.total_length_m}
        />
      </div>
    ) : null}

    <Card title="Готовность КП" subtitle="Перед отправкой клиенту проверьте ключевые пункты.">
      <ul style={{ margin: 0, paddingLeft: "1.25rem", display: "grid", gap: "0.5rem" }}>
        <li>✓ {draft.order_data.length} позиций в заказе</li>
        <li>✓ {draft.totals.total_qty ?? 0} {getProductTypeConfig(draft.metadata.product_type).labels.nounGenitivePlural} в заказе</li>
        <li>✓ Клиент: {draft.metadata.client_name || "не указан"}</li>
        <li>✓ Сумма с НДС: {totalWithVat}{unpricedSumNote}</li>
        {readinessWarnings.length > 0 && (
          <li style={{ color: "#b54708" }}>
            ⚠ {readinessWarnings.length} предупреждени{readinessWarnings.length === 1 ? "е" : readinessWarnings.length < 5 ? "я" : "й"}:
            <ul style={{ margin: "0.35rem 0 0", paddingLeft: "1.25rem" }}>
              {readinessWarnings.slice(0, 5).map((warning) => (
                <li key={warning}>{warning}</li>
              ))}
              {readinessWarnings.length > 5 && <li>… и ещё {readinessWarnings.length - 5}</li>}
            </ul>
          </li>
        )}
      </ul>
    </Card>

    <Card title="Сводка">
      <div
        style={{
          display: "grid",
          gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))",
          gap: "0.75rem",
        }}
      >
        <SummaryCell label="Клиент" value={draft.metadata.client_name || "Не указан"} />
        <SummaryCell label="Менеджер" value={draft.metadata.manager_name || "Не выбран"} />
        <SummaryCell label="Позиций" value={String(draft.order_data.length)} />
        <SummaryCell label="Количество" value={String(draft.totals.total_qty ?? 0)} />
        <SummaryCell label="Сумма без НДС" value={formatTotalsMoney(serverSubtotal)} />
        <SummaryCell label="НДС" value={formatTotalsMoney(serverVat)} />
        <SummaryCell
          label="Сумма с НДС"
          value={`${formatTotalsMoney(serverTotalWithVat)}${unpricedSumNote}`}
        />
      </div>
    </Card>

    <Card title="Позиции">
      <div style={{ display: "grid", gap: "0.75rem" }}>
        {lineUndoToast ? (
          <LineUndoToast message={lineUndoToast.message} onUndo={lineUndoToast.onUndo} />
        ) : null}
      <div style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead>
            <tr>
              {(isStepsProduct
                ? ["№", "Марка", "Кол-во", "Скидка, %", "Цена", "Сумма"]
                : isGradeSimpleDraft
                  ? ["№", "Марка", "Класс", "F / W", "Кол-во", "Скидка, %", "Цена", "Сумма"]
                  : ["№", "Наименование", "F / W", "Кол-во", "Ед.", "Вес(кг)", "Скидка, %", "Цена", "Сумма"]
              )
                .flatMap((column, columnIndex) =>
                  columnIndex === 1 && showTypeColumn ? ["Тип", column] : [column],
                )
                .concat([""])
                .map((column, columnIndex) => (
                  <th key={`${column || "actions"}-${columnIndex}`} style={thStyle}>
                    {column}
                  </th>
                ))}
            </tr>
          </thead>
          <tbody>
            {draft.order_data.map((item, index) => {
              const itemName = String(item.name ?? item.mark ?? "");
              const linePercent = resolvedLineDiscount(item.discount_percent, draft.metadata.discount_percent);
              const displayUnitPrice = discountedUnitPrice(item.unit_price, linePercent);
              const displaySum = lineDiscountedSum(item.unit_price, item.qty, linePercent);
              const canOpenBreakdown = breakdownAvailable && !isBreakdownLoading && itemName.length > 0;
              const lineId = typeof item.line_id === "string" ? item.line_id : null;
              const typeCell = showTypeColumn ? (
                <td style={tdStyle}>{formatProductTypeLabel(item.product_type)}</td>
              ) : null;
              const actionCell = (
                <td style={tdStyle}>
                  {lineId ? (
                    <LineRowActions
                      lineId={lineId}
                      defaultQty={toNumber(item.qty) ?? 0}
                      defaultSourceText={formatLineSourceText(item)}
                      saveError={lineRowError?.lineId === lineId ? lineRowError.message : null}
                      onSave={(payload) => void onSaveLine?.(lineId, payload)}
                      onDelete={() => void onDeleteLine?.(lineId)}
                    />
                  ) : null}
                </td>
              );

              if (isStepsProduct) {
                return (
                  <tr key={lineId ?? `${itemName}-${index}`}>
                    <td style={tdStyle}>{index + 1}</td>
                    {typeCell}
                    <td style={tdStyle}>{itemName}</td>
                    <td style={tdStyle}>{String(item.qty ?? "")}</td>
                    <td style={tdStyle}>
                      <LineDiscountField
                        lineId={lineId}
                        percent={linePercent}
                        onCommit={(next) => {
                          if (lineId) {
                            void onSaveLine?.(lineId, { discountPercent: next });
                          }
                        }}
                      />
                    </td>
                    <td style={tdStyle}>
                      <div>
                        {formatOfferNumber(displayUnitPrice)}
                        {isOneoffPriceSource(item) ? (
                          <div style={{ color: "#667085", fontSize: "0.8rem" }}>договорная</div>
                        ) : null}
                      </div>
                    </td>
                    <td style={tdStyle}>{formatOfferNumber(displaySum)}</td>
                    {actionCell}
                  </tr>
                );
              }

              if (isGradeSimpleDraft) {
                return (
                  <tr key={lineId ?? `${itemName}-${index}`}>
                    <td style={tdStyle}>{index + 1}</td>
                    {typeCell}
                    <td style={tdStyle}>{itemName}</td>
                    <td style={tdStyle}>{String(item.concrete_grade ?? "—")}</td>
                    <td style={tdStyle}>
                      {formatFrostPair(
                        typeof item.frost_resistance === "string" ? item.frost_resistance : null,
                        typeof item.waterproofness === "string" ? item.waterproofness : null,
                      )}
                    </td>
                    <td style={tdStyle}>{String(item.qty ?? "")}</td>
                    <td style={tdStyle}>
                      <LineDiscountField
                        lineId={lineId}
                        percent={linePercent}
                        onCommit={(next) => {
                          if (lineId) {
                            void onSaveLine?.(lineId, { discountPercent: next });
                          }
                        }}
                      />
                    </td>
                    <td style={tdStyle}>
                      <div>
                        {formatOfferNumber(displayUnitPrice)}
                        {isOneoffPriceSource(item) ? (
                          <div style={{ color: "#667085", fontSize: "0.8rem" }}>договорная</div>
                        ) : null}
                      </div>
                    </td>
                    <td style={tdStyle}>{formatOfferNumber(displaySum)}</td>
                    {actionCell}
                  </tr>
                );
              }

              const plateName = itemName;
              return (
                <tr key={lineId ?? `${item.name ?? "row"}-${index}`}>
                  <td style={tdStyle}>{index + 1}</td>
                  {typeCell}
                  <td style={tdStyle}>
                    {canOpenBreakdown ? (
                      <button
                        type="button"
                        onClick={() => setSelectedPlateName(plateName)}
                        title="Показать детальную разбивку цены"
                        style={{
                          color: "#175cd3",
                          textDecoration: "underline",
                          cursor: "pointer",
                          background: "none",
                          border: "none",
                          padding: 0,
                          textAlign: "left",
                          font: "inherit",
                        }}
                      >
                        {plateName}
                      </button>
                    ) : (
                      plateName
                    )}
                  </td>
                  <td style={tdStyle}>
                    {formatFrostPair(
                      typeof item.frost_resistance === "string" ? item.frost_resistance : null,
                      typeof item.waterproofness === "string" ? item.waterproofness : null,
                    )}
                  </td>
                  <td style={tdStyle}>{String(item.qty ?? "")}</td>
                  <td style={tdStyle}>шт</td>
                  <td style={tdStyle}>{formatOfferNumber(item.weight)}</td>
                  <td style={tdStyle}>
                    <LineDiscountField
                      lineId={lineId}
                      percent={linePercent}
                      onCommit={(next) => {
                        if (lineId) {
                          void onSaveLine?.(lineId, { discountPercent: next });
                        }
                      }}
                    />
                  </td>
                  <td style={tdStyle}>{formatOfferNumber(displayUnitPrice)}</td>
                  <td style={tdStyle}>{formatOfferNumber(displaySum)}</td>
                  {actionCell}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      </div>
      <div style={{ display: "flex", flexWrap: "wrap", gap: "0.75rem", marginTop: "1rem" }}>
        <Button type="button" variant="secondary" onClick={() => onAddOtherNomenclature?.()}>
          Добавить другое наименование
        </Button>
        {appendBatches.length > 0 && (
          <Button type="button" variant="ghost" onClick={() => void onUndoLastBatch?.()}>
            Отменить последний заход
          </Button>
        )}
      </div>
    </Card>

    <Card title="Итоги и скидка">
      <div
        style={{
          display: "grid",
          gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))",
          gap: "0.75rem",
          alignItems: "start",
        }}
      >
        <div style={{ display: "grid", gap: "0.75rem" }}>
          {!isSimpleKpDraft && <SummaryCell label="Общий вес (кг)" value={formatOfferNumber(totalWeight)} />}
          <label style={{ display: "flex", gap: "0.5rem", alignItems: "center" }}>
            <input
              type="checkbox"
              checked={deliverySumEnabled}
              onChange={(event) => handleDeliverySumToggle(event.target.checked)}
            />
            Ввести сумму доставки
          </label>
          {deliverySumEnabled && (
            <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
              <FieldWrapper label="Сумма доставки" error={deliverySumError}>
                <div style={{ position: "relative" }}>
                  <input
                    value={deliverySumDraft}
                    onChange={(event) => setDeliverySumDraft(event.target.value)}
                    inputMode="decimal"
                    placeholder="Сумма на весь заказ"
                    style={{
                      width: "100%",
                      border: "1px solid #d0d5dd",
                      borderRadius: 12,
                      padding: "0.8rem 3.5rem 0.8rem 0.9rem",
                      background: "#ffffff",
                    }}
                  />
                  <Button
                    type="button"
                    variant="secondary"
                    onClick={() => void handleApplyDeliverySum()}
                    disabled={isUpdatingDiscount}
                    style={{
                      position: "absolute",
                      right: "0.35rem",
                      top: "50%",
                      transform: "translateY(-50%)",
                      borderRadius: 8,
                      padding: "0.25rem 0.6rem",
                      fontSize: "0.8rem",
                    }}
                  >
                    OK
                  </Button>
                </div>
              </FieldWrapper>
            </div>
          )}
          {!deliverySumEnabled && hasPileLines && pileDeliveryReady && (
            <SummaryCell label="Рейсов свай" value={String(pileTrips)} />
          )}
          {!deliverySumEnabled && hasFbsLmLines && fbsLmDeliveryReady && (
            <SummaryCell label="Рейсов ФБС/ЛС/ЛМ" value={String(fbsLmTrips)} />
          )}
          {!deliverySumEnabled && (hasPlateLines || hasFbsLmLines) && (
            <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
              <FieldWrapper label={mixedDelivery ? "Рейс плит" : "Стоимость рейса"} error={logisticsError}>
                <div style={{ position: "relative" }}>
                  <input
                    value={logisticsCostDraft}
                    onChange={(event) => setLogisticsCostDraft(event.target.value)}
                    inputMode="decimal"
                    placeholder="Стоимость одного рейса"
                    disabled={false}
                    style={{
                      width: "100%",
                      border: "1px solid #d0d5dd",
                      borderRadius: 12,
                      padding: "0.8rem 3.5rem 0.8rem 0.9rem",
                      background: "#ffffff",
                    }}
                  />
                  <Button
                    type="button"
                    variant="secondary"
                    onClick={handleApplyLogisticsCost}
                    disabled={isUpdatingDiscount}
                    style={{
                      position: "absolute",
                      right: "0.35rem",
                      top: "50%",
                      transform: "translateY(-50%)",
                      borderRadius: 8,
                      padding: "0.25rem 0.6rem",
                      fontSize: "0.8rem",
                    }}
                  >
                    OK
                  </Button>
                </div>
              </FieldWrapper>
            </div>
          )}
          {!deliverySumEnabled && hasPileLines && (
            <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
              <FieldWrapper
                label={mixedDelivery ? "Рейс свай" : "Стоимость рейса"}
                error={pileLogisticsError ?? (!mixedDelivery ? logisticsError : null)}
              >
                <div style={{ position: "relative" }}>
                  <input
                    value={mixedDelivery ? pileLogisticsCostDraft : logisticsCostDraft}
                    onChange={(event) => {
                      if (mixedDelivery) {
                        setPileLogisticsCostDraft(event.target.value);
                      } else {
                        setLogisticsCostDraft(event.target.value);
                      }
                    }}
                    inputMode="decimal"
                    placeholder="Стоимость одного рейса"
                    disabled={tripCostDisabled}
                    style={{
                      width: "100%",
                      border: "1px solid #d0d5dd",
                      borderRadius: 12,
                      padding: "0.8rem 3.5rem 0.8rem 0.9rem",
                      background: tripCostDisabled ? "#f2f4f7" : "#ffffff",
                    }}
                  />
                  <Button
                    type="button"
                    variant="secondary"
                    onClick={mixedDelivery ? handleApplyPileLogisticsCost : handleApplyLogisticsCost}
                    disabled={isUpdatingDiscount || tripCostDisabled}
                    style={{
                      position: "absolute",
                      right: "0.35rem",
                      top: "50%",
                      transform: "translateY(-50%)",
                      borderRadius: 8,
                      padding: "0.25rem 0.6rem",
                      fontSize: "0.8rem",
                    }}
                  >
                    OK
                  </Button>
                </div>
              </FieldWrapper>
            </div>
          )}
          {!deliverySumEnabled && !hasPlateLines && !hasPileLines && !hasFbsLmLines && (
            <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
              <FieldWrapper label="Стоимость рейса" error={logisticsError}>
                <input
                  value={logisticsCostDraft}
                  placeholder="Стоимость одного рейса"
                  disabled
                  style={{
                    width: "100%",
                    border: "1px solid #d0d5dd",
                    borderRadius: 12,
                    padding: "0.8rem 0.9rem",
                    background: "#f2f4f7",
                  }}
                />
              </FieldWrapper>
            </div>
          )}
          {!deliverySumEnabled && longPileLengths.length > 0 && (
            <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc", display: "grid", gap: "0.75rem" }}>
              {longPileLengths.map((row) => {
                const meters = formatLongPileMeters(row.length_key);
                const key = String(row.length_key);
                const lengthPending = (row.pending_marks ?? []).length > 0;
                return (
                  <div key={key} style={{ display: "grid", gap: "0.35rem" }}>
                    <FieldWrapper label={`Тариф рейса ${meters}`} error={null}>
                      <Input
                        value={longTariffDrafts[key] ?? ""}
                        onChange={(event) =>
                          setLongTariffDrafts((prev) => ({ ...prev, [key]: event.target.value }))
                        }
                        inputMode="decimal"
                        placeholder="Стоимость рейса"
                      />
                    </FieldWrapper>
                    {!lengthPending && <div>Рейсов {meters}: {row.trips}</div>}
                  </div>
                );
              })}
              {longTariffError && <div style={{ color: "#b42318" }}>{longTariffError}</div>}
              <Button
                type="button"
                variant="secondary"
                onClick={() => void handleApplyLongTariffs()}
                disabled={isUpdatingDiscount}
              >
                Применить тарифы
              </Button>
            </div>
          )}
          {!deliverySumEnabled && pendingFbsLmMarks.length > 0 && (
            <div style={{ border: "1px solid #f5d0a8", borderRadius: 12, padding: "0.9rem", background: "#fff7ed" }}>
              <div style={{ color: "#9a3412", fontWeight: 600, marginBottom: "0.35rem" }}>
                Нет веса в справочнике — доставка ФБС/ЛС/ЛМ не посчитана
              </div>
              {pendingFbsLmMarks.map((mark) => (
                <div key={mark} style={{ color: "#9a3412" }}>
                  {mark}
                </div>
              ))}
            </div>
          )}
          {!deliverySumEnabled && pendingPileMarks.length > 0 && (
            <div style={{ border: "1px solid #f5d0a8", borderRadius: 12, padding: "0.9rem", background: "#fff7ed" }}>
              {pendingPileMarks.map((mark) => {
                const qty = draft.order_data
                  .filter((item) => String(item.mark || item.name || "") === mark)
                  .reduce((acc, item) => acc + (Number(item.qty) || 0), 0);
                return (
                  <FieldWrapper
                    key={mark}
                    label={`Для ${mark} (${qty} шт.) нет нормы загрузки в справочнике. Сколько машин нужно?`}
                    error={null}
                  >
                    <Input
                      value={pileOverrideDrafts[mark] ?? ""}
                      onChange={(event) =>
                        setPileOverrideDrafts((prev) => ({ ...prev, [mark]: event.target.value }))
                      }
                      inputMode="numeric"
                      placeholder="Машин, шт."
                    />
                  </FieldWrapper>
                );
              })}
              <Button type="button" variant="secondary" onClick={() => void handleApplyPileOverrides()} disabled={isUpdatingDiscount}>
                Применить число машин
              </Button>
            </div>
          )}
        </div>
        <div style={{ display: "grid", gap: "0.75rem" }}>
          <SummaryCell label="НДС" value={formatTotalsMoney(serverVat)} />
          <SummaryCell label="Стоимость с НДС" value={formatTotalsMoney(serverTotalWithVat)} />
        </div>
        <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
          <FieldWrapper label="Целевая сумма (₽)" error={targetSumError}>
            <Input
              value={targetSumDraft}
              onChange={(event) => handleTargetSumChange(event.target.value)}
              inputMode="decimal"
              placeholder="Например, 2 000 000"
              disabled={baseProducts <= 0 || derivedDelivery === null}
            />
          </FieldWrapper>
          <Button type="button" variant="secondary" onClick={handleTargetSumSave} disabled={isUpdatingDiscount || baseProducts <= 0 || derivedDelivery === null}>
            Применить сумму
          </Button>
          <FieldWrapper label="Скидка (%)" error={discountError}>
            <Input
              value={discountDraft}
              onChange={(event) => {
                setDiscountDraft(event.target.value);
                const discount = toNumber(event.target.value);
                if (discount === null || derivedDelivery === null) {
                  return;
                }
                const target = targetSumFromDiscountPercent({
                  discountPercent: discount,
                  baseProductsTotalWithVat: baseProducts,
                  deliveryTotal: derivedDelivery,
                });
                if (target !== null) {
                  setTargetSumDraft(String(target).replace(".", ","));
                  setTargetSumError(null);
                }
              }}
              inputMode="decimal"
              placeholder="Например, 5"
            />
          </FieldWrapper>
          <Button type="button" onClick={handleDiscountSave} disabled={isUpdatingDiscount}>
            {isUpdatingDiscount ? "Обновляем..." : "Применить скидку"}
          </Button>
        </div>
      </div>
    </Card>

    <DownloadFilesSection
      draft={draft}
      isSimpleKpDraft={isSimpleKpDraft}
      isPending={isGeneratingFiles}
      isSchemaPending={isGeneratingSchema}
      onGenerate={onGenerateFiles}
      onGenerateSchema={onGenerateSchema}
    />

    <SaveOfferSection
      draft={draft}
      lastSaveResult={lastSaveResult}
      isPending={isSaving}
      onSave={handleSaveWithDiscount}
    />

    {!isSimpleKpDraft && (
      <PlatePriceBreakdownModal
        open={selectedPlateName !== null}
        plateName={selectedPlateName}
        table={selectedBreakdownTable}
        onClose={() => setSelectedPlateName(null)}
      />
    )}

    {(lastSaveResult?.result_card ?? null) && (
      <Card title="Карточка результата">
        <div style={{ display: "grid", gap: "0.5rem" }}>
          <div>Номер КП: {lastSaveResult?.result_card.offer_number}</div>
          <div>Дата: {lastSaveResult?.result_card.offer_date}</div>
          <div>Клиент: {lastSaveResult?.result_card.client_name}</div>
          <div>Менеджер: {lastSaveResult?.result_card.manager_name}</div>
          <div>Сумма: {lastSaveResult?.result_card.total_amount}</div>
          <div>Статус: {lastSaveResult?.result_card.status}</div>
          {lastSaveResult?.result_card.execution_terms && (
            <div>Срок изготовления: {lastSaveResult.result_card.execution_terms}</div>
          )}
        </div>
      </Card>
    )}
    </StepLayout>
  );
};

const SummaryCell = ({ label, value }: { label: string; value: string }) => (
  <div
    style={{
      border: "1px solid #e4e7ec",
      borderRadius: 12,
      padding: "0.9rem",
      background: "#f8fafc",
    }}
  >
    <div style={{ color: "#475467", marginBottom: "0.35rem" }}>{label}</div>
    <strong>{value}</strong>
  </div>
);
