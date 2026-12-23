import { useEffect, useMemo, useState } from "react";
import { useNavigate } from "react-router";
import { Modal } from "@/shared/ui/Modal";
import { Button } from "@/shared/ui/Button";
import { Spinner } from "@/shared/ui/Spinner";
import { Alert } from "@/shared/ui/Alert";
import { FieldWrapper, Input } from "@/shared/ui/Field";
import { formatFrostPair } from "@/features/commercial-offer/lib/concreteSpec";
import {
  discountPercentInRange,
  discountPercentsLabel,
  formatSignedPercent,
  resolvedLineDiscount,
} from "@/features/commercial-offer/lib/lineDiscountDisplay";
import { archiveApi } from "@/features/commercial-archive/api/archiveApi";
import {
  CounterpartyAutocomplete,
  formatCounterpartyRequisites,
} from "@/features/commercial-offer/components/CounterpartyAutocomplete";
import type { CounterpartyShort } from "@/features/commercial-offer/api/counterpartiesApi";
import {
  useArchiveOfferQuery,
  useArchiveDocumentMutation,
  useUpdateDiscountMutation,
  useUpdateLineDiscountMutation,
  useUpdateLogisticsCostMutation,
  useBindCounterpartyMutation,
  useCreateAndBindCounterpartyMutation,
  useExportInvoiceMutation,
  useExportInvoiceCorrectionMutation,
  useSetArchivePaymentMutation,
  useSpecificationQuery,
  useSaveSpecificationMutation,
  useDownloadSpecificationMutation,
  useEnsureDirectoryContractMutation,
  useDirectoryQuery,
} from "@/features/commercial-archive/hooks/useArchiveQueries";
import { DirectoryContractActions } from "@/features/commercial-archive/components/ContractCardList";
import { ContractCardDrawer } from "@/features/commercial-archive/components/ContractCardDrawer";
import type { DirectoryClient } from "@/features/commercial-archive/types/supplyContract";
import {
  isBrokenDirectoryName,
  isRejectedLegalName,
} from "@/features/commercial-archive/lib/partyLegalName";
import {
  holdBadgeLabel,
  holdCreatedByTitle,
  usePromiseHoldQuery,
} from "@/features/factory-capacity/api/promiseQuote";
import {
  cargoDeliveryTripsCount,
} from "@/features/commercial-offer/utils/cargoDeliveryPricing";
import {
  collectLongPileTariffs,
  formatLongPileMeters,
  uniqueMarks,
} from "@/features/commercial-offer/lib/longPileDelivery";
import { formatMoney, statusEmoji } from "@/features/commercial-archive/lib/format";
import {
  SpecificationPanel,
  specificationPanelKey,
} from "@/features/commercial-archive/components/SpecificationPanel";
import type {
  ArchiveOfferDetails,
  ArchiveMarchItem,
  ArchivePileItem,
  ArchiveStepItem,
  SpecificationChoicePayload,
} from "@/features/commercial-archive/types/archive";
import { useWizardDraftStore } from "@/features/commercial-offer/store/wizardDraftStore";
import { DeliveryScheduleDialog } from "@/features/delivery-schedule/components/DeliveryScheduleDialog";
import { useDeliveryScheduleQuery } from "@/features/delivery-schedule/hooks/useDeliveryScheduleQueries";
import {
  aggregateSchedulePlates,
  allocatedByPlate,
  viewToDrafts,
  type OfferPlateForSchedule,
} from "@/features/delivery-schedule/lib/scheduleDraft";
import { downloadFile } from "@/shared/lib/downloadFile";
import { getErrorMessage } from "@/shared/lib/apiError";
import { DeleteConfirmDialog } from "./DeleteConfirmDialog";
import { MoveToProductionDialog } from "./MoveToProductionDialog";
import { KpReadinessBlock } from "./KpReadinessBlock";
import {
  baseProductsTotal,
  discountPercentFromTargetSum,
  formatDiscountPercentInput,
  targetSumFromDiscountPercent,
} from "@/features/commercial-offer/lib/discountFromTargetSum";

const DISCOUNT_RANGE_ERROR = "Скидка должна быть числом от -100 до 100.";

const offerLinePercents = (offer: ArchiveOfferDetails): number[] => {
  const header = offer.finance.discount_percent;
  const lines = [
    ...offer.plates,
    ...(offer.piles ?? []),
    ...(offer.steps ?? []),
    ...(offer.marches ?? []),
    ...(offer.bridge_piles ?? []),
    ...(offer.composite_piles ?? []),
    ...(offer.fbs ?? []),
  ];
  return lines.map((line) => resolvedLineDiscount(line.discount_percent, header));
};

const DELIVERY_SCHEDULE_EDITABLE_STATUSES = new Set(["в работе", "На СГП"]);
/** График поставки недоступен в секции «В архиве» — только после перевода в производство. */
const DELIVERY_SCHEDULE_HIDDEN_STATUSES = new Set(["в архиве", "на согласовании", "ждёт цену"]);
const CONSTRUCTOR_STATUSES = new Set(["в архиве", "на согласовании", "ждёт цену"]);
const DISABLED_ACTION_STYLE = {
  background: "#98a2b3",
  border: "1px solid #98a2b3",
  color: "#ffffff",
};

const INVOICE_WAREHOUSES = [
  "Склад Готовой Продукции",
  "Склад покупных товаров (для перепродажи)",
  "БСУ склад",
  "Сырье склад производства",
  "Полуфабрикаты склад производства",
] as const;

function hasText(value: string | null | undefined): boolean {
  return Boolean(value?.trim());
}

const STALE_SPECIFICATION_TITLE =
  "Условия оплаты в спецификации устарели: откройте спецификацию и сохраните их снова";

function productionGateTitle(offer: ArchiveOfferDetails, simpleProduct: boolean): string | undefined {
  const hasNumber = hasText(offer.order_number_1c);
  const paid = hasText(offer.paid_at);
  if (simpleProduct && hasNumber && paid) {
    return "скоро";
  }
  if (!hasNumber) {
    return "нужен номер счёта";
  }
  if (!paid) {
    return "после оплаты";
  }
  if (simpleProduct) {
    return "скоро";
  }
  if (!offer.specification_saved) {
    return "сначала спецификация";
  }
  if (offer.specification_stale_custom) {
    return STALE_SPECIFICATION_TITLE;
  }
  return undefined;
}

function OrderPhaseHeader({
  offer,
  simpleProduct,
  busy,
  onSend,
  onCorrect,
  onPay,
  onProduce,
  onOpenSpecification,
}: {
  offer: ArchiveOfferDetails;
  simpleProduct: boolean;
  busy: boolean;
  onSend: () => void;
  onCorrect: () => void;
  onPay: (paid: boolean) => void;
  onProduce: () => void;
  onOpenSpecification: () => void;
}) {
  const status = offer.status;
  if (status !== "в архиве" && status !== "на согласовании") {
    return null;
  }
  const hasNumber = hasText(offer.order_number_1c);
  const paid = hasText(offer.paid_at);
  const exportBlock =
    status === "в архиве"
      ? offer.counterparty_id == null
        ? "Сначала занесите контрагента"
        : offer.invoice_export_block?.trim() || null
      : null;
  const canProduce =
    status === "на согласовании" &&
    hasNumber &&
    paid &&
    !simpleProduct &&
    Boolean(offer.specification_saved) &&
    !offer.specification_stale_custom;
  const phaseLine =
    status === "в архиве"
      ? exportBlock
        ? null
        : "КП · ещё не в 1С"
      : hasNumber
        ? `Счёт ${offer.order_number_1c}`
        : "Счёт · номер ещё не пришёл из 1С";
  const hint =
    status === "на согласовании" && !hasNumber && offer.correction_pending
      ? "Исправление отправится, когда номер будет известен"
      : null;
  const quiet =
    status === "на согласовании" && hasNumber && !offer.correction_pending
      ? "В 1С ушло без правок"
      : null;
  const productionTitle = productionGateTitle(offer, simpleProduct);

  return (
    <div data-testid="order-phase" style={{ display: "grid", gap: "0.45rem", marginTop: "0.75rem" }}>
      {phaseLine && <div style={{ fontWeight: 600 }}>{phaseLine}</div>}
      {hasText(offer.invoice_warehouse) && (
        <div data-testid="invoice-warehouse">Склад: {offer.invoice_warehouse}</div>
      )}
      {quiet && <div style={{ color: "#667085", fontSize: "0.9rem" }}>{quiet}</div>}
      {hint && <div style={{ color: "#475467" }}>{hint}</div>}
      <div style={{ display: "flex", gap: "0.5rem", flexWrap: "wrap" }}>
        {status === "в архиве" && (
          <Button
            variant="primary"
            disabled={busy || Boolean(exportBlock)}
            title={exportBlock ?? undefined}
            style={exportBlock ? DISABLED_ACTION_STYLE : undefined}
            onClick={() => {
              if (busy || exportBlock) {
                return;
              }
              onSend();
            }}
          >
            Отправить в 1С
          </Button>
        )}
        {status === "на согласовании" && offer.correction_pending && hasNumber && (
          <Button
            variant={canProduce ? "secondary" : "primary"}
            disabled={busy}
            onClick={onCorrect}
          >
            Отправить исправление
          </Button>
        )}
        {status === "на согласовании" && (
          <Button
            variant={canProduce ? "primary" : "secondary"}
            disabled={busy || !canProduce}
            title={productionTitle}
            style={canProduce ? undefined : DISABLED_ACTION_STYLE}
            onClick={onProduce}
          >
            В производство
          </Button>
        )}
        {status === "на согласовании" && (
          <Button variant="secondary" disabled={busy} onClick={() => onPay(!paid)}>
            {paid ? "Снять оплату" : "Оплачен"}
          </Button>
        )}
        {status === "на согласовании" && (
          <Button type="button" variant="secondary" disabled={busy} onClick={onOpenSpecification}>
            Спецификация
          </Button>
        )}
      </div>
      {exportBlock && <div style={{ color: "#667085", fontSize: "0.9rem" }}>{exportBlock}</div>}
    </div>
  );
}

type Props = {
  open: boolean;
  kpId: number | null;
  onClose: () => void;
};

const PLATES_PREVIEW = 10;

const resolvePileItems = (offer: ArchiveOfferDetails): ArchivePileItem[] => {
  if (offer.piles && offer.piles.length > 0) {
    return offer.piles;
  }
  return offer.plates.map((plate, index) => ({
    position_number: plate.position_number ?? index + 1,
    mark: plate.plate_name,
    concrete_grade: "—",
    qty: plate.qty,
    unit_price: plate.unit_price,
    discounted_price: plate.discounted_price,
  }));
};

const resolveStepItems = (offer: ArchiveOfferDetails): ArchiveStepItem[] => offer.steps ?? [];

const resolveBridgePileItems = (offer: ArchiveOfferDetails): ArchivePileItem[] => {
  if (offer.bridge_piles && offer.bridge_piles.length > 0) {
    return offer.bridge_piles;
  }
  return [];
};

const resolveCompositePileItems = (offer: ArchiveOfferDetails): ArchivePileItem[] => {
  if (offer.composite_piles && offer.composite_piles.length > 0) {
    return offer.composite_piles;
  }
  return [];
};

const resolveFbsItems = (offer: ArchiveOfferDetails): ArchivePileItem[] => {
  if (offer.fbs && offer.fbs.length > 0) {
    return offer.fbs;
  }
  return [];
};

const resolveMarchItems = (offer: ArchiveOfferDetails): ArchiveMarchItem[] => {
  if (offer.marches && offer.marches.length > 0) {
    return offer.marches;
  }
  return offer.plates.map((plate, index) => ({
    position_number: plate.position_number ?? index + 1,
    mark: plate.plate_name,
    concrete_grade: "—",
    qty: plate.qty,
    unit_price: plate.unit_price,
    discounted_price: plate.discounted_price,
  }));
};

const MISSING_SUPPLY_CONTRACT = "Нет действующего договора поставки";
const WAIT_INVOICE_NUMBER = "Дождитесь номера счёта";

function invoiceIdsReady(offer: ArchiveOfferDetails): boolean {
  if (!hasText(offer.order_number_1c)) {
    return false;
  }
  if ("uid_order_1c" in offer && !hasText(offer.uid_order_1c)) {
    return false;
  }
  if ("uid_kp_1c" in offer && !hasText(offer.uid_kp_1c)) {
    return false;
  }
  return true;
}

function PartySwapForm({
  currentId,
  currentName,
  currentInn,
  pending,
  errorText,
  inArchive,
  onBind,
  onCreate,
}: {
  currentId: number;
  currentName: string;
  currentInn?: string | null;
  pending: boolean;
  errorText: string | null;
  inArchive: boolean;
  onBind: (counterpartyId: number) => void;
  onCreate: (body: {
    name: string;
    code_1c: string;
    inn: string | null;
    kpp: string | null;
  }) => void;
}) {
  const [query, setQuery] = useState("");
  const [selected, setSelected] = useState<DirectoryClient | null>(null);
  const [legalName, setLegalName] = useState("");
  const [code, setCode] = useState("");
  const [inn, setInn] = useState("");
  const [kpp, setKpp] = useState("");
  const needle = query.trim();
  const directory = useDirectoryQuery(needle);
  const items = needle.length >= 2 ? (directory.data?.items ?? []) : [];
  const contractNumber = selected?.contract?.number?.trim() ?? "";
  const selectedBroken =
    selected != null &&
    isBrokenDirectoryName(selected.name, selected.inn, selected.code);
  const sameClient = selected != null && selected.id === currentId;
  const missingContract = selected != null && contractNumber.length === 0;
  const repairName = legalName.trim() || (!isRejectedLegalName(needle) ? needle : "");
  const repairCode = (code.trim() || selected?.code || "").trim();
  const snapshotBroken =
    isBrokenDirectoryName(currentName, currentInn, selected?.code) ||
    isRejectedLegalName(currentName);
  const canRepair =
    selectedBroken &&
    repairName.length > 0 &&
    !isRejectedLegalName(repairName) &&
    repairCode.length > 0 &&
    (inArchive || sameClient || contractNumber.length > 0);
  const canRepairSnapshot =
    selected != null &&
    !selectedBroken &&
    sameClient &&
    snapshotBroken &&
    selected.name.trim().length > 0 &&
    !isRejectedLegalName(selected.name) &&
    (selected.code || "").trim().length > 0;
  const canPick =
    selected != null &&
    !selectedBroken &&
    !sameClient &&
    (inArchive || contractNumber.length > 0);
  const codeValueReady = code.trim().length > 0;
  const sameTypedName = needle === currentName.trim();
  const typedNameRejected = isRejectedLegalName(needle);
  const canCreate =
    selected == null &&
    needle.length > 0 &&
    !typedNameRejected &&
    (codeValueReady || (inArchive && !sameTypedName));

  return (
    <div style={{ display: "grid", gap: "0.5rem" }}>
      <FieldWrapper label="Найти юрлицо">
        <Input
          value={query}
          onChange={(event) => {
            setQuery(event.target.value);
            setSelected(null);
          }}
          placeholder="Имя, ИНН или код"
        />
      </FieldWrapper>
      {items.length > 0 && (
        <ul
          aria-label="Юрлица"
          style={{ listStyle: "none", margin: 0, padding: 0, display: "grid", gap: "0.35rem" }}
        >
          {items.map((item) => {
            const number = item.contract?.number?.trim() ?? "";
            return (
              <li key={item.id}>
                <button
                  type="button"
                  onClick={() => {
                    setSelected(item);
                    if (isBrokenDirectoryName(item.name, item.inn, item.code)) {
                      setCode(item.code);
                      setLegalName(isRejectedLegalName(needle) ? "" : needle);
                    }
                  }}
                >
                  {item.name}
                  {number ? ` · ${number}` : ""}
                </button>
              </li>
            );
          })}
        </ul>
      )}
      {selected && (
        <div style={{ color: "#475467", fontSize: "0.9rem" }}>
          {selected.name}
          {selected.inn ? ` · ИНН ${selected.inn}` : ""}
          {contractNumber ? (
            <>
              {" · "}
              <span>{contractNumber}</span>
            </>
          ) : null}
        </div>
      )}
      {missingContract && <div>{MISSING_SUPPLY_CONTRACT}</div>}
      {(selected == null || selectedBroken) && (
        <>
          {selectedBroken && (
            <FieldWrapper label="Юридическое наименование">
              <Input
                value={legalName}
                onChange={(event) => setLegalName(event.target.value)}
                placeholder="Наименование из карточки 1С"
                data-testid="swap-party-legal-name"
              />
            </FieldWrapper>
          )}
          <FieldWrapper label="Код 1С">
            <Input
              value={code}
              onChange={(event) => setCode(event.target.value)}
              placeholder="Код из карточки 1С"
              data-testid="swap-party-code"
            />
          </FieldWrapper>
          <FieldWrapper label="ИНН">
            <Input
              value={inn}
              onChange={(event) => setInn(event.target.value)}
              placeholder="Необязательно"
              data-testid="swap-party-inn"
            />
          </FieldWrapper>
          <FieldWrapper label="КПП">
            <Input
              value={kpp}
              onChange={(event) => setKpp(event.target.value)}
              placeholder="Необязательно"
              data-testid="swap-party-kpp"
            />
          </FieldWrapper>
        </>
      )}
      <Button
        type="button"
        variant="secondary"
        disabled={pending || !(canPick || canCreate || canRepair || canRepairSnapshot)}
        onClick={() => {
          if (pending) {
            return;
          }
          if (selectedBroken) {
            if (!canRepair) {
              return;
            }
            onCreate({
              name: repairName,
              code_1c: repairCode,
              inn: inn.trim() || selected?.inn || null,
              kpp: kpp.trim() || selected?.kpp || null,
            });
            return;
          }
          if (canRepairSnapshot && selected) {
            onCreate({
              name: selected.name.trim(),
              code_1c: (selected.code || "").trim(),
              inn: selected.inn,
              kpp: selected.kpp,
            });
            return;
          }
          if (selected) {
            if (selected.id === currentId) {
              return;
            }
            if (!inArchive && !contractNumber) {
              return;
            }
            onBind(selected.id);
            return;
          }
          const name = needle;
          const codeValue = code.trim();
          if (!name || isRejectedLegalName(name)) {
            return;
          }
          if (!codeValue && !inArchive) {
            return;
          }
          if (!codeValue && inArchive && name === currentName.trim()) {
            return;
          }
          onCreate({
            name,
            code_1c: codeValue,
            inn: inn.trim() || null,
            kpp: kpp.trim() || null,
          });
        }}
      >
        Подтвердить смену
      </Button>
      {errorText && <Alert tone="error">{errorText}</Alert>}
    </div>
  );
}

const directoryChoiceClient = (
  offer: ArchiveOfferDetails,
  items: DirectoryClient[] | undefined,
): DirectoryClient => {
  const counterpartyId = offer.counterparty_id ?? 0;
  const found = items?.find((item) => item.id === counterpartyId);
  if (found) {
    return found;
  }
  return {
    id: counterpartyId,
    name: offer.customer_name || "",
    inn: offer.customer_inn ?? null,
    kpp: offer.customer_kpp ?? null,
    code: "",
    contract: null,
    linkable: null,
    candidates: [],
  };
};

const formatLinePrice = (discountedPrice: number | null, unitPrice: number | null): string => {
  if (discountedPrice !== null) {
    return formatMoney(discountedPrice);
  }
  if (unitPrice !== null) {
    return formatMoney(unitPrice);
  }
  return "—";
};

export const OfferDetailsDrawer = ({ open, kpId, onClose }: Props) => {
  const navigate = useNavigate();
  const { dispatch } = useWizardDraftStore();
  const query = useArchiveOfferQuery(open ? kpId : null);
  const [showAllPlates, setShowAllPlates] = useState(false);
  const [moveOpen, setMoveOpen] = useState(false);
  const [discountDraft, setDiscountDraft] = useState("");
  const [targetSumDraft, setTargetSumDraft] = useState("");
  const [logisticsDraft, setLogisticsDraft] = useState("");
  const [deliverySumEnabled, setDeliverySumEnabled] = useState(false);
  const [deliverySumDraft, setDeliverySumDraft] = useState("");
  const [deliverySumError, setDeliverySumError] = useState<string | null>(null);
  const [pileLogisticsDraft, setPileLogisticsDraft] = useState("");
  const [pileOverrideDrafts, setPileOverrideDrafts] = useState<Record<string, string>>({});
  const [longTariffDrafts, setLongTariffDrafts] = useState<Record<string, string>>({});
  const [discountError, setDiscountError] = useState<string | null>(null);
  const [targetSumError, setTargetSumError] = useState<string | null>(null);
  const [logisticsError, setLogisticsError] = useState<string | null>(null);
  const [deleteOpen, setDeleteOpen] = useState(false);
  const [resumePending, setResumePending] = useState(false);
  const [resumeError, setResumeError] = useState<string | null>(null);
  const [bindSelected, setBindSelected] = useState<CounterpartyShort | null>(null);
  const [bindName, setBindName] = useState("");
  const [bindLegalName, setBindLegalName] = useState("");
  const [bindCode1c, setBindCode1c] = useState("");
  const [bindInn, setBindInn] = useState("");
  const [bindKpp, setBindKpp] = useState("");
  const [recordedContract, setRecordedContract] = useState<{
    kpId: number;
    counterpartyId: number;
  } | null>(null);
  const [contractError, setContractError] = useState<string | null>(null);
  const [contractChoiceOpen, setContractChoiceOpen] = useState(false);
  const [assembleOpen, setAssembleOpen] = useState(false);
  const [swapOpen, setSwapOpen] = useState(false);

  const discountMutation = useUpdateDiscountMutation();
  const lineDiscountMutation = useUpdateLineDiscountMutation();
  const logisticsMutation = useUpdateLogisticsCostMutation();
  const bindMutation = useBindCounterpartyMutation();
  const createBindMutation = useCreateAndBindCounterpartyMutation();
  const ensureContract = useEnsureDirectoryContractMutation();
  const offerForDirectory = query.data;
  const directoryNeedle = contractChoiceOpen
    ? offerForDirectory?.customer_inn?.trim() || offerForDirectory?.customer_name?.trim() || ""
    : "";
  const directoryQuery = useDirectoryQuery(directoryNeedle);
  const exportInvoiceMutation = useExportInvoiceMutation();
  const correctionMutation = useExportInvoiceCorrectionMutation();
  const paymentMutation = useSetArchivePaymentMutation();
  const schemaMutation = useArchiveDocumentMutation("schema");
  const [specOpen, setSpecOpen] = useState(false);
  const [specError, setSpecError] = useState<string | null>(null);
  const specQuery = useSpecificationQuery(specOpen && kpId !== null ? kpId : null);
  const saveSpec = useSaveSpecificationMutation();
  const downloadSpec = useDownloadSpecificationMutation();
  const saveSpecificationChoice = async (
    targetKpId: number,
    choice: SpecificationChoicePayload,
    downloadFormat: "xlsx" | "pdf" | null,
  ) => {
    setSpecError(null);
    try {
      await saveSpec.mutateAsync({ kpId: targetKpId, choice });
      if (downloadFormat) {
        await downloadSpec.mutateAsync({ kpId: targetKpId, format: downloadFormat });
      }
    } catch (error) {
      setSpecError(getErrorMessage(error));
    }
  };
  const financePending = discountMutation.isPending || logisticsMutation.isPending;
  const [scheduleOpen, setScheduleOpen] = useState(false);
  const [warehousePick, setWarehousePick] = useState<null | "create" | "correction">(null);

  const offer = query.data;
  const linePercents = offer ? offerLinePercents(offer) : [];
  const discountSummary = offer
    ? linePercents.length > 0
      ? discountPercentsLabel(linePercents)
      : formatSignedPercent(offer.finance.discount_percent ?? 0)
    : "";
  const discountsDiffer = discountSummary === "разная";
  const contractRecorded =
    offer != null &&
    recordedContract?.kpId === offer.kp_id &&
    recordedContract.counterpartyId === offer.counterparty_id;
  const phaseOffer =
    offer &&
    contractRecorded &&
    offer.invoice_export_block?.trim() === MISSING_SUPPLY_CONTRACT
      ? { ...offer, invoice_export_block: null }
      : offer;
  useEffect(() => {
    setBindSelected(null);
    setBindName(offer?.customer_name ?? "");
    setBindCode1c("");
    setBindInn("");
    setBindKpp("");
    setSpecOpen(false);
    setSpecError(null);
    setContractChoiceOpen(false);
    setAssembleOpen(false);
    setContractError(null);
    setSwapOpen(false);
  }, [offer?.kp_id, offer?.counterparty_id]);
  const holdQuery = usePromiseHoldQuery(
    open && offer?.status === "в архиве" ? offer.kp_id : null,
  );
  const activeHold = holdQuery.data ?? null;
  const isPileOffer = offer?.product_type === "piles";
  const isStepOffer = offer?.product_type === "steps";
  const isMarchOffer = offer?.product_type === "marches";
  const isBridgePileOffer = offer?.product_type === "bridge_piles";
  const isCompositePileOffer = offer?.product_type === "composite_piles";
  const isFbsOffer = offer?.product_type === "fbs";
  const isSimpleProductOffer =
    isPileOffer ||
    isStepOffer ||
    isMarchOffer ||
    isBridgePileOffer ||
    isCompositePileOffer ||
    isFbsOffer;
  const canEditInConstructor = offer?.status != null && CONSTRUCTOR_STATUSES.has(offer.status);
  const phaseBusy =
    exportInvoiceMutation.isPending || correctionMutation.isPending || paymentMutation.isPending;
  const showReadiness =
    !isSimpleProductOffer && (offer?.status === "в работе" || offer?.status === "На СГП");
  const canShowDeliverySchedule =
    !isSimpleProductOffer &&
    offer?.status != null &&
    !DELIVERY_SCHEDULE_HIDDEN_STATUSES.has(offer.status);
  const canEditDeliverySchedule =
    Boolean(
      canShowDeliverySchedule &&
        offer?.status &&
        DELIVERY_SCHEDULE_EDITABLE_STATUSES.has(offer.status),
    );
  const scheduleQuery = useDeliveryScheduleQuery(
    open && offer && canShowDeliverySchedule ? offer.kp_id : null,
  );
  const hasDeliverySchedule = scheduleQuery.data != null;
  const schedulePlates: OfferPlateForSchedule[] = useMemo(() => {
    if (!offer || isSimpleProductOffer) {
      return [];
    }
    const livePlates = offer.plates
      .filter((plate): plate is typeof plate & { id: number } => typeof plate.id === "number" && plate.id > 0)
      .map((plate) => ({
        id: plate.id,
        plate_name: plate.plate_name,
        qty: plate.qty,
        position_number: plate.position_number,
        origin_plate_id: plate.origin_plate_id ?? null,
      }));
    const aggregated = aggregateSchedulePlates(livePlates);
    const savedDrafts = viewToDrafts(scheduleQuery.data);
    if (savedDrafts.length === 0) {
      return aggregated;
    }
    const promised = allocatedByPlate(savedDrafts);
    return aggregated.map((plate) => ({
      ...plate,
      qty: Math.max(plate.qty, promised.get(plate.id) ?? 0),
    }));
  }, [offer, isSimpleProductOffer, scheduleQuery.data]);
  const pileItems = offer && isPileOffer ? resolvePileItems(offer) : [];
  const stepItems = offer && isStepOffer ? resolveStepItems(offer) : [];
  const marchItems = offer && isMarchOffer ? resolveMarchItems(offer) : [];
  const bridgePileItems = offer && isBridgePileOffer ? resolveBridgePileItems(offer) : [];
  const compositePileItems = offer && isCompositePileOffer ? resolveCompositePileItems(offer) : [];
  const fbsItems = offer && isFbsOffer ? resolveFbsItems(offer) : [];
  const allProductItems = offer
    ? isPileOffer
      ? pileItems
      : isStepOffer
        ? stepItems
        : isMarchOffer
          ? marchItems
          : isBridgePileOffer
            ? bridgePileItems
            : isCompositePileOffer
              ? compositePileItems
              : isFbsOffer
                ? fbsItems
                : offer.plates
    : [];
  const baseProducts = baseProductsTotal(allProductItems as unknown as Array<Record<string, unknown>>);
  const deliveryTotal = offer?.delivery_service_total_rub ?? 0;
  const savedTargetSum =
    offer && Number.isFinite(offer.finance.total_amount) ? offer.finance.total_amount : null;
  const orderItemsCount = isPileOffer
    ? pileItems.length
    : isStepOffer
      ? stepItems.length
      : isMarchOffer
        ? marchItems.length
        : isBridgePileOffer
          ? bridgePileItems.length
          : isCompositePileOffer
            ? compositePileItems.length
            : isFbsOffer
              ? fbsItems.length
              : (offer?.plates.length ?? 0);
  const itemsToShow = offer
    ? showAllPlates
      ? isPileOffer
        ? pileItems
        : isStepOffer
          ? stepItems
          : isMarchOffer
            ? marchItems
            : isBridgePileOffer
              ? bridgePileItems
              : isCompositePileOffer
                ? compositePileItems
                : isFbsOffer
                  ? fbsItems
                  : offer.plates
      : isPileOffer
        ? pileItems.slice(0, PLATES_PREVIEW)
        : isStepOffer
          ? stepItems.slice(0, PLATES_PREVIEW)
          : isMarchOffer
            ? marchItems.slice(0, PLATES_PREVIEW)
            : isBridgePileOffer
              ? bridgePileItems.slice(0, PLATES_PREVIEW)
              : isCompositePileOffer
                ? compositePileItems.slice(0, PLATES_PREVIEW)
                : isFbsOffer
                  ? fbsItems.slice(0, PLATES_PREVIEW)
                  : offer.plates.slice(0, PLATES_PREVIEW)
    : [];

  useEffect(() => {
    if (offer) {
      const percents = offerLinePercents(offer);
      const summary = percents.length > 0 ? discountPercentsLabel(percents) : "";
      setDiscountDraft(
        summary === "разная"
          ? ""
          : formatDiscountPercentInput(percents[0] ?? offer.finance.discount_percent ?? 0),
      );
      setTargetSumDraft(savedTargetSum === null ? "" : String(savedTargetSum).replace(".", ","));
      setLogisticsDraft(String(offer.logistics_cost ?? 0).replace(".", ","));
      setPileLogisticsDraft(String(offer.pile_logistics_cost ?? 0).replace(".", ","));
      setDeliverySumEnabled(Boolean(offer.delivery_sum_enabled));
      setDeliverySumDraft(
        typeof offer.delivery_sum_rub === "number" && Number.isFinite(offer.delivery_sum_rub)
          ? String(offer.delivery_sum_rub).replace(".", ",")
          : "",
      );
      setDeliverySumError(null);
      const nextOverrides: Record<string, string> = {};
      for (const mark of pileQuestionMarks(offer)) {
        const saved = offer.pile_trip_overrides?.[mark];
        nextOverrides[mark] = saved === undefined ? "" : String(saved);
      }
      setPileOverrideDrafts(nextOverrides);
      const nextTariffs: Record<string, string> = {};
      if (offer.long_pile_delivery_enabled) {
        for (const row of offer.long_pile_lengths ?? []) {
          const cost = row.trip_cost;
          nextTariffs[String(row.length_key)] =
            cost === null || cost === undefined ? "" : String(cost).replace(".", ",");
        }
      }
      setLongTariffDrafts(nextTariffs);
      setDiscountError(null);
      setTargetSumError(null);
      setLogisticsError(null);
      setResumeError(null);
    }
  }, [
    offer,
    offer?.kp_id,
    offer?.finance.discount_percent,
    offer?.logistics_cost,
    offer?.pile_logistics_cost,
    offer?.delivery_sum_enabled,
    offer?.delivery_sum_rub,
    offer?.delivery_service_total_rub,
    savedTargetSum,
  ]);

  const openInConstructor = async (landing: "append" | "result") => {
    if (!offer || resumePending) {
      return;
    }
    setResumePending(true);
    setResumeError(null);
    try {
      const draft = await archiveApi.resume(offer.kp_id);
      if (landing === "result") {
        dispatch({ type: "set-save-result", payload: null });
      }
      dispatch({ type: "hydrate-draft", payload: draft });
      if (landing === "append") {
        dispatch({ type: "start-append-cycle" });
      } else {
        // Hydrate keeps a local input-step (plates/…) on purpose for the live wizard;
        // archive «Редактировать» must force result before navigate so re-hydrate cannot pin input again.
        dispatch({ type: "set-step", step: "result" });
      }
      navigate(`/new?draft=${encodeURIComponent(draft.draft_id)}`);
      onClose();
    } catch (error) {
      setResumeError(getErrorMessage(error));
    } finally {
      setResumePending(false);
    }
  };

  const applyDiscount = async (discount: number) => {
    if (!offer) {
      return;
    }
    await discountMutation.mutateAsync({ kpId: offer.kp_id, discount });
  };

  const requestDiscountApply = (discount: number) => {
    void applyDiscount(discount);
  };

  const handleDiscountOk = () => {
    if (!offer) {
      return;
    }
    const parsed = parseNumberField(discountDraft);
    if (parsed === null || !discountPercentInRange(parsed)) {
      setDiscountError(DISCOUNT_RANGE_ERROR);
      return;
    }
    setDiscountError(null);
    const target = targetSumFromDiscountPercent({
      discountPercent: parsed,
      baseProductsTotalWithVat: baseProducts,
      deliveryTotal,
    });
    if (target === null) {
      setDiscountError("Нет позиций для расчёта скидки.");
      return;
    }
    setTargetSumDraft(String(target).replace(".", ","));
    requestDiscountApply(parsed);
  };

  const saveLineDiscount = (lineId: string | null | undefined, current: number, raw: string) => {
    if (!offer || !lineId) {
      return;
    }
    const parsed = parseNumberField(raw);
    if (parsed === null || !discountPercentInRange(parsed)) {
      setDiscountError(DISCOUNT_RANGE_ERROR);
      return;
    }
    setDiscountError(null);
    if (Math.abs(parsed - current) < 0.0000001) {
      return;
    }
    void lineDiscountMutation.mutateAsync({ kpId: offer.kp_id, lineId, discount: parsed });
  };

  const handleTargetSumChange = (value: string) => {
    setTargetSumDraft(value);
    const target = parseNumberField(value);
    if (target === null) {
      setTargetSumError(value.trim() ? "Введите корректную целевую сумму." : null);
      return;
    }
    const result = discountPercentFromTargetSum({
      targetTotalWithVat: target,
      baseProductsTotalWithVat: baseProducts,
      deliveryTotal,
    });
    if (!result.ok) {
      setTargetSumError(result.error);
      return;
    }
    setTargetSumError(null);
    setDiscountError(null);
    setDiscountDraft(formatDiscountPercentInput(result.discountPercent));
  };

  const handleTargetSumOk = () => {
    const target = parseNumberField(targetSumDraft);
    if (target === null) {
      setTargetSumError("Введите корректную целевую сумму.");
      return;
    }
    const result = discountPercentFromTargetSum({
      targetTotalWithVat: target,
      baseProductsTotalWithVat: baseProducts,
      deliveryTotal,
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
    if (!offer) {
      return;
    }
    setDeliverySumEnabled(checked);
    setDeliverySumError(null);
    if (!checked && offer.delivery_sum_enabled) {
      void logisticsMutation.mutateAsync({
        kpId: offer.kp_id,
        logisticsCost: offer.logistics_cost ?? 0,
        deliverySumEnabled: false,
      });
    }
  };

  const handleDeliverySumOk = async () => {
    if (!offer) {
      return;
    }
    const parsed = parseNumberField(deliverySumDraft);
    if (deliverySumDraft.trim() === "" || parsed === null || parsed < 0) {
      setDeliverySumError(
        parsed !== null && parsed < 0
          ? "Сумма доставки должна быть числом не меньше 0."
          : "Введите сумму доставки.",
      );
      return;
    }
    setDeliverySumError(null);
    await logisticsMutation.mutateAsync({
      kpId: offer.kp_id,
      logisticsCost: offer.logistics_cost ?? 0,
      deliverySumEnabled: true,
      deliverySumRub: parsed,
    });
    setDeliverySumDraft(String(parsed).replace(".", ","));
  };

  const handleLogisticsOk = async () => {
    if (!offer) {
      return;
    }
    const parsed = parseNumberField(logisticsDraft);
    if (parsed === null || parsed < 0) {
      setLogisticsError("Стоимость рейса должна быть числом не меньше 0.");
      return;
    }
    const hasPileItems = (offer.piles?.length ?? 0) > 0 || (offer.bridge_piles?.length ?? 0) > 0;
    const hasPlateItems = (offer.plates?.length ?? 0) > 0;
    let pileLogisticsCost: number | undefined;
    if (hasPileItems) {
      const pileParsed = parseNumberField(hasPlateItems ? pileLogisticsDraft : logisticsDraft);
      if (pileParsed === null || pileParsed < 0) {
        setLogisticsError("Стоимость рейса свай должна быть числом не меньше 0.");
        return;
      }
      pileLogisticsCost = pileParsed;
    }
    const overrides: Record<string, number> = { ...(offer.pile_trip_overrides ?? {}) };
    for (const mark of pileQuestionMarks(offer)) {
      const n = parseNumberField(pileOverrideDrafts[mark] ?? "");
      if (n === null || n < 0 || !Number.isInteger(n)) {
        setLogisticsError("Число машин должно быть целым числом не меньше 0.");
        return;
      }
      overrides[mark] = n;
    }
    let longPileDelivery: Record<string, { trip_cost: number }> | undefined;
    if (offer.long_pile_delivery_enabled) {
      const collected = collectLongPileTariffs(offer.long_pile_lengths ?? [], longTariffDrafts);
      if (!collected.ok) {
        setLogisticsError(collected.error);
        return;
      }
      longPileDelivery = collected.tariffs;
    }
    setLogisticsError(null);
    await logisticsMutation.mutateAsync({
      kpId: offer.kp_id,
      logisticsCost: hasPlateItems ? parsed : offer.logistics_cost ?? 0,
      pileLogisticsCost,
      pileTripOverrides: Object.keys(overrides).length > 0 ? overrides : undefined,
      longPileDelivery,
    });
    setLogisticsDraft(String(parsed).replace(".", ","));
  };

  const clientTrips = offer ? cargoDeliveryTripsCount(Math.max(0, offer.total_cargo_weight_kg ?? 0)) : 0;
  const tripCountHint =
    deliverySumEnabled || clientTrips <= 0 ? "" : ` (${tripsRussianLabel(clientTrips)})`;
  const showTripControls = !deliverySumEnabled;
  const deliverySumEditor = (
    <div style={{ display: "grid", gap: "0.75rem" }}>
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
                disabled={financePending}
                style={{
                  width: "100%",
                  border: "1px solid #d0d5dd",
                  borderRadius: 12,
                  padding: "0.8rem 3.5rem 0.8rem 0.9rem",
                  background: "#ffffff",
                  boxSizing: "border-box",
                }}
              />
              <Button
                type="button"
                variant="secondary"
                onClick={() => void handleDeliverySumOk()}
                disabled={financePending}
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
    </div>
  );
  const hasPileItems = (offer?.piles?.length ?? 0) > 0 || (offer?.bridge_piles?.length ?? 0) > 0;
  const hasPlateItems = (offer?.plates?.length ?? 0) > 0;
  const hasFbsLmItems =
    (offer?.fbs?.length ?? 0) > 0 || (offer?.steps?.length ?? 0) > 0 || (offer?.marches?.length ?? 0) > 0;
  const showFbsLmTrips =
    Boolean(offer?.fbs_lm_delivery_enabled) &&
    offer?.fbs_lm_delivery_ready !== false &&
    hasFbsLmItems;
  const fbsLmPendingMarks = offer?.fbs_lm_delivery_enabled ? (offer.fbs_lm_pending_marks ?? []) : [];
  const bindSelectedBroken =
    bindSelected != null &&
    isBrokenDirectoryName(bindSelected.name, bindSelected.inn, bindSelected.code_1c);
  const canBindExisting = Boolean(bindSelected) && !bindSelectedBroken;
  const bindRepairName = bindLegalName.trim();
  const bindRepairCode = (bindCode1c.trim() || bindSelected?.code_1c || "").trim();
  const canRepairBind =
    bindSelectedBroken &&
    bindRepairName.length > 0 &&
    !isRejectedLegalName(bindRepairName) &&
    bindRepairCode.length > 0;
  const canCreate =
    (!bindSelected &&
      bindName.trim().length > 0 &&
      !isRejectedLegalName(bindName) &&
      bindCode1c.trim().length > 0) ||
    canRepairBind;
  const bindPending = bindMutation.isPending || createBindMutation.isPending;

  return (
    <Modal
      open={open}
      onClose={() => {
        if (warehousePick !== null) {
          setWarehousePick(null);
          return;
        }
        onClose();
      }}
      title={
        offer ? (
          <span style={{ display: "inline-flex", alignItems: "center", gap: "0.5rem", flexWrap: "wrap" }}>
            <span>КП №{offer.kp_id}</span>
            {canShowDeliverySchedule && hasDeliverySchedule && (
              <span
                style={{
                  fontSize: "0.75rem",
                  fontWeight: 600,
                  padding: "0.15rem 0.5rem",
                  borderRadius: 999,
                  background: "#ecfdf3",
                  color: "#067647",
                }}
              >
                есть график
              </span>
            )}
            {activeHold && (
              <span
                data-testid="promise-hold-badge"
                title={holdCreatedByTitle(activeHold.created_by)}
                style={{
                  fontSize: "0.75rem",
                  fontWeight: 600,
                  padding: "0.15rem 0.5rem",
                  borderRadius: 999,
                  background: "#fff6ed",
                  color: "#b54708",
                }}
              >
                {holdBadgeLabel(activeHold.promised_date)}
              </span>
            )}
          </span>
        ) : (
          "Карточка КП"
        )
      }
      maxWidth={720}
    >
      {query.isPending && (
        <div style={{ display: "flex", gap: "0.75rem", alignItems: "center" }}>
          <Spinner /> Загружаю данные...
        </div>
      )}

      {query.isError && <Alert tone="error">{getErrorMessage(query.error)}</Alert>}

      {offer && (
        <div style={{ display: "grid", gap: "1rem" }}>
          <section
            style={{
              display: "grid",
              gap: "0.45rem",
              padding: "1rem",
              background: "#f8faff",
              border: "1px solid #e4e7ec",
              borderRadius: 14,
            }}
          >
            <div style={{ display: "flex", flexWrap: "wrap", gap: "0.75rem", justifyContent: "space-between" }}>
              <div>
                <div style={{ color: "#667085", fontSize: "0.85rem" }}>Клиент</div>
                <div style={{ fontWeight: 600 }}>{offer.customer_name || "—"}</div>
                {offer.mark_changes && offer.mark_changes.length > 0 ? (
                  <ul data-testid="mark-changes" style={{ margin: "0.35rem 0 0", paddingLeft: "1.1rem" }}>
                    {offer.mark_changes.map((change) => (
                      <li key={`${change.changed_at}-${change.mark_old}-${change.mark_new}`}>
                        марка {change.mark_old} заменена на {change.mark_new}, {change.changed_at}
                        {change.changed_by ? `, ${change.changed_by}` : ""}
                      </li>
                    ))}
                  </ul>
                ) : null}
                {phaseOffer?.counterparty_id != null &&
                  phaseOffer.invoice_export_block?.trim() === MISSING_SUPPLY_CONTRACT && (
                    <div style={{ marginTop: "0.35rem", display: "grid", gap: "0.5rem" }}>
                      {!contractChoiceOpen && (
                        <Button
                          type="button"
                          variant="secondary"
                          onClick={() => {
                            setContractError(null);
                            setContractChoiceOpen(true);
                          }}
                        >
                          в реестре договора нет
                        </Button>
                      )}
                      {contractChoiceOpen && (
                        <DirectoryContractActions
                          client={directoryChoiceClient(offer, directoryQuery.data?.items)}
                          pending={ensureContract.isPending}
                          error={contractError}
                          onLink={(body) => {
                            const counterpartyId = offer.counterparty_id;
                            if (counterpartyId == null) {
                              return;
                            }
                            setContractError(null);
                            void ensureContract
                              .mutateAsync({
                                counterpartyId,
                                ...(body.number ? { number: body.number } : {}),
                                ...(body.contract_id != null ? { contractId: body.contract_id } : {}),
                              })
                              .then(() =>
                                setRecordedContract({ kpId: offer.kp_id, counterpartyId }),
                              )
                              .catch((error: unknown) => setContractError(getErrorMessage(error)));
                          }}
                          onAssemble={() => setAssembleOpen(true)}
                        />
                      )}
                      {assembleOpen && offer.counterparty_id != null && (
                        <ContractCardDrawer
                          key={offer.counterparty_id}
                          draft={{
                            counterpartyId: offer.counterparty_id,
                            name: offer.customer_name || "",
                            inn: offer.customer_inn ?? null,
                          }}
                          onCloseDraft={() => setAssembleOpen(false)}
                        />
                      )}
                    </div>
                  )}
                {offer.counterparty_id == null && (
                  <span
                    data-testid="no-1c-badge"
                    style={{
                      display: "inline-block",
                      marginTop: "0.35rem",
                      fontSize: "0.75rem",
                      fontWeight: 600,
                      padding: "0.15rem 0.5rem",
                      borderRadius: 999,
                      background: "#fff6ed",
                      color: "#b54708",
                    }}
                  >
                    нет 1С
                  </span>
                )}
                {(offer.customer_inn || offer.customer_kpp) && (
                  <div style={{ color: "#475467", fontSize: "0.9rem", marginTop: "0.2rem" }}>
                    ИНН {offer.customer_inn || "—"} / КПП {offer.customer_kpp || "—"}
                  </div>
                )}
                {offer.status === "в архиве" && offer.counterparty_id == null && (
                  <div style={{ display: "grid", gap: "0.5rem", marginTop: "0.75rem", minWidth: 240 }}>
                    <FieldWrapper label="Занести контрагента">
                      <CounterpartyAutocomplete
                        selected={bindSelected}
                        initialName={offer.customer_name ?? ""}
                        onSelect={(item) => {
                          setBindSelected(item);
                          if (
                            item &&
                            isBrokenDirectoryName(item.name, item.inn, item.code_1c)
                          ) {
                            setBindCode1c(item.code_1c);
                            setBindLegalName("");
                          }
                        }}
                        onTextChange={setBindName}
                        placeholder="Найдите клиента из 1С"
                      />
                    </FieldWrapper>
                    {bindSelected ? (
                      <div style={{ color: "#475467", fontSize: "0.9rem" }}>
                        {formatCounterpartyRequisites(bindSelected)}
                      </div>
                    ) : null}
                    {!bindSelected || bindSelectedBroken ? (
                      <>
                        {bindSelectedBroken && (
                          <FieldWrapper label="Юридическое наименование">
                            <Input
                              value={bindLegalName}
                              onChange={(event) => setBindLegalName(event.target.value)}
                              placeholder="Наименование из карточки 1С"
                              data-testid="bind-counterparty-legal-name"
                            />
                          </FieldWrapper>
                        )}
                        <FieldWrapper label="Код 1С">
                          <Input
                            value={bindCode1c}
                            onChange={(event) => setBindCode1c(event.target.value)}
                            placeholder="Код из карточки 1С"
                            data-testid="bind-counterparty-code-1c"
                          />
                        </FieldWrapper>
                        <FieldWrapper label="ИНН">
                          <Input
                            value={bindInn}
                            onChange={(event) => setBindInn(event.target.value)}
                            placeholder="Необязательно"
                            data-testid="bind-counterparty-inn"
                          />
                        </FieldWrapper>
                        <FieldWrapper label="КПП">
                          <Input
                            value={bindKpp}
                            onChange={(event) => setBindKpp(event.target.value)}
                            placeholder="Необязательно"
                            data-testid="bind-counterparty-kpp"
                          />
                        </FieldWrapper>
                      </>
                    ) : null}
                    <Button
                      type="button"
                      variant="secondary"
                      disabled={(!canBindExisting && !canCreate) || bindPending}
                      data-testid="bind-counterparty-submit"
                      onClick={() => {
                        if (bindSelected && !bindSelectedBroken) {
                          void bindMutation.mutateAsync({
                            kpId: offer.kp_id,
                            counterpartyId: bindSelected.id,
                          });
                          return;
                        }
                        const name = bindSelectedBroken
                          ? bindRepairName
                          : bindName.trim();
                        const code = bindSelectedBroken
                          ? bindRepairCode
                          : bindCode1c.trim();
                        if (!name || !code || isRejectedLegalName(name)) {
                          return;
                        }
                        void createBindMutation.mutateAsync({
                          kpId: offer.kp_id,
                          name,
                          code_1c: code,
                          inn: bindInn.trim() || bindSelected?.inn || null,
                          kpp: bindKpp.trim() || bindSelected?.kpp || null,
                        });
                      }}
                    >
                      {bindPending ? "Привязываем…" : "Занести контрагента"}
                    </Button>
                    {(bindMutation.isError || createBindMutation.isError) && (
                      <Alert tone="error">
                        {getErrorMessage(bindMutation.error ?? createBindMutation.error)}
                      </Alert>
                    )}
                  </div>
                )}
                {offer.counterparty_id != null &&
                  (offer.status === "в архиве" || offer.status === "на согласовании") && (
                    <div style={{ display: "grid", gap: "0.5rem", marginTop: "0.75rem", minWidth: 240 }}>
                      <Button
                        type="button"
                        variant="secondary"
                        disabled={offer.status === "на согласовании" && !invoiceIdsReady(offer)}
                        onClick={() => {
                          if (offer.status === "на согласовании" && !invoiceIdsReady(offer)) {
                            return;
                          }
                          setSwapOpen((open) => !open);
                        }}
                      >
                        Сменить юрлицо
                      </Button>
                      {offer.status === "на согласовании" && !invoiceIdsReady(offer) && (
                        <div>{WAIT_INVOICE_NUMBER}</div>
                      )}
                      {swapOpen &&
                        (offer.status === "в архиве" || invoiceIdsReady(offer)) && (
                        <PartySwapForm
                          key={`${offer.kp_id}-${offer.counterparty_id}`}
                          currentId={offer.counterparty_id}
                          currentName={offer.customer_name ?? ""}
                          currentInn={offer.customer_inn}
                          inArchive={offer.status === "в архиве"}
                          pending={bindMutation.isPending || createBindMutation.isPending}
                          errorText={
                            bindMutation.isError || createBindMutation.isError
                              ? getErrorMessage(bindMutation.error ?? createBindMutation.error)
                              : null
                          }
                          onBind={(counterpartyId) => {
                            void bindMutation.mutateAsync({
                              kpId: offer.kp_id,
                              counterpartyId,
                            });
                          }}
                          onCreate={(body) => {
                            void createBindMutation.mutateAsync({
                              kpId: offer.kp_id,
                              ...body,
                            });
                          }}
                        />
                      )}
                    </div>
                  )}
              </div>
              <div>
                <div style={{ color: "#667085", fontSize: "0.85rem" }}>Менеджер</div>
                <div style={{ fontWeight: 600 }}>{offer.manager_name || "—"}</div>
              </div>
              <div>
                <div style={{ color: "#667085", fontSize: "0.85rem" }}>Дата создания</div>
                <div style={{ fontWeight: 600 }}>{offer.creation_date || "—"}</div>
              </div>
              <div>
                <div style={{ color: "#667085", fontSize: "0.85rem" }}>Статус</div>
                <div style={{ fontWeight: 600 }}>
                  {statusEmoji(offer.status)} {offer.status || "—"}
                </div>
              </div>
              {offer.execution_terms && (
                <div>
                  <div style={{ color: "#667085", fontSize: "0.85rem" }}>Срок</div>
                  <div style={{ fontWeight: 600 }}>⏰ {offer.execution_terms}</div>
                  {offer.promise_label && (
                    <div style={{ fontWeight: 600 }}>{offer.promise_label}</div>
                  )}
                </div>
              )}
            </div>
            <OrderPhaseHeader
              offer={phaseOffer ?? offer}
              simpleProduct={isSimpleProductOffer}
              busy={phaseBusy}
              onSend={() => setWarehousePick("create")}
              onCorrect={() => {
                if (hasText(offer.invoice_warehouse)) {
                  void correctionMutation.mutateAsync({ kpId: offer.kp_id });
                  return;
                }
                setWarehousePick("correction");
              }}
              onPay={(paid) => {
                void paymentMutation.mutateAsync({ kpId: offer.kp_id, paid });
              }}
              onProduce={() => setMoveOpen(true)}
              onOpenSpecification={() => {
                setSpecError(null);
                setSpecOpen((open) => !open);
              }}
            />
            {specOpen && offer.status === "на согласовании" && specQuery.isPending && <Spinner />}
            {specOpen && offer.status === "на согласовании" && specQuery.isError && (
              <Alert tone="error">{getErrorMessage(specQuery.error)}</Alert>
            )}
            {specOpen && offer.status === "на согласовании" && specQuery.data && (
              <SpecificationPanel
                key={specificationPanelKey(specQuery.data)}
                view={specQuery.data}
                busy={saveSpec.isPending || downloadSpec.isPending}
                error={specError}
                onSave={(choice) => saveSpecificationChoice(offer.kp_id, choice, null)}
                onDownload={(choice) => saveSpecificationChoice(offer.kp_id, choice, "xlsx")}
                onDownloadPdf={(choice) => saveSpecificationChoice(offer.kp_id, choice, "pdf")}
              />
            )}
            <Modal
              open={warehousePick !== null}
              onClose={() => setWarehousePick(null)}
              title="Склад"
            >
              <div style={{ display: "grid", gap: "0.5rem" }}>
                {INVOICE_WAREHOUSES.map((name) => (
                  <Button
                    key={name}
                    type="button"
                    variant="secondary"
                    fullWidth
                    disabled={phaseBusy}
                    onClick={() => {
                      const mode = warehousePick;
                      const kpId = offer.kp_id;
                      setWarehousePick(null);
                      if (mode === "create") {
                        void exportInvoiceMutation.mutateAsync({ kpId, warehouse: name });
                        return;
                      }
                      if (mode === "correction") {
                        void correctionMutation.mutateAsync({ kpId, warehouse: name });
                      }
                    }}
                  >
                    {name}
                  </Button>
                ))}
                <Button type="button" variant="ghost" fullWidth onClick={() => setWarehousePick(null)}>
                  Отмена
                </Button>
              </div>
            </Modal>
          </section>

          {(exportInvoiceMutation.isError ||
            correctionMutation.isError ||
            paymentMutation.isError) && (
            <Alert tone="error">
              {getErrorMessage(
                exportInvoiceMutation.error ??
                  correctionMutation.error ??
                  paymentMutation.error,
              )}
            </Alert>
          )}

          {showReadiness && offer.readiness && (
            <KpReadinessBlock kpId={offer.kp_id} readiness={offer.readiness} />
          )}

          {/* Итоги: для «в архиве» — только сводка; иначе редактируемые финансы */}
          <section
            style={{
              padding: "1rem",
              border: "1px solid #e4e7ec",
              borderRadius: 14,
              background: "#ffffff",
            }}
          >
            <div
              style={{
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
                gap: "0.75rem",
                flexWrap: "wrap",
                marginBottom: "0.75rem",
              }}
            >
              <h3 style={{ margin: 0, fontSize: "1rem" }}>Итоги</h3>
              {canEditInConstructor && (
                <div style={{ display: "flex", gap: "0.5rem", flexWrap: "wrap" }}>
                  <Button
                    variant="primary"
                    disabled={resumePending}
                    onClick={() => {
                      void openInConstructor("append");
                    }}
                  >
                    {resumePending ? "Открываем…" : "(+ Добавить)"}
                  </Button>
                  <Button
                    variant="primary"
                    disabled={resumePending}
                    onClick={() => {
                      void openInConstructor("result");
                    }}
                  >
                    {resumePending ? "Открываем…" : "Редактировать"}
                  </Button>
                </div>
              )}
            </div>
            {canEditInConstructor ? (
              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "minmax(0, 2fr) minmax(220px, 1fr)",
                  gap: "0.75rem",
                  alignItems: "start",
                }}
              >
                <div style={{ display: "grid", gap: "0.75rem" }}>
                  <div
                    style={{
                      display: "grid",
                      gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))",
                      gap: "0.75rem",
                    }}
                  >
                    <FinanceCard
                      label="Общий вес груза, кг"
                      value={formatNumberLocale(Math.max(0, offer.total_cargo_weight_kg ?? 0))}
                    />
                    <FinanceCard label="НДС (22%)" value={formatMoney(offer.finance.vat_amount)} />
                    {showTripControls && offer.pile_delivery_ready !== false &&
                      ((offer.piles?.length ?? 0) > 0 || (offer.bridge_piles?.length ?? 0) > 0) && (
                        <FinanceCard label="Рейсов свай" value={String(offer.pile_trips ?? 0)} />
                      )}
                    {showTripControls && showFbsLmTrips && (
                      <FinanceCard label="Рейсов ФБС/ЛС/ЛМ" value={String(offer.fbs_lm_trips ?? 0)} />
                    )}
                  </div>
                  {deliverySumEditor}
                  {showTripControls && fbsLmPendingMarks.length > 0 && (
                    <FbsLmPendingMarks marks={fbsLmPendingMarks} />
                  )}
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      gap: "0.75rem",
                      border: "1px solid #e4e7ec",
                      borderRadius: 12,
                      padding: "0.85rem 1rem",
                      background: "#fafafa",
                    }}
                  >
                    <span style={{ color: "#475467", fontWeight: 500 }}>
                      Услуга по доставке грузов
                      {tripCountHint}
                    </span>
                    <strong style={{ fontVariantNumeric: "tabular-nums" }}>
                      {formatMoney(offer.delivery_service_total_rub)}
                    </strong>
                  </div>
                </div>
                <div style={{ display: "grid", gap: "0.75rem", alignSelf: "stretch" }}>
                  <FinanceCard
                    label="Скидка"
                    value={discountSummary}
                  />
                  <FieldWrapper label="Скидка на все строки" error={discountError}>
                    <div style={{ position: "relative" }}>
                      <input
                        aria-label="Процент скидки"
                        value={discountDraft}
                        onChange={(event) => setDiscountDraft(event.target.value)}
                        inputMode="decimal"
                        placeholder={discountsDiffer ? "разная" : undefined}
                        disabled={financePending}
                        style={{
                          width: "100%",
                          border: "1px solid #d0d5dd",
                          borderRadius: 12,
                          padding: "0.55rem 6.2rem 0.55rem 0.7rem",
                          background: "#ffffff",
                          boxSizing: "border-box",
                        }}
                      />
                      <Button
                        type="button"
                        variant="secondary"
                        onClick={handleDiscountOk}
                        disabled={financePending}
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
                        Применить
                      </Button>
                    </div>
                  </FieldWrapper>
                  <FinanceCard label="Итого с НДС" value={formatMoney(offer.finance.total_amount)} accent />
                </div>
              </div>
            ) : (
              <>
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "minmax(0, 2fr) minmax(220px, 1fr)",
                gap: "0.75rem",
                alignItems: "start",
              }}
            >
              <div style={{ display: "grid", gap: "0.75rem" }}>
                <div
                  style={{
                    display: "grid",
                    gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))",
                    gap: "0.75rem",
                  }}
                >
                  <FinanceCard
                    label="Общий вес груза, кг"
                    value={formatNumberLocale(Math.max(0, offer.total_cargo_weight_kg ?? 0))}
                  />
                  <FinanceCard label="НДС (22%)" value={formatMoney(offer.finance.vat_amount)} />
                </div>

                {deliverySumEditor}
                {showTripControls && (
                <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
                  <FieldWrapper
                    label={hasPlateItems && hasPileItems ? "Рейс плит" : "Стоимость рейса"}
                    error={logisticsError}
                  >
                    <div style={{ position: "relative" }}>
                      <input
                        value={logisticsDraft}
                        onChange={(event) => setLogisticsDraft(event.target.value)}
                        inputMode="decimal"
                        placeholder="Стоимость одного рейса"
                        disabled={financePending}
                        style={{
                          width: "100%",
                          border: "1px solid #d0d5dd",
                          borderRadius: 12,
                          padding: "0.8rem 3.5rem 0.8rem 0.9rem",
                          background: "#ffffff",
                          boxSizing: "border-box",
                        }}
                      />
                      <Button
                        type="button"
                        variant="secondary"
                        onClick={handleLogisticsOk}
                        disabled={financePending}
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
                {showTripControls && ((offer.piles?.length ?? 0) > 0 || (offer.bridge_piles?.length ?? 0) > 0) &&
                  (offer.plates?.length ?? 0) > 0 && (
                  <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
                    <FieldWrapper label="Рейс свай" error={null}>
                      <input
                        value={pileLogisticsDraft}
                        onChange={(event) => setPileLogisticsDraft(event.target.value)}
                        inputMode="decimal"
                        placeholder="Стоимость рейса свай"
                        disabled={financePending}
                        style={{
                          width: "100%",
                          border: "1px solid #d0d5dd",
                          borderRadius: 12,
                          padding: "0.8rem 0.9rem",
                          background: "#ffffff",
                          boxSizing: "border-box",
                        }}
                      />
                    </FieldWrapper>
                  </div>
                )}
                {showTripControls && offer.pile_delivery_ready !== false &&
                  ((offer.piles?.length ?? 0) > 0 || (offer.bridge_piles?.length ?? 0) > 0) && (
                    <FinanceCard label="Рейсов свай" value={String(offer.pile_trips ?? 0)} />
                  )}
                {showTripControls && showFbsLmTrips && (
                  <FinanceCard label="Рейсов ФБС/ЛС/ЛМ" value={String(offer.fbs_lm_trips ?? 0)} />
                )}
                {showTripControls && fbsLmPendingMarks.length > 0 && <FbsLmPendingMarks marks={fbsLmPendingMarks} />}
                {showTripControls && offer.long_pile_delivery_enabled &&
                  (offer.long_pile_lengths ?? []).map((row) => {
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
                {showTripControls && pileQuestionMarks(offer).map((mark) => (
                  <FieldWrapper
                    key={mark}
                    label={`Для ${mark} нет нормы загрузки в справочнике. Сколько машин нужно?`}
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
                ))}

                <div
                  style={{
                    display: "flex",
                    justifyContent: "space-between",
                    alignItems: "center",
                    gap: "0.75rem",
                    border: "1px solid #e4e7ec",
                    borderRadius: 12,
                    padding: "0.85rem 1rem",
                    background: "#fafafa",
                  }}
                >
                  <span style={{ color: "#475467", fontWeight: 500 }}>
                    Услуга по доставке грузов
                    {tripCountHint}
                  </span>
                  <strong style={{ fontVariantNumeric: "tabular-nums" }}>{formatMoney(offer.delivery_service_total_rub)}</strong>
                </div>
              </div>

              <div style={{ display: "grid", gap: "0.75rem", alignSelf: "stretch" }}>
                <FinanceCard label="Скидка" value={discountSummary} />
                <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
                  <FieldWrapper label="Целевая сумма (₽)" error={targetSumError}>
                    <div style={{ position: "relative" }}>
                      <input
                        value={targetSumDraft}
                        onChange={(event) => handleTargetSumChange(event.target.value)}
                        inputMode="decimal"
                        placeholder="Например, 2 000 000"
                        disabled={financePending || baseProducts <= 0}
                        style={{
                          width: "100%",
                          border: "1px solid #d0d5dd",
                          borderRadius: 12,
                          padding: "0.8rem 3.5rem 0.8rem 0.9rem",
                          background: "#ffffff",
                          boxSizing: "border-box",
                        }}
                      />
                      <Button
                        type="button"
                        variant="secondary"
                        onClick={handleTargetSumOk}
                        disabled={financePending || baseProducts <= 0}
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
                <div style={{ border: "1px solid #e4e7ec", borderRadius: 12, padding: "0.9rem", background: "#f8fafc" }}>
                  <FieldWrapper label="Скидка (%)" error={discountError}>
                    <div style={{ position: "relative" }}>
                      <input
                        value={discountDraft}
                        onChange={(event) => {
                          setDiscountDraft(event.target.value);
                          const discount = parseNumberField(event.target.value);
                          if (discount === null) {
                            return;
                          }
                          const target = targetSumFromDiscountPercent({
                            discountPercent: discount,
                            baseProductsTotalWithVat: baseProducts,
                            deliveryTotal,
                          });
                          if (target !== null) {
                            setTargetSumDraft(String(target).replace(".", ","));
                            setTargetSumError(null);
                          }
                        }}
                        inputMode="decimal"
                        aria-label="Процент скидки"
                        placeholder={discountsDiffer ? "разная" : "Например, 5"}
                        disabled={financePending}
                        style={{
                          width: "100%",
                          border: "1px solid #d0d5dd",
                          borderRadius: 12,
                          padding: "0.8rem 3.5rem 0.8rem 0.9rem",
                          background: "#ffffff",
                          boxSizing: "border-box",
                        }}
                      />
                      <Button
                        type="button"
                        variant="secondary"
                        onClick={handleDiscountOk}
                        disabled={financePending}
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
                <FinanceCard label="Итого с НДС" value={formatMoney(offer.finance.total_amount)} accent />
              </div>
            </div>

            {(discountMutation.isError || logisticsMutation.isError) && (
              <div style={{ marginTop: "0.75rem" }}>
                <Alert tone="error">{getErrorMessage(discountMutation.error ?? logisticsMutation.error)}</Alert>
              </div>
            )}
              </>
            )}
          </section>

          <section>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "0.5rem" }}>
              <h3 style={{ margin: 0 }}>Состав заказа ({orderItemsCount})</h3>
              {orderItemsCount > PLATES_PREVIEW && (
                <Button variant="ghost" onClick={() => setShowAllPlates((prev) => !prev)}>
                  {showAllPlates ? "Свернуть" : "Показать все"}
                </Button>
              )}
            </div>
            {orderItemsCount === 0 ? (
              <div style={{ color: "#667085" }}>
                {isStepOffer ? "Список ступеней пуст." : isMarchOffer ? "Список маршей пуст." : isPileOffer ? "Список свай пуст." : "Список плит пуст."}
              </div>
            ) : isStepOffer ? (
              <div style={{ overflowX: "auto" }}>
                <table style={{ borderCollapse: "collapse", width: "100%", fontSize: "0.95rem" }}>
                  <thead>
                    <tr style={{ textAlign: "left", color: "#475467", background: "#f2f4f7" }}>
                      <th style={{ padding: "0.5rem 0.75rem" }}>№</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Марка</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Кол-во</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Скидка, %</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Цена</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(itemsToShow as ArchiveStepItem[]).map((step, index) => (
                      <tr key={`${step.mark}-${index}`} style={{ borderTop: "1px solid #e4e7ec" }}>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{step.position_number ?? index + 1}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{step.mark || "—"}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{step.qty} шт</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          <ArchiveLineDiscountInput
                            lineId={step.line_id}
                            percent={step.discount_percent}
                            header={offer.finance.discount_percent}
                            onCommit={(raw) =>
                              saveLineDiscount(
                                step.line_id,
                                resolvedLineDiscount(step.discount_percent, offer.finance.discount_percent),
                                raw,
                              )
                            }
                          />
                        </td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          {formatLinePrice(step.discounted_price, step.unit_price)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            ) : isMarchOffer ? (
              <div style={{ overflowX: "auto" }}>
                <table style={{ borderCollapse: "collapse", width: "100%", fontSize: "0.95rem" }}>
                  <thead>
                    <tr style={{ textAlign: "left", color: "#475467", background: "#f2f4f7" }}>
                      <th style={{ padding: "0.5rem 0.75rem" }}>№</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Марка</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Класс</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>F / W</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Кол-во</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Скидка, %</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Цена</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(itemsToShow as ArchiveMarchItem[]).map((march, index) => (
                      <tr key={`${march.mark}-${index}`} style={{ borderTop: "1px solid #e4e7ec" }}>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{march.position_number ?? index + 1}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{march.mark || "—"}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{march.concrete_grade || "—"}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          {formatFrostPair(march.frost_resistance, march.waterproofness)}
                        </td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{march.qty} шт</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          <ArchiveLineDiscountInput
                            lineId={march.line_id}
                            percent={march.discount_percent}
                            header={offer.finance.discount_percent}
                            onCommit={(raw) =>
                              saveLineDiscount(
                                march.line_id,
                                resolvedLineDiscount(march.discount_percent, offer.finance.discount_percent),
                                raw,
                              )
                            }
                          />
                        </td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          {formatLinePrice(march.discounted_price, march.unit_price)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            ) : isPileOffer || isBridgePileOffer || isCompositePileOffer || isFbsOffer ? (
              <div style={{ overflowX: "auto" }}>
                <table style={{ borderCollapse: "collapse", width: "100%", fontSize: "0.95rem" }}>
                  <thead>
                    <tr style={{ textAlign: "left", color: "#475467", background: "#f2f4f7" }}>
                      <th style={{ padding: "0.5rem 0.75rem" }}>№</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Марка</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Класс</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>F / W</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Кол-во</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Скидка, %</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Цена</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(itemsToShow as ArchivePileItem[]).map((pile, index) => (
                      <tr key={`${pile.mark}-${index}`} style={{ borderTop: "1px solid #e4e7ec" }}>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{pile.position_number ?? index + 1}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{pile.mark || "—"}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{pile.concrete_grade || "—"}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          {formatFrostPair(pile.frost_resistance, pile.waterproofness)}
                        </td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{pile.qty} шт</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          <ArchiveLineDiscountInput
                            lineId={pile.line_id}
                            percent={pile.discount_percent}
                            header={offer.finance.discount_percent}
                            onCommit={(raw) =>
                              saveLineDiscount(
                                pile.line_id,
                                resolvedLineDiscount(pile.discount_percent, offer.finance.discount_percent),
                                raw,
                              )
                            }
                          />
                        </td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          {formatLinePrice(pile.discounted_price, pile.unit_price)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            ) : (
              <div style={{ overflowX: "auto" }}>
                <table style={{ borderCollapse: "collapse", width: "100%", fontSize: "0.95rem" }}>
                  <thead>
                    <tr style={{ textAlign: "left", color: "#475467", background: "#f2f4f7" }}>
                      <th style={{ padding: "0.5rem 0.75rem" }}>№</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Наименование</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>F / W</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Кол-во</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Скидка, %</th>
                      <th style={{ padding: "0.5rem 0.75rem" }}>Цена</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(itemsToShow as typeof offer.plates).map((plate, index) => (
                      <tr key={`${plate.plate_name}-${index}`} style={{ borderTop: "1px solid #e4e7ec" }}>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{plate.position_number ?? index + 1}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{plate.plate_name || "—"}</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          {formatFrostPair(plate.frost_resistance, plate.waterproofness)}
                        </td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>{plate.qty} шт</td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          <ArchiveLineDiscountInput
                            lineId={plate.line_id}
                            percent={plate.discount_percent}
                            header={offer.finance.discount_percent}
                            onCommit={(raw) =>
                              saveLineDiscount(
                                plate.line_id,
                                resolvedLineDiscount(plate.discount_percent, offer.finance.discount_percent),
                                raw,
                              )
                            }
                          />
                        </td>
                        <td style={{ padding: "0.5rem 0.75rem" }}>
                          {formatLinePrice(plate.discounted_price, plate.unit_price)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </section>

          <section aria-label="Документы" style={{ display: "flex", gap: "0.5rem", flexWrap: "wrap" }}>
            <Button onClick={() => downloadFile(archiveApi.buildDocumentUrl(offer.kp_id, "pdf"))}>📄 PDF</Button>
            <Button onClick={() => downloadFile(archiveApi.buildDocumentUrl(offer.kp_id, "xlsx"))}>📊 XLSX</Button>
            <Button
              disabled={offer.delivery_service_total_rub === 0}
              title={
                offer.delivery_service_total_rub === 0
                  ? "Нет суммы доставки"
                  : "Excel без строки доставки: стоимость рейсов в цене изделий"
              }
              onClick={() =>
                downloadFile(archiveApi.buildDocumentUrl(offer.kp_id, "xlsx_delivery_in_unit"))
              }
            >
              XLSX (доставка в цене)
            </Button>
            {offer.specification_saved && (
              <Button
                type="button"
                variant="secondary"
                disabled={downloadSpec.isPending}
                onClick={() => {
                  void downloadSpec.mutateAsync({ kpId: offer.kp_id, format: "xlsx" }).catch((error: unknown) => {
                    setSpecError(getErrorMessage(error));
                  });
                }}
              >
                Скачать спецификацию
              </Button>
            )}
            {!isSimpleProductOffer && (
              <Button
                variant="secondary"
                disabled={schemaMutation.isPending}
                onClick={() => schemaMutation.mutate(offer.kp_id)}
              >
                {schemaMutation.isPending ? "Формируем…" : "📐 Схема"}
              </Button>
            )}
          </section>
          {specError && !specOpen && <Alert tone="error">{specError}</Alert>}
          {canShowDeliverySchedule && (
            <Button
              variant="secondary"
              title={
                canEditDeliverySchedule
                  ? "Редактирование графика поставки"
                  : "Просмотр графика поставки"
              }
              onClick={() => setScheduleOpen(true)}
            >
              График поставки
            </Button>
          )}
          <Button variant="danger" onClick={() => setDeleteOpen(true)}>
            Удалить КП
          </Button>

          {schemaMutation.isError && (
            <Alert tone="error">{getErrorMessage(schemaMutation.error)}</Alert>
          )}
          {resumeError && <Alert tone="error">{resumeError}</Alert>}
        </div>
      )}

      {offer && (
        <>
          <DeleteConfirmDialog
            open={deleteOpen}
            onClose={() => setDeleteOpen(false)}
            onDeleted={onClose}
            kpId={offer.kp_id}
            customerName={offer.customer_name}
          />
          <MoveToProductionDialog
            open={moveOpen}
            onClose={() => setMoveOpen(false)}
            kpId={offer.kp_id}
            initialExecutionTerms={offer.execution_terms}
          />
          {canShowDeliverySchedule && (
            <DeliveryScheduleDialog
              open={scheduleOpen}
              onClose={() => setScheduleOpen(false)}
              kpId={offer.kp_id}
              plates={schedulePlates}
              readOnly={!canEditDeliverySchedule}
            />
          )}
        </>
      )}
    </Modal>
  );
};

const FbsLmPendingMarks = ({ marks }: { marks: string[] }) => (
  <div style={{ border: "1px solid #f5d0a8", borderRadius: 12, padding: "0.9rem", background: "#fff7ed" }}>
    <div style={{ color: "#9a3412", fontWeight: 600, marginBottom: "0.35rem" }}>
      Нет веса в справочнике — доставка ФБС/ЛС/ЛМ не посчитана
    </div>
    {marks.map((mark) => (
      <div key={mark} style={{ color: "#9a3412" }}>
        {mark}
      </div>
    ))}
  </div>
);

const FinanceCard = ({ label, value, accent }: { label: string; value: string; accent?: boolean }) => (
  <div
    style={{
      padding: "0.75rem 1rem",
      borderRadius: 14,
      border: "1px solid #e4e7ec",
      background: accent ? "#eef4ff" : "#ffffff",
    }}
  >
    <div style={{ fontSize: "0.85rem", color: "#667085" }}>{label}</div>
    <div style={{ fontWeight: 700, color: accent ? "#1d4ed8" : "#101828", marginTop: "0.25rem" }}>{value}</div>
  </div>
);

function pileQuestionMarks(offer: ArchiveOfferDetails): string[] {
  const marks = [...(offer.pile_trip_pending_marks ?? [])];
  if (offer.long_pile_delivery_enabled) {
    marks.push(...(offer.long_pile_pending_marks ?? []));
  }
  return uniqueMarks(marks);
}

const ArchiveLineDiscountInput = ({
  lineId,
  percent,
  header,
  onCommit,
}: {
  lineId?: string | null;
  percent?: number | null;
  header: number;
  onCommit: (raw: string) => void;
}) => {
  const resolved = resolvedLineDiscount(percent, header);
  return (
    <input
      aria-label={lineId ? `Скидка строки ${lineId}` : "Скидка строки"}
      key={`${lineId ?? "line"}-${resolved}`}
      defaultValue={formatDiscountPercentInput(resolved)}
      inputMode="decimal"
      onBlur={(event) => onCommit(event.currentTarget.value)}
      onKeyDown={(event) => {
        if (event.key === "Enter") {
          event.currentTarget.blur();
        }
      }}
      style={{
        width: 72,
        border: "1px solid #d0d5dd",
        borderRadius: 8,
        padding: "0.2rem 0.35rem",
      }}
    />
  );
};

const parseNumberField = (raw: string): number | null => {
  const normalized = raw.trim().replace(/\s+/g, "").replace(",", ".");
  if (!normalized.length) {
    return null;
  }
  const n = Number(normalized);
  return Number.isFinite(n) ? n : null;
};

const formatNumberLocale = (value: number): string =>
  value.toLocaleString("ru-RU", { maximumFractionDigits: 2 });

/** Подпись «N рейс/рейса/рейсов» для подсказки к расчётной строке доставки. */
const tripsRussianLabel = (n: number): string => {
  const k = Math.abs(Math.trunc(n));
  const mod100 = k % 100;
  const mod10 = k % 10;
  if (mod100 >= 11 && mod100 <= 14) {
    return `${k} рейсов`;
  }
  if (mod10 === 1) {
    return `${k} рейс`;
  }
  if (mod10 >= 2 && mod10 <= 4) {
    return `${k} рейса`;
  }
  return `${k} рейсов`;
};
