import { httpClient } from "@/shared/api/httpClient";
import { getProductTypeConfig } from "@/features/commercial-offer/lib/productTypeConfig";
import type {
  GuidExplainResponse,
  GuidReplaceBody,
  GuidReplacePreview,
  GuidSearchResponse,
} from "@/features/nomenclature/types/nomenclature";
import type {
  BreakdownResponse,
  CommercialDraftDetails,
  CommercialGeneratedFile,
  CommercialParseResponse,
  CommercialSaveResult,
  ConditionsMode,
  ManagersResponse,
  PlateInputMode,
  ProductType,
  SaveMode,
  InvalidWidthAction,
  UnpricedPlateAction,
  WidePlateAction,
  OcrCorrection,
  PriceCatalogResponse,
  SimpleKpProductType,
  GuidCheckResponse,
} from "@/features/commercial-offer/types/commercialOffer";

export type CommercialOcrPageResult = {
  normalized_text: string;
  ocr_verify_failed: boolean;
  ocr_corrections: OcrCorrection[];
};

type DraftCreatePayload = {
  text: string;
  image: File | null;
  productType?: ProductType;
};

type UpdateDraftInputPayload = {
  text: string;
  image: File | null;
  mode: PlateInputMode;
};

type UpdateDraftMetaPayload = {
  managerId?: number | null;
  clientName?: string;
  counterpartyId?: number | null;
  clientInn?: string | null;
  discountPercent?: number;
  conditionsMode?: ConditionsMode;
  deliveryConditions?: string;
  paymentConditions?: string;
  logisticsCost?: number;
  pileLogisticsCost?: number;
  deliverySumEnabled?: boolean;
  deliverySumRub?: number;
  pileTripOverrides?: Record<string, number>;
  longPileDelivery?: Record<string, { trip_cost: number }>;
};

type WidePlateDecisionPayload = {
  lineId?: string;
  sourceLine: string;
  action: WidePlateAction;
  replacementText?: string;
};

type UnpricedPlateDecisionPayload = {
  lineId?: string;
  sourceLine: string;
  action: UnpricedPlateAction;
  loadCode?: number | null;
};

type InvalidWidthDecisionPayload = {
  lineId?: string;
  sourceLine: string;
  action: InvalidWidthAction;
  widthMm?: number | null;
};

type SaveDraftPayload = {
  mode: SaveMode;
  executionTermsInput?: string;
};

const createMultipartPayload = ({
  text,
  image,
  mode,
  productType,
}: DraftCreatePayload & { mode?: PlateInputMode }) => {
  const formData = new FormData();
  if (text.trim()) {
    formData.append("text", text.trim());
  }
  if (image) {
    formData.append("image", image);
  }
  if (mode) {
    formData.append("mode", mode);
  }
  if (productType) {
    formData.append("product_type", productType);
  }
  return formData;
};

type ApplyAiPlatesPayload = {
  instruction: string;
  image: File | null;
};

const createAiMultipartPayload = ({ instruction, image }: ApplyAiPlatesPayload) => {
  const formData = new FormData();
  formData.append("instruction", instruction.trim());
  if (image) {
    formData.append("image", image);
  }
  return formData;
};

export const commercialOfferApi = {
  getManagers: () => httpClient.get<ManagersResponse>("/api/v1/managers"),

  getPriceCatalog: (payload: { productType: SimpleKpProductType; q?: string }) => {
    const params = new URLSearchParams({ product_type: payload.productType });
    if (payload.q) {
      params.set("q", payload.q);
    }
    return httpClient.get<PriceCatalogResponse>(
      `/api/v1/commercial/price-catalog?${params.toString()}`,
    );
  },

  parseSource: (
    payload: { text: string; productType: ProductType },
    extra?: { signal?: AbortSignal },
  ) =>
    httpClient.post<CommercialParseResponse>(
      "/api/v1/commercial/parse",
      JSON.stringify({
        text: payload.text,
        product_type: payload.productType,
        lint_only: true,
      }),
      { "Content-Type": "application/json" },
      extra,
    ),

  createDraft: (payload: DraftCreatePayload) =>
    httpClient.post<CommercialDraftDetails>("/api/v1/commercial/drafts", createMultipartPayload(payload)),

  ocrPage: (draftId: string, image: File) => {
    const formData = new FormData();
    formData.append("image", image);
    return httpClient.post<CommercialOcrPageResult>(
      `/api/v1/commercial/drafts/${draftId}/ocr-page`,
      formData,
    );
  },

  updateDraftInput: (draftId: string, productType: ProductType, payload: UpdateDraftInputPayload) =>
    httpClient.patch<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/${getProductTypeConfig(productType).endpointSegment}`,
      createMultipartPayload(payload),
    ),

  applyAiInstruction: (draftId: string, productType: ProductType, payload: ApplyAiPlatesPayload) =>
    httpClient.post<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/${getProductTypeConfig(productType).endpointSegment}/ai`,
      createAiMultipartPayload(payload),
    ),

  updateGrades: (draftId: string, productType: ProductType, concreteGrade: string) =>
    httpClient.patch<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/${getProductTypeConfig(productType).endpointSegment}/grades`,
      JSON.stringify({ concrete_grade: concreteGrade }),
      { "Content-Type": "application/json" },
    ),

  resolveWidePlates: (draftId: string, decisions: WidePlateDecisionPayload[]) =>
    httpClient.post<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/wide-plates/resolve`,
      JSON.stringify({
        decisions: decisions.map((item) => ({
          line_id: item.lineId ?? null,
          source_line: item.sourceLine,
          action: item.action,
          replacement_text: item.replacementText ?? "",
        })),
      }),
      { "Content-Type": "application/json" },
    ),

  resolveUnpricedPlates: (draftId: string, decisions: UnpricedPlateDecisionPayload[]) =>
    httpClient.post<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/unpriced-plates/resolve`,
      JSON.stringify({
        decisions: decisions.map((item) => ({
          line_id: item.lineId ?? null,
          source_line: item.sourceLine,
          action: item.action,
          load_code: item.loadCode ?? null,
        })),
      }),
      { "Content-Type": "application/json" },
    ),

  resolveInvalidWidths: (draftId: string, decisions: InvalidWidthDecisionPayload[]) =>
    httpClient.post<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/invalid-widths/resolve`,
      JSON.stringify({
        decisions: decisions.map((item) => ({
          line_id: item.lineId ?? null,
          source_line: item.sourceLine,
          action: item.action,
          width_mm: item.widthMm ?? null,
        })),
      }),
      { "Content-Type": "application/json" },
    ),

  updateDraftMeta: (draftId: string, payload: UpdateDraftMetaPayload) =>
    httpClient.patch<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/meta`,
      JSON.stringify({
        manager_id: payload.managerId,
        client_name: payload.clientName,
        counterparty_id: payload.counterpartyId,
        client_inn: payload.clientInn,
        discount_percent: payload.discountPercent,
        conditions_mode: payload.conditionsMode,
        delivery_conditions: payload.deliveryConditions,
        payment_conditions: payload.paymentConditions,
        logistics_cost: payload.logisticsCost,
        pile_logistics_cost: payload.pileLogisticsCost,
        delivery_sum_enabled: payload.deliverySumEnabled,
        delivery_sum_rub: payload.deliverySumRub,
        pile_trip_overrides: payload.pileTripOverrides,
        long_pile_delivery: payload.longPileDelivery,
      }),
      { "Content-Type": "application/json" },
    ),

  getDraft: (draftId: string) => httpClient.get<CommercialDraftDetails>(`/api/v1/commercial/drafts/${draftId}`),

  getBreakdown: (draftId: string) =>
    httpClient.get<BreakdownResponse>(`/api/v1/commercial/drafts/${draftId}/breakdown`),

  calculateDraft: (draftId: string) =>
    httpClient.post<CommercialDraftDetails>(`/api/v1/commercial/drafts/${draftId}/calculate`),

  generateFiles: (draftId: string, fileTypes?: CommercialGeneratedFile["kind"][]) =>
    httpClient.post<{ draft_id: string; files: CommercialGeneratedFile[] }>(
      `/api/v1/commercial/drafts/${draftId}/generate-files`,
      JSON.stringify({ file_types: fileTypes ?? ["pdf", "xlsx", "breakdown"] }),
      { "Content-Type": "application/json" },
    ),

  generateSchemaFiles: (draftId: string) =>
    httpClient.post<{ draft_id: string; files: CommercialGeneratedFile[] }>(
      `/api/v1/commercial/drafts/${draftId}/generate-files`,
      JSON.stringify({ file_types: ["schema"] }),
      { "Content-Type": "application/json" },
    ),

  saveDraft: (draftId: string, payload: SaveDraftPayload) =>
    httpClient.post<CommercialSaveResult>(
      `/api/v1/commercial/drafts/${draftId}/save`,
      JSON.stringify({
        mode: payload.mode,
        execution_terms_input: payload.executionTermsInput ?? "",
      }),
      { "Content-Type": "application/json" },
    ),

  startAppendCycle: (draftId: string, productType: ProductType) =>
    httpClient.post<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/append/start`,
      JSON.stringify({ product_type: productType }),
      { "Content-Type": "application/json" },
    ),

  undoLastAppendBatch: (draftId: string) =>
    httpClient.post<CommercialDraftDetails>(`/api/v1/commercial/drafts/${draftId}/append/undo-last`),

  deleteDraftLine: (draftId: string, lineId: string) =>
    httpClient.delete<CommercialDraftDetails>(`/api/v1/commercial/drafts/${draftId}/lines/${lineId}`),

  updateConcreteSpec: (
    draftId: string,
    lineId: string,
    payload:
      | { concrete_spec_source: "table"; concrete_aggregate: "granite" | "ordinary" }
      | { concrete_spec_source: "manual"; frost_resistance: string; waterproofness: string },
  ) =>
    httpClient.patch<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/lines/${lineId}/concrete-spec`,
      JSON.stringify(payload),
      { "Content-Type": "application/json" },
    ),

  patchDraftLine: (
    draftId: string,
    lineId: string,
    payload: { qty?: number; source_text?: string; unit_price?: number | null; discount_percent?: number },
  ) =>
    httpClient.patch<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/lines/${lineId}`,
      JSON.stringify(payload),
      { "Content-Type": "application/json" },
    ),

  restoreDraftLines: (
    draftId: string,
    payload: { index: number; lines: Record<string, unknown>[]; replace_line_ids?: string[] },
  ) =>
    httpClient.post<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/lines/restore`,
      JSON.stringify({
        index: payload.index,
        lines: payload.lines,
        replace_line_ids: payload.replace_line_ids ?? [],
      }),
      { "Content-Type": "application/json" },
    ),

  checkGuids: (draftId: string) =>
    httpClient.get<GuidCheckResponse>(`/api/v1/commercial/drafts/${draftId}/guid-check`),

  explainGuid: (draftId: string, productKind: string, mark: string) =>
    httpClient.get<GuidExplainResponse>(
      `/api/v1/commercial/drafts/${draftId}/guid-explain?${new URLSearchParams({ product_kind: productKind, mark })}`,
    ),

  searchGuid: (draftId: string, productKind: string, query: string) =>
    httpClient.get<GuidSearchResponse>(
      `/api/v1/commercial/drafts/${draftId}/guid-search?${new URLSearchParams({ product_kind: productKind, q: query })}`,
    ),

  previewGuidReplace: (draftId: string, body: GuidReplaceBody) =>
    httpClient.post<GuidReplacePreview>(
      `/api/v1/commercial/drafts/${draftId}/guid-replace/preview`,
      JSON.stringify(body),
      { "Content-Type": "application/json" },
    ),

  replaceGuid: (draftId: string, body: GuidReplaceBody) =>
    httpClient.post<CommercialDraftDetails>(
      `/api/v1/commercial/drafts/${draftId}/guid-replace`,
      JSON.stringify(body),
      { "Content-Type": "application/json" },
    ),
};
