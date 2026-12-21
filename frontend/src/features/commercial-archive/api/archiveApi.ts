import { httpClient, resolveApiUrl } from "@/shared/api/httpClient";
import type {
  ArchiveFileKind,
  ArchiveOfferDetails,
  ArchiveOfferListItem,
  ArchiveProductTypeFilter,
  ArchiveSearchApiResponse,
  ArchiveSection,
  KpReadinessPositionsResponse,
  ProductionCompanion,
  ProductionCompanyPreview,
  ProductionEstimate,
  SpecificationChoicePayload,
  SpecificationView,
} from "@/features/commercial-archive/types/archive";
import type { CommercialDraftDetails } from "@/features/commercial-offer/types/commercialOffer";
import type {
  ContractCard,
  ContractCardCreatePayload,
  ContractCardList,
  ContractCardPatchPayload,
  DirectoryContractRef,
  DirectoryList,
  SupplyContract,
  SupplyContractCreatePayload,
  SupplyContractParseResult,
  SupplyContractPatchPayload,
  SupplyContractRegistryRow,
} from "@/features/commercial-archive/types/supplyContract";

const BASE = "/api/v1/commercial/archive";

export const archiveApi = {
  list: (section: ArchiveSection, productType?: ArchiveProductTypeFilter) => {
    const params = new URLSearchParams({ section });
    if (productType && productType !== "all") {
      params.set("product_type", productType);
    }
    return httpClient.get<ArchiveOfferListItem[]>(`${BASE}?${params.toString()}`);
  },

  getById: (kpId: number) => httpClient.get<ArchiveOfferDetails>(`${BASE}/${kpId}`),

  getSpecification: (kpId: number) =>
    httpClient.get<SpecificationView>(`${BASE}/${kpId}/specification`),

  saveSpecification: (kpId: number, choice: SpecificationChoicePayload) =>
    httpClient.put<SpecificationView>(
      `${BASE}/${kpId}/specification`,
      JSON.stringify(choice),
      { "Content-Type": "application/json" },
    ),

  downloadSpecification: (kpId: number, format: "xlsx" | "pdf" = "xlsx") =>
    httpClient.download(
      `${BASE}/${kpId}/specification/file${format === "pdf" ? "?format=pdf" : ""}`,
      format === "pdf" ? `Спецификация КП ${kpId}.pdf` : `Спецификация КП ${kpId}.xlsx`,
    ),

  getReadinessPositions: (kpId: number) =>
    httpClient.get<KpReadinessPositionsResponse>(`${BASE}/${kpId}/readiness/positions`),

  search: ({ kpId, customer }: { kpId?: number; customer?: string }) => {
    const params = new URLSearchParams();
    if (kpId !== undefined) {
      params.set("kp_id", String(kpId));
    } else if (customer !== undefined) {
      params.set("customer", customer);
    }
    return httpClient.get<ArchiveSearchApiResponse>(`${BASE}/search?${params.toString()}`);
  },

  updateDiscount: (kpId: number, discount: number) =>
    httpClient.patch<ArchiveOfferDetails>(
      `${BASE}/${kpId}/discount`,
      JSON.stringify({ discount }),
      { "Content-Type": "application/json" },
    ),

  updateLineDiscount: (kpId: number, lineId: string, discount: number) =>
    httpClient.patch<ArchiveOfferDetails>(
      `${BASE}/${kpId}/lines/${encodeURIComponent(lineId)}/discount`,
      JSON.stringify({ discount }),
      { "Content-Type": "application/json" },
    ),

  bindCounterparty: (kpId: number, counterpartyId: number) =>
    httpClient.patch<ArchiveOfferDetails>(
      `${BASE}/${kpId}/counterparty`,
      JSON.stringify({ counterparty_id: counterpartyId }),
      { "Content-Type": "application/json" },
    ),

  createAndBindCounterparty: (
    kpId: number,
    payload: { name: string; code_1c?: string | null; inn?: string | null; kpp?: string | null },
  ) =>
    httpClient.post<ArchiveOfferDetails>(
      `${BASE}/${kpId}/counterparty`,
      JSON.stringify({
        name: payload.name,
        code_1c: payload.code_1c,
        inn: payload.inn,
        kpp: payload.kpp,
      }),
      { "Content-Type": "application/json" },
    ),

  updateLogisticsCost: (
    kpId: number,
    payload: {
      logisticsCost: number;
      pileLogisticsCost?: number;
      pileTripOverrides?: Record<string, number>;
      longPileDelivery?: Record<string, { trip_cost: number }>;
      deliverySumEnabled?: boolean;
      deliverySumRub?: number;
    },
  ) =>
    httpClient.patch<ArchiveOfferDetails>(
      `${BASE}/${kpId}/logistics-cost`,
      JSON.stringify({
        logistics_cost: payload.logisticsCost,
        pile_logistics_cost: payload.pileLogisticsCost,
        pile_trip_overrides: payload.pileTripOverrides,
        long_pile_delivery: payload.longPileDelivery,
        delivery_sum_enabled: payload.deliverySumEnabled,
        delivery_sum_rub: payload.deliverySumRub,
      }),
      { "Content-Type": "application/json" },
    ),

  delete: (kpId: number) => httpClient.delete<void>(`${BASE}/${kpId}`),

  listProductionCompanions: (kpId: number) =>
    httpClient.get<ProductionCompanion[]>(`${BASE}/${kpId}/production-companions`),

  previewProductionCompany: (kpId: number, kpIds: number[]) =>
    httpClient.get<ProductionCompanyPreview>(
      `${BASE}/${kpId}/production-company-preview?kp_ids=${kpIds.join(",")}`,
    ),

  moveToProduction: (kpId: number, executionTerms: string, kpIds: number[] = []) =>
    httpClient.post<ArchiveOfferDetails>(
      `${BASE}/${kpId}/move-to-production`,
      JSON.stringify({ execution_terms: executionTerms, kp_ids: kpIds }),
      { "Content-Type": "application/json" },
    ),

  exportInvoice: (kpId: number, warehouse: string) =>
    httpClient.post<ArchiveOfferDetails>(
      `${BASE}/${kpId}/invoice-export`,
      JSON.stringify({ warehouse }),
      { "Content-Type": "application/json" },
    ),

  exportInvoiceCorrection: (kpId: number, warehouse?: string) =>
    httpClient.post<ArchiveOfferDetails>(
      `${BASE}/${kpId}/invoice-correction`,
      warehouse ? JSON.stringify({ warehouse }) : undefined,
      warehouse ? { "Content-Type": "application/json" } : undefined,
    ),

  setPayment: (kpId: number, paid: boolean) =>
    httpClient.post<ArchiveOfferDetails>(
      `${BASE}/${kpId}/payment`,
      JSON.stringify({ paid }),
      { "Content-Type": "application/json" },
    ),

  getProductionEstimate: (kpId: number) =>
    httpClient.get<ProductionEstimate>(`${BASE}/${kpId}/production-estimate`),

  buildDocumentUrl: (kpId: number, kind: ArchiveFileKind): string =>
    resolveApiUrl(`${BASE}/${kpId}/files/${kind}`),

  downloadDocument: (kpId: number, kind: ArchiveFileKind) => {
    const fallbackName =
      kind === "schema"
        ? `КП_${kpId}_schema.pdf`
        : kind === "pdf"
          ? `КП_${kpId}.pdf`
          : kind === "xlsx_delivery_in_unit"
            ? `КП_${kpId}_с_доставкой_в_цене.xlsx`
            : `КП_${kpId}.xlsx`;
    return httpClient.download(`${BASE}/${kpId}/files/${kind}`, fallbackName);
  },

  buildCurrentPlanUrl: (): string => resolveApiUrl(`${BASE}/current-plan/gantt`),

  resume: (kpId: number) =>
    httpClient.post<CommercialDraftDetails>(`${BASE}/${kpId}/resume`),

  getSupplyContract: (kpId: number) =>
    httpClient.get<SupplyContract | null>(`${BASE}/${kpId}/supply-contract`),

  createSupplyContract: (kpId: number, payload: SupplyContractCreatePayload) =>
    httpClient.post<SupplyContract>(
      `${BASE}/${kpId}/supply-contract`,
      JSON.stringify(payload),
      { "Content-Type": "application/json" },
    ),

  parseSupplyContract: (kpId: number, file: File) => {
    const body = new FormData();
    body.append("file", file);
    return httpClient.post<SupplyContractParseResult>(`${BASE}/${kpId}/supply-contract/parse`, body);
  },

  downloadSupplyContract: (kpId: number, format: "docx" | "pdf" = "docx") =>
    httpClient.download(
      `${BASE}/${kpId}/supply-contract/document${format === "pdf" ? "?format=pdf" : ""}`,
      format === "pdf" ? `dogovor-${kpId}.pdf` : `dogovor-${kpId}.docx`,
    ),

  downloadEdoAgreement: (kpId: number, format: "docx" | "pdf" = "docx") =>
    httpClient.download(
      `${BASE}/${kpId}/supply-contract/edo-agreement${format === "pdf" ? "?format=pdf" : ""}`,
      format === "pdf" ? `soglashenie-edo-${kpId}.pdf` : `soglashenie-edo-${kpId}.docx`,
    ),

  listSupplyContracts: () =>
    httpClient.get<SupplyContractRegistryRow[]>(`${BASE}/supply-contracts`),

  patchSupplyContract: (contractId: number, payload: SupplyContractPatchPayload) => {
    if (payload.file) {
      const body = new FormData();
      if (payload.status) {
        body.append("status", payload.status);
      }
      if (payload.scan_note !== undefined) {
        body.append("scan_note", payload.scan_note ?? "");
      }
      if (payload.contract_date) {
        body.append("contract_date", payload.contract_date);
      }
      body.append("file", payload.file);
      return httpClient.patch<SupplyContract>(`${BASE}/supply-contracts/${contractId}`, body);
    }
    const json: Record<string, string> = {};
    if (payload.status) {
      json.status = payload.status;
    }
    if (payload.scan_note !== undefined) {
      json.scan_note = payload.scan_note ?? "";
    }
    if (payload.contract_date) {
      json.contract_date = payload.contract_date;
    }
    return httpClient.patch<SupplyContract>(
      `${BASE}/supply-contracts/${contractId}`,
      JSON.stringify(json),
      { "Content-Type": "application/json" },
    );
  },

  replaceSupplyContract: (contractId: number, payload: SupplyContractCreatePayload) =>
    httpClient.post<SupplyContract>(
      `${BASE}/supply-contracts/${contractId}/replace`,
      JSON.stringify(payload),
      { "Content-Type": "application/json" },
    ),

  searchDirectory: (q: string) => {
    const params = new URLSearchParams({ q });
    return httpClient.get<DirectoryList>(`${BASE}/directory?${params.toString()}`);
  },

  saveDirectoryBlank: (counterpartyId: number, payload: SupplyContractCreatePayload) =>
    httpClient.post<SupplyContract & { requisites_complete: boolean }>(
      `${BASE}/directory/${counterpartyId}/contract-blank`,
      JSON.stringify(payload),
      { "Content-Type": "application/json" },
    ),

  ensureDirectoryContract: (counterpartyId: number, body: { number?: string; contract_id?: number }) =>
    httpClient.post<DirectoryContractRef>(
      `${BASE}/directory/${counterpartyId}/contract`,
      JSON.stringify(body),
      { "Content-Type": "application/json" },
    ),

  searchContractCards: (q: string) => {
    const params = new URLSearchParams({ q });
    return httpClient.get<ContractCardList>(`${BASE}/contract-cards?${params.toString()}`);
  },

  findDuplicateContractCards: (name: string, inn: string) => {
    const params = new URLSearchParams({ name, inn });
    return httpClient.get<ContractCardList>(`${BASE}/contract-cards/duplicates?${params.toString()}`);
  },

  getContractCard: (cardId: number) =>
    httpClient.get<ContractCard>(`${BASE}/contract-cards/${cardId}`),

  createContractCard: (payload: ContractCardCreatePayload) =>
    httpClient.post<ContractCard>(
      `${BASE}/contract-cards`,
      JSON.stringify(payload),
      { "Content-Type": "application/json" },
    ),

  patchContractCard: (cardId: number, payload: ContractCardPatchPayload) =>
    httpClient.patch<ContractCard>(
      `${BASE}/contract-cards/${cardId}`,
      JSON.stringify(payload),
      { "Content-Type": "application/json" },
    ),

  deleteContractCard: (cardId: number) =>
    httpClient.delete<void>(`${BASE}/contract-cards/${cardId}`),

  saveContractRequisites: (contractId: number, payload: SupplyContractCreatePayload) =>
    httpClient.post<SupplyContract & { requisites_complete: boolean }>(
      `${BASE}/supply-contracts/${contractId}/requisites`,
      JSON.stringify(payload),
      { "Content-Type": "application/json" },
    ),

  parseContractCardFile: (file: File) => {
    const body = new FormData();
    body.append("file", file);
    return httpClient.post<SupplyContractParseResult>(`${BASE}/contract-cards/parse`, body);
  },

  parseContractCard: (contractId: number, file: File) => {
    const body = new FormData();
    body.append("file", file);
    return httpClient.post<SupplyContractParseResult>(
      `${BASE}/supply-contracts/${contractId}/parse`,
      body,
    );
  },

  downloadContractDocument: (contractId: number, format: "docx" | "pdf" = "docx") =>
    httpClient.download(
      `${BASE}/supply-contracts/${contractId}/document?format=${format}`,
      format === "pdf" ? `dogovor-${contractId}.pdf` : `dogovor-${contractId}.docx`,
    ),

  downloadContractEdoAgreement: (contractId: number, format: "docx" | "pdf" = "docx") =>
    httpClient.download(
      `${BASE}/supply-contracts/${contractId}/edo-agreement?format=${format}`,
      format === "pdf" ? `soglashenie-edo-${contractId}.pdf` : `soglashenie-edo-${contractId}.docx`,
    ),
};
