import { useMutation, useQuery, useQueryClient } from "@tanstack/react-query";
import { archiveApi } from "@/features/commercial-archive/api/archiveApi";
import type {
  ArchiveFileKind,
  ArchiveOfferDetails,
  ArchiveOfferListItem,
  ArchiveProductTypeFilter,
  ArchiveSearchApiResponse,
  ArchiveSearchState,
  ArchiveSection,
  KpReadinessPositionsResponse,
  ProductionCompanion,
  ProductionCompanyPreview,
  ProductionEstimate,
  SpecificationChoicePayload,
  SpecificationView,
} from "@/features/commercial-archive/types/archive";
import { saveBlobAs } from "@/shared/lib/downloadFile";
import type {
  ContractCard,
  ContractCardCreatePayload,
  ContractCardList,
  ContractCardPatchPayload,
  DirectoryList,
  SupplyContract,
  SupplyContractCreatePayload,
  SupplyContractPatchPayload,
  SupplyContractRegistryRow,
} from "@/features/commercial-archive/types/supplyContract";

export const archiveKeys = {
  all: ["archive"] as const,
  list: (section: ArchiveSection, productType: ArchiveProductTypeFilter = "all") =>
    ["archive", "list", section, productType] as const,
  detail: (kpId: number) => ["archive", "offer", kpId] as const,
  specification: (kpId: number) => ["archive", "specification", kpId] as const,
  readinessPositions: (kpId: number) => ["archive", "readiness-positions", kpId] as const,
  companions: (kpId: number) => ["archive", "production-companions", kpId] as const,
  companyPreview: (kpId: number, kpIds: number[]) =>
    ["archive", "production-company-preview", kpId, kpIds] as const,
  search: (state: ArchiveSearchState) =>
    [
      "archive",
      "search",
      state?.kind ?? null,
      state?.kind === "number" ? state.value : state?.kind === "customer" ? state.value : null,
    ] as const,
  estimate: (kpId: number) => ["archive", "estimate", kpId] as const,
  supplyContract: (kpId: number) => ["archive", "supply-contract", kpId] as const,
  supplyRegistry: () => ["archive", "supply-contracts"] as const,
  contractCards: (q: string) => ["archive", "contract-cards", q] as const,
  directory: (q: string) => ["archive", "directory", q] as const,
  contractCard: (cardId: number) => ["archive", "contract-card", cardId] as const,
};

export const useArchiveListQuery = (
  section: ArchiveSection,
  productTypeFilter: ArchiveProductTypeFilter = "all",
) =>
  useQuery<ArchiveOfferListItem[]>({
    queryKey: archiveKeys.list(section, productTypeFilter),
    queryFn: () => archiveApi.list(section, productTypeFilter),
    staleTime: 15_000,
  });

export const useArchiveOfferQuery = (kpId: number | null) =>
  useQuery<ArchiveOfferDetails>({
    queryKey: archiveKeys.detail(kpId ?? -1),
    queryFn: () => archiveApi.getById(kpId as number),
    enabled: kpId !== null,
  });

export const useSpecificationQuery = (kpId: number | null) =>
  useQuery<SpecificationView>({
    queryKey: archiveKeys.specification(kpId ?? -1),
    queryFn: () => archiveApi.getSpecification(kpId as number),
    enabled: kpId !== null,
  });

export const useSaveSpecificationMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ kpId, choice }: { kpId: number; choice: SpecificationChoicePayload }) =>
      archiveApi.saveSpecification(kpId, choice),
    onSuccess: (view, { kpId }) => {
      queryClient.setQueryData(archiveKeys.specification(kpId), view);
      queryClient.invalidateQueries({ queryKey: archiveKeys.detail(kpId) });
    },
  });
};

export const useDownloadSpecificationMutation = () =>
  useMutation({
    mutationFn: async (input: number | { kpId: number; format?: "xlsx" | "pdf" }) => {
      const kpId = typeof input === "number" ? input : input.kpId;
      const format = typeof input === "number" ? "xlsx" : (input.format ?? "xlsx");
      const result = await archiveApi.downloadSpecification(kpId, format);
      saveBlobAs(result.blob, result.filename);
      return result;
    },
  });

export const useKpReadinessPositionsQuery = (
  kpId: number | null,
  options?: { enabled?: boolean },
) =>
  useQuery<KpReadinessPositionsResponse>({
    queryKey: archiveKeys.readinessPositions(kpId ?? -1),
    queryFn: () => archiveApi.getReadinessPositions(kpId as number),
    enabled: kpId !== null && (options?.enabled ?? true),
    staleTime: 15_000,
  });

export const useArchiveSearchQuery = (searchState: ArchiveSearchState) =>
  useQuery<ArchiveSearchApiResponse>({
    queryKey: archiveKeys.search(searchState),
    queryFn: () => {
      if (searchState?.kind === "number") {
        return archiveApi.search({ kpId: searchState.value });
      }
      if (searchState?.kind === "customer") {
        return archiveApi.search({ customer: searchState.value });
      }
      throw new Error("Search state is empty");
    },
    enabled: searchState !== null,
  });

export const useProductionEstimateQuery = (kpId: number | null) =>
  useQuery<ProductionEstimate>({
    queryKey: archiveKeys.estimate(kpId ?? -1),
    queryFn: () => archiveApi.getProductionEstimate(kpId as number),
    enabled: kpId !== null,
    staleTime: 60_000,
  });

export const useUpdateDiscountMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ kpId, discount }: { kpId: number; discount: number }) =>
      archiveApi.updateDiscount(kpId, discount),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useUpdateLineDiscountMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ kpId, lineId, discount }: { kpId: number; lineId: string; discount: number }) =>
      archiveApi.updateLineDiscount(kpId, lineId, discount),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useBindCounterpartyMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ kpId, counterpartyId }: { kpId: number; counterpartyId: number }) =>
      archiveApi.bindCounterparty(kpId, counterpartyId),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useCreateAndBindCounterpartyMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({
      kpId,
      name,
      code_1c,
      inn,
      kpp,
    }: {
      kpId: number;
      name: string;
      code_1c?: string | null;
      inn?: string | null;
      kpp?: string | null;
    }) => archiveApi.createAndBindCounterparty(kpId, { name, code_1c, inn, kpp }),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useUpdateLogisticsCostMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({
      kpId,
      logisticsCost,
      pileLogisticsCost,
      pileTripOverrides,
      longPileDelivery,
      deliverySumEnabled,
      deliverySumRub,
    }: {
      kpId: number;
      logisticsCost: number;
      pileLogisticsCost?: number;
      pileTripOverrides?: Record<string, number>;
      longPileDelivery?: Record<string, { trip_cost: number }>;
      deliverySumEnabled?: boolean;
      deliverySumRub?: number;
    }) =>
      archiveApi.updateLogisticsCost(kpId, {
        logisticsCost,
        pileLogisticsCost,
        pileTripOverrides,
        longPileDelivery,
        ...(deliverySumEnabled !== undefined ? { deliverySumEnabled } : {}),
        ...(deliverySumRub !== undefined ? { deliverySumRub } : {}),
      }),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useDeleteOfferMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (kpId: number) => archiveApi.delete(kpId),
    onSuccess: (_, kpId) => {
      queryClient.removeQueries({ queryKey: archiveKeys.detail(kpId) });
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useProductionCompanionsQuery = (kpId: number | null) =>
  useQuery<ProductionCompanion[]>({
    queryKey: archiveKeys.companions(kpId ?? -1),
    queryFn: () => archiveApi.listProductionCompanions(kpId as number),
    enabled: kpId !== null,
  });

export const useProductionCompanyPreviewQuery = (kpId: number | null, kpIds: number[]) =>
  useQuery<ProductionCompanyPreview>({
    queryKey: archiveKeys.companyPreview(kpId ?? -1, kpIds),
    queryFn: () => archiveApi.previewProductionCompany(kpId as number, kpIds),
    enabled: kpId !== null && kpIds.length > 0,
  });

export const useMoveToProductionMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({
      kpId,
      executionTerms,
      kpIds = [],
    }: {
      kpId: number;
      executionTerms: string;
      kpIds?: number[];
    }) => archiveApi.moveToProduction(kpId, executionTerms, kpIds),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useSupplyContractQuery = (kpId: number | null, enabled: boolean) =>
  useQuery<SupplyContract | null>({
    queryKey: archiveKeys.supplyContract(kpId ?? -1),
    queryFn: () => archiveApi.getSupplyContract(kpId as number),
    enabled: enabled && kpId !== null,
  });

export const useSupplyContractRegistryQuery = (enabled: boolean) =>
  useQuery<SupplyContractRegistryRow[]>({
    queryKey: archiveKeys.supplyRegistry(),
    queryFn: () => archiveApi.listSupplyContracts(),
    enabled,
  });

export const useCreateSupplyContractMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ kpId, payload }: { kpId: number; payload: SupplyContractCreatePayload }) =>
      archiveApi.createSupplyContract(kpId, payload),
    onSuccess: (contract, { kpId }) => {
      queryClient.setQueryData(archiveKeys.supplyContract(kpId), contract);
      queryClient.invalidateQueries({ queryKey: archiveKeys.supplyRegistry() });
    },
  });
};

export const useParseSupplyContractMutation = () =>
  useMutation({
    mutationFn: ({ kpId, file }: { kpId: number; file: File }) =>
      archiveApi.parseSupplyContract(kpId, file),
  });

export const usePatchSupplyContractMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ contractId, payload }: { contractId: number; payload: SupplyContractPatchPayload }) =>
      archiveApi.patchSupplyContract(contractId, payload),
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: archiveKeys.supplyRegistry() });
      queryClient.invalidateQueries({ queryKey: ["archive", "supply-contract"] });
    },
  });
};

export const useReplaceSupplyContractMutation = (kpId: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ contractId, payload }: { contractId: number; payload: SupplyContractCreatePayload }) =>
      archiveApi.replaceSupplyContract(contractId, payload),
    onSuccess: (contract) => {
      queryClient.setQueryData(archiveKeys.supplyContract(kpId), contract);
      queryClient.invalidateQueries({ queryKey: archiveKeys.supplyRegistry() });
    },
  });
};

export const useDownloadSupplyContractMutation = () =>
  useMutation({
    mutationFn: async ({ kpId, format }: { kpId: number; format: "docx" | "pdf" }) => {
      const result = await archiveApi.downloadSupplyContract(kpId, format);
      saveBlobAs(result.blob, result.filename);
      return result;
    },
  });

export const useDownloadEdoAgreementMutation = () =>
  useMutation({
    mutationFn: async ({ kpId, format }: { kpId: number; format: "docx" | "pdf" }) => {
      const result = await archiveApi.downloadEdoAgreement(kpId, format);
      saveBlobAs(result.blob, result.filename);
      return result;
    },
  });

export const useDirectoryQuery = (q: string) =>
  useQuery<DirectoryList>({
    queryKey: archiveKeys.directory(q),
    queryFn: () => archiveApi.searchDirectory(q),
    enabled: q.trim().length >= 2,
  });

export const useSaveDirectoryBlankMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({
      counterpartyId,
      payload,
    }: {
      counterpartyId: number;
      payload: SupplyContractCreatePayload;
    }) => archiveApi.saveDirectoryBlank(counterpartyId, payload),
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ["archive", "directory"] });
      queryClient.invalidateQueries({ queryKey: ["archive", "offer"] });
      queryClient.invalidateQueries({ queryKey: archiveKeys.supplyRegistry() });
    },
  });
};

export const useEnsureDirectoryContractMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({
      counterpartyId,
      number,
      contractId,
    }: {
      counterpartyId: number;
      number?: string;
      contractId?: number;
    }) => {
      const body: { number?: string; contract_id?: number } = {};
      if (number) {
        body.number = number;
      }
      if (contractId != null) {
        body.contract_id = contractId;
      }
      return archiveApi.ensureDirectoryContract(counterpartyId, body);
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ["archive", "directory"] });
      queryClient.invalidateQueries({ queryKey: ["archive", "offer"] });
    },
  });
};

export const useContractCardsQuery = (q: string, options?: { enabled?: boolean }) =>
  useQuery<ContractCardList>({
    queryKey: archiveKeys.contractCards(q),
    queryFn: () => archiveApi.searchContractCards(q),
    enabled: options?.enabled ?? true,
  });

export const useContractCardQuery = (cardId: number | null) =>
  useQuery<ContractCard>({
    queryKey: archiveKeys.contractCard(cardId ?? -1),
    queryFn: () => archiveApi.getContractCard(cardId as number),
    enabled: cardId !== null,
  });

export const useCreateContractCardMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (payload: ContractCardCreatePayload) => archiveApi.createContractCard(payload),
    onSuccess: (card) => {
      queryClient.setQueryData(archiveKeys.contractCard(card.id), card);
      queryClient.invalidateQueries({ queryKey: ["archive", "contract-cards"] });
      queryClient.invalidateQueries({ queryKey: archiveKeys.supplyRegistry() });
    },
  });
};

export const usePatchContractCardMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ cardId, payload }: { cardId: number; payload: ContractCardPatchPayload }) =>
      archiveApi.patchContractCard(cardId, payload),
    onSuccess: (card) => {
      queryClient.setQueryData(archiveKeys.contractCard(card.id), card);
      queryClient.invalidateQueries({ queryKey: ["archive", "contract-cards"] });
      queryClient.invalidateQueries({ queryKey: archiveKeys.supplyRegistry() });
    },
  });
};

export const useDeleteContractCardMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (cardId: number) => archiveApi.deleteContractCard(cardId),
    onSuccess: (_result, cardId) => {
      queryClient.removeQueries({ queryKey: archiveKeys.contractCard(cardId) });
      queryClient.invalidateQueries({ queryKey: ["archive", "contract-cards"] });
      queryClient.invalidateQueries({ queryKey: archiveKeys.supplyRegistry() });
    },
  });
};

export const useSaveContractRequisitesMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({
      contractId,
      payload,
    }: {
      contractId: number;
      payload: SupplyContractCreatePayload;
    }) => archiveApi.saveContractRequisites(contractId, payload),
    onSuccess: (contract) => {
      queryClient.invalidateQueries({ queryKey: archiveKeys.contractCard(contract.id) });
      queryClient.invalidateQueries({ queryKey: ["archive", "contract-cards"] });
      queryClient.invalidateQueries({ queryKey: archiveKeys.supplyRegistry() });
    },
  });
};

export const useParseContractCardMutation = () =>
  useMutation({
    mutationFn: ({ contractId, file }: { contractId: number; file: File }) =>
      archiveApi.parseContractCard(contractId, file),
  });

export const useParseContractCardFileMutation = () =>
  useMutation({
    mutationFn: (file: File) => archiveApi.parseContractCardFile(file),
  });

export const useDownloadContractDocumentMutation = () =>
  useMutation({
    mutationFn: async ({ contractId, format }: { contractId: number; format: "docx" | "pdf" }) => {
      const result = await archiveApi.downloadContractDocument(contractId, format);
      saveBlobAs(result.blob, result.filename);
      return result;
    },
  });

export const useDownloadContractEdoAgreementMutation = () =>
  useMutation({
    mutationFn: async ({ contractId, format }: { contractId: number; format: "docx" | "pdf" }) => {
      const result = await archiveApi.downloadContractEdoAgreement(contractId, format);
      saveBlobAs(result.blob, result.filename);
      return result;
    },
  });

export const useExportInvoiceMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ kpId, warehouse }: { kpId: number; warehouse: string }) =>
      archiveApi.exportInvoice(kpId, warehouse),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useExportInvoiceCorrectionMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ kpId, warehouse }: { kpId: number; warehouse?: string }) =>
      archiveApi.exportInvoiceCorrection(kpId, warehouse),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useSetArchivePaymentMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ kpId, paid }: { kpId: number; paid: boolean }) =>
      archiveApi.setPayment(kpId, paid),
    onSuccess: (offer) => {
      queryClient.setQueryData(archiveKeys.detail(offer.kp_id), offer);
      queryClient.invalidateQueries({ queryKey: archiveKeys.all });
    },
  });
};

export const useArchiveDocumentMutation = (kind: ArchiveFileKind) =>
  useMutation({
    mutationKey: ["archive", "document", kind],
    mutationFn: async (kpId: number) => {
      const result = await archiveApi.downloadDocument(kpId, kind);
      saveBlobAs(result.blob, result.filename);
      return result;
    },
  });
