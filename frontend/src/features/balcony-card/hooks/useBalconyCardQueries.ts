import { useMutation, useQuery, useQueryClient } from "@tanstack/react-query";
import { balconyCardApi } from "@/features/balcony-card/api/balconyCardApi";
import type {
  BalconyCardAdminPatch,
  BalconyCardCreatePayload,
  BalconyCardStatus,
  BalconyCropKind,
} from "@/features/balcony-card/types/balconyCard";

export const balconyCardKeys = {
  all: ["balcony-cards"] as const,
  list: (amoDealId: string) => ["balcony-cards", "list", amoDealId] as const,
  detail: (id: number) => ["balcony-cards", "detail", id] as const,
  crops: (id: number) => ["balcony-cards", "crops", id] as const,
  ocrDraft: (id: number) => ["balcony-cards", "ocr-draft", id] as const,
  pdfLayout: (id: number) => ["balcony-cards", "pdf-layout", id] as const,
};

export const useBalconyCardListQuery = (amoDealId: string) =>
  useQuery({
    queryKey: balconyCardKeys.list(amoDealId),
    queryFn: () => balconyCardApi.list(amoDealId),
  });

export const useBalconyCardQuery = (id: number) =>
  useQuery({
    queryKey: balconyCardKeys.detail(id),
    queryFn: () => balconyCardApi.get(id),
    enabled: Number.isFinite(id) && id > 0,
  });

export const useCreateBalconyCardMutation = () => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (payload: BalconyCardCreatePayload) => balconyCardApi.create(payload),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.all });
    },
  });
};

export const usePatchBalconyCardMutation = (id: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (payload: BalconyCardAdminPatch) => balconyCardApi.patchAdmin(id, payload),
    onSuccess: (card) => {
      queryClient.setQueryData(balconyCardKeys.detail(id), card);
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.all });
    },
  });
};

export const usePatchAmoDealIdMutation = (id: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (amoDealId: string | null) => balconyCardApi.patchAmoDealId(id, amoDealId),
    onSuccess: (card) => {
      queryClient.setQueryData(balconyCardKeys.detail(id), card);
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.all });
    },
  });
};

export const useUploadDrawingMutation = (id: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (file: File) => balconyCardApi.uploadDrawing(id, file),
    onSuccess: (card) => {
      queryClient.setQueryData(balconyCardKeys.detail(id), card);
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.all });
    },
  });
};

export const useChangeBalconyStatusMutation = (id: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (status: BalconyCardStatus) => balconyCardApi.changeStatus(id, status),
    onSuccess: (card) => {
      queryClient.setQueryData(balconyCardKeys.detail(id), card);
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.all });
    },
  });
};

export const useBalconyCropsQuery = (id: number) =>
  useQuery({
    queryKey: balconyCardKeys.crops(id),
    queryFn: () => balconyCardApi.listCrops(id),
    enabled: Number.isFinite(id) && id > 0,
  });

export const useBalconyOcrDraftQuery = (id: number) =>
  useQuery({
    queryKey: balconyCardKeys.ocrDraft(id),
    queryFn: () => balconyCardApi.getOcrDraft(id),
    enabled: Number.isFinite(id) && id > 0,
  });

export const useUploadBalconyCropMutation = (id: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: ({ file, kind }: { file: File; kind: BalconyCropKind }) =>
      balconyCardApi.uploadCrop(id, file, kind),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.crops(id) });
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.detail(id) });
    },
  });
};

export const useDeleteBalconyCropMutation = (id: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (cropId: number) => balconyCardApi.deleteCrop(id, cropId),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.crops(id) });
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.ocrDraft(id) });
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.detail(id) });
    },
  });
};

export const useRecognizeStoredCropsMutation = (id: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: (cropIds?: number[]) => balconyCardApi.recognizeStoredCrops(id, cropIds),
    onSuccess: (draft) => {
      queryClient.setQueryData(balconyCardKeys.ocrDraft(id), draft);
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.detail(id) });
    },
  });
};

export const useApplyBalconyOcrDraftMutation = (id: number) =>
  useMutation({
    mutationFn: () => balconyCardApi.applyOcrDraft(id),
  });

export const useBalconyPdfLayoutQuery = (id: number, enabled: boolean) =>
  useQuery({
    queryKey: balconyCardKeys.pdfLayout(id),
    queryFn: () => balconyCardApi.getPdfLayout(id),
    enabled: enabled && Number.isFinite(id) && id > 0,
    retry: false,
  });

export const useSliceBalconyPdfMutation = (id: number) => {
  const queryClient = useQueryClient();
  return useMutation({
    mutationFn: () => balconyCardApi.slicePdf(id),
    onSuccess: (layout) => {
      queryClient.setQueryData(balconyCardKeys.pdfLayout(id), layout);
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.crops(id) });
      void queryClient.invalidateQueries({ queryKey: balconyCardKeys.detail(id) });
    },
  });
};
