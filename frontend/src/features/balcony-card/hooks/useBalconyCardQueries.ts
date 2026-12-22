import { useMutation, useQuery, useQueryClient } from "@tanstack/react-query";
import { balconyCardApi } from "@/features/balcony-card/api/balconyCardApi";
import type {
  BalconyCardAdminPatch,
  BalconyCardCreatePayload,
  BalconyCardStatus,
} from "@/features/balcony-card/types/balconyCard";

export const balconyCardKeys = {
  all: ["balcony-cards"] as const,
  list: (amoDealId: string) => ["balcony-cards", "list", amoDealId] as const,
  detail: (id: number) => ["balcony-cards", "detail", id] as const,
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
