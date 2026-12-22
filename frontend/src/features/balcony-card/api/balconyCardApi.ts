import { httpClient } from "@/shared/api/httpClient";
import type {
  BalconyCardAdminPatch,
  BalconyCardCreatePayload,
  BalconyCardDetail,
  BalconyCardListItem,
  BalconyCardStatus,
} from "@/features/balcony-card/types/balconyCard";

const API = "/api/v1/balcony-cards";
const JSON_HEADERS = { "Content-Type": "application/json" };

export const balconyCardApi = {
  list: (amoDealId?: string) => {
    const query = amoDealId?.trim()
      ? `?amo_deal_id=${encodeURIComponent(amoDealId.trim())}`
      : "";
    return httpClient.get<BalconyCardListItem[]>(`${API}${query}`);
  },

  create: (payload: BalconyCardCreatePayload) =>
    httpClient.post<BalconyCardDetail>(API, JSON.stringify(payload), JSON_HEADERS),

  get: (id: number) => httpClient.get<BalconyCardDetail>(`${API}/${id}`),

  patchAdmin: (id: number, payload: BalconyCardAdminPatch) =>
    httpClient.patch<BalconyCardDetail>(`${API}/${id}`, JSON.stringify(payload), JSON_HEADERS),

  patchAmoDealId: (id: number, amoDealId: string | null) =>
    httpClient.patch<BalconyCardDetail>(
      `${API}/${id}`,
      JSON.stringify({ amo_deal_id: amoDealId }),
      JSON_HEADERS,
    ),

  uploadDrawing: (id: number, file: File) => {
    const formData = new FormData();
    formData.append("file", file);
    return httpClient.post<BalconyCardDetail>(`${API}/${id}/drawing`, formData);
  },

  downloadDrawing: (id: number, fallbackName: string) =>
    httpClient.download(`${API}/${id}/drawing`, fallbackName),

  changeStatus: (id: number, status: BalconyCardStatus) =>
    httpClient.post<BalconyCardDetail>(
      `${API}/${id}/status`,
      JSON.stringify({ status }),
      JSON_HEADERS,
    ),

  downloadXlsx: (id: number, fallbackName: string) =>
    httpClient.download(`${API}/${id}/xlsx`, fallbackName),
};
