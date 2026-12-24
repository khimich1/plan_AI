import { useEffect, useState } from "react";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import { balconyCardApi } from "@/features/balcony-card/api/balconyCardApi";
import {
  useApplyBalconyOcrDraftMutation,
  useBalconyCropsQuery,
  useBalconyOcrDraftQuery,
  useDeleteBalconyCropMutation,
  useBalconyPdfLayoutQuery,
  useRecognizeStoredCropsMutation,
  useSliceBalconyPdfMutation,
  useUploadBalconyCropMutation,
} from "@/features/balcony-card/hooks/useBalconyCardQueries";
import {
  OCR_FLAG_LABEL,
  PDF_PAGE_ROLE_LABEL,
  type BalconyCropKind,
  type BalconyOcrApplyItem,
  type BalconyOcrFlag,
} from "@/features/balcony-card/types/balconyCard";
import { getErrorMessage } from "@/shared/lib/apiError";
import { saveBlobAs } from "@/shared/lib/downloadFile";

type SuggestionAccept = {
  markName: string;
  templateRow: number;
  qty: number;
};

type Props = {
  cardId: number;
  isAdmin: boolean;
  hasDrawing: boolean;
  onApply: (items: BalconyOcrApplyItem[]) => void;
  onAcceptSuggestion?: (suggestion: SuggestionAccept) => void;
};

const KIND_LABEL: Record<BalconyCropKind, string> = {
  spec: "Спецификация",
  steel: "Ведомость стали",
};

const flagSuggestion = (flag: BalconyOcrFlag): string | null => {
  if (flag.suggested_value == null) {
    return null;
  }
  if (typeof flag.suggested_value === "object") {
    return JSON.stringify(flag.suggested_value);
  }
  return String(flag.suggested_value);
};

const diameterSuggestion = (flag: BalconyOcrFlag): SuggestionAccept | null => {
  if (flag.code !== "empty_diameter" || flag.suggested_value == null) {
    return null;
  }
  if (typeof flag.suggested_value !== "object") {
    return null;
  }
  const value = flag.suggested_value as { template_row?: number; qty?: number };
  if (value.template_row == null || value.qty == null) {
    return null;
  }
  return {
    markName: String(flag.details?.mark_name ?? ""),
    templateRow: Number(value.template_row),
    qty: Number(value.qty),
  };
};

export const BalconyCardOcrPanel = ({
  cardId,
  isAdmin,
  hasDrawing,
  onApply,
  onAcceptSuggestion,
}: Props) => {
  const cropsQuery = useBalconyCropsQuery(cardId);
  const draftQuery = useBalconyOcrDraftQuery(cardId);
  const layoutQuery = useBalconyPdfLayoutQuery(cardId, hasDrawing);
  const uploadCrop = useUploadBalconyCropMutation(cardId);
  const recognize = useRecognizeStoredCropsMutation(cardId);
  const slicePdf = useSliceBalconyPdfMutation(cardId);
  const applyDraft = useApplyBalconyOcrDraftMutation(cardId);
  const deleteCrop = useDeleteBalconyCropMutation(cardId);
  const [error, setError] = useState<string | null>(null);
  const [preview, setPreview] = useState<{ cropId: number; url: string; filename: string } | null>(null);

  const crops = cropsQuery.data ?? [];
  const draft = draftQuery.data;
  const layout = layoutQuery.data;
  const hasDraft = Boolean(draft && (draft.items.length > 0 || draft.flags.length > 0));

  useEffect(() => {
    return () => {
      if (preview?.url) {
        URL.revokeObjectURL(preview.url);
      }
    };
  }, [preview]);

  const upload = (kind: BalconyCropKind, file: File | undefined) => {
    if (!file) {
      return;
    }
    setError(null);
    void uploadCrop.mutateAsync({ file, kind }).catch((err) => {
      setError(getErrorMessage(err));
    });
  };

  const downloadCrop = async (cropId: number, filename: string) => {
    setError(null);
    try {
      const file = await balconyCardApi.downloadCrop(cardId, cropId, filename);
      saveBlobAs(file.blob, file.filename);
    } catch (err) {
      setError(getErrorMessage(err));
    }
  };

  const openCrop = async (cropId: number, filename: string) => {
    setError(null);
    try {
      const file = await balconyCardApi.downloadCrop(cardId, cropId, filename);
      const url = URL.createObjectURL(file.blob);
      setPreview((current) => {
        if (current?.url) {
          URL.revokeObjectURL(current.url);
        }
        return { cropId, url, filename };
      });
    } catch (err) {
      setError(getErrorMessage(err));
    }
  };

  return (
    <div style={{ display: "grid", gap: "0.75rem" }}>
      {error && <Alert tone="error">{error}</Alert>}
      {isAdmin && (
        <div style={{ display: "flex", gap: "0.75rem", flexWrap: "wrap", alignItems: "center" }}>
          <Button
            type="button"
            variant="secondary"
            disabled={!hasDrawing || slicePdf.isPending}
            onClick={() => {
              setError(null);
              void slicePdf.mutateAsync().catch((err) => {
                setError(getErrorMessage(err));
              });
            }}
          >
            {slicePdf.isPending ? "Нарезка PDF..." : "Разметить и нарезать PDF"}
          </Button>
          <label>
            <span>Кроп спецификации</span>
            <input
              type="file"
              accept="image/png,image/jpeg,.png,.jpg,.jpeg"
              aria-label="Кроп спецификации"
              onChange={(event) => {
                upload("spec", event.target.files?.[0]);
                event.target.value = "";
              }}
            />
          </label>
          <label>
            <span>Кроп ведомости стали</span>
            <input
              type="file"
              accept="image/png,image/jpeg,.png,.jpg,.jpeg"
              aria-label="Кроп ведомости стали"
              onChange={(event) => {
                upload("steel", event.target.files?.[0]);
                event.target.value = "";
              }}
            />
          </label>
          <Button
            type="button"
            variant="secondary"
            disabled={crops.length === 0 || recognize.isPending}
            onClick={() => {
              setError(null);
              void recognize.mutateAsync(undefined).catch((err) => {
                setError(getErrorMessage(err));
              });
            }}
          >
            {recognize.isPending ? "Распознавание..." : "Распознать кропы"}
          </Button>
        </div>
      )}
      {layout?.pages && layout.pages.length > 0 && (
        <ul style={{ margin: 0, paddingLeft: "1.2rem" }}>
          {layout.pages.map((page) => (
            <li key={page.page_number}>
              Стр. {page.page_number}: {PDF_PAGE_ROLE_LABEL[page.role]}
              {page.role === "no_steel" ? " — steel не вырезается" : ""}
            </li>
          ))}
        </ul>
      )}
      {crops.length === 0 ? (
        <p style={{ margin: 0, color: "#475467" }}>Кропы ещё не приложены. Ручной кроп остаётся запасным путём.</p>
      ) : (
        <ul style={{ margin: 0, paddingLeft: "1.2rem" }}>
          {crops.map((crop) => (
            <li key={crop.id} style={{ marginBottom: "0.35rem" }}>
              {KIND_LABEL[crop.kind]}: {crop.filename}{" "}
              <Button type="button" variant="ghost" onClick={() => void openCrop(crop.id, crop.filename)}>
                Открыть кроп
              </Button>
              <Button type="button" variant="ghost" onClick={() => void downloadCrop(crop.id, crop.filename)}>
                Скачать кроп
              </Button>
              {isAdmin && (
                <>
                  <Button
                    type="button"
                    variant="ghost"
                    disabled={recognize.isPending}
                    onClick={() => {
                      setError(null);
                      void recognize.mutateAsync([crop.id]).catch((err) => {
                        setError(getErrorMessage(err));
                      });
                    }}
                  >
                    Распознать снова
                  </Button>
                  <Button
                    type="button"
                    variant="ghost"
                    disabled={deleteCrop.isPending}
                    onClick={() => {
                      setError(null);
                      void deleteCrop.mutateAsync(crop.id).catch((err) => {
                        setError(getErrorMessage(err));
                      });
                    }}
                  >
                    Удалить кроп
                  </Button>
                </>
              )}
            </li>
          ))}
        </ul>
      )}
      {preview && (
        <figure style={{ margin: 0 }}>
          <img
            src={preview.url}
            alt={`Кроп ${preview.filename}`}
            style={{ maxWidth: "100%", maxHeight: 420, border: "1px solid #e4e7ec", borderRadius: 12 }}
          />
        </figure>
      )}
      {hasDraft && draft && (
        <div style={{ display: "grid", gap: "0.5rem" }}>
          <h3 style={{ margin: 0, fontSize: "1rem" }}>Черновик OCR</h3>
          {draft.items.map((item) => (
            <p key={item.mark_name} style={{ margin: 0 }}>
              {item.mark_name}
              {item.concrete_m3 != null ? `, бетон ${item.concrete_m3} м³` : ""}
              {item.mass_kg_ocr != null ? `, масса OCR ${item.mass_kg_ocr}` : ""}
            </p>
          ))}
          {draft.flags.map((flag, index) => {
            const suggestion = flagSuggestion(flag);
            const diameter = diameterSuggestion(flag);
            return (
              <Alert key={`${flag.code}-${index}`} tone="warning">
                <strong>{OCR_FLAG_LABEL[flag.code] ?? flag.code}.</strong> {flag.message}
                {suggestion ? ` Предложение: ${suggestion}.` : ""}
                {flag.code === "source_conflict" && flag.details
                  ? ` Ведомость: ${String(flag.details.steel_kg ?? "—")} кг; спецификация: ${String(flag.details.spec_kg ?? "—")} кг.`
                  : ""}
                {flag.code === "shifted_diameter_header" && flag.details
                  ? ` Шапка: ${String((flag.details.raw_headers as string[] | undefined)?.join(" | ") ?? "—")}; веса: ${String((flag.details.raw_weights as string[] | undefined)?.join(" | ") ?? "—")}.`
                  : ""}
                {flag.code === "mark_ocr_suspect" && flag.details
                  ? ` Сырая марка: ${String(flag.details.raw_mark ?? "—")}; кандидат: ${String(flag.details.candidate_mark ?? "—")}.`
                  : ""}
                {flag.code === "unlinked_candidate" && flag.details?.steel_candidates
                  ? ` Кандидат ведомости: ${String((flag.details.steel_candidates as string[]).join(", "))}.`
                  : ""}
                {isAdmin && diameter && onAcceptSuggestion && (
                  <div style={{ marginTop: "0.4rem" }}>
                    <Button
                      type="button"
                      variant="secondary"
                      onClick={() =>
                        onAcceptSuggestion({
                          ...diameter,
                          markName: diameter.markName || draft.items[0]?.mark_name || "",
                        })
                      }
                    >
                      Принять подсказку
                    </Button>
                  </div>
                )}
              </Alert>
            );
          })}
          {isAdmin && (
            <div>
              <Button
                type="button"
                disabled={applyDraft.isPending || draft.items.length === 0}
                onClick={() => {
                  setError(null);
                  void applyDraft
                    .mutateAsync()
                    .then((payload) => onApply(payload.items))
                    .catch((err) => {
                      setError(getErrorMessage(err));
                    });
                }}
              >
                Подставить черновик в форму
              </Button>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
