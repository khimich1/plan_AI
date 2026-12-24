import { useEffect, useState } from "react";
import { Link, useParams } from "react-router";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import { Card } from "@/shared/ui/Card";
import { FieldWrapper, Input, Textarea } from "@/shared/ui/Field";
import { Spinner } from "@/shared/ui/Spinner";
import { useAuth } from "@/features/auth/model/AuthProvider";
import { balconyCardApi } from "@/features/balcony-card/api/balconyCardApi";
import { BalconyCardCompositionForm } from "@/features/balcony-card/components/BalconyCardCompositionForm";
import { BalconyCardOcrPanel } from "@/features/balcony-card/components/BalconyCardOcrPanel";
import {
  useBalconyCardQuery,
  useChangeBalconyStatusMutation,
  usePatchAmoDealIdMutation,
  usePatchBalconyCardMutation,
  useUploadDrawingMutation,
} from "@/features/balcony-card/hooks/useBalconyCardQueries";
import { BALCONY_STATUS_LABEL, type BalconyOcrApplyItem } from "@/features/balcony-card/types/balconyCard";
import { getErrorMessage } from "@/shared/lib/apiError";
import { saveBlobAs } from "@/shared/lib/downloadFile";

const updaterLabel = (card: { updated_by: number | null; updated_by_name?: string | null }) => {
  if (card.updated_by_name) {
    return card.updated_by_name;
  }
  if (card.updated_by != null) {
    return `пользователь ${card.updated_by}`;
  }
  return null;
};

export const BalconyCardPage = () => {
  const { id } = useParams();
  const cardId = Number(id);
  const { user } = useAuth();
  const isAdmin = user?.role === "admin";
  const query = useBalconyCardQuery(cardId);
  const patchAdmin = usePatchBalconyCardMutation(cardId);
  const patchAmo = usePatchAmoDealIdMutation(cardId);
  const uploadDrawing = useUploadDrawingMutation(cardId);
  const changeStatus = useChangeBalconyStatusMutation(cardId);
  const [amoDealId, setAmoDealId] = useState<string | null>(null);
  const [title, setTitle] = useState("");
  const [customerName, setCustomerName] = useState("");
  const [comment, setComment] = useState("");
  const [headerDirty, setHeaderDirty] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [appliedDraft, setAppliedDraft] = useState<{ nonce: number; items: BalconyOcrApplyItem[] } | null>(
    null,
  );
  const [acceptedSuggestion, setAcceptedSuggestion] = useState<{
    nonce: number;
    markName: string;
    templateRow: number;
    qty: number;
  } | null>(null);

  const card = query.data;
  const amoValue = amoDealId ?? card?.amo_deal_id ?? "";
  const canEditDraftFields = Boolean(card && (isAdmin || card.status === "draft"));
  const canUploadPdf = Boolean(card && (isAdmin || card.status === "draft"));
  const pdfReplaceResetsDraft = Boolean(
    isAdmin && card && (card.status === "on_review" || card.status === "confirmed"),
  );

  useEffect(() => {
    if (!card || headerDirty) {
      return;
    }
    setTitle(card.title);
    setCustomerName(card.customer_name ?? "");
    setComment(card.comment ?? "");
  }, [card, headerDirty]);

  if (!Number.isFinite(cardId) || cardId <= 0) {
    return (
      <main style={{ maxWidth: 1280, margin: "0 auto", padding: "2rem 1rem" }}>
        <Alert tone="error">Некорректный номер карточки.</Alert>
      </main>
    );
  }

  if (query.isLoading) {
    return (
      <main style={{ maxWidth: 1280, margin: "0 auto", padding: "2rem 1rem" }}>
        <Spinner />
      </main>
    );
  }

  if (query.isError || !card) {
    return (
      <main style={{ maxWidth: 1280, margin: "0 auto", padding: "2rem 1rem" }}>
        <Alert tone="error">{getErrorMessage(query.error) || "Карточка не найдена."}</Alert>
      </main>
    );
  }

  const downloadPdf = async () => {
    setError(null);
    try {
      const file = await balconyCardApi.downloadDrawing(card.id, card.drawing_filename || "drawing.pdf");
      saveBlobAs(file.blob, file.filename);
    } catch (err) {
      setError(getErrorMessage(err));
    }
  };

  const downloadXlsx = async () => {
    setError(null);
    try {
      const file = await balconyCardApi.downloadXlsx(card.id, `${card.title}.xlsx`);
      saveBlobAs(file.blob, file.filename);
    } catch (err) {
      setError(getErrorMessage(err));
    }
  };

  const saveHeader = async () => {
    setError(null);
    if (!title.trim()) {
      setError("Название карточки обязательно.");
      return;
    }
    try {
      await patchAdmin.mutateAsync({
        title: title.trim(),
        customer_name: customerName.trim() || null,
        comment: comment.trim() || null,
      });
      setHeaderDirty(false);
    } catch (err) {
      setError(getErrorMessage(err));
    }
  };

  const updater = updaterLabel(card);

  return (
    <main style={{ maxWidth: 1280, margin: "0 auto", padding: "2rem 1rem 4rem" }}>
      <div style={{ display: "grid", gap: "1rem" }}>
        <p style={{ margin: 0 }}>
          <Link to="/balcony-cards">← К списку балконов</Link>
        </p>
        <header>
          <h1 style={{ margin: 0, fontSize: "1.75rem" }}>{card.title}</h1>
          <p style={{ margin: "0.4rem 0 0", color: "#475467" }}>
            Статус: {BALCONY_STATUS_LABEL[card.status]}. Обновлена {card.updated_at}
            {updater ? `, ${updater}` : ""}.
          </p>
        </header>
        {error && <Alert tone="error">{error}</Alert>}

        <Card title="Карточка">
          <div style={{ display: "grid", gap: "0.75rem" }}>
            {isAdmin ? (
              <>
                <FieldWrapper label="Название комплекта">
                  <Input
                    value={title}
                    aria-label="Название комплекта"
                    onChange={(event) => {
                      setHeaderDirty(true);
                      setTitle(event.target.value);
                    }}
                  />
                </FieldWrapper>
                <FieldWrapper label="Клиент">
                  <Input
                    value={customerName}
                    aria-label="Клиент"
                    onChange={(event) => {
                      setHeaderDirty(true);
                      setCustomerName(event.target.value);
                    }}
                  />
                </FieldWrapper>
                <FieldWrapper label="Комментарий">
                  <Textarea
                    value={comment}
                    aria-label="Комментарий"
                    onChange={(event) => {
                      setHeaderDirty(true);
                      setComment(event.target.value);
                    }}
                    style={{ minHeight: 80 }}
                  />
                </FieldWrapper>
                <div>
                  <Button
                    type="button"
                    variant="secondary"
                    disabled={patchAdmin.isPending}
                    onClick={() => void saveHeader()}
                  >
                    Сохранить шапку
                  </Button>
                </div>
              </>
            ) : (
              <>
                <div>Клиент: {card.customer_name || "—"}</div>
                <div>Комментарий: {card.comment || "—"}</div>
              </>
            )}
            <FieldWrapper label="Номер сделки amoCRM">
              <Input
                value={amoValue}
                disabled={!canEditDraftFields}
                onChange={(event) => setAmoDealId(event.target.value)}
              />
            </FieldWrapper>
            {canEditDraftFields && (
              <div>
                <Button
                  type="button"
                  variant="secondary"
                  disabled={patchAmo.isPending}
                  onClick={() =>
                    void patchAmo.mutateAsync(amoValue.trim() || null).catch((err) => {
                      setError(getErrorMessage(err));
                    })
                  }
                >
                  Сохранить номер сделки
                </Button>
              </div>
            )}
            <div>PDF: {card.drawing_filename || "не приложен"}</div>
            {pdfReplaceResetsDraft && (
              <p role="status" style={{ margin: 0, color: "#475467" }}>
                Замена PDF вернёт карточку в черновик.
              </p>
            )}
            <div style={{ display: "flex", gap: "0.75rem", flexWrap: "wrap" }}>
              {card.has_drawing && (
                <Button type="button" variant="secondary" onClick={() => void downloadPdf()}>
                  Скачать PDF
                </Button>
              )}
              {canUploadPdf && (
                <label>
                  <span className="sr-only">Загрузить PDF</span>
                  <input
                    type="file"
                    accept="application/pdf,.pdf"
                    aria-label="Загрузить PDF"
                    onChange={(event) => {
                      const file = event.target.files?.[0];
                      if (!file) {
                        return;
                      }
                      void uploadDrawing.mutateAsync(file).catch((err) => {
                        setError(getErrorMessage(err));
                      });
                      event.target.value = "";
                    }}
                  />
                </label>
              )}
              <Button
                type="button"
                disabled={card.qty_sum < 1 || !card.concrete_class}
                onClick={() => void downloadXlsx()}
              >
                Скачать Excel
              </Button>
            </div>
            {isAdmin && (
              <div style={{ display: "flex", gap: "0.75rem", flexWrap: "wrap" }}>
                {card.status === "draft" && (
                  <Button
                    type="button"
                    variant="secondary"
                    onClick={() =>
                      void changeStatus.mutateAsync("on_review").catch((err) => {
                        setError(getErrorMessage(err));
                      })
                    }
                  >
                    На проверку
                  </Button>
                )}
                {card.status === "on_review" && (
                  <>
                    <Button
                      type="button"
                      onClick={() =>
                        void changeStatus.mutateAsync("confirmed").catch((err) => {
                          setError(getErrorMessage(err));
                        })
                      }
                    >
                      Подтвердить
                    </Button>
                    <Button
                      type="button"
                      variant="secondary"
                      onClick={() =>
                        void changeStatus.mutateAsync("draft").catch((err) => {
                          setError(getErrorMessage(err));
                        })
                      }
                    >
                      Вернуть в черновик
                    </Button>
                  </>
                )}
              </div>
            )}
          </div>
        </Card>

        <Card title="Кропы и черновик OCR">
          <BalconyCardOcrPanel
            cardId={card.id}
            isAdmin={isAdmin}
            hasDrawing={card.has_drawing}
            onApply={(items) => setAppliedDraft({ nonce: Date.now(), items })}
            onAcceptSuggestion={(suggestion) =>
              setAcceptedSuggestion({ nonce: Date.now(), ...suggestion })
            }
          />
        </Card>

        <Card title="Состав">
          <BalconyCardCompositionForm
            key={card.id}
            card={card}
            readOnly={!isAdmin}
            saving={patchAdmin.isPending}
            appliedDraft={appliedDraft}
            acceptedSuggestion={acceptedSuggestion}
            onSave={async (payload) => patchAdmin.mutateAsync(payload)}
          />
        </Card>
      </div>
    </main>
  );
};
