import { useState, type FormEvent } from "react";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import { FieldWrapper, Input, Textarea } from "@/shared/ui/Field";
import { getErrorMessage } from "@/shared/lib/apiError";
import { useCreateBalconyCardMutation } from "@/features/balcony-card/hooks/useBalconyCardQueries";
import type { BalconyCardDetail } from "@/features/balcony-card/types/balconyCard";

type Props = {
  onCreated: (card: BalconyCardDetail) => void;
};

export const BalconyCardCreateForm = ({ onCreated }: Props) => {
  const mutation = useCreateBalconyCardMutation();
  const [title, setTitle] = useState("");
  const [customerName, setCustomerName] = useState("");
  const [comment, setComment] = useState("");
  const [amoDealId, setAmoDealId] = useState("");
  const [error, setError] = useState<string | null>(null);

  const onSubmit = async (event: FormEvent) => {
    event.preventDefault();
    setError(null);
    if (!title.trim()) {
      setError("Укажите название комплекта.");
      return;
    }
    try {
      const card = await mutation.mutateAsync({
        title: title.trim(),
        customer_name: customerName.trim() || null,
        comment: comment.trim() || null,
        amo_deal_id: amoDealId.trim() || null,
      });
      setTitle("");
      setCustomerName("");
      setComment("");
      setAmoDealId("");
      onCreated(card);
    } catch (err) {
      setError(getErrorMessage(err));
    }
  };

  return (
    <form onSubmit={onSubmit} style={{ display: "grid", gap: "0.85rem" }}>
      {error && <Alert tone="error">{error}</Alert>}
      <FieldWrapper label="Название комплекта">
        <Input
          value={title}
          onChange={(event) => setTitle(event.target.value)}
          required
          aria-required
        />
      </FieldWrapper>
      <FieldWrapper label="Клиент">
        <Input value={customerName} onChange={(event) => setCustomerName(event.target.value)} />
      </FieldWrapper>
      <FieldWrapper label="Номер сделки amoCRM">
        <Input value={amoDealId} onChange={(event) => setAmoDealId(event.target.value)} />
      </FieldWrapper>
      <FieldWrapper label="Комментарий">
        <Textarea
          value={comment}
          onChange={(event) => setComment(event.target.value)}
          style={{ minHeight: 80 }}
        />
      </FieldWrapper>
      <div>
        <Button type="submit" disabled={mutation.isPending}>
          {mutation.isPending ? "Создание..." : "Создать карточку"}
        </Button>
      </div>
    </form>
  );
};
