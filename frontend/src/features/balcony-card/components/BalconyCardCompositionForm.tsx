import { useEffect, useMemo, useState } from "react";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import { FieldWrapper, Input } from "@/shared/ui/Field";
import { getErrorMessage } from "@/shared/lib/apiError";
import { mergeOcrDraftIntoItems } from "@/features/balcony-card/lib/applyOcrDraft";
import { steelSumKg } from "@/features/balcony-card/lib/steelSum";
import {
  CONSUMABLE_ROWS,
  EMBED_ROWS,
  ROLLED_ROWS,
  STEEL_ROWS,
} from "@/features/balcony-card/lib/templateRows";
import {
  CONCRETE_CLASSES,
  MAX_MARKS,
  type BalconyCardDetail,
  type BalconyCardEmbed,
  type BalconyCardItem,
  type BalconyOcrApplyItem,
} from "@/features/balcony-card/types/balconyCard";

type Props = {
  card: BalconyCardDetail;
  readOnly: boolean;
  saving: boolean;
  appliedDraft?: { nonce: number; items: BalconyOcrApplyItem[] } | null;
  acceptedSuggestion?: { nonce: number; markName: string; templateRow: number; qty: number } | null;
  onSave: (payload: {
    concrete_class: string | null;
    concrete_label: string | null;
    items: BalconyCardItem[];
    embeds: BalconyCardEmbed[];
  }) => Promise<BalconyCardDetail | void>;
};

const embedsFromCard = (card: BalconyCardDetail): BalconyCardEmbed[] =>
  EMBED_ROWS.map((row) => {
    const existing = card.embeds.find((embed) => embed.template_row === row);
    return existing ?? { template_row: row, name: null, unit_price: null };
  });

const emptyItem = (): BalconyCardItem => ({
  mark_name: "",
  qty: 0,
  concrete_m3: 0.01,
  qty_by_row: {},
});

const qtyValue = (item: BalconyCardItem, row: number): string => {
  const value = item.qty_by_row[String(row)] ?? item.qty_by_row[row as unknown as string];
  return value == null ? "" : String(value);
};

export const BalconyCardCompositionForm = ({
  card,
  readOnly,
  saving,
  appliedDraft,
  acceptedSuggestion,
  onSave,
}: Props) => {
  const [concreteClass, setConcreteClass] = useState(card.concrete_class ?? "");
  const [concreteLabel, setConcreteLabel] = useState(card.concrete_label ?? "");
  const [items, setItems] = useState<BalconyCardItem[]>(
    card.items.length > 0 ? card.items : [],
  );
  const [embeds, setEmbeds] = useState<BalconyCardEmbed[]>(() => embedsFromCard(card));
  const [error, setError] = useState<string | null>(null);

  const applyCard = (next: BalconyCardDetail) => {
    setConcreteClass(next.concrete_class ?? "");
    setConcreteLabel(next.concrete_label ?? "");
    setItems(next.items.length > 0 ? next.items : []);
    setEmbeds(embedsFromCard(next));
  };

  useEffect(() => {
    if (readOnly) {
      applyCard(card);
    }
  }, [card, readOnly]);

  useEffect(() => {
    if (!appliedDraft || readOnly) {
      return;
    }
    setItems((current) => mergeOcrDraftIntoItems(current, appliedDraft.items));
  }, [appliedDraft, readOnly]);

  useEffect(() => {
    if (!acceptedSuggestion || readOnly) {
      return;
    }
    setItems((current) =>
      current.map((item) => {
        if (acceptedSuggestion.markName && item.mark_name.trim() !== acceptedSuggestion.markName.trim()) {
          return item;
        }
        return {
          ...item,
          qty_by_row: {
            ...item.qty_by_row,
            [String(acceptedSuggestion.templateRow)]: acceptedSuggestion.qty,
          },
        };
      }),
    );
  }, [acceptedSuggestion, readOnly]);

  const markLimitReached = items.length >= MAX_MARKS;

  const updateItem = (index: number, patch: Partial<BalconyCardItem>) => {
    setItems((current) => current.map((item, i) => (i === index ? { ...item, ...patch } : item)));
  };

  const updateQty = (index: number, row: number, raw: string) => {
    const parsed = raw.trim() === "" ? 0 : Number(raw);
    setItems((current) =>
      current.map((item, i) =>
        i === index
          ? { ...item, qty_by_row: { ...item.qty_by_row, [String(row)]: Number.isFinite(parsed) ? parsed : 0 } }
          : item,
      ),
    );
  };

  const handleSave = async () => {
    setError(null);
    if (items.length > MAX_MARKS) {
      setError(`На карточке не больше ${MAX_MARKS} марок.`);
      return;
    }
    for (const item of items) {
      if (!item.mark_name.trim()) {
        setError("У каждой марки должно быть имя.");
        return;
      }
      if (!Number.isInteger(item.qty) || item.qty < 0) {
        setError("Количество марки должно быть целым числом не меньше нуля.");
        return;
      }
      if (!(item.concrete_m3 > 0)) {
        setError("Объём бетона марки должен быть больше нуля.");
        return;
      }
    }
    try {
      const saved = await onSave({
        concrete_class: concreteClass || null,
        concrete_label: concreteLabel.trim() || null,
        items: items.map((item) => ({
          mark_name: item.mark_name.trim(),
          qty: item.qty,
          concrete_m3: item.concrete_m3,
          qty_by_row: item.qty_by_row,
        })),
        embeds: embeds.map((embed) => ({
          template_row: embed.template_row,
          name: embed.name?.trim() || null,
          unit_price: embed.unit_price,
        })),
      });
      if (saved) {
        applyCard(saved);
      }
    } catch (err) {
      setError(getErrorMessage(err));
    }
  };

  const rowGroups = useMemo(
    () => [
      { title: "Арматура", rows: STEEL_ROWS },
      { title: "Прокат, сетки, утеплитель", rows: ROLLED_ROWS },
      { title: "Закладные, кг на 1 шт", rows: EMBED_ROWS.map((row) => ({ row, label: `Закладная ${row}`, unit: "кг" })) },
      { title: "Расходники", rows: CONSUMABLE_ROWS },
    ],
    [],
  );

  return (
    <div style={{ display: "grid", gap: "1rem" }}>
      {error && <Alert tone="error">{error}</Alert>}
      <div style={{ display: "grid", gap: "0.75rem", gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))" }}>
        <FieldWrapper label="Класс бетона">
          <select
            value={concreteClass}
            disabled={readOnly}
            onChange={(event) => setConcreteClass(event.target.value)}
            style={{ width: "100%", border: "1px solid #d0d5dd", borderRadius: 12, padding: "0.8rem 0.9rem" }}
          >
            <option value="">не задан</option>
            {CONCRETE_CLASSES.map((value) => (
              <option key={value} value={value}>
                {value}
              </option>
            ))}
          </select>
        </FieldWrapper>
        <FieldWrapper label="Подпись бетона">
          <Input
            value={concreteLabel}
            disabled={readOnly}
            onChange={(event) => setConcreteLabel(event.target.value)}
            placeholder="Бетон В "
          />
        </FieldWrapper>
      </div>

      <section>
        <h3 style={{ marginTop: 0 }}>Закладные комплекта</h3>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse" }}>
            <thead>
              <tr>
                <th style={{ textAlign: "left", padding: "0.4rem" }}>Строка</th>
                <th style={{ textAlign: "left", padding: "0.4rem" }}>Имя</th>
                <th style={{ textAlign: "left", padding: "0.4rem" }}>Цена</th>
              </tr>
            </thead>
            <tbody>
              {embeds.map((embed, index) => (
                <tr key={embed.template_row}>
                  <td style={{ padding: "0.35rem" }}>{embed.template_row}</td>
                  <td style={{ padding: "0.35rem" }}>
                    <Input
                      value={embed.name ?? ""}
                      disabled={readOnly}
                      aria-label={`Имя закладной ${embed.template_row}`}
                      onChange={(event) =>
                        setEmbeds((current) =>
                          current.map((row, i) =>
                            i === index ? { ...row, name: event.target.value } : row,
                          ),
                        )
                      }
                    />
                  </td>
                  <td style={{ padding: "0.35rem" }}>
                    <Input
                      type="number"
                      min={0}
                      step="0.01"
                      disabled={readOnly}
                      aria-label={`Цена закладной ${embed.template_row}`}
                      value={embed.unit_price ?? ""}
                      onChange={(event) => {
                        const raw = event.target.value;
                        setEmbeds((current) =>
                          current.map((row, i) =>
                            i === index
                              ? { ...row, unit_price: raw === "" ? null : Number(raw) }
                              : row,
                          ),
                        );
                      }}
                    />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </section>

      {items.map((item, index) => (
        <section
          key={`${item.id ?? "new"}-${index}`}
          style={{ border: "1px solid #e4e7ec", borderRadius: 16, padding: "1rem" }}
        >
          <div style={{ display: "flex", justifyContent: "space-between", gap: "0.75rem", flexWrap: "wrap" }}>
            <h3 style={{ margin: 0 }}>Марка {index + 1}</h3>
            {!readOnly && (
              <Button
                type="button"
                variant="ghost"
                onClick={() => setItems((current) => current.filter((_, i) => i !== index))}
              >
                Удалить марку
              </Button>
            )}
          </div>
          <p style={{ margin: "0.5rem 0 0.75rem" }}>
            Сумма арматуры: <strong>{steelSumKg(item.qty_by_row).toFixed(2)} кг</strong>
          </p>
          <div style={{ display: "grid", gap: "0.75rem", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))" }}>
            <FieldWrapper label="Имя марки">
              <Input
                value={item.mark_name}
                disabled={readOnly}
                onChange={(event) => updateItem(index, { mark_name: event.target.value })}
              />
            </FieldWrapper>
            <FieldWrapper label="Количество, шт">
              <Input
                type="number"
                min={0}
                step={1}
                disabled={readOnly}
                value={item.qty}
                onChange={(event) => updateItem(index, { qty: Number(event.target.value) })}
              />
            </FieldWrapper>
            <FieldWrapper label="Бетон, м³ на 1 шт">
              <Input
                type="number"
                min={0}
                step="0.001"
                disabled={readOnly}
                value={item.concrete_m3}
                onChange={(event) => updateItem(index, { concrete_m3: Number(event.target.value) })}
              />
            </FieldWrapper>
          </div>
          {rowGroups.map((group) => (
            <details key={group.title} open={group.title === "Арматура"} style={{ marginTop: "0.75rem" }}>
              <summary>{group.title}</summary>
              <div
                style={{
                  display: "grid",
                  gap: "0.5rem",
                  gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))",
                  marginTop: "0.5rem",
                }}
              >
                {group.rows.map((row) => (
                  <FieldWrapper key={row.row} label={`${row.label}${row.unit ? `, ${row.unit}` : ""}`}>
                    <Input
                      type="number"
                      min={0}
                      step="0.001"
                      disabled={readOnly}
                      value={qtyValue(item, row.row)}
                      onChange={(event) => updateQty(index, row.row, event.target.value)}
                    />
                  </FieldWrapper>
                ))}
              </div>
            </details>
          ))}
        </section>
      ))}

      {!readOnly && (
        <div style={{ display: "flex", gap: "0.75rem", flexWrap: "wrap" }}>
          <Button
            type="button"
            variant="secondary"
            disabled={markLimitReached}
            onClick={() => {
              if (items.length >= MAX_MARKS) {
                setError(`На карточке не больше ${MAX_MARKS} марок.`);
                return;
              }
              setItems((current) => [...current, emptyItem()]);
            }}
          >
            Добавить марку
          </Button>
          <Button type="button" onClick={() => void handleSave()} disabled={saving}>
            {saving ? "Сохранение..." : "Сохранить состав"}
          </Button>
        </div>
      )}
      {readOnly && items.length === 0 && <p style={{ color: "#475467" }}>Состав ещё не заполнен.</p>}
    </div>
  );
};
