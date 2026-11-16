import { useState } from "react";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import {
  useCatalogPriceDemandQuery,
  useCatalogPriceMutation,
  useRefuseCatalogPriceMutation,
} from "@/features/nomenclature/hooks/useNomenclatureQueries";
import { formatKpIdsLabel, productKindLabel } from "@/features/nomenclature/types/nomenclature";
import { getErrorMessage } from "@/shared/lib/apiError";

const priceFieldLabel = (productKind: string): string =>
  productKind === "plate" ? "цена плиты 1,2 м" : "цена штуки";

const DemandRow = ({
  productKind,
  cellKey,
  label,
  kpIds,
}: {
  productKind: string;
  cellKey: string;
  label: string;
  kpIds: number[];
}) => {
  const priceMutation = useCatalogPriceMutation();
  const refuseMutation = useRefuseCatalogPriceMutation();
  const [value, setValue] = useState("");
  const fieldLabel = `${priceFieldLabel(productKind)}, ${label}`;
  const price = Number(value.replace(",", "."));
  const canSave = Number.isFinite(price) && price > 0;
  const pending = priceMutation.isPending || refuseMutation.isPending;
  const error = priceMutation.isError
    ? getErrorMessage(priceMutation.error)
    : refuseMutation.isError
      ? getErrorMessage(refuseMutation.error)
      : null;
  const kpLabel = formatKpIdsLabel(kpIds);

  return (
    <li style={{ display: "grid", gap: "0.4rem" }}>
      <div>
        <strong>
          {productKindLabel(productKind)} · {label}
        </strong>
        {kpLabel ? <span style={{ marginLeft: "0.5rem", color: "#475467" }}>{kpLabel}</span> : null}
      </div>
      <div style={{ display: "flex", flexWrap: "wrap", gap: "0.4rem", alignItems: "center" }}>
        <input
          aria-label={fieldLabel}
          inputMode="decimal"
          value={value}
          onChange={(event) => setValue(event.target.value)}
          style={{ width: "9rem" }}
        />
        <Button
          type="button"
          disabled={!canSave || pending}
          onClick={() => {
            void priceMutation.mutateAsync({
              product_kind: productKind,
              cell_key: cellKey,
              price,
            });
          }}
        >
          Записать
        </Button>
        <Button
          type="button"
          disabled={pending}
          onClick={() => {
            void refuseMutation.mutateAsync({ product_kind: productKind, cell_key: cellKey });
          }}
        >
          Не производим
        </Button>
      </div>
      {error ? <div style={{ color: "#b42318" }}>{error}</div> : null}
    </li>
  );
};

export const CatalogPriceDemandSection = () => {
  const query = useCatalogPriceDemandQuery();
  const items = query.data?.items ?? [];
  if (query.isError) {
    return (
      <section aria-label="Нет в прайсе" style={{ display: "grid", gap: "0.75rem" }}>
        <h2 style={{ margin: 0, fontSize: "1.1rem" }}>Нет в прайсе</h2>
        <Alert tone="error">{getErrorMessage(query.error)}</Alert>
      </section>
    );
  }
  if (query.isLoading || items.length === 0) {
    return null;
  }
  return (
    <section aria-label="Нет в прайсе" style={{ display: "grid", gap: "0.75rem" }}>
      <h2 style={{ margin: 0, fontSize: "1.1rem" }}>Нет в прайсе</h2>
      <ul style={{ listStyle: "none", margin: 0, padding: 0, display: "grid", gap: "0.85rem" }}>
        {items.map((item) => (
          <DemandRow
            key={`${item.product_kind}:${item.cell_key}`}
            productKind={item.product_kind}
            cellKey={item.cell_key}
            label={item.label}
            kpIds={item.kp_ids}
          />
        ))}
      </ul>
    </section>
  );
};
