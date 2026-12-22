import { useState } from "react";
import { Link, useNavigate } from "react-router";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import { Card } from "@/shared/ui/Card";
import { FieldWrapper, Input } from "@/shared/ui/Field";
import { Spinner } from "@/shared/ui/Spinner";
import { getErrorMessage } from "@/shared/lib/apiError";
import { BalconyCardCreateForm } from "@/features/balcony-card/components/BalconyCardCreateForm";
import { useBalconyCardListQuery } from "@/features/balcony-card/hooks/useBalconyCardQueries";
import { BALCONY_STATUS_LABEL } from "@/features/balcony-card/types/balconyCard";

export const BalconyCardListPage = () => {
  const navigate = useNavigate();
  const [amoFilter, setAmoFilter] = useState("");
  const [appliedFilter, setAppliedFilter] = useState("");
  const query = useBalconyCardListQuery(appliedFilter);
  const items = query.data ?? [];

  return (
    <main style={{ maxWidth: 1280, margin: "0 auto", padding: "2rem 1rem 4rem" }}>
      <div style={{ display: "grid", gap: "1rem" }}>
        <header>
          <p style={{ margin: "0 0 0.75rem" }}>
            <Link to="/new">← К выбору изделий</Link>
          </p>
          <h1 style={{ margin: 0, fontSize: "1.75rem" }}>Балконы</h1>
          <p style={{ margin: "0.4rem 0 0", color: "#475467" }}>
            Карточки комплектов «Инд изд»: чертёж, состав и выгрузка шаблона.
          </p>
        </header>

        <Card title="Новая карточка">
          <BalconyCardCreateForm onCreated={(card) => navigate(`/balcony-cards/${card.id}`)} />
        </Card>

        <Card title="Список карточек">
          <form
            onSubmit={(event) => {
              event.preventDefault();
              setAppliedFilter(amoFilter.trim());
            }}
            style={{ display: "flex", gap: "0.75rem", alignItems: "end", marginBottom: "1rem" }}
          >
            <div style={{ flex: 1 }}>
              <FieldWrapper label="Фильтр по номеру сделки">
                <Input
                  value={amoFilter}
                  onChange={(event) => setAmoFilter(event.target.value)}
                  aria-label="Фильтр по номеру сделки"
                />
              </FieldWrapper>
            </div>
            <Button type="submit" variant="secondary">
              Найти
            </Button>
          </form>

          {query.isLoading && <Spinner />}
          {query.isError && <Alert tone="error">{getErrorMessage(query.error)}</Alert>}
          {!query.isLoading && items.length === 0 && (
            <p role="status" style={{ color: "#475467" }}>
              {appliedFilter
                ? "По этому номеру сделки карточек нет."
                : "Карточек пока нет."}
            </p>
          )}
          {items.length > 0 && (
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse" }}>
                <thead>
                  <tr>
                    {["Название", "Клиент", "Сделка", "Статус", "PDF", "Обновлена"].map((heading) => (
                      <th
                        key={heading}
                        style={{
                          textAlign: "left",
                          padding: "0.6rem 0.4rem",
                          borderBottom: "1px solid #e4e7ec",
                          color: "#475467",
                          fontWeight: 600,
                        }}
                      >
                        {heading}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {items.map((item) => (
                    <tr key={item.id}>
                      <td style={{ padding: "0.7rem 0.4rem", borderBottom: "1px solid #f2f4f7" }}>
                        <Link to={`/balcony-cards/${item.id}`}>{item.title}</Link>
                      </td>
                      <td style={{ padding: "0.7rem 0.4rem", borderBottom: "1px solid #f2f4f7" }}>
                        {item.customer_name || "—"}
                      </td>
                      <td style={{ padding: "0.7rem 0.4rem", borderBottom: "1px solid #f2f4f7" }}>
                        {item.amo_deal_id || "—"}
                      </td>
                      <td style={{ padding: "0.7rem 0.4rem", borderBottom: "1px solid #f2f4f7" }}>
                        {BALCONY_STATUS_LABEL[item.status]}
                      </td>
                      <td style={{ padding: "0.7rem 0.4rem", borderBottom: "1px solid #f2f4f7" }}>
                        {item.has_drawing ? "есть" : "нет"}
                      </td>
                      <td style={{ padding: "0.7rem 0.4rem", borderBottom: "1px solid #f2f4f7" }}>
                        {item.updated_at}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </Card>
      </div>
    </main>
  );
};
