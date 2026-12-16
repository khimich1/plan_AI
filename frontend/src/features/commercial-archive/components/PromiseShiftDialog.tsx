import type { CSSProperties } from "react";
import { Button } from "@/shared/ui/Button";
import type { PromiseNoRoom } from "@/features/factory-capacity/api/promiseQuote";

const WEEKDAYS = ["вс", "пн", "вт", "ср", "чт", "пт", "сб"] as const;

const CLOSED_DAY = "Этот день выходной, праздник или без ёмкости.";

const backdropStyle: CSSProperties = {
  position: "fixed",
  inset: 0,
  background: "rgba(15, 23, 42, 0.45)",
  display: "flex",
  alignItems: "center",
  justifyContent: "center",
  zIndex: 1100,
  padding: "1rem",
};

const panelStyle: CSSProperties = {
  background: "#ffffff",
  borderRadius: 20,
  boxShadow: "0 20px 60px rgba(15, 23, 42, 0.2)",
  padding: "1.5rem",
  width: "100%",
  maxWidth: 480,
  display: "grid",
  gap: "0.75rem",
};

/** «пн 7.12» из ISO. День недели — от календарной даты, не от сегодня. */
export function formatShiftDay(iso: string): string {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!match) {
    return iso;
  }
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(year, month - 1, day);
  return `${WEEKDAYS[date.getDay()]} ${day}.${month}`;
}

type Props = {
  open: boolean;
  shift: PromiseNoRoom | null;
  onPlace: () => void;
  onCancel: () => void;
};

export const PromiseShiftDialog = ({ open, shift, onPlace, onCancel }: Props) => {
  if (!open || shift == null) {
    return null;
  }
  const offered = shift.earliest_date ? formatShiftDay(shift.earliest_date) : null;
  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Подтверждение даты"
      data-testid="promise-shift-dialog"
      style={backdropStyle}
      onClick={onCancel}
    >
      <div style={panelStyle} onClick={(event) => event.stopPropagation()}>
        <h2 style={{ margin: 0, fontSize: "1.25rem" }}>Подтверждение даты</h2>
        <p style={{ margin: 0 }}>
          {shift.blocker ?? CLOSED_DAY}
        </p>
        {offered ? <p style={{ margin: 0 }}>Предлагаем {offered}</p> : null}
        {shift.far_warning ? <p style={{ margin: 0 }}>завод сильно загружен</p> : null}
        <div style={{ display: "flex", gap: "0.5rem", justifyContent: "flex-end" }}>
          <Button type="button" variant="secondary" onClick={onCancel}>
            Отмена
          </Button>
          <Button type="button" onClick={onPlace} disabled={offered == null}>
            Поставить
          </Button>
        </div>
      </div>
    </div>
  );
};
