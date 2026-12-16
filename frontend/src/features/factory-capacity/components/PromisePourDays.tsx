import type { CSSProperties } from "react";
import {
  formatQuoteDayMonth,
  type PourDay,
} from "@/features/factory-capacity/api/promiseQuote";

type Props = {
  days: PourDay[];
  soloDate?: string | null;
};

const wrapStyle: CSSProperties = {
  display: "grid",
  gap: "0.5rem",
  padding: "0.75rem 1rem",
  border: "1px solid #e4e7ec",
  borderRadius: 12,
  background: "#fafafa",
};

const cellsStyle: CSSProperties = {
  display: "flex",
  flexWrap: "wrap",
  gap: "0.35rem",
};

const cellStyle: CSSProperties = {
  minWidth: "2.75rem",
  textAlign: "center",
  border: "1px solid #e4e7ec",
  borderRadius: 8,
  padding: "0.35rem 0.45rem",
  background: "#fff",
};

function rangeLabel(first: string, last: string): string {
  const from = formatQuoteDayMonth(first);
  const to = formatQuoteDayMonth(last);
  return from === to ? from : `${from} \u2013 ${to}`;
}

export const PromisePourDays = ({ days, soloDate }: Props) => {
  if (!soloDate) {
    return (
      <aside data-testid="promise-pour-days" role="status" style={wrapStyle}>
        не помещается
      </aside>
    );
  }

  const visible = days.filter((day) => day.tracks >= 1);
  if (visible.length === 0) {
    return null;
  }

  return (
    <aside data-testid="promise-pour-days" style={wrapStyle}>
      <div style={{ fontSize: "0.8rem", color: "#667085" }}>
        {rangeLabel(visible[0].date, visible[visible.length - 1].date)} · условная заливка
      </div>
      <div role="list" style={cellsStyle}>
        {visible.map((day) => (
          <div
            key={day.date}
            role="listitem"
            data-testid={`promise-pour-day-${day.date}`}
            style={cellStyle}
          >
            <div style={{ fontSize: "0.75rem", color: "#667085" }}>
              {formatQuoteDayMonth(day.date)}
            </div>
            <div style={{ fontWeight: 700, color: "#101828" }}>{day.tracks}</div>
          </div>
        ))}
      </div>
    </aside>
  );
};
