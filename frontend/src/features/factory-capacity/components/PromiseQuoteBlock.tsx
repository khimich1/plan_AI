import type { CSSProperties } from "react";
import {
  formatQuoteDayMonth,
  type PromiseQuote,
} from "@/features/factory-capacity/api/promiseQuote";

type Props = {
  quote: PromiseQuote;
  /** День конца заливки текущего выбора. Без пропа — solo_date открытого КП. */
  clientDate?: string | null;
  /** Сумма выбора. Без пропа — дорожки открытого КП. */
  selectionTracks?: number;
  /** Кто вошёл в сумму, без разбивки по дням: «КП №10: 26 + КП №5: 15». */
  participants?: string;
};

const wrapStyle: CSSProperties = {
  display: "grid",
  gap: "0.5rem",
  padding: "0.85rem 1rem",
  border: "1px solid #e4e7ec",
  borderRadius: 12,
  background: "#fafafa",
};

const primaryStyle: CSSProperties = {
  fontSize: "1.05rem",
  fontWeight: 700,
  color: "#101828",
};

const secondaryStyle: CSSProperties = {
  display: "grid",
  gap: "0.2rem",
  fontSize: "0.85rem",
  color: "#475467",
};

function startLabel(quote: PromiseQuote): string {
  if (!quote.first_pour_date) {
    return "Начало: —";
  }
  const day = formatQuoteDayMonth(quote.first_pour_date);
  return `Начало: ${day} · остаток ${quote.first_pour_free ?? 0} дор.`;
}

export const PromiseQuoteBlock = ({
  quote,
  clientDate,
  selectionTracks,
  participants,
}: Props) => {
  const promised = formatQuoteDayMonth(clientDate === undefined ? quote.solo_date : clientDate);
  const solo = formatQuoteDayMonth(quote.solo_date);
  const soloWeekEnd = formatQuoteDayMonth(quote.solo_week_end_date);
  const tracks = selectionTracks ?? quote.tracks;
  const who = participants ? ` · ${participants}` : "";

  return (
    <aside data-testid="promise-quote-block" style={wrapStyle}>
      <div data-testid="promise-tracks-head" style={{ fontSize: "0.85rem", color: "#667085" }}>
        ~{tracks} дорожек{who}
      </div>
      <div style={primaryStyle}>Обещать к {promised}</div>
      <div>дата клиенту {promised}</div>
      <div style={secondaryStyle}>
        <div>{startLabel(quote)}</div>
        <div>Если только его: {solo}</div>
        <div>Соло + до конца недели: {soloWeekEnd}</div>
      </div>
    </aside>
  );
};
