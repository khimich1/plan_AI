import type { KpCandidateItem } from "@/features/production/types/production";

const TRACK_LENGTH_M = 101;
const DAYS_RE = /(\d+)\s*(?:дн|день|дней|day|days)/i;
const WEEKS_RE = /(\d+)\s*(?:нед|недел|недели|week|weeks)/i;

export type ColumnDue = {
  iso: string | null;
  label: string;
  termsHint: string | null;
  overdue: boolean;
};

const pad = (value: number) => String(value).padStart(2, "0");

export const localIso = (day: Date): string =>
  `${day.getFullYear()}-${pad(day.getMonth() + 1)}-${pad(day.getDate())}`;

const formatRu = (iso: string): string => {
  const [year, month, day] = iso.split("-");
  return `${day}.${month}.${year}`;
};

const isRealDate = (year: number, month: number, day: number): boolean => {
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  const probe = new Date(year, month - 1, day);
  return (
    probe.getFullYear() === year &&
    probe.getMonth() === month - 1 &&
    probe.getDate() === day
  );
};

const toIso = (year: number, month: number, day: number): string | null => {
  if (!isRealDate(year, month, day)) return null;
  return `${year}-${pad(month)}-${pad(day)}`;
};

/** Тот же разбор, что `parse_execution_terms_to_datetime`: без фолбэка +14. */
export const parseExecutionTermsDate = (raw: string, today: Date): string | null => {
  const value = raw.trim();
  if (!value) return null;

  const dmy = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(value);
  if (dmy) return toIso(Number(dmy[3]), Number(dmy[2]), Number(dmy[1]));

  const ymd = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (ymd) return toIso(Number(ymd[1]), Number(ymd[2]), Number(ymd[3]));

  const days = DAYS_RE.exec(value);
  if (days) {
    const next = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    next.setDate(next.getDate() + Number(days[1]));
    return localIso(next);
  }

  const weeks = WEEKS_RE.exec(value);
  if (weeks) {
    const next = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    next.setDate(next.getDate() + Number(weeks[1]) * 7);
    return localIso(next);
  }

  return null;
};

const promisedIso = (kp: KpCandidateItem): string | null => {
  const raw = kp.promise?.promised_date?.trim() ?? "";
  const iso = raw.slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(iso) ? iso : null;
};

export const columnDue = (kp: KpCandidateItem, today: Date = new Date()): ColumnDue => {
  const promised = promisedIso(kp);
  const terms = (kp.execution_terms || "").trim();
  const termsDate = parseExecutionTermsDate(terms, today);
  const iso = promised ?? termsDate;
  return {
    iso,
    label: iso ? formatRu(iso) : "срок не задан",
    termsHint: promised && terms ? terms : null,
    overdue: iso !== null && iso < localIso(today),
  };
};

export const sortCandidatesByDue = (
  items: KpCandidateItem[],
  today: Date = new Date(),
): KpCandidateItem[] =>
  items
    .map((item, index) => ({ item, index, due: columnDue(item, today) }))
    .sort((left, right) => {
      if (left.due.iso === null && right.due.iso === null) return left.index - right.index;
      if (left.due.iso === null) return 1;
      if (right.due.iso === null) return -1;
      if (left.due.iso !== right.due.iso) return left.due.iso < right.due.iso ? -1 : 1;
      return left.index - right.index;
    })
    .map((row) => row.item);

export const poursWithLabel = (
  kp: KpCandidateItem,
  peers: KpCandidateItem[],
  today: Date = new Date(),
): string | null => {
  const due = columnDue(kp, today);
  if (!due.iso) return null;
  const others = peers
    .filter((peer) => peer.kp_id !== kp.kp_id && columnDue(peer, today).iso === due.iso)
    .map((peer) => peer.kp_id)
    .sort((left, right) => left - right);
  if (others.length === 0) return null;
  return `Заливается вместе с ${others.map((id) => `КП ${id}`).join(", ")}`;
};

/** ceil(метры плит «в производстве» / 101). Ноль метров — 0, без минимума 1. */
export const inProductionTracks = (kp: KpCandidateItem): number => {
  const meters = kp.plates.reduce((sum, plate) => sum + plate.length_m * plate.qty, 0);
  if (meters <= 0) return 0;
  return Math.ceil(meters / TRACK_LENGTH_M);
};
