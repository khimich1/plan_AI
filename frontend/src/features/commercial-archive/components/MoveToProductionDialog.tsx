import { useEffect, useMemo, useRef, useState } from "react";
import { useQueryClient } from "@tanstack/react-query";
import { Button } from "@/shared/ui/Button";
import { FieldWrapper, Input } from "@/shared/ui/Field";
import { Alert } from "@/shared/ui/Alert";
import { Spinner } from "@/shared/ui/Spinner";
import {
  archiveKeys,
  useMoveToProductionMutation,
  useProductionCompanionsQuery,
  useProductionCompanyPreviewQuery,
} from "@/features/commercial-archive/hooks/useArchiveQueries";
import type { ProductionCompanion } from "@/features/commercial-archive/types/archive";
import { PromiseKnobSettings } from "@/features/factory-capacity/components/PromiseKnobSettings";
import { PromisePeriodCalendar } from "@/features/factory-capacity/components/PromisePeriodCalendar";
import { PromisePourDays } from "@/features/factory-capacity/components/PromisePourDays";
import { PromiseQuoteBlock } from "@/features/factory-capacity/components/PromiseQuoteBlock";
import { PromiseWeekOccupants } from "@/features/factory-capacity/components/PromiseWeekOccupants";
import { PromiseShiftDialog } from "@/features/commercial-archive/components/PromiseShiftDialog";
import {
  addDaysIso,
  formatQuoteDayMonth,
  holdCreatedByTitle,
  isoToDdMmYyyy,
  promiseHoldKeys,
  promiseQuoteKeys,
  readPromiseNoRoom,
  useCreatePromiseHoldMutation,
  usePromiseHoldQuery,
  usePromiseQuoteQuery,
  useReleasePromiseHoldMutation,
  type PromiseNoRoom,
} from "@/features/factory-capacity/api/promiseQuote";
import { ddMmYyyyToIso } from "@/features/factory-capacity/lib/dates";
import { isoWeekStart } from "@/features/factory-capacity/lib/isoWeek";
import { ApiError, getErrorMessage } from "@/shared/lib/apiError";
import {
  EXECUTION_TERMS_FIELD_HINT,
  EXECUTION_TERMS_PARSE_ERROR,
  EXECUTION_TERMS_PLACEHOLDER,
  tryNormalizeExecutionTerms,
} from "@/shared/lib/executionTerms";

type Props = {
  open: boolean;
  onClose: () => void;
  kpId: number;
  /** Уже сохранённый в карточке КП срок (обычно ДД.ММ.ГГГГ) — показываем как стартовое значение. */
  initialExecutionTerms?: string | null;
};

function firstOfMonth(iso: string): string {
  return `${iso.slice(0, 7)}-01`;
}

function maxMonthIso(left: string, right: string): string {
  return left >= right ? left : right;
}

function participantLine(
  kpId: number,
  openTracks: number,
  companions: ProductionCompanion[],
  foreignIds: number[],
): string {
  if (foreignIds.length === 0) {
    return `КП №${kpId}: ${openTracks}`;
  }
  const openRow =
    companions.find((row) => row.locked) ?? companions.find((row) => row.kp_id === kpId);
  const openId = openRow?.kp_id ?? kpId;
  const parts = [`КП №${openId}: ${openRow?.tracks ?? openTracks}`];
  for (const row of companions) {
    if (row.kp_id === openId || !foreignIds.includes(row.kp_id)) {
      continue;
    }
    parts.push(`КП №${row.kp_id}: ${row.tracks}`);
  }
  return parts.join(" + ");
}

export const MoveToProductionDialog = ({
  open,
  onClose,
  kpId,
  initialExecutionTerms,
}: Props) => {
  const [value, setValue] = useState("");
  const [selectedWeek, setSelectedWeek] = useState<string | null>(null);
  const [selectedDay, setSelectedDay] = useState<string | null>(null);
  const [calendarMonth, setCalendarMonth] = useState(() => firstOfMonth(new Date().toISOString().slice(0, 10)));
  const [shift, setShift] = useState<PromiseNoRoom | null>(null);
  const [selectedIds, setSelectedIds] = useState<number[]>([]);
  const [holdError, setHoldError] = useState<string | null>(null);
  const userEditedRef = useRef(false);
  const queryClient = useQueryClient();
  const mutation = useMoveToProductionMutation();
  const holdMutation = useCreatePromiseHoldMutation();
  const releaseMutation = useReleasePromiseHoldMutation();
  const quote = usePromiseQuoteQuery(open ? kpId : null);
  const holdQuery = usePromiseHoldQuery(open ? kpId : null);
  const companionsQuery = useProductionCompanionsQuery(open ? kpId : null);
  const activeHold = holdQuery.data ?? null;
  const companions = companionsQuery.data ?? [];
  const foreignIds = companions
    .filter((row) => !row.locked && selectedIds.includes(row.kp_id))
    .map((row) => row.kp_id);
  const preview = useProductionCompanyPreviewQuery(open ? kpId : null, foreignIds);
  const selectionPourIso =
    foreignIds.length > 0
      ? preview.isPending
        ? quote.data?.solo_date ?? null
        : preview.data?.solo_date ?? null
      : quote.data?.solo_date ?? null;
  const selectionPourDays =
    foreignIds.length > 0
      ? preview.isPending
        ? quote.data?.pour_days ?? []
        : preview.data?.pour_days ?? []
      : quote.data?.pour_days ?? [];
  const selectionTracks =
    foreignIds.length > 0 && preview.data ? preview.data.tracks : quote.data?.tracks;

  useEffect(() => {
    if (!open) {
      userEditedRef.current = false;
      setSelectedWeek(null);
      setSelectedDay(null);
      setShift(null);
      setSelectedIds([]);
      setHoldError(null);
      return;
    }
    mutation.reset();
    holdMutation.reset();
    userEditedRef.current = false;
    setValue("");
    setSelectedWeek(null);
    setSelectedDay(null);
    setSelectedIds([]);
    setHoldError(null);
  }, [open, kpId]); // eslint-disable-line react-hooks/exhaustive-deps -- только open/kpId: сброс при открытии/смене КП

  useEffect(() => {
    if (!open || userEditedRef.current) {
      return;
    }
    const fromHold = isoToDdMmYyyy(activeHold?.promised_date);
    if (fromHold) {
      setValue(fromHold);
      return;
    }

    const fromCard = (initialExecutionTerms ?? "").trim();
    if (fromCard) {
      setValue(fromCard);
      return;
    }

    if (foreignIds.length > 0 && preview.isPending) {
      return;
    }
    if (foreignIds.length === 0 && quote.isPending) {
      setValue("");
      return;
    }

    setValue(isoToDdMmYyyy(selectionPourIso) ?? "");
  }, [
    open,
    kpId,
    initialExecutionTerms,
    quote.isPending,
    selectionPourIso,
    foreignIds.length,
    preview.isPending,
    activeHold?.promised_date,
  ]);

  useEffect(() => {
    if (!(preview.error instanceof ApiError) || preview.error.status !== 400) {
      return;
    }
    void queryClient.invalidateQueries({ queryKey: archiveKeys.companions(kpId) });
  }, [preview.error, kpId, queryClient]);

  const normalizedTerms = useMemo(() => {
    const trimmed = value.trim();
    if (!trimmed) return null;
    return tryNormalizeExecutionTerms(trimmed);
  }, [value]);

  const targetIso = useMemo(
    () => (normalizedTerms ? ddMmYyyyToIso(normalizedTerms) : null),
    [normalizedTerms],
  );

  const defaultWeek = useMemo(() => {
    const promised = quote.data?.window?.promised_date;
    if (promised) return isoWeekStart(promised);
    return quote.data?.weeks[0]?.week_start ?? null;
  }, [quote.data?.window?.promised_date, quote.data?.weeks]);

  const activeWeekStart = selectedWeek ?? defaultWeek;
  const activeWeek = quote.data?.weeks.find((week) => week.week_start === activeWeekStart);
  const pourToSunday = quote.data?.solo_date
    ? addDaysIso(isoWeekStart(quote.data.solo_date), 6)
    : null;

  useEffect(() => {
    if (!open || !defaultWeek) {
      return;
    }
    setSelectedWeek((prev) => prev ?? defaultWeek);
  }, [open, defaultWeek]);

  const fieldMonth = targetIso ? firstOfMonth(targetIso) : null;

  const desiredMonth = useMemo(() => {
    const promised = quote.data?.window?.promised_date;
    const base = firstOfMonth(
      promised ?? defaultWeek ?? new Date().toISOString().slice(0, 10),
    );
    if (fieldMonth && fieldMonth > base) {
      return fieldMonth;
    }
    return base;
  }, [quote.data?.window?.promised_date, defaultWeek, fieldMonth]);

  useEffect(() => {
    if (!open) {
      return;
    }
    setCalendarMonth(desiredMonth);
  }, [open, desiredMonth]);

  const minMonth = useMemo(() => {
    const firstWeek = quote.data?.weeks[0]?.week_start;
    return firstWeek ? firstOfMonth(firstWeek) : firstOfMonth(new Date().toISOString().slice(0, 10));
  }, [quote.data?.weeks]);

  const maxMonth = useMemo(() => {
    const weeks = quote.data?.weeks ?? [];
    const lastWeek = weeks[weeks.length - 1]?.week_start;
    let end = minMonth;
    if (lastWeek) {
      const sunday = new Date(`${lastWeek}T12:00:00`);
      sunday.setDate(sunday.getDate() + 6);
      end = firstOfMonth(
        `${sunday.getFullYear()}-${String(sunday.getMonth() + 1).padStart(2, "0")}-01`,
      );
    }
    if (fieldMonth) {
      end = maxMonthIso(end, fieldMonth);
    }
    return end;
  }, [quote.data?.weeks, fieldMonth, minMonth]);

  const onSubmit = async (event: React.FormEvent) => {
    event.preventDefault();
    const trimmed = value.trim();
    if (!trimmed || tryNormalizeExecutionTerms(trimmed) === null) return;

    await sendMove(trimmed);
  };

  const sendMove = async (executionTerms: string) => {
    try {
      await mutation.mutateAsync({ kpId, executionTerms, kpIds: foreignIds });
      await queryClient.invalidateQueries({ queryKey: promiseQuoteKeys.all });
      await queryClient.invalidateQueries({ queryKey: promiseHoldKeys.all });
      setShift(null);
      onClose();
    } catch (error) {
      const room = readPromiseNoRoom(error);
      if (room) {
        setShift(room);
      }
    }
  };

  const placeShift = () => {
    const terms = isoToDdMmYyyy(shift?.earliest_date);
    if (!terms) {
      return;
    }
    void sendMove(terms);
  };

  const onHold = async () => {
    const terms = value.trim();
    if (activeHold || foreignIds.length > 0 || tryNormalizeExecutionTerms(terms) === null) {
      return;
    }
    setHoldError(null);
    try {
      await holdMutation.mutateAsync({ kpId, executionTerms: terms });
    } catch (error) {
      setHoldError(getErrorMessage(error));
    }
  };

  const onRelease = () => {
    void releaseMutation.mutate(kpId);
  };

  const cardTerms = (initialExecutionTerms ?? "").trim();
  const fieldOccupied = Boolean(activeHold) || cardTerms.length > 0 || userEditedRef.current;

  const localParseError =
    value.trim().length > 0 && tryNormalizeExecutionTerms(value.trim()) === null
      ? EXECUTION_TERMS_PARSE_ERROR
      : null;

  const handleModalClose = () => {
    if (shift) {
      setShift(null);
      return;
    }
    onClose();
  };

  useEffect(() => {
    if (!open) {
      return;
    }
    const onKey = (event: KeyboardEvent) => {
      if (event.key !== "Escape") {
        return;
      }
      if (shift) {
        setShift(null);
        return;
      }
      onClose();
    };
    window.addEventListener("keydown", onKey);
    const originalOverflow = document.body.style.overflow;
    document.body.style.overflow = "hidden";
    return () => {
      window.removeEventListener("keydown", onKey);
      document.body.style.overflow = originalOverflow;
    };
  }, [open, shift, onClose]);

  const stopStageClick = (event: React.MouseEvent) => {
    event.stopPropagation();
  };

  return (
    <>
      {open ? (
        <div
          className="move-prod-stage"
          role="dialog"
          aria-modal="true"
          aria-labelledby="move-prod-title"
          onClick={handleModalClose}
        >
          <aside className="move-prod-stage__capacity" onClick={stopStageClick}>
            <header className="move-prod-stage__capacity-head">
              <div className="move-prod-stage__capacity-title">Ёмкость завода</div>
            </header>
            <div className="move-prod-stage__capacity-body">
              {quote.isPending ? (
                <div style={{ display: "flex", gap: "0.5rem", alignItems: "center" }}>
                  <Spinner /> Считаю загрузку завода…
                </div>
              ) : null}
              {quote.isError ? <div>Календарь недоступен, пока нет котировки.</div> : null}
              {quote.data ? (
                <>
                  <PromisePeriodCalendar
                    month={calendarMonth}
                    minMonth={minMonth}
                    maxMonth={maxMonth}
                    onMonthChange={setCalendarMonth}
                    selectedWeekStart={activeWeekStart}
                    onSelectWeek={setSelectedWeek}
                    onSelectDay={setSelectedDay}
                    promisedDate={quote.data.window?.promised_date}
                    firstPourDate={quote.data.first_pour_date}
                    pourFrom={quote.data.first_pour_date}
                    pourToSunday={pourToSunday}
                    occupancy={quote.data.occupancy ?? {}}
                    knob={quote.data.knob}
                    holidays={quote.data.holidays ?? []}
                    extraWorkdays={quote.data.extra_workdays ?? []}
                    poolCells={quote.data.pool_cells ?? {}}
                    closedDates={quote.data.closed_days ?? []}
                  />
                  <PromiseWeekOccupants
                    kpId={kpId}
                    weekStart={activeWeekStart}
                    weekFree={activeWeek?.free}
                    weekCapacity={activeWeek?.capacity}
                    selectedDay={selectedDay}
                    occupancy={quote.data.occupancy ?? {}}
                    knob={quote.data.knob}
                    holidays={quote.data.holidays ?? []}
                    extraWorkdays={quote.data.extra_workdays ?? []}
                  />
                  <PromiseKnobSettings currentKnob={quote.data.knob} />
                </>
              ) : null}
            </div>
          </aside>
          <div className="move-prod-stage__main">
            <div className="move-prod-stage__card" onClick={stopStageClick}>
              <header className="move-prod-stage__card-header">
                <h2 id="move-prod-title" className="move-prod-stage__card-title">
                  {`В производство: КП №${kpId}`}
                </h2>
                <button
                  type="button"
                  onClick={handleModalClose}
                  aria-label="Закрыть"
                  className="move-prod-stage__close"
                >
                  ×
                </button>
              </header>
              <form onSubmit={onSubmit} style={{ display: "grid", gap: "1rem" }}>
          {quote.isPending && (
            <div style={{ display: "flex", gap: "0.5rem", alignItems: "center" }}>
              <Spinner /> Считаю срок по корзинам…
            </div>
          )}
          {quote.isError ? (
            <Alert tone="error">{getErrorMessage(quote.error)}</Alert>
          ) : null}
          {quote.data ? (
            <>
              <PromiseQuoteBlock
                quote={quote.data}
                clientDate={selectionPourIso}
                selectionTracks={selectionTracks}
                participants={participantLine(
                  kpId,
                  quote.data.tracks,
                  companions,
                  foreignIds,
                )}
              />
              <PromisePourDays days={selectionPourDays} soloDate={selectionPourIso} />
            </>
          ) : null}
          {activeHold ? (
            <div
              data-testid="promise-hold-locked"
              role="status"
              title={holdCreatedByTitle(activeHold.created_by)}
              style={{
                border: "1px solid #bfd4ff",
                background: "#eef4ff",
                color: "#1d4ed8",
                borderRadius: 14,
                padding: "0.9rem 1rem",
                fontSize: "0.9rem",
                fontWeight: 600,
              }}
            >
              Срок закреплён до сегодня
              {activeHold.created_by ? ` · ${activeHold.created_by}` : ""}
              <Button
                variant="ghost"
                type="button"
                onClick={onRelease}
                disabled={releaseMutation.isPending}
                style={{ marginLeft: "0.75rem" }}
              >
                Снять
              </Button>
            </div>
          ) : null}
          {companions.length > 0 ? (
            <div data-testid="production-companions" style={{ display: "grid", gap: "0.35rem" }}>
              {companions.map((row) => (
                <label
                  key={row.kp_id}
                  style={{ display: "flex", gap: "0.5rem", alignItems: "center" }}
                >
                  <input
                    type="checkbox"
                    checked={row.locked || selectedIds.includes(row.kp_id)}
                    disabled={row.locked}
                    aria-label={`КП №${row.kp_id}`}
                    onChange={() => {
                      if (row.locked) {
                        return;
                      }
                      setSelectedIds((current) =>
                        current.includes(row.kp_id)
                          ? current.filter((id) => id !== row.kp_id)
                          : [...current, row.kp_id],
                      );
                    }}
                  />
                  <span>
                    КП №{row.kp_id}
                    {row.customer_name ? ` · ${row.customer_name}` : ""}
                    {row.order_number_1c ? ` · ${row.order_number_1c}` : ""}
                    {` · ${row.tracks} дор.`}
                  </span>
                </label>
              ))}
            </div>
          ) : null}
          <FieldWrapper label="Срок выполнения" hint={EXECUTION_TERMS_FIELD_HINT}>
            <Input
              type="text"
              value={value}
              onChange={(event) => {
                userEditedRef.current = true;
                setValue(event.target.value);
              }}
              placeholder={EXECUTION_TERMS_PLACEHOLDER}
              autoFocus
            />
          </FieldWrapper>
          {foreignIds.length > 0 && fieldOccupied ? (
            <div data-testid="joint-pour-day">
              Совместная заливка: {formatQuoteDayMonth(preview.data?.solo_date)}
            </div>
          ) : null}
          {localParseError && <Alert tone="error">{localParseError}</Alert>}
          {mutation.isError && !readPromiseNoRoom(mutation.error) && (
            <Alert tone="error">{getErrorMessage(mutation.error)}</Alert>
          )}
          {holdError && <Alert tone="error">{holdError}</Alert>}
          {holdMutation.isError && !holdError && (
            <Alert tone="error">{getErrorMessage(holdMutation.error)}</Alert>
          )}

          <div style={{ display: "flex", justifyContent: "flex-end", gap: "0.5rem", flexWrap: "wrap" }}>
            <Button
              variant="ghost"
              type="button"
              onClick={() => {
                void onHold();
              }}
              disabled={
                holdMutation.isPending ||
                mutation.isPending ||
                Boolean(activeHold) ||
                foreignIds.length > 0 ||
                tryNormalizeExecutionTerms(value.trim()) === null
              }
            >
              {holdMutation.isPending ? "Закрепляю…" : "Закрепить срок"}
            </Button>
            <Button variant="ghost" type="button" onClick={handleModalClose} disabled={mutation.isPending}>
              Отмена
            </Button>
            <Button
              type="submit"
              disabled={
                mutation.isPending ||
                !value.trim() ||
                tryNormalizeExecutionTerms(value.trim()) === null
              }
            >
              {mutation.isPending ? "Перевод..." : "Перевести в производство"}
            </Button>
          </div>
        </form>
            </div>
          </div>
        </div>
      ) : null}
      <PromiseShiftDialog
        open={shift != null}
        shift={shift}
        onPlace={placeShift}
        onCancel={() => setShift(null)}
      />
    </>
  );
};
