import { useRef, useState, type CSSProperties, type DragEvent } from "react";
import { Alert } from "@/shared/ui/Alert";
import { Button } from "@/shared/ui/Button";
import { Modal } from "@/shared/ui/Modal";
import { formatGsmError } from "@/features/gsm/lib/gsmErrors";
import {
  amountMismatch,
  formatAmount,
  formatLiters,
  hasFileReconcileMismatch,
  litersMismatch,
  summarizeImportReport,
} from "@/features/gsm/lib/importReport";
import {
  useCommitGsmTransactionsMutation,
  useGsmVehiclesQuery,
  usePreviewGsmTransactionsMutation,
} from "@/features/gsm/hooks/useGsmQueries";
import type {
  FileImportReport,
  GsmCardBindings,
  GsmVehicle,
  ImportPreviewCard,
  ImportPreviewFile,
  ImportPreviewReport,
  TransactionImportReport,
} from "@/features/gsm/types/gsm";

type Props = {
  open: boolean;
  onClose: () => void;
  onImported?: (report: TransactionImportReport) => void;
};

const ACCEPT =
  ".xls,.xlsx,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

const thStyle: CSSProperties = { padding: "0.45rem", textAlign: "left", borderBottom: "1px solid #eaecf0" };
const tdStyle: CSSProperties = { padding: "0.45rem", borderBottom: "1px solid #f2f4f7", verticalAlign: "top" };
const tdNumStyle: CSSProperties = { ...tdStyle, textAlign: "right", fontVariantNumeric: "tabular-nums" };
const thNumStyle: CSSProperties = { ...thStyle, textAlign: "right" };

const mismatchCell: CSSProperties = {
  ...tdStyle,
  background: "#fef3f2",
  color: "#b42318",
  fontWeight: 600,
};

const selectStyle: CSSProperties = {
  width: "100%",
  maxWidth: 320,
  padding: "0.35rem 0.5rem",
  borderRadius: 8,
  border: "1px solid #d0d5dd",
  background: "#fff",
};

const isImportSpreadsheet = (file: File): boolean => {
  const name = file.name.toLowerCase();
  return name.endsWith(".xlsx") || name.endsWith(".xls");
};

const vehicleLabel = (vehicles: GsmVehicle[], vehicleId: number | null): string => {
  if (vehicleId == null) {
    return "Не привязана";
  }
  const found = vehicles.find((vehicle) => vehicle.id === vehicleId);
  if (!found) {
    return `Машина #${vehicleId}`;
  }
  return `${found.name} (${found.plate_number})`;
};

const unknownCardsOf = (preview: ImportPreviewReport | null): ImportPreviewCard[] => {
  if (!preview) {
    return [];
  }
  const seen = new Set<string>();
  const cards: ImportPreviewCard[] = [];
  for (const file of preview.files) {
    if (!file.ok) {
      continue;
    }
    for (const card of file.cards) {
      if (card.known || seen.has(card.card_number)) {
        continue;
      }
      seen.add(card.card_number);
      cards.push(card);
    }
  }
  return cards;
};

const choiceValue = (choices: GsmCardBindings, cardNumber: string): string => {
  if (!Object.prototype.hasOwnProperty.call(choices, cardNumber)) {
    return "";
  }
  const value = choices[cardNumber];
  return value == null ? "none" : String(value);
};

const FileReportRow = ({ file }: { file: FileImportReport }) => {
  const mismatch = hasFileReconcileMismatch(file);
  const litBad = litersMismatch(file);
  const amtBad = amountMismatch(file);
  return (
    <tr
      data-mismatch={mismatch ? "true" : "false"}
      style={mismatch ? { outline: "1px solid #fecdca", background: "#fffbfa" } : undefined}
    >
      <td style={tdStyle}>
        <div style={{ fontWeight: 600 }}>{file.filename}</div>
        {file.error && (
          <div style={{ color: "#b42318", fontSize: "0.85rem", marginTop: 4 }}>{file.error}</div>
        )}
        {mismatch && (
          <div style={{ color: "#b42318", fontSize: "0.85rem", marginTop: 4 }}>Расхождение итогов</div>
        )}
        {file.unmatched_cards.length > 0 && (
          <div style={{ color: "#b54708", fontSize: "0.85rem", marginTop: 4 }}>
            Неизвестные карты: {file.unmatched_cards.join(", ")}
          </div>
        )}
        {file.warnings.length > 0 && (
          <ul style={{ margin: "0.35rem 0 0", paddingLeft: "1.1rem", color: "#b54708", fontSize: "0.85rem" }}>
            {file.warnings.map((w) => (
              <li key={w}>{w}</li>
            ))}
          </ul>
        )}
      </td>
      <td style={tdNumStyle}>{file.rows_total}</td>
      <td style={tdNumStyle}>{file.rows_inserted}</td>
      <td style={tdNumStyle}>{file.rows_duplicate}</td>
      <td style={litBad ? mismatchCell : tdStyle}>
        {formatLiters(file.sum_liters)}
        {file.footer_liters != null && (
          <>
            <br />
            <span style={{ fontSize: "0.85rem", opacity: 0.9 }}>итог {formatLiters(file.footer_liters)}</span>
          </>
        )}
      </td>
      <td style={amtBad ? mismatchCell : tdStyle}>
        {formatAmount(file.sum_amount)}
        {file.footer_amount != null && (
          <>
            <br />
            <span style={{ fontSize: "0.85rem", opacity: 0.9 }}>итог {formatAmount(file.footer_amount)}</span>
          </>
        )}
      </td>
    </tr>
  );
};

const PreviewCards = ({
  file,
  vehicles,
  choices,
  onChoice,
}: {
  file: ImportPreviewFile;
  vehicles: GsmVehicle[];
  choices: GsmCardBindings;
  onChoice: (cardNumber: string, raw: string) => void;
}) => {
  if (!file.ok) {
    return (
      <div data-file-error="true" style={{ color: "#b42318", fontSize: "0.95rem" }}>
        {file.filename}: {file.error ?? "файл не разобран"}
      </div>
    );
  }
  return (
    <div style={{ display: "grid", gap: "0.45rem" }}>
      <div>
        <div style={{ fontWeight: 600 }}>{file.filename}</div>
        <div style={{ color: "#475467", fontSize: "0.9rem" }}>
          {file.rows_total} операций, {formatLiters(file.sum_liters)} л, {formatAmount(file.sum_amount)}
        </div>
        {file.warnings.length > 0 && (
          <ul style={{ margin: "0.35rem 0 0", paddingLeft: "1.1rem", color: "#b54708", fontSize: "0.85rem" }}>
            {file.warnings.map((warning) => (
              <li key={warning}>{warning}</li>
            ))}
          </ul>
        )}
      </div>
      {file.cards.map((card) => (
        <div
          key={`${file.filename}-${card.card_number}`}
          style={{ display: "grid", gap: "0.25rem", paddingLeft: "0.15rem" }}
        >
          <div style={{ fontSize: "0.95rem" }}>
            {card.card_number}
            {" — "}
            {formatLiters(card.liters)} л
            {card.archived ? " (архив)" : ""}
          </div>
          {card.known ? (
            <div style={{ color: "#475467", fontSize: "0.9rem" }}>
              {vehicleLabel(vehicles, card.vehicle_id)}
            </div>
          ) : (
            <select
              aria-label={`Машина для карты ${card.card_number}`}
              value={choiceValue(choices, card.card_number)}
              style={selectStyle}
              onChange={(event) => onChoice(card.card_number, event.target.value)}
            >
              <option value="">Выберите</option>
              <option value="none">Не привязывать</option>
              {vehicles.map((vehicle) => (
                <option key={vehicle.id} value={vehicle.id}>
                  {vehicle.name} ({vehicle.plate_number})
                </option>
              ))}
            </select>
          )}
        </div>
      ))}
    </div>
  );
};

export const TransactionsImportDialog = ({ open, onClose, onImported }: Props) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const vehiclesQuery = useGsmVehiclesQuery(true);
  const previewMutation = usePreviewGsmTransactionsMutation();
  const commitMutation = useCommitGsmTransactionsMutation();
  const [files, setFiles] = useState<File[]>([]);
  const [dragOver, setDragOver] = useState(false);
  const [localError, setLocalError] = useState<string | null>(null);
  const [preview, setPreview] = useState<ImportPreviewReport | null>(null);
  const [choices, setChoices] = useState<GsmCardBindings>({});
  const [report, setReport] = useState<TransactionImportReport | null>(null);

  const pending = previewMutation.isPending || commitMutation.isPending;
  const vehicles = vehiclesQuery.data ?? [];
  const unknownCards = unknownCardsOf(preview);
  const choicesReady = unknownCards.every((card) =>
    Object.prototype.hasOwnProperty.call(choices, card.card_number),
  );
  const canCommit = Boolean(preview) && files.length > 0 && !pending && choicesReady;

  const resetUi = () => {
    setFiles([]);
    setLocalError(null);
    setDragOver(false);
    setPreview(null);
    setChoices({});
    setReport(null);
    previewMutation.reset();
    commitMutation.reset();
    if (inputRef.current) {
      inputRef.current.value = "";
    }
  };

  const handleClose = () => {
    if (pending) {
      return;
    }
    resetUi();
    onClose();
  };

  const addFiles = (list: FileList | File[]) => {
    const next = Array.from(list).filter(isImportSpreadsheet);
    if (next.length === 0) {
      setLocalError("Нужны файлы Excel (.xls или .xlsx) — выгрузка по картам или отчёт ГПН.");
      return;
    }
    setLocalError(null);
    setReport(null);
    setPreview(null);
    setChoices({});
    setFiles((prev) => {
      const byName = new Map(prev.map((file) => [file.name, file]));
      for (const file of next) {
        byName.set(file.name, file);
      }
      return Array.from(byName.values());
    });
  };

  const onChoice = (cardNumber: string, raw: string) => {
    setChoices((prev) => {
      const next = { ...prev };
      if (raw === "") {
        delete next[cardNumber];
        return next;
      }
      next[cardNumber] = raw === "none" ? null : Number(raw);
      return next;
    });
  };

  const runPreview = async () => {
    if (files.length === 0 || pending) {
      setLocalError("Выберите хотя бы один файл .xls или .xlsx.");
      return;
    }
    setLocalError(null);
    try {
      const result = await previewMutation.mutateAsync(files);
      setChoices({});
      setPreview(result);
    } catch (err) {
      setPreview(null);
      setLocalError(formatGsmError(err));
    }
  };

  const runCommit = async () => {
    if (!canCommit || !preview) {
      return;
    }
    const bindings: GsmCardBindings = {};
    for (const card of unknownCards) {
      bindings[card.card_number] = choices[card.card_number];
    }
    setLocalError(null);
    try {
      const result = await commitMutation.mutateAsync({ files, bindings });
      setReport(result);
      onImported?.(result);
    } catch (err) {
      setLocalError(formatGsmError(err));
    }
  };

  const onDrop = (event: DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setDragOver(false);
    if (pending) {
      return;
    }
    if (event.dataTransfer.files?.length) {
      addFiles(event.dataTransfer.files);
    }
  };

  const summary = report ? summarizeImportReport(report) : null;
  const dropLabel = previewMutation.isPending
    ? "Разбираю…"
    : commitMutation.isPending
      ? "Записываю…"
      : "Перетащите .xls или .xlsx сюда";

  return (
    <Modal open={open} onClose={handleClose} title="Импорт транзакций" maxWidth={720}>
      <div style={{ display: "grid", gap: "1rem" }}>
        <p style={{ margin: 0, color: "#475467", fontSize: "0.95rem" }}>
          Загрузите один или несколько .xls или отчёт ГПН .xlsx. Сначала разбор без записи: для
          новой карты выберите машину или «Не привязывать». Повторная загрузка безопасна: уже
          существующие операции не задвоятся, известные карты не меняют машину.
        </p>

        <div
          role="button"
          tabIndex={0}
          aria-label="Выбрать или перетащить файлы Excel"
          onClick={() => inputRef.current?.click()}
          onKeyDown={(event) => {
            if (event.key === "Enter" || event.key === " ") {
              event.preventDefault();
              inputRef.current?.click();
            }
          }}
          onDragEnter={(event) => {
            event.preventDefault();
            setDragOver(true);
          }}
          onDragOver={(event) => {
            event.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={(event) => {
            event.preventDefault();
            setDragOver(false);
          }}
          onDrop={onDrop}
          style={{
            border: `2px dashed ${dragOver ? "#2b5cff" : "#d0d5dd"}`,
            borderRadius: 14,
            padding: "1.5rem 1.25rem",
            textAlign: "center",
            background: dragOver ? "#eef2ff" : "#f8faff",
            cursor: pending ? "wait" : "pointer",
            color: "#344054",
          }}
        >
          <div style={{ fontWeight: 600, marginBottom: "0.35rem" }}>{dropLabel}</div>
          <div style={{ fontSize: "0.9rem", color: "#667085" }}>
            или нажмите, чтобы выбрать несколько файлов
            {files.length > 0 && (
              <>
                <br />
                Выбрано: {files.map((file) => file.name).join(", ")}
              </>
            )}
          </div>
          <input
            ref={inputRef}
            type="file"
            accept={ACCEPT}
            multiple
            hidden
            disabled={pending}
            onChange={(event) => {
              if (event.target.files?.length) {
                addFiles(event.target.files);
              }
            }}
          />
        </div>

        {(localError || previewMutation.isError || commitMutation.isError) && (
          <Alert tone="error">
            {localError ??
              formatGsmError(previewMutation.error ?? commitMutation.error)}
          </Alert>
        )}

        {!report && preview && (
          <div style={{ display: "grid", gap: "0.85rem" }}>
            {preview.files.map((file) => (
              <PreviewCards
                key={file.filename}
                file={file}
                vehicles={vehicles}
                choices={choices}
                onChoice={onChoice}
              />
            ))}
            {unknownCards.length > 0 && !choicesReady && (
              <p style={{ margin: 0, color: "#475467", fontSize: "0.9rem" }}>
                Для каждой новой карты выберите машину или «Не привязывать».
              </p>
            )}
          </div>
        )}

        {report && summary && (
          <div style={{ display: "grid", gap: "0.65rem" }}>
            <Alert tone={summary.tone}>{summary.text}</Alert>
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "0.9rem" }}>
                <thead>
                  <tr>
                    <th style={thStyle}>Файл</th>
                    <th style={thNumStyle}>Прочитано</th>
                    <th style={thNumStyle}>Добавлено</th>
                    <th style={thNumStyle}>Уже были</th>
                    <th style={thStyle}>Литры / итог</th>
                    <th style={thStyle}>Сумма / итог</th>
                  </tr>
                </thead>
                <tbody>
                  {report.files.map((file) => (
                    <FileReportRow key={file.filename} file={file} />
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        <div style={{ display: "flex", justifyContent: "flex-end", gap: "0.5rem", flexWrap: "wrap" }}>
          <Button type="button" variant="ghost" onClick={handleClose} disabled={pending}>
            {report ? "Закрыть" : "Отмена"}
          </Button>
          {!report && !preview && (
            <Button type="button" onClick={() => void runPreview()} disabled={pending || files.length === 0}>
              {previewMutation.isPending ? "Разбираю…" : `Разобрать (${files.length})`}
            </Button>
          )}
          {!report && preview && (
            <Button type="button" onClick={() => void runCommit()} disabled={!canCommit}>
              {commitMutation.isPending ? "Записываю…" : "Записать"}
            </Button>
          )}
          {report && (
            <Button
              type="button"
              variant="secondary"
              onClick={() => {
                setReport(null);
                setPreview(null);
                setChoices({});
                setFiles([]);
                previewMutation.reset();
                commitMutation.reset();
                if (inputRef.current) {
                  inputRef.current.value = "";
                }
              }}
            >
              Загрузить ещё
            </Button>
          )}
        </div>
      </div>
    </Modal>
  );
};
