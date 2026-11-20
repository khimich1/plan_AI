import { cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { TransactionsImportDialog } from "@/features/gsm/components/TransactionsImportDialog";
import { ApiError } from "@/shared/lib/apiError";
import type { ImportPreviewReport, TransactionImportReport } from "@/features/gsm/types/gsm";

const mockPreview = vi.fn();
const mockCommit = vi.fn();

vi.mock("@/features/gsm/hooks/useGsmQueries", () => ({
  useGsmVehiclesQuery: () => ({
    isLoading: false,
    error: null,
    data: [
      {
        id: 7,
        name: "Палисад",
        plate_number: "А111АА76",
        tank_volume_liters: 70,
        norm_summer: 10,
        norm_winter: 11,
        primary_driver_id: null,
        is_active: true,
      },
    ],
  }),
  usePreviewGsmTransactionsMutation: () => ({
    mutateAsync: mockPreview,
    isPending: false,
    isError: false,
    error: null,
    reset: vi.fn(),
  }),
  useCommitGsmTransactionsMutation: () => ({
    mutateAsync: mockCommit,
    isPending: false,
    isError: false,
    error: null,
    reset: vi.fn(),
  }),
}));

const previewFile = (
  filename: string,
  cards: ImportPreviewReport["files"][number]["cards"] = [],
): ImportPreviewReport["files"][number] => ({
  filename,
  ok: true,
  error: null,
  rows_total: 1,
  sum_liters: 10,
  sum_amount: 100,
  footer_liters: 10,
  footer_amount: 100,
  warnings: [],
  cards,
});

const REPORT: TransactionImportReport = {
  rows_inserted: 12,
  rows_duplicate: 1,
  files: [
    {
      filename: "ok.xls",
      rows_total: 10,
      rows_inserted: 10,
      rows_duplicate: 0,
      sum_liters: 100,
      sum_amount: 5000,
      footer_liters: 100,
      footer_amount: 5000,
      warnings: [],
      unmatched_cards: [],
    },
    {
      filename: "bad.xls",
      rows_total: 5,
      rows_inserted: 2,
      rows_duplicate: 1,
      sum_liters: 40,
      sum_amount: 2000,
      footer_liters: 45,
      footer_amount: 2000,
      warnings: ["bad.xls: Кол-во 40.00 ≠ Итоги 45.00"],
      unmatched_cards: ["9999"],
    },
  ],
};

const ALL_DUPLICATE: TransactionImportReport = {
  rows_inserted: 0,
  rows_duplicate: 3,
  files: [
    {
      filename: "transactions_excel.xls",
      rows_total: 3,
      rows_inserted: 0,
      rows_duplicate: 3,
      sum_liters: 115,
      sum_amount: 9199.98,
      footer_liters: 115,
      footer_amount: 9199.98,
      warnings: [],
      unmatched_cards: [],
    },
  ],
};

const chooseFiles = (...files: File[]) => {
  const input = document.querySelector('input[type="file"]') as HTMLInputElement;
  fireEvent.change(input, { target: { files } });
};

describe("TransactionsImportDialog", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("imports multiple files and highlights mismatch rows", async () => {
    mockPreview.mockResolvedValue({
      files: [previewFile("ok.xls"), previewFile("bad.xls")],
    });
    mockCommit.mockResolvedValue(REPORT);
    const onImported = vi.fn();
    render(<TransactionsImportDialog open onClose={() => undefined} onImported={onImported} />);

    const fileA = new File(["a"], "ok.xls", { type: "application/vnd.ms-excel" });
    const fileB = new File(["b"], "bad.xls", { type: "application/vnd.ms-excel" });
    chooseFiles(fileA, fileB);

    expect(screen.getByText(/Выбрано:.*ok\.xls/)).toBeInTheDocument();
    fireEvent.click(screen.getByRole("button", { name: /Разобрать \(2\)/ }));

    await waitFor(() => {
      expect(mockPreview).toHaveBeenCalledWith([fileA, fileB]);
    });
    fireEvent.click(screen.getByRole("button", { name: "Записать" }));

    await waitFor(() => {
      expect(mockCommit).toHaveBeenCalledWith({ files: [fileA, fileB], bindings: {} });
    });
    expect(onImported).toHaveBeenCalledWith(REPORT);

    expect(await screen.findByText(/Расхождение итогов по 1 файлам/)).toBeInTheDocument();
    expect(screen.getByText(/Добавлено 12 операций/)).toBeInTheDocument();
    expect(screen.queryByText(/дубл|вставлен/i)).not.toBeInTheDocument();

    expect(screen.getByRole("columnheader", { name: "Прочитано" })).toBeInTheDocument();
    expect(screen.getByRole("columnheader", { name: "Добавлено" })).toBeInTheDocument();
    expect(screen.getByRole("columnheader", { name: "Уже были" })).toBeInTheDocument();

    const badRow = screen.getByText("bad.xls").closest("tr") as HTMLElement;
    expect(badRow).toHaveAttribute("data-mismatch", "true");
    expect(within(badRow).getByText(/Расхождение итогов/)).toBeInTheDocument();
    expect(within(badRow).getByText(/Неизвестные карты: 9999/)).toBeInTheDocument();
    expect(within(badRow).getByText("5")).toBeInTheDocument();
    expect(within(badRow).getByText("2")).toBeInTheDocument();
    expect(within(badRow).getByText("1")).toBeInTheDocument();

    const okRow = screen.getByText("ok.xls").closest("tr") as HTMLElement;
    expect(okRow).toHaveAttribute("data-mismatch", "false");
  });

  it("explains all-duplicate import without jargon", async () => {
    mockPreview.mockResolvedValue({ files: [previewFile("transactions_excel.xls")] });
    mockCommit.mockResolvedValue(ALL_DUPLICATE);
    render(<TransactionsImportDialog open onClose={() => undefined} />);

    chooseFiles(new File(["x"], "transactions_excel.xls", { type: "application/vnd.ms-excel" }));
    fireEvent.click(screen.getByRole("button", { name: /Разобрать \(1\)/ }));
    fireEvent.click(await screen.findByRole("button", { name: "Записать" }));

    expect(
      await screen.findByText(
        /Новых операций нет: все 3 уже есть в журнале\. Повторная загрузка того же файла ничего не меняет\./,
      ),
    ).toBeInTheDocument();
    expect(screen.queryByText(/дубл|вставлен/i)).not.toBeInTheDocument();

    const row = screen.getByText("transactions_excel.xls").closest("tr") as HTMLElement;
    const cells = within(row).getAllByRole("cell");
    expect(cells[1]).toHaveTextContent("3");
    expect(cells[2]).toHaveTextContent("0");
    expect(cells[3]).toHaveTextContent("3");
  });

  it("shows safe-reload hint before import", () => {
    render(<TransactionsImportDialog open onClose={() => undefined} />);
    expect(screen.getByText(/Повторная загрузка безопасна/i)).toBeInTheDocument();
  });

  it("shows human-readable API error on failed preview", async () => {
    mockPreview.mockRejectedValue(
      new ApiError("dup", 422, "card_number «7001» already exists", "gsm_card_duplicate"),
    );

    render(<TransactionsImportDialog open onClose={() => undefined} />);

    chooseFiles(new File(["x"], "tx.xls", { type: "application/vnd.ms-excel" }));
    fireEvent.click(screen.getByRole("button", { name: /Разобрать \(1\)/ }));

    expect(await screen.findByText(/Карта «7001» уже существует/)).toBeInTheDocument();
    expect(mockCommit).not.toHaveBeenCalled();
  });

  it("accepts an xlsx report", () => {
    render(<TransactionsImportDialog open onClose={() => undefined} />);
    const input = document.querySelector('input[type="file"]') as HTMLInputElement;
    expect(input.accept).toContain(".xlsx");

    chooseFiles(
      new File(["x"], "Report_гпн окт 0935.xlsx", {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      }),
    );

    expect(screen.getByText(/Report_гпн окт 0935\.xlsx/)).toBeInTheDocument();
    expect(screen.queryByText(/Нужны файлы Excel/)).not.toBeInTheDocument();
  });

  it("does not commit a new card until a choice is made, then sends null", async () => {
    const file = new File(["x"], "Report_гпн окт 0935.xlsx", {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    mockPreview.mockResolvedValue({
      files: [
        previewFile("Report_гпн окт 0935.xlsx", [
          {
            card_number: "7005830027170935",
            tx_count: 4,
            liters: 36.08,
            amount: 2485.19,
            known: false,
            vehicle_id: null,
            archived: false,
          },
        ]),
      ],
    });
    mockCommit.mockResolvedValue({ files: [], rows_inserted: 4, rows_duplicate: 0 });
    render(<TransactionsImportDialog open onClose={() => undefined} />);

    chooseFiles(file);
    fireEvent.click(screen.getByRole("button", { name: /Разобрать \(1\)/ }));

    const write = await screen.findByRole("button", { name: "Записать" });
    expect(write).toBeDisabled();
    fireEvent.click(write);
    expect(mockCommit).not.toHaveBeenCalled();

    fireEvent.change(screen.getByLabelText("Машина для карты 7005830027170935"), {
      target: { value: "none" },
    });
    expect(screen.getByRole("button", { name: "Записать" })).toBeEnabled();
    fireEvent.click(screen.getByRole("button", { name: "Записать" }));

    await waitFor(() => {
      expect(mockCommit).toHaveBeenCalledWith({
        files: [file],
        bindings: { "7005830027170935": null },
      });
    });
  });

  it("shows the current vehicle for a known card and no dropdown", async () => {
    mockPreview.mockResolvedValue({
      files: [
        previewFile("known.xls", [
          {
            card_number: "3005454269",
            tx_count: 2,
            liters: 30,
            amount: 2000,
            known: true,
            vehicle_id: 7,
            archived: false,
          },
        ]),
      ],
    });
    render(<TransactionsImportDialog open onClose={() => undefined} />);

    chooseFiles(new File(["x"], "known.xls", { type: "application/vnd.ms-excel" }));
    fireEvent.click(screen.getByRole("button", { name: /Разобрать \(1\)/ }));

    expect(await screen.findByText(/Палисад \(А111АА76\)/)).toBeInTheDocument();
    expect(screen.queryByLabelText("Машина для карты 3005454269")).not.toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Записать" })).toBeEnabled();
  });

  it("shows an error line for a file that failed to parse", async () => {
    mockPreview.mockResolvedValue({
      files: [
        {
          filename: "broken.xlsx",
          ok: false,
          error: "не найдена строка шапки «Номер карты»",
          rows_total: 0,
          sum_liters: 0,
          sum_amount: 0,
          footer_liters: null,
          footer_amount: null,
          warnings: [],
          cards: [],
        },
      ],
    });
    render(<TransactionsImportDialog open onClose={() => undefined} />);

    chooseFiles(new File(["x"], "broken.xlsx"));
    fireEvent.click(screen.getByRole("button", { name: /Разобрать \(1\)/ }));

    expect(
      await screen.findByText(/broken\.xlsx: не найдена строка шапки «Номер карты»/),
    ).toBeInTheDocument();
  });
});
