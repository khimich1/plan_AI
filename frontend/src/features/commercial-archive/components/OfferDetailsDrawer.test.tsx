import { cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { OfferDetailsDrawer } from "@/features/commercial-archive/components/OfferDetailsDrawer";
import type { ArchiveOfferDetails, KpReadinessSummary } from "@/features/commercial-archive/types/archive";

const { mockLogisticsMutateAsync, mockUpdateDiscount, mockUpdateLineDiscount } = vi.hoisted(() => ({
  mockLogisticsMutateAsync: vi.fn(),
  mockUpdateDiscount: vi.fn().mockResolvedValue(undefined),
  mockUpdateLineDiscount: vi.fn().mockResolvedValue(undefined),
}));

const mockUseArchiveOfferQuery = vi.fn();
const mockSpecificationQuery = vi.fn(() => ({
  data: undefined,
  isPending: false,
  isError: false,
  error: null,
}));
const mockSaveSpecification = vi.fn();
const mockDownloadSpecification = vi.fn();
const mockExportInvoice = vi.fn();
const mockExportCorrection = vi.fn();
const mockSetPayment = vi.fn();
const mockUsePromiseHoldQuery = vi.fn(() => ({ data: null, isPending: false, isError: false }));
const mockResume = vi.fn();
const mockNavigate = vi.fn();
const mockDispatch = vi.fn();
const { mockEnsureDirectoryContract, mockUseDirectoryQuery, mockSaveDirectoryBlank, mockParseContractCardFile } =
  vi.hoisted(() => ({
    mockEnsureDirectoryContract: vi.fn().mockResolvedValue({ id: 1, number: "0001/11/26" }),
    mockUseDirectoryQuery: vi.fn(() => ({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    })),
    mockSaveDirectoryBlank: vi.fn(),
    mockParseContractCardFile: vi.fn(),
  }));

const { mockBindMutateAsync, mockBindMutation, mockCreateMutateAsync, mockCreateMutation } = vi.hoisted(() => {
  const mockBindMutateAsync = vi.fn();
  const mockBindMutation = vi.fn(() => ({
    mutateAsync: mockBindMutateAsync,
    isPending: false,
    isError: false,
    error: null,
  }));
  const mockCreateMutateAsync = vi.fn();
  const mockCreateMutation = vi.fn(() => ({
    mutateAsync: mockCreateMutateAsync,
    isPending: false,
    isError: false,
    error: null,
  }));
  return { mockBindMutateAsync, mockBindMutation, mockCreateMutateAsync, mockCreateMutation };
});

vi.mock("react-router", async () => {
  const actual = await vi.importActual<typeof import("react-router")>("react-router");
  return {
    ...actual,
    useNavigate: () => mockNavigate,
  };
});

vi.mock("@/features/commercial-offer/store/wizardDraftStore", () => ({
  useWizardDraftStore: () => ({
    state: { draftId: null },
    dispatch: mockDispatch,
  }),
}));

vi.mock("@/features/commercial-archive/hooks/useArchiveQueries", () => ({
  useArchiveOfferQuery: (...args: unknown[]) => mockUseArchiveOfferQuery(...args),
  useArchiveDocumentMutation: () => ({ mutate: vi.fn(), isPending: false, isError: false, error: null }),
  useUpdateDiscountMutation: () => ({
    mutateAsync: mockUpdateDiscount,
    isPending: false,
    isError: false,
    error: null,
  }),
  useUpdateLineDiscountMutation: () => ({
    mutateAsync: mockUpdateLineDiscount,
    isPending: false,
    isError: false,
    error: null,
  }),
  useUpdateLogisticsCostMutation: () => ({
    mutateAsync: mockLogisticsMutateAsync,
    isPending: false,
    isError: false,
    error: null,
  }),
  useBindCounterpartyMutation: () => mockBindMutation(),
  useCreateAndBindCounterpartyMutation: () => mockCreateMutation(),
  useEnsureDirectoryContractMutation: () => ({
    mutateAsync: mockEnsureDirectoryContract,
    isPending: false,
    isError: false,
    error: null,
  }),
  useDirectoryQuery: (...args: unknown[]) => mockUseDirectoryQuery(...args),
  usePatchContractCardMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  usePatchSupplyContractMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  useSaveContractRequisitesMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  useSaveDirectoryBlankMutation: () => ({ mutateAsync: mockSaveDirectoryBlank, isPending: false }),
  useDeleteContractCardMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  useParseContractCardMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  useParseContractCardFileMutation: () => ({ mutateAsync: mockParseContractCardFile, isPending: false }),
  useDownloadContractDocumentMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  useDownloadContractEdoAgreementMutation: () => ({ mutateAsync: vi.fn(), isPending: false }),
  useExportInvoiceMutation: () => ({
    mutateAsync: mockExportInvoice,
    isPending: false,
    isError: false,
    error: null,
  }),
  useExportInvoiceCorrectionMutation: () => ({
    mutateAsync: mockExportCorrection,
    isPending: false,
    isError: false,
    error: null,
  }),
  useSetArchivePaymentMutation: () => ({
    mutateAsync: mockSetPayment,
    isPending: false,
    isError: false,
    error: null,
  }),
  useSpecificationQuery: (...args: unknown[]) => mockSpecificationQuery(...args),
  useSaveSpecificationMutation: () => ({
    mutateAsync: mockSaveSpecification,
    isPending: false,
    isError: false,
    error: null,
  }),
  useDownloadSpecificationMutation: () => ({
    mutateAsync: mockDownloadSpecification,
    isPending: false,
    isError: false,
    error: null,
  }),
}));

const { renderedAutocompleteProps, mockPickedCounterparty } = vi.hoisted(() => ({
  renderedAutocompleteProps: [] as Array<{ searchSource?: string }>,
  mockPickedCounterparty: {
    current: {
      id: 7,
      name: "ООО Ромашка",
      code_1c: "00-00000007",
      inn: "7701234567",
      kpp: "770101001",
    },
  },
}));

vi.mock("@/features/commercial-offer/components/CounterpartyAutocomplete", () => ({
  formatCounterpartyRequisites: (item: { inn?: string | null; kpp?: string | null }) =>
    `ИНН ${item.inn ?? "—"} · КПП ${item.kpp ?? "—"}`,
  CounterpartyAutocomplete: ({
    onSelect,
    searchSource,
  }: {
    searchSource?: string;
    onSelect: (item: {
      id: number;
      name: string;
      code_1c: string;
      inn: string | null;
      kpp: string | null;
    } | null) => void;
  }) => {
    renderedAutocompleteProps.push({ searchSource });
    return (
    <button
      type="button"
      data-testid="pick-counterparty"
      onClick={() => onSelect(mockPickedCounterparty.current)}
    >
      выбрать из теста
    </button>
  );
  },
}));

vi.mock("@/features/factory-capacity/api/promiseQuote", async () => {
  const actual = await vi.importActual<typeof import("@/features/factory-capacity/api/promiseQuote")>(
    "@/features/factory-capacity/api/promiseQuote",
  );
  return {
    ...actual,
    usePromiseHoldQuery: (...args: unknown[]) => mockUsePromiseHoldQuery(...args),
  };
});

vi.mock("@/features/commercial-archive/api/archiveApi", () => ({
  archiveApi: {
    resume: (...args: unknown[]) => mockResume(...args),
    buildDocumentUrl: (kpId: number, kind: string) =>
      `/api/v1/commercial/archive/${kpId}/files/${kind}`,
  },
}));

const mockDownloadFile = vi.fn();
vi.mock("@/shared/lib/downloadFile", () => ({
  downloadFile: (...args: unknown[]) => mockDownloadFile(...args),
}));

const mockUseDeliveryScheduleQuery = vi.fn(() => ({
  data: null,
  isPending: false,
  isError: false,
  error: null,
}));

vi.mock("@/features/delivery-schedule/hooks/useDeliveryScheduleQueries", () => ({
  useDeliveryScheduleQuery: (...args: unknown[]) => mockUseDeliveryScheduleQuery(...args),
  usePutDeliveryScheduleMutation: () => ({
    mutateAsync: vi.fn(),
    isPending: false,
    isError: false,
    error: null,
    reset: vi.fn(),
  }),
}));

vi.mock("@/features/delivery-schedule/components/DeliveryScheduleDialog", () => ({
  DeliveryScheduleDialog: ({
    open,
    plates,
  }: {
    open: boolean;
    plates: Array<{ id: number; plate_name: string; qty: number }>;
  }) =>
    open ? (
      <div data-testid="delivery-schedule-dialog">
        {plates.length === 0
          ? "Нет позиций КП с id."
          : plates.map((plate) => `${plate.id}:${plate.plate_name}:${plate.qty}`).join("|")}
      </div>
    ) : null,
}));

vi.mock("@/features/commercial-archive/components/KpReadinessBlock", () => ({
  KpReadinessBlock: () => <div data-testid="kp-readiness-block">KpReadinessBlock</div>,
}));

vi.mock("@/features/commercial-archive/components/DeleteConfirmDialog", () => ({
  DeleteConfirmDialog: () => null,
}));

vi.mock("@/features/commercial-archive/components/MoveToProductionDialog", () => ({
  MoveToProductionDialog: () => null,
}));

function makeReadiness(): KpReadinessSummary {
  return {
    completion_percentage: 72,
    sgp_progress: { n: 14, m: 20 },
    issuable_qty: 14,
    in_production_qty: 6,
    summary_text: "14 из 20 шт на складе, 6 в производстве. Можно выдать 14 шт.",
    client_copy_text: "Здравствуйте! По вашему заказу №42: 14 из 20 шт уже на складе.",
    steps: [
      { id: "kp", label: "КП", state: "done" },
      { id: "production", label: "Производство", state: "active", hint: "72%" },
      { id: "sgp", label: "СГП", state: "active", hint: "14/20" },
      { id: "release", label: "Выдача", state: "disabled" },
      { id: "closed", label: "Закрыто", state: "disabled" },
    ],
    release_note: "Выдача с СГП — в следующем обновлении",
  };
}

function makeOffer(
  status: string,
  readiness: KpReadinessSummary | null = null,
  overrides: Partial<ArchiveOfferDetails> = {},
): ArchiveOfferDetails {
  return {
    kp_id: 42,
    creation_date: "01.03.2026",
    customer_name: "ООО Тест",
    manager_name: "Иван Иванов",
    status,
    counterparty_id: 15,
    execution_terms: null,
    delivery_conditions: null,
    payment_conditions: null,
    finance: {
      subtotal: 1000,
      vat_amount: 220,
      total_amount: 1220,
      discount_percent: 5,
    },
    logistics_cost: 0,
    total_cargo_weight_kg: 0,
    delivery_service_total_rub: 0,
    plates: [],
    completion_percentage: null,
    readiness,
    ...overrides,
  };
}

function makePileOffer(status = "в архиве"): ArchiveOfferDetails {
  return makeOffer(status, null, {
    product_type: "piles",
    piles: [
      {
        position_number: 1,
        mark: "С80.30-8",
        concrete_grade: "B25",
        qty: 10,
        unit_price: 5000,
        discounted_price: 4750,
      },
    ],
  });
}

function makeCompositePileOffer(status = "в архиве"): ArchiveOfferDetails {
  return makeOffer(status, null, {
    product_type: "composite_piles",
    composite_piles: [
      {
        position_number: 1,
        mark: "С60.30-ВС.1",
        concrete_grade: "B25",
        qty: 5,
        unit_price: 13000,
        discounted_price: 12350,
      },
    ],
  });
}

function makeResumeDraft(draftId = "draft-resume-42") {
  return {
    draft_id: draftId,
    order: {},
    optimization: { total_plates: 0, total_cost: 0 },
    order_data: [],
    metadata: {
      client_name: "ООО Тест",
      discount_percent: 5,
      manager_id: 1,
      conditions_mode: "standard" as const,
      delivery_conditions: "",
      payment_conditions: "",
      execution_terms: "",
      logistics_cost: 0,
      product_type: "plates" as const,
      resume_kp_id: 42,
    },
    wizard_state: { current_step: "result" },
    files: [],
    saved_offer: { kp_id: 42, status: "в архиве", execution_terms: "" },
    totals: {},
    offer_identity: { title: "КП", subtitle: "" },
  };
}

describe("OfferDetailsDrawer readiness visibility", () => {
  beforeEach(() => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: undefined,
      isPending: false,
      isError: false,
      error: null,
    });
  });

  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it.each(["в архиве", "выполнено"])("does not render KpReadinessBlock when status is %s", (status) => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer(status, makeReadiness()),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByTestId("kp-readiness-block")).not.toBeInTheDocument();
  });

  it("renders KpReadinessBlock when status is в работе and readiness is present", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в работе", makeReadiness()),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByTestId("kp-readiness-block")).toBeInTheDocument();
  });

  it("shows the last mark replacement and hides the block when history is empty", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        mark_changes: [
          {
            mark_old: "Плиты ПБ 22,80-12-8п",
            mark_new: "Плиты ПБ 22,8-12-8п",
            changed_at: "2026-11-12T10:00:00",
            changed_by: "иванова",
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByTestId("mark-changes")).toHaveTextContent(
      "марка Плиты ПБ 22,80-12-8п заменена на Плиты ПБ 22,8-12-8п, 2026-11-12T10:00:00, иванова",
    );

    cleanup();
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    expect(screen.queryByTestId("mark-changes")).not.toBeInTheDocument();
  });

  it("shows editable delivery schedule button for в работе", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в работе", makeReadiness()),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    expect(screen.getByRole("button", { name: "График поставки" })).toBeEnabled();
    expect(screen.getByRole("button", { name: "График поставки" })).toHaveAttribute(
      "title",
      "Редактирование графика поставки",
    );
  });

  it("shows read-only delivery schedule button for На СГП and выполнено", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("На СГП", makeReadiness()),
      isPending: false,
      isError: false,
      error: null,
    });
    const { rerender } = render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    expect(screen.getByRole("button", { name: "График поставки" })).toBeEnabled();
    expect(screen.getByRole("button", { name: "График поставки" })).toHaveAttribute(
      "title",
      "Редактирование графика поставки",
    );

    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("выполнено", makeReadiness()),
      isPending: false,
      isError: false,
      error: null,
    });
    rerender(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    expect(screen.getByRole("button", { name: "График поставки" })).toBeEnabled();
    expect(screen.getByRole("button", { name: "График поставки" })).toHaveAttribute(
      "title",
      "Просмотр графика поставки",
    );
  });

  it("hides delivery schedule button when status is в архиве", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", makeReadiness()),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    expect(screen.queryByRole("button", { name: "График поставки" })).not.toBeInTheDocument();
  });

  it("hides delivery schedule and readiness when status is на согласовании", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", makeReadiness()),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    expect(screen.queryByRole("button", { name: "График поставки" })).not.toBeInTheDocument();
    expect(screen.queryByTestId("kp-readiness-block")).not.toBeInTheDocument();
  });
});

describe("OfferDetailsDrawer pile offers", () => {
  beforeEach(() => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: undefined,
      isPending: false,
      isError: false,
      error: null,
    });
  });

  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("does not render KpReadinessBlock for pile offers in production", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makePileOffer("в работе"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByTestId("kp-readiness-block")).not.toBeInTheDocument();
  });

  it("renders pile table columns and row data", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makePileOffer(),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("Марка")).toBeInTheDocument();
    expect(screen.getByText("Класс")).toBeInTheDocument();
    expect(screen.getByText("С80.30-8")).toBeInTheDocument();
    expect(screen.getByText("B25")).toBeInTheDocument();
  });

  it("renders composite pile section rows and hides readiness", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeCompositePileOffer("в работе"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByTestId("kp-readiness-block")).not.toBeInTheDocument();
    expect(screen.getByText("Марка")).toBeInTheDocument();
    expect(screen.getByText("С60.30-ВС.1")).toBeInTheDocument();
    expect(screen.getByText("B25")).toBeInTheDocument();
  });

  it("hides schema button for pile offers", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makePileOffer(),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByRole("button", { name: /Схема/i })).not.toBeInTheDocument();
  });

  it("keeps production disabled for pile offers even after payment", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makePileOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    const { unmount } = render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    expect(screen.queryByRole("button", { name: /В производство/i })).not.toBeInTheDocument();
    unmount();

    mockUseArchiveOfferQuery.mockReturnValue({
      data: {
        ...makePileOffer("на согласовании"),
        paid_at: "2026-09-28T10:00:00",
        order_number_1c: "ЯР-1",
      },
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    const moveButton = screen.getByRole("button", { name: /В производство/i });
    expect(moveButton).toBeDisabled();
    expect(moveButton).toHaveAttribute("title", "скоро");
  });
});

describe("OfferDetailsDrawer archive constructor CTAs", () => {
  beforeEach(() => {
    mockResume.mockReset();
    mockNavigate.mockReset();
    mockDispatch.mockReset();
    mockResume.mockResolvedValue(makeResumeDraft());
    mockUseArchiveOfferQuery.mockReturnValue({
      data: undefined,
      isPending: false,
      isError: false,
      error: null,
    });
  });

  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("renders dual constructor CTAs when status is на согласовании", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByRole("button", { name: "(+ Добавить)" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Редактировать" })).toBeInTheDocument();
    expect(screen.queryByPlaceholderText("Например, 5")).not.toBeInTheDocument();
  });

  it("renders constructor CTAs for a KP waiting on a price", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("ждёт цену"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText(/⏳/)).toBeInTheDocument();
    expect(screen.getByText(/ждёт цену/)).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "(+ Добавить)" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Редактировать" })).toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /В производство/i })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "График поставки" })).not.toBeInTheDocument();
  });

  it("renders dual constructor CTAs when status is в архиве", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByRole("button", { name: "(+ Добавить)" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Редактировать" })).toBeInTheDocument();
  });

  it.each(["в работе", "выполнено", "На СГП", "отклонено", "в ожидании"])(
    "does not render constructor CTAs when status is %s",
    (status) => {
      mockUseArchiveOfferQuery.mockReturnValue({
        data: makeOffer(status),
        isPending: false,
        isError: false,
        error: null,
      });

      render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

      expect(screen.queryByRole("button", { name: "(+ Добавить)" })).not.toBeInTheDocument();
      expect(screen.queryByRole("button", { name: "Редактировать" })).not.toBeInTheDocument();
      expect(
        screen.queryByRole("button", { name: "Добавить другое наименование" }),
      ).not.toBeInTheDocument();
    },
  );

  it("(+ Добавить) resumes draft, hydrates, starts append cycle, and navigates", async () => {
    const onClose = vi.fn();
    const draft = makeResumeDraft("draft-resume-42");
    mockResume.mockResolvedValue(draft);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={onClose} />);

    fireEvent.click(screen.getByRole("button", { name: "(+ Добавить)" }));

    await waitFor(() => {
      expect(mockResume).toHaveBeenCalledWith(42);
    });

    await waitFor(() => {
      expect(mockDispatch).toHaveBeenCalledWith({ type: "hydrate-draft", payload: draft });
      expect(mockDispatch).toHaveBeenCalledWith({ type: "start-append-cycle" });
      expect(mockNavigate).toHaveBeenCalledWith("/new?draft=draft-resume-42");
      expect(onClose).toHaveBeenCalled();
    });

    expect(mockDispatch).not.toHaveBeenCalledWith({ type: "set-step", step: "result" });
    expect(mockDispatch).not.toHaveBeenCalledWith({ type: "set-save-result", payload: null });

    const hydrateIndex = mockDispatch.mock.calls.findIndex(
      (call) => call[0]?.type === "hydrate-draft",
    );
    const appendIndex = mockDispatch.mock.calls.findIndex(
      (call) => call[0]?.type === "start-append-cycle",
    );
    expect(hydrateIndex).toBeGreaterThanOrEqual(0);
    expect(appendIndex).toBeGreaterThan(hydrateIndex);
  });

  it("Редактировать resumes draft, hydrates to result, without append cycle", async () => {
    const onClose = vi.fn();
    const draft = makeResumeDraft("draft-edit-42");
    mockResume.mockResolvedValue(draft);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={onClose} />);

    fireEvent.click(screen.getByRole("button", { name: "Редактировать" }));

    await waitFor(() => {
      expect(mockResume).toHaveBeenCalledWith(42);
    });

    await waitFor(() => {
      expect(mockDispatch).toHaveBeenCalledWith({ type: "hydrate-draft", payload: draft });
      expect(mockDispatch).toHaveBeenCalledWith({ type: "set-step", step: "result" });
      expect(mockNavigate).toHaveBeenCalledWith("/new?draft=draft-edit-42");
      expect(onClose).toHaveBeenCalled();
    });

    expect(mockDispatch).not.toHaveBeenCalledWith({ type: "start-append-cycle" });

    const hydrateIndex = mockDispatch.mock.calls.findIndex(
      (call) => call[0]?.type === "hydrate-draft",
    );
    const setStepIndex = mockDispatch.mock.calls.findIndex(
      (call) => call[0]?.type === "set-step" && call[0]?.step === "result",
    );
    expect(hydrateIndex).toBeGreaterThanOrEqual(0);
    expect(setStepIndex).toBeGreaterThan(hydrateIndex);
  });

  it("Редактировать сбрасывает lastSaveResult до hydrate-draft и set-step result", async () => {
    const draft = makeResumeDraft("draft-edit-save-flag");
    mockResume.mockResolvedValue(draft);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "Редактировать" }));

    await waitFor(() => {
      expect(mockDispatch).toHaveBeenCalledWith({ type: "set-save-result", payload: null });
      expect(mockDispatch).toHaveBeenCalledWith({ type: "hydrate-draft", payload: draft });
      expect(mockDispatch).toHaveBeenCalledWith({ type: "set-step", step: "result" });
    });

    const resetIndex = mockDispatch.mock.calls.findIndex(
      (call) => call[0]?.type === "set-save-result" && call[0]?.payload === null,
    );
    const hydrateIndex = mockDispatch.mock.calls.findIndex(
      (call) => call[0]?.type === "hydrate-draft",
    );
    const setStepIndex = mockDispatch.mock.calls.findIndex(
      (call) => call[0]?.type === "set-step" && call[0]?.step === "result",
    );
    expect(resetIndex).toBeGreaterThanOrEqual(0);
    expect(hydrateIndex).toBeGreaterThan(resetIndex);
    expect(setStepIndex).toBeGreaterThan(hydrateIndex);
  });

  it("disables both CTAs while resume is pending", async () => {
    let resolveResume: (value: unknown) => void = () => undefined;
    mockResume.mockReturnValue(
      new Promise((resolve) => {
        resolveResume = resolve;
      }),
    );
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "(+ Добавить)" }));

    await waitFor(() => {
      const pendingButtons = screen.getAllByRole("button", { name: "Открываем…" });
      expect(pendingButtons.length).toBeGreaterThanOrEqual(1);
      pendingButtons.forEach((btn) => expect(btn).toBeDisabled());
    });

    resolveResume(makeResumeDraft());

    await waitFor(() => {
      expect(mockNavigate).toHaveBeenCalledWith("/new?draft=draft-resume-42");
    });
  });

  it("shows error and does not navigate when resume fails", async () => {
    const onClose = vi.fn();
    mockResume.mockRejectedValue(new Error("КП недоступно для дописывания"));
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={onClose} />);

    fireEvent.click(screen.getByRole("button", { name: "Редактировать" }));

    await waitFor(() => {
      expect(screen.getByText("КП недоступно для дописывания")).toBeInTheDocument();
    });

    expect(mockNavigate).not.toHaveBeenCalled();
    expect(mockDispatch).not.toHaveBeenCalled();
    expect(onClose).not.toHaveBeenCalled();
    expect(screen.getByRole("button", { name: "(+ Добавить)" })).not.toBeDisabled();
    expect(screen.getByRole("button", { name: "Редактировать" })).not.toBeDisabled();
  });

  it("shows read-only Итоги without finance inputs for в архиве", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        logistics_cost: 15000,
        total_cargo_weight_kg: 1200,
        delivery_service_total_rub: 15000,
        finance: {
          subtotal: 1000,
          vat_amount: 220,
          total_amount: 1220,
          discount_percent: 5,
        },
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("Итоги")).toBeInTheDocument();
    expect(screen.getByText("Общий вес груза, кг")).toBeInTheDocument();
    expect(screen.getByText("НДС (22%)")).toBeInTheDocument();
    expect(screen.getByText(/Услуга по доставке грузов/)).toBeInTheDocument();
    expect(screen.getByText("Скидка")).toBeInTheDocument();
    expect(screen.getByText("Итого с НДС")).toBeInTheDocument();

    expect(screen.queryByPlaceholderText("Стоимость одного рейса")).not.toBeInTheDocument();
    expect(screen.queryByPlaceholderText("Например, 2 000 000")).not.toBeInTheDocument();
    expect(screen.queryByPlaceholderText("Например, 5")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "OK" })).not.toBeInTheDocument();
  });
});

describe("OfferDetailsDrawer promise hold badge", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
    mockUsePromiseHoldQuery.mockReturnValue({ data: null, isPending: false, isError: false });
  });

  it("shows hold badge with who pinned the date", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });
    mockUsePromiseHoldQuery.mockReturnValue({
      data: {
        id: 1,
        kp_id: 42,
        kind: "hold",
        status: "active",
        tracks_total: 2,
        promised_date: "2026-09-18",
        expires_at: "2026-09-03T23:59:59",
        created_by: "alice",
        created_at: "2026-09-03T12:00:00",
        allocations: [],
      },
      isPending: false,
      isError: false,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const badge = screen.getByTestId("promise-hold-badge");
    expect(badge).toHaveTextContent("к 18.09 · до вечера");
    expect(badge).toHaveAttribute("title", "Закрепил: alice");
  });

  it("hides hold badge when there is no active hold", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    expect(screen.queryByTestId("promise-hold-badge")).not.toBeInTheDocument();
  });
});

describe("OfferDetailsDrawer counterparty requisites", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
    renderedAutocompleteProps.length = 0;
    mockPickedCounterparty.current = {
      id: 7,
      name: "ООО Ромашка",
      code_1c: "00-00000007",
      inn: "7701234567",
      kpp: "770101001",
    };
  });

  it("does not switch Занести контрагента to contract-card search", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: null }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getAllByText("Занести контрагента").length).toBeGreaterThan(0);
    expect(renderedAutocompleteProps.at(-1)?.searchSource).not.toBe("contract-cards");
  });

  it("does not show INN/KPP when the offer has no requisites", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("ООО Тест")).toBeInTheDocument();
    expect(screen.queryByText(/ИНН /)).not.toBeInTheDocument();
  });

  it("shows INN/KPP next to the client when they are present", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        customer_inn: "7701234567",
        customer_kpp: "770101001",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("ИНН 7701234567 / КПП 770101001")).toBeInTheDocument();
  });

  it("shows нет 1С badge and disables production without counterparty_id", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: null }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByTestId("no-1c-badge")).toHaveTextContent("нет 1С");
    expect(screen.queryByText("в реестре договора нет")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /В производство/i })).not.toBeInTheDocument();
    const sendButton = screen.getByRole("button", { name: "Отправить в 1С" });
    expect(sendButton).toBeDisabled();
    expect(sendButton).toHaveAttribute("title", "Сначала занесите контрагента");
  });

  it("links a typed number from в реестре договора нет without closing the offer", async () => {
    const onClose = vi.fn();
    mockEnsureDirectoryContract.mockResolvedValue({ id: 4, number: "0882/09/25" });
    mockUseDirectoryQuery.mockReturnValue({
      data: {
        items: [
          {
            id: 15,
            name: "ООО Тест",
            inn: "7701000001",
            kpp: null,
            code: "00-1",
            contract: null,
            linkable: null,
            candidates: [
              { id: 4, number: "0100/01/24" },
              { id: 5, number: "0882/09/25" },
            ],
          },
        ],
        count: 1,
      },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        counterparty_id: 15,
        customer_inn: "7701000001",
        invoice_export_block: "Нет действующего договора поставки",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={onClose} />);
    fireEvent.click(screen.getByRole("button", { name: "в реестре договора нет" }));

    expect(mockEnsureDirectoryContract).not.toHaveBeenCalled();
    expect(onClose).not.toHaveBeenCalled();
    const sendBefore = screen.getByRole("button", { name: "Отправить в 1С" });
    expect(sendBefore).toBeDisabled();
    expect(sendBefore).toHaveAttribute("title", "Нет действующего договора поставки");

    fireEvent.submit(screen.getByRole("form", { name: "Старый номер" }));
    expect(mockEnsureDirectoryContract).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole("button", { name: "Привязать № 0882/09/25" }));

    await waitFor(() => {
      expect(mockEnsureDirectoryContract).toHaveBeenCalledWith({
        counterpartyId: 15,
        contractId: 5,
      });
    });
    expect(onClose).not.toHaveBeenCalled();
    expect(mockNavigate).not.toHaveBeenCalled();
    expect(screen.queryByTestId("no-1c-badge")).not.toBeInTheDocument();
    expect(screen.queryByText("Занести контрагента")).not.toBeInTheDocument();
    const sendButton = screen.getByRole("button", { name: "Отправить в 1С" });
    expect(sendButton).toBeEnabled();
    expect(sendButton).not.toHaveAttribute("title", "Нет действующего договора поставки");
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
  });

  it("sends a typed number without closing the offer or clearing the block first", async () => {
    const onClose = vi.fn();
    mockEnsureDirectoryContract.mockResolvedValue({ id: 8, number: "0882/09/25" });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        counterparty_id: 15,
        invoice_export_block: "Нет действующего договора поставки",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={onClose} />);
    fireEvent.click(screen.getByRole("button", { name: "в реестре договора нет" }));
    fireEvent.change(screen.getByLabelText("Номер договора"), { target: { value: "0882/09/25" } });
    fireEvent.click(screen.getByRole("button", { name: "Привязать" }));

    await waitFor(() => {
      expect(mockEnsureDirectoryContract).toHaveBeenCalledWith({
        counterpartyId: 15,
        number: "0882/09/25",
      });
    });
    expect(onClose).not.toHaveBeenCalled();
    expect(screen.getByRole("button", { name: "Отправить в 1С" })).toBeEnabled();
  });

  it("opens Собрать договор without closing the offer or clearing the contract block", () => {
    const onClose = vi.fn();
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        counterparty_id: 15,
        customer_name: "ООО Тест",
        customer_inn: "7701000001",
        invoice_export_block: "Нет действующего договора поставки",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={onClose} />);
    fireEvent.click(screen.getByRole("button", { name: "в реестре договора нет" }));
    fireEvent.click(screen.getByRole("button", { name: "Собрать договор" }));

    expect(screen.getByRole("form", { name: "Реквизиты договора" })).toBeInTheDocument();
    expect(screen.getByText("ООО Тест")).toBeInTheDocument();
    expect(onClose).not.toHaveBeenCalled();
    expect(mockEnsureDirectoryContract).not.toHaveBeenCalled();
    expect(mockSaveDirectoryBlank).not.toHaveBeenCalled();
    expect(mockParseContractCardFile).not.toHaveBeenCalled();
    const sendButton = screen.getByRole("button", { name: "Отправить в 1С" });
    expect(sendButton).toBeDisabled();
    expect(sendButton).toHaveAttribute("title", "Нет действующего договора поставки");
    expect(screen.queryByTestId("no-1c-badge")).not.toBeInTheDocument();
    expect(screen.queryByText("Занести контрагента")).not.toBeInTheDocument();
  });

  it("shows в реестре договора нет beside a 1C client without an active contract", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        counterparty_id: 15,
        invoice_export_block: "Нет действующего договора поставки",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("в реестре договора нет")).toBeInTheDocument();
    expect(screen.queryByTestId("no-1c-badge")).not.toBeInTheDocument();
    const sendButton = screen.getByRole("button", { name: "Отправить в 1С" });
    expect(sendButton).toBeDisabled();
    expect(sendButton).toHaveAttribute("title", "Нет действующего договора поставки");
  });

  it("enables invoice send when counterparty_id is set", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByTestId("no-1c-badge")).not.toBeInTheDocument();
    expect(screen.queryByText("в реестре договора нет")).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /В производство/i })).not.toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Отправить в 1С" })).toBeEnabled();
    expect(screen.getByText("КП · ещё не в 1С")).toBeInTheDocument();
  });

  it("binds a counterparty via PATCH and does not open a create dialog", async () => {
    mockBindMutateAsync.mockResolvedValue(
      makeOffer("в архиве", null, {
        counterparty_id: 7,
        customer_name: "ООО Ромашка",
        customer_inn: "7701234567",
        customer_kpp: "770101001",
      }),
    );
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: null }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByTestId("pick-counterparty"));
    await waitFor(() => {
      expect(screen.getByTestId("bind-counterparty-submit")).toBeEnabled();
    });
    fireEvent.click(screen.getByTestId("bind-counterparty-submit"));

    await waitFor(() => {
      expect(mockBindMutateAsync).toHaveBeenCalledWith({ kpId: 42, counterpartyId: 7 });
    });
    expect(mockCreateMutateAsync).not.toHaveBeenCalled();
    expect(screen.queryByRole("dialog", { name: /добавить/i })).not.toBeInTheDocument();
  });

  it("disables the bind button without a pick and without a 1C code", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: null }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByTestId("bind-counterparty-submit")).toBeDisabled();
    expect(screen.getByTestId("bind-counterparty-code-1c")).toBeInTheDocument();
    expect(screen.queryByRole("dialog", { name: /добавить/i })).not.toBeInTheDocument();
  });

  it("POSTs create-and-bind when a 1C code is entered without a pick", async () => {
    mockCreateMutateAsync.mockResolvedValue(
      makeOffer("в архиве", null, {
        counterparty_id: 11,
        customer_name: "ООО Тест",
      }),
    );
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: null }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.change(screen.getByTestId("bind-counterparty-code-1c"), {
      target: { value: "00-BARM" },
    });
    fireEvent.change(screen.getByTestId("bind-counterparty-inn"), {
      target: { value: "7701000001" },
    });
    fireEvent.change(screen.getByTestId("bind-counterparty-kpp"), {
      target: { value: "770101001" },
    });
    await waitFor(() => {
      expect(screen.getByTestId("bind-counterparty-submit")).toBeEnabled();
    });
    fireEvent.click(screen.getByTestId("bind-counterparty-submit"));

    await waitFor(() => {
      expect(mockCreateMutateAsync).toHaveBeenCalledWith({
        kpId: 42,
        name: "ООО Тест",
        code_1c: "00-BARM",
        inn: "7701000001",
        kpp: "770101001",
      });
    });
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
  });

  it("shows Сменить юрлицо when the client is already set", () => {
    for (const status of ["в архиве", "на согласовании"] as const) {
      cleanup();
      mockUseArchiveOfferQuery.mockReturnValue({
        data: makeOffer(status, null, {
          counterparty_id: 15,
          ...(status === "на согласовании" ? { order_number_1c: "884" } : {}),
        }),
        isPending: false,
        isError: false,
        error: null,
      });
      render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
      expect(screen.getByRole("button", { name: "Сменить юрлицо" })).toBeEnabled();
      expect(screen.queryByText("Занести контрагента")).not.toBeInTheDocument();
    }
  });

  it("does not call the API while the invoice number or uid is missing", () => {
    const waiting = [
      makeOffer("на согласовании", null, { counterparty_id: 15 }),
      makeOffer("на согласовании", null, {
        counterparty_id: 15,
        order_number_1c: "884",
        uid_order_1c: "",
        uid_kp_1c: "b5b2d0ef-eca3-11f1-900c-04d9f5387845",
      }),
      makeOffer("на согласовании", null, {
        counterparty_id: 15,
        order_number_1c: "884",
        uid_order_1c: "b5b2d0ff-eca3-11f1-900c-04d9f5387845",
        uid_kp_1c: " ",
      }),
    ];
    for (const offer of waiting) {
      cleanup();
      mockBindMutateAsync.mockClear();
      mockCreateMutateAsync.mockClear();
      mockUseArchiveOfferQuery.mockReturnValue({
        data: offer,
        isPending: false,
        isError: false,
        error: null,
      });
      render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
      const button = screen.getByRole("button", { name: "Сменить юрлицо" });
      expect(button).toBeDisabled();
      expect(screen.getByText("Дождитесь номера счёта")).toBeInTheDocument();
      fireEvent.click(button);
      expect(mockBindMutateAsync).not.toHaveBeenCalled();
      expect(mockCreateMutateAsync).not.toHaveBeenCalled();
    }
  });

  it("confirms a directory client without a contract in archive", async () => {
    mockBindMutateAsync.mockResolvedValue(makeOffer("в архиве"));
    mockUseDirectoryQuery.mockReturnValue({
      data: {
        items: [
          {
            id: 22,
            name: "МЭКОС ООО",
            inn: "3528264720",
            kpp: "201501001",
            code: "00-00003495",
            contract: null,
            linkable: null,
            candidates: [],
          },
        ],
        count: 1,
      },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: 15 }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), { target: { value: "МЭКОС" } });
    fireEvent.click(screen.getByRole("button", { name: "МЭКОС ООО" }));

    expect(screen.getByText("Нет действующего договора поставки")).toBeInTheDocument();
    const confirm = screen.getByRole("button", { name: "Подтвердить смену" });
    expect(confirm).toBeEnabled();
    fireEvent.click(confirm);
    await waitFor(() => {
      expect(mockBindMutateAsync).toHaveBeenCalledWith({ kpId: 42, counterpartyId: 22 });
    });
    expect(mockCreateMutateAsync).not.toHaveBeenCalled();
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
  });

  it("does not call the API for a directory client without a contract on approval", () => {
    mockUseDirectoryQuery.mockReturnValue({
      data: {
        items: [
          {
            id: 22,
            name: "МЭКОС ООО",
            inn: "3528264720",
            kpp: "201501001",
            code: "00-00003495",
            contract: null,
            linkable: null,
            candidates: [],
          },
        ],
        count: 1,
      },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, {
        counterparty_id: 15,
        order_number_1c: "884",
        uid_order_1c: "b5b2d0ff-eca3-11f1-900c-04d9f5387845",
        uid_kp_1c: "b5b2d0ef-eca3-11f1-900c-04d9f5387845",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), { target: { value: "МЭКОС" } });
    fireEvent.click(screen.getByRole("button", { name: "МЭКОС ООО" }));

    expect(screen.getByText("Нет действующего договора поставки")).toBeInTheDocument();
    const confirm = screen.getByRole("button", { name: "Подтвердить смену" });
    expect(confirm).toBeDisabled();
    fireEvent.click(confirm);
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
    expect(mockCreateMutateAsync).not.toHaveBeenCalled();
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
  });

  it("confirms a different directory client only when the contract number is visible", async () => {
    mockBindMutateAsync.mockResolvedValue(makeOffer("в архиве"));
    mockUseDirectoryQuery.mockReturnValue({
      data: {
        items: [
          {
            id: 15,
            name: "ООО Тест",
            inn: "7701000001",
            kpp: null,
            code: "00-1",
            contract: { id: 1, number: "0962/05/26" },
            linkable: null,
            candidates: [],
          },
          {
            id: 22,
            name: "МЭКОС ООО",
            inn: "3528264720",
            kpp: "201501001",
            code: "00-00003495",
            contract: { id: 2, number: "1034/11/26" },
            linkable: null,
            candidates: [],
          },
        ],
        count: 2,
      },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, {
        counterparty_id: 15,
        order_number_1c: "884",
        uid_order_1c: "b5b2d0ff-eca3-11f1-900c-04d9f5387845",
        uid_kp_1c: "b5b2d0ef-eca3-11f1-900c-04d9f5387845",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), { target: { value: "ООО" } });
    fireEvent.click(screen.getByRole("button", { name: /ООО Тест/ }));
    expect(screen.getByRole("button", { name: "Подтвердить смену" })).toBeDisabled();
    fireEvent.click(screen.getByRole("button", { name: "Подтвердить смену" }));
    expect(mockBindMutateAsync).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole("button", { name: /МЭКОС ООО/ }));
    expect(screen.getByText("1034/11/26")).toBeInTheDocument();
    fireEvent.click(screen.getByRole("button", { name: "Подтвердить смену" }));
    await waitFor(() => {
      expect(mockBindMutateAsync).toHaveBeenCalledWith({ kpId: 42, counterpartyId: 22 });
    });
    expect(mockCreateMutateAsync).not.toHaveBeenCalled();
    expect(document.body).not.toHaveTextContent("b5b2d0ff-eca3-11f1-900c-04d9f5387845");
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
  });

  it("posts a 1C code that is not picked from the directory", async () => {
    mockCreateMutateAsync.mockResolvedValue(makeOffer("в архиве"));
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: 15 }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), { target: { value: "МЭКОС ООО" } });
    fireEvent.change(screen.getByTestId("swap-party-code"), { target: { value: "00-00003495" } });
    fireEvent.change(screen.getByTestId("swap-party-inn"), { target: { value: "3528264720" } });
    fireEvent.change(screen.getByTestId("swap-party-kpp"), { target: { value: "201501001" } });
    fireEvent.click(screen.getByRole("button", { name: "Подтвердить смену" }));

    await waitFor(() => {
      expect(mockCreateMutateAsync).toHaveBeenCalledWith({
        kpId: 42,
        name: "МЭКОС ООО",
        code_1c: "00-00003495",
        inn: "3528264720",
        kpp: "201501001",
      });
    });
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
  });

  it("posts a typed name without a 1C code in archive", async () => {
    mockCreateMutateAsync.mockResolvedValue(
      makeOffer("в архиве", null, {
        counterparty_id: null,
        customer_name: "НОВОЕ ЮРЛИЦО ООО",
      }),
    );
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: 15 }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), {
      target: { value: "НОВОЕ ЮРЛИЦО ООО" },
    });
    const confirm = screen.getByRole("button", { name: "Подтвердить смену" });
    expect(confirm).toBeEnabled();
    fireEvent.click(confirm);

    await waitFor(() => {
      expect(mockCreateMutateAsync).toHaveBeenCalledWith({
        kpId: 42,
        name: "НОВОЕ ЮРЛИЦО ООО",
        code_1c: "",
        inn: null,
        kpp: null,
      });
    });
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
  });

  it("does not post the current name without a 1C code in archive", () => {
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: 15 }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), {
      target: { value: "  ООО Тест  " },
    });
    const confirm = screen.getByRole("button", { name: "Подтвердить смену" });
    expect(confirm).toBeDisabled();
    fireEvent.click(confirm);
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
    expect(mockCreateMutateAsync).not.toHaveBeenCalled();
  });

  it("does not call the API for a typed name without a 1C code on approval", () => {
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, {
        counterparty_id: 15,
        order_number_1c: "884",
        uid_order_1c: "b5b2d0ff-eca3-11f1-900c-04d9f5387845",
        uid_kp_1c: "b5b2d0ef-eca3-11f1-900c-04d9f5387845",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), {
      target: { value: "НОВОЕ ЮРЛИЦО ООО" },
    });
    const confirm = screen.getByRole("button", { name: "Подтвердить смену" });
    expect(confirm).toBeDisabled();
    fireEvent.click(confirm);
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
    expect(mockCreateMutateAsync).not.toHaveBeenCalled();
  });

  it("hides Сменить юрлицо after the offer leaves approval", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в производстве", null, { counterparty_id: 15 }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByRole("button", { name: "Сменить юрлицо" })).not.toBeInTheDocument();
    expect(screen.queryByText("Занести контрагента")).not.toBeInTheDocument();
  });

  it("selects an exact INN hit and posts a legal name instead of PATCH when the row name is broken", async () => {
    mockCreateMutateAsync.mockResolvedValue(
      makeOffer("в архиве", null, {
        counterparty_id: 35,
        customer_name: "ДОРОЖНЫЙ АРСЕНАЛ ООО",
      }),
    );
    mockUseDirectoryQuery.mockReturnValue({
      data: {
        items: [
          {
            id: 35,
            name: "2926011099",
            inn: "2926011099",
            kpp: null,
            code: "00-00003532",
            contract: null,
            linkable: null,
            candidates: [],
          },
        ],
        count: 1,
      },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        counterparty_id: 35,
        customer_name: "2926011099",
        customer_inn: "2926011099",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), {
      target: { value: "2926011099" },
    });
    fireEvent.click(screen.getByRole("button", { name: "2926011099" }));
    fireEvent.change(screen.getByTestId("swap-party-legal-name"), {
      target: { value: "ДОРОЖНЫЙ АРСЕНАЛ ООО" },
    });
    const confirm = screen.getByRole("button", { name: "Подтвердить смену" });
    expect(confirm).toBeEnabled();
    fireEvent.click(confirm);

    await waitFor(() => {
      expect(mockCreateMutateAsync).toHaveBeenCalledWith({
        kpId: 42,
        name: "ДОРОЖНЫЙ АРСЕНАЛ ООО",
        code_1c: "00-00003532",
        inn: "2926011099",
        kpp: null,
      });
    });
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
  });

  it("does not bind a broken-named directory row by PATCH from Занести контрагента", async () => {
    mockPickedCounterparty.current = {
      id: 35,
      name: "2926011099",
      code_1c: "00-00003532",
      inn: "2926011099",
      kpp: "290101001",
    };
    mockCreateMutateAsync.mockResolvedValue(
      makeOffer("в архиве", null, {
        counterparty_id: 35,
        customer_name: "ДОРОЖНЫЙ АРСЕНАЛ ООО",
      }),
    );
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { counterparty_id: null }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByTestId("pick-counterparty"));
    fireEvent.change(screen.getByTestId("bind-counterparty-legal-name"), {
      target: { value: "ДОРОЖНЫЙ АРСЕНАЛ ООО" },
    });
    await waitFor(() => {
      expect(screen.getByTestId("bind-counterparty-submit")).toBeEnabled();
    });
    fireEvent.click(screen.getByTestId("bind-counterparty-submit"));

    await waitFor(() => {
      expect(mockCreateMutateAsync).toHaveBeenCalledWith({
        kpId: 42,
        name: "ДОРОЖНЫЙ АРСЕНАЛ ООО",
        code_1c: "00-00003532",
        inn: "2926011099",
        kpp: "290101001",
      });
    });
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
  });

  it("keeps confirm enabled and posts the legal name when the current client is selected and the snapshot is still INN", async () => {
    mockCreateMutateAsync.mockResolvedValue(
      makeOffer("в архиве", null, {
        counterparty_id: 35,
        customer_name: "ДОРОЖНЫЙ АРСЕНАЛ ООО",
      }),
    );
    mockUseDirectoryQuery.mockReturnValue({
      data: {
        items: [
          {
            id: 35,
            name: "ДОРОЖНЫЙ АРСЕНАЛ ООО",
            inn: "2926011099",
            kpp: "290101001",
            code: "00-00003532",
            contract: null,
            linkable: null,
            candidates: [],
          },
        ],
        count: 1,
      },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        counterparty_id: 35,
        customer_name: "2926011099",
        customer_inn: "2926011099",
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "Сменить юрлицо" }));
    fireEvent.change(screen.getByLabelText("Найти юрлицо"), {
      target: { value: "2926011099" },
    });
    fireEvent.click(screen.getByRole("button", { name: "ДОРОЖНЫЙ АРСЕНАЛ ООО" }));
    const confirm = screen.getByRole("button", { name: "Подтвердить смену" });
    expect(confirm).toBeEnabled();
    fireEvent.click(confirm);

    await waitFor(() => {
      expect(mockCreateMutateAsync).toHaveBeenCalledWith({
        kpId: 42,
        name: "ДОРОЖНЫЙ АРСЕНАЛ ООО",
        code_1c: "00-00003532",
        inn: "2926011099",
        kpp: "290101001",
      });
    });
    expect(mockBindMutateAsync).not.toHaveBeenCalled();
    mockUseDirectoryQuery.mockReturnValue({
      data: { items: [], count: 0 },
      isPending: false,
      isError: false,
      error: null,
    });
  });
});

describe("OfferDetailsDrawer embed-delivery XLSX button", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("shows the embed button next to ordinary XLSX and disables it when delivery is 0", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { delivery_service_total_rub: 0 }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const embedButton = screen.getByRole("button", { name: "XLSX (доставка в цене)" });
    const plainXlsx = screen.getByRole("button", { name: /XLSX$/ });
    expect(screen.getByRole("button", { name: /PDF/ })).toBeEnabled();
    expect(plainXlsx).toBeEnabled();
    expect(embedButton).toBeDisabled();
    expect(embedButton).toHaveAttribute("title", "Нет суммы доставки");
  });

  it("downloads xlsx_delivery_in_unit when delivery is positive", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { delivery_service_total_rub: 156800 }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const embedButton = screen.getByRole("button", { name: "XLSX (доставка в цене)" });
    expect(embedButton).toBeEnabled();
    fireEvent.click(embedButton);
    expect(mockDownloadFile).toHaveBeenCalledWith(
      "/api/v1/commercial/archive/42/files/xlsx_delivery_in_unit",
    );
  });
});

describe("OfferDetailsDrawer FBS/LM delivery boiler", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("shows trips and pending marks for a new FBS offer with the flag on", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        product_type: "fbs",
        fbs_lm_delivery_enabled: true,
        fbs_lm_delivery_ready: true,
        fbs_lm_trips: 2,
        fbs_lm_delivery_total: 100000,
        delivery_service_total_rub: 100000,
        fbs: [
          {
            position_number: 1,
            mark: "ФБС 24.4.6-Т",
            concrete_grade: "",
            qty: 10,
            unit_price: 1200,
            discounted_price: 1200,
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("Рейсов ФБС/ЛС/ЛМ")).toBeInTheDocument();
    expect(screen.getByText("2")).toBeInTheDocument();
    expect(screen.queryByText(/Нет веса в справочнике/)).not.toBeInTheDocument();
    const embedButton = screen.getByRole("button", { name: "XLSX (доставка в цене)" });
    expect(embedButton).toBeEnabled();
  });

  it("shows pending marks and hides trips when the boiler is not ready", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в работе", null, {
        product_type: "fbs",
        fbs_lm_delivery_enabled: true,
        fbs_lm_delivery_ready: false,
        fbs_lm_trips: 0,
        fbs_lm_pending_marks: ["ЛС99"],
        fbs: [
          {
            position_number: 1,
            mark: "ЛС99",
            concrete_grade: "",
            qty: 4,
            unit_price: 800,
            discounted_price: 800,
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("Нет веса в справочнике — доставка ФБС/ЛС/ЛМ не посчитана")).toBeInTheDocument();
    expect(screen.getAllByText("ЛС99").length).toBeGreaterThan(1);
    expect(screen.queryByText("Рейсов ФБС/ЛС/ЛМ")).not.toBeInTheDocument();
  });

  it("does not show the FBS/LM boiler on an old offer without the flag", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        product_type: "fbs",
        fbs_lm_delivery_enabled: false,
        fbs_lm_delivery_ready: true,
        fbs_lm_trips: 0,
        fbs_lm_pending_marks: [],
        delivery_service_total_rub: 0,
        fbs: [
          {
            position_number: 1,
            mark: "ФБС 24.4.6-Т",
            concrete_grade: "",
            qty: 10,
            unit_price: 1200,
            discounted_price: 1200,
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByText("Рейсов ФБС/ЛС/ЛМ")).not.toBeInTheDocument();
    expect(screen.queryByText(/Нет веса в справочнике/)).not.toBeInTheDocument();
    expect(screen.getByRole("button", { name: "XLSX (доставка в цене)" })).toBeDisabled();
  });
});

describe("OfferDetailsDrawer concrete spec", () => {
  beforeEach(() => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: undefined,
      isPending: false,
      isError: false,
      error: null,
    });
  });

  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("shows a saved pile pair and a dash for an empty snapshot", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        product_type: "piles",
        piles: [
          {
            position_number: 1,
            mark: "С110.35-12",
            concrete_grade: "B25",
            qty: 2,
            unit_price: 1000,
            discounted_price: 1000,
            frost_resistance: "F200",
            waterproofness: "W8",
            concrete_aggregate: "granite",
            concrete_spec_source: "table",
          },
          {
            position_number: 2,
            mark: "С80.30",
            concrete_grade: "B25",
            qty: 1,
            unit_price: 500,
            discounted_price: 500,
            frost_resistance: null,
            waterproofness: null,
            concrete_aggregate: null,
            concrete_spec_source: null,
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const headers = screen.getAllByRole("columnheader").map((cell) => cell.textContent);
    expect(headers.indexOf("F / W")).toBe(headers.indexOf("Класс") + 1);
    expect(screen.getByText("F200 · W8")).toBeInTheDocument();
    const emptyRow = screen.getByText("С80.30").closest("tr");
    expect(emptyRow).not.toBeNull();
    expect(within(emptyRow as HTMLElement).getByText("—")).toBeInTheDocument();
  });

  it("shows a saved plate pair and no concrete grade column", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        product_type: "plates",
        plates: [
          {
            id: 1,
            position_number: 1,
            plate_name: "Плиты ПБ 78-12-8п",
            length_m: 7.8,
            width_m: 1.2,
            load_class: 800,
            qty: 1,
            unit_price: 1000,
            discounted_price: 1000,
            unit_weight: 500,
            total_weight: 500,
            status: null,
            concrete_grade: "М500",
            frost_resistance: "F300",
            waterproofness: "W12",
            concrete_aggregate: "granite",
            concrete_spec_source: "table",
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByRole("columnheader", { name: "F / W" })).toBeInTheDocument();
    expect(screen.queryByRole("columnheader", { name: "Класс" })).not.toBeInTheDocument();
    expect(screen.getByText("F300 · W12")).toBeInTheDocument();
  });

  it("does not add the column for steps", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        product_type: "steps",
        steps: [
          {
            position_number: 1,
            mark: "ЛС11",
            qty: 2,
            unit_price: 1000,
            discounted_price: 1000,
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByRole("columnheader", { name: "F / W" })).not.toBeInTheDocument();
    expect(screen.getByText("ЛС11")).toBeInTheDocument();
  });
});

function clickLogisticsOk() {
  const input = screen.getByPlaceholderText("Стоимость одного рейса");
  const label = input.closest("label");
  if (!label) {
    throw new Error("logistics field has no label");
  }
  fireEvent.click(within(label).getByRole("button", { name: "OK" }));
}

describe("OfferDetailsDrawer long pile delivery", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  const lengthRow = (
    lengthKey: number,
    tripCost: number | null,
    trips: number,
  ) => ({
    length_key: lengthKey,
    trips,
    trip_cost: tripCost,
    pending_marks: [] as string[],
    ready: tripCost !== null,
    amount: tripCost === null ? 0 : tripCost * trips,
    qty: 1,
  });

  function renderLongOffer(overrides: Partial<ArchiveOfferDetails> = {}) {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в работе", null, {
        product_type: "piles",
        piles: [
          {
            position_number: 1,
            mark: "С140.35",
            concrete_grade: "B25",
            qty: 4,
            unit_price: 1000,
            discounted_price: 1000,
          },
        ],
        logistics_cost: 0,
        pile_logistics_cost: 1000,
        long_pile_delivery_enabled: true,
        long_pile_lengths: [lengthRow(140, 5000, 1), lengthRow(160, 7000, 2)],
        long_pile_pending_marks: [],
        ...overrides,
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
  }

  it("does not render length tariffs when the flag is off", () => {
    renderLongOffer({
      long_pile_delivery_enabled: false,
      long_pile_lengths: [lengthRow(140, 5000, 1)],
    });

    expect(screen.queryByLabelText("Тариф рейса 14,0 м")).not.toBeInTheDocument();
    expect(screen.getByPlaceholderText("Стоимость одного рейса")).toBeInTheDocument();
  });

  it("keeps the 16 m tariff when the 14 m tariff changes", () => {
    mockLogisticsMutateAsync.mockResolvedValue(undefined);
    renderLongOffer();

    fireEvent.change(screen.getByLabelText("Тариф рейса 14,0 м"), { target: { value: "9000" } });
    clickLogisticsOk();

    expect(mockLogisticsMutateAsync).toHaveBeenCalledWith(
      expect.objectContaining({
        kpId: 42,
        longPileDelivery: {
          "140": { trip_cost: 9000 },
          "160": { trip_cost: 7000 },
        },
      }),
    );
  });

  it("saves an explicit zero and does not wipe a tariff left empty", () => {
    mockLogisticsMutateAsync.mockResolvedValue(undefined);
    renderLongOffer();

    fireEvent.change(screen.getByLabelText("Тариф рейса 14,0 м"), { target: { value: "0" } });
    fireEvent.change(screen.getByLabelText("Тариф рейса 16,0 м"), { target: { value: "" } });
    clickLogisticsOk();

    expect(mockLogisticsMutateAsync).toHaveBeenCalledWith(
      expect.objectContaining({
        longPileDelivery: {
          "140": { trip_cost: 0 },
          "160": { trip_cost: 7000 },
        },
      }),
    );
  });
});

describe("OfferDetailsDrawer order card shelves", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("keeps documents away from the send button and delete", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const documents = screen.getByRole("region", { name: "Документы" });
    expect(within(documents).getByRole("button", { name: /PDF/ })).toBeInTheDocument();
    expect(within(documents).getByRole("button", { name: /XLSX \(доставка в цене\)/ })).toBeInTheDocument();
    expect(within(documents).queryByRole("button", { name: "Договор" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Договор" })).not.toBeInTheDocument();
    expect(within(documents).queryByRole("button", { name: "Отправить в 1С" })).not.toBeInTheDocument();
    expect(within(documents).queryByRole("button", { name: "Удалить КП" })).not.toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Удалить КП" })).toBeInTheDocument();
    expect(screen.getByLabelText("Процент скидки")).toBeInTheDocument();
    expect(screen.queryByRole("textbox", { name: /номер/i })).not.toBeInTheDocument();
  });

  it("shows a waiting invoice header without a number field", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, { correction_pending: true }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("Счёт · номер ещё не пришёл из 1С")).toBeInTheDocument();
    expect(screen.getByText("Исправление отправится, когда номер будет известен")).toBeInTheDocument();
    expect(screen.getByLabelText("Процент скидки")).toBeInTheDocument();
    expect(screen.queryByRole("textbox", { name: /номер/i })).not.toBeInTheDocument();
    const moveButton = screen.getByRole("button", { name: /В производство/i });
    expect(moveButton).toBeDisabled();
    expect(moveButton).toHaveAttribute("title", "нужен номер счёта");
    expect(screen.queryByRole("button", { name: "Отправить исправление" })).not.toBeInTheDocument();
  });

  it("shows invoice 469 and does not render 1C uids", () => {
    const uidOrder = "9cfb5882-bd7e-11f1-9e1d-d8bbc1d1be1f";
    const uidKp = "9cfb5881-bd7e-11f1-9e1d-d8bbc1d1be1f";
    const offer = {
      ...makeOffer("на согласовании", null, {
        order_number_1c: "469",
        correction_pending: true,
      }),
      uid_order_1c: uidOrder,
      uid_kp_1c: uidKp,
    };
    mockUseArchiveOfferQuery.mockReturnValue({
      data: offer,
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("Счёт 469")).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Отправить исправление" })).toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Отправить в 1С" })).not.toBeInTheDocument();
    expect(screen.getByLabelText("Процент скидки")).toBeInTheDocument();
    expect(screen.queryByRole("textbox", { name: /номер/i })).not.toBeInTheDocument();
    expect(document.body).not.toHaveTextContent(uidOrder);
    expect(document.body).not.toHaveTextContent(uidKp);
  });

  it("does not show Отправить исправление while the offer is still in the archive", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, { correction_pending: true, counterparty_id: 15 }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByRole("button", { name: "Отправить в 1С" })).toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Отправить исправление" })).not.toBeInTheDocument();
  });

  it("asks for payment when the invoice number is already stored", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, { order_number_1c: "ЯР-15" }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("Счёт ЯР-15")).toBeInTheDocument();
    expect(screen.getByText("В 1С ушло без правок")).toBeInTheDocument();
    const moveButton = screen.getByRole("button", { name: /В производство/i });
    expect(moveButton).toBeDisabled();
    expect(moveButton).toHaveAttribute("title", "после оплаты");
  });

  it("sends a correction and marks payment without a number field", () => {
    mockExportCorrection.mockResolvedValue(undefined);
    mockSetPayment.mockResolvedValue(undefined);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, {
        order_number_1c: "ЯР-15",
        correction_pending: true,
        invoice_warehouse: "Склад Готовой Продукции",
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByLabelText("Процент скидки")).toBeInTheDocument();
    expect(screen.queryByRole("textbox", { name: /номер/i })).not.toBeInTheDocument();
    expect(screen.getByTestId("invoice-warehouse")).toHaveTextContent("Склад Готовой Продукции");
    fireEvent.click(screen.getByRole("button", { name: "Отправить исправление" }));
    expect(mockExportCorrection).toHaveBeenCalledWith({ kpId: 42 });
    expect(screen.queryByRole("heading", { name: "Склад" })).not.toBeInTheDocument();
    fireEvent.click(screen.getByRole("button", { name: "Оплачен" }));
    expect(mockSetPayment).toHaveBeenCalledWith({ kpId: 42, paid: true });
    expect(screen.getByRole("button", { name: /В производство/i })).toBeDisabled();
  });

  it("enables production only when the invoice is numbered and paid", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, {
        order_number_1c: "ЯР-15",
        paid_at: "2026-09-28T10:00:00",
        specification_saved: true,
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByRole("button", { name: /В производство/i })).toBeEnabled();
    expect(screen.getByRole("button", { name: "Снять оплату" })).toBeEnabled();
    expect(screen.queryByRole("button", { name: "Договор" })).not.toBeInTheDocument();
  });

  it("keeps production grey until the specification is saved", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, {
        order_number_1c: "ЯР-15",
        paid_at: "2026-09-28T10:00:00",
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const moveButton = screen.getByRole("button", { name: /В производство/i });
    expect(moveButton).toBeDisabled();
    expect(moveButton).toHaveAttribute("title", "сначала спецификация");
  });

  it("asks to resave a stale custom specification before production", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, {
        order_number_1c: "ЯР-15",
        paid_at: "2026-09-28T10:00:00",
        specification_saved: true,
        specification_stale_custom: true,
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const moveButton = screen.getByRole("button", { name: /В производство/i });
    expect(moveButton).toBeDisabled();
    expect(moveButton).toHaveAttribute(
      "title",
      "Условия оплаты в спецификации устарели: откройте спецификацию и сохраните их снова",
    );
  });

  it("opens the specification panel only while the order is on approval", () => {
    mockSpecificationQuery.mockReturnValue({
      data: {
        saved: false,
        stale_custom: false,
        has_piles: false,
        concrete_grade: null,
        payment_paragraph: "1 000,00 (одна тысяча) рублей — предварительная оплата в размере 100%.",
        term_paragraph: "",
        delivery_paragraph: "",
        spec_date: null,
        choice: { payment: "prepay_100", term: null, delivery: null },
      },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, { order_number_1c: "ЯР-15" }),
      isPending: false,
      isError: false,
      error: null,
    });
    const { unmount } = render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "Спецификация" }));
    expect(screen.getByText(/предварительная оплата в размере 100%/)).toBeInTheDocument();
    expect(document.querySelector("textarea")).toBeNull();
    unmount();

    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в работе", null, { specification_saved: true, order_number_1c: "ЯР-15" }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.queryByRole("button", { name: "Спецификация" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "100% предоплата" })).not.toBeInTheDocument();
  });

  it("downloads a saved specification from the documents shelf without opening the editor", async () => {
    mockDownloadSpecification.mockResolvedValue(undefined);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в работе", null, { specification_saved: true }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "Скачать спецификацию" }));

    await waitFor(() => {
      expect(mockDownloadSpecification).toHaveBeenCalledWith({ kpId: 42, format: "xlsx" });
    });
    expect(mockSaveSpecification).not.toHaveBeenCalled();
    expect(screen.queryByRole("button", { name: "100% предоплата" })).not.toBeInTheDocument();
  });

  it("saves the specification and then downloads the file", async () => {
    mockSaveSpecification.mockResolvedValue({
      saved: true,
      stale_custom: false,
      has_piles: false,
      concrete_grade: null,
      payment_paragraph: "1 000,00 (одна тысяча) рублей — предварительная оплата в размере 100%.",
      term_paragraph: "Поставщик обязуется поставить товар не позднее 1 октября 2026 года.",
      delivery_paragraph: "Самовывоз со склада готовой продукции.",
      spec_date: "2026-09-18",
      choice: {
        payment: "prepay_100",
        term: "by_date",
        delivery: "pickup",
        term_date: "2026-10-01",
      },
    });
    mockDownloadSpecification.mockResolvedValue(undefined);
    mockSpecificationQuery.mockReturnValue({
      data: {
        saved: true,
        stale_custom: false,
        has_piles: false,
        concrete_grade: null,
        payment_paragraph: "1 000,00 (одна тысяча) рублей — предварительная оплата в размере 100%.",
        term_paragraph: "Поставщик обязуется поставить товар не позднее 1 октября 2026 года.",
        delivery_paragraph: "Самовывоз со склада готовой продукции.",
        spec_date: "2026-09-18",
        choice: {
          payment: "prepay_100",
          term: "by_date",
          delivery: "pickup",
          term_date: "2026-10-01",
        },
      },
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании"),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "Спецификация" }));
    fireEvent.click(screen.getByRole("button", { name: "Скачать Excel" }));

    await waitFor(() => {
      expect(mockDownloadSpecification).toHaveBeenCalledWith({ kpId: 42, format: "xlsx" });
    });
    expect(mockSaveSpecification).toHaveBeenCalled();
    expect(mockSaveSpecification.mock.invocationCallOrder[0]).toBeLessThan(
      mockDownloadSpecification.mock.invocationCallOrder[0],
    );
  });
});

describe("OfferDetailsDrawer invoice warehouse", () => {
  const warehouses = [
    "Склад Готовой Продукции",
    "Склад покупных товаров (для перепродажи)",
    "БСУ склад",
    "Сырье склад производства",
    "Полуфабрикаты склад производства",
  ];

  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("does not open the warehouse list from a grey send button", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        invoice_export_block: "Нет действующего договора поставки",
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "Отправить в 1С" }));

    expect(screen.queryByRole("heading", { name: "Склад" })).not.toBeInTheDocument();
    expect(mockExportInvoice).not.toHaveBeenCalled();
  });

  it("opens five warehouses and cancel does not send", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "Отправить в 1С" }));

    expect(screen.getByRole("heading", { name: "Склад" })).toBeInTheDocument();
    for (const name of warehouses) {
      expect(screen.getByRole("button", { name })).toBeInTheDocument();
    }
    fireEvent.click(screen.getByRole("button", { name: "Отмена" }));

    expect(mockExportInvoice).not.toHaveBeenCalled();
    expect(screen.queryByRole("heading", { name: "Склад" })).not.toBeInTheDocument();
  });

  it("sends the chosen warehouse name", () => {
    mockExportInvoice.mockResolvedValue(undefined);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве"),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "Отправить в 1С" }));
    fireEvent.click(screen.getByRole("button", { name: "БСУ склад" }));

    expect(mockExportInvoice).toHaveBeenCalledWith({ kpId: 42, warehouse: "БСУ склад" });
  });

  it("asks for a warehouse once when a correction has none stored", () => {
    mockExportCorrection.mockResolvedValue(undefined);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("на согласовании", null, {
        order_number_1c: "ЯР-15",
        correction_pending: true,
        invoice_warehouse: null,
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    fireEvent.click(screen.getByRole("button", { name: "Отправить исправление" }));
    expect(mockExportCorrection).not.toHaveBeenCalled();
    fireEvent.click(screen.getByRole("button", { name: "Сырье склад производства" }));

    expect(mockExportCorrection).toHaveBeenCalledWith({
      kpId: 42,
      warehouse: "Сырье склад производства",
    });
  });
});

describe("OfferDetailsDrawer delivery sum", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  const pileOffer = (overrides: Partial<ArchiveOfferDetails> = {}) =>
    makeOffer("в работе", null, {
      product_type: "piles",
      piles: [
        {
          position_number: 1,
          mark: "С80.30-8",
          concrete_grade: "B25",
          qty: 4,
          unit_price: 5000,
          discounted_price: 5000,
        },
      ],
      logistics_cost: 5000,
      pile_logistics_cost: 4000,
      pile_trips: 2,
      pile_delivery_ready: true,
      total_cargo_weight_kg: 18600,
      delivery_service_total_rub: 5000,
      ...overrides,
    });

  it("shows the trip hint and tariff when the sum flag is off", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: pileOffer(),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByRole("checkbox", { name: "Ввести сумму доставки" })).not.toBeChecked();
    expect(screen.getByText(/1 рейс/)).toBeInTheDocument();
    expect(screen.getByText("Стоимость рейса")).toBeInTheDocument();
    expect(screen.getByText("Рейсов свай")).toBeInTheDocument();
  });

  it("shows only the sum and patches it without the trip hint", () => {
    mockLogisticsMutateAsync.mockResolvedValue(undefined);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: pileOffer({
        delivery_sum_enabled: true,
        delivery_sum_rub: 500000,
        delivery_service_total_rub: 500000,
        pile_trip_pending_marks: ["С80.30-8"],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByRole("checkbox", { name: "Ввести сумму доставки" })).toBeChecked();
    expect(screen.getByText(/500\s*000,00/)).toBeInTheDocument();
    expect(screen.queryByText(/рейс/i)).not.toBeInTheDocument();
    expect(screen.queryByText("Рейсов свай")).not.toBeInTheDocument();
    expect(screen.queryByText("Стоимость рейса")).not.toBeInTheDocument();
    expect(screen.queryByPlaceholderText("Машин, шт.")).not.toBeInTheDocument();

    const sumInput = screen.getByPlaceholderText("Сумма на весь заказ");
    const sumLabel = sumInput.closest("label");
    if (!sumLabel) {
      throw new Error("sum field has no label");
    }
    const clickSumOk = () => fireEvent.click(within(sumLabel).getByRole("button", { name: "OK" }));
    fireEvent.change(sumInput, { target: { value: "" } });
    clickSumOk();
    fireEvent.change(sumInput, { target: { value: "-5" } });
    clickSumOk();
    expect(mockLogisticsMutateAsync).not.toHaveBeenCalled();

    fireEvent.change(sumInput, { target: { value: "500000" } });
    clickSumOk();
    expect(mockLogisticsMutateAsync).toHaveBeenCalledWith(
      expect.objectContaining({
        kpId: 42,
        deliverySumEnabled: true,
        deliverySumRub: 500000,
      }),
    );
  });

  it("restores trip fields and the hint without sending a zero sum", () => {
    mockLogisticsMutateAsync.mockResolvedValue(undefined);
    mockUseArchiveOfferQuery.mockReturnValue({
      data: pileOffer({
        delivery_sum_enabled: true,
        delivery_sum_rub: 500000,
        delivery_service_total_rub: 500000,
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("checkbox", { name: "Ввести сумму доставки" }));

    expect(screen.getByText("Стоимость рейса")).toBeInTheDocument();
    expect(screen.getByText("Рейсов свай")).toBeInTheDocument();
    expect(screen.getByText(/1 рейс/)).toBeInTheDocument();
    expect(mockLogisticsMutateAsync).toHaveBeenCalledWith(
      expect.objectContaining({ kpId: 42, deliverySumEnabled: false }),
    );
    expect(mockLogisticsMutateAsync).not.toHaveBeenCalledWith(
      expect.objectContaining({ deliverySumRub: 0 }),
    );
  });
});

function archivePlate(
  lineId: string,
  discount: number,
  unitPrice: number,
  qty: number,
): ArchiveOfferDetails["plates"][number] {
  return {
    position_number: 1,
    plate_name: lineId,
    length_m: 6,
    width_m: 1.2,
    load_class: 8,
    qty,
    unit_price: unitPrice,
    discounted_price: unitPrice,
    unit_weight: 1,
    total_weight: 1,
    status: null,
    line_id: lineId,
    discount_percent: discount,
  };
}

describe("OfferDetailsDrawer line discounts", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  const mixedOffer = () =>
    makeOffer("в архиве", null, {
      finance: { subtotal: 233966.4, vat_amount: 0, total_amount: 233966.4, discount_percent: 0 },
      plates: [
        archivePlate("p1", 10, 31517, 2),
        archivePlate("p2", 0, 25851, 3),
        archivePlate("p3", -5, 23734, 4),
      ],
    });

  it("shows разная and an empty field when line percents differ", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: mixedOffer(),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("разная")).toBeInTheDocument();
    const input = screen.getByLabelText("Процент скидки");
    expect(input).toHaveValue("");
    expect(input).toHaveAttribute("placeholder", "разная");
  });

  it("applies one percent to the offer immediately, including 23", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: mixedOffer(),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const input = screen.getByLabelText("Процент скидки");
    fireEvent.change(input, { target: { value: "23" } });
    fireEvent.click(input.parentElement!.querySelector("button")!);

    expect(screen.queryByText(/ПОДТВЕРЖДАЮ/)).not.toBeInTheDocument();
    expect(mockUpdateDiscount).toHaveBeenCalledWith({ kpId: 42, discount: 23 });
  });

  it("saves one line and leaves the other lines untouched", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: mixedOffer(),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const line = screen.getByLabelText("Скидка строки p2");
    fireEvent.change(line, { target: { value: "4" } });
    fireEvent.blur(line);

    expect(mockUpdateLineDiscount).toHaveBeenCalledTimes(1);
    expect(mockUpdateLineDiscount).toHaveBeenCalledWith({ kpId: 42, lineId: "p2", discount: 4 });
    expect(mockUpdateDiscount).not.toHaveBeenCalled();
  });

  it("shows −5% when every line is a markup of 5", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в архиве", null, {
        finance: { subtotal: 1000, vat_amount: 220, total_amount: 1220, discount_percent: -5 },
        plates: [archivePlate("p1", -5, 1000, 1), archivePlate("p2", -5, 2000, 1)],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    expect(screen.getByText("−5%")).toBeInTheDocument();
    expect(screen.getByLabelText("Процент скидки")).toHaveValue("-5");
  });

  it("opens the target field on the finance total when line percents differ", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в работе", null, {
        finance: { subtotal: 233966.4, vat_amount: 0, total_amount: 233966.4, discount_percent: 0 },
        delivery_service_total_rub: 0,
        plates: [
          archivePlate("p1", 10, 31517, 2),
          archivePlate("p2", 0, 25851, 3),
          archivePlate("p3", -5, 23734, 4),
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);

    const target = screen.getByLabelText("Целевая сумма (₽)");
    expect(target).toHaveValue("233966,4");
    expect(target).not.toHaveValue("235523");
  });
});

describe("OfferDetailsDrawer delivery schedule demand positions", () => {
  afterEach(() => {
    cleanup();
    mockUseDeliveryScheduleQuery.mockReturnValue({
      data: null,
      isPending: false,
      isError: false,
      error: null,
    });
  });

  it("uses demand ceiling 10 after partial SGP so editor can add tail 2", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("в работе", makeReadiness(), {
        plates: [
          {
            id: 1,
            origin_plate_id: null,
            position_number: 1,
            plate_name: "ПБ 60-12-8п",
            length_m: 6,
            width_m: 1.2,
            load_class: 800,
            qty: 7,
            unit_price: 1,
            discounted_price: 1,
            unit_weight: 1,
            total_weight: 7,
            status: "в производстве",
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseDeliveryScheduleQuery.mockReturnValue({
      data: {
        id: 1,
        kp_id: 42,
        invoice_number: null,
        contract_number: null,
        status: "draft",
        updated_at: "2026-12-01T00:00:00",
        batches: [
          {
            id: 11,
            name: "ранняя",
            deliver_from: "2026-12-05",
            deliver_to: "2026-12-10",
            produce_by: "2026-12-01",
            items: [{ plate_id: 1, qty: 3, plate_name: "ПБ 60-12-8п", changed: false }],
            sort_order: 0,
            status: "green",
            ready_date: null,
            hint: null,
            changed: false,
          },
          {
            id: 12,
            name: "поздняя",
            deliver_from: "2026-12-15",
            deliver_to: "2026-12-18",
            produce_by: "2026-12-12",
            items: [{ plate_id: 1, qty: 5, plate_name: "ПБ 60-12-8п", changed: false }],
            sort_order: 1,
            status: "green",
            ready_date: null,
            hint: null,
            changed: false,
          },
        ],
        positions: [{ id: 1, name: "ПБ 60-12-8п", qty: 10 }],
      },
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "График поставки" }));
    expect(screen.getByTestId("delivery-schedule-dialog")).toHaveTextContent("1:ПБ 60-12-8п:10");
  });

  it("does not show empty schedule positions after full SGP when GET returned composition", () => {
    mockUseArchiveOfferQuery.mockReturnValue({
      data: makeOffer("На СГП", makeReadiness(), {
        plates: [
          {
            position_number: 1,
            plate_name: "ПБ 60-12-8п",
            length_m: 6,
            width_m: 1.2,
            load_class: 800,
            qty: 8,
            unit_price: 1,
            discounted_price: 1,
            unit_weight: 1,
            total_weight: 8,
            status: "выполнено",
          },
        ],
      }),
      isPending: false,
      isError: false,
      error: null,
    });
    mockUseDeliveryScheduleQuery.mockReturnValue({
      data: {
        id: 1,
        kp_id: 42,
        invoice_number: null,
        contract_number: null,
        status: "draft",
        updated_at: "2026-12-01T00:00:00",
        batches: [
          {
            id: 11,
            name: "ранняя",
            deliver_from: "2026-12-05",
            deliver_to: "2026-12-10",
            produce_by: "2026-12-01",
            items: [{ plate_id: 11, qty: 3, plate_name: "ПБ 60-12-8п", changed: true }],
            sort_order: 0,
            status: "green",
            ready_date: null,
            hint: null,
            changed: true,
          },
        ],
        positions: [{ id: 11, name: "ПБ 60-12-8п", qty: 8 }],
      },
      isPending: false,
      isError: false,
      error: null,
    });

    render(<OfferDetailsDrawer open kpId={42} onClose={vi.fn()} />);
    fireEvent.click(screen.getByRole("button", { name: "График поставки" }));
    expect(screen.queryByText("Нет позиций КП с id.")).not.toBeInTheDocument();
    expect(screen.getByTestId("delivery-schedule-dialog")).toHaveTextContent("11:ПБ 60-12-8п:8");
  });
});
