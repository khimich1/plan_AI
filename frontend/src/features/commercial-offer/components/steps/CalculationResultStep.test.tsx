import { cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import type { ComponentProps } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { CalculationResultStep } from "@/features/commercial-offer/components/steps/CalculationResultStep";
import type {
  CommercialDraftDetails,
  CommercialDraftMetadata,
  GuidCheckMissingItem,
  ProductType,
} from "@/features/commercial-offer/types/commercialOffer";

const guidCheckState: { missing: GuidCheckMissingItem[] } = { missing: [] };

vi.mock("@/features/commercial-offer/hooks/useGuidCheckQuery", () => ({
  useGuidCheckQuery: () => ({
    data: { missing: guidCheckState.missing },
    isError: false,
    isLoading: false,
  }),
}));

/**
 * MNA-501 RED tests — Result step: «Тип» column, append CTA, undo/delete, trip cost gate.
 * UI + new step callbacks are intentionally not implemented yet.
 */

type ResultStepAppendHandlers = {
  onAddOtherNomenclature?: () => void;
  onUndoLastBatch?: () => Promise<void> | void;
  onDeleteLine?: (lineId: string) => Promise<void> | void;
  onPileDeliverySubmit?: (payload: {
    pileLogisticsCost?: number;
    pileTripOverrides?: Record<string, number>;
    longPileDelivery?: Record<string, { trip_cost: number }>;
  }) => Promise<void>;
  onDeliverySumSubmit?: (payload: { enabled: boolean; sumRub?: number }) => Promise<void>;
  onSave?: ComponentProps<typeof CalculationResultStep>["onSave"];
  onDiscountSubmit?: ComponentProps<typeof CalculationResultStep>["onDiscountSubmit"];
  onSaveLine?: ComponentProps<typeof CalculationResultStep>["onSaveLine"];
};

const baseWizardState = {
  current_step: "result" as const,
  can_proceed_to: [] as string[],
  next_required_action: "none" as const,
  validation_errors: [] as string[],
};

const baseMetadata = (): CommercialDraftMetadata => ({
  source_type: "text",
  original_text: "",
  ocr_text: "",
  input_text: "",
  accumulated_text: "",
  manager_id: 10,
  manager_name: "Иванов",
  manager_phone: "",
  manager_email: "",
  client_name: "ООО Тест",
  discount_percent: 0,
  conditions_mode: "standard",
  delivery_conditions: "",
  payment_conditions: "",
  warnings: [],
  unparsed_lines: [],
  normalized_text: "",
  normalized_lines: [],
  wide_plate_lines: [],
  dobor_pairs: [],
  diagnostics: [],
  price_rows_count: 0,
  breakdown_tables_count: 0,
  total_sum: 0,
  plate_batches: [],
  product_type: "plates",
  wide_plates_resolved: true,
  last_source_filename: "",
  current_step: "result",
  current_save_mode: null,
  execution_terms: "",
  logistics_cost: 15000,
  append_batches: [],
  resume_kp_id: null,
});

function makeDraft(overrides: Partial<CommercialDraftDetails> = {}): CommercialDraftDetails {
  const { metadata: metaOverrides, wizard_state: wizardOverrides, ...rest } = overrides;
  return {
    draft_id: "draft-result-1",
    order: {},
    optimization: { total_plates: 1, total_cost: 1000 },
    order_data: [
      {
        line_id: "ln1",
        product_type: "plates",
        name: "ПБ 60-12-8п",
        mark: "ПБ 60-12-8п",
        qty: 2,
        unit_price: 10000,
        weight: 1500,
      },
    ],
    files: [],
    saved_offer: null,
    totals: {
      total_qty: 2,
      subtotal: 20000,
      vat_amount: 4000,
      total_with_vat: 24000,
    },
    offer_identity: { offer_number: "КП-1", offer_date: "12.08.2026", file_stem: "kp-1" },
    ...rest,
    metadata: {
      ...baseMetadata(),
      ...metaOverrides,
    },
    wizard_state: {
      ...baseWizardState,
      ...wizardOverrides,
    },
  };
}

function renderResultStep(
  draft: CommercialDraftDetails,
  handlers: ResultStepAppendHandlers = {},
  stepFlags: {
    draftProductType?: ProductType;
    isSimpleKpDraft?: boolean;
    breakdownTables?: ComponentProps<typeof CalculationResultStep>["breakdownTables"];
    isBreakdownLoading?: boolean;
  } = {},
) {
  const onAddOtherNomenclature = handlers.onAddOtherNomenclature ?? vi.fn();
  const onUndoLastBatch = handlers.onUndoLastBatch ?? vi.fn();
  const onDeleteLine = handlers.onDeleteLine ?? vi.fn();
  const onPileDeliverySubmit = handlers.onPileDeliverySubmit ?? vi.fn(async () => undefined);
  const onDeliverySumSubmit = handlers.onDeliverySumSubmit ?? vi.fn(async () => undefined);
  const onLogisticsCostSubmit = vi.fn(async () => undefined);
  const onSave = handlers.onSave ?? vi.fn(async () => undefined);
  const onDiscountSubmit = handlers.onDiscountSubmit ?? vi.fn(async () => undefined);
  const { breakdownTables = [], isBreakdownLoading = false, ...flags } = stepFlags;

  // Cast: MNA-501 will add these props to CalculationResultStep.
  const props = {
    draft,
    breakdownTables,
    isBreakdownLoading,
    errorMessage: null,
    isGeneratingFiles: false,
    isGeneratingSchema: false,
    isSaving: false,
    lastSaveResult: null,
    onBack: vi.fn(),
    onCreateNew: vi.fn(),
    onGenerateFiles: vi.fn(),
    onGenerateSchema: vi.fn(),
    onSave,
    isUpdatingDiscount: false,
    onDiscountSubmit,
    onLogisticsCostSubmit,
    onAddOtherNomenclature,
    onUndoLastBatch,
    onDeleteLine,
    onPileDeliverySubmit,
    onDeliverySumSubmit,
    onSaveLine: handlers.onSaveLine,
    ...flags,
  };

  render(<CalculationResultStep {...(props as ComponentProps<typeof CalculationResultStep>)} />);

  return {
    onAddOtherNomenclature,
    onUndoLastBatch,
    onDeleteLine,
    onLogisticsCostSubmit,
    onPileDeliverySubmit,
    onSave,
    onDiscountSubmit,
  };
}

afterEach(() => {
  cleanup();
  vi.clearAllMocks();
  guidCheckState.missing = [];
});

describe("CalculationResultStep back navigation", () => {
  it("hides Назад when onBack is not provided (no return to input without append)", () => {
    const props = {
      draft: makeDraft(),
      breakdownTables: [],
      isBreakdownLoading: false,
      errorMessage: null,
      isGeneratingFiles: false,
      isGeneratingSchema: false,
      isSaving: false,
      lastSaveResult: null,
      onCreateNew: vi.fn(),
      onGenerateFiles: vi.fn(),
      onGenerateSchema: vi.fn(),
      onSave: vi.fn(async () => undefined),
      isUpdatingDiscount: false,
      onDiscountSubmit: vi.fn(async () => undefined),
      onLogisticsCostSubmit: vi.fn(async () => undefined),
    };
    render(<CalculationResultStep {...(props as ComponentProps<typeof CalculationResultStep>)} />);
    expect(screen.queryByRole("button", { name: "Назад" })).not.toBeInTheDocument();
  });

  it("shows Назад when onBack is provided", () => {
    renderResultStep(makeDraft());
    expect(screen.getByRole("button", { name: "Назад" })).toBeInTheDocument();
  });
});

describe("CalculationResultStep MNA-501 — Тип column", () => {
  it("hides the Тип column for mono one-shot (single type, no append cycles)", () => {
    renderResultStep(
      makeDraft({
        metadata: {
          ...baseMetadata(),
          product_type: "plates",
          append_batches: [{ batch_id: "b1", product_type: "plates", line_ids: ["ln1"] }],
        },
      }),
    );

    expect(screen.queryByRole("columnheader", { name: "Тип" })).not.toBeInTheDocument();
  });

  it("shows the Тип column when order has more than one product type", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_p",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 1,
            unit_price: 10000,
            weight: 800,
          },
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            mark: "С80.30-8",
            concrete_grade: "B25",
            qty: 2,
            unit_price: 5000,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: "piles",
          append_batches: [
            { batch_id: "b1", product_type: "plates", line_ids: ["ln_p"] },
            { batch_id: "b2", product_type: "piles", line_ids: ["ln_s"] },
          ],
        },
      }),
    );

    expect(screen.getByRole("columnheader", { name: "Тип" })).toBeInTheDocument();
  });

  it("shows the Тип column when any append cycle exists beyond the first (append_batches > 1)", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln1",
            product_type: "plates",
            append_batch_id: "b1",
            name: "ПБ 60-12-8п",
            qty: 1,
            unit_price: 10000,
            weight: 800,
          },
          {
            line_id: "ln2",
            product_type: "plates",
            append_batch_id: "b2",
            name: "ПБ 72-12-8п",
            qty: 1,
            unit_price: 12000,
            weight: 900,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: "plates",
          append_batches: [
            { batch_id: "b1", product_type: "plates", line_ids: ["ln1"] },
            { batch_id: "b2", product_type: "plates", line_ids: ["ln2"] },
          ],
        },
      }),
    );

    expect(screen.getByRole("columnheader", { name: "Тип" })).toBeInTheDocument();
  });

  it("renders human-readable type labels in the Тип column for mixed lines", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_p",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 1,
            unit_price: 10000,
            weight: 800,
          },
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            mark: "С80.30-8",
            concrete_grade: "B25",
            qty: 2,
            unit_price: 5000,
          },
        ],
        metadata: {
          ...baseMetadata(),
          append_batches: [
            { batch_id: "b1", product_type: "plates", line_ids: ["ln_p"] },
            { batch_id: "b2", product_type: "piles", line_ids: ["ln_s"] },
          ],
        },
      }),
    );

    const positionsCard = screen.getByRole("heading", { name: "Позиции" }).closest("section");
    expect(positionsCard).not.toBeNull();
    expect(within(positionsCard as HTMLElement).getByText("Плиты")).toBeInTheDocument();
    expect(within(positionsCard as HTMLElement).getByText("Сваи")).toBeInTheDocument();
  });
});

describe("CalculationResultStep MNA-501 — append CTA", () => {
  it("renders CTA «Добавить другое наименование»", () => {
    renderResultStep(makeDraft());

    expect(
      screen.getByRole("button", { name: "Добавить другое наименование" }),
    ).toBeInTheDocument();
  });

  it("calls onAddOtherNomenclature when CTA is clicked", () => {
    const onAddOtherNomenclature = vi.fn();
    renderResultStep(makeDraft(), { onAddOtherNomenclature });

    fireEvent.click(screen.getByRole("button", { name: "Добавить другое наименование" }));

    expect(onAddOtherNomenclature).toHaveBeenCalledOnce();
  });
});

describe("CalculationResultStep MNA-501 — undo last batch / delete line", () => {
  it("shows «Отменить последний заход» when append_batches is non-empty", () => {
    renderResultStep(
      makeDraft({
        metadata: {
          ...baseMetadata(),
          append_batches: [{ batch_id: "b1", product_type: "plates", line_ids: ["ln1"] }],
        },
      }),
    );

    expect(screen.getByRole("button", { name: "Отменить последний заход" })).toBeInTheDocument();
  });

  it("hides «Отменить последний заход» when there are no sealed batches", () => {
    renderResultStep(
      makeDraft({
        metadata: {
          ...baseMetadata(),
          append_batches: [],
        },
      }),
    );

    expect(screen.queryByRole("button", { name: "Отменить последний заход" })).not.toBeInTheDocument();
  });

  it("calls onUndoLastBatch when undo is clicked", async () => {
    const onUndoLastBatch = vi.fn(async () => undefined);
    renderResultStep(
      makeDraft({
        metadata: {
          ...baseMetadata(),
          append_batches: [
            { batch_id: "b1", product_type: "plates", line_ids: ["ln1"] },
            { batch_id: "b2", product_type: "piles", line_ids: ["ln2"] },
          ],
        },
      }),
      { onUndoLastBatch },
    );

    fireEvent.click(screen.getByRole("button", { name: "Отменить последний заход" }));

    expect(onUndoLastBatch).toHaveBeenCalledOnce();
  });

  it("shows a delete control per line with line_id", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_a",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 1,
            unit_price: 10000,
            weight: 800,
          },
          {
            line_id: "ln_b",
            product_type: "plates",
            name: "ПБ 72-12-8п",
            qty: 1,
            unit_price: 12000,
            weight: 900,
          },
        ],
      }),
    );

    expect(screen.getByRole("button", { name: "Удалить строку ln_a" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Удалить строку ln_b" })).toBeInTheDocument();
  });

  it("calls onDeleteLine with line_id when delete is clicked", () => {
    const onDeleteLine = vi.fn(async () => undefined);
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_del",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 1,
            unit_price: 10000,
            weight: 800,
          },
        ],
      }),
      { onDeleteLine },
    );

    fireEvent.click(screen.getByRole("button", { name: "Удалить строку ln_del" }));

    expect(onDeleteLine).toHaveBeenCalledExactlyOnceWith("ln_del");
  });

  it("does not show a button labelled Удалить and shows an edit icon", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_icons",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 1,
            unit_price: 10000,
            weight: 800,
          },
        ],
      }),
    );

    expect(screen.queryByRole("button", { name: "Удалить" })).not.toBeInTheDocument();
    expect(screen.queryByText("Удалить")).not.toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Изменить строку ln_icons" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Удалить строку ln_icons" })).toBeInTheDocument();
  });
});

describe("CalculationResultStep MNA-501 — trip cost gate", () => {
  it("enables trip cost for pile-only offers (writes pile_logistics_cost)", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            mark: "С80.30-8",
            concrete_grade: "B25",
            qty: 4,
            unit_price: 5000,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: "piles",
          logistics_cost: 0,
        },
      }),
      {},
      { draftProductType: "piles", isSimpleKpDraft: true },
    );

    const tripInput = screen.getByPlaceholderText("Стоимость одного рейса");
    expect(tripInput).not.toBeDisabled();
  });

    it("enables trip cost when there is at least one plate line", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_p",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 1,
            unit_price: 10000,
            weight: 800,
          },
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            mark: "С80.30-8",
            concrete_grade: "B25",
            qty: 2,
            unit_price: 5000,
          },
        ],
        metadata: {
          ...baseMetadata(),
          append_batches: [
            { batch_id: "b1", product_type: "plates", line_ids: ["ln_p"] },
            { batch_id: "b2", product_type: "piles", line_ids: ["ln_s"] },
          ],
        },
      }),
    );

    const plateField = screen.getByText("Рейс плит").closest("label");
    expect(plateField).not.toBeNull();
    expect(within(plateField as HTMLElement).getByPlaceholderText("Стоимость одного рейса")).not.toBeDisabled();
  });

  it("shows two trip fields for mixed plates+piles", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_p",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 1,
            unit_price: 10000,
            weight: 800,
          },
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            mark: "С80.30-8",
            concrete_grade: "B25",
            qty: 2,
            unit_price: 5000,
          },
        ],
        metadata: {
          ...baseMetadata(),
          append_batches: [
            { batch_id: "b1", product_type: "plates", line_ids: ["ln_p"] },
            { batch_id: "b2", product_type: "piles", line_ids: ["ln_s"] },
          ],
        },
      }),
    );

    expect(screen.getByText("Рейс плит")).toBeInTheDocument();
    expect(screen.getByText("Рейс свай")).toBeInTheDocument();
  });

  it("asks how many trucks for pending marks and shows trip total only", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_c18",
            product_type: "bridge_piles",
            name: "C18-40T8",
            mark: "C18-40T8",
            qty: 49,
            unit_price: 1000,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: "bridge_piles",
        },
        totals: {
          total_qty: 49,
          subtotal: 0,
          vat_amount: 0,
          total_with_vat: 0,
          pile_delivery_ready: false,
          pile_trips: 0,
          pile_trip_pending_marks: ["C18-40T8"],
        },
      }),
      {},
      { draftProductType: "bridge_piles", isSimpleKpDraft: true },
    );

    expect(
      screen.getByText(/Для C18-40T8 \(49 шт\.\) нет нормы загрузки в справочнике/),
    ).toBeInTheDocument();
    expect(screen.getByPlaceholderText("Машин, шт.")).toBeInTheDocument();
    expect(screen.queryByText(/полных/)).not.toBeInTheDocument();
    expect(screen.queryByText("Рейсов свай")).not.toBeInTheDocument();
  });

  it.each(["fbs", "steps", "marches"] as const)(
    "enables trip cost for %s-only offers",
    (productType) => {
      renderResultStep(
        makeDraft({
          order_data: [
            {
              line_id: "ln_one",
              product_type: productType,
              name: "Марка-1",
              mark: "Марка-1",
              qty: 1,
              unit_price: 1000,
            },
          ],
          metadata: {
            ...baseMetadata(),
            product_type: productType,
          },
        }),
        {},
        { draftProductType: productType, isSimpleKpDraft: true },
      );

      expect(screen.getByPlaceholderText("Стоимость одного рейса")).not.toBeDisabled();
      expect(screen.getByText("Стоимость рейса")).toBeInTheDocument();
    },
  );

  it("shows FBS/LM trips and applies trip cost for a mono-FBS draft", () => {
    const { onLogisticsCostSubmit } = renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_fbs",
            product_type: "fbs",
            name: "ФБС 24.4.6-Т",
            mark: "ФБС 24.4.6-Т",
            qty: 10,
            unit_price: 1200,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: "fbs",
          logistics_cost: 50000,
        },
        totals: {
          total_qty: 10,
          subtotal: 12000,
          vat_amount: 2640,
          total_with_vat: 14640,
          fbs_lm_delivery_ready: true,
          fbs_lm_trips: 2,
          fbs_lm_pending_marks: [],
        },
      }),
      {},
      { draftProductType: "fbs", isSimpleKpDraft: true },
    );

    const tripInput = screen.getByPlaceholderText("Стоимость одного рейса");
    expect(tripInput).not.toBeDisabled();
    expect(screen.getByText("Стоимость рейса")).toBeInTheDocument();
    expect(screen.getByText("Рейсов ФБС/ЛС/ЛМ")).toBeInTheDocument();
    expect(screen.getByText("2")).toBeInTheDocument();
    expect(screen.queryByText("Рейс плит")).not.toBeInTheDocument();
    expect(screen.queryByText("Рейс свай")).not.toBeInTheDocument();

    fireEvent.change(tripInput, { target: { value: "50000" } });
    fireEvent.click(screen.getByRole("button", { name: "OK" }));
    expect(onLogisticsCostSubmit).toHaveBeenCalledWith(50000);
  });

  it("shows pending FBS/LM marks and hides trips when the boiler is not ready", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_ls",
            product_type: "steps",
            name: "ЛС99",
            mark: "ЛС99",
            qty: 4,
            unit_price: 800,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: "steps",
        },
        totals: {
          total_qty: 4,
          subtotal: 3200,
          vat_amount: 704,
          total_with_vat: 3904,
          fbs_lm_delivery_ready: false,
          fbs_lm_trips: 0,
          fbs_lm_pending_marks: ["ЛС99"],
        },
      }),
      {},
      { draftProductType: "steps", isSimpleKpDraft: true },
    );

    expect(screen.getByPlaceholderText("Стоимость одного рейса")).not.toBeDisabled();
    expect(screen.getByText("Нет веса в справочнике — доставка ФБС/ЛС/ЛМ не посчитана")).toBeInTheDocument();
    expect(screen.getAllByText("ЛС99").length).toBeGreaterThan(1);
    expect(screen.queryByText("Рейсов ФБС/ЛС/ЛМ")).not.toBeInTheDocument();
    expect(screen.queryByPlaceholderText("Машин, шт.")).not.toBeInTheDocument();
  });

  it("starts unchecked on a new draft and keeps trip fields", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            mark: "С80.30-8",
            qty: 4,
            unit_price: 5000,
          },
        ],
        metadata: { ...baseMetadata(), product_type: "piles" },
        totals: {
          total_qty: 4,
          subtotal: 20000,
          vat_amount: 4400,
          total_with_vat: 24400,
          pile_trips: 2,
          pile_delivery_ready: true,
        },
      }),
      {},
      { draftProductType: "piles", isSimpleKpDraft: true },
    );

    expect(screen.getByRole("checkbox", { name: "Ввести сумму доставки" })).not.toBeChecked();
    expect(screen.getByText("Стоимость рейса")).toBeInTheDocument();
    expect(screen.getByText("Рейсов свай")).toBeInTheDocument();
  });

  it("hides trip controls and submits the delivery sum", () => {
    const onDeliverySumSubmit = vi.fn(async () => undefined);
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            mark: "С80.30-8",
            qty: 4,
            unit_price: 10000,
          },
        ],
        metadata: { ...baseMetadata(), product_type: "piles", logistics_cost: 5000 },
        totals: {
          total_qty: 4,
          subtotal: 40000,
          vat_amount: 8800,
          total_with_vat: 48800,
          pile_trips: 2,
          pile_delivery_ready: true,
          pile_trip_pending_marks: ["С80.30-8"],
        },
      }),
      { onDeliverySumSubmit },
      { draftProductType: "piles", isSimpleKpDraft: true },
    );

    fireEvent.click(screen.getByRole("checkbox", { name: "Ввести сумму доставки" }));

    expect(screen.queryByText("Стоимость рейса")).not.toBeInTheDocument();
    expect(screen.queryByText("Рейсов свай")).not.toBeInTheDocument();
    expect(screen.queryByPlaceholderText("Машин, шт.")).not.toBeInTheDocument();

    const sumInput = screen.getByPlaceholderText("Сумма на весь заказ");
    fireEvent.change(sumInput, { target: { value: "" } });
    fireEvent.click(screen.getByRole("button", { name: "OK" }));
    expect(onDeliverySumSubmit).not.toHaveBeenCalled();

    fireEvent.change(sumInput, { target: { value: "-1" } });
    fireEvent.click(screen.getByRole("button", { name: "OK" }));
    expect(onDeliverySumSubmit).not.toHaveBeenCalled();

    fireEvent.change(sumInput, { target: { value: "500000" } });
    fireEvent.click(screen.getByRole("button", { name: "OK" }));
    expect(onDeliverySumSubmit).toHaveBeenCalledWith({ enabled: true, sumRub: 500000 });
  });

  it("shows a saved sum inside the total and restores trip fields without wiping it", () => {
    const onDeliverySumSubmit = vi.fn(async () => undefined);
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            qty: 1,
            unit_price: 10000,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: "piles",
          delivery_sum_enabled: true,
          delivery_sum_rub: 500000,
        },
        totals: {
          total_qty: 1,
          subtotal: 10000,
          vat_amount: 2200,
          total_with_vat: 510000,
          pile_trips: 1,
          pile_delivery_ready: true,
        },
      }),
      { onDeliverySumSubmit },
      { draftProductType: "piles", isSimpleKpDraft: true },
    );

    expect(screen.getByRole("checkbox", { name: "Ввести сумму доставки" })).toBeChecked();
    expect(screen.queryByText("Рейсов свай")).not.toBeInTheDocument();
    expect(document.body.textContent?.replace(/\s/g, "")).toContain("510000");
    expect(screen.getByPlaceholderText("Сумма на весь заказ")).toHaveValue("500000");

    fireEvent.click(screen.getByRole("checkbox", { name: "Ввести сумму доставки" }));

    expect(screen.getByText("Стоимость рейса")).toBeInTheDocument();
    expect(screen.getByText("Рейсов свай")).toBeInTheDocument();
    expect(onDeliverySumSubmit).toHaveBeenCalledWith({ enabled: false });
    expect(onDeliverySumSubmit).not.toHaveBeenCalledWith(
      expect.objectContaining({ sumRub: 0 }),
    );
  });
});

describe("CalculationResultStep unparsed UX", () => {
  it("does not add a dead unparsed-lines warning and still shows other warnings", () => {
    renderResultStep(
      makeDraft({
        metadata: {
          ...baseMetadata(),
          unparsed_lines: ["xyz-not-a-plate (пропущено: не совпал формат строки)"],
          warnings: [
            "Не удалось распознать строк: 1",
            "Строки формата «длина×ширина×толщина» (мм), например «3880x1200x220»: нагрузка принята 8п по умолчанию. Проверьте нагрузку перед отправкой КП.",
          ],
        },
      }),
    );

    expect(screen.queryByText(/Строки, не попавшие в расчёт/)).not.toBeInTheDocument();
    expect(screen.queryByText(/Не удалось распознать строк: 1/)).not.toBeInTheDocument();
    expect(screen.getByText(/нагрузка принята 8п по умолчанию/)).toBeInTheDocument();
  });
});

describe("CalculationResultStep discounted line prices", () => {
  it("shows unit price and sum with discount applied", () => {
    renderResultStep(
      makeDraft({
        metadata: {
          ...baseMetadata(),
          discount_percent: 10,
        },
        order_data: [
          {
            line_id: "ln1",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            mark: "ПБ 60-12-8п",
            qty: 2,
            unit_price: 10000,
            weight: 1500,
          },
        ],
      }),
    );

    const table = screen.getByRole("table");
    expect(within(table).getByText("9 000")).toBeInTheDocument();
    expect(within(table).getByText("18 000")).toBeInTheDocument();
    expect(within(table).queryByText("10 000")).not.toBeInTheDocument();
    expect(within(table).queryByText("20 000")).not.toBeInTheDocument();
  });
});

describe("CalculationResultStep breakdown availability after invalidate", () => {
  it("keeps plate breakdown link when draft count is 0 but query tables are present", () => {
    renderResultStep(
      makeDraft({
        metadata: {
          ...baseMetadata(),
          breakdown_tables_count: 0,
        },
        order_data: [
          {
            line_id: "ln1",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            mark: "ПБ 60-12-8п",
            qty: 2,
            unit_price: 10000,
            weight: 1500,
          },
        ],
      }),
      {},
      {
        breakdownTables: [
          {
            name: "ПБ 60-12-8п",
            rows: [["Итого", "", "10000"]],
          },
        ],
      },
    );

    expect(screen.getByTitle("Показать детальную разбивку цены")).toBeInTheDocument();
  });

  it("does not show breakdown link when count is 0 and query tables are empty", () => {
    renderResultStep(
      makeDraft({
        metadata: {
          ...baseMetadata(),
          breakdown_tables_count: 0,
        },
      }),
    );

    expect(screen.queryByTitle("Показать детальную разбивку цены")).not.toBeInTheDocument();
    expect(screen.getByText("ПБ 60-12-8п")).toBeInTheDocument();
  });
});

describe("CalculationResultStep tracks estimate", () => {
  it("shows ~N дорожек for plate KP from length_m × qty", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln1",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 20,
            unit_price: 10000,
            weight: 1500,
            length_m: 6.0,
          },
        ],
      }),
    );

    const estimate = screen.getByTestId("result-tracks-estimate");
    // 20 × 6.0 м = 120 м → ceil(120/101) = 2
    expect(estimate).toHaveTextContent("~2 дорожек");
  });

  it("counts only plate lines in a mixed offer", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_p",
            product_type: "plates",
            name: "ПБ 60-12-8п",
            qty: 20,
            unit_price: 10000,
            weight: 800,
            length_m: 6.0,
          },
          {
            line_id: "ln_s",
            product_type: "piles",
            name: "С80.30-8",
            mark: "С80.30-8",
            qty: 50,
            unit_price: 5000,
            length_m: 8.0,
          },
        ],
      }),
    );

    expect(screen.getByTestId("result-tracks-estimate")).toHaveTextContent("~2 дорожек");
  });

  it.each([
    {
      flag: "isPileDraft" as const,
      productType: "piles",
      name: "С80.30-8",
    },
    {
      flag: "isStepDraft" as const,
      productType: "steps",
      name: "ЛС-12",
    },
    {
      flag: "isFbsDraft" as const,
      productType: "fbs",
      name: "ФБС 24-3-6",
    },
  ])("hides tracks estimate for $productType", ({ flag, productType, name }) => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_simple",
            product_type: productType,
            name,
            mark: name,
            qty: 10,
            unit_price: 1000,
            length_m: 8.0,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: productType as CommercialDraftMetadata["product_type"],
        },
      }),
      {},
      { [flag]: true, isSimpleKpDraft: true },
    );

    expect(screen.queryByTestId("result-tracks-estimate")).not.toBeInTheDocument();
    expect(screen.queryByText(/дорожек/)).not.toBeInTheDocument();
  });
});

describe("CalculationResultStep oneoff label", () => {
  it("shows договорная on oneoff lines and has no Прайс button", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln_oneoff",
            product_type: "piles",
            name: "C110.30-6",
            mark: "C110.30-6",
            concrete_grade: "B25",
            qty: 2,
            unit_price: 27585.43,
            price_source: "oneoff",
          },
          {
            line_id: "ln_catalog",
            product_type: "piles",
            name: "С110.30-9",
            mark: "С110.30-9",
            concrete_grade: "B25",
            qty: 1,
            unit_price: 27000,
          },
        ],
        metadata: {
          ...baseMetadata(),
          product_type: "piles",
        },
      }),
      {},
      { draftProductType: "piles", isSimpleKpDraft: true },
    );

    expect(screen.getByText("договорная")).toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Прайс" })).not.toBeInTheDocument();
  });
});

describe("CalculationResultStep GUID warning", () => {
  it("shows warning Alert with marks when guid-check has holes", () => {
    guidCheckState.missing = [
      {
        product_kind: "pile",
        mark: "С70.35-9у",
        reason: "нет GUID 1С",
        action_hint: "заведите карточку в 1С и загрузите отчёт",
      },
    ];
    renderResultStep(makeDraft());
    const alert = screen.getByTestId("guid-missing-alert");
    expect(alert).toHaveTextContent("Счёт в 1С не уйдёт");
    expect(alert).toHaveTextContent("экономист будет уведомлён при сохранении в архив");
    expect(alert).toHaveTextContent("С70.35-9у");
    expect(screen.getByRole("button", { name: "В архив" })).toBeEnabled();
  });

  it("offers a collapsed explain panel for each missing mark inside the warning", () => {
    guidCheckState.missing = [
      {
        product_kind: "pile",
        mark: "С70.35-9у",
        reason: "нет GUID 1С",
        action_hint: "заведите карточку в 1С и загрузите отчёт",
      },
    ];
    renderResultStep(makeDraft());
    const alert = screen.getByTestId("guid-missing-alert");
    const toggle = within(alert).getByRole("button", { name: /Почему нет номера/ });
    expect(toggle).toHaveAttribute("aria-expanded", "false");
    expect(alert).toHaveTextContent("Счёт в 1С не уйдёт");
  });

  it("hides GUID Alert when there are no missing marks", () => {
    guidCheckState.missing = [];
    renderResultStep(makeDraft());
    expect(screen.queryByTestId("guid-missing-alert")).not.toBeInTheDocument();
  });
});

describe("CalculationResultStep concrete spec", () => {
  it("shows the saved pile pair and a dash for an empty snapshot", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln1",
            product_type: "piles",
            name: "С110.35-12",
            mark: "С110.35-12",
            concrete_grade: "B25",
            qty: 2,
            unit_price: 1000,
            frost_resistance: "F200",
            waterproofness: "W8",
            concrete_aggregate: "granite",
            concrete_spec_source: "table",
          },
          {
            line_id: "ln2",
            product_type: "piles",
            name: "С80.30",
            mark: "С80.30",
            concrete_grade: "B25",
            qty: 1,
            unit_price: 1000,
          },
        ],
        metadata: { ...baseMetadata(), product_type: "piles" },
      }),
    );

    const headers = screen.getAllByRole("columnheader").map((cell) => cell.textContent);
    expect(headers.indexOf("F / W")).toBe(headers.indexOf("Класс") + 1);
    expect(screen.getByText("F200 · W8")).toBeInTheDocument();
    const emptyRow = screen.getByText("С80.30").closest("tr");
    expect(emptyRow).not.toBeNull();
    expect(within(emptyRow as HTMLElement).getByText("—")).toBeInTheDocument();
    expect(screen.queryByRole("combobox", { name: /F \/ W/ })).not.toBeInTheDocument();
  });

  it("shows a plate pair without a concrete grade column", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln-plate",
            product_type: "plates",
            name: "Плиты ПБ 78-12-8п",
            qty: 1,
            unit_price: 1000,
            weight: 500,
            concrete_grade: "М500",
            frost_resistance: "F300",
            waterproofness: "W12",
            concrete_aggregate: "granite",
            concrete_spec_source: "table",
          },
        ],
        metadata: { ...baseMetadata(), product_type: "plates" },
      }),
    );

    expect(screen.getByRole("columnheader", { name: "F / W" })).toBeInTheDocument();
    expect(screen.queryByRole("columnheader", { name: "Класс" })).not.toBeInTheDocument();
    expect(screen.getByText("F300 · W12")).toBeInTheDocument();
  });

  it("does not add the column for steps", () => {
    renderResultStep(
      makeDraft({
        order_data: [
          {
            line_id: "ln-step",
            product_type: "steps",
            name: "ЛС11",
            mark: "ЛС11",
            qty: 2,
            unit_price: 1000,
          },
        ],
        metadata: { ...baseMetadata(), product_type: "steps" },
      }),
    );

    expect(screen.queryByRole("columnheader", { name: "F / W" })).not.toBeInTheDocument();
  });
});

describe("CalculationResultStep long pile delivery", () => {
  const pileLine = (mark: string, qty: number) => ({
    line_id: mark,
    product_type: "piles" as const,
    name: mark,
    mark,
    qty,
    unit_price: 1000,
  });

  it("does not show length tariffs when every pile is 13 m or shorter", () => {
    renderResultStep(
      makeDraft({
        order_data: [pileLine("С100.35", 6)],
        metadata: { ...baseMetadata(), product_type: "piles" },
        totals: { pile_trips: 1, pile_delivery_ready: true, long_pile_lengths: [] },
      }),
    );

    expect(screen.queryByText(/Тариф рейса/)).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Применить тарифы" })).not.toBeInTheDocument();
  });

  it("shows the 15 m tariff and trip count without a truck question", () => {
    renderResultStep(
      makeDraft({
        order_data: [pileLine("С150.35", 5)],
        metadata: { ...baseMetadata(), product_type: "piles", long_pile_delivery_enabled: true },
        totals: {
          pile_trips: 0,
          pile_delivery_ready: true,
          long_pile_lengths: [
            {
              length_key: 150,
              trips: 2,
              trip_cost: null,
              pending_marks: [],
              ready: false,
              amount: 0,
              qty: 5,
            },
          ],
          long_pile_pending_marks: [],
        },
      }),
    );

    expect(screen.getByLabelText("Тариф рейса 15,0 м")).toBeInTheDocument();
    expect(screen.getByText("Рейсов 15,0 м: 2")).toBeInTheDocument();
    expect(screen.queryByText(/Сколько машин нужно/)).not.toBeInTheDocument();
  });

  it("asks for trucks on С160.35-12 and writes N into pile_trip_overrides", async () => {
    const onPileDeliverySubmit = vi.fn(async () => undefined);
    renderResultStep(
      makeDraft({
        order_data: [pileLine("С160.35-12", 4)],
        metadata: { ...baseMetadata(), product_type: "piles", long_pile_delivery_enabled: true },
        totals: {
          long_pile_lengths: [
            {
              length_key: 160,
              trips: 0,
              trip_cost: null,
              pending_marks: ["С160.35-12"],
              ready: false,
              amount: 0,
              qty: 4,
            },
          ],
          long_pile_pending_marks: ["С160.35-12"],
        },
      }),
      { onPileDeliverySubmit },
    );

    expect(
      screen.getByText("Для С160.35-12 (4 шт.) нет нормы загрузки в справочнике. Сколько машин нужно?"),
    ).toBeInTheDocument();
    fireEvent.change(screen.getByPlaceholderText("Машин, шт."), { target: { value: "2" } });
    fireEvent.click(screen.getByRole("button", { name: "Применить число машин" }));

    expect(onPileDeliverySubmit).toHaveBeenCalledWith({
      pileTripOverrides: { "С160.35-12": 2 },
    });
  });

  it("omits an empty length tariff so the filled neighbor is not replaced by zero", () => {
    const onPileDeliverySubmit = vi.fn(async () => undefined);
    renderResultStep(
      makeDraft({
        order_data: [pileLine("С140.35", 4), pileLine("С160.35", 2)],
        metadata: { ...baseMetadata(), product_type: "piles", long_pile_delivery_enabled: true },
        totals: {
          long_pile_lengths: [
            {
              length_key: 140,
              trips: 1,
              trip_cost: null,
              pending_marks: [],
              ready: false,
              amount: 0,
              qty: 4,
            },
            {
              length_key: 160,
              trips: 1,
              trip_cost: null,
              pending_marks: [],
              ready: false,
              amount: 0,
              qty: 2,
            },
          ],
        },
      }),
      { onPileDeliverySubmit },
    );

    fireEvent.change(screen.getByLabelText("Тариф рейса 14,0 м"), { target: { value: "5000" } });
    fireEvent.click(screen.getByRole("button", { name: "Применить тарифы" }));

    expect(onPileDeliverySubmit).toHaveBeenCalledWith({
      longPileDelivery: { "140": { trip_cost: 5000 } },
    });
    const payload = onPileDeliverySubmit.mock.calls[0][0].longPileDelivery ?? {};
    expect(payload["160"]).toBeUndefined();
    expect(JSON.stringify(payload)).not.toContain('"trip_cost":0');
  });
});

const archiveSavePayload = { mode: "archive" as const, executionTermsInput: "" };

function discountInput(): HTMLInputElement {
  return screen.getByPlaceholderText("Например, 5") as HTMLInputElement;
}

function deferredDiscountSubmit() {
  let release: () => void = () => {};
  const onDiscountSubmit = vi.fn(
    () =>
      new Promise<void>((resolve) => {
        release = resolve;
      }),
  );
  return { onDiscountSubmit, release: () => release() };
}

describe("CalculationResultStep discount on save", () => {
  const resumeDraft = () =>
    makeDraft({
      metadata: { ...baseMetadata(), resume_kp_id: 268 },
    });

  it("applies 23% before «Сохранить изменения» and saves only after the discount request succeeds", async () => {
    const { onDiscountSubmit, release } = deferredDiscountSubmit();
    const onSave = vi.fn(async () => undefined);
    renderResultStep(resumeDraft(), { onSave, onDiscountSubmit });

    fireEvent.change(discountInput(), { target: { value: "23" } });
    fireEvent.click(screen.getByRole("button", { name: "Сохранить изменения" }));

    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
    expect(onDiscountSubmit).toHaveBeenCalledExactlyOnceWith(23);
    expect(onSave).not.toHaveBeenCalled();

    release();

    await waitFor(() => {
      expect(onSave).toHaveBeenCalledExactlyOnceWith(archiveSavePayload);
    });
    expect(onDiscountSubmit.mock.invocationCallOrder[0]).toBeLessThan(onSave.mock.invocationCallOrder[0]);
  });

  it("applies 23% immediately without a confirmation dialog", async () => {
    const onSave = vi.fn(async () => undefined);
    const onDiscountSubmit = vi.fn(async () => undefined);
    renderResultStep(resumeDraft(), { onSave, onDiscountSubmit });

    fireEvent.change(discountInput(), { target: { value: "23" } });
    fireEvent.click(screen.getByRole("button", { name: "Применить скидку" }));

    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
    await waitFor(() => {
      expect(onDiscountSubmit).toHaveBeenCalledExactlyOnceWith(23);
    });
    expect(onSave).not.toHaveBeenCalled();
  });

  it("archives 23% immediately without a confirmation dialog", async () => {
    const onSave = vi.fn(async () => undefined);
    const onDiscountSubmit = vi.fn(async () => undefined);
    renderResultStep(makeDraft(), { onSave, onDiscountSubmit });

    fireEvent.change(discountInput(), { target: { value: "23" } });
    fireEvent.click(screen.getByRole("button", { name: "В архив" }));

    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
    await waitFor(() => {
      expect(onDiscountSubmit).toHaveBeenCalledExactlyOnceWith(23);
    });
    await waitFor(() => {
      expect(onSave).toHaveBeenCalledExactlyOnceWith(archiveSavePayload);
    });
  });

  it("applies 5% without a confirmation dialog and then archives", async () => {
    const { onDiscountSubmit, release } = deferredDiscountSubmit();
    const onSave = vi.fn(async () => undefined);
    renderResultStep(makeDraft(), { onSave, onDiscountSubmit });

    fireEvent.change(discountInput(), { target: { value: "5" } });
    fireEvent.click(screen.getByRole("button", { name: "В архив" }));

    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
    expect(onDiscountSubmit).toHaveBeenCalledExactlyOnceWith(5);
    expect(onSave).not.toHaveBeenCalled();

    release();

    await waitFor(() => {
      expect(onSave).toHaveBeenCalledExactlyOnceWith(archiveSavePayload);
    });
    expect(onDiscountSubmit.mock.invocationCallOrder[0]).toBeLessThan(onSave.mock.invocationCallOrder[0]);
  });

  it("saves «Сохранить изменения» immediately when the discount field already matches the draft", () => {
    const onSave = vi.fn(async () => undefined);
    const onDiscountSubmit = vi.fn(async () => undefined);
    renderResultStep(
      makeDraft({
        metadata: { ...baseMetadata(), resume_kp_id: 268, discount_percent: 5 },
      }),
      { onSave, onDiscountSubmit },
    );

    fireEvent.click(screen.getByRole("button", { name: "Сохранить изменения" }));

    expect(onSave).toHaveBeenCalledExactlyOnceWith(archiveSavePayload);
    expect(onDiscountSubmit).not.toHaveBeenCalled();
    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
  });

  it("does not save when applying the typed discount fails", async () => {
    const onSave = vi.fn(async () => undefined);
    const onDiscountSubmit = vi
      .fn<(discountPercent: number) => Promise<void>>()
      .mockRejectedValueOnce(new Error("meta failed"))
      .mockResolvedValueOnce(undefined);
    renderResultStep(makeDraft(), { onSave, onDiscountSubmit });

    fireEvent.change(discountInput(), { target: { value: "5" } });
    fireEvent.click(screen.getByRole("button", { name: "В архив" }));

    await waitFor(() => {
      expect(onDiscountSubmit).toHaveBeenCalledExactlyOnceWith(5);
    });
    expect(onSave).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole("button", { name: "Применить скидку" }));

    await waitFor(() => {
      expect(onDiscountSubmit).toHaveBeenCalledTimes(2);
    });
    expect(onDiscountSubmit).toHaveBeenLastCalledWith(5);
    expect(onSave).not.toHaveBeenCalled();
  });

  it("keeps discount validation at -100..100 and does not save an out-of-range value", async () => {
    const onSave = vi.fn(async () => undefined);
    const onDiscountSubmit = vi.fn(async () => undefined);
    renderResultStep(makeDraft(), { onSave, onDiscountSubmit });

    fireEvent.change(discountInput(), { target: { value: "101" } });
    fireEvent.click(screen.getByRole("button", { name: "В архив" }));

    expect(screen.getByText("Скидка должна быть числом от -100 до 100.")).toBeInTheDocument();
    expect(onDiscountSubmit).not.toHaveBeenCalled();
    expect(onSave).not.toHaveBeenCalled();

    fireEvent.change(discountInput(), { target: { value: "-100.01" } });
    fireEvent.click(screen.getByRole("button", { name: "Применить скидку" }));

    expect(onDiscountSubmit).not.toHaveBeenCalled();
    expect(onSave).not.toHaveBeenCalled();

    fireEvent.change(discountInput(), { target: { value: "-5" } });
    fireEvent.click(screen.getByRole("button", { name: "Применить скидку" }));

    await waitFor(() => {
      expect(onDiscountSubmit).toHaveBeenCalledExactlyOnceWith(-5);
    });
    expect(onSave).not.toHaveBeenCalled();
  });

  it("saves the discount filled by the target-sum field without a separate sum request", async () => {
    const onSave = vi.fn(async () => undefined);
    const onDiscountSubmit = vi.fn(async () => undefined);
    renderResultStep(makeDraft(), { onSave, onDiscountSubmit });

    fireEvent.change(screen.getByLabelText("Целевая сумма (₽)"), { target: { value: "23000" } });
    const typedDiscount = Number(discountInput().value.replace(",", "."));
    expect(typedDiscount).toBeGreaterThan(0);
    expect(typedDiscount).toBeLessThanOrEqual(16);

    fireEvent.click(screen.getByRole("button", { name: "В архив" }));

    await waitFor(() => {
      expect(onDiscountSubmit).toHaveBeenCalledExactlyOnceWith(typedDiscount);
    });
    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
    await waitFor(() => {
      expect(onSave).toHaveBeenCalledExactlyOnceWith(archiveSavePayload);
    });
  });

  it("fills one negative percent when the target is 250000 on a 235523 base", () => {
    renderResultStep(
      makeDraft({
        metadata: { ...baseMetadata(), discount_percent: 0, logistics_cost: 0 },
        order_data: [
          { line_id: "a", product_type: "plates", name: "ПБ 78-12-8п", qty: 2, unit_price: 31517 },
          { line_id: "b", product_type: "plates", name: "ПБ 71-12-8п", qty: 3, unit_price: 25851 },
          { line_id: "c", product_type: "plates", name: "ПБ 66-12-8п", qty: 4, unit_price: 23734 },
        ],
        totals: { total_qty: 9, subtotal: 235523, vat_amount: 0, total_with_vat: 235523 },
      }),
    );

    fireEvent.change(screen.getByLabelText("Целевая сумма (₽)"), { target: { value: "250000" } });
    const typed = Number(discountInput().value.replace(",", "."));
    expect(typed).toBeLessThan(0);
    expect(typed).toBeGreaterThanOrEqual(-100);
    expect(typed).toBeCloseTo(-6.14674575, 5);
  });

  it("applies a header discount and a target sum when line percents differ", async () => {
    const onDiscountSubmit = vi.fn(async () => undefined);
    renderResultStep(
      makeDraft({
        metadata: { ...baseMetadata(), discount_percent: 0, logistics_cost: 0 },
        order_data: [
          {
            line_id: "a",
            product_type: "plates",
            name: "ПБ 78-12-8п",
            qty: 2,
            unit_price: 31517,
            discount_percent: 10,
          },
          {
            line_id: "b",
            product_type: "plates",
            name: "ПБ 71-12-8п",
            qty: 3,
            unit_price: 25851,
            discount_percent: 0,
          },
          {
            line_id: "c",
            product_type: "plates",
            name: "ПБ 66-12-8п",
            qty: 4,
            unit_price: 23734,
            discount_percent: -5,
          },
        ],
        totals: { total_qty: 9, subtotal: 233966.4, vat_amount: 0, total_with_vat: 233966.4 },
      }),
      { onDiscountSubmit },
    );

    const deliveryError = "Не удалось определить стоимость доставки для расчёта целевой суммы.";
    expect(screen.getByLabelText("Целевая сумма (₽)")).toHaveValue("233966,4");

    fireEvent.change(discountInput(), { target: { value: "5" } });
    fireEvent.click(screen.getByRole("button", { name: "Применить скидку" }));

    expect(screen.queryByText(deliveryError)).not.toBeInTheDocument();
    await waitFor(() => {
      expect(onDiscountSubmit).toHaveBeenCalledExactlyOnceWith(5);
    });

    expect(screen.getByRole("button", { name: "Применить сумму" })).toBeEnabled();
    fireEvent.change(screen.getByLabelText("Целевая сумма (₽)"), { target: { value: "250000" } });
    fireEvent.click(screen.getByRole("button", { name: "Применить сумму" }));

    expect(screen.queryByText(deliveryError)).not.toBeInTheDocument();
    await waitFor(() => {
      expect(onDiscountSubmit).toHaveBeenCalledTimes(2);
    });
    expect(onDiscountSubmit.mock.calls[1]?.[0]).toBeCloseTo(-6.14674575, 5);
  });
});

describe("CalculationResultStep line discount column", () => {
  it("shows Скидка, % for plates, graded marks and steps", () => {
    renderResultStep(makeDraft());
    expect(screen.getByRole("columnheader", { name: "Скидка, %" })).toBeInTheDocument();
    cleanup();

    renderResultStep(
      makeDraft({
        metadata: { ...baseMetadata(), product_type: "piles" },
        order_data: [
          {
            line_id: "pile-1",
            product_type: "piles",
            name: "С110.30",
            mark: "С110.30",
            concrete_grade: "B25",
            qty: 1,
            unit_price: 1000,
          },
        ],
      }),
    );
    expect(screen.getByRole("columnheader", { name: "Скидка, %" })).toBeInTheDocument();
    expect(screen.getByRole("columnheader", { name: "Класс" })).toBeInTheDocument();
    cleanup();

    renderResultStep(
      makeDraft({
        metadata: { ...baseMetadata(), product_type: "steps" },
        order_data: [
          {
            line_id: "step-1",
            product_type: "steps",
            name: "ЛС11",
            mark: "ЛС11",
            qty: 2,
            unit_price: 1000,
          },
        ],
      }),
    );
    expect(screen.getByRole("columnheader", { name: "Скидка, %" })).toBeInTheDocument();
    expect(screen.queryByRole("columnheader", { name: "Класс" })).not.toBeInTheDocument();
  });

  it("saves one line percent and shows that line's price", () => {
    const onSaveLine = vi.fn();
    renderResultStep(
      makeDraft({
        metadata: { ...baseMetadata(), discount_percent: 10 },
        order_data: [
          {
            line_id: "ln1",
            product_type: "plates",
            name: "ПБ 66-12-8п",
            qty: 4,
            unit_price: 23734,
            discount_percent: -5,
          },
        ],
      }),
      { onSaveLine },
    );

    expect(screen.getByText("99 682,8")).toBeInTheDocument();
    fireEvent.change(screen.getByLabelText("Скидка строки ln1"), { target: { value: "4" } });
    fireEvent.blur(screen.getByLabelText("Скидка строки ln1"));
    expect(onSaveLine).toHaveBeenCalledWith("ln1", { discountPercent: 4 });
  });
});
