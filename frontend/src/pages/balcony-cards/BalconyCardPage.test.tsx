import { cleanup, fireEvent, render, screen, waitFor } from "@testing-library/react";
import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import { MemoryRouter, Route, Routes } from "react-router";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { Mock } from "vitest";
import { httpClient } from "@/shared/api/httpClient";
import { BalconyCardPage } from "@/pages/balcony-cards/BalconyCardPage";

const mockUseAuth = vi.fn();

vi.mock("@/features/auth/model/AuthProvider", () => ({
  useAuth: () => mockUseAuth(),
}));

vi.mock("@/shared/api/httpClient", () => ({
  httpClient: {
    get: vi.fn(),
    post: vi.fn(),
    patch: vi.fn(),
    download: vi.fn(),
    delete: vi.fn(),
  },
}));

const mockGet = httpClient.get as unknown as Mock;
const mockPost = httpClient.post as unknown as Mock;

const emptyDraft = {
  items: [],
  flags: [],
  steel_grid: null,
  spec_grid: null,
  composition_unchanged: true,
  crop_ids: [],
};

const emptyLayout = {
  pages: [],
  crops: [],
  composition_unchanged: true,
};

const mockCardGets = (payload: unknown) => {
  mockGet.mockImplementation((url: string) => {
    if (String(url).includes("/crops")) {
      return Promise.resolve([]);
    }
    if (String(url).includes("/ocr-draft")) {
      return Promise.resolve(emptyDraft);
    }
    if (String(url).includes("/pdf-layout")) {
      return Promise.resolve(emptyLayout);
    }
    return Promise.resolve(payload);
  });
};

const card = {
  id: 3,
  title: "МКД11",
  customer_name: "Клиент",
  comment: null,
  amo_deal_id: "100",
  status: "draft",
  concrete_class: "30Г",
  concrete_label: "Бетон В30 F200 W6",
  drawing_filename: "kit.pdf",
  has_drawing: true,
  created_by: 2,
  updated_by: 1,
  created_at: "2026-12-22T12:00:00",
  updated_at: "2026-12-22T12:00:00",
  qty_sum: 6,
  items: [
    {
      id: 1,
      sort_order: 1,
      mark_name: "БП-1-1",
      qty: 6,
      concrete_m3: 0.58,
      qty_by_row: { "15": 2.36, "25": 6.94, "26": 11.8, "27": 93.44, "30": 18.4 },
    },
  ],
  embeds: [],
};

const renderPage = () => {
  const client = new QueryClient({ defaultOptions: { queries: { retry: false } } });
  const view = render(
    <QueryClientProvider client={client}>
      <MemoryRouter initialEntries={["/balcony-cards/3"]}>
        <Routes>
          <Route path="/balcony-cards/:id" element={<BalconyCardPage />} />
        </Routes>
      </MemoryRouter>
    </QueryClientProvider>,
  );
  return { client, ...view };
};

describe("BalconyCardPage", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("hides composition save from manager and shows steel sum", async () => {
    mockUseAuth.mockReturnValue({ user: { id: 2, role: "manager", username: "manager" } });
    mockCardGets(card);
    renderPage();
    expect(await screen.findByDisplayValue("БП-1-1")).toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Сохранить состав" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Распознать кропы" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Разметить и нарезать PDF" })).not.toBeInTheDocument();
    expect(screen.queryByLabelText("Кроп спецификации")).not.toBeInTheDocument();
    expect(screen.getByText(/Сумма арматуры:/)).toBeInTheDocument();
    expect(screen.getByText(/132.94 кг/)).toBeInTheDocument();
  });

  it("shows composition save for admin", async () => {
    mockUseAuth.mockReturnValue({ user: { id: 1, role: "admin", username: "admin" } });
    mockCardGets(card);
    renderPage();
    expect(await screen.findByRole("button", { name: "Сохранить состав" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "На проверку" })).toBeInTheDocument();
    expect(screen.getByLabelText("Название комплекта")).toHaveValue("МКД11");
    expect(screen.getByLabelText("Кроп спецификации")).toBeInTheDocument();
    expect(screen.getByLabelText("Кроп ведомости стали")).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Распознать кропы" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Разметить и нарезать PDF" })).toBeInTheDocument();
  });

  it("keeps unsaved composition when updated_at changes", async () => {
    mockUseAuth.mockReturnValue({ user: { id: 1, role: "admin", username: "admin" } });
    mockCardGets(card);
    const { client } = renderPage();
    const markInput = await screen.findByDisplayValue("БП-1-1");
    fireEvent.change(markInput, { target: { value: "Несохранено" } });
    mockCardGets({
      ...card,
      updated_at: "2026-12-22T13:00:00",
      drawing_filename: "replaced.pdf",
    });
    await client.invalidateQueries();
    await waitFor(() => {
      expect(screen.getByText(/replaced\.pdf/)).toBeInTheDocument();
    });
    expect(screen.getByDisplayValue("Несохранено")).toBeInTheDocument();
  });

  it("warns that replacing PDF on a confirmed card returns it to draft", async () => {
    mockUseAuth.mockReturnValue({ user: { id: 1, role: "admin", username: "admin" } });
    mockCardGets({ ...card, status: "confirmed" });
    renderPage();
    expect(await screen.findByText("Замена PDF вернёт карточку в черновик.")).toBeInTheDocument();
  });

  it("shows OCR flags for admin and applies draft only after the explicit button", async () => {
    mockUseAuth.mockReturnValue({ user: { id: 1, role: "admin", username: "admin" } });
    mockGet.mockImplementation((url: string) => {
      if (String(url).includes("/crops")) {
        return Promise.resolve([
          {
            id: 9,
            kind: "spec",
            mark_hint: "БП-1-1",
            filename: "spec.png",
            content_type: "image/png",
            created_at: "2026-12-22T12:00:00",
          },
        ]);
      }
      if (String(url).includes("/pdf-layout")) {
        return Promise.resolve(emptyLayout);
      }
      if (String(url).includes("/ocr-draft")) {
        return Promise.resolve({
          items: [
            {
              mark_name: "БП-1-1",
              concrete_m3: 0.58,
              qty_by_row: { "15": 2.36, "26": 11.8 },
              suggested_qty_by_row: { "25": 6.94 },
              mass_kg_ocr: 14.5,
            },
          ],
          flags: [
            {
              code: "mass_mismatch",
              message: "Масса с чертежа не сходится с объёмом × 2500. В состав не записывается.",
              suggested_value: 1450,
              details: {},
            },
            {
              code: "empty_diameter",
              message: "Заголовок диаметра пустой.",
              suggested_value: { diameter_mm: 8, qty: 6.94 },
              details: {},
            },
            {
              code: "header_total",
              message: "Итог арматуры стоит в шапке, ячейка данных пустая.",
              suggested_value: 132.7,
              details: {},
            },
            {
              code: "source_conflict",
              message: "Закладные в ведомости и спецификации расходятся. Сторона не выбирается.",
              suggested_value: null,
              details: { steel_kg: 26, spec_kg: 35.56 },
            },
          ],
          steel_grid: null,
          spec_grid: null,
          composition_unchanged: true,
          crop_ids: [9],
        });
      }
      return Promise.resolve(card);
    });
    mockPost.mockResolvedValue({
      items: [
        {
          mark_name: "БП-1-1",
          qty: 6,
          concrete_m3: 0.58,
          qty_by_row: { "15": 2.36, "26": 11.8 },
        },
      ],
      flags: [],
      composition_unchanged: true,
      status_unchanged: true,
    });
    renderPage();
    expect(await screen.findByText(/Масса\./)).toBeInTheDocument();
    expect(screen.getByText(/Предложение: 1450/)).toBeInTheDocument();
    expect(screen.getByText(/Диаметр\./)).toBeInTheDocument();
    expect(screen.getByText(/Итог в шапке\./)).toBeInTheDocument();
    expect(screen.getByText(/Спецификация и ведомость\./)).toBeInTheDocument();
    const markInput = screen.getByDisplayValue("БП-1-1");
    fireEvent.change(markInput, { target: { value: "Несохранено" } });
    expect(screen.getByDisplayValue("Несохранено")).toBeInTheDocument();
    fireEvent.click(screen.getByRole("button", { name: "Подставить черновик в форму" }));
    await waitFor(() => {
      expect(screen.getByDisplayValue("БП-1-1")).toBeInTheDocument();
    });
    expect(mockPost).toHaveBeenCalled();
    expect(String(mockPost.mock.calls[0][0])).toContain("/ocr-draft/apply");
  });
});
