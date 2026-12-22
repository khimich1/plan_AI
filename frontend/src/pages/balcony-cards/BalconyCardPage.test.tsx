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
  },
}));

const mockGet = httpClient.get as unknown as Mock;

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
    mockGet.mockResolvedValue(card);
    renderPage();
    expect(await screen.findByDisplayValue("БП-1-1")).toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Сохранить состав" })).not.toBeInTheDocument();
    expect(screen.getByText(/Сумма арматуры:/)).toBeInTheDocument();
    expect(screen.getByText(/132.94 кг/)).toBeInTheDocument();
  });

  it("shows composition save for admin", async () => {
    mockUseAuth.mockReturnValue({ user: { id: 1, role: "admin", username: "admin" } });
    mockGet.mockResolvedValue(card);
    renderPage();
    expect(await screen.findByRole("button", { name: "Сохранить состав" })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "На проверку" })).toBeInTheDocument();
    expect(screen.getByLabelText("Название комплекта")).toHaveValue("МКД11");
  });

  it("keeps unsaved composition when updated_at changes", async () => {
    mockUseAuth.mockReturnValue({ user: { id: 1, role: "admin", username: "admin" } });
    mockGet.mockResolvedValue(card);
    const { client } = renderPage();
    const markInput = await screen.findByDisplayValue("БП-1-1");
    fireEvent.change(markInput, { target: { value: "Несохранено" } });
    mockGet.mockResolvedValue({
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
    mockGet.mockResolvedValue({ ...card, status: "confirmed" });
    renderPage();
    expect(await screen.findByText("Замена PDF вернёт карточку в черновик.")).toBeInTheDocument();
  });
});
