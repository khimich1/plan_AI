import { cleanup, fireEvent, render, screen, waitFor } from "@testing-library/react";
import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import { MemoryRouter } from "react-router";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { Mock } from "vitest";
import { httpClient } from "@/shared/api/httpClient";
import { BalconyCardListPage } from "@/pages/balcony-cards/BalconyCardListPage";

vi.mock("@/shared/api/httpClient", () => ({
  httpClient: {
    get: vi.fn(),
    post: vi.fn(),
    patch: vi.fn(),
    download: vi.fn(),
  },
}));

const mockGet = httpClient.get as unknown as Mock;
const mockPost = httpClient.post as unknown as Mock;

const renderPage = () => {
  const client = new QueryClient({ defaultOptions: { queries: { retry: false } } });
  return render(
    <QueryClientProvider client={client}>
      <MemoryRouter>
        <BalconyCardListPage />
      </MemoryRouter>
    </QueryClientProvider>,
  );
};

describe("BalconyCardListPage", () => {
  afterEach(() => {
    cleanup();
    vi.clearAllMocks();
  });

  it("shows cards and filters by amo_deal_id", async () => {
    mockGet.mockResolvedValueOnce([
      {
        id: 1,
        title: "МКД11",
        customer_name: "Клиент",
        amo_deal_id: "100",
        status: "draft",
        updated_at: "2026-12-22T12:00:00",
        has_drawing: false,
      },
    ]);
    renderPage();
    expect(await screen.findByRole("link", { name: "МКД11" })).toBeInTheDocument();
    expect(screen.getByRole("link", { name: /К выбору изделий/i })).toHaveAttribute("href", "/new");

    mockGet.mockResolvedValueOnce([]);
    fireEvent.change(screen.getByLabelText("Фильтр по номеру сделки"), {
      target: { value: "100" },
    });
    fireEvent.click(screen.getByRole("button", { name: "Найти" }));
    await waitFor(() => {
      expect(mockGet).toHaveBeenCalledWith("/api/v1/balcony-cards?amo_deal_id=100");
    });
    expect(await screen.findByText("По этому номеру сделки карточек нет.")).toBeInTheDocument();
  });

  it("shows empty list message when there are no cards", async () => {
    mockGet.mockResolvedValue([]);
    renderPage();
    expect(await screen.findByText("Карточек пока нет.")).toBeInTheDocument();
  });

  it("creates a card with required title", async () => {
    mockGet.mockResolvedValue([]);
    mockPost.mockResolvedValue({
      id: 7,
      title: "Берг",
      status: "draft",
    });
    renderPage();
    fireEvent.change(screen.getByLabelText("Название комплекта"), {
      target: { value: "Берг" },
    });
    fireEvent.click(screen.getByRole("button", { name: "Создать карточку" }));
    await waitFor(() => {
      expect(mockPost).toHaveBeenCalled();
    });
  });
});
