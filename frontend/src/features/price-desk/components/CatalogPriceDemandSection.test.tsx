import { cleanup, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { CatalogPriceDemandSection } from "@/features/price-desk/components/CatalogPriceDemandSection";

const queryState = {
  data: undefined as { items: unknown[] } | undefined,
  isLoading: false,
  isError: false,
  error: null as unknown,
};

vi.mock("@/features/nomenclature/hooks/useNomenclatureQueries", () => ({
  useCatalogPriceDemandQuery: () => queryState,
  useCatalogPriceMutation: () => ({
    mutateAsync: vi.fn(),
    isPending: false,
    isError: false,
    error: null,
  }),
  useRefuseCatalogPriceMutation: () => ({
    mutateAsync: vi.fn(),
    isPending: false,
    isError: false,
    error: null,
  }),
}));

describe("CatalogPriceDemandSection", () => {
  afterEach(() => {
    cleanup();
    queryState.data = undefined;
    queryState.isLoading = false;
    queryState.isError = false;
    queryState.error = null;
  });

  it("shows the demand query error and no price form", () => {
    queryState.isError = true;
    queryState.error = new Error("не удалось загрузить спрос");

    render(<CatalogPriceDemandSection />);

    expect(screen.getByRole("alert")).toHaveTextContent("не удалось загрузить спрос");
    expect(screen.queryByRole("button", { name: "Записать" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Не производим" })).not.toBeInTheDocument();
    expect(screen.queryByRole("textbox")).not.toBeInTheDocument();
  });
});
