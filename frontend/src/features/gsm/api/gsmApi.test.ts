import { beforeEach, describe, expect, it, vi } from "vitest";
import type { Mock } from "vitest";
import { gsmApi } from "@/features/gsm/api/gsmApi";
import { httpClient } from "@/shared/api/httpClient";

vi.mock("@/shared/api/httpClient", () => ({
  httpClient: {
    get: vi.fn(),
    post: vi.fn(),
    put: vi.fn(),
    patch: vi.fn(),
    download: vi.fn(),
  },
}));

const mockGet = httpClient.get as unknown as Mock;
const mockPost = httpClient.post as unknown as Mock;
const mockPut = httpClient.put as unknown as Mock;
const mockPatch = httpClient.patch as unknown as Mock;
const mockDownload = httpClient.download as unknown as Mock;

const JSON_HEADERS = { "Content-Type": "application/json" };

beforeEach(() => {
  vi.clearAllMocks();
});

describe("gsmApi registry list contracts", () => {
  it("listVehicles hits /gsm/vehicles and returns the array as-is", async () => {
    const vehicles = [{ id: 1, name: "Geely", plate_number: "A123" }];
    mockGet.mockResolvedValue(vehicles);

    await expect(gsmApi.listVehicles()).resolves.toEqual(vehicles);
    expect(mockGet).toHaveBeenCalledWith("/api/v1/gsm/vehicles");
  });

  it("listVehicles passes active_only=false when requested", async () => {
    mockGet.mockResolvedValue([]);
    await gsmApi.listVehicles({ activeOnly: false });
    expect(mockGet).toHaveBeenCalledWith("/api/v1/gsm/vehicles?active_only=false");
  });

  it("listDrivers hits /gsm/drivers", async () => {
    mockGet.mockResolvedValue([]);
    await gsmApi.listDrivers();
    expect(mockGet).toHaveBeenCalledWith("/api/v1/gsm/drivers");
  });

  it("listCards hits /gsm/cards and can include archived", async () => {
    mockGet.mockResolvedValue([]);
    await gsmApi.listCards();
    expect(mockGet).toHaveBeenCalledWith("/api/v1/gsm/cards");

    await gsmApi.listCards({ includeArchived: true });
    expect(mockGet).toHaveBeenCalledWith("/api/v1/gsm/cards?include_archived=true");
  });

  it("listStations hits /gsm/stations", async () => {
    mockGet.mockResolvedValue([]);
    await gsmApi.listStations();
    expect(mockGet).toHaveBeenCalledWith("/api/v1/gsm/stations");
  });

  it("getSettings hits /gsm/settings", async () => {
    const settings = {
      winter_start: "11-01",
      hook_threshold_km: 13,
      season_mode: "summer",
      season_switched_at: null,
    };
    mockGet.mockResolvedValue(settings);
    await expect(gsmApi.getSettings()).resolves.toEqual(settings);
    expect(mockGet).toHaveBeenCalledWith("/api/v1/gsm/settings");
  });
});

describe("gsmApi mutations", () => {
  it("createVehicle POSTs JSON payload", async () => {
    const payload = {
      name: "Geely",
      plate_number: "A123BC",
      tank_volume_liters: 60,
      norm_summer: 12,
      norm_winter: 14,
    };
    mockPost.mockResolvedValue({ id: 1, ...payload, primary_driver_id: null, is_active: true });

    await gsmApi.createVehicle(payload);

    expect(mockPost).toHaveBeenCalledWith(
      "/api/v1/gsm/vehicles",
      JSON.stringify(payload),
      JSON_HEADERS,
    );
  });

  it("patchCard PATCHes archive / vehicle bind", async () => {
    mockPatch.mockResolvedValue({ id: 3, card_number: "100", vehicle_id: 2, assigned_at: "2026-01-01", archived_at: null });
    await gsmApi.patchCard(3, { vehicle_id: 2, archive: false });
    expect(mockPatch).toHaveBeenCalledWith(
      "/api/v1/gsm/cards/3",
      JSON.stringify({ vehicle_id: 2, archive: false }),
      JSON_HEADERS,
    );
  });

  it("putSettings PUTs settings body", async () => {
    const payload = {
      winter_start: "11-15",
      hook_threshold_km: 10,
      season_mode: "summer" as const,
      season_switched_at: null,
    };
    mockPut.mockResolvedValue(payload);
    await gsmApi.putSettings(payload);
    expect(mockPut).toHaveBeenCalledWith(
      "/api/v1/gsm/settings",
      JSON.stringify(payload),
      JSON_HEADERS,
    );
  });

  it("updateSeason POSTs mode and date to /settings/season", async () => {
    const updated = {
      winter_start: "11-01",
      hook_threshold_km: 13,
      season_mode: "winter",
      season_switched_at: "2026-11-01",
    };
    mockPost.mockResolvedValue(updated);

    await expect(gsmApi.updateSeason("winter", "2026-11-01")).resolves.toEqual(updated);
    expect(mockPost).toHaveBeenCalledWith(
      "/api/v1/gsm/settings/season",
      JSON.stringify({ mode: "winter", date: "2026-11-01" }),
      JSON_HEADERS,
    );
  });

  it("importTransactions POSTs FormData with files field", async () => {
    mockPost.mockResolvedValue({ files: [], rows_inserted: 0, rows_duplicate: 0 });
    const file = new File(["xls"], "tx.xls", { type: "application/vnd.ms-excel" });

    await gsmApi.importTransactions([file]);

    expect(mockPost).toHaveBeenCalledTimes(1);
    const [url, body] = mockPost.mock.calls[0] as [string, FormData];
    expect(url).toBe("/api/v1/gsm/transactions/import");
    expect(body).toBeInstanceOf(FormData);
    expect(body.getAll("files")).toHaveLength(1);
  });

  it("previewTransactions POSTs files to /transactions/import/preview", async () => {
    mockPost.mockResolvedValue({ files: [] });
    const file = new File(["xlsx"], "Report.xlsx", {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });

    await gsmApi.previewTransactions([file]);

    const [url, body] = mockPost.mock.calls[0] as [string, FormData];
    expect(url).toBe("/api/v1/gsm/transactions/import/preview");
    expect(body).toBeInstanceOf(FormData);
    expect(body.getAll("files")).toHaveLength(1);
    expect(body.get("bindings")).toBeNull();
  });

  it("commitTransactions POSTs the same files and a bindings JSON string", async () => {
    mockPost.mockResolvedValue({ files: [], rows_inserted: 1, rows_duplicate: 0 });
    const file = new File(["xlsx"], "Report.xlsx", {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });

    await gsmApi.commitTransactions([file], { "7005830027170935": null });

    const [url, body] = mockPost.mock.calls[0] as [string, FormData];
    expect(url).toBe("/api/v1/gsm/transactions/import/commit");
    expect(body).toBeInstanceOf(FormData);
    expect(body.getAll("files")).toHaveLength(1);
    expect(body.get("bindings")).toBe(JSON.stringify({ "7005830027170935": null }));
  });

  it("listWaybills GETs with vehicle and period query", async () => {
    mockGet.mockResolvedValue([]);
    await gsmApi.listWaybills({ vehicleId: 4, periodFrom: "2025-04-01", periodTo: "2025-04-30" });
    expect(mockGet).toHaveBeenCalledWith(
      "/api/v1/gsm/waybills?vehicle_id=4&from=2025-04-01&to=2025-04-30",
    );
  });

  it("listWaybills omits vehicle_id when not provided", async () => {
    mockGet.mockResolvedValue([]);
    await gsmApi.listWaybills({ periodFrom: "2026-08-01", periodTo: "2026-08-31" });
    expect(mockGet).toHaveBeenCalledWith(
      "/api/v1/gsm/waybills?from=2026-08-01&to=2026-08-31",
    );
  });

  it("listTransactions GETs filters as query string", async () => {
    mockGet.mockResolvedValue({ rows: [], total_count: 0, sum_liters: 0, sum_amount: 0 });
    await gsmApi.listTransactions({
      periodFrom: "2026-08-01",
      periodTo: "2026-08-31",
      vehicleId: 2,
      serviceType: "fuel",
    });
    expect(mockGet).toHaveBeenCalledWith(
      "/api/v1/gsm/transactions?from=2026-08-01&to=2026-08-31&vehicle_id=2&service_type=fuel",
    );
  });

  it("getOverview GETs period query", async () => {
    mockGet.mockResolvedValue([]);
    await gsmApi.getOverview({ periodFrom: "2026-08-01", periodTo: "2026-08-31" });
    expect(mockGet).toHaveBeenCalledWith(
      "/api/v1/gsm/overview?from=2026-08-01&to=2026-08-31",
    );
  });

  it("generateWaybillsBulk POSTs JSON to /waybills/generate-bulk", async () => {
    const payload = {
      vehicle_ids: [1, 2],
      period_from: "2026-08-01",
      period_to: "2026-08-31",
      force: false,
    };
    const result = { results: [] };
    mockPost.mockResolvedValue(result);
    await expect(gsmApi.generateWaybillsBulk(payload)).resolves.toEqual(result);
    expect(mockPost).toHaveBeenCalledWith(
      "/api/v1/gsm/waybills/generate-bulk",
      JSON.stringify(payload),
      JSON_HEADERS,
    );
  });

  it("generateWaybills POSTs JSON to /waybills/generate", async () => {
    const payload = {
      vehicle_id: 4,
      period_from: "2025-04-01",
      period_to: "2025-04-30",
      force: true,
      fuel_start: 20,
      odometer_start: 10000,
    };
    const generated = {
      waybills: [],
      warnings: [],
      days_created: 0,
      problematic_days: [],
      manual_days: 0,
    };
    mockPost.mockResolvedValue(generated);
    await expect(gsmApi.generateWaybills(payload)).resolves.toEqual(generated);
    expect(mockPost).toHaveBeenCalledWith(
      "/api/v1/gsm/waybills/generate",
      JSON.stringify(payload),
      JSON_HEADERS,
    );
  });

  it("listRoutes GETs with vehicle_id", async () => {
    mockGet.mockResolvedValue([]);
    await gsmApi.listRoutes(4);
    expect(mockGet).toHaveBeenCalledWith("/api/v1/gsm/routes?vehicle_id=4");
  });

  it("patchWaybill PATCHes waybill id", async () => {
    mockPatch.mockResolvedValue({ id: 9 });
    await gsmApi.patchWaybill(9, { driver_id: 2, km: 120 });
    expect(mockPatch).toHaveBeenCalledWith(
      "/api/v1/gsm/waybills/9",
      JSON.stringify({ driver_id: 2, km: 120 }),
      JSON_HEADERS,
    );
  });

  it("createWaybill POSTs to /waybills", async () => {
    const payload = {
      vehicle_id: 1,
      date: "2025-04-03",
      driver_id: 7,
      route: [{ from: "A", to: "B", km: 100 }],
      fuel_issued: 0,
    };
    mockPost.mockResolvedValue({ id: 1, ...payload });
    await gsmApi.createWaybill(payload);
    expect(mockPost).toHaveBeenCalledWith(
      "/api/v1/gsm/waybills",
      JSON.stringify(payload),
      JSON_HEADERS,
    );
  });

  it("exportWaybills POSTs JSON via download to /waybills/export", async () => {
    const payload = {
      vehicle_ids: [4],
      from: "2025-04-01",
      to: "2025-04-30",
    };
    const downloaded = {
      blob: new Blob(["zip"], { type: "application/zip" }),
      filename: "gsm_waybills_2025-04-01_2025-04-30.zip",
      contentType: "application/zip",
    };
    mockDownload.mockResolvedValue(downloaded);

    await expect(gsmApi.exportWaybills(payload)).resolves.toEqual(downloaded);
    expect(mockDownload).toHaveBeenCalledWith(
      "/api/v1/gsm/waybills/export",
      "gsm_waybills_2025-04-01_2025-04-30.zip",
      {
        method: "POST",
        body: JSON.stringify(payload),
        headers: JSON_HEADERS,
      },
    );
  });

  it("downloadUsageReport POSTs JSON via download to /report/usage", async () => {
    const payload = {
      period_from: "2026-05-01",
      period_to: "2026-05-31",
      vehicle_ids: null as number[] | null,
    };
    const downloaded = {
      blob: new Blob(["zip"], { type: "application/zip" }),
      filename: "gsm_usage_report_2026-05-01_2026-05-31.zip",
      contentType: "application/zip",
    };
    mockDownload.mockResolvedValue(downloaded);

    await expect(gsmApi.downloadUsageReport(payload)).resolves.toEqual(downloaded);
    expect(mockDownload).toHaveBeenCalledWith(
      "/api/v1/gsm/report/usage",
      "gsm_usage_report_2026-05-01_2026-05-31.zip",
      {
        method: "POST",
        body: JSON.stringify(payload),
        headers: JSON_HEADERS,
      },
    );
  });
});
