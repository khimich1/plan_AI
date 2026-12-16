import { describe, expect, it } from "vitest";
import {
  buildCellReadout,
  formatTrackMeters,
  layerInvoiceLines,
  type CellReadoutInput,
  type ReadoutPlate,
} from "@/features/production/lib/calendarCellReadout";

const plate = (
  kpId: number,
  meters: number,
  orderNumber: string | null = null,
): ReadoutPlate => ({ kpId, meters, orderNumber });

const baseInput = (overrides: Partial<CellReadoutInput> = {}): CellReadoutInput => ({
  iso: "2026-03-18",
  capacity: 3,
  workingDay: true,
  isStart: false,
  completedTracks: [],
  plannedTracks: [],
  volumeTracks: null,
  ...overrides,
});

const textOf = (value: unknown): string => JSON.stringify(value);

describe("calendar cell pips", () => {
  it("orders completed, planned, dashed, then empty up to capacity", () => {
    const readout = buildCellReadout(
      baseInput({
        capacity: 5,
        completedTracks: [[plate(1, 10)]],
        plannedTracks: [[plate(2, 4)], [plate(3, 2)]],
        volumeTracks: 1,
      }),
    );

    expect(readout.pips).toEqual(["completed", "planned", "planned", "launch", "free"]);
    expect(readout.presentation).toBe("pips");
  });

  it("draws no dashed pip when the preview record is missing", () => {
    const readout = buildCellReadout(baseInput({ capacity: 3, volumeTracks: null }));
    expect(readout.pips).toEqual(["free", "free", "free"]);
    expect(readout.launchLine).toBeNull();
  });

  it("limits dashed pips to the free tracks", () => {
    const readout = buildCellReadout(
      baseInput({
        capacity: 3,
        completedTracks: [[plate(1, 1)]],
        volumeTracks: 5,
      }),
    );
    expect(readout.pips).toEqual(["completed", "launch", "launch"]);
    expect(readout.launchLine).toBe("этот запуск займёт 2");
  });

  it("keeps every occupied pip and drops dashed and empty when occupancy exceeds capacity", () => {
    const readout = buildCellReadout(
      baseInput({
        capacity: 3,
        completedTracks: [[plate(1, 1)], [plate(2, 1)]],
        plannedTracks: [[plate(3, 1)], [plate(4, 1)]],
        volumeTracks: 2,
      }),
    );
    expect(readout.pips).toEqual(["completed", "completed", "planned", "planned"]);
    expect(readout.launchLine).toBeNull();
  });

  it("shows a dash when capacity and occupancy are both zero", () => {
    const readout = buildCellReadout(baseInput({ capacity: 0, volumeTracks: 2 }));
    expect(readout.presentation).toBe("dash");
    expect(readout.pips).toEqual([]);
    expect(readout.capacityLine).toBe("день закрыт, ёмкость 0");
    expect(readout.launchLine).toBeNull();
  });

  it("draws nothing on a non-working day without recorded tracks", () => {
    const readout = buildCellReadout(
      baseInput({ workingDay: false, capacity: 3, volumeTracks: 2 }),
    );
    expect(readout.presentation).toBe("none");
    expect(readout.pips).toEqual([]);
    expect(readout.capacityLine).toBeNull();
    expect(textOf(readout)).not.toMatch(/выходной|свободно сейчас/);
    expect(readout.launchLine).toBeNull();
  });

  it("draws only recorded pips on a non-working day that already has tracks", () => {
    const readout = buildCellReadout(
      baseInput({
        workingDay: false,
        completedTracks: [[plate(1, 8)]],
        plannedTracks: [[plate(2, 3)]],
        volumeTracks: 2,
      }),
    );
    expect(readout.pips).toEqual(["completed", "planned"]);
    expect(readout.launchLine).toBeNull();
  });
});

describe("calendar cell invoice lines", () => {
  it("formats meters in Russian without trailing zeros", () => {
    expect(formatTrackMeters(17)).toBe("17");
    expect(formatTrackMeters(3.4)).toBe("3,4");
    expect(formatTrackMeters(10.25)).toBe("10,25");
  });

  it("sums one invoice number and keeps two empty numbers apart", () => {
    const lines = layerInvoiceLines([
      [plate(12, 10, "469"), plate(8, 3.4, null)],
      [plate(15, 7, " 469 "), plate(9, 1, "   ")],
    ]);

    expect(lines).toEqual(["469 · 17 м", "— · 3,4 м", "— · 1 м"]);
    expect(lines.join(" ")).not.toContain("КП");
  });

  it("does not put kp id into an empty invoice line", () => {
    const lines = layerInvoiceLines([[plate(469, 17, null)]]);
    expect(lines).toEqual(["— · 17 м"]);
  });

  it("builds the tooltip without the words хватает and не хватает", () => {
    const readout = buildCellReadout(
      baseInput({
        isStart: true,
        completedTracks: [[plate(12, 17, "469")]],
        plannedTracks: [[plate(4, 3.4, null), plate(5, 1, null)]],
        volumeTracks: 1,
      }),
    );

    expect(readout.dateLine).toBe("18 марта · старт этого запуска");
    expect(readout.capacityLine).toBeNull();
    expect(readout.launchLine).toBe("этот запуск займёт 1");
    expect(readout.pouredLines).toEqual(["469 · 17 м"]);
    expect(readout.plannedLines).toEqual(["— · 3,4 м", "— · 1 м"]);
    expect(textOf(readout)).not.toMatch(/хватает/);
    expect(textOf(readout)).not.toMatch(/не хватает/);
    expect(textOf(readout)).not.toMatch(/kp_id|КП/);
    expect(textOf(readout)).not.toMatch(/свободно сейчас|выходной|день уже позади заливки/);
  });
});
