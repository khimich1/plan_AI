import { act, cleanup, fireEvent, render, screen } from "@testing-library/react";
import { useState, type ComponentProps } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  MonthCalendarGrid,
  PREVIEW_LAYER_COLOR,
  TOOLTIP_HOVER_DELAY_MS,
} from "@/features/production/components/MonthCalendarGrid";
import type { DayInfo } from "@/features/production/types/production";

afterEach(() => {
  cleanup();
});

const month = new Date(2026, 7, 1); // August 2026
const LEGEND =
  "Серый — позади заливки. Синий — день этого запуска. Рамка — старт. Зелёный кружок — залито. Жёлтый — в плане. Пунктир — займёт этот запуск. Пустой — свободно.";

function renderGrid(
  overrides: Partial<ComponentProps<typeof MonthCalendarGrid>> = {},
) {
  const daysInfo: Record<string, DayInfo> = {
    "2026-08-12": { occupied: 2, max: 5, completed: false, day_number: 1 },
    "2026-08-13": { occupied: 0, max: 5, completed: false, day_number: 2 },
  };
  const onSaveDayCapacity = vi.fn();

  const result = render(
    <MonthCalendarGrid
      daysInfo={daysInfo}
      holidays={new Set()}
      extraWorkdays={new Set()}
      month={month}
      onMonthChange={vi.fn()}
      selectedDate={null}
      dayCapacity={{ "2026-08-12": 4 }}
      onSaveDayCapacity={onSaveDayCapacity}
      {...overrides}
    />,
  );

  return { ...result, onSaveDayCapacity };
}

function dayButton(iso: string) {
  return screen.getByRole("button", { name: new RegExp(iso) });
}

function openTip(iso: string) {
  fireEvent.focus(dayButton(iso));
  return screen.getByRole("tooltip");
}

function surface(iso: string) {
  return screen.getByTestId(`calendar-day-surface-${iso}`);
}

function pipKinds(iso: string): string[] {
  return [...surface(iso).querySelectorAll("[data-pip]")].map(
    (node) => node.getAttribute("data-pip") ?? "",
  );
}

describe("MonthCalendarGrid capacity click", () => {
  it("has no planning switch, no info button, and the track legend", () => {
    renderGrid();

    expect(screen.queryByRole("tab", { name: "Ёмкость" })).not.toBeInTheDocument();
    expect(screen.queryByRole("tab", { name: "Планирование" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: /Открыть день/ })).not.toBeInTheDocument();
    expect(screen.queryByText(/^i$/)).not.toBeInTheDocument();
    expect(screen.getByText(LEGEND)).toBeInTheDocument();
  });

  it("shows four free pips for an override and three when the day is absent from the map", () => {
    renderGrid();

    expect(pipKinds("2026-08-12")).toEqual(["free", "free", "free", "free"]);
    expect(pipKinds("2026-08-13")).toEqual(["free", "free", "free"]);
    expect(openTip("2026-08-12").textContent).not.toMatch(/свободно сейчас/);
    expect(screen.queryByText("2/5")).not.toBeInTheDocument();
    expect(surface("2026-08-12").textContent).not.toMatch(/4/);
  });

  it("opens capacity from the tooltip and does not mark a start day", () => {
    const onStartDayChange = vi.fn();
    renderGrid({ onStartDayChange, tailDay: "2026-08-10" });

    fireEvent.click(dayButton("2026-08-12"));
    expect(onStartDayChange).toHaveBeenCalledWith("2026-08-12");
    onStartDayChange.mockClear();

    openTip("2026-08-12");
    fireEvent.click(screen.getByRole("button", { name: "Ёмкость" }));

    expect(screen.getByRole("spinbutton", { name: "Ёмкость 2026-08-12" })).toBeInTheDocument();
    expect(onStartDayChange).not.toHaveBeenCalled();
    expect(dayButton("2026-08-12")).toHaveAttribute("aria-pressed", "false");
  });

  it("opens inline edit for 0 and 5 and does not paint the day from the preview", async () => {
    const { onSaveDayCapacity } = renderGrid({
      previewByDate: { "2026-08-12": { volumeTracks: 1, fits: false } },
      launchDates: [],
    });

    openTip("2026-08-12");
    fireEvent.click(screen.getByRole("button", { name: "Ёмкость" }));
    const input = screen.getByRole("spinbutton", { name: "Ёмкость 2026-08-12" });
    fireEvent.change(input, { target: { value: "0" } });
    fireEvent.click(screen.getByRole("button", { name: "Сохранить ёмкость" }));
    expect(onSaveDayCapacity).toHaveBeenCalledWith("2026-08-12", 0);

    openTip("2026-08-12");
    fireEvent.click(await screen.findByRole("button", { name: "Ёмкость" }));
    fireEvent.change(screen.getByRole("spinbutton", { name: "Ёмкость 2026-08-12" }), {
      target: { value: "5" },
    });
    fireEvent.click(screen.getByRole("button", { name: "Сохранить ёмкость" }));
    expect(onSaveDayCapacity).toHaveBeenCalledWith("2026-08-12", 5);
    expect(surface("2026-08-12")).toHaveStyle({ backgroundColor: "#ffffff" });
    expect(screen.queryByLabelText("В корзине")).not.toBeInTheDocument();
  });

  it("does not save 6", () => {
    const { onSaveDayCapacity } = renderGrid();

    openTip("2026-08-12");
    fireEvent.click(screen.getByRole("button", { name: "Ёмкость" }));
    const input = screen.getByRole("spinbutton", { name: "Ёмкость 2026-08-12" });
    fireEvent.change(input, { target: { value: "6" } });
    expect(input).toHaveValue(5);
    fireEvent.click(screen.getByRole("button", { name: "Сохранить ёмкость" }));

    expect(onSaveDayCapacity).toHaveBeenCalledWith("2026-08-12", 5);
  });

  it("disables increase stepper at hard cap", () => {
    renderGrid({ dayCapacity: { "2026-08-12": 5 } });

    openTip("2026-08-12");
    fireEvent.click(screen.getByRole("button", { name: "Ёмкость" }));
    expect(screen.getByRole("button", { name: "Увеличить ёмкость" })).toBeDisabled();
  });
});

describe("MonthCalendarGrid cell before and after layout", () => {
  it("draws dashed and empty pips and does not say whether slots fit", () => {
    renderGrid({
      previewByDate: {
        "2026-08-13": { volumeTracks: 2, fits: true },
        "2026-08-14": { volumeTracks: 4, fits: false },
      },
      launchDates: [],
    });

    expect(pipKinds("2026-08-13")).toEqual(["launch", "launch", "free"]);
    expect(pipKinds("2026-08-14")).toEqual(["launch", "launch", "launch"]);
    const ready = screen.getByTestId("calendar-cell-2026-08-13");
    const short = screen.getByTestId("calendar-cell-2026-08-14");
    expect(ready.textContent).not.toMatch(/хватает/);
    expect(short.textContent).not.toMatch(/хватает/);
    expect(ready.textContent).not.toMatch(/КП|дор/);
    expect(surface("2026-08-13")).toHaveStyle({ backgroundColor: "#ffffff" });
    expect(surface("2026-08-14")).toHaveStyle({ backgroundColor: "#ffffff" });
  });

  it("paints only listed launch days and leaves the gap and an empty list white", () => {
    const { rerender } = renderGrid({
      tailDay: "2026-08-10",
      launchDates: ["2026-08-07", "2026-08-14"],
      startDay: "2026-08-14",
    });

    expect(surface("2026-08-07")).toHaveStyle({ backgroundColor: "#f2f4f7" });
    expect(surface("2026-08-11")).toHaveStyle({ backgroundColor: "#ffffff" });
    expect(surface("2026-08-12")).toHaveStyle({ backgroundColor: "#ffffff" });
    expect(surface("2026-08-13")).toHaveStyle({ backgroundColor: "#ffffff" });
    expect(surface("2026-08-14")).toHaveStyle({ backgroundColor: PREVIEW_LAYER_COLOR });
    expect(surface("2026-08-14")).toHaveStyle({ borderColor: "#175cd3" });
    expect(surface("2026-08-13")).not.toHaveStyle({ borderColor: "#175cd3" });
    expect(PREVIEW_LAYER_COLOR).toBe("#e7f3ff");

    rerender(
      <MonthCalendarGrid
        daysInfo={{}}
        holidays={new Set()}
        extraWorkdays={new Set()}
        month={month}
        onMonthChange={vi.fn()}
        selectedDate={null}
        dayCapacity={{ "2026-08-12": 4 }}
        previewByDate={{ "2026-08-13": { volumeTracks: 1, fits: true } }}
        launchDates={[]}
        tailDay="2026-08-10"
      />,
    );

    expect(surface("2026-08-13")).toHaveStyle({ backgroundColor: "#ffffff" });
    expect(surface("2026-08-12")).toHaveStyle({ backgroundColor: "#ffffff" });
  });

  it("shows completed, planned, dashed, and empty pips without phrases in the cell", () => {
    renderGrid({
      daysInfo: {
        "2026-08-12": { occupied: 2, max: 5, completed: true, day_number: 1 },
      },
      previewByDate: {
        "2026-08-12": { volumeTracks: 1, fits: true },
      },
      completedTracksByDate: {
        "2026-08-12": [[{ kpId: 12, meters: 70, orderNumber: null }]],
      },
      plannedTracksByDate: {
        "2026-08-12": [[{ kpId: 15, meters: 31, orderNumber: "469" }]],
      },
    });

    expect(pipKinds("2026-08-12")).toEqual(["completed", "planned", "launch", "free"]);
    const completed = surface("2026-08-12").querySelector("[data-pip='completed']");
    const planned = surface("2026-08-12").querySelector("[data-pip='planned']");
    const launch = surface("2026-08-12").querySelector("[data-pip='launch']");
    const free = surface("2026-08-12").querySelector("[data-pip='free']");
    expect(completed).toHaveStyle({ backgroundColor: "#067647" });
    expect(planned).toHaveStyle({ backgroundColor: "#fedf89" });
    expect(launch).toHaveStyle({ borderStyle: "dashed", borderColor: "#175cd3" });
    expect(launch?.getAttribute("style") ?? "").not.toMatch(/background:\s*#175cd3|background-color:\s*#175cd3/i);
    expect(free).toHaveStyle({ borderStyle: "solid", borderColor: "#98a2b3" });
    expect(surface("2026-08-12").textContent).not.toMatch(/КП|дор|хватает|469|м/);
    expect(surface("2026-08-12")).not.toHaveTextContent("день старта");
    expect(surface("2026-08-12")).toHaveStyle({ backgroundColor: "#ffffff" });
    expect(surface("2026-08-12")).not.toHaveClass("prod-calendar__day--completed");
    expect(surface("2026-08-12").style.height).not.toBe("8.5rem");

    const tip = openTip("2026-08-12");
    expect(tip).toHaveTextContent("12 августа");
    expect(tip).toHaveTextContent("залито");
    expect(tip).toHaveTextContent("— · 70 м");
    expect(tip).toHaveTextContent("в плане");
    expect(tip).toHaveTextContent("469 · 31 м");
    expect(tip).toHaveTextContent("этот запуск займёт 1");
    expect(tip.textContent).not.toMatch(/хватает|КП/);
  });

  it("keeps two empty invoice numbers and sums one number across tracks", () => {
    renderGrid({
      completedTracksByDate: {
        "2026-08-13": [
          [{ kpId: 8, meters: 3.4, orderNumber: null }],
          [{ kpId: 9, meters: 1, orderNumber: "  " }],
        ],
      },
      plannedTracksByDate: {
        "2026-08-13": [
          [{ kpId: 31, meters: 10, orderNumber: "469" }],
          [{ kpId: 32, meters: 7, orderNumber: "469" }],
        ],
      },
    });

    const tip = openTip("2026-08-13");
    expect(tip).toHaveTextContent("— · 3,4 м");
    expect(tip).toHaveTextContent("— · 1 м");
    expect(tip).toHaveTextContent("469 · 17 м");
    expect(tip.textContent?.match(/469/g)).toHaveLength(1);
    expect(tip.textContent).not.toMatch(/КП|хватает/);
    expect(surface("2026-08-13").textContent).not.toMatch(/469|КП|м/);
  });

  it("draws every occupied pip without a fixed cell height or a track scroller", () => {
    renderGrid({
      plannedTracksByDate: {
        "2026-08-12": Array.from({ length: 8 }, () => [{ kpId: 2, meters: 10 }]),
      },
    });

    expect(pipKinds("2026-08-12").filter((kind) => kind === "planned")).toHaveLength(8);
    expect(pipKinds("2026-08-12")).not.toContain("free");
    expect(pipKinds("2026-08-12")).not.toContain("launch");
    expect(surface("2026-08-12").querySelector(".prod-calendar__tracks")).toBeNull();
    expect(surface("2026-08-12").style.height).not.toBe("8.5rem");
    expect(surface("2026-08-13").style.height).not.toBe("8.5rem");
    expect(surface("2026-08-12").closest(".prod-calendar__grid")).toHaveStyle({
      alignItems: "start",
    });
    expect(surface("2026-08-12").textContent).not.toMatch(/КП/);
  });

  it("shows a dash at capacity 0 and nothing on an empty weekend", () => {
    renderGrid({
      dayCapacity: { "2026-08-12": 0 },
      previewByDate: {
        "2026-08-12": { volumeTracks: 2, fits: false },
        "2026-08-15": { volumeTracks: 2, fits: true },
      },
    });

    expect(pipKinds("2026-08-12")).toEqual(["dash"]);
    expect(pipKinds("2026-08-15")).toEqual([]);
    const closed = openTip("2026-08-12");
    expect(closed).toHaveTextContent("день закрыт, ёмкость 0");
    expect(closed.textContent).not.toMatch(/свободно сейчас|выходной/);
    const weekend = openTip("2026-08-15");
    expect(weekend).toHaveTextContent("15 августа");
    expect(weekend.textContent).not.toMatch(/выходной|свободно сейчас/);
    expect(screen.queryByRole("button", { name: "Отметить старт" })).not.toBeInTheDocument();
  });

  it("draws only recorded pips on a weekend that already has a track", () => {
    renderGrid({
      plannedTracksByDate: {
        "2026-08-15": [[{ kpId: 4, meters: 9, orderNumber: "469" }]],
      },
      previewByDate: { "2026-08-15": { volumeTracks: 2, fits: false } },
    });

    expect(pipKinds("2026-08-15")).toEqual(["planned"]);
    const tip = openTip("2026-08-15");
    expect(tip).toHaveTextContent("15 августа");
    expect(tip.textContent).not.toMatch(/выходной|свободно сейчас/);
    expect(tip.querySelector(".prod-calendar__tooltip-invoice")).toHaveTextContent("469 · 9 м");
    expect(tip.textContent).not.toMatch(/хватает/);
    expect(screen.queryByRole("button", { name: "Отметить старт" })).not.toBeInTheDocument();
  });

  it("reads reserve rows from pool cells and colors them by due date, not by KP", () => {
    renderGrid({
      poolCells: {
        "2026-08-12": [{ due_date: "2026-09-10", tracks: 2 }],
        "2026-08-13": [
          { due_date: "2026-09-10", tracks: 1 },
          { due_date: "2026-11-02", tracks: 3 },
        ],
      },
    });

    const rows = screen.getAllByTestId("calendar-reserve-row");
    expect(rows).toHaveLength(3);
    for (const row of rows) {
      expect(row).toHaveTextContent("это резерв места, а не обещание дня");
      expect(row.textContent).not.toMatch(/КП/);
    }
    expect(rows[0]).toHaveTextContent("2 дор.");
    expect(rows[1]).toHaveTextContent("1 дор.");
    expect(rows[2]).toHaveTextContent("3 дор.");

    const sameDate = rows.filter((row) => row.getAttribute("data-reserve-date") === "2026-09-10");
    expect(sameDate).toHaveLength(2);
    expect(sameDate[0].style.backgroundColor).toBe(sameDate[1].style.backgroundColor);
    expect(sameDate[0].style.backgroundColor).not.toBe("");
    const other = rows.find((row) => row.getAttribute("data-reserve-date") === "2026-11-02");
    expect(other?.style.backgroundColor).not.toBe(sameDate[0].style.backgroundColor);

    const day = surface("2026-08-12");
    expect(day).toHaveStyle({ backgroundColor: "#ffffff" });
    expect(day.style.backgroundColor).not.toBe(sameDate[0].style.backgroundColor);
  });
});

function StartGrid(props: Partial<ComponentProps<typeof MonthCalendarGrid>> = {}) {
  const [startDay, setStartDay] = useState<string | null>(props.startDay ?? null);
  return (
    <MonthCalendarGrid
      daysInfo={{}}
      holidays={new Set()}
      extraWorkdays={new Set()}
      month={month}
      onMonthChange={vi.fn()}
      selectedDate={null}
      dayCapacity={{ "2026-08-12": 4 }}
      onSaveDayCapacity={vi.fn()}
      tailDay="2026-08-10"
      startDay={startDay}
      onStartDayChange={setStartDay}
      {...props}
    />
  );
}

describe("MonthCalendarGrid start mark", () => {
  it("keeps one start mark, replaces it, and clears it on a second click", () => {
    render(<StartGrid />);

    fireEvent.click(dayButton("2026-08-12"));
    expect(dayButton("2026-08-12")).toHaveAttribute("aria-pressed", "true");
    expect(dayButton("2026-08-12")).toHaveAccessibleName(/старт/);
    expect(surface("2026-08-12")).not.toHaveTextContent("день старта");
    expect(surface("2026-08-12")).toHaveStyle({ borderColor: "#175cd3" });

    fireEvent.click(dayButton("2026-08-13"));
    expect(dayButton("2026-08-12")).toHaveAttribute("aria-pressed", "false");
    expect(dayButton("2026-08-13")).toHaveAttribute("aria-pressed", "true");

    fireEvent.click(dayButton("2026-08-13"));
    expect(dayButton("2026-08-13")).toHaveAttribute("aria-pressed", "false");
  });

  it("does not mark a day before the tail, a weekend, or capacity 0", () => {
    render(<StartGrid dayCapacity={{ "2026-08-12": 0, "2026-08-14": 2 }} />);

    expect(surface("2026-08-07")).not.toHaveTextContent("день уже позади заливки");
    expect(dayButton("2026-08-07")).toHaveAccessibleName(/2026-08-07/);
    expect(dayButton("2026-08-07")).toHaveAccessibleName(/день уже позади заливки/);
    expect(surface("2026-08-07")).toHaveStyle({ backgroundColor: "#f2f4f7" });
    fireEvent.click(dayButton("2026-08-07"));
    expect(dayButton("2026-08-07")).toHaveAttribute("aria-pressed", "false");

    const behindTip = openTip("2026-08-07");
    expect(behindTip).toHaveTextContent("7 августа");
    expect(behindTip).not.toHaveTextContent("день уже позади заливки");
    expect(behindTip.textContent).not.toMatch(/свободно сейчас|выходной/);
    expect(screen.queryByRole("button", { name: "Отметить старт" })).not.toBeInTheDocument();
    expect(screen.queryByRole("button", { name: "Снять старт" })).not.toBeInTheDocument();

    expect(surface("2026-08-10")).not.toHaveTextContent("день уже позади заливки");
    expect(dayButton("2026-08-10")).not.toHaveAccessibleName(/день уже позади заливки/);
    expect(surface("2026-08-11")).not.toHaveTextContent("день уже позади заливки");

    fireEvent.click(dayButton("2026-08-15"));
    expect(dayButton("2026-08-15")).toHaveAttribute("aria-pressed", "false");
    fireEvent.click(dayButton("2026-08-12"));
    expect(dayButton("2026-08-12")).toHaveAttribute("aria-pressed", "false");

    fireEvent.click(dayButton("2026-08-10"));
    expect(dayButton("2026-08-10")).toHaveAttribute("aria-pressed", "true");
    fireEvent.click(dayButton("2026-08-14"));
    expect(dayButton("2026-08-14")).toHaveAttribute("aria-pressed", "true");
    expect(dayButton("2026-08-10")).toHaveAttribute("aria-pressed", "false");
  });

  it("clears the start mark when the shown capacity of that day becomes 0", () => {
    function DropCapacity() {
      const [capacity, setCapacity] = useState<Record<string, number>>({ "2026-08-12": 4 });
      const [startDay, setStartDay] = useState<string | null>("2026-08-12");
      return (
        <>
          <button type="button" onClick={() => setCapacity({ "2026-08-12": 0 })}>
            Обнулить
          </button>
          <MonthCalendarGrid
            daysInfo={{
              "2026-08-12": { occupied: 0, max: 5, completed: false, day_number: 1 },
            }}
            holidays={new Set()}
            extraWorkdays={new Set()}
            month={month}
            onMonthChange={vi.fn()}
            selectedDate={null}
            dayCapacity={capacity}
            onSaveDayCapacity={vi.fn()}
            tailDay="2026-08-10"
            startDay={startDay}
            onStartDayChange={setStartDay}
          />
        </>
      );
    }

    render(<DropCapacity />);

    expect(dayButton("2026-08-12")).toHaveAttribute("aria-pressed", "true");
    fireEvent.click(screen.getByRole("button", { name: "Обнулить" }));
    expect(dayButton("2026-08-12")).toHaveAttribute("aria-pressed", "false");
    expect(dayButton("2026-08-12")).not.toHaveAccessibleName(/старт/);
  });

  it("still treats a day without an override as capacity 3 and lets that day be the start", () => {
    const onOpenDay = vi.fn();
    render(<StartGrid dayCapacity={{}} onOpenDay={onOpenDay} />);

    expect(pipKinds("2026-08-13")).toEqual(["free", "free", "free"]);
    expect(openTip("2026-08-13").textContent).not.toMatch(/свободно сейчас/);
    fireEvent.click(screen.getByRole("button", { name: "Ёмкость" }));
    expect(dayButton("2026-08-13")).toHaveAttribute("aria-pressed", "false");
    fireEvent.click(dayButton("2026-08-13"));
    expect(dayButton("2026-08-13")).toHaveAttribute("aria-pressed", "true");

    openTip("2026-08-13");
    fireEvent.click(screen.getByRole("button", { name: "Подробнее" }));
    expect(onOpenDay).toHaveBeenCalledWith("2026-08-13");
    expect(dayButton("2026-08-13")).toHaveAttribute("aria-pressed", "true");
    expect(screen.getByRole("button", { name: "Снять старт" })).toBeInTheDocument();
  });

  it("opens the card after the pointer rests, and at once on focus", () => {
    vi.useFakeTimers();
    try {
      const onStartDayChange = vi.fn();
      renderGrid({ tailDay: "2026-08-10", onStartDayChange });

      fireEvent.focus(dayButton("2026-08-13"));
      const focused = screen.getByRole("tooltip");
      expect(focused).toHaveTextContent("13 августа");
      expect(focused).not.toHaveAttribute("title");
      expect(focused).not.toHaveClass("prod-calendar__tooltip--leading");
      fireEvent.blur(dayButton("2026-08-13"));
      expect(screen.queryByRole("tooltip")).not.toBeInTheDocument();

      const cell = screen.getByTestId("calendar-cell-2026-08-13");
      fireEvent.mouseEnter(cell);
      expect(screen.queryByRole("tooltip")).not.toBeInTheDocument();
      act(() => {
        vi.advanceTimersByTime(TOOLTIP_HOVER_DELAY_MS - 1);
      });
      expect(screen.queryByRole("tooltip")).not.toBeInTheDocument();
      act(() => {
        vi.advanceTimersByTime(1);
      });
      const tip = screen.getByRole("tooltip");
      expect(tip).toHaveTextContent("13 августа");
      expect(cell.contains(tip)).toBe(true);
      expect(tip).not.toHaveAttribute("title");

      fireEvent.mouseEnter(tip);
      expect(screen.getByRole("tooltip")).toBeInTheDocument();
      fireEvent.click(tip);
      expect(onStartDayChange).not.toHaveBeenCalled();

      fireEvent.mouseLeave(cell);
      expect(screen.queryByRole("tooltip")).not.toBeInTheDocument();

      fireEvent.mouseEnter(cell);
      act(() => {
        vi.advanceTimersByTime(TOOLTIP_HOVER_DELAY_MS - 1);
      });
      fireEvent.mouseLeave(cell);
      act(() => {
        vi.advanceTimersByTime(TOOLTIP_HOVER_DELAY_MS);
      });
      expect(screen.queryByRole("tooltip")).not.toBeInTheDocument();

      fireEvent.focus(dayButton("2026-08-15"));
      expect(screen.getByRole("tooltip")).toHaveClass("prod-calendar__tooltip--leading");
    } finally {
      vi.useRealTimers();
    }
  });
});
