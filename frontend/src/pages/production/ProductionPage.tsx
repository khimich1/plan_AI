import { useCallback, useEffect, useState } from "react";
import { useSearchParams } from "react-router";
import { ProductionTabs } from "@/features/production/components/ProductionTabs";
import { GlobalCalendarView } from "@/features/production/components/GlobalCalendarView";
import type { CellPreview } from "@/features/production/components/MonthCalendarGrid";
import { CreatePlanWizard } from "@/features/production/components/CreatePlanWizard";
import { PlansList } from "@/features/production/components/PlansList";
import { WorkCalendarEditor } from "@/features/production/components/WorkCalendarEditor";
import { SgpWarehouseView } from "@/features/production/components/SgpWarehouseView";
import { KpInWorkView } from "@/features/production/components/KpInWorkView";
import type { ProductionTab } from "@/features/production/types/production";

const VALID_TABS: readonly ProductionTab[] = [
  "calendar",
  "create",
  "plans",
  "in-work",
  "work-calendar",
  "sgp",
];

const parseTab = (value: string | null): ProductionTab => {
  if (value && (VALID_TABS as readonly string[]).includes(value)) {
    return value as ProductionTab;
  }
  return "calendar";
};

export const ProductionPage = () => {
  const [searchParams, setSearchParams] = useSearchParams();
  const [previewByDate, setPreviewByDate] = useState<Record<string, CellPreview>>({});
  const [launchDates, setLaunchDates] = useState<readonly string[]>([]);
  const [startDay, setStartDay] = useState<string | null>(null);
  const [dayCapacity, setDayCapacity] = useState<Record<string, number> | undefined>();
  const onLaunchPreview = useCallback((next: Record<string, CellPreview>) => {
    setPreviewByDate((prev) => {
      const prevKeys = Object.keys(prev);
      const nextKeys = Object.keys(next);
      if (
        prevKeys.length === nextKeys.length &&
        nextKeys.every(
          (key) =>
            prev[key]?.volumeTracks === next[key]?.volumeTracks &&
            prev[key]?.fits === next[key]?.fits,
        )
      ) {
        return prev;
      }
      return next;
    });
  }, []);
  const onLaunchDates = useCallback((next: readonly string[]) => {
    setLaunchDates((prev) => {
      if (prev.length === next.length && prev.every((date, index) => date === next[index])) {
        return prev;
      }
      return next;
    });
  }, []);
  const tab = parseTab(searchParams.get("tab"));

  useEffect(() => {
    if (!searchParams.get("tab")) {
      setSearchParams({ tab: "calendar" }, { replace: true });
    }
  }, [searchParams, setSearchParams]);

  const onTabChange = (next: ProductionTab) => {
    setSearchParams({ tab: next });
  };

  return (
    <main style={{ maxWidth: 1280, margin: "0 auto", padding: "2rem 1rem 4rem" }}>
      <div style={{ display: "grid", gap: "1rem" }}>
        <header>
          <h1 style={{ margin: 0, fontSize: "1.75rem" }}>Планирование производства плит</h1>
          <p style={{ margin: "0.4rem 0 0", color: "#475467" }}>
            Сводный календарь загрузки, создание и управление производственными планами.
          </p>
        </header>

        <ProductionTabs value={tab} onChange={onTabChange} />

        {(tab === "calendar" || tab === "create") && (
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "minmax(0, 1.1fr) minmax(0, 1fr)",
              gap: "1rem",
              alignItems: "start",
            }}
          >
            <CreatePlanWizard
              onCreated={() => {
                setSearchParams({ tab: "calendar" });
              }}
              onCancelFill={() => {
                setSearchParams({ tab: "calendar" });
              }}
              onLaunchPreview={onLaunchPreview}
              onLaunchDates={onLaunchDates}
              startDay={startDay}
              dayCapacity={dayCapacity}
            />
            <GlobalCalendarView
              previewByDate={previewByDate}
              launchDates={launchDates}
              startDay={startDay}
              onStartDayChange={setStartDay}
              onDayCapacity={setDayCapacity}
            />
          </div>
        )}
        {tab === "plans" && (
          <PlansList onOpenPlanCalendar={() => setSearchParams({ tab: "calendar" })} />
        )}
        {tab === "in-work" && <KpInWorkView />}
        {tab === "sgp" && <SgpWarehouseView />}
        {tab === "work-calendar" && <WorkCalendarEditor />}
      </div>
    </main>
  );
};
