import { useEffect, useRef, useState } from "react";
import { ingestDelhiveryFile } from "@/lib/delhivery/ingest";
import { Builder } from "@/components/builder";
import { Dashboard } from "@/components/dashboard";
import { MonthlyRun } from "@/components/monthly-run";
import { Players } from "@/components/players";
import { SupplyDemand } from "@/components/supply-demand";
import { useDelhivery } from "@/lib/delhivery/store";
import { useFinalMaster } from "@/lib/players/finalMaster";
import { useXpressbees } from "@/lib/xpressbees/store";
import { viewMonth } from "@/lib/logistics/engine";
import { labelMonth, model } from "@/lib/logistics/model";
import { useDesk } from "@/lib/logistics/store";
import { useMonthlyRun } from "@/lib/allplayers/store";
import { useInputMaster } from "@/lib/allplayers/inputMaster";

const TABS = [
  { id: "dashboard", label: "Main Output" },
  { id: "players", label: "Player-wise" },
  { id: "sxd", label: "Supply × Demand" },
  { id: "d2c", label: "D2C Analysis" },
] as const;

type TabId = (typeof TABS)[number]["id"];

export function Desk() {
  const month = useDesk((s) => s.month);
  const setMonth = useDesk((s) => s.setMonth);
  const runs = useDesk((s) => s.runs);
  const builderOpen = useDesk((s) => s.builderOpen);
  const setBuilder = useDesk((s) => s.setBuilder);
  const [tab, setTab] = useState<TabId>("dashboard");
  const [ready, setReady] = useState(false);
  const [dlBusy, setDlBusy] = useState(false);
  const [dlMsg, setDlMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const [frameKey, setFrameKey] = useState(0);
  const dlInput = useRef<HTMLInputElement>(null);

  async function onDelhiveryRaw(file: File) {
    setDlBusy(true);
    setDlMsg(null);
    try {
      const r = await ingestDelhiveryFile(file, month);
      setMonth(r.month);
      setFrameKey((k) => k + 1);
      setDlMsg({
        ok: true,
        text: `${labelMonth(r.month)} Delhivery raw data read from ${file.name}: ${(r.expertTotal / 1e6).toFixed(3)} Mn Expert shipments. Main Output, Player-wise and Supply × Demand now use it for ${labelMonth(r.month)}. ${r.d2c.note}`,
      });
    } catch (e) {
      setDlMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
    } finally {
      setDlBusy(false);
    }
  }

  useEffect(() => {
    const done = () => setReady(true);
    const unsub = useDesk.persist.onFinishHydration(done);
    const resetKey = "cartway-october-2026-reset-v1";
    void Promise.all([
      useDesk.persist.rehydrate(),
      useDelhivery.persist.rehydrate(),
      useXpressbees.persist.rehydrate(),
      useFinalMaster.persist.rehydrate(),
      useMonthlyRun.persist.rehydrate(),
      useInputMaster.persist.rehydrate(),
    ]).then(async () => {
      if (!localStorage.getItem(resetKey)) {
        useDesk.getState().clearRun("2026-10");
        useDesk.getState().setMonth("2026-09");
        useDelhivery.getState().clearMonth("2026-10");
        useXpressbees.getState().clearMonth("2026-10");
        await useMonthlyRun.getState().clearInput();
        useMonthlyRun.getState().setAssumption({
          festiveMonth: null,
          actualOverride: null,
          delhiveryOverride: null,
          xpressbeesOverride: null,
        });
        const finalMaster = useFinalMaster.getState().info;
        const hasOctoberInFinalMaster = Object.values(finalMaster?.sheets ?? {}).some((sheet) => sheet.months.includes("2026-10"));
        if (hasOctoberInFinalMaster) await useFinalMaster.getState().clear();
        localStorage.setItem(resetKey, new Date().toISOString());
      }
    });

    return unsub;
  }, []);

  const delhiveryUploads = useDelhivery((s) => s.uploads);
  const xbUploads = useXpressbees((s) => s.uploads);
  const view = viewMonth(month, ready ? (runs[month] ?? null) : null);
  const months = Array.from(
    new Set([...model.months, ...Object.keys(runs), ...Object.keys(delhiveryUploads), ...Object.keys(xbUploads)]),
  ).sort();
  const blocks = view.flags.filter((f) => f.level === "block").length;

  return (
    <main className="min-h-screen">
      <header className="border-b border-line bg-raised">
        <div className="mx-auto flex max-w-6xl flex-col gap-4 px-4 py-4 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <p className="font-mono text-xs tracking-widest text-copper">E-LOGISTICS</p>
            <h1 className="text-2xl font-semibold tracking-tight">Cartway</h1>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <label className="flex flex-col text-sm text-muted">
              Month
              <select
                className="mt-1 w-40 rounded-md border border-line bg-surface px-3 py-2 text-ink"
                value={month}
                onChange={(e) => setMonth(e.target.value)}
              >
                {months.map((key) => (
                  <option key={key} value={key}>
                    {labelMonth(key)}
                    {runs[key] ? " · staged" : ""}
                  </option>
                ))}
              </select>
            </label>
            <button
              type="button"
              className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper"
              onClick={() => setBuilder(!builderOpen)}
            >
              {builderOpen ? "Hide month run" : "Update month"}
            </button>
            <input
              ref={dlInput}
              type="file"
              accept=".csv,.xlsx,.xls,.xlsm"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                e.target.value = "";
                if (f) void onDelhiveryRaw(f);
              }}
            />
            <button
              type="button"
              className="rounded-md bg-pine px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60"
              disabled={dlBusy}
              onClick={() => dlInput.current?.click()}
            >
              {dlBusy ? "Reading Delhivery file…" : "Upload Delhivery raw"}
            </button>
            <button
              type="button"
              className="rounded-md border border-line bg-surface px-3 py-2 text-sm"
              onClick={() => {
                setTab("dashboard");
                setTimeout(() => document.getElementById("one-click")?.scrollIntoView({ behavior: "smooth", block: "start" }), 150);
              }}
            >
              Make month files
            </button>
          </div>
        </div>
        <nav className="mx-auto flex max-w-6xl gap-1 overflow-x-auto px-4 pb-3">
          {TABS.map((item) => (
            <button
              key={item.id}
              type="button"
              onClick={() => setTab(item.id)}
              className={`rounded-md px-3 py-2 text-sm ${tab === item.id ? "bg-ink text-on-copper" : "text-muted"}`}
            >
              {item.label}
            </button>
          ))}
        </nav>
      </header>

      {builderOpen ? <Builder /> : null}
      {dlMsg ? (
        <div className="mx-auto max-w-6xl px-4 pt-4">
          <p className={`flex items-start justify-between gap-3 rounded-md px-3 py-2 text-sm ${dlMsg.ok ? "bg-pine-soft text-pine" : "bg-brick-soft text-brick"}`}>
            <span>{dlMsg.text}</span>
            <button type="button" className="shrink-0 text-xs underline" onClick={() => setDlMsg(null)}>
              Close
            </button>
          </p>
        </div>
      ) : null}

      <div className="mx-auto max-w-6xl min-w-0 px-4 py-5">
        <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
          <p className="text-sm text-muted">
            {view.staged ? `Staged from ${view.run?.sourceFile}` : "Master model"} · shipments in millions
            {blocks ? ` · ${blocks} blocking check${blocks === 1 ? "" : "s"}` : ""}
          </p>
        </div>
        <ul className="mb-4 space-y-2">
          {view.flags.slice(0, 4).map((flag) => (
            <li
              key={flag.text}
              className={`rounded-md px-3 py-2 text-sm ${flag.level === "block" ? "bg-brick-soft text-brick" : flag.level === "warn" ? "bg-copper-soft text-ink" : "bg-pine-soft text-pine"}`}
            >
              {flag.text}
            </li>
          ))}
        </ul>
        {tab === "dashboard" ? (
          <>
            <MonthlyRun />
            <Dashboard view={view} />
          </>
        ) : null}
        {tab === "players" ? <Players view={view} /> : null}
        {tab === "sxd" ? <SupplyDemand /> : null}
        {tab === "d2c" ? (
          <iframe
            key={frameKey}
            title="D2C Analysis"
            src="/d2c/index.html"
            className="block w-full border-0 bg-transparent"
            style={{ height: "calc(100vh - 180px)", minHeight: 720 }}
          />
        ) : null}
      </div>
    </main>
  );
}
