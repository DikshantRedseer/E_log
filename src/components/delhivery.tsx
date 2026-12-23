import { useMemo, useRef, useState } from "react";
import { Bar, BarChart, CartesianGrid, Cell, ResponsiveContainer, Tooltip, XAxis, YAxis } from "recharts";
import { Delta } from "@/components/charts";
import { backend, BACKEND_MONTHS, CLIENT_LABEL, LAST_BACKEND_MONTH } from "@/lib/delhivery/data";
import {
  backtest,
  buildHistory,
  storedMonthRows,
  type Assumptions,
  type MonthResult,
  type Source,
} from "@/lib/delhivery/engine";
import { writeDelhiveryIntoMaster } from "@/lib/delhivery/master";
import { masterForWriting, useFinalMaster } from "@/lib/players/finalMaster";
import { BUILT_IN_MASTER, saveBlob } from "@/lib/players/master";
import { FinalMasterPanel } from "@/components/final-master-panel";
import { ClientTimeline } from "@/components/client-timeline";
import { buildDelhiveryTimeline } from "@/lib/delhivery/timeline";
import type { ExpertMonth } from "@/lib/delhivery/data";
import { ingestDelhiveryFile } from "@/lib/delhivery/ingest";
import { removeD2cMonth } from "@/lib/d2c/months";
import { useDelhivery, useDelhiveryResults } from "@/lib/delhivery/store";
import { fmtMn, fmtPct, labelMonth, shiftMonth } from "@/lib/logistics/model";
import { useDesk } from "@/lib/logistics/store";
import {
  CheckItem,
  Fact,
  Kpi,
  NumberInput,
  OutputTable,
  Panel,
  Pp,
  Step,
} from "@/components/player-ui";
import { round2, signed, signedPctTxt, signedPp } from "@/lib/players/format";

export function DelhiveryWorkspace({ month }: { month: string }) {
  const uploads = useDelhivery((s) => s.uploads);
  const remove = useDelhivery((s) => s.remove);
  const setAssumption = useDelhivery((s) => s.setAssumption);
  const setMonth = useDesk((s) => s.setMonth);
  const deskRun = useDesk((s) => s.runs[month]);
  const updateSupply = useDesk((s) => s.updateSupply);
  const outcomes = useDelhiveryResults();
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [dragging, setDragging] = useState(false);
  const finalMaster = useFinalMaster((s) => s.info);
  const input = useRef<HTMLInputElement>(null);

  const upload = uploads[month];
  const outcome = outcomes[month];
  const result = outcome?.ok ? outcome.result : null;
  const stored = BACKEND_MONTHS.includes(month) || backend.masterMonths.includes(month);

  async function handleFile(file: File) {
    setError(null);
    setBusy(true);
    try {
      const { month: target } = await ingestDelhiveryFile(file, month);
      if (target !== month) setMonth(target);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(false);
      if (input.current) input.current.value = "";
    }
  }

  const history = useMemo(() => {
    const generated = Object.entries(outcomes)
      .filter(([m, o]) => o.ok && !BACKEND_MONTHS.includes(m))
      .map(([m, o]) => ({ month: m, expert: uploads[m].clients, values: (o as { ok: true; result: MonthResult }).result.values }));
    return {
      withFinal: buildHistory(generated, finalMaster?.sheets.Delhivery?.values ?? {}),
      portalOnly: buildHistory(generated),
    };
  }, [outcomes, uploads, finalMaster]);
  const prevMonth = shiftMonth(month, -1);
  const baseRows = backend.master
    .filter((r) => r.row !== 44)
    .map((r) => ({ row: r.row, name: r.name, unit: r.unit, portal: history.portalOnly.master(r.row, prevMonth) }));

  return (
    <div className="min-w-0 space-y-4">
      <section className="rounded-lg border border-line bg-raised p-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="min-w-0">
            <p className="font-mono text-xs tracking-wide text-copper">{labelMonth(month)} · DELHIVERY AUTOMATION</p>
            <h2 className="text-2xl font-semibold">Delhivery</h2>
            <p className="mt-1 max-w-2xl text-sm text-muted">
              Upload the month’s Expert raw data. The desk reads it client by client, applies the historical relationships between
              client movement, category mix and weight buckets, converts Expert volume to the final shipment number, and writes the
              month in the master Delhivery format.
            </p>
          </div>
          <p className={`rounded-full px-3 py-1 text-xs ${result ? "bg-pine-soft text-pine" : stored ? "bg-ink-soft text-ink" : "bg-copper-soft text-ink"}`}>
            {result ? (stored ? "Recomputed from upload" : "Generated from Expert data") : stored ? "Stored in master" : "Awaiting Expert data"}
          </p>
        </div>
      </section>

      {/* 1 — Expert data input */}
      <Panel kicker="01  INPUT" title="Expert data">
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragging(false);
            const file = e.dataTransfer.files?.[0];
            if (file) void handleFile(file);
          }}
          className={`flex flex-col items-start gap-3 rounded-lg border border-dashed p-4 sm:flex-row sm:items-center sm:justify-between ${dragging ? "border-copper bg-copper-soft" : "border-clay bg-surface"}`}
        >
          <div className="text-sm">
            <p className="font-medium">Delhivery Expert raw file · CSV or Excel</p>
            <p className="mt-1 text-muted">
              Columns <span className="font-mono text-xs">mnt, yr, cl, cl_cat, Delivered, DTO, RTO, Total</span>. The month is read from
              the data. A pivot by cl_cat also works.
            </p>
          </div>
          <div className="flex shrink-0 gap-2">
            <input
              ref={input}
              type="file"
              accept=".csv,.xlsx,.xls,.xlsm"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) void handleFile(file);
              }}
            />
            <button type="button" className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60" disabled={busy} onClick={() => input.current?.click()}>
              {busy ? "Reading…" : upload ? "Replace file" : "Upload Expert data"}
            </button>
            {upload ? (
              <button type="button" className="rounded-md border border-line bg-raised px-3 py-2 text-sm" onClick={() => { remove(month); removeD2cMonth(month); }}>
                Remove
              </button>
            ) : null}
          </div>
        </div>
        {error ? <p className="mt-3 rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">{error}</p> : null}
        {upload ? (
          <dl className="mt-3 grid grid-cols-2 gap-3 text-sm sm:grid-cols-5">
            <Fact label="File" value={<span className="break-all">{upload.fileName}</span>} />
            <Fact label="Month" value={`${labelMonth(month)}${upload.monthSource ? ` · from ${upload.monthSource}` : ""}`} />
            <Fact label="Rows read" value={upload.rows.toLocaleString("en-IN")} />
            <Fact label="Client groups" value={`${Object.keys(upload.clients).length}${upload.unknown.length ? ` · ${upload.unknown.length} new` : ""}`} />
            <Fact label="Expert total" value={`${(Object.values(upload.clients).reduce((a, c) => a + c.total, 0) / 1e6).toFixed(3)} Mn`} />
          </dl>
        ) : null}
        {upload?.unknown.length ? (
          <p className="mt-2 rounded-md bg-copper-soft px-3 py-2 text-sm">
            New cl_cat values kept and treated as Others for category mix: {upload.unknown.join(", ")}.
          </p>
        ) : null}
        <p className="mt-3 text-xs text-muted">
          Backend: Expert client pivots {labelMonth(BACKEND_MONTHS[0])}–{labelMonth(LAST_BACKEND_MONTH)} ({backend.source.history}) and the master
          Delhivery tab {labelMonth(backend.masterMonths[0])}–{labelMonth(backend.masterMonths[backend.masterMonths.length - 1])} ({backend.source.master}).
        </p>
      </Panel>

      <FinalMasterPanel sheet="Delhivery" month={month} baseRows={baseRows} kicker="01b  INPUT · PREVIOUS MONTH" />

      {outcome && !outcome.ok ? <p className="rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">{outcome.error}</p> : null}

      {result ? (
        <Generated
          result={result}
          onAssume={(patch) => setAssumption(month, patch)}
          masterName={finalMaster?.name ?? `built-in master (${BUILT_IN_MASTER.name})`}
          onDownloadMaster={async () => {
            const { buf, name } = await masterForWriting(finalMaster);
            const out = await writeDelhiveryIntoMaster(result, buf, name);
            saveBlob(out.blob, out.fileName);
            return `${labelMonth(result.month)} written into column ${out.column} of the Delhivery tab (${out.cellsWritten} cells). Everything else in the file is unchanged.`;
          }}
          onDownload={async () => {
            const { downloadDelhivery } = await import("@/lib/delhivery/export");
            await downloadDelhivery(result, history.withFinal);
          }}
          anchor={
            deskRun
              ? {
                  current: deskRun.supply.Delhivery.value,
                  apply: () => updateSupply(month, "Delhivery", result.total, "expert"),
                }
              : null
          }
        />
      ) : stored ? (
        <Stored month={month} />
      ) : (
        <Panel kicker="02  OUTPUT" title={`Delhivery ${labelMonth(month)} output`}>
          <p className="text-sm text-muted">
            Upload the {labelMonth(month)} Expert file above. The output is generated on upload, with no manual inputs.
          </p>
        </Panel>
      )}

      <Backtest />

      <DelhiveryClientTimeline expert={history.withFinal.expert} month={month} />
    </div>
  );
}

function Generated({
  result,
  masterName,
  onDownloadMaster,
  onDownload,
  anchor,
  onAssume,
}: {
  result: MonthResult;
  onAssume: (patch: Partial<Assumptions>) => void;
  masterName: string;
  onDownloadMaster: () => Promise<string>;
  onDownload: () => Promise<void>;
  anchor: { current: number | null; apply: () => void } | null;
}) {
  const [downloading, setDownloading] = useState(false);
  const [writing, setWriting] = useState(false);
  const [masterMsg, setMasterMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const r = result;
  const v = r.values;
  const prevTotal = r.rows.find((x) => x.row === 22)?.prev ?? null;
  const yearAgo = r.rows.find((x) => x.row === 22)?.yearAgo ?? null;
  const mon = labelMonth(r.month);
  const prev = labelMonth(r.prevMonth);
  const warn = r.checks.filter((c) => c.level !== "ok").length;

  return (
    <>
      <section className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-6">
        <Kpi label="Total shipments" value={`${fmtMn(r.total, 2)} Mn`} sub={<>MoM <Delta value={prevTotal ? r.total / prevTotal - 1 : null} /></>} strong />
        <Kpi label="YoY" value={<Delta value={yearAgo ? r.total / yearAgo - 1 : null} />} sub={`vs ${labelMonth(r.yearAgoMonth)} ${fmtMn(yearAgo, 1)}`} />
        <Kpi label="Expert → final" value={`${fmtMn(r.expertTotalMn, 2)} × ${fmtPct(r.factor, 1)}`} sub="conversion" />
        <Kpi label="RTO · RVP" value={`${fmtPct(v[4], 1)} · ${fmtPct(v[5], 1)}`} sub="from Expert" />
        <Kpi label="Fashion · Electronics" value={`${fmtPct(v[9], 1)} · ${fmtPct(v[10], 1)}`} sub="items sold" />
        <Kpi label="<3 kg · 3–5 kg" value={`${fmtPct(v[6], 1)} · ${fmtPct(v[7], 1)}`} sub="shipment share" />
      </section>

      {/* 2 — How the month was built */}
      <Panel kicker="02  CALCULATION" title={`How ${mon} was built`}>
        <ol className="space-y-5">
          <Step n={1} title="Expert to final shipments">
            <p className="text-sm">
              Expert total <b>{fmtMn(r.expertTotalMn, 3)} Mn</b> × conversion factor <b>{fmtPct(r.factor, 2)}</b> ={" "}
              <b>{fmtMn(r.total, 3)} Mn</b>.{" "}
              {r.alignment ? (
                <>
                  Delhivery is listed, so the factor comes from the latest quarter aligned to reported numbers (
                  {labelMonth(r.alignment.months[0])}–{labelMonth(r.alignment.months[2])}: master {fmtMn(r.alignment.shipments, 1)} Mn ÷
                  Expert {fmtMn(r.alignment.expertMn, 1)} Mn). Once the quarter that includes {mon} is reported and finalised in the master,
                  its months follow that quarter instead.
                </>
              ) : (
                <>The factor is final ÷ Expert from the latest stored month.</>
              )}{" "}
              The raw Expert number is never used as the final number.
            </p>
            <div className="mt-2 flex flex-wrap gap-1.5">
              {r.calibration.factorHistory.slice(-9).map((x) => (
                <span key={x.month} className="rounded bg-surface px-2 py-0.5 font-mono text-xs text-muted">
                  {labelMonth(x.month)} {fmtPct(x.factor, 1)}
                </span>
              ))}
            </div>
          </Step>

          <Step n={2} title="Player-level movement and weightage">
            <p className="mb-2 text-sm text-muted">
              Each client’s weight is its share of Delhivery’s Expert volume. A client’s change in share, times the calibrated
              pass-through, is its impact on Delhivery’s category share.
            </p>
            <div className="overflow-x-auto">
              <table className="w-full min-w-[640px] text-left text-sm">
                <thead className="text-xs text-muted">
                  <tr>
                    <th className="py-2 font-medium">Client</th>
                    <th className="py-2 font-medium">Category</th>
                    <th className="py-2 text-right font-medium">{prev} (Mn)</th>
                    <th className="py-2 text-right font-medium">{mon} (Mn)</th>
                    <th className="py-2 text-right font-medium">MoM</th>
                    <th className="py-2 text-right font-medium">Weight</th>
                    <th className="py-2 text-right font-medium">Δ weight</th>
                    <th className="py-2 text-right font-medium">Category impact</th>
                  </tr>
                </thead>
                <tbody>
                  {r.clients.map((c) => (
                    <tr key={c.name} className="border-t border-line">
                      <td className="py-1.5 font-medium">{CLIENT_LABEL[c.name] ?? c.name}</td>
                      <td className="py-1.5 text-muted">{c.category}</td>
                      <td className="py-1.5 text-right tabular-nums">{fmtMn(c.prev / 1e6, 2)}</td>
                      <td className="py-1.5 text-right tabular-nums">{fmtMn(c.current / 1e6, 2)}</td>
                      <td className="py-1.5 text-right tabular-nums"><Delta value={c.growth} /></td>
                      <td className="py-1.5 text-right tabular-nums">{fmtPct(c.share, 1)}</td>
                      <td className="py-1.5 text-right tabular-nums"><Pp value={c.deltaShare} /></td>
                      <td className="py-1.5 text-right tabular-nums">{c.category === "Others" ? <span className="text-muted">—</span> : <Pp value={c.categoryImpact} digits={3} />}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </Step>

          <Step n={3} title="Category and demand-side mix">
            <p className="mb-2 text-sm text-muted">
              {mon} share = {prev} master share + β × change in the client group’s share of Expert volume. β is re-estimated from the
              last {r.calibration.categoryWindow.length} stored months ({labelMonth(r.calibration.categoryWindow[0])}–
              {labelMonth(r.calibration.categoryWindow[r.calibration.categoryWindow.length - 1])}). Fashion = FTPL, Ajio, Nykaa,
              Myntra, Jiomart; Electronics = Flipkart, Amazon; Others = all remaining.
            </p>
            <div className="overflow-x-auto">
              <table className="w-full min-w-[560px] text-left text-sm">
                <thead className="text-xs text-muted">
                  <tr>
                    <th className="py-2 font-medium">Driver</th>
                    <th className="py-2 text-right font-medium">Client share {prev} → {mon}</th>
                    <th className="py-2 text-right font-medium">β</th>
                    <th className="py-2 text-right font-medium">{prev}</th>
                    <th className="py-2 text-right font-medium">{mon}</th>
                    <th className="py-2 text-right font-medium">Change</th>
                  </tr>
                </thead>
                <tbody>
                  {r.drivers.map((d) => (
                    <tr key={d.key} className="border-t border-line">
                      <td className="py-1.5 font-medium">{d.label}</td>
                      <td className="py-1.5 text-right tabular-nums">
                        {fmtPct(d.prevClientShare, 1)} → {fmtPct(d.clientShare, 1)}
                      </td>
                      <td className="py-1.5 text-right font-mono text-xs">{d.beta.toFixed(3)}</td>
                      <td className="py-1.5 text-right tabular-nums">{fmtPct(d.prevValue, 2)}</td>
                      <td className="py-1.5 text-right font-semibold tabular-nums">{fmtPct(d.value, 2)}</td>
                      <td className="py-1.5 text-right tabular-nums"><Pp value={d.value - d.prevValue} /></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="mt-3 grid gap-2 sm:grid-cols-3">
              {(
                [
                  ["Fashion", r.categoryVolumes.fashion, r.categoryVolumes.prev[0]],
                  ["Electronics", r.categoryVolumes.electronics, r.categoryVolumes.prev[1]],
                  ["Others", r.categoryVolumes.others, r.categoryVolumes.prev[2]],
                ] as const
              ).map(([label, now, before]) => (
                <div key={label} className="rounded-md bg-surface px-3 py-2 text-sm">
                  <p className="text-xs text-muted">{label} shipments</p>
                  <p className="font-semibold tabular-nums">
                    {fmtMn(now, 2)} Mn <span className="text-xs font-normal"><Delta value={before ? now / before - 1 : null} /></span>
                  </p>
                </div>
              ))}
            </div>
          </Step>

          <Step n={4} title="Weight buckets: category mix + seasonality">
            <p className="mb-2 text-sm text-muted">
              Buckets move with the category mix, not with a flat growth rate: &lt;3 kg {signed(r.calibration.bucket.small[0])} × ΔFashion{" "}
              {signed(r.calibration.bucket.small[1])} × ΔElectronics; 3–5 kg {signed(r.calibration.bucket.mid[0])} × ΔFashion{" "}
              {signed(r.calibration.bucket.mid[1])} × ΔElectronics ({r.calibration.bucket.pairs} stored months). On top, the same calendar
              month in past years ({r.trends.seasonal.years.map((y) => `${labelMonth(y.month)} demand ${y.growth >= 0 ? "+" : ""}${fmtPct(y.growth, 0)}, <3 kg ${y.residSmall >= 0 ? "+" : ""}${(y.residSmall * 100).toFixed(2)} pp`).join("; ")})
              shows how the mix shifts when demand jumps. With demand {r.growth >= 0 ? "+" : ""}
              {fmtPct(r.growth, 1)} this month:
            </p>
            <div className="mb-3 overflow-x-auto">
              <table className="w-full min-w-[460px] text-left text-sm">
                <thead className="text-xs text-muted">
                  <tr>
                    <th className="py-1.5 font-medium">Bucket</th>
                    <th className="py-1.5 text-right font-medium">{prev}</th>
                    <th className="py-1.5 text-right font-medium">Category mix</th>
                    <th className="py-1.5 text-right font-medium">Seasonal</th>
                    <th className="py-1.5 text-right font-medium">{mon}</th>
                  </tr>
                </thead>
                <tbody>
                  {(
                    [
                      ["<3 kg", r.buckets.prev[0], r.buckets.catSmall, r.buckets.seasSmall, r.buckets.small],
                      ["3–5 kg", r.buckets.prev[1], r.buckets.catMid, r.buckets.seasMid, r.buckets.mid],
                      [">5 kg", r.buckets.prev[2], -r.buckets.catSmall - r.buckets.catMid, -r.buckets.seasSmall - r.buckets.seasMid, r.buckets.large],
                    ] as const
                  ).map(([label, p0, cat, seas, now]) => (
                    <tr key={label} className="border-t border-line">
                      <td className="py-1.5 font-medium">{label}</td>
                      <td className="py-1.5 text-right tabular-nums">{fmtPct(p0, 2)}</td>
                      <td className="py-1.5 text-right tabular-nums"><Pp value={cat} /></td>
                      <td className="py-1.5 text-right tabular-nums"><Pp value={seas} /></td>
                      <td className="py-1.5 text-right font-semibold tabular-nums">{fmtPct(now, 2)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="grid gap-2 sm:grid-cols-3">
              {(
                [
                  ["<3 kg", r.buckets.small, r.buckets.prev[0], v[45]],
                  ["3–5 kg", r.buckets.mid, r.buckets.prev[1], v[46]],
                  [">5 kg", r.buckets.large, r.buckets.prev[2], v[47]],
                ] as const
              ).map(([label, now, before, vol]) => (
                <div key={label} className="rounded-md bg-surface px-3 py-2 text-sm">
                  <p className="text-xs text-muted">{label}</p>
                  <p className="font-semibold tabular-nums">
                    {fmtPct(now, 2)} <span className="text-xs font-normal"><Pp value={now - before} /></span>
                  </p>
                  <p className="text-xs text-muted tabular-nums">{fmtMn(vol, 2)} Mn shipments</p>
                </div>
              ))}
            </div>
            <p className="mt-2 text-xs text-muted">
              Rows 45–47 are Total Shipments × these shares, so their volumes rise with the {fmtPct(r.growth, 1)} demand jump even when a
              share falls.
            </p>
          </Step>

          <Step n={5} title="Air, COD, revenue per shipment and yields">
            <div className="grid gap-3 md:grid-cols-3">
              <div className="rounded-md bg-surface p-3 text-sm">
                <p className="text-xs text-muted">Air share</p>
                <p className="font-semibold tabular-nums">
                  {fmtPct(r.air.prev, 2)} → {fmtPct(r.air.value, 2)} <span className="text-xs font-normal"><Pp value={r.air.value - r.air.prev} /></span>
                </p>
                <p className="mt-1 text-xs text-muted">
                  Trend {signedPp(r.air.trend, 3)} + festive/demand uplift {signedPp(r.air.uplift)} (demand {fmtPct(r.growth, 1)} vs normal{" "}
                  {fmtPct(r.trends.normalGrowth, 1)}). Air is mostly light parcels, so it doesn’t rise because &lt;3 kg falls; it rises
                  with peak-demand SLAs.
                </p>
                <label className="mt-2 flex items-center justify-between gap-2 text-xs">
                  <span className="text-muted">Uplift per 10% surge (pp)</span>
                  <NumberInput value={r.air.perSurge} step={0.05} onCommit={(n) => onAssume({ airPerSurge: n ?? 0.1 })} />
                </label>
              </div>
              <div className="rounded-md bg-surface p-3 text-sm">
                <p className="text-xs text-muted">COD share</p>
                <p className="font-semibold tabular-nums">
                  {fmtPct(r.cod.prev, 2)} → {fmtPct(r.cod.value, 2)} <span className="text-xs font-normal"><Pp value={r.cod.value - r.cod.prev} /></span>
                </p>
                <p className="mt-1 text-xs text-muted">
                  Follows the 12-month downward trend of {signedPp(r.cod.trend, 3)} a month ({labelMonth(r.trends.window[0])}–
                  {labelMonth(r.trends.window[r.trends.window.length - 1])}).
                </p>
              </div>
              <div className="rounded-md border border-copper bg-copper-soft p-3 text-sm">
                <p className="text-xs text-muted">Revenue per shipment · input</p>
                <div className="mt-1 flex items-center gap-2">
                  <span className="text-xs">INR</span>
                  <NumberInput value={round2(r.pricing.rps)} step={0.1} onCommit={(n) => onAssume({ rps: n })} wide />
                  {r.pricing.rpsIsOverride ? (
                    <button type="button" className="text-xs text-copper underline" onClick={() => onAssume({ rps: null })}>
                      Use suggested
                    </button>
                  ) : null}
                </div>
                <p className="mt-1 text-xs text-muted">
                  Suggested {r.pricing.suggestedRps.toFixed(2)} = {r.pricing.anchorLabel} revenue per shipment ({r.pricing.anchorRps.toFixed(2)}
                  {r.alignment ? ` = ₹${Math.round(r.alignment.revenueCr).toLocaleString("en-IN")} Cr ÷ ${fmtMn(r.alignment.shipments, 1)} Mn` : ""}) ×
                  weight-mix effect ×{r.pricing.mixRatio.toFixed(4)} × price trend {signedPctTxt(r.trends.rpsDrift)}. Yields scale ×
                  {r.pricing.scale.toFixed(4)} so Σ yield × mix = this input:
                </p>
                <p className="mt-1 font-mono text-xs tabular-nums">
                  &lt;3 kg {r.pricing.yields[0].toFixed(2)} · 3–5 kg {r.pricing.yields[1].toFixed(2)} · &gt;5 kg {r.pricing.yields[2].toFixed(2)}
                </p>
              </div>
            </div>
          </Step>
        </ol>
      </Panel>

      {/* 3 — Output in master format */}
      <Panel
        kicker="03  OUTPUT"
        title={`Delhivery ${mon} — master format`}
        action={
          <div className="flex flex-wrap gap-2">
            {anchor ? (
              <button type="button" className="rounded-md border border-line bg-surface px-3 py-2 text-sm" onClick={anchor.apply}>
                {anchor.current != null && Math.abs(anchor.current - r.total) < 1e-6 ? "Anchor set in month run ✓" : "Use as Delhivery anchor in month run"}
              </button>
            ) : null}
            <button
              type="button"
              disabled={writing}
              className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60"
              onClick={async () => {
                setWriting(true);
                setMasterMsg(null);
                try {
                  setMasterMsg({ ok: true, text: await onDownloadMaster() });
                } catch (e) {
                  setMasterMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
                } finally {
                  setWriting(false);
                }
              }}
            >
              {writing ? "Writing master…" : `Download master file with ${mon}`}
            </button>
            <button
              type="button"
              disabled={downloading}
              className="rounded-md border border-line bg-surface px-3 py-2 text-sm disabled:opacity-60"
              onClick={async () => {
                setDownloading(true);
                try {
                  await onDownload();
                } finally {
                  setDownloading(false);
                }
              }}
            >
              {downloading ? "Building…" : "Calculation workbook"}
            </button>
          </div>
        }
      >
        <div className="mb-3 flex flex-col gap-2 rounded-md bg-surface px-3 py-2 text-sm sm:flex-row sm:items-center sm:justify-between">
          <p className="min-w-0">
            <span className="text-muted">Master file: </span>
            <span className="break-all font-medium">{masterName}</span>
            <span className="text-muted"> · {mon} is written into the Delhivery tab only, in the column after {prev}; all other tabs stay as they are. Change the file under “Previous month final master”.</span>
          </p>
        </div>
        {masterMsg ? (
          <p className={`mb-3 rounded-md px-3 py-2 text-sm ${masterMsg.ok ? "bg-pine-soft text-pine" : "bg-brick-soft text-brick"}`}>{masterMsg.text}</p>
        ) : null}
        <p className="mb-3 text-sm text-muted">
          Same rows and par_ids as the master Delhivery tab. Derived rows (Others %, Forward, Revenue, COD, bucket volumes…) are written
          as the master’s own formulas; the calculation workbook shows every step behind the inputs.
        </p>
        <OutputTable rows={r.rows} monthLabel={mon} prevLabel={prev} />
      </Panel>

      {/* 4 — Validation */}
      <Panel kicker="04  VALIDATION" title={`Checked against history${warn ? ` · ${warn} to review` : ""}`}>
        <div className="grid gap-4 lg:grid-cols-[1fr_1.1fr]">
          <ul className="space-y-2">
            {r.checks.map((c) => (
              <CheckItem key={c.title} check={c} />
            ))}
          </ul>
          <div className="min-w-0">
            <p className="mb-1 text-xs text-muted">Total shipments, Mn · {mon} highlighted</p>
            <div className="h-60 w-full">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={r.trend.map((t) => ({ label: labelMonth(t.month), value: t.total, gen: t.generated }))} margin={{ top: 8, right: 4, left: 0, bottom: 0 }}>
                  <CartesianGrid stroke="#e3d7c6" vertical={false} />
                  <XAxis dataKey="label" tick={{ fill: "#6f675e", fontSize: 10 }} axisLine={false} tickLine={false} interval={1} />
                  <YAxis tick={{ fill: "#6f675e", fontSize: 11 }} axisLine={false} tickLine={false} width={36} />
                  <Tooltip
                    cursor={{ fill: "#f6e4d6" }}
                    contentStyle={{ background: "#fffdf8", border: "1px solid #e3d7c6", borderRadius: 10, fontSize: 12 }}
                    formatter={(val) => [`${fmtMn(Number(val), 2)} Mn`, "Total"]}
                  />
                  <Bar dataKey="value" radius={[3, 3, 0, 0]} maxBarSize={26}>
                    {r.trend.map((t) => (
                      <Cell key={t.month} fill={t.generated ? "#b4532a" : "#c4a484"} />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>
      </Panel>
    </>
  );
}

function Stored({ month }: { month: string }) {
  const rows = storedMonthRows(month).filter((r) => r.value != null);
  return (
    <Panel kicker="02  OUTPUT" title={`Delhivery ${labelMonth(month)} — stored master values`}>
      <p className="mb-3 text-sm text-muted">
        {labelMonth(month)} is already in the master file. Upload its Expert file to replay the method on it, or pick the next month in
        the month selector and upload that month’s Expert data.
      </p>
      <OutputTable
        rows={rows.map((r) => ({ ...r, source: "blank" as Source, note: "", yearAgo: null, value: r.value, prev: r.prev }))}
        monthLabel={labelMonth(month)}
        prevLabel="Prev month"
        hideSource
      />
    </Panel>
  );
}

function Backtest() {
  const lines = useMemo(() => backtest(6), []);
  return (
    <Panel kicker="05  METHOD CHECK" title="Replay on stored months">
      <p className="mb-3 text-sm text-muted">
        Each stored month is regenerated from its own Expert pivot and the previous month, then compared with the master. This is how
        you can trust the {labelMonth(lines[lines.length - 1]?.month ?? LAST_BACKEND_MONTH)}→next step.
      </p>
      <div className="overflow-x-auto">
        <table className="w-full min-w-[620px] text-left text-sm">
          <thead className="text-xs text-muted">
            <tr>
              <th className="py-2 font-medium">Month</th>
              <th className="py-2 text-right font-medium">Total · model / master</th>
              <th className="py-2 text-right font-medium">Fashion</th>
              <th className="py-2 text-right font-medium">Electronics</th>
              <th className="py-2 text-right font-medium">&lt;3 kg</th>
            </tr>
          </thead>
          <tbody>
            {lines.map((l) => (
              <tr key={l.month} className="border-t border-line">
                <td className="py-1.5 font-medium">{labelMonth(l.month)}</td>
                <td className="py-1.5 text-right tabular-nums">
                  {fmtMn(l.total[0], 2)} / {fmtMn(l.total[1], 2)}
                </td>
                <ShareCell pair={l.fashion} />
                <ShareCell pair={l.electronics} />
                <ShareCell pair={l.small} />
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </Panel>
  );
}

function ShareCell({ pair }: { pair: [number, number] }) {
  const gap = (pair[0] - pair[1]) * 100;
  return (
    <td className="py-1.5 text-right tabular-nums">
      {fmtPct(pair[0], 2)} / {fmtPct(pair[1], 2)}{" "}
      <span className={`text-xs ${Math.abs(gap) <= 0.25 ? "text-pine" : "text-copper"}`}>
        ({gap >= 0 ? "+" : ""}
        {gap.toFixed(2)} pp)
      </span>
    </td>
  );
}


function DelhiveryClientTimeline({ expert, month }: { expert: Record<string, ExpertMonth>; month: string }) {
  const { months, rows } = useMemo(() => buildDelhiveryTimeline(expert), [expert]);
  return (
    <ClientTimeline
      kicker="06  CLIENT TIMELINE"
      title="Client performance timeline — who is gaining, who is declining"
      basis="Delhivery Expert total per client group: Delivered + DTO + RTO, per day of the month"
      months={months}
      rows={rows}
      currentMonth={month}
      defaultTop={25}
    />
  );
}
