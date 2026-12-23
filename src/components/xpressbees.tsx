import { useMemo, useRef, useState } from "react";
import { Delta } from "@/components/charts";
import { FinalMasterPanel } from "@/components/final-master-panel";
import { ClientTimeline } from "@/components/client-timeline";
import { buildXbTimeline } from "@/lib/xpressbees/timeline";
import type { XbMonth } from "@/lib/xpressbees/data";
import { CheckItem, Fact, Kpi, NumberInput, OutputTable, Panel, Pp, Step, TrendBars } from "@/components/player-ui";
import { fmtMn, fmtPct, labelMonth, shiftMonth } from "@/lib/logistics/model";
import { useDesk } from "@/lib/logistics/store";
import { masterForWriting, useFinalMaster } from "@/lib/players/finalMaster";
import { round2, signed, signedPctTxt, signedPp } from "@/lib/players/format";
import { BUILT_IN_MASTER, saveBlob } from "@/lib/players/master";
import { backend, BACKEND_MONTHS, LAST_BACKEND_MONTH } from "@/lib/xpressbees/data";
import { buildHistory, storedMonthRows, type ClientLine, type MonthResult } from "@/lib/xpressbees/engine";
import { parseXbFiles } from "@/lib/xpressbees/parse";
import { useXbResults, useXpressbees, writeXbIntoMaster } from "@/lib/xpressbees/store";

export function XpressbeesWorkspace({ month }: { month: string }) {
  const uploads = useXpressbees((s) => s.uploads);
  const save = useXpressbees((s) => s.save);
  const remove = useXpressbees((s) => s.remove);
  const setAssumption = useXpressbees((s) => s.setAssumption);
  const setMonth = useDesk((s) => s.setMonth);
  const deskRun = useDesk((s) => s.runs[month]);
  const updateSupply = useDesk((s) => s.updateSupply);
  const finalMaster = useFinalMaster((s) => s.info);
  const outcomes = useXbResults();
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [dragging, setDragging] = useState(false);
  const input = useRef<HTMLInputElement>(null);

  const upload = uploads[month];
  const outcome = outcomes[month];
  const result = outcome?.ok ? outcome.result : null;
  const stored = backend.masterMonths.includes(month);

  async function handleFiles(list: FileList | File[]) {
    const files = Array.from(list);
    if (!files.length) return;
    setError(null);
    setBusy(true);
    try {
      const parsed = parseXbFiles(await Promise.all(files.map(async (f) => ({ name: f.name, data: await f.arrayBuffer() }))));
      save(parsed);
      if (parsed.month !== month) setMonth(parsed.month);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(false);
      if (input.current) input.current.value = "";
    }
  }

  const portalOnly = useMemo(() => {
    const generated = Object.entries(outcomes)
      .filter(([m, o]) => o.ok && !BACKEND_MONTHS.includes(m))
      .map(([m, o]) => ({ month: m, expert: uploads[m].data, values: (o as { ok: true; result: MonthResult }).result.values }));
    return buildHistory(generated);
  }, [outcomes, uploads]);
  const prevMonth = shiftMonth(month, -1);
  const baseRows = backend.master
    .filter((r) => r.name && r.row <= 43)
    .map((r) => ({ row: r.row, name: r.name, unit: r.unit, portal: portalOnly.master(r.row, prevMonth) }));

  const fwT = upload ? Object.values(upload.data.fw).reduce((a, b) => a + b, 0) : 0;
  const rvpT = upload ? Object.values(upload.data.rvp).reduce((a, b) => a + b, 0) : 0;

  return (
    <div className="min-w-0 space-y-4">
      <section className="rounded-lg border border-line bg-raised p-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="min-w-0">
            <p className="font-mono text-xs tracking-wide text-copper">{labelMonth(month)} · XPRESSBEES AUTOMATION</p>
            <h2 className="text-2xl font-semibold">Xpressbees</h2>
            <p className="mt-1 max-w-2xl text-sm text-muted">
              Upload the month’s Expert data (forward and reverse). Shipments are taken exactly as provided. The desk reads every client,
              maps it to its group and category, measures how the client mix moved, and carries that into the master Xpressbees format.
            </p>
          </div>
          <p className={`rounded-full px-3 py-1 text-xs ${result ? "bg-pine-soft text-pine" : stored ? "bg-ink-soft text-ink" : "bg-copper-soft text-ink"}`}>
            {result ? (stored ? "Recomputed from upload" : "Generated from Expert data") : stored ? "Stored in master" : "Awaiting Expert data"}
          </p>
        </div>
      </section>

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
            if (e.dataTransfer.files?.length) void handleFiles(e.dataTransfer.files);
          }}
          className={`flex flex-col items-start gap-3 rounded-lg border border-dashed p-4 sm:flex-row sm:items-center sm:justify-between ${dragging ? "border-copper bg-copper-soft" : "border-clay bg-surface"}`}
        >
          <div className="text-sm">
            <p className="font-medium">XpressBees Expert data · FW and RVP</p>
            <p className="mt-1 text-muted">
              The raw day-wise exports (select the FW and RVP files together), the shipment-analysis workbook with “October - FW / RVP
              Raw Data” tabs, or a table with Client, FW and RVP columns. The month is read from the dates.
            </p>
          </div>
          <div className="flex shrink-0 gap-2">
            <input
              ref={input}
              type="file"
              multiple
              accept=".csv,.xlsx,.xls,.xlsm"
              className="hidden"
              onChange={(e) => {
                if (e.target.files?.length) void handleFiles(e.target.files);
              }}
            />
            <button type="button" className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60" disabled={busy} onClick={() => input.current?.click()}>
              {busy ? "Reading…" : upload ? "Replace files" : "Upload Expert data"}
            </button>
            {upload ? (
              <button type="button" className="rounded-md border border-line bg-raised px-3 py-2 text-sm" onClick={() => remove(month)}>
                Remove
              </button>
            ) : null}
          </div>
        </div>
        {error ? <p className="mt-3 rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">{error}</p> : null}
        {upload ? (
          <dl className="mt-3 grid grid-cols-2 gap-3 text-sm sm:grid-cols-5">
            <Fact label="Files" value={<span className="break-all">{upload.fileNames.join(", ")}</span>} />
            <Fact label="Month" value={labelMonth(month)} />
            <Fact label="Raw clients" value={`${upload.rawClients.toLocaleString("en-IN")}${upload.data.unmapped.length ? ` · ${upload.data.unmapped.length} new` : ""}`} />
            <Fact label="FW" value={`${(fwT / 1e6).toFixed(3)} Mn · ${upload.data.fwDays} days`} />
            <Fact label="RVP" value={upload.data.hasRvp ? `${(rvpT / 1e6).toFixed(3)} Mn · ${upload.data.rvpDays} days` : "not provided"} />
          </dl>
        ) : null}
        {upload?.notes.length ? <p className="mt-2 rounded-md bg-copper-soft px-3 py-2 text-sm">{upload.notes.join(" ")}</p> : null}
        {upload?.data.unmapped.length ? (
          <p className="mt-2 text-xs text-muted">
            New client names (counted as Others / Unclassified): {upload.data.unmapped.slice(0, 12).join(", ")}
            {upload.data.unmapped.length > 12 ? ` …and ${upload.data.unmapped.length - 12} more` : ""}.
          </p>
        ) : null}
        <p className="mt-3 text-xs text-muted">
          Backend: {Object.keys(backend.clients).length.toLocaleString("en-IN")} clients, {labelMonth(BACKEND_MONTHS[0])}–{labelMonth(LAST_BACKEND_MONTH)} FW
          (RVP from {labelMonth(backend.rvpMonths[0])}) from {backend.source.history}, with its group / category mapping; master Xpressbees tab{" "}
          {labelMonth(backend.masterMonths[0])}–{labelMonth(backend.masterMonths[backend.masterMonths.length - 1])}.
        </p>
      </Panel>

      <FinalMasterPanel sheet="Xpressbees" month={month} baseRows={baseRows} kicker="01b  INPUT · PREVIOUS MONTH" />

      {outcome && !outcome.ok ? <p className="rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">{outcome.error}</p> : null}

      {result ? (
        <Generated
          result={result}
          masterName={finalMaster?.name ?? `built-in master (${BUILT_IN_MASTER.name})`}
          onRps={(n) => setAssumption(month, { rps: n })}
          onDownloadMaster={async () => {
            const { buf, name } = await masterForWriting(finalMaster);
            const out = await writeXbIntoMaster(result, buf, name);
            saveBlob(out.blob, out.fileName);
            return `${labelMonth(result.month)} written into column ${out.column} of the Xpressbees tab (${out.cellsWritten} cells). Everything else in the file is unchanged.`;
          }}
          anchor={deskRun ? { current: deskRun.supply.Xpressbees.value, apply: () => updateSupply(month, "Xpressbees", result.total, "expert") } : null}
        />
      ) : stored ? (
        <Panel kicker="02  OUTPUT" title={`Xpressbees ${labelMonth(month)} — stored master values`}>
          <p className="mb-3 text-sm text-muted">
            {labelMonth(month)} is already in the master. Pick the next month in the month selector and upload that month’s Expert data.
          </p>
          <OutputTable
            rows={storedMonthRows(month)
              .filter((r) => r.value != null)
              .map((r) => ({ ...r, source: "blank" as const, note: "", yearAgo: null }))}
            monthLabel={labelMonth(month)}
            prevLabel="Prev month"
            hideSource
          />
        </Panel>
      ) : (
        <Panel kicker="02  OUTPUT" title={`Xpressbees ${labelMonth(month)} output`}>
          <p className="text-sm text-muted">Upload the {labelMonth(month)} Expert files above. The output is generated on upload.</p>
        </Panel>
      )}

      <XbClientTimeline expert={portalOnly.expert} month={month} />
    </div>
  );
}

function Generated({
  result: r,
  masterName,
  onRps,
  onDownloadMaster,
  anchor,
}: {
  result: MonthResult;
  masterName: string;
  onRps: (n: number | null) => void;
  onDownloadMaster: () => Promise<string>;
  anchor: { current: number | null; apply: () => void } | null;
}) {
  const [writing, setWriting] = useState(false);
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const [showAll, setShowAll] = useState(false);
  const v = r.values;
  const mon = labelMonth(r.month);
  const prev = labelMonth(r.prevMonth);
  const prevTotal = r.rows.find((x) => x.row === 22)?.prev ?? null;
  const yearAgo = r.rows.find((x) => x.row === 22)?.yearAgo ?? null;
  const warn = r.checks.filter((c) => c.level !== "ok").length;
  const active = r.clients.filter((c) => c.current || c.prev);
  const listed = showAll ? active.slice(0, 60) : active.slice(0, 15);
  const restCur = active.slice(listed.length).reduce((a, c) => a + c.current, 0);
  const restPrev = active.slice(listed.length).reduce((a, c) => a + c.prev, 0);
  const movers = [...active].filter((c) => c.prev > 0 && c.current > 0).sort((a, b) => b.current - b.prev - (a.current - a.prev));
  const gainers = movers.slice(0, 5);
  const decliners = movers.slice(-5).reverse();
  const newClients = active.filter((c) => c.status === "new").sort((a, b) => b.current - a.current).slice(0, 5);
  const lost = active.filter((c) => c.status === "lost").sort((a, b) => b.prev - a.prev).slice(0, 5);

  return (
    <>
      <section className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-6">
        <Kpi label="Total shipments" value={`${fmtMn(r.total, 2)} Mn`} sub={<>MoM <Delta value={prevTotal ? r.total / prevTotal - 1 : null} /></>} strong />
        <Kpi label="YoY" value={<Delta value={yearAgo ? r.total / yearAgo - 1 : null} />} sub={`vs ${labelMonth(r.yearAgoMonth)} ${fmtMn(yearAgo, 1)}`} />
        <Kpi label="Forward · Reverse" value={`${fmtMn(r.fw, 2)} · ${fmtMn(r.rvp, 2)}`} sub={r.rvpEstimated ? "RVP estimated" : "Expert, as provided"} />
        <Kpi label="Clients · top-5 share" value={`${r.clientCount.toLocaleString("en-IN")} · ${fmtPct(r.top5Share, 0)}`} sub="FW basis" />
        <Kpi label="Horizontal · Fashion" value={`${fmtPct(v[14], 1)} · ${fmtPct(v[9], 1)}`} sub="master shares" />
        <Kpi label="Air · <3 kg" value={`${fmtPct(v[12], 2)} · ${fmtPct(v[6], 1)}`} sub="master shares" />
      </section>

      <Panel kicker="02  CALCULATION" title={`How ${mon} was built`}>
        <ol className="space-y-5">
          <Step n={1} title="Shipments exactly as provided">
            <p className="text-sm">
              Forward <b>{fmtMn(r.fw, 3)} Mn</b> + Reverse <b>{fmtMn(r.rvp, 3)} Mn</b> = Total <b>{fmtMn(r.total, 3)} Mn</b>. No conversion
              factor and no forecast: the stored master already equals Expert FW + RVP (Sep'26 26.7602 Mn).
              {r.rvpEstimated ? " No RVP file was given, so Reverse is estimated from last month’s RVP % and flagged." : ""} RVP % ={" "}
              {fmtPct(v[5], 2)}.
            </p>
          </Step>

          <Step n={2} title="Client-level movement">
            <p className="mb-2 text-sm text-muted">
              Every raw client name is mapped to its consolidated client, client group and business category (mapping from the analysis
              workbook). Weight = share of FW volume, so months with and without RVP compare like for like.
            </p>
            <div className="overflow-x-auto">
              <table className="w-full min-w-[720px] text-left text-sm">
                <thead className="text-xs text-muted">
                  <tr>
                    <th className="py-2 font-medium">Client</th>
                    <th className="py-2 font-medium">Group</th>
                    <th className="py-2 font-medium">Category</th>
                    <th className="py-2 text-right font-medium">{prev} (Mn)</th>
                    <th className="py-2 text-right font-medium">{mon} (Mn)</th>
                    <th className="py-2 text-right font-medium">MoM</th>
                    <th className="py-2 text-right font-medium">Weight</th>
                    <th className="py-2 text-right font-medium">Δ weight</th>
                  </tr>
                </thead>
                <tbody>
                  {listed.map((c) => (
                    <ClientRow key={c.name} c={c} />
                  ))}
                  <tr className="border-t border-line text-muted">
                    <td className="py-1.5" colSpan={3}>
                      {active.length - listed.length} other clients
                    </td>
                    <td className="py-1.5 text-right tabular-nums">{fmtMn(restPrev / 1e6, 2)}</td>
                    <td className="py-1.5 text-right tabular-nums">{fmtMn(restCur / 1e6, 2)}</td>
                    <td className="py-1.5 text-right tabular-nums"><Delta value={restPrev ? restCur / restPrev - 1 : null} /></td>
                    <td colSpan={2} />
                  </tr>
                </tbody>
              </table>
            </div>
            <button type="button" className="mt-2 text-sm text-copper underline underline-offset-2" onClick={() => setShowAll(!showAll)}>
              {showAll ? "Show top 15" : "Show top 60 clients"}
            </button>
            <div className="mt-3 grid gap-3 md:grid-cols-2">
              <MoverList title="Biggest gains (Mn)" items={gainers} />
              <MoverList title="Biggest declines (Mn)" items={decliners} />
              {newClients.length ? <MoverList title="New this month" items={newClients} /> : null}
              {lost.length ? <MoverList title="Stopped shipping" items={lost} /> : null}
            </div>
          </Step>

          <Step n={3} title="Mix shares from client movement">
            <p className="mb-2 text-sm text-muted">
              {mon} share = {prev} master share + β × change in the client group’s share. β comes from {r.calibration.pairs.length} monthly
              changes ({labelMonth(r.calibration.pairs[0][1])}–{labelMonth(r.calibration.pairs[r.calibration.pairs.length - 1][1])}); where the
              client link is not reliable (correlation below 0.3), the share follows its own 12-month trend instead.
            </p>
            <div className="overflow-x-auto">
              <table className="w-full min-w-[620px] text-left text-sm">
                <thead className="text-xs text-muted">
                  <tr>
                    <th className="py-2 font-medium">Driver</th>
                    <th className="py-2 font-medium">Basis</th>
                    <th className="py-2 text-right font-medium">Client share {prev} → {mon}</th>
                    <th className="py-2 text-right font-medium">Link</th>
                    <th className="py-2 text-right font-medium">{prev}</th>
                    <th className="py-2 text-right font-medium">{mon}</th>
                    <th className="py-2 text-right font-medium">Change</th>
                  </tr>
                </thead>
                <tbody>
                  {r.drivers.map((d) => (
                    <tr key={d.key} className="border-t border-line">
                      <td className="py-1.5 font-medium">{d.label}</td>
                      <td className="py-1.5 text-muted">{d.basis}</td>
                      <td className="py-1.5 text-right tabular-nums">
                        {fmtPct(d.prevClient, 1)} → {fmtPct(d.client, 1)}
                      </td>
                      <td className="py-1.5 text-right font-mono text-xs">
                        {d.mode === "client" ? `β ${d.beta.toFixed(3)} · r ${d.corr.toFixed(2)}` : `trend ${signedPp(d.trend, 3)}/mo`}
                      </td>
                      <td className="py-1.5 text-right tabular-nums">{fmtPct(d.prevValue, 2)}</td>
                      <td className="py-1.5 text-right font-semibold tabular-nums">{fmtPct(d.value, 2)}</td>
                      <td className="py-1.5 text-right tabular-nums"><Pp value={d.value - d.prevValue} /></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </Step>

          <Step n={4} title="Weight buckets: category mix + seasonality">
            <p className="mb-2 text-sm text-muted">
              Response per 1 pp change: &lt;3 kg {signed(r.calibration.bucket.small[0])} × ΔFashion {signed(r.calibration.bucket.small[1])} ×
              ΔElectronics; 3–5 kg {signed(r.calibration.bucket.mid[0])} × ΔFashion {signed(r.calibration.bucket.mid[1])} × ΔElectronics
              {r.calibration.bucket.source === "delhivery"
                ? " — taken from the Delhivery calibration, because the Xpressbees master history is too flat to show a logical category → weight link."
                : ` — calibrated on ${r.calibration.bucket.pairs} Xpressbees master months.`}{" "}
              Seasonal: same calendar month in past years ({r.trends.seasonal.years.map((y) => `${labelMonth(y.month)} demand ${fmtPct(y.growth, 0)}`).join("; ") || "none"}).
            </p>
            <div className="grid gap-2 sm:grid-cols-3">
              {(
                [
                  ["<3 kg", r.buckets.small, r.buckets.prev[0], r.buckets.catSmall, r.buckets.seasSmall],
                  ["3–5 kg", r.buckets.mid, r.buckets.prev[1], r.buckets.catMid, r.buckets.seasMid],
                  [">5 kg", r.buckets.large, r.buckets.prev[2], -r.buckets.catSmall - r.buckets.catMid, -r.buckets.seasSmall - r.buckets.seasMid],
                ] as const
              ).map(([label, now, before, cat, seas]) => (
                <div key={label} className="rounded-md bg-surface px-3 py-2 text-sm">
                  <p className="text-xs text-muted">{label}</p>
                  <p className="font-semibold tabular-nums">
                    {fmtPct(now, 2)} <span className="text-xs font-normal"><Pp value={now - before} /></span>
                  </p>
                  <p className="text-xs text-muted">
                    mix {signedPp(cat)} · seasonal {signedPp(seas)}
                  </p>
                </div>
              ))}
            </div>
          </Step>

          <Step n={5} title="RTO, COD, revenue per shipment and yields">
            <div className="grid gap-3 md:grid-cols-3">
              <div className="rounded-md bg-surface p-3 text-sm">
                <p className="text-xs text-muted">RTO (not in Expert data)</p>
                <p className="font-semibold tabular-nums">
                  {fmtPct(r.rto.prev, 2)} → {fmtPct(r.rto.value, 2)}
                </p>
                <p className="mt-1 text-xs text-muted">12-month trend {signedPp(r.rto.trend, 3)} a month.</p>
                <p className="mt-2 text-xs text-muted">COD</p>
                <p className="font-semibold tabular-nums">
                  {fmtPct(r.cod.prev, 2)} → {fmtPct(r.cod.value, 2)}
                </p>
                <p className="mt-1 text-xs text-muted">12-month trend {signedPp(r.cod.trend, 3)} a month.</p>
              </div>
              <div className="rounded-md border border-copper bg-copper-soft p-3 text-sm md:col-span-2">
                <p className="text-xs text-muted">Revenue per shipment · input</p>
                <div className="mt-1 flex items-center gap-2">
                  <span className="text-xs">INR</span>
                  <NumberInput value={round2(r.pricing.rps)} step={0.1} onCommit={(n) => onRps(n)} wide />
                  {r.pricing.rpsIsOverride ? (
                    <button type="button" className="text-xs text-copper underline" onClick={() => onRps(null)}>
                      Use suggested
                    </button>
                  ) : null}
                </div>
                <p className="mt-1 text-xs text-muted">
                  Suggested {r.pricing.suggestedRps.toFixed(2)} = {prev} yields at the new weight mix ({r.pricing.mixAtPrevYields.toFixed(2)}) × price
                  trend {signedPctTxt(r.trends.rpsDrift)}. Yields scale ×{r.pricing.scale.toFixed(4)} so Σ yield × mix = this input:
                </p>
                <p className="mt-1 font-mono text-xs tabular-nums">
                  &lt;3 kg {r.pricing.yields[0].toFixed(2)} · 3–7 kg {r.pricing.yields[1].toFixed(2)} · &gt;7 kg {r.pricing.yields[2].toFixed(2)}
                </p>
              </div>
            </div>
          </Step>
        </ol>
      </Panel>

      <Panel
        kicker="03  OUTPUT"
        title={`Xpressbees ${mon} — master format`}
        action={
          <div className="flex flex-wrap gap-2">
            {anchor ? (
              <button type="button" className="rounded-md border border-line bg-surface px-3 py-2 text-sm" onClick={anchor.apply}>
                {anchor.current != null && Math.abs(anchor.current - r.total) < 1e-6 ? "Anchor set in month run ✓" : "Use as Xpressbees anchor in month run"}
              </button>
            ) : null}
            <button
              type="button"
              disabled={writing}
              className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60"
              onClick={async () => {
                setWriting(true);
                setMsg(null);
                try {
                  setMsg({ ok: true, text: await onDownloadMaster() });
                } catch (e) {
                  setMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
                } finally {
                  setWriting(false);
                }
              }}
            >
              {writing ? "Writing master…" : `Download master file with ${mon}`}
            </button>
          </div>
        }
      >
        <p className="mb-3 rounded-md bg-surface px-3 py-2 text-sm">
          <span className="text-muted">Master file: </span>
          <span className="break-all font-medium">{masterName}</span>
          <span className="text-muted">
            {" "}
            · {mon} is written into the Xpressbees tab only, in the column after {prev}; derived rows use the master’s own formulas.
          </span>
        </p>
        {msg ? <p className={`mb-3 rounded-md px-3 py-2 text-sm ${msg.ok ? "bg-pine-soft text-pine" : "bg-brick-soft text-brick"}`}>{msg.text}</p> : null}
        <OutputTable rows={r.rows} monthLabel={mon} prevLabel={prev} />
      </Panel>

      <Panel kicker="04  VALIDATION" title={`Checked against history${warn ? ` · ${warn} to review` : ""}`}>
        <div className="grid gap-4 lg:grid-cols-[1fr_1.1fr]">
          <ul className="space-y-2">
            {r.checks.map((c) => (
              <CheckItem key={c.title} check={c} />
            ))}
          </ul>
          <TrendBars data={r.trend.map((t) => ({ label: labelMonth(t.month), value: t.total, gen: t.generated }))} highlight={mon} />
        </div>
      </Panel>
    </>
  );
}

function ClientRow({ c }: { c: ClientLine }) {
  return (
    <tr className="border-t border-line">
      <td className="max-w-[16rem] truncate py-1.5 font-medium" title={c.name}>
        {c.name}
        {c.status === "new" ? <span className="ml-1 rounded bg-pine-soft px-1 text-xs text-pine">new</span> : null}
      </td>
      <td className="py-1.5 text-muted">{c.group}</td>
      <td className="py-1.5 text-muted">{c.category}</td>
      <td className="py-1.5 text-right tabular-nums">{fmtMn(c.prev / 1e6, 2)}</td>
      <td className="py-1.5 text-right tabular-nums">{fmtMn(c.current / 1e6, 2)}</td>
      <td className="py-1.5 text-right tabular-nums"><Delta value={c.growth} /></td>
      <td className="py-1.5 text-right tabular-nums">{fmtPct(c.share, 1)}</td>
      <td className="py-1.5 text-right tabular-nums"><Pp value={c.deltaShare} /></td>
    </tr>
  );
}

function MoverList({ title, items }: { title: string; items: ClientLine[] }) {
  return (
    <div className="min-w-0 rounded-md bg-surface p-3 text-sm">
      <p className="mb-1 text-xs text-muted">{title}</p>
      <ul className="space-y-0.5">
        {items.map((c) => (
          <li key={c.name} className="flex justify-between gap-3">
            <span className="min-w-0 truncate" title={c.name}>{c.name}</span>
            <span className="shrink-0 tabular-nums">
              {c.status === "new" ? `+${fmtMn(c.current / 1e6, 2)}` : c.status === "lost" ? `−${fmtMn(c.prev / 1e6, 2)}` : `${c.current >= c.prev ? "+" : "−"}${fmtMn(Math.abs(c.current - c.prev) / 1e6, 2)}`}
            </span>
          </li>
        ))}
      </ul>
    </div>
  );
}

function XbClientTimeline({ expert, month }: { expert: Record<string, XbMonth>; month: string }) {
  const { months, rows } = useMemo(() => buildXbTimeline(expert), [expert]);
  return (
    <ClientTimeline
      kicker="05  CLIENT TIMELINE"
      title="Client performance timeline — who is gaining, who is declining"
      basis="XpressBees Expert FW per day + RVP per day, consolidated clients; Jun→Jul on FW only because May–Jun have no RVP file"
      months={months}
      rows={rows}
      currentMonth={month}
      defaultTop={30}
    />
  );
}
