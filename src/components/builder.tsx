import { useState } from "react";
import { createRun, type ParsedUpload } from "@/lib/logistics/engine";
import { fmtMn, fmtPct, labelMonth, THREE_PL } from "@/lib/logistics/model";
import { parseDemandFile } from "@/lib/logistics/parse";
import { useDesk } from "@/lib/logistics/store";

export function Builder() {
  const month = useDesk((s) => s.month);
  const run = useDesk((s) => s.runs[s.month]);
  const saveRun = useDesk((s) => s.saveRun);
  const updateActual = useDesk((s) => s.updateActual);
  const updateCaptive = useDesk((s) => s.updateCaptive);
  const updateSupply = useDesk((s) => s.updateSupply);
  const carry = useDesk((s) => s.carry);
  const split = useDesk((s) => s.split);
  const clearRun = useDesk((s) => s.clearRun);
  const setMonth = useDesk((s) => s.setMonth);
  const [upload, setUpload] = useState<ParsedUpload | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [target, setTarget] = useState(month);

  async function onFile(file: File) {
    setError(null);
    try {
      const buf = await file.arrayBuffer();
      const parsed = parseDemandFile(buf, file.name);
      setUpload(parsed);
      const nextMonth = parsed.detectedMonth ?? target;
      setTarget(nextMonth);
      setMonth(nextMonth);
      if (parsed.players.length) saveRun(createRun(parsed, nextMonth));
    } catch (err) {
      setError(err instanceof Error ? err.message : "Could not read that workbook.");
    }
  }

  return (
    <section className="border-b border-line bg-surface">
      <div className="mx-auto grid max-w-6xl gap-6 px-4 py-5 lg:grid-cols-[1.1fr_0.9fr]">
        <div>
          <p className="font-mono text-xs tracking-wide text-copper">MONTH RUN</p>
          <h2 className="mt-1 text-xl font-semibold">Map demand into the master model</h2>
          <p className="mt-2 max-w-xl text-sm leading-relaxed text-muted">
            Upload the monthly all-players sheet. Gross GMV, AOV, ASP, cancellation, and RVP are mapped by player name.
            Shipments follow the Demand_Data chain. Expert anchors and RSC are never invented.
          </p>
          <label className="mt-4 flex cursor-pointer flex-col items-start gap-1 rounded-lg border border-dashed border-clay bg-raised px-4 py-4">
            <span className="text-sm font-medium">Choose the demand workbook</span>
            <span className="text-xs text-muted">Excel file, All players sheet. Values must be cached, not live links.</span>
            <input
              type="file"
              accept=".xlsx,.xls"
              className="mt-2 block w-full text-sm"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) void onFile(file);
              }}
            />
          </label>
          {error ? <p className="mt-3 text-sm text-brick">{error}</p> : null}
          {upload ? (
            <p className="mt-3 text-sm text-ink">
              {upload.sheet || "No sheet"} · {upload.players.length} players
              {upload.detectedMonth ? ` · detected ${labelMonth(upload.detectedMonth)}` : ""}
            </p>
          ) : null}
          {run ? (
            <div className="mt-4 flex flex-wrap gap-2">
              <button
                type="button"
                className="rounded-md bg-ink px-3 py-2 text-sm text-on-copper"
                onClick={() => carry(run.month)}
              >
                Carry Delhivery & Xpressbees
              </button>
              <button
                type="button"
                className="rounded-md border border-line bg-raised px-3 py-2 text-sm"
                onClick={() => split(run.month)}
              >
                Split residual to Shadowfax & Blue Dart
              </button>
              <button
                type="button"
                className="rounded-md px-3 py-2 text-sm text-brick"
                onClick={() => clearRun(run.month)}
              >
                Discard staged month
              </button>
            </div>
          ) : null}
          <p className="mt-3 text-xs leading-relaxed text-muted">
            Carry copies last month as provisional, not expert. Split only runs after both anchors have a number, and
            gives the leftover non-captive pool to Shadowfax and Blue Dart in last month’s ratio. Nothing is forced into
            the 0–0.5% band.
          </p>
        </div>

        {run ? (
          <div className="rounded-lg border border-line bg-raised p-4">
            <div className="flex items-baseline justify-between gap-3">
              <h3 className="font-semibold">{labelMonth(run.month)} anchors</h3>
              <span className="font-mono text-xs text-muted">{run.supplyComplete ? "Supply complete" : "Supply partial"}</span>
            </div>
            <label className="mt-3 block text-sm">
              <span className="text-muted">Actual shipments, Mn</span>
              <input
                className="mt-1 w-full rounded-md border border-line bg-surface px-3 py-2"
                inputMode="decimal"
                value={run.actual ?? ""}
                placeholder="Reported actual"
                onChange={(e) => {
                  const raw = e.target.value.trim();
                  if (raw === "") {
                    updateActual(run.month, null, "entered");
                    return;
                  }
                  const value = Number(raw);
                  if (Number.isFinite(value)) updateActual(run.month, value, "entered");
                }}
              />
            </label>
            {run.ratioSuggestion != null ? (
              <button
                type="button"
                className="mt-2 text-left text-xs text-copper"
                onClick={() => updateActual(run.month, run.ratioSuggestion, "provisional")}
              >
                Use trailing actual-to-demand ratio: {fmtMn(run.ratioSuggestion)} Mn (provisional)
              </button>
            ) : null}
            <div className="mt-4 grid grid-cols-3 gap-2">
              {(
                [
                  ["ekart", "Ekart"],
                  ["ats", "ATS"],
                  ["valmo", "Valmo"],
                ] as const
              ).map(([key, label]) => (
                <label key={key} className="text-xs text-muted">
                  {label} share %
                  <input
                    className="mt-1 w-full rounded-md border border-line bg-surface px-2 py-2 text-sm text-ink"
                    inputMode="decimal"
                    value={(run.captive[key] * 100).toFixed(2)}
                    onChange={(e) => {
                      const value = Number(e.target.value);
                      if (Number.isFinite(value)) updateCaptive(run.month, key, value / 100);
                    }}
                  />
                </label>
              ))}
            </div>
            <div className="mt-4 grid gap-2">
              {THREE_PL.map((name) => (
                <label key={name} className="grid grid-cols-[1fr_7rem] items-center gap-2 text-sm">
                  <span>
                    {name}
                    <span className="ml-2 font-mono text-xs text-muted">{run.supply[name].origin}</span>
                  </span>
                  <input
                    className="rounded-md border border-line bg-surface px-2 py-2"
                    inputMode="decimal"
                    value={run.supply[name].value ?? ""}
                    placeholder="Mn"
                    onChange={(e) => {
                      const raw = e.target.value.trim();
                      const expert = name === "Delhivery" || name === "Xpressbees";
                      if (raw === "") {
                        updateSupply(run.month, name, null, "pending");
                        return;
                      }
                      const value = Number(raw);
                      if (!Number.isFinite(value)) return;
                      updateSupply(run.month, name, value, expert ? "expert" : "entered");
                    }}
                  />
                </label>
              ))}
            </div>
            <dl className="mt-4 grid grid-cols-2 gap-3 border-t border-line pt-3 text-sm">
              <div>
                <dt className="text-muted">Demand — other teams</dt>
                <dd className="font-medium">{fmtMn(run.demandOther)} Mn</dd>
              </div>
              <div>
                <dt className="text-muted">Non-captive pool</dt>
                <dd className="font-medium">{fmtMn(run.nonCaptivePool)} Mn</dd>
              </div>
              <div>
                <dt className="text-muted">Unallocated</dt>
                <dd className="font-medium">{fmtMn(run.unallocated)} Mn</dd>
              </div>
              <div>
                <dt className="text-muted">Deviation</dt>
                <dd className="font-medium">
                  {fmtMn(run.deviationMn, 2)} Mn · {fmtPct(run.deviationPct, 2)}
                </dd>
              </div>
            </dl>
          </div>
        ) : (
          <div className="rounded-lg border border-line bg-raised p-4 text-sm leading-relaxed text-muted">
            No staged month yet. Historical {labelMonth(month)} stays on the master-model figures until a file is mapped.
            {upload && !upload.players.length ? " The file did not yield player rows." : ""}
          </div>
        )}
      </div>
    </section>
  );
}
