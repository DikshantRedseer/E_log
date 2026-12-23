import { useRef, useState } from "react";
import { Panel } from "@/components/player-ui";
import { labelMonth } from "@/lib/logistics/model";
import { useFinalMaster } from "@/lib/players/finalMaster";
import { BUILT_IN_MASTER } from "@/lib/players/master";

export interface BaseRow {
  row: number;
  name: string;
  unit: string | null;
  /** What the portal would use without the final master (stored master or generated output). */
  portal: number | null;
}

function fmt(v: number | null | undefined, unit: string | null) {
  if (v == null) return "—";
  if (unit === "%" || (Math.abs(v) < 1.5 && unit !== "Mn" && unit !== "INR")) return `${(v * 100).toFixed(2)}%`;
  return v.toLocaleString("en-IN", { maximumFractionDigits: 3 });
}

/**
 * Previous month's final master (after manual review). Its numbers replace the portal's
 * own for every month it holds; the next month is calculated from them and written into it.
 */
export function FinalMasterPanel({ sheet, month, baseRows, kicker }: { sheet: string; month: string; baseRows: BaseRow[]; kicker: string }) {
  const info = useFinalMaster((s) => s.info);
  const load = useFinalMaster((s) => s.load);
  const clear = useFinalMaster((s) => s.clear);
  const input = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const base = labelMonth(baseMonthOf(month));
  const tab = info?.sheets[sheet];
  const months = [...(tab?.months ?? [])].sort();
  const hasBase = months.includes(baseMonthOf(month));
  const changed = hasBase
    ? baseRows
        .map((r) => ({ ...r, final: tab?.values[r.row]?.[baseMonthOf(month)] ?? null }))
        .filter((r) => r.final != null && (r.portal == null || Math.abs((r.final as number) - r.portal) > Math.max(1e-6, Math.abs(r.portal) * 1e-6)))
    : [];

  return (
    <Panel
      kicker={kicker}
      title="Previous month final master"
      action={
        <div className="flex gap-2">
          <input
            ref={input}
            type="file"
            accept=".xlsx"
            className="hidden"
            onChange={async (e) => {
              const file = e.target.files?.[0];
              e.target.value = "";
              if (!file) return;
              setBusy(true);
              setError(null);
              try {
                await load(file);
              } catch (err) {
                setError(err instanceof Error ? err.message : String(err));
              } finally {
                setBusy(false);
              }
            }}
          />
          <button type="button" disabled={busy} className="rounded-md border border-line bg-surface px-3 py-2 text-sm disabled:opacity-60" onClick={() => input.current?.click()}>
            {busy ? "Reading…" : info ? "Replace final master" : "Upload final master"}
          </button>
          {info ? (
            <button type="button" className="rounded-md border border-line bg-raised px-3 py-2 text-sm" onClick={() => void clear()}>
              Remove
            </button>
          ) : null}
        </div>
      }
    >
      <p className="text-sm text-muted">
        After you review and adjust a month, upload that final master here. Its numbers replace the portal’s own for every month it
        holds, so {labelMonth(month)} is calculated from your finalised {base}, and {labelMonth(month)} is written into this same file.
      </p>
      {error ? <p className="mt-3 rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">{error}</p> : null}
      <div className="mt-3 rounded-md bg-surface px-3 py-2 text-sm">
        {info ? (
          <>
            <p>
              <span className="text-muted">In use: </span>
              <span className="break-all font-medium">{info.name}</span>
              <span className="text-muted">
                {" "}
                · {sheet} tab {tab ? `${labelMonth(months[0])}–${labelMonth(months[months.length - 1])}` : "not found in this file"}
              </span>
            </p>
            {tab ? (
              hasBase ? (
                changed.length ? (
                  <div className="mt-2">
                    <p className="font-medium text-copper">
                      {changed.length} {base} number{changed.length === 1 ? "" : "s"} differ from the portal — your finalised values are used:
                    </p>
                    <ul className="mt-1 grid gap-x-6 gap-y-0.5 text-xs sm:grid-cols-2">
                      {changed.slice(0, 12).map((r) => (
                        <li key={r.row} className="flex justify-between gap-3 border-b border-line py-0.5">
                          <span className="truncate" title={r.name}>{r.name}</span>
                          <span className="shrink-0 tabular-nums">
                            {fmt(r.portal, r.unit)} → <b>{fmt(r.final, r.unit)}</b>
                          </span>
                        </li>
                      ))}
                    </ul>
                    {changed.length > 12 ? <p className="mt-1 text-xs text-muted">…and {changed.length - 12} more.</p> : null}
                  </div>
                ) : (
                  <p className="mt-1 text-pine">{base} in the final master matches the portal — no manual changes found.</p>
                )
              ) : (
                <p className="mt-1 text-copper">This file has no {base} column in the {sheet} tab, so {base} comes from the portal.</p>
              )
            ) : null}
          </>
        ) : (
          <p className="text-muted">
            None uploaded. {base} comes from the portal (stored master or its own {base} output), and the new month is written into the
            built-in master ({BUILT_IN_MASTER.name}).
          </p>
        )}
      </div>
    </Panel>
  );
}

function baseMonthOf(month: string) {
  const [y, m] = month.split("-").map(Number);
  const d = new Date(Date.UTC(y, m - 2, 1));
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}`;
}
