import { useEffect, useMemo, useState } from "react";
import { Bar, BarChart, CartesianGrid, Cell, ReferenceLine, ResponsiveContainer, Tooltip, XAxis, YAxis } from "recharts";
import { labelMonth } from "@/lib/logistics/model";
import { CARRIERS, ROWS, type CarrierKey, type Matrix } from "@/lib/sxd/engine";
import { applyCaptiveScenario, CAPTIVE_LINKS, currentCaptiveShares, OUTSIDE, OWN_FLEETS } from "@/lib/sxd/scenario";

const sum = (v: number[]) => v.reduce((a, b) => a + b, 0);
const label = (k: CarrierKey) => CARRIERS.find((c) => c.key === k)!.label;
const short = (r: string) => (r === "Others - ecom, D2C" ? "Other e-com / D2C" : r === "Nykaa Group" ? "Nykaa" : r);
const signed = (v: number, d = 1) => `${v > 0 ? "+" : v < 0 ? "−" : ""}${Math.abs(v).toFixed(d)}`;
const POS = "#1e6b48";
const NEG = "#8e3b31";

/**
 * Scenario: what if platforms deliver more (or less) of their own parcels?
 * Base = the 2x2 for the chosen month; moved parcels come from / go to the outside carriers of that
 * platform in proportion to their current share of it.
 */
export function CaptiveScenario({ months, pick, defaultMonth }: { months: string[]; pick: (k: string) => Matrix | null; defaultMonth: string }) {
  const [month, setMonth] = useState(defaultMonth);
  useEffect(() => setMonth(defaultMonth), [defaultMonth]);
  const base = pick(month);
  const actual = useMemo(() => (base ? currentCaptiveShares(base) : {}), [base]);
  const [targets, setTargets] = useState<Record<number, number>>({});
  useEffect(() => setTargets({}), [month]); // a new base month starts from its actual shares

  if (!base) return null;
  const tgt = (row: number) => targets[row] ?? actual[row];
  const allTargets = Object.fromEntries(CAPTIVE_LINKS.map((l) => [l.row, tgt(l.row)]));
  const { after, moved } = applyCaptiveScenario(base, allTargets);
  const changed = CAPTIVE_LINKS.some((l) => Math.abs(tgt(l.row) - actual[l.row]) > 0.0005);

  const total = sum(base.demand);
  const own0 = sum(OWN_FLEETS.map((k) => sum(base.amt[k])));
  const own1 = sum(OWN_FLEETS.map((k) => sum(after.amt[k])));
  const movedIn = sum(Object.values(moved));

  const impact = OUTSIDE.map((k) => {
    const b = sum(base.amt[k]);
    const a = sum(after.amt[k]);
    const byRow = ROWS.map((r, i) => ({ r, d: after.amt[k][i] - base.amt[k][i] })).filter((x) => Math.abs(x.d) > 0.05).sort((x, y) => Math.abs(y.d) - Math.abs(x.d));
    return { k, b, a, d: a - b, p: b > 0 ? (a - b) / b : 0, from: byRow.slice(0, 2) };
  });
  const chart = impact.map((x) => ({ name: label(x.k), d: +x.d.toFixed(2) }));

  const set = (row: number, v: number) => setTargets((t) => ({ ...t, [row]: v }));
  const preset = (fn: (row: number) => number) => setTargets(Object.fromEntries(CAPTIVE_LINKS.map((l) => [l.row, Math.min(1, Math.max(0, fn(l.row)))])));

  const losers = impact.filter((x) => x.d < -0.05).sort((a, b) => a.d - b.d);
  const gainers = impact.filter((x) => x.d > 0.05).sort((a, b) => b.d - a.d);
  const story = !changed
    ? "Move a slider to test a scenario. Every number below starts at the actual 2×2 for this month."
    : `${movedIn >= 0 ? `Platforms take ${movedIn.toFixed(1)} Mn parcels a month in-house` : `Platforms hand ${Math.abs(movedIn).toFixed(1)} Mn parcels a month to outside couriers`}. ` +
      (losers.length ? `Biggest losers: ${losers.slice(0, 3).map((x) => `${label(x.k)} ${signed(x.d)} Mn (${signed(x.p * 100, 0)}%)`).join(", ")}. ` : "") +
      (gainers.length ? `Biggest gainers: ${gainers.slice(0, 3).map((x) => `${label(x.k)} ${signed(x.d)} Mn (${signed(x.p * 100, 0)}%)`).join(", ")}.` : "");

  const btn = "rounded-md border border-line px-3 py-1.5 text-sm text-muted hover:text-ink";
  return (
    <div className="rounded-lg border border-line bg-raised p-4">
      <div className="mb-3 flex flex-wrap items-start justify-between gap-3">
        <div className="max-w-3xl">
          <p className="font-mono text-xs tracking-widest text-copper">SCENARIO</p>
          <h3 className="font-semibold">What if platforms deliver more of their own parcels?</h3>
          <p className="text-sm text-muted">
            Set each platform's own-fleet share. Parcels taken in-house are removed from that platform's outside couriers in proportion to their current share of it (and the reverse when the share goes down). Platform demand stays the same, so the checker stays 0. Figures are per month, at the chosen month's volumes.
          </p>
        </div>
        <label className="flex items-center gap-2 text-sm text-muted">
          Base month
          <select className="rounded-md border border-line bg-surface px-2 py-1.5 text-ink" value={month} onChange={(e) => setMonth(e.target.value)}>
            {months.map((k) => (
              <option key={k} value={k}>
                {labelMonth(k)}
              </option>
            ))}
          </select>
        </label>
      </div>

      <div className="mb-3 flex flex-wrap gap-2">
        <button type="button" className={btn} onClick={() => setTargets({})}>Reset to actual</button>
        <button type="button" className={btn} onClick={() => setTargets({ 0: 0.645 })}>Meesho: Valmo at 64.5% (Meesho RHP, H1 FY26)</button>
        <button type="button" className={btn} onClick={() => preset((r) => actual[r] + 0.1)}>All own fleets +10 pts</button>
        <button type="button" className={btn} onClick={() => preset((r) => actual[r] - 0.1)}>All own fleets −10 pts</button>
      </div>

      <div className="grid gap-x-8 gap-y-3 md:grid-cols-2">
        {CAPTIVE_LINKS.map((l) => {
          const a = actual[l.row];
          const t = tgt(l.row);
          const mv = moved[l.row] ?? 0;
          return (
            <div key={l.row} className="rounded-md border border-line p-3">
              <div className="flex items-baseline justify-between gap-2 text-sm">
                <span className="font-medium">
                  {l.platform} → {l.fleetName} <span className="font-normal text-muted">(own fleet)</span>
                </span>
                <span className="tabular-nums">
                  <span className="text-muted">actual {(a * 100).toFixed(1)}% → </span>
                  <span className="font-semibold">{(t * 100).toFixed(1)}%</span>
                </span>
              </div>
              <input
                type="range"
                min={0}
                max={100}
                step={0.5}
                value={+(t * 100).toFixed(1)}
                onChange={(e) => set(l.row, Number(e.target.value) / 100)}
                className="mt-2 w-full accent-[#b4532a]"
                aria-label={`${l.platform} own-fleet share`}
              />
              <p className="text-xs text-muted">
                {base.demand[l.row].toFixed(1)} Mn parcels ·{" "}
                {Math.abs(mv) < 0.05 ? "no change" : <span style={{ color: mv > 0 ? NEG : POS }}>{mv > 0 ? `${mv.toFixed(1)} Mn taken in-house` : `${Math.abs(mv).toFixed(1)} Mn released to couriers`}</span>}
              </p>
            </div>
          );
        })}
      </div>

      <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-3">
        <Stat title="Parcels moved per month" value={`${signed(movedIn)} Mn`} note={movedIn >= 0 ? "into platforms' own fleets" : "out to independent couriers"} />
        <Stat title="Own fleets' share of all parcels" value={`${((own0 / total) * 100).toFixed(1)}% → ${((own1 / total) * 100).toFixed(1)}%`} note={`${total.toFixed(1)} Mn parcels in ${labelMonth(base.month)}`} />
        <Stat title="Open market for independent couriers" value={`${(total - own0).toFixed(1)} → ${(total - own1).toFixed(1)} Mn`} note="parcels couriers can compete for" />
      </div>

      <p className="mt-4 rounded-md bg-surface px-3 py-2 text-sm">{story}</p>

      <div className="mt-4 grid gap-4 lg:grid-cols-[1.1fr_1fr]">
        <div className="overflow-x-auto">
          <table className="w-full text-sm">
            <thead>
              <tr className="border-b border-line text-left text-xs text-muted">
                <th className="py-2 pr-2 font-medium">Outside carrier</th>
                <th className="px-2 text-right font-medium">Today (Mn)</th>
                <th className="px-2 text-right font-medium">Scenario (Mn)</th>
                <th className="px-2 text-right font-medium">Change (Mn)</th>
                <th className="px-2 text-right font-medium">Change %</th>
                <th className="pl-2 font-medium">Mainly from</th>
              </tr>
            </thead>
            <tbody>
              {impact.map((x) => (
                <tr key={x.k} className="border-b border-line/60">
                  <td className="py-2 pr-2 font-medium">{label(x.k)}</td>
                  <td className="px-2 text-right tabular-nums">{x.b.toFixed(1)}</td>
                  <td className="px-2 text-right tabular-nums">{x.a.toFixed(1)}</td>
                  <td className="px-2 text-right font-semibold tabular-nums" style={{ color: Math.abs(x.d) < 0.05 ? undefined : x.d < 0 ? NEG : POS }}>
                    {Math.abs(x.d) < 0.05 ? "–" : signed(x.d)}
                  </td>
                  <td className="px-2 text-right tabular-nums" style={{ color: Math.abs(x.d) < 0.05 ? undefined : x.d < 0 ? NEG : POS }}>
                    {Math.abs(x.d) < 0.05 ? "–" : `${signed(x.p * 100, 1)}%`}
                  </td>
                  <td className="pl-2 text-xs text-muted">{x.from.map((f) => `${short(f.r)} ${signed(f.d)}`).join(", ") || "–"}</td>
                </tr>
              ))}
            </tbody>
          </table>
          <p className="mt-2 text-xs text-muted">Change % = change in the carrier's total e-com parcels in this 2×2 (all platforms).</p>
        </div>
        <div className="h-64 w-full">
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={chart} layout="vertical" margin={{ top: 4, right: 24, left: 8, bottom: 4 }}>
              <CartesianGrid stroke="#e3d7c6" horizontal={false} />
              <XAxis type="number" tickFormatter={(v) => `${v}`} tick={{ fill: "#6f675e", fontSize: 11 }} axisLine={false} tickLine={false} />
              <YAxis type="category" dataKey="name" width={96} tick={{ fill: "#1c1915", fontSize: 12 }} axisLine={false} tickLine={false} />
              <ReferenceLine x={0} stroke="#6f675e" />
              <Tooltip formatter={(v: number) => [`${signed(v)} Mn parcels / month`, "Change"]} contentStyle={{ borderRadius: 8, fontSize: 12 }} />
              <Bar dataKey="d" isAnimationActive={false} radius={3}>
                {chart.map((c) => (
                  <Cell key={c.name} fill={c.d < 0 ? NEG : POS} />
                ))}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <p className="text-center text-xs text-muted">Change in parcels per month (Mn)</p>
        </div>
      </div>
    </div>
  );
}

function Stat({ title, value, note }: { title: string; value: string; note: string }) {
  return (
    <div className="rounded-md border border-line p-3">
      <p className="text-xs text-muted">{title}</p>
      <p className="mt-1 text-xl font-semibold tabular-nums">{value}</p>
      <p className="text-xs text-muted">{note}</p>
    </div>
  );
}
