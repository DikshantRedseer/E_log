import { useState, type ReactNode } from "react";
import { Bar, BarChart, CartesianGrid, Cell, ResponsiveContainer, Tooltip, XAxis, YAxis } from "recharts";
import { Delta } from "@/components/charts";
import type { Check, OutputRow } from "@/lib/players/common";
import { fmtRow, SOURCE_LABEL, SOURCE_STYLE } from "@/lib/players/format";

/* Shared building blocks for the player automation pages. */



export function ChangeOf({ value, prev, unit, format }: { value: number | null; prev: number | null; unit: string | null; format: string }): ReactNode {
  if (value == null || prev == null) return <span className="text-muted">—</span>;
  if (unit === "%" || format.includes("%")) {
    const d = (value - prev) * 100;
    if (Math.abs(d) < 0.005) return <span className="text-muted">0.00 pp</span>;
    return <span className={d >= 0 ? "text-pine" : "text-brick"}>{`${d >= 0 ? "+" : ""}${d.toFixed(2)} pp`}</span>;
  }
  if (!prev) return <span className="text-muted">—</span>;
  return <Delta value={value / prev - 1} />;
}

export function OutputTable({ rows, monthLabel, prevLabel, hideSource }: { rows: OutputRow[]; monthLabel: string; prevLabel: string; hideSource?: boolean }) {
  return (
    <div className="max-h-[32rem] overflow-auto rounded-md border border-line">
      <table className="w-full min-w-[720px] text-left text-sm">
        <thead className="sticky top-0 bg-surface text-xs text-muted">
          <tr>
            <th className="px-2 py-2 font-medium">par_id</th>
            <th className="px-2 py-2 font-medium">Parameter</th>
            <th className="px-2 py-2 font-medium">Unit</th>
            <th className="px-2 py-2 text-right font-medium">{prevLabel}</th>
            <th className="px-2 py-2 text-right font-medium">{monthLabel}</th>
            <th className="px-2 py-2 text-right font-medium">Change</th>
            {hideSource ? null : <th className="px-2 py-2 font-medium">Source</th>}
          </tr>
        </thead>
        <tbody>
          {rows
            .filter((r) => r.source !== "blank" || hideSource)
            .map((r) => (
              <tr key={r.row} className={`border-t border-line ${r.row === 22 ? "bg-copper-soft/50 font-semibold" : ""}`}>
                <td className="px-2 py-1.5 font-mono text-xs text-muted">{r.parId ?? ""}</td>
                <td className="px-2 py-1.5">
                  <span className="block max-w-[22rem] truncate" title={r.name}>{r.name}</span>
                  {r.note ? <span className="block text-xs font-normal text-muted">{r.note}</span> : null}
                </td>
                <td className="px-2 py-1.5 text-xs text-muted">{r.unit ?? ""}</td>
                <td className="px-2 py-1.5 text-right tabular-nums text-muted">{fmtRow(r.prev, r.unit, r.format)}</td>
                <td className="px-2 py-1.5 text-right font-medium tabular-nums">{fmtRow(r.value, r.unit, r.format)}</td>
                <td className="px-2 py-1.5 text-right text-xs tabular-nums"><ChangeOf value={r.value} prev={r.prev} unit={r.unit} format={r.format} /></td>
                {hideSource ? null : (
                  <td className="px-2 py-1.5">
                    <span className={`rounded px-1.5 py-0.5 text-xs ${SOURCE_STYLE[r.source]}`}>{SOURCE_LABEL[r.source]}</span>
                  </td>
                )}
              </tr>
            ))}
        </tbody>
      </table>
    </div>
  );
}

export function CheckItem({ check }: { check: Check }) {
  const tone = check.level === "ok" ? "bg-pine-soft text-pine" : check.level === "warn" ? "bg-copper-soft text-copper" : "bg-brick-soft text-brick";
  return (
    <li className="flex gap-3 rounded-md border border-line px-3 py-2 text-sm">
      <span className={`mt-0.5 h-fit shrink-0 rounded px-1.5 py-0.5 text-xs font-medium ${tone}`}>
        {check.level === "ok" ? "OK" : check.level === "warn" ? "Review" : "Blocked"}
      </span>
      <span className="min-w-0">
        <span className="block font-medium">{check.title}</span>
        <span className="block text-muted">{check.detail}</span>
      </span>
    </li>
  );
}

export function Panel({ kicker, title, action, children }: { kicker: string; title: string; action?: ReactNode; children: ReactNode }) {
  return (
    <section className="min-w-0 rounded-lg border border-line bg-raised p-4">
      <div className="mb-3 flex flex-wrap items-end justify-between gap-3">
        <div>
          <p className="font-mono text-xs tracking-wide text-copper">{kicker}</p>
          <h3 className="mt-1 text-lg font-semibold">{title}</h3>
        </div>
        {action}
      </div>
      {children}
    </section>
  );
}

export function Step({ n, title, children }: { n: number; title: string; children: ReactNode }) {
  return (
    <li className="grid grid-cols-[1.75rem_1fr] gap-3">
      <span className="flex h-7 w-7 items-center justify-center rounded-full bg-ink font-mono text-xs text-on-copper">{n}</span>
      <div className="min-w-0">
        <h4 className="mb-1 font-semibold">{title}</h4>
        {children}
      </div>
    </li>
  );
}

export function Kpi({ label, value, sub, strong }: { label: string; value: ReactNode; sub?: ReactNode; strong?: boolean }) {
  return (
    <div className={`min-w-0 rounded-lg border p-3 ${strong ? "border-ink bg-ink text-on-copper" : "border-line bg-raised"}`}>
      <p className={`text-xs ${strong ? "text-copper-soft" : "text-muted"}`}>{label}</p>
      <p className="mt-1 text-lg font-semibold tabular-nums">{value}</p>
      {sub ? <p className={`mt-0.5 text-xs ${strong ? "text-copper-soft" : "text-muted"}`}>{sub}</p> : null}
    </div>
  );
}

export function Fact({ label, value }: { label: string; value: ReactNode }) {
  return (
    <div className="min-w-0">
      <dt className="text-xs text-muted">{label}</dt>
      <dd className="mt-0.5 font-medium">{value}</dd>
    </div>
  );
}

export function Pp({ value, digits = 2 }: { value: number; digits?: number }) {
  const d = value * 100;
  if (Math.abs(d) < 0.5 * 10 ** -digits) return <span className="text-muted">0.{"0".repeat(digits)} pp</span>;
  return <span className={d >= 0 ? "text-pine" : "text-brick"}>{`${d >= 0 ? "+" : ""}${d.toFixed(digits)} pp`}</span>;
}





/** Commits on blur / Enter so the whole calculation doesn't rerun on every keystroke. */
export function NumberInput({ value, step, onCommit, wide }: { value: number; step: number; onCommit: (n: number | null) => void; wide?: boolean }) {
  const [text, setText] = useState(String(value));
  const [focused, setFocused] = useState(false);
  const shown = focused ? text : String(value);
  const commit = () => {
    setFocused(false);
    const n = Number(text);
    if (text.trim() !== "" && Number.isFinite(n) && n !== value) onCommit(n);
  };
  return (
    <input
      type="number"
      inputMode="decimal"
      step={step}
      value={shown}
      onFocus={() => {
        setText(String(value));
        setFocused(true);
      }}
      onChange={(e) => setText(e.target.value)}
      onBlur={commit}
      onKeyDown={(e) => {
        if (e.key === "Enter") (e.target as HTMLInputElement).blur();
      }}
      className={`${wide ? "w-28" : "w-20"} rounded-md border border-line bg-raised px-2 py-1 text-right text-sm tabular-nums text-ink`}
    />
  );
}

export function TrendBars({ data, highlight }: { data: { label: string; value: number | null; gen: boolean }[]; highlight: string }) {
  return (
    <div className="min-w-0">
      <p className="mb-1 text-xs text-muted">Total shipments, Mn · {highlight} highlighted</p>
      <div className="h-60 w-full">
        <ResponsiveContainer width="100%" height="100%">
          <BarChart data={data} margin={{ top: 8, right: 4, left: 0, bottom: 0 }}>
            <CartesianGrid stroke="#e3d7c6" vertical={false} />
            <XAxis dataKey="label" tick={{ fill: "#6f675e", fontSize: 10 }} axisLine={false} tickLine={false} interval={1} />
            <YAxis tick={{ fill: "#6f675e", fontSize: 11 }} axisLine={false} tickLine={false} width={36} />
            <Tooltip
              cursor={{ fill: "#f6e4d6" }}
              contentStyle={{ background: "#fffdf8", border: "1px solid #e3d7c6", borderRadius: 10, fontSize: 12 }}
              formatter={(val) => [`${Number(val).toFixed(2)} Mn`, "Total"]}
            />
            <Bar dataKey="value" radius={[3, 3, 0, 0]} maxBarSize={26}>
              {data.map((t) => (
                <Cell key={t.label} fill={t.gen ? "#b4532a" : "#c4a484"} />
              ))}
            </Bar>
          </BarChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
}
