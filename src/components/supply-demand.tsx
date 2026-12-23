import { useEffect, useMemo, useState } from "react";
import { Bar, BarChart, CartesianGrid, Legend, Line, LineChart, ResponsiveContainer, Tooltip, XAxis, YAxis } from "recharts";
import * as XLSX from "xlsx";
import { labelMonth } from "@/lib/logistics/model";
import { buildMatrix, CARRIERS, checkMatrix, ROWS, shareOf, STORED_MONTHS, storedMatrix, type CarrierKey, type Matrix } from "@/lib/sxd/engine";
import { useBuildInputs } from "@/lib/sxd/inputs";
import { CaptiveScenario } from "./captive-scenario";

const fmt = (v: number) => (Math.abs(v) < 0.005 ? "–" : v.toFixed(v >= 100 ? 0 : 1));
const pct = (v: number, d = 0) => (Math.abs(v) < 0.0005 ? "–" : `${(v * 100).toFixed(d)}%`);
const sum = (v: number[]) => v.reduce((a, b) => a + b, 0);
const SHORT: Record<string, string> = { "Others - ecom, D2C": "Other e-com / D2C", "Nykaa Group": "Nykaa" };
const name = (r: string) => SHORT[r] ?? r;
const PLATFORM_COLORS = ["#be185d", "#0e7490", "#db2777", "#1d4ed8", "#60a5fa", "#ea580c", "#ca8a04", "#a8a29e"];
const OWN_FLEET: Partial<Record<CarrierKey, string>> = { valmo: "Meesho's own fleet", ekart: "Flipkart group's own fleet", ats: "Amazon's own fleet" };
const COURIERS: CarrierKey[] = ["del", "xb", "sfx", "bd"];
const carrier = (k: CarrierKey) => CARRIERS.find((c) => c.key === k)!;

export function SupplyDemand() {
  const ready = useBuildInputs();
  const built = useMemo(() => (ready.inputs && !STORED_MONTHS.includes(ready.inputs.month) ? buildMatrix(ready.inputs) : null), [ready.inputs]);
  const months = [...STORED_MONTHS, ...(built ? [built.month] : [])];
  const [month, setMonth] = useState<string>(STORED_MONTHS[STORED_MONTHS.length - 1]);
  // open on the newest month: the one built from this month's Main Output run, once it is ready
  useEffect(() => {
    if (built) setMonth(built.month);
  }, [built?.month]);
  const [mode, setMode] = useState<"mn" | "pct">("pct");
  const pick = (k: string): Matrix | null => (built && k === built.month ? built : storedMatrix(k));
  const m: Matrix | null = pick(month);
  // the 2x2 table has its own month filter; it follows the page month until changed
  const [tableMonth, setTableMonth] = useState<string>(month);
  useEffect(() => setTableMonth(month), [month]);
  const tm: Matrix | null = pick(tableMonth) ?? m;
  const series = useMemo(() => months.map((k) => (built && k === built.month ? built : storedMatrix(k))).filter((x): x is Matrix => !!x), [months.join(","), built]);
  if (!m) return null;

  const total = sum(m.demand);
  const captive = sum(m.amt.valmo) + sum(m.amt.ekart) + sum(m.amt.ats);
  const couriers = sum(COURIERS.map((k) => sum(m.amt[k])));
  const biggest = CARRIERS.map((c) => ({ c, v: sum(m.amt[c.key]) })).sort((a, b) => b.v - a.v)[0];

  return (
    <section className="space-y-5">
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div>
          <p className="font-mono text-xs tracking-widest text-copper">SUPPLY × DEMAND</p>
          <h2 className="text-xl font-semibold">Who delivers whose parcels?</h2>
          <p className="text-sm text-muted">Each shopping platform's monthly shipments, split by the company that delivers them · millions of shipments (Mn)</p>
        </div>
        <label className="flex flex-col text-sm text-muted">
          Month
          <select className="mt-1 w-48 rounded-md border border-line bg-surface px-3 py-2 text-ink" value={month} onChange={(e) => setMonth(e.target.value)}>
            {months.map((k) => (
              <option key={k} value={k}>
                {labelMonth(k)}
                {built && k === built.month ? " · built in portal" : ""}
              </option>
            ))}
          </select>
        </label>
      </div>

      <div className="grid grid-cols-2 gap-3 md:grid-cols-4">
        <Kpi label="Total e-commerce shipments" value={`${total.toFixed(1)} Mn`} note={labelMonth(m.month)} />
        <Kpi label="Delivered by the platforms' own fleets" value={pct(captive / total)} note="Valmo (Meesho), Ekart (Flipkart), ATS (Amazon)" />
        <Kpi label="Delivered by independent couriers" value={pct(couriers / total)} note="Delhivery, XpressBees, Shadowfax, BlueDart" />
        <Kpi label="Largest delivery company" value={biggest.c.label.replace(/ \(.*\)/, "")} note={`${biggest.v.toFixed(1)} Mn · ${pct(biggest.v / total)} of all parcels`} />
      </div>

      <Card
        title={`The 2×2 matrix · ${labelMonth(tm!.month)}`}
        subtitle="Rows = shopping platforms (demand). Columns = delivery companies (supply). Each row adds to 100% of that platform's parcels; checker must be 0."
        right={
          <div className="flex flex-wrap items-center gap-2">
          <label className="flex items-center gap-2 text-sm text-muted">
            Matrix month
            <select className="rounded-md border border-line bg-surface px-2 py-1.5 text-ink" value={tableMonth} onChange={(e) => setTableMonth(e.target.value)}>
              {months.map((k) => (
                <option key={k} value={k}>
                  {labelMonth(k)}
                  {built && k === built.month ? " · built" : ""}
                </option>
              ))}
            </select>
          </label>
          <div className="flex rounded-md border border-line text-sm">
            {(["pct", "mn"] as const).map((k) => (
              <button key={k} type="button" onClick={() => setMode(k)} className={`px-3 py-1.5 ${mode === k ? "bg-ink text-on-copper" : "text-muted"}`}>
                {k === "pct" ? "% of platform" : "Mn shipments"}
              </button>
            ))}
          </div>
          </div>
        }
      >
        <MatrixTable m={tm!} mode={mode} />
        {tm!.notes.length ? <p className="mt-3 text-xs text-muted">{tm!.notes.join(" · ")}</p> : null}
      </Card>

      <PlatformOverTime series={series} />

      <CaptiveScenario months={months} pick={pick} defaultMonth={month} />

      <Card title="1. Who delivers India's e-commerce parcels?" subtitle="Total parcels delivered by each company this month. Dark bars = a platform's own delivery fleet; orange bars = independent courier companies.">
        <MarketShare m={m} />
      </Card>

      <Card title="2. How each platform gets its parcels delivered" subtitle="One bar per platform = 100% of its parcels. Read left to right: who delivers how much.">
        <div className="space-y-3">
          {ROWS.map((r, i) => ({ r, i }))
            .sort((a, b) => m.demand[b.i] - m.demand[a.i])
            .map(({ r, i }) => (
              <SplitRow
                key={r}
                label={name(r)}
                sub={`${m.demand[i].toFixed(1)} Mn parcels`}
                parts={CARRIERS.map((c) => ({ label: c.label.replace(/ \(.*\)/, ""), value: m.amt[c.key][i], color: c.color }))}
              />
            ))}
        </div>
        <Legendary items={CARRIERS.map((c) => ({ label: c.label, color: c.color }))} />
      </Card>

      <Card title="3. Who are each courier's customers?" subtitle="One bar per independent courier = 100% of the parcels it delivers. Shows how dependent each courier is on one platform.">
        <div className="space-y-3">
          {COURIERS.map((k) => (
            <SplitRow
              key={k}
              label={carrier(k).label}
              sub={`${sum(m.amt[k]).toFixed(1)} Mn parcels`}
              parts={ROWS.map((r, i) => ({ label: name(r), value: m.amt[k][i], color: PLATFORM_COLORS[i] }))}
            />
          ))}
        </div>
        <Legendary items={ROWS.map((r, i) => ({ label: name(r), color: PLATFORM_COLORS[i] }))} />
      </Card>

      <Card title="4. Trend: how much do platforms rely on their own fleets?" subtitle="Share of each platform's parcels delivered by its own fleet, month by month. Falling line = more work for independent couriers.">
        <Trend series={series} />
      </Card>

      <BuildPanel ready={ready} built={built} onShow={() => built && setMonth(built.month)} />
    </section>
  );
}

/* ------------------------------------------------------------------ pieces */

function Kpi({ label, value, note }: { label: string; value: string; note: string }) {
  return (
    <div className="rounded-lg border border-line bg-raised p-3">
      <p className="text-xs text-muted">{label}</p>
      <p className="mt-1 text-2xl font-semibold text-ink">{value}</p>
      <p className="text-xs text-muted">{note}</p>
    </div>
  );
}

function Card({ title, subtitle, right, children }: { title: string; subtitle?: string; right?: React.ReactNode; children: React.ReactNode }) {
  return (
    <div className="rounded-lg border border-line bg-raised p-4">
      <div className="mb-3 flex flex-wrap items-start justify-between gap-2">
        <div>
          <h3 className="font-semibold">{title}</h3>
          {subtitle ? <p className="text-sm text-muted">{subtitle}</p> : null}
        </div>
        {right}
      </div>
      {children}
    </div>
  );
}

function Legendary({ items }: { items: { label: string; color: string }[] }) {
  return (
    <div className="mt-4 flex flex-wrap gap-x-4 gap-y-1 text-xs text-muted">
      {items.map((x) => (
        <span key={x.label} className="flex items-center gap-1.5">
          <span className="inline-block h-2.5 w-2.5 rounded-sm" style={{ background: x.color }} />
          {x.label}
        </span>
      ))}
    </div>
  );
}


/* ------------------------------------------------------------------ month-on-month per platform */

function PlatformOverTime({ series }: { series: Matrix[] }) {
  const [view, setView] = useState<number | "all">(0);
  const [unit, setUnit] = useState<"pct" | "mn">("pct");
  const btn = (on: boolean) => `rounded-md px-3 py-1.5 text-sm ${on ? "bg-ink text-on-copper" : "border border-line text-muted"}`;
  return (
    <Card
      title="Month on month: who delivers each platform's parcels"
      subtitle="One column per month. Pick a platform to see how its parcels move between couriers and its own fleet - or view all platforms together."
      right={
        <div className="flex rounded-md border border-line text-sm">
          {(["pct", "mn"] as const).map((k) => (
            <button key={k} type="button" onClick={() => setUnit(k)} className={`px-3 py-1.5 ${unit === k ? "bg-ink text-on-copper" : "text-muted"}`}>
              {k === "pct" ? "% share" : "Mn shipments"}
            </button>
          ))}
        </div>
      }
    >
      <div className="mb-3 flex flex-wrap gap-2">
        {ROWS.map((r, i) => (
          <button key={r} type="button" className={btn(view === i)} onClick={() => setView(i)}>
            {name(r)}
          </button>
        ))}
        <button type="button" className={btn(view === "all")} onClick={() => setView("all")}>
          All platforms
        </button>
      </div>
      {view === "all" ? (
        <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
          {ROWS.map((r, i) => (
            <div key={r} className="rounded-md border border-line p-2">
              <p className="mb-1 text-sm font-medium">{name(r)}</p>
              <MonthColumns series={series} row={i} unit={unit} height={190} compact />
            </div>
          ))}
        </div>
      ) : (
        <>
          <MonthColumns series={series} row={view} unit={unit} height={360} />
          <MoveSummary series={series} row={view} />
        </>
      )}
      <Legendary items={CARRIERS.map((c) => ({ label: c.label, color: c.color }))} />
    </Card>
  );
}

function MonthColumns({ series, row, unit, height, compact }: { series: Matrix[]; row: number; unit: "pct" | "mn"; height: number; compact?: boolean }) {
  const keys = CARRIERS.filter((c) => series.some((x) => x.amt[c.key][row] > 0.0005));
  const data = series.map((x) => {
    const d: Record<string, string | number> = { label: labelMonth(x.month), total: x.demand[row] };
    for (const c of keys) {
      const v = Math.max(0, x.amt[c.key][row]);
      d[c.key] = unit === "pct" ? Math.round((v / x.demand[row]) * 10000) / 100 : Math.round(v * 100) / 100;
    }
    return d;
  });
  return (
    <div className="w-full" style={{ height }}>
      <ResponsiveContainer width="100%" height="100%">
        <BarChart data={data} margin={{ top: 6, right: 4, left: 0, bottom: 0 }} barCategoryGap={compact ? 2 : 8}>
          <CartesianGrid stroke="#e3d7c6" vertical={false} />
          <XAxis dataKey="label" tick={{ fill: "#6f675e", fontSize: compact ? 9 : 11 }} interval={compact ? 1 : 0} axisLine={false} tickLine={false} />
          <YAxis
            domain={unit === "pct" ? [0, 100] : [0, "auto"]}
            allowDataOverflow={unit === "pct"}
            ticks={unit === "pct" ? [0, 25, 50, 75, 100] : undefined}
            tickFormatter={(v) => (unit === "pct" ? `${v}%` : `${v}`)}
            tick={{ fill: "#6f675e", fontSize: compact ? 9 : 11 }}
            axisLine={false}
            tickLine={false}
            width={compact ? 30 : 42}
          />
          <Tooltip content={<MonthTip unit={unit} />} />
          {keys.map((c) => (
            <Bar key={c.key} dataKey={c.key} name={c.label} stackId="s" fill={c.color} isAnimationActive={false} />
          ))}
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

function MonthTip({ active, payload, label, unit }: { active?: boolean; payload?: { name?: string; value?: number; color?: string; payload?: { total?: number } }[]; label?: string; unit: "pct" | "mn" }) {
  if (!active || !payload?.length) return null;
  const total = payload[0]?.payload?.total ?? 0;
  return (
    <div className="rounded-lg border border-line bg-raised px-3 py-2 text-sm shadow-sm">
      <p className="mb-1 font-medium">
        {label} · {total.toFixed(1)} Mn parcels
      </p>
      {[...payload]
        .reverse()
        .filter((p) => (p.value ?? 0) > 0.005)
        .map((p) => (
          <p key={p.name} className="text-muted">
            <span style={{ color: p.color }}>■</span> {p.name}:{" "}
            {unit === "pct" ? `${(p.value ?? 0).toFixed(1)}% (${(((p.value ?? 0) / 100) * total).toFixed(2)} Mn)` : `${(p.value ?? 0).toFixed(2)} Mn (${pct((p.value ?? 0) / total, 1)})`}
          </p>
        ))}
    </div>
  );
}

/** Plain-language summary of the biggest share moves between the first and last month. */
function MoveSummary({ series, row }: { series: Matrix[]; row: number }) {
  if (series.length < 2) return null;
  const a = series[0];
  const b = series[series.length - 1];
  const moves = CARRIERS.map((c) => ({ c, from: shareOf(a, c.key, row), to: shareOf(b, c.key, row) }))
    .filter((x) => x.from > 0.005 || x.to > 0.005)
    .sort((x, y) => Math.abs(y.to - y.from) - Math.abs(x.to - x.from))
    .slice(0, 3);
  const growth = a.demand[row] ? b.demand[row] / a.demand[row] - 1 : 0;
  return (
    <p className="mt-2 text-sm text-muted">
      <b className="text-ink">{name(ROWS[row])}</b> {labelMonth(a.month)} → {labelMonth(b.month)}: parcels {a.demand[row].toFixed(1)} → {b.demand[row].toFixed(1)} Mn ({growth >= 0 ? "+" : ""}
      {(growth * 100).toFixed(0)}%). Biggest share moves:{" "}
      {moves.map((x, i) => (
        <span key={x.c.key}>
          {i ? "; " : ""}
          {x.c.label} {pct(x.from)} → {pct(x.to)} ({x.to >= x.from ? "+" : ""}
          {((x.to - x.from) * 100).toFixed(1)} pts)
        </span>
      ))}
      .
    </p>
  );
}

/* ------------------------------------------------------------------ chart 1: market share */

function MarketShare({ m }: { m: Matrix }) {
  const total = sum(m.demand);
  const items = CARRIERS.map((c) => ({ c, v: sum(m.amt[c.key]) })).sort((a, b) => b.v - a.v);
  const max = items[0].v;
  return (
    <div className="space-y-2">
      {items.map(({ c, v }) => {
        const own = OWN_FLEET[c.key];
        const color = own ? "#334155" : c.key === "oth" ? "#a8a29e" : "#c2410c";
        return (
          <div key={c.key} className="grid grid-cols-[150px_1fr] items-center gap-3 text-sm sm:grid-cols-[190px_1fr]">
            <div>
              <p className="font-medium leading-tight">{c.label.replace(/ \(.*\)/, "")}</p>
              <p className="text-xs text-muted">{own ?? (c.key === "oth" ? "Other / smaller couriers" : "Independent courier")}</p>
            </div>
            <div className="flex items-center gap-2">
              <div className="h-7 rounded" style={{ width: `${Math.max(1, (v / max) * 85)}%`, background: color }} />
              <span className="whitespace-nowrap tabular-nums">
                <b>{v.toFixed(1)} Mn</b> <span className="text-muted">· {pct(v / total)}</span>
              </span>
            </div>
          </div>
        );
      })}
    </div>
  );
}

/* ------------------------------------------------------------------ charts 2 & 3: labelled 100% bars */

function SplitRow({ label, sub, parts }: { label: string; sub: string; parts: { label: string; value: number; color: string }[] }) {
  const total = sum(parts.map((p) => p.value));
  const shown = parts.filter((p) => p.value / total > 0.004);
  const small = shown.filter((p) => p.value / total < 0.08);
  return (
    <div className="grid grid-cols-[120px_1fr] items-center gap-3 sm:grid-cols-[150px_1fr]">
      <div>
        <p className="text-sm font-medium leading-tight">{label}</p>
        <p className="text-xs text-muted">{sub}</p>
      </div>
      <div>
        <div className="flex h-9 w-full overflow-hidden rounded-md">
          {shown.map((p) => {
            const s = p.value / total;
            return (
              <div
                key={p.label}
                className="flex items-center justify-center overflow-hidden border-r border-white/60 text-[11px] font-medium text-white"
                style={{ width: `${s * 100}%`, background: p.color }}
                title={`${p.label}: ${pct(s, 1)} (${p.value.toFixed(2)} Mn)`}
              >
                {s >= 0.08 ? <span className="truncate px-1">{`${p.label} ${pct(s)}`}</span> : null}
              </div>
            );
          })}
        </div>
        {small.length ? <p className="mt-0.5 text-[11px] text-muted">Smaller: {small.map((p) => `${p.label} ${pct(p.value / total)}`).join(" · ")}</p> : null}
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ chart 4: trend */

function Trend({ series }: { series: Matrix[] }) {
  const data = series.map((x) => {
    const D = x.demand;
    return {
      label: labelMonth(x.month),
      meesho: (x.amt.valmo[0] / D[0]) * 100,
      flipkart: ((x.amt.ekart[3] + x.amt.ekart[5]) / (D[3] + D[5])) * 100,
      amazon: (x.amt.ats[6] / D[6]) * 100,
      delhivery: (sum(x.amt.del) / sum(D)) * 100,
    };
  });
  const lines = [
    { key: "amazon", name: "Amazon → ATS (own fleet)", color: "#334155" },
    { key: "flipkart", name: "Flipkart + Myntra → Ekart (own fleet)", color: "#6d28d9" },
    { key: "meesho", name: "Meesho → Valmo (own fleet)", color: "#be185d" },
    { key: "delhivery", name: "Delhivery share of all parcels", color: "#c2410c" },
  ];
  return (
    <div className="h-72 w-full">
      <ResponsiveContainer width="100%" height="100%">
        <LineChart data={data} margin={{ top: 8, right: 16, left: 0, bottom: 0 }}>
          <CartesianGrid stroke="#e3d7c6" vertical={false} />
          <XAxis dataKey="label" tick={{ fill: "#6f675e", fontSize: 11 }} axisLine={false} tickLine={false} />
          <YAxis domain={[0, 100]} tickFormatter={(v) => `${v}%`} tick={{ fill: "#6f675e", fontSize: 11 }} axisLine={false} tickLine={false} width={40} />
          <Tooltip formatter={(v: number) => `${v.toFixed(1)}%`} contentStyle={{ borderRadius: 8, fontSize: 12 }} />
          <Legend wrapperStyle={{ fontSize: 12 }} />
          {lines.map((l) => (
            <Line key={l.key} dataKey={l.key} name={l.name} stroke={l.color} strokeWidth={2.5} dot={{ r: 3 }} isAnimationActive={false} />
          ))}
        </LineChart>
      </ResponsiveContainer>
    </div>
  );
}

/* ------------------------------------------------------------------ matrix table */

function MatrixTable({ m, mode }: { m: Matrix; mode: "mn" | "pct" }) {
  const cols = CARRIERS;
  const colTot = cols.map((c) => sum(m.amt[c.key]));
  return (
    <div className="overflow-x-auto">
      <table className="w-full min-w-[860px] border-collapse text-sm">
        <thead>
          <tr className="border-b border-line text-left text-xs text-muted">
            <th className="py-2 pr-2">Platform</th>
            <th className="px-2 text-right">Shipments (Mn)</th>
            {cols.map((c) => (
              <th key={c.key} className="px-2 text-right">
                <span className="mr-1 inline-block h-2 w-2 rounded-sm" style={{ background: c.color }} />
                {c.label}
                <span className="block font-normal">{OWN_FLEET[c.key] ? "Own fleet" : c.key === "oth" ? "Others" : "Courier"}</span>
              </th>
            ))}
            <th className="px-2 text-right">Checker</th>
          </tr>
        </thead>
        <tbody>
          {ROWS.map((r, i) => {
            const chk = m.demand[i] - sum(cols.map((c) => m.amt[c.key][i]));
            return (
              <tr key={r} className="border-b border-line/60">
                <td className="py-1.5 pr-2 font-medium">{name(r)}</td>
                <td className="px-2 text-right tabular-nums">{m.demand[i].toFixed(1)}</td>
                {cols.map((c) => {
                  const s = shareOf(m, c.key, i);
                  const v = m.amt[c.key][i];
                  return (
                    <td key={c.key} className="px-2 text-right tabular-nums" style={{ background: s > 0.0005 ? `${c.color}${Math.round(Math.min(1, s) * 150 + 18).toString(16).padStart(2, "0")}` : undefined }} title={`${v.toFixed(2)} Mn · ${pct(s, 1)} of ${name(r)}`}>
                      {mode === "pct" ? pct(s) : fmt(v)}
                    </td>
                  );
                })}
                <td className={`px-2 text-right tabular-nums ${Math.abs(chk) < 1e-3 ? "text-pine" : "font-semibold text-brick"}`}>{Math.abs(chk) < 1e-3 ? "0.00" : chk.toFixed(3)}</td>
              </tr>
            );
          })}
          <tr className="border-t-2 border-ink font-semibold">
            <td className="py-2 pr-2">Total</td>
            <td className="px-2 text-right tabular-nums">{sum(m.demand).toFixed(1)}</td>
            {cols.map((c, j) => (
              <td key={c.key} className="px-2 text-right tabular-nums">
                {mode === "pct" ? pct(colTot[j] / sum(m.demand)) : fmt(colTot[j])}
              </td>
            ))}
            <td className={`px-2 text-right tabular-nums ${Math.abs(sum(m.demand) - sum(colTot)) < 1e-3 ? "text-pine" : "text-brick"}`}>{(sum(m.demand) - sum(colTot)).toFixed(2)}</td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}

/* ------------------------------------------------------------------ build a new month */

function BuildPanel({ ready, built, onShow }: { ready: ReturnType<typeof useBuildInputs>; built: Matrix | null; onShow: () => void }) {
  const items: { label: string; ok: boolean }[] = [
    { label: "Main Output run for the month (demand + Valmo / Ekart / ATS / Shadowfax / BlueDart)", ok: ready.run },
    { label: "Delhivery Expert file (raw, with account names)", ok: ready.delhivery === "ok" },
    { label: "XpressBees Expert files (FW + RVP)", ok: ready.xpressbees === "ok" },
  ];
  const stored = ready.month != null && STORED_MONTHS.includes(ready.month);
  return (
    <Card title={`Build a new month${ready.month ? ` · ${labelMonth(ready.month)}` : ""}`} subtitle="Uses the same method as the Data Model v2 tab. The month appears in the selector as soon as all three inputs are present.">
      <ul className="space-y-1 text-sm">
        {items.map((i) => (
          <li key={i.label} className={i.ok ? "text-pine" : "text-brick"}>
            {i.ok ? "✓" : "○"} {i.label}
          </li>
        ))}
      </ul>
      {ready.missing.length ? (
        <ul className="mt-2 list-disc pl-5 text-xs text-muted">
          {ready.missing.map((x) => (
            <li key={x}>{x}</li>
          ))}
        </ul>
      ) : null}
      {stored ? <p className="mt-2 text-xs text-muted">{labelMonth(ready.month as string)} is already in the Data Model v2 - the stored matrix is shown.</p> : null}
      {built ? (
        <div className="mt-3 flex flex-wrap gap-2">
          <button type="button" className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper" onClick={onShow}>
            Show {labelMonth(built.month)}
          </button>
          <button type="button" className="rounded-md border border-line bg-surface px-3 py-2 text-sm" onClick={() => downloadMatrix(built)}>
            Download {labelMonth(built.month)} matrix (Excel)
          </button>
        </div>
      ) : null}
    </Card>
  );
}

function downloadMatrix(m: Matrix) {
  const head = ["Platform", "Shipments (Mn)", ...CARRIERS.map((c) => c.label), "Checker"];
  const rowsMn = ROWS.map((r, i) => [r, m.demand[i], ...CARRIERS.map((c) => m.amt[c.key][i]), m.demand[i] - sum(CARRIERS.map((c) => m.amt[c.key][i]))]);
  const rowsPct = ROWS.map((r, i) => [r, m.demand[i], ...CARRIERS.map((c) => shareOf(m, c.key, i)), 1 - sum(CARRIERS.map((c) => shareOf(m, c.key, i)))]);
  const tot = ["Total", sum(m.demand), ...CARRIERS.map((c) => sum(m.amt[c.key])), sum(m.demand) - sum(CARRIERS.map((c) => sum(m.amt[c.key])))];
  const checks = checkMatrix(m).map((c) => [c.group, c.level.toUpperCase(), c.title, c.detail]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[`Supply x Demand - ${labelMonth(m.month)} (Mn shipments)`], [], head, ...rowsMn, tot, [], ["Share of platform"], head, ...rowsPct, [], ...m.notes.map((n) => [n])]), "Matrix");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Group", "Status", "Check", "Detail"], ...checks]), "Checks");
  XLSX.writeFile(wb, `SupplyXDemand_${m.month}.xlsx`);
}
