import { useEffect, useMemo, useRef, useState } from "react";
import { Panel } from "@/components/player-ui";
import { labelMonth } from "@/lib/logistics/model";

/** One client's monthly figures: volume per day, and the change vs the previous month. */
export interface TimelineCell {
  perDay: number | null;
  /** Month-on-month change in shipments per day; null when not comparable. */
  growth: number | null;
  status: "new" | "lost" | "active" | "none";
  /** Optional note shown in the tooltip (e.g. "FW only – no RVP file last month"). */
  note?: string;
}

export interface TimelineRow {
  name: string;
  group?: string;
  category?: string;
  cells: Record<string, TimelineCell>;
}

type Trend = "up" | "down" | "flat" | "new" | "lost" | "none";

function classify(c: TimelineCell | undefined, band: number): Trend {
  if (!c || c.status === "none") return "none";
  if (c.status === "new") return "new";
  if (c.status === "lost") return "lost";
  if (c.growth == null) return "none";
  if (c.growth > band) return "up";
  if (c.growth < -band) return "down";
  return "flat";
}

function cellStyle(c: TimelineCell | undefined, band: number, big: number) {
  const t = classify(c, band);
  const g = c?.growth ?? 0;
  if (t === "up") return Math.abs(g) >= big ? "bg-pine text-on-copper font-semibold" : "bg-pine-soft text-pine";
  if (t === "down") return Math.abs(g) >= big ? "bg-brick text-on-copper font-semibold" : "bg-brick-soft text-brick";
  if (t === "flat") return "bg-surface text-muted";
  if (t === "new") return "bg-copper-soft text-copper font-medium";
  if (t === "lost") return "bg-ink-soft text-ink";
  return "text-line";
}

function fmtVol(v: number | null) {
  if (v == null) return "—";
  if (v >= 1e6) return `${(v / 1e6).toFixed(2)}M`;
  if (v >= 1e3) return `${(v / 1e3).toFixed(1)}k`;
  return v.toFixed(0);
}

function cellText(c: TimelineCell | undefined, band: number, mode: "change" | "volume") {
  const t = classify(c, band);
  if (mode === "volume") return c?.perDay ? fmtVol(c.perDay) : t === "lost" ? "0" : "";
  if (t === "new") return "new";
  if (t === "lost") return "stopped";
  if (t === "none" || c?.growth == null) return "";
  const p = c.growth * 100;
  return `${p >= 0 ? "+" : "−"}${Math.abs(p) >= 100 ? Math.round(Math.abs(p)) : Math.abs(p).toFixed(1)}%`;
}

/**
 * Client-level performance timeline: clients down the side, months across.
 * Additive view only — reads the client data the page already holds.
 */
export function ClientTimeline({
  kicker,
  title,
  basis,
  months,
  rows,
  currentMonth,
  defaultTop = 25,
}: {
  kicker: string;
  title: string;
  basis: string;
  months: string[];
  rows: TimelineRow[];
  currentMonth: string;
  defaultTop?: number;
}) {
  const latest = months.includes(currentMonth) ? currentMonth : months[months.length - 1];
  const [focus, setFocus] = useState<string>(latest);
  const [band, setBand] = useState(0.03);
  const [mode, setMode] = useState<"change" | "volume">("change");
  const [filter, setFilter] = useState<"all" | "up" | "down" | "flat" | "new" | "lost">("all");
  const [sort, setSort] = useState<"volume" | "change" | "name">("volume");
  const [top, setTop] = useState(defaultTop);
  const [query, setQuery] = useState("");
  const big = 0.25;
  const month = months.includes(focus) ? focus : latest;
  const prevMonth = months[months.indexOf(month) - 1];
  const scroller = useRef<HTMLDivElement>(null);
  // Bring the focused month into view (the latest month sits at the far right on long timelines).
  useEffect(() => {
    const box = scroller.current;
    const th = box?.querySelector<HTMLElement>(`[data-month="${month}"]`);
    if (box && th) box.scrollLeft = Math.max(0, th.offsetLeft - box.clientWidth + th.offsetWidth + 8);
  }, [month, months.length]);

  const summary = useMemo(() => {
    const counts = { up: 0, down: 0, flat: 0, new: 0, lost: 0 };
    const movers: { name: string; delta: number; growth: number | null }[] = [];
    for (const r of rows) {
      const t = classify(r.cells[month], band);
      if (t !== "none") counts[t]++;
      const now = r.cells[month]?.perDay ?? 0;
      const before = prevMonth ? (r.cells[prevMonth]?.perDay ?? 0) : 0;
      if (t !== "none") movers.push({ name: r.name, delta: now - before, growth: r.cells[month]?.growth ?? null });
    }
    movers.sort((a, b) => b.delta - a.delta);
    return { counts, gainers: movers.filter((m) => m.delta > 0).slice(0, 5), decliners: movers.filter((m) => m.delta < 0).slice(-5).reverse() };
  }, [rows, month, prevMonth, band]);

  const visible = useMemo(() => {
    const q = query.trim().toLowerCase();
    let list = rows.filter((r) => !q || r.name.toLowerCase().includes(q) || (r.group ?? "").toLowerCase().includes(q) || (r.category ?? "").toLowerCase().includes(q));
    if (filter !== "all") list = list.filter((r) => classify(r.cells[month], band) === filter);
    const vol = (r: TimelineRow) => r.cells[month]?.perDay ?? 0;
    const chg = (r: TimelineRow) => (r.cells[month]?.perDay ?? 0) - (prevMonth ? (r.cells[prevMonth]?.perDay ?? 0) : 0);
    list = [...list].sort((a, b) =>
      sort === "name" ? a.name.localeCompare(b.name) : sort === "change" ? Math.abs(chg(b)) - Math.abs(chg(a)) : vol(b) - vol(a) || (b.cells[prevMonth ?? ""]?.perDay ?? 0) - (a.cells[prevMonth ?? ""]?.perDay ?? 0),
    );
    return { total: list.length, shown: list.slice(0, top) };
  }, [rows, query, filter, sort, top, month, prevMonth, band]);

  const chip = (key: typeof filter, label: string, n: number, tone: string) => (
    <button
      type="button"
      onClick={() => setFilter(filter === key ? "all" : key)}
      className={`rounded-md px-3 py-2 text-left text-sm ${tone} ${filter === key ? "ring-2 ring-ink" : ""}`}
    >
      <span className="block text-lg font-semibold tabular-nums">{n.toLocaleString("en-IN")}</span>
      <span className="block text-xs">{label}</span>
    </button>
  );

  return (
    <Panel kicker={kicker} title={title}>
      <p className="mb-3 text-sm text-muted">
        Every client, every month. Each cell is the change in shipments per day versus the previous month ({basis}). Click a month to
        focus it; the counts and movers below follow the focused month.
      </p>

      <div className="mb-3 grid grid-cols-2 gap-2 sm:grid-cols-5">
        {chip("up", `gaining in ${labelMonth(month)}`, summary.counts.up, "bg-pine-soft text-pine")}
        {chip("down", "declining", summary.counts.down, "bg-brick-soft text-brick")}
        {chip("flat", `stable (±${Math.round(band * 100)}%)`, summary.counts.flat, "bg-surface text-ink")}
        {chip("new", "new this month", summary.counts.new, "bg-copper-soft text-copper")}
        {chip("lost", "stopped shipping", summary.counts.lost, "bg-ink-soft text-ink")}
      </div>

      <div className="mb-3 grid gap-3 md:grid-cols-2">
        <MoverBox title={`Biggest gains · ${labelMonth(month)} (per day)`} items={summary.gainers} positive />
        <MoverBox title={`Biggest declines · ${labelMonth(month)} (per day)`} items={summary.decliners} />
      </div>

      <div className="mb-2 flex flex-wrap items-center gap-2 text-sm">
        <input
          value={query}
          onChange={(e) => setQuery(e.target.value)}
          placeholder="Search client, group or category"
          className="min-w-0 flex-1 rounded-md border border-line bg-surface px-3 py-1.5 sm:max-w-xs"
        />
        <select value={sort} onChange={(e) => setSort(e.target.value as typeof sort)} className="rounded-md border border-line bg-surface px-2 py-1.5">
          <option value="volume">Sort: volume in {labelMonth(month)}</option>
          <option value="change">Sort: size of change</option>
          <option value="name">Sort: name</option>
        </select>
        <select value={band} onChange={(e) => setBand(Number(e.target.value))} className="rounded-md border border-line bg-surface px-2 py-1.5">
          <option value={0.03}>Stable = within ±3%</option>
          <option value={0.05}>Stable = within ±5%</option>
          <option value={0.1}>Stable = within ±10%</option>
        </select>
        <div className="flex overflow-hidden rounded-md border border-line">
          {(["change", "volume"] as const).map((m) => (
            <button key={m} type="button" onClick={() => setMode(m)} className={`px-2.5 py-1.5 ${mode === m ? "bg-ink text-on-copper" : "bg-surface"}`}>
              {m === "change" ? "% change" : "Per day"}
            </button>
          ))}
        </div>
        {filter !== "all" ? (
          <button type="button" className="text-copper underline underline-offset-2" onClick={() => setFilter("all")}>
            Clear filter
          </button>
        ) : null}
      </div>

      <div ref={scroller} className="max-h-[34rem] overflow-auto rounded-md border border-line">
        <table className="w-full border-separate border-spacing-0 text-xs">
          <thead className="sticky top-0 z-10 bg-raised">
            <tr>
              <th className="sticky left-0 z-20 min-w-[11rem] border-b border-line bg-raised px-2 py-2 text-left font-medium text-muted">Client</th>
              {months.map((m) => (
                <th key={m} data-month={m} className={`border-b border-line px-1 py-1 text-center font-medium ${m === month ? "bg-copper-soft" : ""}`}>
                  <button type="button" onClick={() => setFocus(m)} className={`w-full rounded px-1 py-1 ${m === month ? "text-copper" : "text-muted hover:text-ink"}`}>
                    {labelMonth(m)}
                  </button>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {visible.shown.map((r) => (
              <tr key={r.name}>
                <td className="sticky left-0 z-[1] max-w-[14rem] border-b border-line bg-raised px-2 py-1.5" title={[r.name, r.group, r.category].filter(Boolean).join(" · ")}>
                  <span className="block truncate font-medium">{r.name}</span>
                  {r.group || r.category ? <span className="block truncate text-[11px] text-muted">{[r.group, r.category].filter(Boolean).join(" · ")}</span> : null}
                </td>
                {months.map((m) => {
                  const c = r.cells[m];
                  return (
                    <td key={m} className={`border-b border-line p-0.5 ${m === month ? "bg-copper-soft/40" : ""}`}>
                      <div
                        className={`min-w-[3.6rem] rounded px-1 py-1 text-center tabular-nums ${cellStyle(c, band, big)}`}
                        title={`${r.name} · ${labelMonth(m)}: ${c?.perDay != null ? `${Math.round(c.perDay).toLocaleString("en-IN")} / day` : "no shipments"}${c?.growth != null ? ` (${c.growth >= 0 ? "+" : ""}${(c.growth * 100).toFixed(1)}% MoM)` : ""}${c?.note ? ` · ${c.note}` : ""}`}
                      >
                        {cellText(c, band, mode)}
                      </div>
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <div className="mt-2 flex flex-wrap items-center justify-between gap-2 text-xs text-muted">
        <div className="flex flex-wrap items-center gap-2">
          <Legend tone="bg-pine text-on-copper" label={`gain ≥ ${big * 100}%`} />
          <Legend tone="bg-pine-soft text-pine" label="gaining" />
          <Legend tone="bg-surface text-muted" label="stable" />
          <Legend tone="bg-brick-soft text-brick" label="declining" />
          <Legend tone="bg-brick text-on-copper" label={`decline ≥ ${big * 100}%`} />
          <Legend tone="bg-copper-soft text-copper" label="new" />
          <Legend tone="bg-ink-soft text-ink" label="stopped" />
        </div>
        <div className="flex items-center gap-2">
          <span>
            Showing {visible.shown.length.toLocaleString("en-IN")} of {visible.total.toLocaleString("en-IN")} clients
          </span>
          {visible.total > visible.shown.length ? (
            <button type="button" className="text-copper underline underline-offset-2" onClick={() => setTop(top < 100 ? 100 : 100000)}>
              {top < 100 ? "Show 100" : "Show all"}
            </button>
          ) : top > defaultTop ? (
            <button type="button" className="text-copper underline underline-offset-2" onClick={() => setTop(defaultTop)}>
              Show top {defaultTop}
            </button>
          ) : null}
        </div>
      </div>
    </Panel>
  );
}

function Legend({ tone, label }: { tone: string; label: string }) {
  return <span className={`rounded px-1.5 py-0.5 ${tone}`}>{label}</span>;
}

function MoverBox({ title, items, positive }: { title: string; items: { name: string; delta: number; growth: number | null }[]; positive?: boolean }) {
  return (
    <div className="min-w-0 rounded-md bg-surface p-3 text-sm">
      <p className="mb-1 text-xs text-muted">{title}</p>
      {items.length ? (
        <ul className="space-y-0.5">
          {items.map((m) => (
            <li key={m.name} className="flex justify-between gap-3">
              <span className="min-w-0 truncate" title={m.name}>{m.name}</span>
              <span className={`shrink-0 tabular-nums ${positive ? "text-pine" : "text-brick"}`}>
                {m.delta >= 0 ? "+" : "−"}
                {fmtVol(Math.abs(m.delta))}/day{m.growth != null ? ` (${m.growth >= 0 ? "+" : ""}${(m.growth * 100).toFixed(0)}%)` : ""}
              </span>
            </li>
          ))}
        </ul>
      ) : (
        <p className="text-xs text-muted">None.</p>
      )}
    </div>
  );
}
