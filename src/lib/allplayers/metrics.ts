import { shiftMonth } from "@/lib/logistics/model";
import { slope } from "@/lib/players/common";
import { tabs } from "./data";
import type { MasterValues } from "./engine";

/**
 * Month-to-month rules for the non-total rows of every player tab (user-approved 2026-12-22).
 *
 * Supply tabs without raw data (Shadowfax, Valmo, Ekart, ATS, Blue Dart, E-logistics Others) —
 * the Delhivery / Xpressbees rules minus the raw-data part:
 *   • RTO, RVP, COD: previous month + 12-month trend.
 *   • Weight buckets, Fashion / Electronics, Air, Horizontal / Verticals / D2C:
 *     previous month + last year's same-month seasonal change + 12-month trend.
 *   • Revenue per shipment: previous month × (1 + median monthly price drift, last 12 months);
 *     yields rescaled so Yield (Cal) = Σ yield × bucket share equals revenue per shipment.
 *   • Pincodes and other inputs: carried.
 * Demand tabs:
 *   • RVP: Meesho = input RVP; others = previous master × (input RVP ÷ previous input RVP).
 *   • COD: previous month + 12-month trend.
 *   • Captive %: previous month + change in the Data Model captive share (Valmo / Ekart / ATS).
 */

export interface MetricLine {
  row: number;
  name: string;
  prev: number | null;
  value: number;
  method: string;
}

export interface MetricContext {
  target: string;
  overrides: MasterValues;
  /** Captive share change (target − previous month) by captive network. */
  captiveDelta: Record<string, number>;
  /** Demand tab → { direct?: input RVP, ratio?: input RVP ÷ previous input RVP }. */
  rvp: Record<string, { direct?: number; ratio?: number }>;
  /** Demand tab → RTO % from the input file (GMV-weighted), when the file has an RTO row. */
  rto?: Record<string, number>;
  /** The tab's total shipments for the target month. */
  total?: number | null;
}

const CAPTIVE_OF: Record<string, string> = { Meesho: "Valmo", Flipkart: "Ekart", Myntra: "Ekart", Amazon: "ATS" };

const clamp01 = (x: number) => Math.min(1, Math.max(0, x));
const pp = (x: number) => `${x >= 0 ? "+" : "−"}${Math.abs(x * 100).toFixed(2)} pp`;

function value(ctx: MetricContext, tab: string, row: number, m: string): number | null {
  const o = ctx.overrides[tab]?.[row]?.[m];
  if (typeof o === "number") return o;
  const v = tabs[tab]?.rows.find((x) => x.row === row)?.values[m];
  return typeof v === "number" ? v : null;
}

function history(ctx: MetricContext, tab: string, row: number, n: number) {
  const P = shiftMonth(ctx.target, -1);
  return Array.from({ length: n }, (_, i) => value(ctx, tab, row, shiftMonth(P, i - n + 1))).filter((x): x is number => x != null);
}

/** Per-month OLS slope over the last 12 months (needs ≥ 6 points). */
function trend(ctx: MetricContext, tab: string, row: number) {
  const h = history(ctx, tab, row, 12);
  return h.length >= 6 ? slope(h) : 0;
}

/** Last year's change into the same calendar month (e.g. Nov'25 − Oct'25). */
function seasonal(ctx: MetricContext, tab: string, row: number) {
  const a = value(ctx, tab, row, shiftMonth(ctx.target, -12));
  const b = value(ctx, tab, row, shiftMonth(ctx.target, -13));
  return a != null && b != null ? a - b : 0;
}

function medianDrift(ctx: MetricContext, tab: string, row: number) {
  const h = history(ctx, tab, row, 13);
  const ch = h.slice(1).map((v, i) => (h[i] ? v / h[i] - 1 : NaN)).filter((x) => Number.isFinite(x)).sort((a, b) => a - b);
  if (!ch.length) return 0;
  const mid = Math.floor(ch.length / 2);
  return ch.length % 2 ? ch[mid] : (ch[mid - 1] + ch[mid]) / 2;
}

const is = (name: string, re: RegExp) => re.test(name.trim());

export function projectTabMetrics(tab: string, ctx: MetricContext): Record<number, MetricLine> {
  const t = tabs[tab];
  if (!t) return {};
  const P = shiftMonth(ctx.target, -1);
  const out: Record<number, MetricLine> = {};
  const inputs = t.rows.filter((r) => r.row !== t.totalRow && !r.external);
  const isInput = (row: number) => !t.rows.find((r) => r.row === row)?.formula;
  const prevOf = (row: number) => value(ctx, tab, row, P);
  const set = (row: number, name: string, v: number, method: string) => {
    if (!isInput(row) || !Number.isFinite(v)) return;
    out[row] = { row, name, prev: prevOf(row), value: v, method };
  };
  const find = (re: RegExp) => inputs.find((r) => r.name && is(r.name, re) && prevOf(r.row) != null);

  const trendRule = (r: { row: number; name: string }) => {
    const p = prevOf(r.row) as number;
    const tr = trend(ctx, tab, r.row);
    set(r.row, r.name, p <= 1 ? clamp01(p + tr) : p + tr, `Prev + 12-month trend (${pp(tr)})`);
  };
  const seasonalRule = (r: { row: number; name: string }) => {
    const p = prevOf(r.row) as number;
    const s = seasonal(ctx, tab, r.row);
    const tr = trend(ctx, tab, r.row);
    return { v: clamp01(p + s + tr), method: `Prev ${pp(s)} seasonal (last year same month) ${pp(tr)} trend` };
  };

  if (t.kind === "supply") {
    for (const re of [/^RTO$/i, /^RVP$/i]) {
      const r = find(re);
      if (r) trendRule({ row: r.row, name: r.name! });
    }
    // weight buckets: small / mid / large (the formula row takes the remainder in Excel)
    const buckets = [find(/^Share of small/i), find(/^Share of mid/i), find(/^Share of large/i)];
    const share: (number | null)[] = buckets.map((r) => (r ? prevOf(r.row) : null));
    buckets.forEach((r, i) => {
      if (!r || !isInput(r.row)) return;
      const x = seasonalRule({ row: r.row, name: r.name! });
      share[i] = x.v;
      set(r.row, r.name!, x.v, x.method);
    });
    // remainder for the formula bucket so the yields use the shares Excel will show
    const fIdx = buckets.findIndex((r) => r && !isInput(r.row));
    if (fIdx >= 0) share[fIdx] = clamp01(1 - share.reduce((a: number, v, i) => (i === fIdx ? a : a + (v ?? 0)), 0));
    // category, air, channel mix
    for (const re of [/^Fashion as %/i, /^Electronics as %/i, /^Air$/i, /^Horizontal$/i, /^Verticals$/i, /^D2C Brands$/i]) {
      const r = find(re);
      if (!r) continue;
      const x = seasonalRule({ row: r.row, name: r.name! });
      set(r.row, r.name!, x.v, x.method);
    }
    // complements typed as inputs in some tabs
    const air = find(/^Air$/i);
    const surface = find(/^Surface$/i);
    if (air && surface && out[air.row]) set(surface.row, surface.name!, 1 - out[air.row].value, "1 − Air");
    const ch = [find(/^Horizontal$/i), find(/^Verticals$/i), find(/^D2C Brands$/i)];
    const others = inputs.find((r) => r.name && /^Others$/i.test(r.name.trim()) && r.row > (ch[0]?.row ?? 0));
    if (others && prevOf(others.row) != null && ch.every((r) => r)) {
      const sum = ch.reduce((a, r) => a + (out[r!.row]?.value ?? prevOf(r!.row) ?? 0), 0);
      if ((prevOf(others.row) as number) < 1e-6 && sum > 0) {
        // Others has been 0: keep it at 0 and rescale the three channel shares to 100%
        for (const r of ch) if (out[r!.row]) out[r!.row] = { ...out[r!.row], value: out[r!.row].value / sum, method: `${out[r!.row].method}; rescaled so the channels sum to 100%` };
        set(others.row, others.name!, 0, "Kept at 0 (channels rescaled)");
      } else set(others.row, others.name!, clamp01(1 - sum), "1 − Horizontal − Verticals − D2C");
    }
    // COD
    const cod = find(/Cash on Delivery \(COD\)/i);
    if (cod) trendRule({ row: cod.row, name: cod.name! });
    const nonCod = find(/^Non COD/i);
    if (nonCod) {
      if (cod && out[cod.row]) set(nonCod.row, nonCod.name!, 1 - out[cod.row].value, "1 − COD");
      else trendRule({ row: nonCod.row, name: nonCod.name! });
    }
    // revenue per shipment + yields
    const rps = find(/^Revenue per shipment/i);
    if (rps) {
      const p = prevOf(rps.row) as number;
      const d = medianDrift(ctx, tab, rps.row);
      const nr = p * (1 + d);
      set(rps.row, rps.name!, nr, `Prev × (1 ${d >= 0 ? "+" : "−"} ${Math.abs(d * 100).toFixed(2)}% median monthly price drift)`);
      const ys = [find(/^Yield of small/i), find(/^Yield of mid/i), find(/^Yield of large/i)];
      if (ys.every((y) => y) && share.every((s) => s != null)) {
        const atNewMix = ys.reduce((a, y, i) => a + (prevOf(y!.row) as number) * (share[i] as number), 0);
        const k = atNewMix ? nr / atNewMix : 1;
        ys.forEach((y) => set(y!.row, y!.name!, (prevOf(y!.row) as number) * k, `Prev yield × ${k.toFixed(4)} so Yield (Cal) = revenue per shipment`));
      }
    }
  } else {
    // demand tabs
    const cod = find(/^COD$/i);
    if (cod) trendRule({ row: cod.row, name: cod.name! });
    const nonCod = find(/^Non-COD$/i);
    if (nonCod && cod && out[cod.row]) set(nonCod.row, nonCod.name!, 1 - out[cod.row].value, "1 − COD");
    const codP = find(/^CoD Product/i);
    if (codP) trendRule({ row: codP.row, name: codP.name! });
    const pre = find(/^Pre - Paid Product/i);
    if (pre && codP && out[codP.row]) set(pre.row, pre.name!, 1 - out[codP.row].value, "1 − CoD Product");
    const net = CAPTIVE_OF[tab];
    for (const re of [/^Captive\(%\)$/i, /^Captive\(%\) Product/i]) {
      const r = find(re);
      if (!r) continue;
      const p = prevOf(r.row) as number;
      if (net && ctx.captiveDelta[net] != null && p > 0) {
        set(r.row, r.name!, clamp01(p + ctx.captiveDelta[net]), `Prev ${pp(ctx.captiveDelta[net])} (change in ${net} captive share, Data Model)`);
        const pl = find(/^3PL\(%\)$/i);
        if (pl && out[r.row] && re.source.startsWith("^Captive\\(%\\)$")) set(pl.row, pl.name!, 1 - out[r.row].value, "1 − Captive");
      }
    }
    const rv = ctx.rvp[tab];
    for (const r of inputs.filter((x) => x.name && /^RVP/i.test(x.name.trim()) && (prevOf(x.row) ?? 2) < 1)) {
      const p = prevOf(r.row) as number;
      if (rv?.direct != null) set(r.row, r.name!, rv.direct, "Input file RVP");
      else if (rv?.ratio != null) set(r.row, r.name!, clamp01(p * rv.ratio), `Prev × ${rv.ratio.toFixed(4)} (input RVP ÷ previous input RVP)`);
    }
    // RTO Shipment (Mn) = Forward Shipments × input RTO % (user rule, 2026-12-23)
    const rtoPct = ctx.rto?.[tab];
    const rtoRow = inputs.find((r) => r.name && /^RTO Shipment/i.test(r.name.trim()));
    if (rtoRow && rtoPct != null && ctx.total != null) {
      const rvRow = inputs.find((x) => x.name && /^RVP/i.test(x.name.trim()) && (out[x.row]?.value ?? prevOf(x.row) ?? 2) < 1);
      const rvpNow = rvRow ? (out[rvRow.row]?.value ?? (prevOf(rvRow.row) as number)) : 0;
      const forward = ctx.total * (1 - rvpNow);
      set(rtoRow.row, rtoRow.name!, forward * rtoPct, `Forward shipments ${forward.toFixed(2)} Mn × input RTO ${(rtoPct * 100).toFixed(2)}%`);
    }
  }
  return out;
}
