import { labelMonth, shiftMonth } from "@/lib/logistics/model";
import {
  daysIn,
  median,
  ols2,
  pct,
  pp,
  range,
  regressThroughOrigin,
  slope,
  type Check,
  type OutputRow,
  type Source,
} from "@/lib/players/common";
import { calibrate as calibrateDelhivery } from "@/lib/delhivery/engine";
import { BACKEND_EXPERT, BACKEND_MONTHS, backend, masterValue, metaOf, type XbMonth } from "./data";

export type { Check, OutputRow, Source };

/* ------------------------------------------------------------------ */
/* History: final master overrides > generated months > stored master   */
/* ------------------------------------------------------------------ */

export type MasterOverrides = Record<number, Record<string, number>>;

export interface GeneratedMonth {
  month: string;
  expert: XbMonth;
  values: Record<number, number | null>;
}

export interface History {
  expert: Record<string, XbMonth>;
  master: (row: number, month: string) => number | null;
  isGenerated: (month: string) => boolean;
}

export function buildHistory(generated: GeneratedMonth[], overrides: MasterOverrides = {}): History {
  const expert: Record<string, XbMonth> = { ...BACKEND_EXPERT };
  const gen = new Map<string, GeneratedMonth>();
  for (const g of generated) {
    if (BACKEND_MONTHS.includes(g.month)) continue;
    expert[g.month] = g.expert;
    gen.set(g.month, g);
  }
  return {
    expert,
    master: (row, month) => {
      const o = overrides[row]?.[month];
      if (typeof o === "number") return o;
      const g = gen.get(month);
      if (g) return g.values[row] ?? null;
      return masterValue(row, month);
    },
    isGenerated: (month) => gen.has(month),
  };
}

/* ------------------------------------------------------------------ */
/* Client-level helpers (shares on the FW basis: FW exists every month) */
/* ------------------------------------------------------------------ */

const sum = (r: Record<string, number>) => Object.values(r).reduce((a, b) => a + b, 0);
export const fwTotal = (m: XbMonth) => sum(m.fw);
export const rvpTotal = (m: XbMonth) => sum(m.rvp);

type Pred = (client: string) => boolean;

function share(m: XbMonth, pred: Pred) {
  const t = fwTotal(m);
  if (!t) return 0;
  return Object.entries(m.fw).reduce((a, [k, v]) => (pred(k) ? a + v : a), 0) / t;
}

interface DriverDef {
  key: string;
  label: string;
  row: number;
  basis: string;
  measure: (m: XbMonth) => number;
}

const DRIVERS: DriverDef[] = [
  { key: "fashion", label: "Fashion", row: 9, basis: "Fashion clients", measure: (m) => share(m, (c) => metaOf(c).category === "Fashion") },
  { key: "electronics", label: "Electronics", row: 10, basis: "Electronics clients", measure: (m) => share(m, (c) => metaOf(c).category === "Electronics") },
  { key: "air", label: "Air", row: 12, basis: "AIR accounts", measure: (m) => m.airShare },
  { key: "horizontal", label: "Horizontal", row: 14, basis: "Horizontal clients", measure: (m) => share(m, (c) => metaOf(c).group === "Horizontal") },
  { key: "verticals", label: "Verticals", row: 15, basis: "Vertical clients", measure: (m) => share(m, (c) => metaOf(c).group === "Vertical") },
  { key: "d2c", label: "D2C Brands", row: 16, basis: "D2C clients", measure: (m) => share(m, (c) => metaOf(c).group === "D2C Brands") },
];

/* ------------------------------------------------------------------ */
/* Calibration                                                         */
/* ------------------------------------------------------------------ */

export interface DriverCal {
  key: string;
  label: string;
  row: number;
  basis: string;
  beta: number;
  corr: number;
  pairs: number;
  /** "client" = moves with the client share; "trend" = no reliable client link, follows its 12-month trend. */
  mode: "client" | "trend";
}

export interface Calibration {
  drivers: DriverCal[];
  bucket: { small: [number, number]; mid: [number, number]; pairs: number; source: "xpressbees" | "delhivery" };
  pairs: [string, string][];
}

const MIN_CORR = 0.3;

export function calibrate(): Calibration {
  const pairs: [string, string][] = [];
  for (let i = 1; i < BACKEND_MONTHS.length; i++) pairs.push([BACKEND_MONTHS[i - 1], BACKEND_MONTHS[i]]);
  const drivers: DriverCal[] = DRIVERS.map((d) => {
    const x = pairs.map(([a, b]) => d.measure(BACKEND_EXPERT[b]) - d.measure(BACKEND_EXPERT[a]));
    const y = pairs.map(([a, b]) => (masterValue(d.row, b) ?? 0) - (masterValue(d.row, a) ?? 0));
    const { beta, corr } = regressThroughOrigin(x, y);
    const usable = beta > 0 && corr >= MIN_CORR;
    return { key: d.key, label: d.label, row: d.row, basis: d.basis, beta: usable ? beta : 0, corr, pairs: pairs.length, mode: usable ? "client" : "trend" };
  });

  // Weight buckets respond to category mix — calibrated on the master's own month-on-month history.
  const months = backend.masterMonths.filter((m) => m >= "2023-01");
  const dF: number[] = [], dE: number[] = [], dS: number[] = [], dM: number[] = [];
  for (let i = 1; i < months.length; i++) {
    const [a, b] = [months[i - 1], months[i]];
    const v = [9, 10, 6, 7].map((r) => [masterValue(r, a), masterValue(r, b)]);
    if (v.some(([x, y]) => x == null || y == null)) continue;
    dF.push(v[0][1]! - v[0][0]!);
    dE.push(v[1][1]! - v[1][0]!);
    dS.push(v[2][1]! - v[2][0]!);
    dM.push(v[3][1]! - v[3][0]!);
  }
  // Expected signs: more Fashion → more <3 kg and fewer 3–5 kg; more Electronics → the reverse.
  // The Xpressbees master's hand-set history is too flat to show this reliably; when its fit has the
  // wrong sign, use the Delhivery-calibrated response (same category → weight logic, data-backed).
  const small = ols2(dF, dE, dS);
  const mid = ols2(dF, dE, dM);
  const logical = small[0] >= 0 && small[1] <= 0 && mid[0] <= 0 && mid[1] >= 0;
  const bucket = logical
    ? { small, mid, pairs: dS.length, source: "xpressbees" as const }
    : (() => {
        const d = calibrateDelhivery().bucket;
        return { small: d.small, mid: d.mid, pairs: d.pairs, source: "delhivery" as const };
      })();
  return { drivers, bucket, pairs };
}

/* ------------------------------------------------------------------ */
/* Trends and seasonality (through history → includes finalised months) */
/* ------------------------------------------------------------------ */

export interface SeasonalYear {
  month: string;
  growth: number;
  residSmall: number;
  residMid: number;
}

export interface Trends {
  window: string[];
  slopes: Record<number, number>;
  rpsDrift: number;
  seasonal: { years: SeasonalYear[]; small: number; mid: number };
}

function trends(month: string, cal: Calibration, history: History): Trends {
  const last = shiftMonth(month, -1);
  const window: string[] = [];
  for (let i = 11; i >= 0; i--) window.push(shiftMonth(last, -i));
  const mv = (row: number, m: string) => history.master(row, m) ?? 0;
  const slopes: Record<number, number> = {};
  for (const row of [4, 9, 10, 12, 14, 15, 16, 38]) slopes[row] = slope(window.map((m) => mv(row, m)));
  const rpsMoM = window.slice(-6).map((m) => mv(18, m) / (mv(18, shiftMonth(m, -1)) || 1) - 1);

  const years: SeasonalYear[] = [];
  for (let back = 1; back <= 3; back++) {
    const m = shiftMonth(month, -12 * back);
    const p = shiftMonth(m, -1);
    if (history.master(22, m) == null || history.master(22, p) == null || history.master(6, p) == null) continue;
    const dF = mv(9, m) - mv(9, p);
    const dE = mv(10, m) - mv(10, p);
    years.push({
      month: m,
      growth: mv(22, m) / mv(22, p) - 1,
      residSmall: mv(6, m) - mv(6, p) - (cal.bucket.small[0] * dF + cal.bucket.small[1] * dE),
      residMid: mv(7, m) - mv(7, p) - (cal.bucket.mid[0] * dF + cal.bucket.mid[1] * dE),
    });
  }
  const gg = years.reduce((a, y) => a + y.growth * y.growth, 0);
  const k = (key: "residSmall" | "residMid") => (gg ? years.reduce((a, y) => a + y.growth * y[key], 0) / gg : 0);
  return { window, slopes, rpsDrift: median(rpsMoM), seasonal: { years, small: k("residSmall"), mid: k("residMid") } };
}

/* ------------------------------------------------------------------ */
/* Monthly calculation                                                 */
/* ------------------------------------------------------------------ */

export interface Assumptions {
  rps: number | null;
}
export const DEFAULT_ASSUMPTIONS: Assumptions = { rps: null };

export interface ClientLine {
  name: string;
  group: string;
  category: string;
  prev: number;
  current: number;
  prevFw: number;
  fw: number;
  rvp: number;
  growth: number | null;
  share: number;
  deltaShare: number;
  status: "new" | "lost" | "up" | "down" | "flat";
}

export interface DriverLine extends DriverCal {
  prevClient: number;
  client: number;
  deltaClient: number;
  prevValue: number;
  trend: number;
  value: number;
}

export interface MonthResult {
  month: string;
  prevMonth: string;
  yearAgoMonth: string;
  calibration: Calibration;
  trends: Trends;
  fw: number;
  rvp: number;
  rvpEstimated: boolean;
  total: number;
  growth: number;
  clients: ClientLine[];
  clientCount: number;
  top5Share: number;
  drivers: DriverLine[];
  buckets: { small: number; mid: number; large: number; prev: [number, number, number]; catSmall: number; catMid: number; seasSmall: number; seasMid: number };
  rto: { prev: number; trend: number; value: number };
  cod: { prev: number; trend: number; value: number };
  pricing: { prevYields: [number, number, number]; mixAtPrevYields: number; suggestedRps: number; rps: number; rpsIsOverride: boolean; scale: number; yields: [number, number, number] };
  rows: OutputRow[];
  values: Record<number, number | null>;
  checks: Check[];
  trend: { month: string; total: number | null; generated: boolean }[];
  expert: XbMonth;
}

export class MonthError extends Error {}

const CARRIED = new Set([2, 3]);
const BLANK = new Set([27, 28, 29, 30, 33, 37, 40, 41, 42]);
const MODEL = new Set([6, 7, 9, 10, 12, 14, 15, 16, 38, 4]);

const NOTES: Record<number, string> = {
  4: "Not in Expert data — prev + 12-month trend",
  5: "Expert RVP ÷ (FW + RVP)",
  6: "Prev + category-mix response + same-month seasonal response",
  7: "Prev + category-mix response + same-month seasonal response",
  8: "1 − <3 kg − 3–5 kg",
  11: "1 − Fashion − Electronics",
  13: "1 − Air",
  17: "1 − Horizontal − Verticals − D2C",
  18: "Input — defaults to prev yields at the new mix × price trend; editable",
  19: "Revenue per shipment × Total ÷ 10",
  20: "Total − Reverse (= Expert FW)",
  21: "Total × RVP % (= Expert RVP)",
  22: "Expert FW + RVP, as provided",
  23: "Total ÷ days in month",
  24: "Total × COD %",
  25: "Total − COD",
  26: "Revenue per shipment × Total ÷ 10",
  31: "Days in month",
  32: "(Revenue per shipment − 1.5) × Forward",
  34: "Prev yield × (revenue per shipment ÷ prev yields at new mix)",
  35: "Prev yield × (revenue per shipment ÷ prev yields at new mix)",
  36: "Prev yield × (revenue per shipment ÷ prev yields at new mix)",
  38: "Prev + 12-month trend",
  39: "1 − COD %",
  43: "SUMPRODUCT(yields, weight buckets)",
  44: "= Revenue per shipment",
};

export function computeMonth(month: string, expert: XbMonth, history: History, cal = calibrate(), assumptions: Assumptions = DEFAULT_ASSUMPTIONS): MonthResult {
  const prevMonth = shiftMonth(month, -1);
  const yearAgoMonth = shiftMonth(month, -12);
  const prevExpert = history.expert[prevMonth];
  if (!prevExpert || history.master(22, prevMonth) == null) {
    throw new MonthError(
      `${labelMonth(month)} needs ${labelMonth(prevMonth)} as its base, and ${labelMonth(prevMonth)} is not available yet. Upload ${labelMonth(prevMonth)} Expert data first.`,
    );
  }
  const P = (row: number) => history.master(row, prevMonth) ?? 0;
  const tr = trends(month, cal, history);

  // 1. Shipments exactly as provided
  const fw = fwTotal(expert) / 1e6;
  const rvpEstimated = !expert.hasRvp;
  const rvp = rvpEstimated ? (fw * P(5)) / (1 - P(5)) : rvpTotal(expert) / 1e6;
  const total = fw + rvp;
  const growth = P(22) ? total / P(22) - 1 : 0;

  // 2. Client-level movement (FW basis for shares, so months with and without RVP compare)
  const prevFwT = fwTotal(prevExpert);
  const curFwT = fwTotal(expert);
  const names = new Set([...Object.keys(expert.fw), ...Object.keys(expert.rvp), ...Object.keys(prevExpert.fw), ...Object.keys(prevExpert.rvp)]);
  const clients: ClientLine[] = [...names].map((name) => {
    const meta = metaOf(name);
    const cf = expert.fw[name] ?? 0;
    const cr = expert.rvp[name] ?? 0;
    const pf = prevExpert.fw[name] ?? 0;
    const pr = prevExpert.rvp[name] ?? 0;
    const shareNow = curFwT ? cf / curFwT : 0;
    const sharePrev = prevFwT ? pf / prevFwT : 0;
    // Growth on FW per day when the previous month had no RVP file.
    const prevTot = prevExpert.hasRvp ? pf + pr : pf;
    const curTot = prevExpert.hasRvp ? cf + cr : cf;
    const g = prevTot ? curTot / prevTot - 1 : null;
    const status: ClientLine["status"] = !prevTot && curTot ? "new" : prevTot && !curTot ? "lost" : g == null ? "flat" : g > 0.05 ? "up" : g < -0.05 ? "down" : "flat";
    return { name, group: meta.group, category: meta.category, prev: pf + pr, current: cf + cr, prevFw: pf, fw: cf, rvp: cr, growth: g, share: shareNow, deltaShare: shareNow - sharePrev, status };
  });
  clients.sort((a, b) => b.current - a.current);
  const top5Share = clients.slice(0, 5).reduce((a, c) => a + c.fw, 0) / (curFwT || 1);

  // 3. Share drivers: client link where history supports it, else the master's 12-month trend
  const drivers: DriverLine[] = cal.drivers.map((d) => {
    const def = DRIVERS.find((x) => x.key === d.key)!;
    const prevClient = def.measure(prevExpert);
    const client = def.measure(expert);
    const deltaClient = client - prevClient;
    const prevValue = P(d.row);
    const trend = tr.slopes[d.row] ?? 0;
    const value = d.mode === "client" ? prevValue + d.beta * deltaClient : prevValue + trend;
    return { ...d, prevClient, client, deltaClient, prevValue, trend, value };
  });
  const v = (k: string) => drivers.find((d) => d.key === k)!.value;
  const fashion = v("fashion");
  const electronics = v("electronics");
  const dF = fashion - P(9);
  const dE = electronics - P(10);

  // 4. Weight buckets
  const catSmall = cal.bucket.small[0] * dF + cal.bucket.small[1] * dE;
  const catMid = cal.bucket.mid[0] * dF + cal.bucket.mid[1] * dE;
  const seasSmall = tr.seasonal.small * growth;
  const seasMid = tr.seasonal.mid * growth;
  const small = P(6) + catSmall + seasSmall;
  const mid = P(7) + catMid + seasMid;
  const large = 1 - small - mid;

  // 5. RTO and COD follow their 12-month trends
  const rto = { prev: P(4), trend: tr.slopes[4] ?? 0, value: P(4) + (tr.slopes[4] ?? 0) };
  const cod = { prev: P(38), trend: tr.slopes[38] ?? 0, value: P(38) + (tr.slopes[38] ?? 0) };

  // 6. Revenue per shipment is the input; yields reconcile to it
  const prevYields: [number, number, number] = [P(34), P(35), P(36)];
  const mixAtPrevYields = prevYields[0] * small + prevYields[1] * mid + prevYields[2] * large;
  const suggestedRps = mixAtPrevYields * (1 + tr.rpsDrift);
  const rpsIsOverride = assumptions.rps != null && Number.isFinite(assumptions.rps) && assumptions.rps > 0;
  const rps = rpsIsOverride ? (assumptions.rps as number) : suggestedRps;
  const scale = mixAtPrevYields ? rps / mixAtPrevYields : 1;
  const yields: [number, number, number] = [prevYields[0] * scale, prevYields[1] * scale, prevYields[2] * scale];

  const values: Record<number, number | null> = {};
  const set = (r: number, x: number | null) => (values[r] = x);
  for (const r of CARRIED) set(r, history.master(r, prevMonth));
  set(4, rto.value);
  set(5, total ? rvp / total : null);
  set(6, small);
  set(7, mid);
  set(8, large);
  set(9, fashion);
  set(10, electronics);
  set(11, 1 - fashion - electronics);
  set(12, v("air"));
  set(13, 1 - v("air"));
  set(14, v("horizontal"));
  set(15, v("verticals"));
  set(16, v("d2c"));
  set(17, 1 - v("horizontal") - v("verticals") - v("d2c"));
  set(18, rps);
  set(22, total);
  set(21, rvp);
  set(20, fw);
  set(19, (rps * total) / 10);
  set(26, (rps * total) / 10);
  set(31, daysIn(month));
  set(23, total / daysIn(month));
  set(38, cod.value);
  set(24, total * cod.value);
  set(25, total - total * cod.value);
  set(32, (rps - 1.5) * fw);
  set(34, yields[0]);
  set(35, yields[1]);
  set(36, yields[2]);
  set(39, 1 - cod.value);
  set(43, yields[0] * small + yields[1] * mid + yields[2] * large);
  set(44, rps);
  for (const r of BLANK) set(r, null);

  const rows: OutputRow[] = backend.master
    .filter((r) => r.row <= 44)
    .map((r) => {
      const drv = drivers.find((d) => d.row === r.row);
      const source: Source = BLANK.has(r.row)
        ? "blank"
        : CARRIED.has(r.row)
          ? "carried"
          : r.row === 22 || r.row === 5 || r.row === 20 || r.row === 21
            ? "expert"
            : r.row === 18
              ? "input"
              : drv?.mode === "trend" || r.row === 4 || r.row === 38
                ? "trend"
                : MODEL.has(r.row)
                  ? "model"
                  : "formula";
      const note = drv
        ? drv.mode === "client"
          ? `Prev + β ${drv.beta.toFixed(3)} × Δ ${drv.basis} share`
          : `No reliable client link (corr ${drv.corr.toFixed(2)}) — prev + 12-month trend`
        : NOTES[r.row] ?? (source === "carried" ? `Not in Expert data — carried from ${labelMonth(prevMonth)}` : "");
      return {
        row: r.row,
        parId: r.parId,
        name: r.name || (r.row === 44 ? "Revenue per shipment (check)" : ""),
        parent: r.parent,
        unit: r.unit,
        format: r.format,
        source,
        note: r.row === 22 && rvpEstimated ? "Expert FW + RVP estimated from last month’s RVP % (no RVP file)" : note,
        value: values[r.row] ?? null,
        prev: history.master(r.row, prevMonth),
        yearAgo: history.master(r.row, yearAgoMonth),
      };
    })
    .filter((r) => r.name);

  const trend: MonthResult["trend"] = [];
  for (let i = 15; i >= 1; i--) {
    const m = shiftMonth(month, -i);
    trend.push({ month: m, total: history.master(22, m), generated: history.isGenerated(m) });
  }
  trend.push({ month, total, generated: true });

  const result: MonthResult = {
    month,
    prevMonth,
    yearAgoMonth,
    calibration: cal,
    trends: tr,
    fw,
    rvp,
    rvpEstimated,
    total,
    growth,
    clients,
    clientCount: Object.keys(expert.fw).length,
    top5Share,
    drivers,
    buckets: { small, mid, large, prev: [P(6), P(7), P(8)], catSmall, catMid, seasSmall, seasMid },
    rto,
    cod,
    pricing: { prevYields, mixAtPrevYields, suggestedRps, rps, rpsIsOverride, scale, yields },
    rows,
    values,
    checks: [],
    trend,
    expert,
  };
  result.checks = validate(result, history);
  return result;
}

function validate(r: MonthResult, history: History): Check[] {
  const checks: Check[] = [];
  const e = r.expert;
  const days = daysIn(r.month);
  checks.push(
    e.fwDays === days
      ? { level: "ok", title: `FW covers all ${days} days`, detail: "Every day-block was read; Grand Total rows excluded." }
      : { level: "warn", title: `FW covers ${e.fwDays} of ${days} days`, detail: "Totals are taken as reported, not extrapolated. Check the source export for missing days." },
  );
  if (r.rvpEstimated) checks.push({ level: "warn", title: "No RVP data", detail: "Reverse shipments estimated from last month’s RVP %. Upload the RVP file to replace the estimate." });
  else
    checks.push(
      e.rvpDays === days
        ? { level: "ok", title: `RVP covers all ${days} days`, detail: `${(r.rvp).toFixed(3)} Mn reverse pickups.` }
        : { level: "warn", title: `RVP covers ${e.rvpDays} of ${days} days`, detail: "Taken as reported (same practice as Sep'26, which had 29 of 30 days)." },
    );
  if (e.unmapped.length) {
    const vol = e.unmapped.reduce((a, n) => a + (e.fw[n.trim()] ?? 0) + (e.rvp[n.trim()] ?? 0), 0);
    checks.push({
      level: vol / 1e6 / r.total > 0.02 ? "warn" : "ok",
      title: `${e.unmapped.length} new client name${e.unmapped.length === 1 ? "" : "s"}`,
      detail: `${(vol / 1e6).toFixed(3)} Mn (${pct(vol / 1e6 / r.total, 2)}) from names not in the client mapping — counted as Others / Unclassified.`,
    });
  } else checks.push({ level: "ok", title: "All client names mapped", detail: "Every raw client name matched the existing mapping." });

  const stored = BACKEND_MONTHS.length ? backend.masterMonths.slice(-12) : [];
  const moms = stored.slice(1).map((m, i) => (masterValue(22, m) ?? 0) / (masterValue(22, stored[i]) ?? 1) - 1);
  const mr = range(moms);
  checks.push({
    level: r.growth < mr.min - 0.02 || r.growth > mr.max + 0.02 ? "warn" : "ok",
    title: `MoM ${r.growth >= 0 ? "+" : ""}${pct(r.growth)}`,
    detail: `Last 12 stored months ranged ${pct(mr.min)} to ${pct(mr.max)}. Shipments are the Expert numbers, not adjusted.`,
  });
  const ya = history.master(22, r.yearAgoMonth);
  if (ya) checks.push({ level: "ok", title: `YoY ${r.total >= ya ? "+" : ""}${pct(r.total / ya - 1)} vs ${labelMonth(r.yearAgoMonth)}`, detail: `${labelMonth(r.yearAgoMonth)} was ${ya.toFixed(2)} Mn.` });

  for (const [row, label] of [[5, "RVP %"], [9, "Fashion %"], [12, "Air %"], [14, "Horizontal %"], [6, "<3 kg share"]] as const) {
    const hist = stored.map((m) => masterValue(row, m)).filter((x): x is number => x != null);
    if (!hist.length) continue;
    const b = range(hist);
    const val = r.values[row] ?? 0;
    const pad = Math.max((b.max - b.min) * 0.25, 0.002);
    checks.push({
      level: val < b.min - pad || val > b.max + pad ? "warn" : "ok",
      title: `${label} ${pct(val, 2)}`,
      detail: `12-month band ${pct(b.min, 2)} – ${pct(b.max, 2)}; change ${pp(val - (r.rows.find((x) => x.row === row)?.prev ?? val))}.`,
    });
  }
  const v = r.values;
  const ok =
    Math.abs((v[9] ?? 0) + (v[10] ?? 0) + (v[11] ?? 0) - 1) < 1e-9 &&
    Math.abs((v[6] ?? 0) + (v[7] ?? 0) + (v[8] ?? 0) - 1) < 1e-9 &&
    Math.abs((v[20] ?? 0) + (v[21] ?? 0) - r.total) < 1e-9 &&
    Math.abs((v[43] ?? 0) - (v[18] ?? 0)) < 1e-6;
  checks.push({
    level: ok ? "ok" : "block",
    title: ok ? "Output is internally consistent" : "Output does not add up",
    detail: "Shares sum to 100%; Forward + Reverse = Total = Expert FW + RVP; yields × weight mix = revenue per shipment.",
  });
  return checks;
}

export function storedMonthRows(month: string) {
  return backend.master
    .filter((r) => r.row <= 44 && r.name)
    .map((r) => ({ ...r, value: masterValue(r.row, month), prev: masterValue(r.row, shiftMonth(month, -1)) }));
}
