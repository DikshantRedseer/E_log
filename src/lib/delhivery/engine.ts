import { labelMonth, shiftMonth } from "@/lib/logistics/model";
import {
  BACKEND_MONTHS,
  backend,
  CLIENTS,
  clientCategory,
  GROUPS,
  MASTER_ROW,
  masterValue,
  type ClientRow,
  type ExpertMonth,
} from "./data";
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

export type { Check, OutputRow, Source };

/* ------------------------------------------------------------------ */
/* History: backend (actual master) + any months generated in-portal   */
/* ------------------------------------------------------------------ */

export interface GeneratedMonth {
  month: string;
  expert: ExpertMonth;
  values: Record<number, number | null>;
}

export interface History {
  expert: Record<string, ExpertMonth>;
  master: (row: number, month: string) => number | null;
  isGenerated: (month: string) => boolean;
}

/** Values read from the user's previous-month final master file: row → month → value. They win over everything. */
export type MasterOverrides = Record<number, Record<string, number>>;

export function buildHistory(generated: GeneratedMonth[], overrides: MasterOverrides = {}): History {
  const expert: Record<string, ExpertMonth> = { ...backend.expert };
  const gen = new Map<string, GeneratedMonth>();
  for (const g of generated) {
    if (BACKEND_MONTHS.includes(g.month)) continue; // the stored master always wins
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
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

const sumBy = (m: ExpertMonth, names: readonly string[] | null, f: keyof ClientRow = "total") =>
  Object.entries(m).reduce((acc, [k, v]) => (names == null || names.includes(k) ? acc + v[f] : acc), 0);

export const expertTotal = (m: ExpertMonth, f: keyof ClientRow = "total") => sumBy(m, null, f);
export const groupShare = (m: ExpertMonth, names: readonly string[]) => {
  const t = expertTotal(m);
  return t ? sumBy(m, names) / t : 0;
};

/** Expert data is usable for share calibration only when the full client list is present (Jul'25 lacks Jiomart). */
const complete = (m: ExpertMonth | undefined) => !!m && CLIENTS.every((c) => c === "Myglamm" || c in m);


/* ------------------------------------------------------------------ */
/* Calibration — re-estimated from the backend history on every run    */
/* ------------------------------------------------------------------ */

export interface Beta {
  key: string;
  label: string;
  row: number;
  clients: readonly string[];
  beta: number;
  rawBeta: number;
  corr: number;
  pairs: number;
}

export interface Calibration {
  factor: number;
  factorMonth: string;
  factorHistory: { month: string; factor: number }[];
  categoryWindow: string[];
  betas: Beta[];
  bucket: { small: [number, number]; mid: [number, number]; pairs: number; fitSmall: number; fitMid: number };
}

const CATEGORY_WINDOW = 9;



const SHARE_DRIVERS = [
  { key: "fashion", label: "Fashion", row: 9, clients: GROUPS.fashion },
  { key: "electronics", label: "Electronics", row: 10, clients: GROUPS.electronics },
  { key: "horizontal", label: "Horizontal", row: 14, clients: GROUPS.horizontal },
  { key: "verticals", label: "Verticals", row: 15, clients: GROUPS.verticals },
  { key: "d2c", label: "D2C Brands", row: 16, clients: GROUPS.d2c },
] as const;

export function calibrate(): Calibration {
  const months = BACKEND_MONTHS;
  const last = months[months.length - 1];
  const factorHistory = months.map((m) => ({
    month: m,
    factor: (masterValue(22, m) ?? 0) / (expertTotal(backend.expert[m]) / 1e6),
  }));
  // The conversion factor used in the latest stored month (96.9% for every month Apr'26 → Sep'26).
  const factor = Math.round(factorHistory[factorHistory.length - 1].factor * 1000) / 1000;

  const pairs: [string, string][] = [];
  for (let i = 1; i < months.length; i++) {
    const [a, b] = [months[i - 1], months[i]];
    if (complete(backend.expert[a]) && complete(backend.expert[b])) pairs.push([a, b]);
  }
  const recent = pairs.slice(-CATEGORY_WINDOW);
  const betas: Beta[] = SHARE_DRIVERS.map((d) => {
    const x = recent.map(([a, b]) => groupShare(backend.expert[b], d.clients) - groupShare(backend.expert[a], d.clients));
    const y = recent.map(([a, b]) => (masterValue(d.row, b) ?? 0) - (masterValue(d.row, a) ?? 0));
    const { beta, corr } = regressThroughOrigin(x, y);
    // A negative pass-through has no economic meaning here; floor at zero (the share is then carried).
    return { ...d, beta: Math.max(0, beta), rawBeta: beta, corr, pairs: recent.length };
  });

  const dF = pairs.map(([a, b]) => (masterValue(9, b) ?? 0) - (masterValue(9, a) ?? 0));
  const dE = pairs.map(([a, b]) => (masterValue(10, b) ?? 0) - (masterValue(10, a) ?? 0));
  const dS = pairs.map(([a, b]) => (masterValue(6, b) ?? 0) - (masterValue(6, a) ?? 0));
  const dM = pairs.map(([a, b]) => (masterValue(7, b) ?? 0) - (masterValue(7, a) ?? 0));
  const small = ols2(dF, dE, dS);
  const mid = ols2(dF, dE, dM);
  const mae = (y: number[], c: [number, number]) => y.reduce((acc, yi, i) => acc + Math.abs(yi - c[0] * dF[i] - c[1] * dE[i]), 0) / y.length;
  const carry = (y: number[]) => y.reduce((a, yi) => a + Math.abs(yi), 0) / y.length;

  return {
    factor,
    factorMonth: last,
    factorHistory,
    categoryWindow: recent.map(([, b]) => b),
    betas,
    bucket: {
      small,
      mid,
      pairs: pairs.length,
      fitSmall: 1 - mae(dS, small) / carry(dS),
      fitMid: 1 - mae(dM, mid) / carry(dM),
    },
  };
}

/* ------------------------------------------------------------------ */
/* Monthly calculation                                                 */
/* ------------------------------------------------------------------ */



export interface ClientLine {
  name: string;
  category: "Fashion" | "Electronics" | "Others";
  prev: number;
  current: number;
  growth: number | null;
  prevShare: number;
  share: number;
  deltaShare: number;
  /** Contribution to the Delhivery category share, in share points (β × Δ client share). */
  categoryImpact: number;
  delivered: number;
  dto: number;
  rto: number;
}

export interface DriverLine {
  key: string;
  label: string;
  row: number;
  prevClientShare: number;
  clientShare: number;
  deltaClient: number;
  beta: number;
  prevValue: number;
  value: number;
}


export interface MonthResult {
  month: string;
  prevMonth: string;
  yearAgoMonth: string;
  calibration: Calibration;
  expertTotalRaw: number;
  expertTotalMn: number;
  delivered: number;
  dto: number;
  rto: number;
  factor: number;
  alignment: QuarterAlignment | null;
  total: number;
  clients: ClientLine[];
  drivers: DriverLine[];
  buckets: {
    small: number;
    mid: number;
    large: number;
    prev: [number, number, number];
    dSmall: number;
    dMid: number;
    catSmall: number;
    catMid: number;
    seasSmall: number;
    seasMid: number;
  };
  growth: number;
  trends: Trends;
  air: { prev: number; trend: number; surge: number; uplift: number; perSurge: number; value: number };
  cod: { prev: number; trend: number; value: number };
  pricing: PricingBlock;
  categoryVolumes: { fashion: number; electronics: number; others: number; prev: [number, number, number] };
  rows: OutputRow[];
  values: Record<number, number | null>;
  checks: Check[];
  trend: { month: string; total: number | null; generated: boolean }[];
}

const CARRIED = new Set([2, 3]);
const BLANK = new Set([26, 27, 28, 29, 31, 33, 37, 40]);

export class MonthError extends Error {}

/** User-adjustable inputs. Everything else is derived. */
export interface Assumptions {
  /** Revenue per shipment (INR). null = use the suggested value. */
  rps: number | null;
  /** Air share uplift, in pp, per 10% of demand growth above the normal monthly growth. */
  airPerSurge: number;
}

export const DEFAULT_ASSUMPTIONS: Assumptions = { rps: null, airPerSurge: 0.1 };

/* ---------- Trend and seasonality helpers (stored master months only) ---------- */



export interface SeasonalYear {
  month: string;
  growth: number;
  residSmall: number;
  residMid: number;
}

export interface Trends {
  window: string[];
  normalGrowth: number;
  airSlope: number;
  codSlope: number;
  rpsDrift: number;
  seasonal: { years: SeasonalYear[]; small: number; mid: number };
}

/**
 * Trends from the last 12 stored months, and the same-calendar-month seasonal
 * response of the weight mix to the demand jump (last 3 years), measured on what
 * the category mix alone does not explain.
 */
export function trends(month: string, cal: Calibration, history?: History): Trends {
  // Window ends at the previous month, read through history so a finalised month (from the
  // uploaded final master) or a generated month counts as the latest actual.
  const last = shiftMonth(month, -1);
  const read = (row: number, m: string) => (history ? history.master(row, m) : masterValue(row, m));
  const window: string[] = [];
  for (let i = 11; i >= 0; i--) window.push(shiftMonth(last, -i));
  const mv = (row: number, m: string) => read(row, m) ?? 0;
  const growths = window.map((m) => mv(22, m) / mv(22, shiftMonth(m, -1)) - 1);
  const rpsMoM = window.slice(-6).map((m) => mv(18, m) / mv(18, shiftMonth(m, -1)) - 1);

  const years: SeasonalYear[] = [];
  for (let back = 1; back <= 3; back++) {
    const m = shiftMonth(month, -12 * back);
    const p = shiftMonth(m, -1);
    if (read(22, m) == null || read(22, p) == null || read(6, p) == null) continue;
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

  return {
    window,
    normalGrowth: growths.reduce((a, b) => a + b, 0) / growths.length,
    airSlope: slope(window.map((m) => mv(12, m))),
    // COD has been drifting down; a positive fitted slope is not carried forward.
    codSlope: Math.min(0, slope(window.map((m) => mv(38, m)))),
    rpsDrift: median(rpsMoM),
    seasonal: { years, small: k("residSmall"), mid: k("residMid") },
  };
}

/**
 * Reported-quarter alignment. Delhivery is listed, so each finalised quarter in the master is
 * aligned to its reported shipments and revenue (e.g. Jul–Sep'26: 325.0 Mn shipments, ₹1,961 Cr).
 * A new month uses the latest complete calendar quarter before it:
 *   conversion factor   = Σ master Total Shipments ÷ Σ Expert total
 *   revenue / shipment  = Σ master Total Revenue ÷ Σ master Total Shipments
 */
export interface QuarterAlignment {
  months: string[];
  expertMn: number;
  shipments: number;
  revenueCr: number;
  factor: number;
  rps: number;
}

export function quarterAlignment(month: string, history: History): QuarterAlignment | null {
  const [y, m] = month.split("-").map(Number);
  const qStart = `${y}-${String(Math.floor((m - 1) / 3) * 3 + 1).padStart(2, "0")}`;
  for (let back = 1; back <= 4; back++) {
    const start = shiftMonth(qStart, -3 * back);
    const months = [start, shiftMonth(start, 1), shiftMonth(start, 2)];
    const ok = months.every((q) => history.expert[q] && history.master(22, q) != null && history.master(18, q) != null);
    if (!ok) continue;
    const expertMn = months.reduce((a, q) => a + expertTotal(history.expert[q]) / 1e6, 0);
    const shipments = months.reduce((a, q) => a + (history.master(22, q) ?? 0), 0);
    const revenueCr = months.reduce((a, q) => a + ((history.master(18, q) ?? 0) * (history.master(22, q) ?? 0)) / 10, 0);
    if (!expertMn || !shipments) continue;
    return { months, expertMn, shipments, revenueCr, factor: shipments / expertMn, rps: (revenueCr * 10) / shipments };
  }
  return null;
}

export interface PricingBlock {
  prevYields: [number, number, number];
  mixAtPrevYields: number;
  /** Mix effect: previous yields at the new weight mix ÷ previous yields at the previous mix. */
  mixRatio: number;
  /** Revenue-per-shipment anchor: the latest reported-aligned quarter (falls back to last month). */
  anchorRps: number;
  anchorLabel: string;
  suggestedRps: number;
  rps: number;
  rpsIsOverride: boolean;
  scale: number;
  yields: [number, number, number];
}

export function computeMonth(
  month: string,
  expert: ExpertMonth,
  history: History,
  cal = calibrate(),
  assumptions: Assumptions = DEFAULT_ASSUMPTIONS,
): MonthResult {
  const prevMonth = shiftMonth(month, -1);
  const yearAgoMonth = shiftMonth(month, -12);
  const prevExpert = history.expert[prevMonth];
  if (!prevExpert || history.master(22, prevMonth) == null) {
    throw new MonthError(
      `${labelMonth(month)} needs ${labelMonth(prevMonth)} as its base, and ${labelMonth(prevMonth)} is not in the backend yet. Upload ${labelMonth(prevMonth)} Expert data first.`,
    );
  }
  const P = (row: number) => history.master(row, prevMonth) ?? 0;

  // 1. Expert totals and conversion
  const expertTotalRaw = expertTotal(expert);
  const delivered = expertTotal(expert, "delivered");
  const dto = expertTotal(expert, "dto");
  const rto = expertTotal(expert, "rto");
  const expertTotalMn = expertTotalRaw / 1e6;
  const alignment = quarterAlignment(month, history);
  const factor = alignment ? alignment.factor : cal.factor;
  const total = expertTotalMn * factor;

  // 2. Player-level movement
  const prevTotal = expertTotal(prevExpert);
  const names = Array.from(new Set([...CLIENTS, ...Object.keys(expert)])).filter((n) => expert[n] || prevExpert[n]);
  const fashionBeta = cal.betas.find((b) => b.key === "fashion")!.beta;
  const elecBeta = cal.betas.find((b) => b.key === "electronics")!.beta;
  const clients: ClientLine[] = names.map((name) => {
    const cur = expert[name] ?? { delivered: 0, dto: 0, rto: 0, total: 0 };
    const prev = prevExpert[name]?.total ?? 0;
    const share = expertTotalRaw ? cur.total / expertTotalRaw : 0;
    const prevShare = prevTotal ? prev / prevTotal : 0;
    const category = clientCategory(name);
    const deltaShare = share - prevShare;
    const categoryImpact = category === "Fashion" ? fashionBeta * deltaShare : category === "Electronics" ? elecBeta * deltaShare : 0;
    return {
      name,
      category,
      prev,
      current: cur.total,
      growth: prev ? cur.total / prev - 1 : null,
      prevShare,
      share,
      deltaShare,
      categoryImpact,
      delivered: cur.delivered,
      dto: cur.dto,
      rto: cur.rto,
    };
  });
  clients.sort((a, b) => b.current - a.current);

  // 3. Category and demand-side shares: previous master share + β × Δ client-group share
  const drivers: DriverLine[] = cal.betas.map((b) => {
    const prevClientShare = groupShare(prevExpert, b.clients);
    const clientShare = groupShare(expert, b.clients);
    const deltaClient = clientShare - prevClientShare;
    const prevValue = P(b.row);
    return { key: b.key, label: b.label, row: b.row, prevClientShare, clientShare, deltaClient, beta: b.beta, prevValue, value: prevValue + b.beta * deltaClient };
  });
  const v = (key: string) => drivers.find((d) => d.key === key)!.value;
  const fashion = v("fashion");
  const electronics = v("electronics");
  const dF = fashion - P(9);
  const dE = electronics - P(10);

  // 4. Weight buckets: category mix + same-month seasonal response to the demand jump
  const tr = trends(month, cal, history);
  const prevFinal = P(22);
  const growth = prevFinal ? total / prevFinal - 1 : 0;
  const catSmall = cal.bucket.small[0] * dF + cal.bucket.small[1] * dE;
  const catMid = cal.bucket.mid[0] * dF + cal.bucket.mid[1] * dE;
  const seasSmall = tr.seasonal.small * growth;
  const seasMid = tr.seasonal.mid * growth;
  const dSmall = catSmall + seasSmall;
  const dMid = catMid + seasMid;
  const small = P(6) + dSmall;
  const mid = P(7) + dMid;
  const large = 1 - small - mid;

  // 5. Air: trend + uplift when demand surges above its normal monthly growth (festive peaks)
  const surge = Math.max(0, growth - tr.normalGrowth);
  const airUplift = (assumptions.airPerSurge / 100) * (surge / 0.1);
  const air = P(12) + tr.airSlope + airUplift;

  // 6. COD follows its downward trend
  const cod = P(38) + tr.codSlope;

  // 7. Revenue per shipment is the input; yields reconcile to it at the new weight mix
  const prevYields: [number, number, number] = [P(34), P(35), P(36)];
  const mixAtPrevYields = prevYields[0] * small + prevYields[1] * mid + prevYields[2] * large;
  const mixAtPrevMix = prevYields[0] * P(6) + prevYields[1] * P(7) + prevYields[2] * P(8);
  const mixRatio = mixAtPrevMix ? mixAtPrevYields / mixAtPrevMix : 1;
  const anchorRps = alignment ? alignment.rps : P(18);
  const anchorLabel = alignment ? `${labelMonth(alignment.months[0])}–${labelMonth(alignment.months[2])} reported-aligned` : labelMonth(prevMonth);
  const suggestedRps = anchorRps * mixRatio * (1 + tr.rpsDrift);
  const rpsIsOverride = assumptions.rps != null && Number.isFinite(assumptions.rps) && assumptions.rps > 0;
  const rps = rpsIsOverride ? (assumptions.rps as number) : suggestedRps;
  const scale = mixAtPrevYields ? rps / mixAtPrevYields : 1;
  const yields: [number, number, number] = [prevYields[0] * scale, prevYields[1] * scale, prevYields[2] * scale];

  // 8. Assemble the master rows
  const values: Record<number, number | null> = {};
  const set = (row: number, value: number | null) => (values[row] = value);
  for (const row of CARRIED) set(row, history.master(row, prevMonth));
  set(12, air);
  set(38, cod);
  set(34, yields[0]);
  set(35, yields[1]);
  set(36, yields[2]);
  set(4, expertTotalRaw ? rto / expertTotalRaw : null);
  set(5, expertTotalRaw ? dto / expertTotalRaw : null);
  set(6, small);
  set(7, mid);
  set(8, 1 - small - mid);
  set(9, fashion);
  set(10, electronics);
  set(11, 1 - fashion - electronics);
  set(13, 1 - (values[12] ?? 0));
  set(14, v("horizontal"));
  set(15, v("verticals"));
  set(16, v("d2c"));
  set(17, 1 - v("horizontal") - v("verticals") - v("d2c"));
  set(22, total);
  set(21, (values[5] ?? 0) * total);
  set(20, total - (values[21] ?? 0));
  set(30, daysIn(month));
  set(23, total / daysIn(month));
  set(18, rps);
  set(43, yields[0] * small + yields[1] * mid + yields[2] * large);
  set(19, (values[18] ?? 0) * total / 10);
  set(24, (values[38] ?? 0) * total);
  set(25, total - (values[24] ?? 0));
  set(32, ((values[18] ?? 0) - 1.2) * (values[20] ?? 0));
  set(39, 1 - (values[38] ?? 0));
  set(41, (values[43] ?? 0) * total / 10);
  set(42, (values[41] ?? 0) - (values[19] ?? 0));
  set(44, values[18]);
  set(45, total * small);
  set(46, total * mid);
  set(47, total * (1 - small - mid));
  for (const row of BLANK) set(row, null);

  const rows: OutputRow[] = backend.master.map((r) => {
    const source: Source = BLANK.has(r.row)
      ? "blank"
      : CARRIED.has(r.row)
        ? "carried"
        : [4, 5, 22].includes(r.row)
          ? "expert"
          : r.row === 18
            ? "input"
            : [6, 7, 9, 10, 12, 14, 15, 16, 38].includes(r.row)
              ? "model"
              : "formula";
    return {
      row: r.row,
      parId: r.parId,
      name: r.name,
      parent: r.parent,
      unit: r.unit,
      format: r.format,
      source,
      note: NOTES[r.row] ?? (source === "carried" ? `Not in Expert data — carried from ${labelMonth(prevMonth)}` : ""),
      value: values[r.row] ?? null,
      prev: history.master(r.row, prevMonth),
      yearAgo: history.master(r.row, yearAgoMonth),
    };
  });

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
    expertTotalRaw,
    expertTotalMn,
    delivered,
    dto,
    rto,
    factor,
    alignment,
    total,
    clients,
    drivers,
    buckets: { small, mid, large, prev: [P(6), P(7), P(8)], dSmall, dMid, catSmall, catMid, seasSmall, seasMid },
    growth,
    trends: tr,
    air: { prev: P(12), trend: tr.airSlope, surge, uplift: airUplift, perSurge: assumptions.airPerSurge, value: air },
    cod: { prev: P(38), trend: tr.codSlope, value: cod },
    pricing: { prevYields, mixAtPrevYields, mixRatio, anchorRps, anchorLabel, suggestedRps, rps, rpsIsOverride, scale, yields },
    categoryVolumes: {
      fashion: fashion * total,
      electronics: electronics * total,
      others: (1 - fashion - electronics) * total,
      prev: [P(9) * P(22), P(10) * P(22), P(11) * P(22)],
    },
    rows,
    values,
    checks: [],
    trend,
  };
  result.checks = validate(result, expert, history);
  return result;
}

const NOTES: Record<number, string> = {
  4: "Expert RTO ÷ Expert total",
  5: "Expert DTO ÷ Expert total",
  6: "Prev + category-mix response + same-month seasonal response to demand jump",
  7: "Prev + category-mix response + same-month seasonal response to demand jump",
  12: "Prev + 12-month trend + uplift for demand surge above normal growth",
  34: "Prev yield × (revenue per shipment ÷ prev yields at new mix)",
  35: "Prev yield × (revenue per shipment ÷ prev yields at new mix)",
  36: "Prev yield × (revenue per shipment ÷ prev yields at new mix)",
  38: "Prev + 12-month downward trend",
  8: "1 − <3 kg − 3–5 kg",
  9: "Prev + β × Δ Fashion-client share",
  10: "Prev + β × Δ Electronics-client share",
  11: "1 − Fashion − Electronics",
  13: "1 − Air",
  14: "Prev + β × Δ Horizontal-client share",
  15: "Prev + β × Δ Vertical-client share",
  16: "Prev + β × Δ D2C-client share",
  17: "1 − Horizontal − Verticals − D2C",
  18: "Input — defaults to prev yields at the new mix × price trend; editable",
  19: "Revenue per shipment × Total ÷ 10",
  20: "Total − Reverse",
  21: "RVP % × Total",
  22: "Expert total ÷ 10⁶ × conversion factor",
  23: "Total ÷ days in month",
  24: "COD % × Total",
  25: "Total − COD",
  30: "Days in month",
  32: "(Revenue per shipment − 1.2) × Forward",
  39: "1 − COD %",
  41: "Yield (Cal) × Total ÷ 10",
  42: "Check: row 41 − row 19",
  43: "SUMPRODUCT(yields, weight buckets)",
  44: "= Revenue per shipment",
  45: "Total × <3 kg share",
  46: "Total × 3–5 kg share",
  47: "Total × >5 kg share",
};

/* ------------------------------------------------------------------ */
/* Validation against historical trends                                */
/* ------------------------------------------------------------------ */



function validate(r: MonthResult, expert: ExpertMonth, history: History): Check[] {
  const checks: Check[] = [];
  const months = BACKEND_MONTHS.slice(-12);

  // Coverage of client groups
  const missing = CLIENTS.filter((c) => c !== "Myglamm" && !(c in expert));
  checks.push(
    missing.length
      ? { level: "warn", title: "Client groups missing", detail: `${missing.join(", ")} not in the upload — treated as zero.` }
      : { level: "ok", title: "All client groups present", detail: `${Object.keys(expert).length} cl_cat groups read from the Expert file.` },
  );

  // Totals consistency
  const sumParts = r.delivered + r.dto + r.rto;
  checks.push(
    Math.abs(sumParts - r.expertTotalRaw) < 1
      ? { level: "ok", title: "Expert totals reconcile", detail: `Delivered + DTO + RTO = ${(r.expertTotalRaw / 1e6).toFixed(3)} Mn.` }
      : { level: "warn", title: "Expert totals do not reconcile", detail: `Delivered + DTO + RTO = ${(sumParts / 1e6).toFixed(3)} Mn vs Total ${(r.expertTotalRaw / 1e6).toFixed(3)} Mn.` },
  );

  // MoM against the historical range
  const moms = months.slice(1).map((m, i) => (masterValue(22, m) ?? 0) / (masterValue(22, months[i]) ?? 1) - 1);
  const mr = range(moms);
  const prevTotal = history.master(22, r.prevMonth) ?? 0;
  const mom = r.total / prevTotal - 1;
  checks.push({
    level: mom < mr.min - 0.02 || mom > mr.max + 0.02 ? "warn" : "ok",
    title: `MoM ${mom >= 0 ? "+" : ""}${pct(mom)}`,
    detail: `Last 12 months ranged ${pct(mr.min)} to ${pct(mr.max)}.`,
  });

  // YoY
  const ya = history.master(22, r.yearAgoMonth);
  if (ya) {
    const yoy = r.total / ya - 1;
    const yoys = months
      .map((m) => [masterValue(22, m), masterValue(22, shiftMonth(m, -12))] as const)
      .filter(([a, b]) => a != null && b != null)
      .map(([a, b]) => (a as number) / (b as number) - 1);
    const yr = yoys.length ? range(yoys) : null;
    checks.push({
      level: yr && (yoy < yr.min - 0.05 || yoy > yr.max + 0.05) ? "warn" : "ok",
      title: `YoY ${yoy >= 0 ? "+" : ""}${pct(yoy)} vs ${labelMonth(r.yearAgoMonth)}`,
      detail: yr ? `Recent YoY ranged ${pct(yr.min)} to ${pct(yr.max)}.` : "No YoY history to compare.",
    });
  }

  // QoQ: month vs average of the previous quarter's months
  const q = Math.floor((Number(r.month.slice(5)) - 1) / 3);
  const qStart = `${r.month.slice(0, 4)}-${String(q * 3 + 1).padStart(2, "0")}`;
  const prevQ = [shiftMonth(qStart, -3), shiftMonth(qStart, -2), shiftMonth(qStart, -1)];
  const prevQVals = prevQ.map((m) => history.master(22, m)).filter((x): x is number => x != null);
  if (prevQVals.length === 3) {
    const avg = prevQVals.reduce((a, b) => a + b, 0) / 3;
    checks.push({
      level: "ok",
      title: `vs previous-quarter average ${r.total >= avg ? "+" : ""}${pct(r.total / avg - 1)}`,
      detail: `${prevQ.map(labelMonth).join(", ")} averaged ${avg.toFixed(2)} Mn per month.`,
    });
  }

  // Shares inside their historical bands
  const bands: [number, string][] = [
    [4, "RTO %"],
    [5, "RVP %"],
    [9, "Fashion %"],
    [10, "Electronics %"],
    [6, "<3 kg share"],
    [7, "3–5 kg share"],
    [12, "Air %"],
    [38, "COD %"],
  ];
  for (const [row, label] of bands) {
    const hist = months.map((m) => masterValue(row, m)).filter((x): x is number => x != null);
    const b = range(hist);
    const val = r.values[row] ?? 0;
    const pad = (b.max - b.min) * 0.25;
    const out = val < b.min - pad || val > b.max + pad;
    checks.push({
      level: out ? "warn" : "ok",
      title: `${label} ${pct(val, 2)}`,
      detail: `12-month band ${pct(b.min, 2)} – ${pct(b.max, 2)}; change ${pp(val - (r.rows.find((x) => x.row === row)?.prev ?? val))}.`,
    });
  }

  // Internal consistency
  const v = r.values;
  const cat = (v[9] ?? 0) + (v[10] ?? 0) + (v[11] ?? 0);
  const bucket = (v[6] ?? 0) + (v[7] ?? 0) + (v[8] ?? 0);
  const vols = (v[45] ?? 0) + (v[46] ?? 0) + (v[47] ?? 0);
  const fr = (v[20] ?? 0) + (v[21] ?? 0);
  const ok =
    Math.abs(cat - 1) < 1e-9 &&
    Math.abs(bucket - 1) < 1e-9 &&
    Math.abs(vols - r.total) < 1e-9 &&
    Math.abs(fr - r.total) < 1e-9 &&
    Math.abs(v[42] ?? 0) < 1e-6;
  checks.push({
    level: ok ? "ok" : "block",
    title: ok ? "Output is internally consistent" : "Output does not add up",
    detail:
      "Categories and weight buckets sum to 100%; bucket volumes and Forward + Reverse equal Total Shipments; yields × weight mix equal revenue per shipment (row 42 = 0).",
  });
  return checks;
}

/* ------------------------------------------------------------------ */
/* Backtest: replay each stored month from its predecessor              */
/* ------------------------------------------------------------------ */

export interface BacktestLine {
  month: string;
  total: [number, number];
  fashion: [number, number];
  electronics: [number, number];
  small: [number, number];
}

export function backtest(count = 6): BacktestLine[] {
  const cal = calibrate();
  const history = buildHistory([]);
  return BACKEND_MONTHS.slice(-count).map((m) => {
    const r = computeMonth(m, backend.expert[m], history, cal);
    const a = (row: number) => masterValue(row, m) ?? 0;
    return {
      month: m,
      total: [r.total, a(22)],
      fashion: [r.values[9] ?? 0, a(9)],
      electronics: [r.values[10] ?? 0, a(10)],
      small: [r.values[6] ?? 0, a(6)],
    };
  });
}

export function storedMonthRows(month: string) {
  return backend.master.map((r) => ({
    ...r,
    value: masterValue(r.row, month),
    prev: masterValue(r.row, shiftMonth(month, -1)),
  }));
}

export { MASTER_ROW };
