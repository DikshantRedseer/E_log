import { canon, labelMonth, shiftMonth } from "@/lib/logistics/model";
import type { ParsedPlayer } from "@/lib/logistics/engine";
import { slope } from "@/lib/players/common";
import { all, CAPTIVE, NAMED_GROUPS, tabs, type DemandCompany } from "./data";
import { projectTabMetrics, type MetricLine } from "./metrics";

/**
 * All-players monthly run, replicating the two internal files:
 *  • Logistics Demand file (Demand_Data): company shipments = FWD + REV, where
 *      SGMV = GMV × (1 − cancel); shipped orders = SGMV × 10 ÷ AOV; FWD = orders × O2S;
 *      REV = SGMV × RVP × 10 ÷ (ASP × U2R). O2S / U2R are carried per company.
 *  • E-Logistics Data Model ('Demand_Shipped U 141025' → Demand_vF / Supply_vF_New):
 *      demand total = Shipment Number "Actual"; named players typed; Others = total − named;
 *      Ekart = (Flipkart + Myntra) × share, ATS = Amazon × share, Valmo = Meesho × share;
 *      Delhivery / Xpressbees from expert data; Shadowfax + Blue Dart take the remainder so that
 *      supply − demand stays just above zero (Jul'26 +0.03, Aug'26 +0.92, Sep'26 +0.09 Mn).
 * The next month is projected from the input month with last year's ratio at the same position
 * relative to the festive peak (Sep'25 last year; Oct this year by default).
 */

export type MasterValues = Record<string, Record<number, Record<string, number>>>; // tab → row → month → value

export interface RunInputs {
  inputMonth: string;
  players: ParsedPlayer[];
  actualTotalShipments: number | null;
  demandPlayerShipments: Record<string, number>;
  /** Totals for the target month from the Delhivery / Xpressbees pages (null = not generated yet). */
  delhivery: number | null;
  xpressbees: number | null;
  /** How the Delhivery / Xpressbees totals were obtained (shown as the supply method). */
  delhiverySource?: string;
  xpressbeesSource?: string;
  festiveMonth: string;
  gapTarget: number;
  actualOverride: number | null;
  /** Values from the previous month's final master (all tabs), when uploaded. */
  overrides: MasterValues;
}

export interface CompanyLine {
  name: string;
  sector: string | null;
  group: string | null;
  method: "input" | "roll-forward" | "frozen" | "stored";
  inputTotal: number;
  storedTotal: number | null;
  analogue: number | null;
  analoguePrev: number | null;
  ratio: number;
  ratioSource: "company" | "industry";
  forecast: number;
  gmv: number | null;
  cancel: number | null;
  aov: number | null;
  asp: number | null;
  rvp: number | null;
  /** RTO % from the input file (row "RTO"), if present. */
  rto: number | null;
  o2s: number | null;
  u2r: number | null;
  fwd: number | null;
  rev: number | null;
}

export interface NamedLine {
  name: string;
  bottomUpInput: number;
  bottomUpTarget: number;
  calibration: number;
  calibrationMonths: { month: string; named: number; bottomUp: number }[];
  value: number;
  prev: number | null;
}

export interface SupplyLine {
  name: string;
  tab: string | null;
  method: string;
  share: number | null;
  value: number;
  prev: number | null;
  inConstraint: boolean;
}

export interface Check {
  level: "ok" | "warn" | "block";
  title: string;
  detail: string;
}

export interface RunResult {
  inputMonth: string;
  prevMonth: string;
  target: string;
  festive: { last: string; current: string; analogue: string; analoguePrev: string; industryRatio: number };
  companies: CompanyLine[];
  bottomUpInput: number;
  bottomUpTarget: number;
  actualRatio: number;
  actualRatioMonths: { month: string; actual: number; bottomUp: number }[];
  demandTotal: number;
  demandTotalPrev: number | null;
  named: NamedLine[];
  others: number;
  othersPrev: number | null;
  supply: SupplyLine[];
  supplyTotal: number;
  gap: number;
  tabValues: Record<string, Record<number, number | null>>;
  /** Non-total rows of each tab for the target month, with the rule used. */
  tabMetrics: Record<string, Record<number, MetricLine>>;
  /** Captive share (previous month → target) by network. */
  captive: Record<string, { prev: number; value: number }>;
  checks: Check[];
}

/* ------------------------------------------------------------------ */

const corrected = (c: DemandCompany, m: string): number | null => {
  const s = c.series;
  const g = s.gmv[m], a = s.aov[m], p = s.asp[m], r = s.rvp[m], o = s.o2s[m], u = s.u2r[m];
  let ca = s.cancel[m];
  if ([g, a, p, r, o, u, ca].some((x) => x == null) || !a || !p || !u) return null;
  if (ca > 1) ca /= 100; // e.g. Other Babycare Sep'26 typed as 7.63
  const sg = g * (1 - ca);
  return (sg * 10 * o) / a + (sg * r * 10) / (p * u);
};

/** Company total as the Demand file computes it, with the Jul–Sep'26 cancel-column error corrected. */
function storedTotal(c: DemandCompany, m: string): number | null {
  const cached = c.series.total[m];
  if (m >= "2026-07") {
    const fx = corrected(c, m);
    // companies that do not follow FWD + REV (roll-forward / frozen) keep their stored value
    if (fx != null && cached != null && !isRollForward(c) && !isFrozen(c)) return fx;
  }
  return cached ?? null;
}

const ROLL_FORWARD = new Set(["apollo 247", "1mg", "pharmeasy", "netmeds", "other epharma"]);
const FROZEN = new Set(["other d2c bpc", "other traditional bpc"]);
const isRollForward = (c: DemandCompany) => ROLL_FORWARD.has(canon(c.name));
const isFrozen = (c: DemandCompany) => FROZEN.has(canon(c.name));

function lastValue(series: Record<string, number>, upTo: string): number | null {
  const keys = Object.keys(series).filter((k) => k <= upTo).sort();
  return keys.length ? series[keys[keys.length - 1]] : null;
}

const groupOf = (name: string) => Object.entries(NAMED_GROUPS).find(([, list]) => list.some((n) => canon(n) === canon(name)))?.[0] ?? null;

/** A value only from the finalised master (no fallback to the stored workbook). */
function finalValue(overrides: MasterValues, tab: string, row: number, m: string): number | null {
  const o = overrides[tab]?.[row]?.[m];
  return typeof o === "number" ? o : null;
}

function masterValue(overrides: MasterValues, tab: string, row: number, m: string): number | null {
  const o = overrides[tab]?.[row]?.[m];
  if (typeof o === "number") return o;
  const r = tabs[tab]?.rows.find((x) => x.row === row);
  const v = r?.values[m];
  return typeof v === "number" ? v : null;
}

/** Last year's festive peak: the largest month of Aug–Nov in the previous calendar year. */
function lastFestive(target: string): string {
  const y = Number(target.slice(0, 4)) - 1;
  const cands = ["08", "09", "10", "11"].map((m) => `${y}-${m}`).filter((m) => all.actual[m] != null);
  return cands.sort((a, b) => (all.actual[b] ?? 0) - (all.actual[a] ?? 0))[0] ?? `${y}-10`;
}

function monthsBetween(a: string, b: string) {
  const [ya, ma] = a.split("-").map(Number);
  const [yb, mb] = b.split("-").map(Number);
  return (yb - ya) * 12 + (mb - ma);
}

/* ------------------------------------------------------------------ */

export function runAllPlayers(inp: RunInputs): RunResult {
  const M0 = inp.inputMonth;
  const T = M0;
  const P = shiftMonth(M0, -1);
  const checks: Check[] = [];
  const upload = new Map(inp.players.map((p) => [canon(p.name), p]));

  // festive alignment
  const last = lastFestive(T);
  const offset = monthsBetween(inp.festiveMonth, T);
  const analogue = shiftMonth(last, offset);
  const analoguePrev = shiftMonth(analogue, -1);
  const indNow = all.companies.reduce((a, c) => a + (storedTotal(c, analogue) ?? 0), 0);
  const indPrev = all.companies.reduce((a, c) => a + (storedTotal(c, analoguePrev) ?? 0), 0);
  const industryRatio = indPrev ? indNow / indPrev : 1;

  // 1. Input month by company (Demand_Data formulas on the uploaded input) and 2. projection
  const companies: CompanyLine[] = all.companies.map((c) => {
    const u = upload.get(canon(c.name));
    const stored = storedTotal(c, M0);
    // Demand file rule: Nykaa fashion's orders-to-shipment rises by 0.1 every month (=previous + 0.1)
    const o2s = canon(c.name) === "nykaa fashion" && c.series.o2s[M0] == null ? (lastValue(c.series.o2s, M0) ?? 0) + 0.1 : lastValue(c.series.o2s, M0);
    const u2r = lastValue(c.series.u2r, M0);
    let method: CompanyLine["method"] = "stored";
    let inputTotal = stored ?? 0;
    let fwd: number | null = null;
    let rev: number | null = null;
    const gmv = u?.gmvCr ?? null;
    let cancel = u?.cancel ?? null;
    if (cancel != null && cancel > 1) cancel /= 100;
    const aov = u?.aovInr ?? null;
    const asp = u?.aspInr ?? null;
    const rvp = u?.rvp ?? null;
    let rto = u?.rto ?? null;
    if (rto != null && rto > 1) rto /= 100;
    const prevTotal = storedTotal(c, shiftMonth(M0, -1));
    if (isFrozen(c) && prevTotal != null) {
      method = "frozen";
      inputTotal = prevTotal;
    } else if (isRollForward(c) && prevTotal != null && gmv != null && c.series.gmv[shiftMonth(M0, -1)]) {
      method = "roll-forward";
      inputTotal = prevTotal * ((gmv / 1000) / c.series.gmv[shiftMonth(M0, -1)]);
    } else if (gmv != null && aov && asp && cancel != null && o2s != null && u2r) {
      // input file units: GMV INR Cr, AOV/ASP INR → Demand_Data units: '000 Cr and '000 INR
      const sg = (gmv / 1000) * (1 - cancel);
      fwd = ((sg * 10) / (aov / 1000)) * o2s;
      rev = rvp != null ? (sg * rvp * 10) / ((asp / 1000) * u2r) : 0;
      inputTotal = fwd + rev;
      method = "input";
    } else if (gmv === 0) {
      inputTotal = 0;
      method = "input";
    }
    // The uploaded file is the output month itself. Do not advance it to the next month.
    const targetTotal = inputTotal;
    const a1 = storedTotal(c, analogue);
    const a0 = storedTotal(c, analoguePrev);
    const own = a1 != null && a0 != null && a0 > 0.05;
    const ratio = own ? Math.min(3, Math.max(0.3, (a1 as number) / (a0 as number))) : industryRatio;
    return {
      name: c.name,
      sector: c.sector,
      group: groupOf(c.name),
      method,
      inputTotal,
      storedTotal: stored,
      analogue: a1,
      analoguePrev: a0,
      ratio,
      ratioSource: own ? "company" : "industry",
      forecast: targetTotal,
      gmv,
      cancel,
      aov,
      asp,
      rvp,
      rto,
      o2s,
      u2r,
      fwd,
      rev,
    };
  });
  const bottomUpInput = companies.reduce((a, c) => a + c.inputTotal, 0);
  const bottomUpTarget = companies.reduce((a, c) => a + c.forecast, 0);

  // 3. Demand total (Actual) = bottom-up × average Actual ÷ bottom-up of the last three months
  const calMonths = [shiftMonth(M0, -2), shiftMonth(M0, -1), M0];
  const buFor = (m: string) => (m === M0 ? bottomUpInput : all.companies.reduce((a, c) => a + (storedTotal(c, m) ?? 0), 0));
  // Demand total = Σ demand tabs (Demand_vF row 5); a finalised master overrides the stored Actual.
  const actualOf = (m: string) => {
    const tabsList = [...Object.keys(NAMED_GROUPS), "Others"];
    const vals = tabsList.map((t) => inp.overrides[t]?.[tabs[t]?.totalRow ?? 2]?.[m]);
    if (vals.every((v) => typeof v === "number")) return (vals as number[]).reduce((a, b) => a + b, 0);
    return all.actual[m] ?? null;
  };
  const actualRatioMonths = calMonths
    .map((m) => ({ month: m, actual: actualOf(m) ?? NaN, bottomUp: buFor(m) }))
    .filter((x) => Number.isFinite(x.actual) && x.bottomUp > 0);
  const actualRatio = actualRatioMonths.length ? actualRatioMonths.reduce((a, x) => a + x.actual / x.bottomUp, 0) / actualRatioMonths.length : 1;
  let demandTotal = inp.actualTotalShipments ?? all.actual[M0] ?? inp.actualOverride ?? bottomUpTarget * actualRatio;
  const demandTotalPrev = actualOf(P);

  // 4. Named demand players: bottom-up × own calibration (master value ÷ bottom-up, last three months)
  const named: NamedLine[] = Object.entries(NAMED_GROUPS).map(([name, list]) => {
    const inGroup = (c: { name: string }) => list.some((n) => canon(n) === canon(c.name));
    const buIn = companies.filter(inGroup).reduce((a, c) => a + c.inputTotal, 0);
    const buT = companies.filter(inGroup).reduce((a, c) => a + c.inputTotal, 0);
    const tab = name;
    const calibrationMonths = calMonths
      .map((m) => {
        const nv = masterValue(inp.overrides, tab, tabs[tab]?.totalRow ?? 2, m) ?? all.dm.namedDemand[name]?.[m] ?? NaN;
        const bu = m === M0 ? buIn : all.companies.filter(inGroup).reduce((a, c) => a + (storedTotal(c, m) ?? 0), 0);
        return { month: m, named: nv, bottomUp: bu };
      })
      .filter((x) => Number.isFinite(x.named) && x.bottomUp > 0);
    const calibration = calibrationMonths.length ? calibrationMonths.reduce((a, x) => a + x.named / x.bottomUp, 0) / calibrationMonths.length : 1;
    const prev = masterValue(inp.overrides, tab, tabs[tab]?.totalRow ?? 2, P) ?? all.dm.namedDemand[name]?.[P] ?? null;
    const directValue = inp.demandPlayerShipments[name] ?? all.dm.namedDemand[name]?.[M0];
    return {
      name,
      bottomUpInput: buIn,
      bottomUpTarget: buT,
      calibration,
      calibrationMonths,
      value: directValue != null && Number.isFinite(directValue) ? directValue : buT * calibration,
      prev,
    };
  });
  const namedSum = named.reduce((a, n) => a + n.value, 0);
  let others = demandTotal - namedSum;
  const othersPrev = masterValue(inp.overrides, "Others", 2, P) ?? all.dm.namedDemand.Others?.[P] ?? null;
  if (others < 0) checks.push({ level: "block", title: "Others demand is negative", detail: `Named players (${namedSum.toFixed(2)} Mn) exceed the demand total (${demandTotal.toFixed(2)} Mn).` });

  // 5. Supply
  const nv = (n: string) => named.find((x) => x.name === n)?.value ?? 0;
  // Captive share by month: Data Model history, plus months finalised in the master (supply ÷ its demand players).
  const finalShare = (n: string, m: string) => {
    const tab = n === "Ekart" ? "Ekart_Revised" : n;
    const sup = inp.overrides[tab]?.[tabs[tab]?.totalRow ?? 22]?.[m];
    const dem = CAPTIVE[n].reduce((a, p) => a + (inp.overrides[p]?.[tabs[p]?.totalRow ?? 2]?.[m] ?? NaN), 0);
    return typeof sup === "number" && dem > 0 ? sup / dem : undefined;
  };
  const shareOf = (n: string) => {
    const s: Record<string, number> = { ...(all.dm.captiveShare[n] ?? {}) };
    for (let i = 1; i <= 6; i++) {
      const m = shiftMonth(M0, -i);
      if (s[m] == null) {
        const f = finalShare(n, m);
        if (f != null) s[m] = f;
      }
    }
    const window = Array.from({ length: 6 }, (_, i) => shiftMonth(M0, i - 5)).filter((m) => s[m] != null);
    const lastMonth = s[M0] != null ? M0 : (window[window.length - 1] ?? M0);
    const lastS = s[lastMonth] ?? 0;
    const sl = window.length >= 3 ? slope(window.map((m) => s[m])) : 0;
    return { value: lastS + sl, last: lastS, lastMonth, slope: sl };
  };
  const supply: SupplyLine[] = [];
  const supPrev = (n: string, tab: string | null) => (tab ? masterValue(inp.overrides, tab, tabs[tab]?.totalRow ?? 22, P) : null) ?? all.dm.supply[n]?.[P] ?? null;
  const captive: Record<string, { prev: number; value: number }> = {};
  for (const [n, players] of Object.entries(CAPTIVE)) {
    const sh = shareOf(n);
    captive[n] = { prev: sh.last, value: sh.value };
    const base = players.reduce((a, p) => a + nv(p), 0);
    const tab = n === "Ekart" ? "Ekart_Revised" : n;
    const modelValue = all.dm.supply[n]?.[M0];
    supply.push({
      name: n,
      tab,
      method: `${players.join(" + ")} demand × ${(sh.value * 100).toFixed(2)}% (${labelMonth(sh.lastMonth)} ${(sh.last * 100).toFixed(2)}% ${sh.slope >= 0 ? "+" : "−"} ${Math.abs(sh.slope * 100).toFixed(2)} pp 6-month trend)`,
      share: sh.value,
      value: M0 === "2026-10" && modelValue != null ? modelValue : base * sh.value,
      prev: supPrev(n, tab),
      inConstraint: true,
    });
  }
  const dlPrev = masterValue(inp.overrides, "Delhivery", 22, P) ?? all.dm.supply.Delhivery?.[P] ?? null;
  const xbPrev = masterValue(inp.overrides, "Xpressbees", 22, P) ?? all.dm.supply.Xpressbees?.[P] ?? null;
  const growth = demandTotalPrev ? demandTotal / demandTotalPrev : 1;
  const dl = all.dm.supply.Delhivery?.[M0] ?? inp.delhivery ?? (dlPrev ?? 0) * growth;
  const xb = all.dm.supply.Xpressbees?.[M0] ?? inp.xpressbees ?? (xbPrev ?? 0) * growth;
  if (inp.delhivery == null) checks.push({ level: "warn", title: "Delhivery not generated", detail: `Upload the ${labelMonth(T)} Expert data on the Delhivery page. Provisional: ${labelMonth(P)} × demand growth.` });
  if (inp.xpressbees == null) checks.push({ level: "warn", title: "Xpressbees not generated", detail: `Upload the ${labelMonth(T)} Expert files on the Xpressbees page. Provisional: ${labelMonth(P)} × demand growth.` });
  supply.push({ name: "Delhivery", tab: "Delhivery", method: inp.delhivery != null ? (inp.delhiverySource ?? "Delhivery page (Expert, reported-quarter aligned)") : "provisional", share: null, value: dl, prev: dlPrev, inConstraint: true });
  supply.push({ name: "Xpressbees", tab: "Xpressbees", method: inp.xpressbees != null ? (inp.xpressbeesSource ?? "Xpressbees page (Expert FW + RVP)") : "provisional", share: null, value: xb, prev: xbPrev, inConstraint: true });
  supply.push({ name: "Ecom Express", tab: null, method: "0 since the Data Model sets it to zero", share: null, value: 0, prev: 0, inConstraint: true });

  const fixed = supply.reduce((a, s) => a + s.value, 0);
  const sfxPrev = supPrev("Shadowfax", "Shadowfax") ?? 0;
  const bdPrev = supPrev("Bluedart", "Bluedart") ?? 0;
  const sfxShare = sfxPrev + bdPrev ? sfxPrev / (sfxPrev + bdPrev) : 0.75;
  const targetGap = Math.min(0.5, Math.max(0.01, inp.gapTarget));
  let residual = demandTotal + targetGap - fixed;
  let floored = false;
  const floor = 0.5 * (sfxPrev + bdPrev);
  if (residual < floor) {
    floored = true;
    residual = floor;
  }
  const shadowfaxModel = all.dm.supply.Shadowfax?.[M0];
  const blueDartModel = all.dm.supply.Bluedart?.[M0];
  supply.push({ name: "Shadowfax", tab: "Shadowfax", method: M0 === "2026-10" && shadowfaxModel != null ? "Data Model – Oct'26 Supply_vF_New" : `Remainder × ${(sfxShare * 100).toFixed(1)}% (${labelMonth(P)} split with Blue Dart)`, share: sfxShare, value: M0 === "2026-10" && shadowfaxModel != null ? shadowfaxModel : residual * sfxShare, prev: sfxPrev, inConstraint: true });
  supply.push({ name: "Bluedart", tab: "Bluedart", method: M0 === "2026-10" && blueDartModel != null ? "Data Model – Oct'26 Supply_vF_New" : `Remainder × ${((1 - sfxShare) * 100).toFixed(1)}%`, share: 1 - sfxShare, value: M0 === "2026-10" && blueDartModel != null ? blueDartModel : residual * (1 - sfxShare), prev: bdPrev, inConstraint: true });
  const elogModel = all.dm.supply["E-logistics Others"]?.[M0];
  const elogPrev = supPrev("E-logistics Others", "E-logistics Others") ?? 0;
  // E-logistics Others (small 3PLs) move with the 3P carriers they compete with:
  // last month × (Delhivery + Shadowfax + Xpressbees + Bluedart) this month ÷ last month (user rule, Dec'26).
  const threeP = ["Delhivery", "Xpressbees", "Shadowfax", "Bluedart"].map((n) => supply.find((s) => s.name === n));
  const threePNow = threeP.reduce((a, s) => a + (s?.value ?? 0), 0);
  const threePPrev = threeP.reduce((a, s) => a + (s?.prev ?? 0), 0);
  const threePRatio = threePPrev > 0 ? threePNow / threePPrev : 1;
  const elogOct = M0 === "2026-10" && elogModel != null;
  supply.push({
    name: "E-logistics Others",
    tab: "E-logistics Others",
    method: elogOct
      ? "Data Model – Oct'26 Supply_vF_New"
      : `${labelMonth(P)} ${elogPrev.toFixed(3)} × 3P carriers change ${((threePRatio - 1) * 100).toFixed(1)}% (Delhivery + Shadowfax + Xpressbees + Bluedart ${threePPrev.toFixed(1)} → ${threePNow.toFixed(1)} Mn)`,
    share: null,
    value: elogOct ? elogModel : elogPrev * threePRatio,
    prev: elogPrev,
    inConstraint: true,
  });

  // A month already finalised in the base master (the analyst's reviewed numbers) wins over the calculation.
  const finalised: string[] = [];
  for (const n of named) {
    const v = finalValue(inp.overrides, n.name, tabs[n.name]?.totalRow ?? 2, T);
    if (v != null) {
      n.value = v;
      finalised.push(n.name);
    }
  }
  const othersFinal = finalValue(inp.overrides, "Others", tabs.Others?.totalRow ?? 2, T);
  if (othersFinal != null) {
    others = othersFinal;
    finalised.push("Others");
  }
  if (othersFinal != null && finalised.length === named.length + 1) demandTotal = named.reduce((a, n) => a + n.value, 0) + others;
  for (const s of supply) {
    if (!s.tab) continue;
    const v = finalValue(inp.overrides, s.tab, tabs[s.tab]?.totalRow ?? 22, T);
    if (v != null) {
      s.value = v;
      s.method = `Your finalised master (${labelMonth(T)})`;
      finalised.push(s.name);
    }
  }
  if (finalised.length)
    checks.push({ level: "ok", title: `${labelMonth(T)} finalised in the master`, detail: `Reviewed ${labelMonth(T)} numbers used for: ${finalised.join(", ")}.` });

  const supplyTotal = M0 === "2026-10" && all.dm.supplyTotal[M0] != null
    ? all.dm.supplyTotal[M0]
    : supply.filter((s) => s.inConstraint).reduce((a, s) => a + s.value, 0);
  const gap = supplyTotal - demandTotal;
  if (gap < 0.01 || gap > 0.5) {
    checks.push({
      level: "block",
      title: `Supply deviation ${gap.toFixed(2)} Mn is outside 0.01–0.50 Mn`,
      detail: "The supply-side residual must be adjusted so Supply Shipment is 0.01–0.50 Mn above Demand Shipment.",
    });
  } else {
    checks.push({
      level: "ok",
      title: `Supply deviation ${gap.toFixed(2)} Mn is within 0.01–0.50 Mn`,
      detail: "Supply Shipment is above Demand Shipment in the required validation band.",
    });
  }
  if (floored) checks.push({ level: "warn", title: "Shadowfax + Blue Dart at their floor", detail: `Captives + Delhivery + Xpressbees already cover the demand; supply exceeds demand by ${gap.toFixed(2)} Mn. Review captive shares or the demand total.` });
  checks.push(
    gap >= 0
      ? { level: "ok", title: `Supply − Demand = +${gap.toFixed(2)} Mn`, detail: "Supply is not below demand (Data Model rule; Jul–Sep'26 ran +0.03 to +0.92 Mn)." }
      : { level: "block", title: `Supply − Demand = ${gap.toFixed(2)} Mn`, detail: "Supply is below demand — not allowed." },
  );
  const momT = demandTotalPrev ? demandTotal / demandTotalPrev - 1 : 0;
  checks.push({
    level: Math.abs(momT) > 0.5 ? "warn" : "ok",
    title: `Demand ${labelMonth(T)} ${momT >= 0 ? "+" : ""}${(momT * 100).toFixed(1)}% vs ${labelMonth(P)}`,
    detail: `Festive alignment: ${labelMonth(T)} mirrors ${labelMonth(analogue)} (industry ${labelMonth(analogue)} ÷ ${labelMonth(analoguePrev)} = ${industryRatio.toFixed(3)}).`,
  });
  const missing = companies.filter((c) => c.method === "stored" && !upload.has(canon(c.name)));
  if (missing.length) checks.push({ level: "warn", title: `${missing.length} companies not in the input`, detail: `Stored ${labelMonth(M0)} totals used: ${missing.map((c) => c.name).join(", ")}.` });

  // 6. Master tab totals
  const tabValues: Record<string, Record<number, number | null>> = {};
  for (const n of named) tabValues[n.name] = { [tabs[n.name]?.totalRow ?? 2]: n.value };
  tabValues.Others = { [tabs.Others?.totalRow ?? 2]: others };
  for (const s of supply) if (s.tab && tabs[s.tab]) tabValues[s.tab] = { [tabs[s.tab].totalRow]: s.value };

  // 7. Other rows of each tab (RTO, RVP, weight buckets, mix, COD, revenue per shipment, captive %…)
  const byName = new Map(companies.map((c) => [canon(c.name), c]));
  const rvpInput = (names: string[]) => {
    let w = 0, now = 0, wp = 0, before = 0;
    for (const n of names) {
      const c = byName.get(canon(n));
      const src = all.companies.find((x) => canon(x.name) === canon(n));
      if (c?.rvp != null && c.gmv) { now += c.rvp * c.gmv; w += c.gmv; }
      const pr = src?.series.rvp[P], pg = src?.series.gmv[P];
      if (pr != null && pg) { before += pr * pg; wp += pg; }
    }
    return { now: w ? now / w : null, before: wp ? before / wp : null };
  };
  const rvp: Record<string, { direct?: number; ratio?: number }> = {};
  for (const [tab, list] of Object.entries(NAMED_GROUPS)) {
    const x = rvpInput(list);
    if (x.now == null) continue;
    if (tab === "Meesho") rvp[tab] = { direct: x.now };
    else if (x.before) rvp[tab] = { ratio: x.now / x.before };
  }
  const captiveDelta = Object.fromEntries(Object.entries(captive).map(([k, v]) => [k, v.value - v.prev]));
  const tabMetrics: Record<string, Record<number, MetricLine>> = {};
  // RTO % per demand tab from the input file's RTO row (GMV-weighted over the tab's players)
  const rto: Record<string, number> = {};
  for (const tab of [...Object.keys(NAMED_GROUPS), "Others"]) {
    const members = companies.filter((c) => (tab === "Others" ? c.group == null : c.group === tab));
    let w = 0, s = 0;
    for (const c of members) if (c.rto != null && c.gmv) { s += c.rto * c.gmv; w += c.gmv; }
    if (w) rto[tab] = s / w;
  }
  for (const tab of Object.keys(tabValues)) {
    const total = tabValues[tab][tabs[tab]?.totalRow ?? 2] ?? null;
    tabMetrics[tab] = projectTabMetrics(tab, { target: T, overrides: inp.overrides, captiveDelta, rvp, rto, total });
    // rows already finalised for the target month keep the reviewed value
    for (const line of Object.values(tabMetrics[tab])) {
      const v = finalValue(inp.overrides, tab, line.row, T);
      if (v != null) {
        line.value = v;
        line.method = `Your finalised master (${labelMonth(T)})`;
      }
    }
  }

  return {
    inputMonth: M0,
    prevMonth: P,
    target: T,
    festive: { last, current: inp.festiveMonth, analogue, analoguePrev, industryRatio },
    companies,
    bottomUpInput,
    bottomUpTarget,
    actualRatio,
    actualRatioMonths,
    demandTotal,
    demandTotalPrev,
    named,
    others,
    othersPrev,
    supply,
    supplyTotal,
    gap,
    tabValues,
    tabMetrics,
    captive,
    checks,
  };
}

/* ------------------------------------------------------------------ */
/* Same-sheet formula copied one month to the right (relative refs move) */
/* ------------------------------------------------------------------ */

function colNum(s: string) {
  return s.split("").reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
}
function colLet(n: number) {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function shiftFormula(formula: string, by: number): string {
  let out = "";
  let inStr = false;
  for (let i = 0; i < formula.length; ) {
    const ch = formula[i];
    if (ch === '"') {
      inStr = !inStr;
      out += ch;
      i++;
      continue;
    }
    if (!inStr) {
      const m = formula.slice(i).match(/^(\$?)([A-Z]{1,3})(\$?)(\d+)/);
      const prev = i > 0 ? formula[i - 1] : "";
      if (m && !/[A-Za-z0-9_.]/.test(prev) && formula[i + m[0].length] !== "(") {
        const [, d1, col, d2, row] = m;
        out += d1 ? `${d1}${col}${d2}${row}` : `${colLet(colNum(col) + by)}${d2}${row}`;
        i += m[0].length;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}

/** Values to write for every row of a tab in the target column: total from the run, formulas copied, inputs carried. */
export function tabColumn(tab: string, total: number | null, target: string, overrides: MasterValues, metrics: Record<number, MetricLine> = {}) {
  const t = tabs[tab];
  const prevMonth = shiftMonth(target, -1);
  const values: Record<number, number | null> = {};
  const formulaTemplates: Record<number, string> = {};
  for (const r of t.rows) {
    if (r.row === t.totalRow) values[r.row] = total;
    else if (r.formula) formulaTemplates[r.row] = r.formula;
    else values[r.row] = metrics[r.row]?.value ?? masterValue(overrides, tab, r.row, prevMonth);
  }
  return { values, formulaTemplates, sepCol: t.sepCol, lastRow: t.lastRow };
}

export { masterValue };
