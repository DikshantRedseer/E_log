import raw from "@/data/sxd_v2.json";

/**
 * Supply x Demand 2x2 (v2): which carrier ships each platform's parcels.
 *  • Demand rows  : Meesho, Ajio, Nykaa Group, Flipkart, Shopsy, Myntra, Amazon, Others - ecom, D2C (Mn shipments).
 *  • Supply cols  : Delhivery, XpressBees (Expert, Marketplace + B2C only), Shadowfax, BlueDart (flexible),
 *                   Valmo -> Meesho, Ekart -> Flipkart/Shopsy/Myntra, ATS -> Amazon (captive, benchmark totals), Others 3PL (residual).
 *  • Shadowfax / BlueDart are fitted into the room left in each row (Oct'26 pattern as the seed) and kept inside
 *    public-filing bands; Delhivery 'Others - ecom, D2C' is the last lever when supply exceeds demand.
 */

export const ROWS = ["Meesho", "Ajio", "Nykaa Group", "Flipkart", "Shopsy", "Myntra", "Amazon", "Others - ecom, D2C"] as const;
export type CarrierKey = "del" | "xb" | "sfx" | "bd" | "valmo" | "ekart" | "ats" | "oth";
export const CARRIERS: { key: CarrierKey; label: string; kind: "Expert" | "Flexible" | "Captive" | "Residual"; color: string }[] = [
  { key: "del", label: "Delhivery", kind: "Expert", color: "#c2410c" },
  { key: "xb", label: "XpressBees", kind: "Expert", color: "#f59e0b" },
  { key: "sfx", label: "Shadowfax", kind: "Flexible", color: "#0f766e" },
  { key: "bd", label: "BlueDart", kind: "Flexible", color: "#2563eb" },
  { key: "valmo", label: "Valmo (Meesho)", kind: "Captive", color: "#9d174d" },
  { key: "ekart", label: "Ekart (Flipkart)", kind: "Captive", color: "#6d28d9" },
  { key: "ats", label: "ATS (Amazon)", kind: "Captive", color: "#334155" },
  { key: "oth", label: "Other carriers", kind: "Residual", color: "#a8a29e" },
];
const [MI, , , FK, SH, MY, AM, OT] = [0, 1, 2, 3, 4, 5, 6, 7];

export interface Matrix {
  month: string;
  source: "Data model v2" | "Built in portal";
  demand: number[];
  amt: Record<CarrierKey, number[]>;
  lever: number;
  notes: string[];
}

export interface SxdCheck {
  level: "ok" | "warn" | "block";
  group: "Checker" | "Captive vs benchmark" | "Sense check (public filings)";
  title: string;
  detail: string;
}

interface Stored {
  rows: string[];
  months: Record<string, { demand: number[]; amt: Record<CarrierKey, number[]>; lever: number; flags: string[]; delhiverySource: string; xbSource: string }>;
}
const stored = raw as unknown as Stored;

export const STORED_MONTHS = Object.keys(stored.months).sort();

export function storedMatrix(month: string): Matrix | null {
  const m = stored.months[month];
  if (!m) return null;
  const notes = [`Delhivery: ${m.delhiverySource}`, `XpressBees: ${m.xbSource}`];
  if (m.lever > 1e-6) notes.push(`Delhivery 'Others - ecom, D2C' trimmed by ${m.lever.toFixed(2)} Mn because supply exceeds demand.`);
  return { month, source: "Data model v2", demand: m.demand, amt: m.amt, lever: m.lever, notes };
}

/* ------------------------------------------------------------------ build a new month */

export interface BuildInputs {
  month: string;
  /** Demand in Mn for the 7 named rows (Meesho … Amazon) and the total. */
  named: number[];
  demandTotal: number;
  supply: { sfx: number; bd: number; valmo: number; ekart: number; ats: number };
  /** Expert, Mn: named-client shipments (7 rows) and Marketplace + B2C total. */
  delNamed: number[];
  delEcom: number;
  xbNamed: number[];
  xbEcom: number;
}

const SEED_SFX = [0.2092, 0.02, 0.0196, 0.06, 0.01, 0.0217, 0.0275, 0.0961];
const SEED_BD = [0, 0.0212, 0.0376, 0.0434, 0.01, 0.0556, 0.0698, 0.0795];
const SEED_EK: Record<number, number> = { [FK]: 0.843, [SH]: 0.86, [MY]: 0.7912 };
const DEL_OTHERS_CAP = 0.6507; // Delhivery share of 'Others - ecom, D2C' (Oct'26 analyst setting)
const SFX_MEESHO_BAND = [0.45, 0.65]; // Shadowfax RHP: Meesho ~48-49% of revenue

export function buildMatrix(inp: BuildInputs): Matrix {
  const n = 8;
  const D = [...inp.named, inp.demandTotal - inp.named.reduce((a, b) => a + b, 0)];
  const notes: string[] = [];
  const del = [...inp.delNamed, 0];
  const xb = [...inp.xbNamed, 0];
  xb[OT] = Math.max(inp.xbEcom - inp.xbNamed.reduce((a, b) => a + b, 0), 0);
  const delRem = inp.delEcom - inp.delNamed.reduce((a, b) => a + b, 0);
  del[OT] = Math.max(0, Math.min(DEL_OTHERS_CAP * D[OT], delRem));
  if (delRem > DEL_OTHERS_CAP * D[OT]) notes.push(`Delhivery 'Others - ecom, D2C' capped at ${(DEL_OTHERS_CAP * 100).toFixed(1)}% of the row (Expert remainder ${delRem.toFixed(2)} Mn).`);

  const zero = () => new Array(n).fill(0) as number[];
  const valmo = zero(); valmo[MI] = inp.supply.valmo;
  const ats = zero(); ats[AM] = inp.supply.ats;
  const ekart = zero();
  const wsum = Object.entries(SEED_EK).reduce((a, [i, s]) => a + s * D[+i], 0);
  for (const [i, s] of Object.entries(SEED_EK)) ekart[+i] = (inp.supply.ekart * s * D[+i]) / wsum;

  const fixed = (i: number) => del[i] + xb[i] + valmo[i] + ats[i] + ekart[i];
  const head = Array.from({ length: n }, (_, i) => D[i] - fixed(i));
  const over = head.map((h, i) => (h < -1e-9 ? ROWS[i] : null)).filter(Boolean);
  if (over.length) notes.push(`Expert + captive volume alone exceeds demand for ${over.join(", ")} - review the demand or captive totals.`);
  let lever = 0;
  const short = inp.supply.sfx + inp.supply.bd - head.reduce((a, h) => a + Math.max(h, 0), 0);
  if (short > 0) {
    lever = Math.min(short + 1e-6, del[OT]);
    del[OT] -= lever;
    head[OT] += lever;
    notes.push(`Delhivery 'Others - ecom, D2C' trimmed by ${lever.toFixed(2)} Mn because supply exceeds demand.`);
  }

  // iterative proportional fit of Shadowfax / BlueDart into row headroom
  const sfx = SEED_SFX.map((s, i) => s * D[i]);
  const bd = SEED_BD.map((s, i) => s * D[i]);
  const fit = (v: number[], t: number) => {
    const s = v.reduce((a, b) => a + b, 0);
    for (let i = 0; i < n; i++) v[i] = s ? (v[i] * t) / s : 0;
  };
  for (let it = 0; it < 20000; it++) {
    fit(sfx, inp.supply.sfx);
    fit(bd, inp.supply.bd);
    let worst = 0;
    for (let i = 0; i < n; i++) {
      const s = sfx[i] + bd[i];
      const h = Math.max(head[i], 0);
      if (s > h + 1e-10) {
        const f = h / s;
        sfx[i] *= f; bd[i] *= f; worst = Math.max(worst, s - h);
      }
    }
    const colErr = Math.max(Math.abs(sfx.reduce((a, b) => a + b, 0) - inp.supply.sfx), Math.abs(bd.reduce((a, b) => a + b, 0) - inp.supply.bd));
    if (worst < 1e-8 && colErr < 1e-8) break;
  }
  // public-filing band for Meesho's share of Shadowfax volume
  const room = (i: number) => Math.max(head[i], 0) - sfx[i] - bd[i];
  const others = Array.from({ length: n }, (_, i) => i).filter((i) => i !== MI && SEED_SFX[i] > 0);
  const [lo, hi] = SFX_MEESHO_BAND;
  if (sfx[MI] > hi * inp.supply.sfx) {
    let excess = sfx[MI] - hi * inp.supply.sfx;
    sfx[MI] -= excess;
    for (let k = 0; k < 50 && excess > 1e-9; k++) {
      const cap = others.filter((i) => room(i) > 1e-9);
      if (!cap.length) break;
      const w = cap.reduce((a, i) => a + SEED_SFX[i] * D[i], 0);
      let moved = 0;
      for (const i of cap) {
        const add = Math.min(room(i), (excess * SEED_SFX[i] * D[i]) / w);
        sfx[i] += add; moved += add;
      }
      excess -= moved;
    }
    if (excess > 1e-6) sfx[MI] += excess;
  } else if (sfx[MI] < lo * inp.supply.sfx) {
    const need = Math.min(lo * inp.supply.sfx - sfx[MI], room(MI));
    if (need > 1e-9) {
      const w = others.reduce((a, i) => a + sfx[i], 0);
      for (const i of others) sfx[i] -= (need * sfx[i]) / w;
      sfx[MI] += need;
    }
  }
  const oth = Array.from({ length: n }, (_, i) => D[i] - del[i] - xb[i] - sfx[i] - bd[i] - valmo[i] - ekart[i] - ats[i]);
  return { month: inp.month, source: "Built in portal", demand: D, amt: { del, xb, sfx, bd, valmo, ekart, ats, oth }, lever, notes };
}

/* ------------------------------------------------------------------ checks */

const sum = (v: number[]) => v.reduce((a, b) => a + b, 0);
const pct = (x: number) => `${(x * 100).toFixed(1)}%`;

export function checkMatrix(m: Matrix, supplyTotals?: Partial<Record<CarrierKey, number>>): SxdCheck[] {
  const out: SxdCheck[] = [];
  const keys = CARRIERS.map((c) => c.key);
  const rowErr = Math.max(...m.demand.map((d, i) => Math.abs(d - sum(keys.map((k) => m.amt[k][i])))));
  out.push({
    level: rowErr < 1e-3 ? "ok" : "block",
    group: "Checker",
    title: rowErr < 1e-3 ? "Every platform row adds up to its demand (checker 0)" : `Row checker off by ${rowErr.toFixed(3)} Mn`,
    detail: "Sum of all carriers for a platform = that platform's shipments.",
  });
  const totalErr = Math.abs(sum(m.demand) - sum(keys.map((k) => sum(m.amt[k]))));
  out.push({ level: totalErr < 1e-3 ? "ok" : "block", group: "Checker", title: totalErr < 1e-3 ? "Total supply = total demand (checker 0)" : `Total checker off by ${totalErr.toFixed(3)} Mn`, detail: "All carriers together ship exactly the market's shipments." });
  if (supplyTotals) {
    const bad = Object.entries(supplyTotals).filter(([k, t]) => t != null && Math.abs(sum(m.amt[k as CarrierKey]) - (t as number)) > 1e-3);
    out.push({ level: bad.length ? "block" : "ok", group: "Checker", title: bad.length ? `Carrier totals differ: ${bad.map(([k]) => k).join(", ")}` : "Every carrier column equals its supply total", detail: "Shadowfax, BlueDart, Valmo, Ekart and ATS columns tie to the monthly supply numbers." });
  }
  const neg = keys.flatMap((k) => m.amt[k].map((v, i) => (v < -1e-4 ? `${CARRIERS.find((c) => c.key === k)?.label} / ${ROWS[i]}` : null))).filter(Boolean);
  out.push({ level: neg.length ? "block" : "ok", group: "Checker", title: neg.length ? `Negative cells: ${neg.join(", ")}` : "No negative cells, no share above 100%", detail: "A carrier cannot ship less than zero of a platform's parcels." });

  // captive vs benchmark (captive totals are tied to the platform)
  const D = m.demand;
  const valmoShare = m.amt.valmo[MI] / D[MI];
  const atsShare = m.amt.ats[AM] / D[AM];
  const ekShare = (m.amt.ekart[FK] + m.amt.ekart[MY]) / (D[FK] + D[MY]);
  const ekAll = sum(m.amt.ekart) / (D[FK] + D[MY]);
  out.push({ level: "ok", group: "Captive vs benchmark", title: `Valmo carries ${pct(valmoShare)} of Meesho`, detail: "Valmo volume is assigned only to Meesho, so this equals the benchmark (Valmo / Meesho shipments)." });
  out.push({ level: "ok", group: "Captive vs benchmark", title: `ATS carries ${pct(atsShare)} of Amazon`, detail: "ATS volume is assigned only to Amazon (benchmark ATS / Amazon)." });
  out.push({ level: "ok", group: "Captive vs benchmark", title: `Ekart carries ${pct(ekShare)} of Flipkart + Myntra (${pct(ekAll)} incl. Shopsy)`, detail: "Ekart volume is spread over Flipkart, Shopsy and Myntra; the benchmark ratio is Ekart / (Flipkart + Myntra)." });

  // sense checks vs public filings
  const sfxT = sum(m.amt.sfx);
  const band = (title: string, v: number, lo: number, hi: number, ref: string, why?: string) =>
    out.push({ level: v >= lo - 1e-6 && v <= hi + 1e-6 ? "ok" : "warn", group: "Sense check (public filings)", title: `${title}: ${pct(v)} (band ${pct(lo)}-${pct(hi)})`, detail: v >= lo - 1e-6 && v <= hi + 1e-6 ? ref : `${ref}${why ? ` - ${why}` : ""}` });
  const meeshoFull = D[MI] - m.amt.del[MI] - m.amt.xb[MI] - m.amt.valmo[MI];
  band("Meesho share of Shadowfax volume", m.amt.sfx[MI] / sfxT, 0.45, 0.65, "Shadowfax RHP: Meesho ~48-49% of revenue (FY25, H1 FY26).",
    `the Meesho row has only ${meeshoFull.toFixed(1)} Mn left after Valmo (${pct(valmoShare)}), Delhivery and XpressBees.`);
  band("Meesho + Flipkart share of Shadowfax", (m.amt.sfx[MI] + m.amt.sfx[FK]) / sfxT, 0.65, 0.9, "Shadowfax RHP: Meesho + Flipkart ~74.5% of FY25 revenue.");
  band("Valmo share of Meesho", valmoShare, 0.45, 0.7, "Meesho RHP: Valmo 48.1% of shipped orders FY25, 64.5% H1 FY26.");
  band("Ekart share of Flipkart + Myntra", ekShare, 0.8, 0.9, "Benchmark captive share (Data Model row 254).");
  band("ATS share of Amazon", atsShare, 0.85, 0.95, "Benchmark captive share (Data Model row 255).");
  const maxOth = Math.max(...m.amt.oth.map((v, i) => v / D[i]));
  const who = ROWS[m.amt.oth.map((v, i) => v / D[i]).indexOf(maxOth)];
  band("Largest 'other carriers' share in a row", maxOth, 0, 0.3, `No platform should leave more than 30% to unnamed carriers (highest: ${who}).`, "these carriers (e.g. Ekart external, Amazon Shipping) are not modelled.");
  return out;
}

/** Carrier share of a platform (0-1). */
export const shareOf = (m: Matrix, k: CarrierKey, i: number) => (m.demand[i] ? m.amt[k][i] / m.demand[i] : 0);
