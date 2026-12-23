import { CARRIERS, type CarrierKey, type Matrix } from "./engine";

/** Platform rows that have their own delivery fleet, and which fleet it is. */
export const CAPTIVE_LINKS: { row: number; fleet: CarrierKey; platform: string; fleetName: string }[] = [
  { row: 0, fleet: "valmo", platform: "Meesho", fleetName: "Valmo" },
  { row: 3, fleet: "ekart", platform: "Flipkart", fleetName: "Ekart" },
  { row: 4, fleet: "ekart", platform: "Shopsy", fleetName: "Ekart" },
  { row: 5, fleet: "ekart", platform: "Myntra", fleetName: "Ekart" },
  { row: 6, fleet: "ats", platform: "Amazon", fleetName: "ATS" },
];

export const OWN_FLEETS: CarrierKey[] = ["valmo", "ekart", "ats"];
export const OUTSIDE: CarrierKey[] = CARRIERS.map((c) => c.key).filter((k) => !OWN_FLEETS.includes(k));

/** Current own-fleet share of each linked platform row (0-1), keyed by row. */
export function currentCaptiveShares(m: Matrix): Record<number, number> {
  return Object.fromEntries(CAPTIVE_LINKS.map((l) => [l.row, m.demand[l.row] > 0 ? m.amt[l.fleet][l.row] / m.demand[l.row] : 0]));
}

export interface ScenarioResult {
  after: Matrix;
  /** parcels per month moved into own fleets (negative = released to outside couriers), per linked row */
  moved: Record<number, number>;
}

/**
 * Sets each platform's own-fleet share to the target and moves the difference to / from the outside
 * carriers of that platform in proportion to their current share of it (user rule 2026-12-01).
 * Platform demand is unchanged, so every row still adds to 100% (checker stays 0).
 */
export function applyCaptiveScenario(m: Matrix, targets: Record<number, number>): ScenarioResult {
  const amt = Object.fromEntries(CARRIERS.map((c) => [c.key, [...m.amt[c.key]]])) as Record<CarrierKey, number[]>;
  const moved: Record<number, number> = {};
  for (const l of CAPTIVE_LINKS) {
    const i = l.row;
    const D = m.demand[i];
    const t = targets[i];
    if (!(D > 0) || t == null) continue;
    const outside0 = OUTSIDE.reduce((a, k) => a + m.amt[k][i], 0);
    // can't hand back more than exists, nor take more than the outside carriers hold
    const c1 = Math.min(Math.max(t * D, 0), m.amt[l.fleet][i] + outside0);
    const delta = c1 - m.amt[l.fleet][i];
    if (Math.abs(delta) < 1e-9) { moved[i] = 0; continue; }
    if (outside0 <= 1e-9) {
      // no outside carrier on this row yet: released parcels go to "Other carriers"
      if (delta < 0) amt.oth[i] += -delta;
      else continue;
    } else {
      for (const k of OUTSIDE) amt[k][i] = m.amt[k][i] * (1 - delta / outside0);
    }
    amt[l.fleet][i] = c1;
    moved[i] = delta;
  }
  return { after: { ...m, amt, source: m.source, notes: [] }, moved };
}
