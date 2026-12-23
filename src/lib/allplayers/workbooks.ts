import { canon, labelMonth, shiftMonth } from "@/lib/logistics/model";
import type { ParsedPlayer } from "@/lib/logistics/engine";
import type { RunResult } from "./engine";

/** What the Excel step needs to add the month to the Demand file, the Data Model and the master. */
export interface WorkbookSpec {
  month: string;
  label: string;
  prevLabel: string;
  inputSheet: string;
  flipkart: Record<string, number | null>;
  amazon: Record<string, number | null>;
  actual: number;
  named: Record<string, number>;
  supply: Record<string, number>;
  captive: Record<string, number>;
  elogOthers: number;
  /** Supply x Demand matrix for the month (rows = platforms, Mn) when the Delhivery / Xpressbees raw files are in; else null. */
  sxd?: { demand: number[]; amt: Record<string, number[]> } | null;
}

/** Demand_Data units: GMV '000 Cr, AOV / ASP '000 INR, cancel and RVP as fractions. */
function demandRow(players: ParsedPlayer[], name: string) {
  const p = players.find((x) => canon(x.name) === canon(name));
  const cancel = p?.cancel != null && p.cancel > 1 ? p.cancel / 100 : (p?.cancel ?? null);
  return {
    gmv: p?.gmvCr != null ? p.gmvCr / 1000 : null,
    aov: p?.aovInr != null ? p.aovInr / 1000 : null,
    asp: p?.aspInr != null ? p.aspInr / 1000 : null,
    cancel,
    rvp: p?.rvp ?? null,
  };
}

export function workbookSpec(run: RunResult, players: ParsedPlayer[], inputSheet: string): WorkbookSpec {
  const sup = (n: string) => run.supply.find((s) => s.name === n)?.value ?? 0;
  return {
    month: run.target,
    label: labelMonth(run.target),
    prevLabel: labelMonth(shiftMonth(run.target, -1)),
    inputSheet,
    flipkart: demandRow(players, "Flipkart ex Grocery"),
    amazon: demandRow(players, "Amazon ex grocery"),
    actual: run.demandTotal,
    named: Object.fromEntries(run.named.map((n) => [n.name, n.value])),
    supply: { Delhivery: sup("Delhivery"), Shadowfax: sup("Shadowfax"), Xpressbees: sup("Xpressbees"), Bluedart: sup("Bluedart") },
    captive: Object.fromEntries(Object.entries(run.captive).map(([k, v]) => [k, v.value])),
    elogOthers: sup("E-logistics Others"),
  };
}
