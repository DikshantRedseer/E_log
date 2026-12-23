import { useMemo } from "react";
import builtInFinal from "@/data/master_final.json";
import { all } from "@/lib/allplayers/data";
import { runAllPlayers, type MasterValues, type RunResult } from "@/lib/allplayers/engine";
import { useMonthlyRun } from "@/lib/allplayers/store";
import { useDelhivery, useDelhiveryResults } from "@/lib/delhivery/store";
import { canon } from "@/lib/logistics/model";
import { useFinalMaster } from "@/lib/players/finalMaster";
import { useXbResults, useXpressbees } from "@/lib/xpressbees/store";
import { nonEcomKind } from "./classify";
import type { BuildInputs } from "./engine";

/** Exactly the Main Output run: same base master (your final master, else the built-in one), and Delhivery /
 *  Xpressbees from the finalised master tabs when they hold the month, so the matrix ties to the Data Model. */
export function useAllPlayersRun(): RunResult | null {
  const input = useMonthlyRun((s) => s.input);
  const assumptions = useMonthlyRun((s) => s.assumptions);
  const monthOverride = useMonthlyRun((s) => s.monthOverride);
  const finalMaster = useFinalMaster((s) => s.info);
  const dlAll = useDelhiveryResults();
  const xbAll = useXbResults();
  const inputMonth = monthOverride ?? input?.detectedMonth ?? null;
  const dl = inputMonth ? dlAll[inputMonth] : undefined;
  const xb = inputMonth ? xbAll[inputMonth] : undefined;
  const baseSheets = (finalMaster?.sheets ?? (builtInFinal as { sheets: Record<string, { values: MasterValues[string] }> }).sheets) as Record<string, { values: MasterValues[string] }>;
  const overrides: MasterValues = useMemo(() => Object.fromEntries(Object.entries(baseSheets).map(([k, v]) => [k, v.values])), [baseSheets]);
  const finalDl = inputMonth ? (baseSheets.Delhivery?.values[22]?.[inputMonth] ?? null) : null;
  const finalXb = inputMonth ? (baseSheets.Xpressbees?.values[22]?.[inputMonth] ?? null) : null;
  return useMemo(() => {
    if (!input || !inputMonth) return null;
    try {
      return runAllPlayers({
        inputMonth,
        players: input.players,
        actualTotalShipments: input.actualTotalShipments,
        demandPlayerShipments: input.demandPlayerShipments,
        delhivery: assumptions.delhiveryOverride ?? finalDl ?? (dl?.ok ? dl.result.total : null),
        xpressbees: assumptions.xpressbeesOverride ?? finalXb ?? (xb?.ok ? xb.result.total : null),
        festiveMonth: assumptions.festiveMonth ?? inputMonth,
        gapTarget: assumptions.gapTarget,
        actualOverride: assumptions.actualOverride,
        overrides,
      });
    } catch {
      return null;
    }
  }, [input, inputMonth, dl, xb, assumptions, overrides, finalDl, finalXb]);
}

const DEL_NAMED = ["FTPL", "Ajio", "Nykaa", "Flipkart", null, "Myntra", "Amazon"]; // row order of ROWS (Shopsy = 0)
const XB_NAMED: (RegExp | null)[] = [/^meesho$|^ftpl/i, /^ajio/i, /^nykaa/i, /^flipkart/i, /^shopsy/i, /^myntra/i, /^amazon(?!.*franchise)/i];

export interface Readiness {
  month: string | null;
  run: boolean;
  delhivery: "ok" | "missing" | "no-account-names";
  xpressbees: "ok" | "missing";
  inputs: BuildInputs | null;
  missing: string[];
}

/** Collects everything needed to build the Supply x Demand matrix for the month of the Main Output run. */
export function useBuildInputs(): Readiness {
  const run = useAllPlayersRun();
  const dlUploads = useDelhivery((s) => s.uploads);
  const xbUploads = useXpressbees((s) => s.uploads);
  return useMemo(() => {
    const month = run?.target ?? null;
    const missing: string[] = [];
    if (!run || !month) {
      return { month, run: false, delhivery: "missing", xpressbees: "missing", inputs: null, missing: ["Upload the month's All-players file in Main Output → Monthly run."] };
    }
    const dl = dlUploads[month];
    const xbu = xbUploads[month];
    const delhivery = !dl ? "missing" : dl.nonEcom ? "ok" : "no-account-names";
    if (delhivery === "missing") missing.push("Upload the Delhivery Expert file for this month on the Delhivery page.");
    if (delhivery === "no-account-names") missing.push("Re-upload the Delhivery Expert file (raw layout with the 'cl' account column) so B2B / BFSI / logistics accounts can be excluded.");
    if (!xbu) missing.push("Upload the XpressBees Expert files (FW + RVP) for this month on the XpressBees page.");
    const nv = (n: string) => run.named.find((x) => x.name === n)?.value ?? 0;
    const shopsy = run.companies.find((c) => canon(c.name) === "shopsy")?.inputTotal ?? all.companies.find((c) => canon(c.name) === "shopsy")?.series.total[month] ?? 0;
    const sup = (n: string) => run.supply.find((s) => s.name === n)?.value ?? 0;
    let inputs: BuildInputs | null = null;
    if (dl && dl.nonEcom && xbu) {
      const delNamed = DEL_NAMED.map((k) => (k ? (dl.clients[k]?.total ?? 0) / 1e6 : 0));
      const dlTotal = Object.values(dl.clients).reduce((a, c) => a + c.total, 0);
      const dlNon = Object.values(dl.nonEcom).reduce((a, b) => a + (b ?? 0), 0);
      const vol: Record<string, number> = {};
      for (const [k, v] of Object.entries(xbu.data.fw)) vol[k] = (vol[k] ?? 0) + v;
      for (const [k, v] of Object.entries(xbu.data.rvp)) vol[k] = (vol[k] ?? 0) + v;
      const xbNamed = XB_NAMED.map((re) => (re ? Object.entries(vol).filter(([k]) => re.test(k)).reduce((a, [, v]) => a + v, 0) / 1e6 : 0));
      const xbEcom = Object.entries(vol).filter(([k]) => !nonEcomKind(k)).reduce((a, [, v]) => a + v, 0) / 1e6;
      inputs = {
        month,
        named: [nv("Meesho"), nv("Ajio"), nv("Nykaa Group"), nv("Flipkart"), shopsy, nv("Myntra"), nv("Amazon")],
        demandTotal: run.demandTotal,
        supply: { sfx: sup("Shadowfax"), bd: sup("Bluedart"), valmo: sup("Valmo"), ekart: sup("Ekart"), ats: sup("ATS") },
        delNamed,
        delEcom: (dlTotal - dlNon) / 1e6,
        xbNamed,
        xbEcom,
      };
    }
    return { month, run: true, delhivery, xpressbees: xbu ? "ok" : "missing", inputs, missing };
  }, [run, dlUploads, xbUploads]);
}
