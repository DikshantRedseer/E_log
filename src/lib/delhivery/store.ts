import { useMemo } from "react";
import { create } from "zustand";
import { persist } from "zustand/middleware";
import { BACKEND_MONTHS } from "./data";
import {
  buildHistory,
  calibrate,
  computeMonth,
  DEFAULT_ASSUMPTIONS,
  type Assumptions,
  type GeneratedMonth,
  type MasterOverrides,
  type MonthResult,
} from "./engine";
import type { ExpertUpload } from "./parse";
import { useFinalMaster } from "@/lib/players/finalMaster";
import SEED_JSON from "./seed-oct26.json";

const SEED = SEED_JSON as { month: string; clients: ExpertUpload["clients"] };

interface DelhiveryState {
  uploads: Record<string, ExpertUpload>;
  assumptions: Record<string, Partial<Assumptions>>;
  save: (month: string, upload: ExpertUpload) => void;
  remove: (month: string) => void;
  clearMonth: (month: string) => void;
  setAssumption: (month: string, patch: Partial<Assumptions>) => void;
}

export const useDelhivery = create<DelhiveryState>()(
  persist(
    (set) => ({
      uploads: {},
      assumptions: {},
      save: (month, upload) => set((s) => ({ uploads: { ...s.uploads, [month]: { ...upload, month } } })),
      remove: (month) =>
        set((s) => {
          const uploads = { ...s.uploads };
          delete uploads[month];
          return { uploads };
        }),
      clearMonth: (month) =>
        set((s) => {
          const uploads = { ...s.uploads };
          const assumptions = { ...s.assumptions };
          delete uploads[month];
          delete assumptions[month];
          return { uploads, assumptions };
        }),
      setAssumption: (month, patch) =>
        set((s) => ({ assumptions: { ...s.assumptions, [month]: { ...s.assumptions[month], ...patch } } })),
    }),
    { name: "cartway-delhivery-v1", skipHydration: true },
  ),
);

export function assumptionsFor(all: Record<string, Partial<Assumptions>>, month: string): Assumptions {
  return { ...DEFAULT_ASSUMPTIONS, ...(all[month] ?? {}) };
}

export function useDelhiveryResults() {
  const uploads = useDelhivery((s) => s.uploads);
  const assumptions = useDelhivery((s) => s.assumptions);
  const overrides = useFinalMaster((s) => s.info?.sheets.Delhivery?.values);
  return useMemo(() => computeAll(uploads, assumptions, overrides ?? {}), [uploads, assumptions, overrides]);
}

export type RunOutcome = { ok: true; result: MonthResult } | { ok: false; error: string };

/**
 * Computes every uploaded month in date order, so a later month (e.g. Nov'26)
 * uses the earlier generated month (Oct'26) as its base. Months already in the
 * stored master are never overwritten.
 */
export function computeAll(
  uploads: Record<string, ExpertUpload>,
  assumptions: Record<string, Partial<Assumptions>> = {},
  overrides: MasterOverrides = {},
): Record<string, RunOutcome> {
  const cal = calibrate();
  const generated: GeneratedMonth[] = [];
  const out: Record<string, RunOutcome> = {};
  // Built-in Oct'26 Expert pivot (from the raw file in 01_Inputs): used only as the base for later months
  // when Oct'26 has not been uploaded here. An uploaded Oct'26 file or a final master holding Oct'26 takes priority.
  const needSeed = !uploads[SEED.month] && Object.keys(uploads).some((m) => m > SEED.month);
  const all: Record<string, { clients: ExpertUpload["clients"] }> = needSeed ? { [SEED.month]: SEED, ...uploads } : uploads;
  for (const month of Object.keys(all).sort()) {
    try {
      const result = computeMonth(month, all[month].clients, buildHistory(generated, overrides), cal, assumptionsFor(assumptions, month));
      if (!uploads[month]) {
        generated.push({ month, expert: all[month].clients, values: result.values });
        continue;
      }
      out[month] = { ok: true, result };
      if (!BACKEND_MONTHS.includes(month)) generated.push({ month, expert: uploads[month].clients, values: result.values });
    } catch (e) {
      out[month] = { ok: false, error: e instanceof Error ? e.message : String(e) };
    }
  }
  return out;
}
