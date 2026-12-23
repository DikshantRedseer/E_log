import { useMemo } from "react";
import { create } from "zustand";
import { persist } from "zustand/middleware";
import { useFinalMaster } from "@/lib/players/finalMaster";
import { writeMonthIntoMaster, type MasterWriteResult } from "@/lib/players/master";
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
import type { XbUpload } from "./parse";

interface XbState {
  uploads: Record<string, XbUpload>;
  assumptions: Record<string, Partial<Assumptions>>;
  save: (upload: XbUpload) => void;
  remove: (month: string) => void;
  clearMonth: (month: string) => void;
  setAssumption: (month: string, patch: Partial<Assumptions>) => void;
}

export const useXpressbees = create<XbState>()(
  persist(
    (set) => ({
      uploads: {},
      assumptions: {},
      save: (upload) => set((s) => ({ uploads: { ...s.uploads, [upload.month]: upload } })),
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
      setAssumption: (month, patch) => set((s) => ({ assumptions: { ...s.assumptions, [month]: { ...s.assumptions[month], ...patch } } })),
    }),
    { name: "cartway-xpressbees-v1", skipHydration: true },
  ),
);

export type RunOutcome = { ok: true; result: MonthResult } | { ok: false; error: string };

export function computeAllXb(
  uploads: Record<string, XbUpload>,
  assumptions: Record<string, Partial<Assumptions>> = {},
  overrides: MasterOverrides = {},
): Record<string, RunOutcome> {
  const cal = calibrate();
  const generated: GeneratedMonth[] = [];
  const out: Record<string, RunOutcome> = {};
  for (const month of Object.keys(uploads).sort()) {
    try {
      const result = computeMonth(month, uploads[month].data, buildHistory(generated, overrides), cal, { ...DEFAULT_ASSUMPTIONS, ...(assumptions[month] ?? {}) });
      out[month] = { ok: true, result };
      if (!BACKEND_MONTHS.includes(month)) generated.push({ month, expert: uploads[month].data, values: result.values });
    } catch (e) {
      out[month] = { ok: false, error: e instanceof Error ? e.message : String(e) };
    }
  }
  return out;
}

export function useXbResults() {
  const uploads = useXpressbees((s) => s.uploads);
  const assumptions = useXpressbees((s) => s.assumptions);
  const overrides = useFinalMaster((s) => s.info?.sheets.Xpressbees?.values);
  return useMemo(() => computeAllXb(uploads, assumptions, overrides ?? {}), [uploads, assumptions, overrides]);
}

/** Xpressbees tab: derived rows as the master's own formulas, inputs as values. */
export function xpressbeesFormulas(T: string, P: string): Record<number, string> {
  return {
    8: `1-SUM(${T}6:${T}7)`,
    11: `1-SUM(${T}9:${T}10)`,
    13: `1-${T}12`,
    17: `1-SUM(${T}14:${T}16)`,
    19: `${T}18*${T}22/10`,
    20: `${T}22-${T}21`,
    21: `${T}22*${T}5`,
    23: `${T}22/${T}31`,
    24: `${T}22*${T}38`,
    25: `${T}22-${T}24`,
    26: `${T}18*${T}22/10`,
    31: `DAY(EOMONTH(DATE(RIGHT(${T}$1,2)+2000,MONTH(1&LEFT(${T}$1,3)),1),0))`,
    32: `(${T}18-1.5)*${T}20`,
    34: `${P}34*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    35: `${P}35*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    36: `${P}36*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    39: `1-${T}38`,
    43: `SUMPRODUCT(${T}34:${T}36,${T}6:${T}8)`,
    44: `${T}18`,
  };
}

export function writeXbIntoMaster(result: MonthResult, master: ArrayBuffer, masterName: string): Promise<MasterWriteResult> {
  return writeMonthIntoMaster({ sheet: "Xpressbees", month: result.month, values: result.values, formulas: xpressbeesFormulas, lastRow: 44 }, master, masterName);
}
