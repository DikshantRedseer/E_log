import { create } from "zustand";
import { persist } from "zustand/middleware";
import {
  carryExperts,
  derive,
  splitResidual,
  type MonthRun,
} from "./engine";
import type { ThreePl } from "./model";

interface DeskState {
  month: string;
  player: ThreePl;
  builderOpen: boolean;
  runs: Record<string, MonthRun>;
  setMonth: (month: string) => void;
  setPlayer: (player: ThreePl) => void;
  setBuilder: (open: boolean) => void;
  saveRun: (run: MonthRun) => void;
  updateActual: (month: string, value: number | null, origin: MonthRun["actualOrigin"]) => void;
  updateCaptive: (month: string, key: "ekart" | "ats" | "valmo", value: number) => void;
  updateSupply: (month: string, name: ThreePl, value: number | null, origin: MonthRun["supply"][ThreePl]["origin"]) => void;
  carry: (month: string) => void;
  split: (month: string) => void;
  clearRun: (month: string) => void;
}

function patch(runs: Record<string, MonthRun>, month: string, next: MonthRun) {
  return { ...runs, [month]: derive(next) };
}

export const useDesk = create<DeskState>()(
  persist(
    (set) => ({
      month: "2026-09",
      player: "Delhivery",
      builderOpen: false,
      runs: {},
      setMonth: (month) => set({ month }),
      setPlayer: (player) => set({ player }),
      setBuilder: (builderOpen) => set({ builderOpen }),
      saveRun: (run) => set((s) => ({ runs: { ...s.runs, [run.month]: run }, month: run.month, builderOpen: true })),
      updateActual: (month, value, origin) =>
        set((s) => {
          const run = s.runs[month];
          if (!run) return s;
          return { runs: patch(s.runs, month, { ...run, actual: value, actualOrigin: origin }) };
        }),
      updateCaptive: (month, key, value) =>
        set((s) => {
          const run = s.runs[month];
          if (!run) return s;
          return {
            runs: patch(s.runs, month, {
              ...run,
              captive: { ...run.captive, [key]: value, origin: "entered" },
            }),
          };
        }),
      updateSupply: (month, name, value, origin) =>
        set((s) => {
          const run = s.runs[month];
          if (!run) return s;
          return {
            runs: patch(s.runs, month, {
              ...run,
              supply: { ...run.supply, [name]: { value, origin } },
            }),
          };
        }),
      carry: (month) =>
        set((s) => {
          const run = s.runs[month];
          if (!run) return s;
          return { runs: { ...s.runs, [month]: carryExperts(run) } };
        }),
      split: (month) =>
        set((s) => {
          const run = s.runs[month];
          if (!run) return s;
          return { runs: { ...s.runs, [month]: splitResidual(run) } };
        }),
      clearRun: (month) =>
        set((s) => {
          const runs = { ...s.runs };
          delete runs[month];
          return { runs };
        }),
    }),
    { name: "cartway-desk-v1", skipHydration: true },
  ),
);
