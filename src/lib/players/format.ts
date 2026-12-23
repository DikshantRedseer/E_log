import { fmtPct } from "@/lib/logistics/model";
import type { Source } from "./common";

export const SOURCE_STYLE: Record<Source, string> = {
  expert: "bg-pine-soft text-pine",
  model: "bg-copper-soft text-copper",
  input: "bg-copper text-on-copper",
  trend: "bg-pine-soft text-pine",
  formula: "bg-ink-soft text-ink",
  carried: "bg-surface text-muted border border-line",
  blank: "text-muted",
};

export const SOURCE_LABEL: Record<Source, string> = {
  expert: "Expert",
  model: "Model",
  input: "Input",
  trend: "Trend",
  formula: "Formula",
  carried: "Carried",
  blank: "—",
};

export function fmtRow(value: number | null | undefined, unit: string | null, format: string) {
  if (value == null) return "—";
  if (unit === "%" || format.includes("%")) return fmtPct(value, format.includes("0.0%") && !format.includes("0.00%") ? 1 : 2);
  if (unit === "#") return Math.round(value).toLocaleString("en-IN");
  if (unit === "INR Cr" || unit === "INR Mn") return value.toLocaleString("en-IN", { maximumFractionDigits: 0 });
  return value.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

export function signed(n: number) {
  return `${n >= 0 ? "+" : "−"}${Math.abs(n).toFixed(2)}`;
}

export function signedPp(share: number, digits = 2) {
  const d = share * 100;
  return `${d >= 0 ? "+" : "−"}${Math.abs(d).toFixed(digits)} pp`;
}

export function signedPctTxt(v: number) {
  return `${v >= 0 ? "+" : "−"}${Math.abs(v * 100).toFixed(2)}%`;
}

export const round2 = (n: number) => Math.round(n * 100) / 100;
