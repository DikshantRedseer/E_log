import raw from "@/data/logistics.json";

export const DEMAND_PLAYERS = [
  "Meesho",
  "Flipkart",
  "Amazon",
  "Myntra",
  "Ajio",
  "Nykaa Group",
  "Snapdeal",
  "Others",
] as const;

export const THREE_PL = ["Delhivery", "Xpressbees", "Shadowfax", "Blue Dart"] as const;
export type ThreePl = (typeof THREE_PL)[number];

export const SUPPLY_PLAYERS = [
  "Delhivery",
  "Xpressbees",
  "Shadowfax",
  "Blue Dart",
  "Ekart",
  "ATS",
  "Valmo",
  "Ecom Express",
] as const;

export type Origin =
  | "workbook"
  | "computed"
  | "carried"
  | "expert"
  | "provisional"
  | "entered"
  | "pending";

export interface Flag {
  level: "info" | "warn" | "block";
  text: string;
}

export interface CompanyMeta {
  row: number;
  name: string;
  sector: string | null;
  segment: string | null;
  o2s: Record<string, number>;
}

export interface LogisticsModel {
  months: string[];
  series: Record<string, Record<string, number | null>>;
  shipmentNumber: {
    actual: Record<string, number | null>;
    demandOther: Record<string, number | null>;
    gt: Record<string, number | null>;
    su: Record<string, number | null>;
  };
  companies: CompanyMeta[];
  companyShipments: { name: string; row: number; shipments: Record<string, number> }[];
  sectorGT: Record<string, Record<string, number>>;
  sectorSU: Record<string, Record<string, number>>;
}

export const model = raw as LogisticsModel;

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

export function labelMonth(key: string): string {
  const [y, m] = key.split("-").map(Number);
  if (!y || !m) return key;
  return `${MONTHS[m - 1]}'${String(y).slice(2)}`;
}

export function shiftMonth(key: string, delta: number): string {
  const [y, m] = key.split("-").map(Number);
  const d = new Date(Date.UTC(y, m - 1 + delta, 1));
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}`;
}

export function parseMonthToken(input: string): string | null {
  const s = input
    .trim()
    .replace(/’/g, "'")
    .replace(/Sept/i, "Sep")
    .replace(/June/i, "Jun")
    .replace(/July/i, "Jul")
    .replace(/\s+/g, "");
  const named = s.match(/([A-Za-z]{3})'?(\d{2})/);
  if (named) {
    const idx = MONTHS.findIndex((m) => m.toLowerCase() === named[1].slice(0, 3).toLowerCase());
    if (idx >= 0) {
      const yy = Number(named[2]);
      const year = yy < 80 ? 2000 + yy : 1900 + yy;
      return `${year}-${String(idx + 1).padStart(2, "0")}`;
    }
  }
  const iso = s.match(/(20\d{2})-(\d{2})/);
  if (iso) return `${iso[1]}-${iso[2]}`;
  return null;
}

export function canon(name: string): string {
  return name
    .toLowerCase()
    .replace(/&/g, " and ")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

export function growth(current: number | null, base: number | null): number | null {
  if (current == null || base == null || base === 0) return null;
  return current / base - 1;
}

export function fmtMn(value: number | null | undefined, digits = 1): string {
  if (value == null || Number.isNaN(value)) return "—";
  return value.toLocaleString("en-IN", {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits,
  });
}

export function fmtPct(value: number | null | undefined, digits = 1): string {
  if (value == null || Number.isNaN(value)) return "—";
  return `${(value * 100).toFixed(digits)}%`;
}

export function workbookMonths(): string[] {
  return [...model.months];
}

export function seriesValue(name: string, month: string): number | null {
  const v = model.series[name]?.[month];
  return typeof v === "number" ? v : null;
}

export function latestShare(kind: "Ekart share" | "ATS share" | "Valmo share", before: string): number | null {
  const keys = Object.keys(model.series[kind] ?? {})
    .filter((k) => k < before && typeof model.series[kind][k] === "number")
    .sort();
  const last = keys[keys.length - 1];
  return last ? (model.series[kind][last] as number) : null;
}

export function latestO2s(company: CompanyMeta, month: string): { month: string; value: number } | null {
  const keys = Object.keys(company.o2s)
    .filter((k) => k <= month)
    .sort();
  const last = keys[keys.length - 1];
  if (!last) return null;
  return { month: last, value: company.o2s[last] };
}

export const SECTORS = [
  "Fashion",
  "BPC",
  "Home & Furniture",
  "Babycare",
  "Mobiles",
  "Electronics",
  "ePharma",
] as const;

export function rollupPlayer(name: string): (typeof DEMAND_PLAYERS)[number] | "other" {
  const c = canon(name);
  if (c === "meesho") return "Meesho";
  if (c === "ajio") return "Ajio";
  if (c === "amazon ex grocery") return "Amazon";
  if (c === "flipkart ex grocery") return "Flipkart";
  if (c === "myntra") return "Myntra";
  if (c === "snapdeal") return "Snapdeal";
  if (c.startsWith("nykaa")) return "Nykaa Group";
  return "other";
}
