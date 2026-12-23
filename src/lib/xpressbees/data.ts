import raw from "@/data/xpressbees.json";
import { daysIn } from "@/lib/players/common";

interface ClientRecord {
  group: string;
  category: string;
  fw: Record<string, number>;
  rvp: Record<string, number>;
}

export interface MasterRow {
  row: number;
  parId: number | null;
  name: string;
  parent: string | null;
  unit: string | null;
  format: string;
  sepFormula: string | null;
  values: Record<string, number>;
}

interface Backend {
  source: { history: string; master: string; extracted: string };
  months: string[];
  rvpMonths: string[];
  airShare: Record<string, number>;
  rawMap: Record<string, string>;
  clients: Record<string, ClientRecord>;
  masterMonths: string[];
  master: MasterRow[];
}

export const backend = raw as unknown as Backend;

/** One month of XpressBees Expert data, consolidated to Dashboard Clients (raw shipments). */
export interface XbMonth {
  fw: Record<string, number>;
  rvp: Record<string, number>;
  /** False when no RVP file exists for the month (May'26, Jun'26). */
  hasRvp: boolean;
  fwDays: number;
  rvpDays: number;
  /** FW share of clients whose raw name carries the standalone word AIR. */
  airShare: number;
  /** Raw client names not found in the mapping (kept as their own client, Others / Unclassified). */
  unmapped: string[];
}

export interface ClientMeta {
  group: string;
  category: string;
}

export const CLIENT_META: Record<string, ClientMeta> = Object.fromEntries(
  Object.entries(backend.clients).map(([k, v]) => [k, { group: v.group, category: v.category }]),
);

/** Days of RVP data per stored month (Sep'26 RVP source has no 4-Sep block). */
const RVP_DAYS: Record<string, number> = { "2026-09": 29 };

export const BACKEND_EXPERT: Record<string, XbMonth> = Object.fromEntries(
  backend.months.map((m) => {
    const fw: Record<string, number> = {};
    const rvp: Record<string, number> = {};
    for (const [name, c] of Object.entries(backend.clients)) {
      if (c.fw[m]) fw[name] = c.fw[m];
      if (c.rvp[m]) rvp[name] = c.rvp[m];
    }
    const hasRvp = backend.rvpMonths.includes(m);
    return [m, { fw, rvp, hasRvp, fwDays: daysIn(m), rvpDays: hasRvp ? (RVP_DAYS[m] ?? daysIn(m)) : 0, airShare: backend.airShare[m] ?? 0, unmapped: [] }];
  }),
);

export const BACKEND_MONTHS = [...backend.months].sort();
export const LAST_BACKEND_MONTH = BACKEND_MONTHS[BACKEND_MONTHS.length - 1];

export const MASTER_ROW = Object.fromEntries(backend.master.map((r) => [r.row, r])) as Record<number, MasterRow>;

export function masterValue(row: number, month: string): number | null {
  const v = MASTER_ROW[row]?.values[month];
  return typeof v === "number" ? v : null;
}

export function normName(name: string) {
  return name.trim().replace(/\s+/g, " ").toLowerCase();
}

const RAW_MAP = new Map(Object.entries(backend.rawMap).map(([k, v]) => [normName(k), v]));

export function dashboardClient(rawName: string): { client: string; mapped: boolean } {
  const hit = RAW_MAP.get(normName(rawName));
  return hit ? { client: hit, mapped: true } : { client: rawName.trim(), mapped: false };
}

export function metaOf(client: string): ClientMeta {
  return CLIENT_META[client] ?? { group: "Others", category: "Unclassified" };
}

export const isAir = (rawName: string) => /(^|\s)AIR(\s|$)/.test(` ${rawName.toUpperCase()} `);
