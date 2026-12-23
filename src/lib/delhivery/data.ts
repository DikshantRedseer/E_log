import raw from "@/data/delhivery.json";

/** One client group (cl_cat) in the Expert data, in raw shipments (not millions). */
export interface ClientRow {
  delivered: number;
  dto: number;
  rto: number;
  total: number;
}

export type ExpertMonth = Record<string, ClientRow>;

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
  clients: string[];
  expert: Record<string, ExpertMonth>;
  masterMonths: string[];
  master: MasterRow[];
}

export const backend = raw as Backend;

/** Client groups exactly as they appear in the Expert `cl_cat` column and the historical pivot. */
export const CLIENTS = backend.clients;

/**
 * Category and demand-side groupings, taken from the historical file
 * ("Data Analysis" sheet, columns EV:FE). Clients not listed fall into Others.
 */
export const GROUPS = {
  fashion: ["FTPL", "Ajio", "Nykaa", "Myntra", "Jiomart"],
  electronics: ["Flipkart", "Amazon"],
  horizontal: ["FTPL", "Flipkart", "Amazon", "Jiomart"],
  verticals: ["Ajio", "Nykaa", "Myntra"],
  d2c: ["MamaEarth", "HANDM", "Nushop"],
} as const;

export const CLIENT_LABEL: Record<string, string> = {
  FTPL: "FTPL (Meesho)",
  HANDM: "H&M",
};

export function clientCategory(name: string): "Fashion" | "Electronics" | "Others" {
  if ((GROUPS.fashion as readonly string[]).includes(name)) return "Fashion";
  if ((GROUPS.electronics as readonly string[]).includes(name)) return "Electronics";
  return "Others";
}

/** Master "Delhivery" tab rows keyed by sheet row number. */
export const MASTER_ROW = Object.fromEntries(backend.master.map((r) => [r.row, r])) as Record<number, MasterRow>;

export function masterValue(row: number, month: string): number | null {
  const v = MASTER_ROW[row]?.values[month];
  return typeof v === "number" ? v : null;
}

/** Months that have both Expert client data and a stored master output. */
export const BACKEND_MONTHS = Object.keys(backend.expert)
  .filter((m) => masterValue(22, m) != null)
  .sort();

export const LAST_BACKEND_MONTH = BACKEND_MONTHS[BACKEND_MONTHS.length - 1];
