import * as XLSX from "xlsx";
import { parseMonthToken } from "@/lib/logistics/model";
import { CLIENTS, type ClientRow, type ExpertMonth } from "./data";
import { nonEcomKind, type NonEcomKind } from "@/lib/sxd/classify";

export interface ExpertUpload {
  fileName: string;
  uploadedAt: string;
  month: string | null;
  monthSource: "data" | "file name" | null;
  layout: "raw" | "pivot";
  rows: number;
  clients: ExpertMonth;
  /** cl_cat values that are not one of the known client groups (kept, treated as Others). */
  unknown: string[];
  /** Rows where Delivered + DTO + RTO did not equal Total. */
  totalMismatches: number;
  /** Shipments of accounts that are not Marketplace / B2C (BFSI, logistics aggregators, franchise / C2C, B2B).
   *  Read from the account name (`cl`); only available for the raw layout. Used by the Supply x Demand page. */
  nonEcom?: Partial<Record<NonEcomKind, number>>;
  /** Raw layout only, not persisted: account (`cl`) -> [forward = Delivered + RTO, RTO]. Used to add the month to D2C Analysis. */
  accounts?: Record<string, [number, number, string]>;
}

const ALIASES: Record<string, string> = {
  "h&m": "HANDM",
  "h and m": "HANDM",
  "nykaa group": "Nykaa",
  meesho: "FTPL",
  "fashnear": "FTPL",
  other: "Others",
  others: "Others",
};

const known = new Map(CLIENTS.map((c) => [c.toLowerCase(), c]));

export function canonicalClient(value: unknown): { name: string; known: boolean } {
  const s = String(value ?? "").trim();
  if (!s) return { name: "Others", known: false };
  const lower = s.toLowerCase().replace(/\s+/g, " ");
  const hit = known.get(lower) ?? ALIASES[lower];
  return hit ? { name: hit, known: true } : { name: s, known: false };
}

function num(v: unknown): number {
  if (typeof v === "number") return Number.isFinite(v) ? v : 0;
  const n = Number(String(v ?? "").replace(/,/g, "").trim());
  return Number.isFinite(n) ? n : 0;
}

function findCol(header: unknown[], ...names: string[]): number {
  const lower = header.map((h) => String(h ?? "").trim().toLowerCase());
  for (const name of names) {
    const i = lower.indexOf(name);
    if (i >= 0) return i;
  }
  return -1;
}

function add(target: ExpertMonth, name: string, row: ClientRow) {
  const cur = target[name] ?? { delivered: 0, dto: 0, rto: 0, total: 0 };
  target[name] = {
    delivered: cur.delivered + row.delivered,
    dto: cur.dto + row.dto,
    rto: cur.rto + row.rto,
    total: cur.total + row.total,
  };
}

function mode(values: string[]): string | null {
  const count = new Map<string, number>();
  for (const v of values) count.set(v, (count.get(v) ?? 0) + 1);
  let best: string | null = null;
  let n = 0;
  for (const [k, c] of count) if (c > n) [best, n] = [k, c];
  return best;
}

/**
 * Reads the Delhivery Expert raw file (CSV or Excel). Accepts the raw client-level
 * layout (`mnt, yr, cl, cl_cat, Delivered, DTO, RTO, Total`) or an already pivoted
 * table (`Row Labels, Sum of Delivered, Sum of DTO, Sum of RTO, Sum of Total`).
 */
export function parseExpertFile(data: ArrayBuffer, fileName: string): ExpertUpload {
  const wb = XLSX.read(data, { type: "array", raw: false });
  for (const sheetName of wb.SheetNames) {
    const grid = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sheetName], { header: 1, blankrows: false, defval: null });
    for (let h = 0; h < Math.min(grid.length, 30); h++) {
      const header = grid[h] ?? [];
      const cat = findCol(header, "cl_cat", "client category", "category");
      const del = findCol(header, "delivered");
      const dto = findCol(header, "dto");
      const rto = findCol(header, "rto");
      const tot = findCol(header, "total");
      if (cat >= 0 && del >= 0 && dto >= 0 && rto >= 0) {
        const clCol = findCol(header, "cl", "client name", "client");
        const nonEcom: Partial<Record<NonEcomKind, number>> = {};
        const mnt = findCol(header, "mnt", "month");
        const yr = findCol(header, "yr", "year");
        const clients: ExpertMonth = {};
        const unknown = new Set<string>();
        const stamps: string[] = [];
        let rows = 0;
        let mismatches = 0;
        const accounts: Record<string, [number, number, string]> = {};
        for (const line of grid.slice(h + 1)) {
          if (line && clCol >= 0 && line[clCol] != null && String(line[clCol]) !== "") {
            const a = String(line[clCol]);
            const r = num(line[rto]);
            const acc = accounts[a] ?? (accounts[a] = [0, 0, String(line[cat] ?? "")]);
            acc[0] += Math.trunc(num(line[del]) + r);
            acc[1] += Math.trunc(r);
          }
          if (!line || line[cat] == null || String(line[cat]).trim() === "") continue;
          const r: ClientRow = { delivered: num(line[del]), dto: num(line[dto]), rto: num(line[rto]), total: 0 };
          const parts = r.delivered + r.dto + r.rto;
          r.total = tot >= 0 && line[tot] != null && String(line[tot]).trim() !== "" ? num(line[tot]) : parts;
          if (Math.abs(r.total - parts) > 0.5) mismatches++;
          const c = canonicalClient(line[cat]);
          if (!c.known) unknown.add(c.name);
          add(clients, c.name, r);
          if (clCol >= 0 && clCol !== cat) {
            const kind = nonEcomKind(line[clCol], line[cat]);
            if (kind) nonEcom[kind] = (nonEcom[kind] ?? 0) + r.total;
          }
          rows++;
          if (mnt >= 0 && yr >= 0) {
            const m = Math.round(num(line[mnt]));
            const y = Math.round(num(line[yr]));
            if (m >= 1 && m <= 12 && y > 2000) stamps.push(`${y}-${String(m).padStart(2, "0")}`);
          }
        }
        if (rows === 0) continue;
        const fromData = mode(stamps);
        const fromName = parseMonthToken(fileName.replace(/[_-]/g, " ").replace(/\b(20\d{2})\b/, (y) => `'${y.slice(2)}`));
        return {
          fileName,
          uploadedAt: new Date().toISOString(),
          month: fromData ?? fromName,
          monthSource: fromData ? "data" : fromName ? "file name" : null,
          layout: "raw",
          rows,
          clients,
          unknown: [...unknown],
          totalMismatches: mismatches,
          nonEcom: clCol >= 0 && clCol !== cat ? nonEcom : undefined,
          accounts: clCol >= 0 && clCol !== cat ? accounts : undefined,
        };
      }

      const label = findCol(header, "row labels", "client", "cl_cat");
      const sDel = findCol(header, "sum of delivered");
      const sDto = findCol(header, "sum of dto");
      const sRto = findCol(header, "sum of rto");
      const sTot = findCol(header, "sum of total");
      if (label >= 0 && sDel >= 0 && sDto >= 0 && sRto >= 0) {
        const clients: ExpertMonth = {};
        const unknown = new Set<string>();
        let rows = 0;
        for (const line of grid.slice(h + 1)) {
          const name = String(line?.[label] ?? "").trim();
          if (!name || /grand total/i.test(name)) continue;
          const r: ClientRow = { delivered: num(line[sDel]), dto: num(line[sDto]), rto: num(line[sRto]), total: 0 };
          r.total = sTot >= 0 ? num(line[sTot]) : r.delivered + r.dto + r.rto;
          const c = canonicalClient(name);
          if (!c.known) unknown.add(c.name);
          add(clients, c.name, r);
          rows++;
        }
        if (rows === 0) continue;
        const fromName = parseMonthToken(fileName.replace(/[_-]/g, " ").replace(/\b(20\d{2})\b/, (y) => `'${y.slice(2)}`));
        return {
          fileName,
          uploadedAt: new Date().toISOString(),
          month: fromName,
          monthSource: fromName ? "file name" : null,
          layout: "pivot",
          rows,
          clients,
          unknown: [...unknown],
          totalMismatches: 0,
        };
      }
    }
  }
  throw new Error(
    "Could not find the Expert table. Expected columns cl_cat, Delivered, DTO, RTO, Total (or a pivot with Row Labels and Sum of Delivered / DTO / RTO / Total).",
  );
}
