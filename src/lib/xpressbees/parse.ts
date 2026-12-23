import * as XLSX from "xlsx";
import { parseMonthToken } from "@/lib/logistics/model";
import { daysIn } from "@/lib/players/common";
import { dashboardClient, isAir, type XbMonth } from "./data";

export interface XbUpload {
  fileNames: string[];
  uploadedAt: string;
  month: string;
  data: XbMonth;
  rawClients: number;
  notes: string[];
}

type Kind = "fw" | "rvp";

interface Block {
  kind: Kind;
  month: string;
  days: number;
  totals: Map<string, number>; // raw client name → volume
  source: string;
}

const isGrandTotal = (s: string) => /^grand\s*total$/i.test(s.trim());

function toMonth(v: unknown): string | null {
  if (v instanceof Date && !Number.isNaN(v.getTime())) {
    // Round to the nearest day: some readers shift midnight by a few seconds across the day boundary.
    const d = new Date(v.getTime() + 12 * 3600 * 1000);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
  }
  if (typeof v === "number" && v > 30000 && v < 80000) {
    // Excel 1900 date system: serial days since 1899-12-30 (rounded to the day).
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}`;
  }
  if (typeof v === "string") {
    const iso = v.match(/(20\d{2})-(\d{2})-\d{2}/);
    if (iso) return `${iso[1]}-${iso[2]}`;
    const dmy = v.match(/(\d{1,2})[/-](\d{1,2})[/-](20\d{2})/);
    if (dmy) return `${dmy[3]}-${dmy[2].padStart(2, "0")}`;
  }
  return null;
}

function num(v: unknown): number {
  if (typeof v === "number") return Number.isFinite(v) ? v : 0;
  const n = Number(String(v ?? "").replace(/,/g, "").trim());
  return Number.isFinite(n) ? n : 0;
}

function kindOf(...labels: string[]): Kind | null {
  const s = labels.join(" ").toLowerCase();
  // Letters-only boundaries, so "_RVP_" and "RVP Raw Data" both match.
  if (/(^|[^a-z])rvp([^a-z]|$)|reverse/.test(s)) return "rvp";
  if (/(^|[^a-z])fw([^a-z]|$)|forward/.test(s)) return "fw";
  return null;
}

/** Raw export layout: row 1 holds a date per day-block (Client, Volume, spacer). */
function readDayBlocks(grid: unknown[][], kind: Kind, source: string): Block | null {
  const head = grid[0] ?? [];
  const starts: { c: number; month: string }[] = [];
  for (let c = 0; c < head.length; c++) {
    const month = toMonth(head[c]);
    const next = String(head[c + 1] ?? "").toLowerCase();
    if (month && /volume|count|shipment/.test(next)) starts.push({ c, month });
  }
  if (!starts.length) return null;
  const monthCount = new Map<string, number>();
  for (const s of starts) monthCount.set(s.month, (monthCount.get(s.month) ?? 0) + 1);
  const month = [...monthCount.entries()].sort((a, b) => b[1] - a[1])[0][0];
  const totals = new Map<string, number>();
  let days = 0;
  for (const { c, month: m } of starts) {
    if (m !== month) continue;
    days++;
    for (let r = 1; r < grid.length; r++) {
      const name = String(grid[r]?.[c] ?? "").trim();
      if (!name) continue;
      if (isGrandTotal(name)) break; // anything below a day's Grand Total is a second, partial list
      totals.set(name, (totals.get(name) ?? 0) + num(grid[r]?.[c + 1]));
    }
  }
  return { kind, month, days, totals, source };
}

/** Simple layout: Client | FW | RVP (monthly totals). */
function readTable(grid: unknown[][], source: string, fileMonth: string | null): Block[] {
  for (let h = 0; h < Math.min(grid.length, 20); h++) {
    const header = (grid[h] ?? []).map((x) => String(x ?? "").trim().toLowerCase());
    const cli = header.findIndex((x) => /^(client|client name|cl|row labels)$/.test(x));
    const fw = header.findIndex((x) => /^(fw|forward|fw shipments|forward shipments)$/.test(x));
    const rvp = header.findIndex((x) => /^(rvp|reverse|rvp shipments|reverse shipments)$/.test(x));
    if (cli < 0 || (fw < 0 && rvp < 0) || !fileMonth) continue;
    const out: Block[] = [];
    for (const [kind, col] of [["fw", fw], ["rvp", rvp]] as const) {
      if (col < 0) continue;
      const totals = new Map<string, number>();
      for (const line of grid.slice(h + 1)) {
        const name = String(line?.[cli] ?? "").trim();
        if (!name || isGrandTotal(name) || /^total/i.test(name)) continue;
        totals.set(name, (totals.get(name) ?? 0) + num(line?.[col]));
      }
      out.push({ kind, month: fileMonth, days: daysIn(fileMonth), totals, source });
    }
    return out;
  }
  return [];
}

export function parseXbFiles(files: { name: string; data: ArrayBuffer }[]): XbUpload {
  const blocks: Block[] = [];
  const notes: string[] = [];
  for (const file of files) {
    // Dates stay as Excel serial numbers (timezone-free); toMonth() decodes them.
    const wb = XLSX.read(file.data, { type: "array", cellDates: false });
    const fileMonth = parseMonthToken(file.name.replace(/[_-]/g, " ").replace(/\b(20\d{2})\b/, (y) => `'${y.slice(2)}`));
    for (const sheet of wb.SheetNames) {
      if (/master data|client rollup|dashboard|data analysis|read me/i.test(sheet)) continue;
      const grid = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sheet], { header: 1, blankrows: true, defval: null, raw: true });
      const kind = kindOf(sheet) ?? kindOf(file.name) ?? "fw";
      const b = readDayBlocks(grid, kind, `${file.name} › ${sheet}`);
      if (b) blocks.push(b);
      else blocks.push(...readTable(grid, `${file.name} › ${sheet}`, fileMonth));
    }
  }
  if (!blocks.length) {
    throw new Error(
      "No XpressBees shipment data found. Expected the raw export (a date per day-block in row 1, then Client and Volume columns), the analysis workbook with “<Month> - FW Raw Data” tabs, or a table with Client, FW and RVP columns.",
    );
  }
  // The newest month in the files is the month being uploaded (an analysis workbook carries older months too).
  const month = blocks.map((b) => b.month).sort().slice(-1)[0];
  const mine = blocks.filter((b) => b.month === month);
  const fwBlocks = mine.filter((b) => b.kind === "fw");
  const rvpBlocks = mine.filter((b) => b.kind === "rvp");
  if (!fwBlocks.length) throw new Error(`Found ${month} RVP data but no forward (FW) data. Add the FW file or tab.`);
  if (fwBlocks.length > 1) notes.push(`More than one FW source for ${month}; using ${fwBlocks[0].source}.`);
  if (rvpBlocks.length > 1) notes.push(`More than one RVP source for ${month}; using ${rvpBlocks[0].source}.`);
  const fwB = fwBlocks[0];
  const rvpB = rvpBlocks[0] ?? null;

  const fw: Record<string, number> = {};
  const rvp: Record<string, number> = {};
  const unmapped = new Set<string>();
  let fwTotal = 0;
  let airFw = 0;
  for (const [rawName, v] of fwB.totals) {
    const { client, mapped } = dashboardClient(rawName);
    if (!mapped) unmapped.add(rawName);
    fw[client] = (fw[client] ?? 0) + v;
    fwTotal += v;
    if (isAir(rawName)) airFw += v;
  }
  if (rvpB) {
    for (const [rawName, v] of rvpB.totals) {
      const { client, mapped } = dashboardClient(rawName);
      if (!mapped) unmapped.add(rawName);
      rvp[client] = (rvp[client] ?? 0) + v;
    }
  } else {
    notes.push(`No RVP data for ${month}. Reverse shipments are estimated from last month’s RVP %, and flagged.`);
  }
  const rawClients = new Set([...fwB.totals.keys(), ...(rvpB ? [...rvpB.totals.keys()] : [])]).size;
  return {
    fileNames: files.map((f) => f.name),
    uploadedAt: new Date().toISOString(),
    month,
    data: {
      fw,
      rvp,
      hasRvp: !!rvpB,
      fwDays: fwB.days,
      rvpDays: rvpB?.days ?? 0,
      airShare: fwTotal ? airFw / fwTotal : 0,
      unmapped: [...unmapped],
    },
    rawClients,
    notes,
  };
}
