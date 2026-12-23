import * as XLSX from "xlsx";
import { SECTORS, parseMonthToken } from "./model";
import type { ParsedPlayer, ParsedUpload } from "./engine";

function cellRaw(cell: XLSX.CellObject | undefined): string | number | null {
  if (!cell || cell.v == null) return null;
  if (typeof cell.v === "number" && Number.isFinite(cell.v)) return cell.v;
  if (typeof cell.v === "string") return cell.v.trim();
  if (cell.v instanceof Date) return cell.v.toISOString().slice(0, 10);
  return null;
}

function labelOf(value: string | number | null): string {
  return typeof value === "string" ? value.trim() : "";
}

function asNumber(value: string | number | null): number | null {
  if (typeof value === "number") return value;
  if (typeof value === "string" && value !== "" && !Number.isNaN(Number(value))) return Number(value);
  return null;
}

function findSheet(wb: XLSX.WorkBook): { name: string; month: string | null } | null {
  const candidates = wb.SheetNames.filter((n) => /all players/i.test(n));
  const pool = candidates.length ? candidates : wb.SheetNames;
  let best: { name: string; month: string | null } | null = null;
  for (const name of pool) {
    const month = parseMonthToken(name);
    if (!best) best = { name, month };
    else if (month && (!best.month || month > best.month)) best = { name, month };
  }
  return best;
}

export function parseDemandFile(data: ArrayBuffer, fileName: string): ParsedUpload {
  const wb = XLSX.read(data, { type: "array", cellDates: true });
  const picked = findSheet(wb);
  const warnings: string[] = [];
  if (!picked) {
    return {
      fileName,
      sheet: "",
      detectedMonth: null,
      players: [],
      actualTotalShipments: null,
      demandPlayerShipments: {},
      sectorGT: null,
      sectorSU: null,
      warnings: ["No sheet found in the workbook."],
    };
  }
  const ws = wb.Sheets[picked.name];
  const ref = ws["!ref"];
  if (!ref) {
    return {
      fileName,
      sheet: picked.name,
      detectedMonth: picked.month,
      players: [],
      actualTotalShipments: null,
      demandPlayerShipments: {},
      sectorGT: null,
      sectorSU: null,
      warnings: ["The sheet is empty."],
    };
  }
  const range = XLSX.utils.decode_range(ref);
  const maxR = Math.min(range.e.r, 90);
  const maxC = Math.min(range.e.c, 70);
  const grid: (string | number | null)[][] = [];
  for (let r = 0; r <= maxR; r++) {
    const row: (string | number | null)[] = [];
    for (let c = 0; c <= maxC; c++) {
      row.push(cellRaw(ws[XLSX.utils.encode_cell({ r, c })]));
    }
    grid.push(row);
  }

  let playerRow = -1;
  const metricRows: Record<string, number> = {};
  for (let r = 0; r < grid.length; r++) {
    const a = labelOf(grid[r][0]);
    const lower = a.toLowerCase();
    if (lower === "players") playerRow = r;
    if (lower.startsWith("gross gmv") || lower === "ggmv") metricRows.gmv = r;
    if (lower === "aov") metricRows.aov = r;
    if (lower === "asp") metricRows.asp = r;
    if (lower.startsWith("cancellation")) metricRows.cancel = r;
    if (lower === "rvp") metricRows.rvp = r;
    if (lower === "rto" || lower.startsWith("rto ") || lower.startsWith("rto%") || lower.startsWith("rto (")) metricRows.rto = r;
  }

  const players: ParsedPlayer[] = [];
  const seen = new Set<string>();
  if (playerRow < 0) warnings.push("Could not find a Players header row.");
  else {
    for (let c = 2; c < grid[playerRow].length; c++) {
      const name = labelOf(grid[playerRow][c]);
      if (!name || name.toLowerCase() === "unit") continue;
      const key = name.toLowerCase();
      if (seen.has(key)) {
        warnings.push(`Duplicate column for ${name}. The first one is used.`);
        continue;
      }
      seen.add(key);
      const read = (row: number | undefined) => (row == null ? null : asNumber(grid[row]?.[c] ?? null));
      const gmv = read(metricRows.gmv);
      const aov = read(metricRows.aov);
      const asp = read(metricRows.asp);
      const cancel = read(metricRows.cancel);
      const rvp = read(metricRows.rvp);
      const rto = read(metricRows.rto);
      if ([gmv, aov, asp, cancel, rvp].every((v) => v == null)) {
        warnings.push(`${name} has no cached values (the cell may be an external formula). It will not be mapped.`);
      }
      players.push({ name, gmvCr: gmv, aovInr: aov, aspInr: asp, cancel, rvp, rto });
    }
  }
  fillFromCategoryTabs(wb, picked.month, players, warnings);
  fillFromEarlierMonths(wb, picked.name, picked.month, players, warnings);
  // Drop "no cached values" notes for players that were filled from the file's other tabs.
  for (let i = warnings.length - 1; i >= 0; i--) {
    const m = warnings[i].match(/^(.*) has no cached values/);
    if (m && players.some((pl) => pl.name === m[1] && pl.gmvCr != null)) warnings.splice(i, 1);
  }
  if (metricRows.gmv == null) warnings.push("Gross GMV row was not found.");
  if (metricRows.aov == null) warnings.push("AOV row was not found.");

  const monthRows: number[] = [];
  for (let r = 0; r < grid.length; r++) {
    if (labelOf(grid[r][0]).toLowerCase().startsWith("month")) monthRows.push(r);
  }

  function sectorBlock(headerRow: number, month: string | null): Record<string, number> | null {
    if (!month) return null;
    let col = -1;
    for (let c = 2; c < grid[headerRow].length; c++) {
      const token = typeof grid[headerRow][c] === "string" ? parseMonthToken(String(grid[headerRow][c])) : null;
      if (token === month && col < 0) col = c;
    }
    if (col < 0) return null;
    const out: Record<string, number> = {};
    for (let r = headerRow + 1; r < Math.min(grid.length, headerRow + 12); r++) {
      const name = labelOf(grid[r][0]);
      if (!name) break;
      const value = asNumber(grid[r][col]);
      if (value != null) out[name] = value;
      if (name.toLowerCase() === "industry") break;
    }
    return Object.keys(out).length ? out : null;
  }

  const detected = picked.month;
  const sectorGT = monthRows[0] != null ? sectorBlock(monthRows[0], detected) : null;
  const sectorSU = monthRows[1] != null ? sectorBlock(monthRows[1], detected) : null;
  if (sectorGT?.Industry != null && sectorGT.Industry < 80) {
    warnings.push(
      `Sector gross transactions for ${detected ? detected : "this month"} total ${sectorGT.Industry.toFixed(1)} Mn, which looks partial against shipment scale.`,
    );
  }
  const known = new Set(SECTORS.map((s) => s.toLowerCase()));
  if (sectorGT) {
    const extra = Object.keys(sectorGT).filter(
      (k) => k.toLowerCase() !== "industry" && !known.has(k.toLowerCase()),
    );
    if (extra.length) warnings.push(`Unrecognised sector rows: ${extra.join(", ")}.`);
  }

  if (!detected) warnings.push("Could not read a month from the sheet name. Set the target month before running.");
  const actualTotals = extractActualTotals(wb, detected);
  if (actualTotals.actual != null) {
    warnings.push(`Total Shipment for ${detected ? detected : "the target month"} read directly from the input: ${actualTotals.actual.toFixed(3)} Mn.`);
  } else {
    warnings.push("No direct Total Shipment / Actual row was found. The portal will calculate demand as a fallback.");
  }

  return {
    fileName,
    sheet: picked.name,
    detectedMonth: detected,
    players,
    actualTotalShipments: actualTotals.actual,
    demandPlayerShipments: actualTotals.players,
    sectorGT,
    sectorSU,
    warnings: Array.from(new Set(warnings)),
  };
}

function extractActualTotals(wb: XLSX.WorkBook, month: string | null): { actual: number | null; players: Record<string, number> } {
  if (!month) return { actual: null, players: {} };
  let actual: number | null = null;
  const players: Record<string, number> = {};
  const names = ["Meesho", "Flipkart", "Amazon", "Myntra", "Ajio", "Nykaa Group", "Snapdeal", "Others"];

  for (const sheetName of wb.SheetNames) {
    const grid = sheetGrid(wb.Sheets[sheetName], 300, 100);
    if (!grid.length) continue;

    for (let r = 0; r < grid.length; r++) {
      const row = grid[r];
      for (let c = 0; c < row.length; c++) {
        const v = row[c];
        if (typeof v !== "string") continue;
        const token = parseMonthToken(v);
        if (token !== month) continue;

        for (let rr = 0; rr < grid.length; rr++) {
          const label = String(grid[rr]?.[0] ?? grid[rr]?.[1] ?? "").trim();
          const lower = label.toLowerCase();
          const value = asNumber(grid[rr]?.[c] ?? null);
          if (value == null) continue;
          if (/^(actual|total shipments?|total shipment)$/i.test(lower)) {
            actual ??= value;
          }
          const player = names.find((n) => n.toLowerCase() === lower);
          if (player) players[player] = value;
        }
      }
    }

    for (let r = 0; r < grid.length; r++) {
      const row = grid[r];
      for (let c = 0; c < row.length; c++) {
        const label = String(row[c] ?? "").trim();
        if (!/^(actual|total shipments?|total shipment)$/i.test(label)) continue;
        for (let cc = c + 1; cc < row.length; cc++) {
          const nextMonth = typeof grid[r - 1]?.[cc] === "string" ? parseMonthToken(String(grid[r - 1][cc])) : null;
          const directMonth = typeof row[cc] === "string" ? parseMonthToken(String(row[cc])) : null;
          if (nextMonth === month || directMonth === month) {
            const value = asNumber(grid[r + 1]?.[cc] ?? grid[r]?.[cc] ?? null);
            if (value != null) actual ??= value;
          }
        }
      }
    }
  }
  return { actual, players };
}

/* ------------------------------------------------------------------ */
/* Gaps in the "All players" sheet, filled only from the same file    */
/* ------------------------------------------------------------------ */

const isEmptyPlayer = (p: ParsedPlayer) => [p.gmvCr, p.aovInr, p.aspInr, p.cancel].every((v) => v == null);

function sheetGrid(ws: XLSX.WorkSheet, maxR = 200, maxC = 80) {
  const ref = ws["!ref"];
  if (!ref) return [] as (string | number | null)[][];
  const range = XLSX.utils.decode_range(ref);
  const grid: (string | number | null)[][] = [];
  for (let r = 0; r <= Math.min(range.e.r, maxR); r++) {
    const row: (string | number | null)[] = [];
    for (let c = 0; c <= Math.min(range.e.c, maxC); c++) row.push(cellRaw(ws[XLSX.utils.encode_cell({ r, c })]));
    grid.push(row);
  }
  return grid;
}

/**
 * Flipkart and Amazon are not on the "All players" sheet; the file carries them in their own
 * category tabs. Read the "Total ex Grocery" line of each block for the detected month.
 */
function fillFromCategoryTabs(wb: XLSX.WorkBook, month: string | null, players: ParsedPlayer[], warnings: string[]) {
  if (!month) return;
  const tabs: [string, RegExp][] = [
    ["Flipkart", /^flipkart\b.*grocery/i],
    ["Amazon", /^amazon\b.*grocery/i],
  ];
  for (const [tab, match] of tabs) {
    const target = players.find((p) => match.test(p.name));
    const sheetName = wb.SheetNames.find((s) => s.trim().toLowerCase() === tab.toLowerCase());
    if (!target || !isEmptyPlayer(target) || !sheetName) continue;
    const grid = sheetGrid(wb.Sheets[sheetName]);
    let block = "";
    let col = -1;
    const found: Record<string, number> = {};
    for (const row of grid) {
      const label = labelOf(row[1]);
      const isHeader = row.slice(2).some((v) => typeof v === "string" && parseMonthToken(v) != null);
      if (label && isHeader) {
        block = label.toLowerCase();
        col = row.findIndex((v, i) => i >= 2 && typeof v === "string" && !/yoy|mom/i.test(v) && parseMonthToken(v) === month);
        continue;
      }
      if (col >= 0 && /^total/i.test(label)) {
        const v = asNumber(row[col]);
        if (v == null) continue;
        if (block.includes("gross gmv")) found.gmv = v;
        else if (block.includes("cancel")) found.cancel = v;
        else if (block === "aov") found.aov = v;
        else if (block.includes("asp")) found.asp = v;
        else if (block.startsWith("rvp")) found.rvp = v;
        else if (block.startsWith("rto")) found.rto = v;
      }
    }
    if (found.gmv != null && found.aov != null) {
      target.gmvCr = found.gmv;
      target.aovInr = found.aov;
      target.aspInr = found.asp ?? null;
      target.cancel = found.cancel ?? null;
      target.rvp = found.rvp ?? null;
      if (found.rto != null) target.rto = found.rto;
      warnings.push(`${target.name}: read from the “${sheetName}” tab (Total ex Grocery).`);
    }
  }
}

/** Remaining blanks take the latest earlier month in the same file that has numbers; blank everywhere stays blank. */
function fillFromEarlierMonths(wb: XLSX.WorkBook, current: string, month: string | null, players: ParsedPlayer[], warnings: string[]) {
  const blanks = players.filter(isEmptyPlayer);
  if (!blanks.length) return;
  const earlier = wb.SheetNames.filter((n) => /all players/i.test(n) && n !== current && !/revised/i.test(n))
    .map((n) => ({ n, m: parseMonthToken(n) }))
    .filter((x): x is { n: string; m: string } => x.m != null && (!month || x.m < month))
    .sort((a, b) => (a.m < b.m ? 1 : -1));
  const parsed = earlier.map(({ n, m }) => {
    const grid = sheetGrid(wb.Sheets[n], 12, 80);
    const rowOf = (test: (s: string) => boolean) => grid.findIndex((r) => test(labelOf(r[0]).toLowerCase()));
    return {
      m,
      grid,
      head: rowOf((s) => s === "players"),
      gmv: rowOf((s) => s.startsWith("gross gmv")),
      aov: rowOf((s) => s === "aov"),
      asp: rowOf((s) => s === "asp"),
      cancel: rowOf((s) => s.startsWith("cancellation")),
      rvp: rowOf((s) => s === "rvp"),
    };
  });
  for (const p of blanks) {
    for (const s of parsed) {
      if (s.head < 0 || s.gmv < 0) continue;
      const col = s.grid[s.head].findIndex((v, i) => i >= 2 && labelOf(v).toLowerCase() === p.name.toLowerCase());
      if (col < 0) continue;
      const read = (r: number) => (r < 0 ? null : asNumber(s.grid[r][col]));
      const gmv = read(s.gmv);
      if (gmv == null) continue;
      if (gmv === 0) {
        p.gmvCr = 0;
        warnings.push(`${p.name}: blank this month and 0 in ${s.m} — kept at 0.`);
        break;
      }
      p.gmvCr = gmv;
      p.aovInr = read(s.aov);
      p.aspInr = read(s.asp);
      p.cancel = read(s.cancel);
      p.rvp = read(s.rvp);
      warnings.push(`${p.name}: blank this month — carried from ${s.m} in the same file.`);
      break;
    }
  }
}
