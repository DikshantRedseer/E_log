import * as XLSX from "xlsx";
import { create } from "zustand";
import { persist } from "zustand/middleware";
import { shiftMonth } from "@/lib/logistics/model";
import { BUILT_IN_MASTER, monthKeyFromLabel } from "./master";

/**
 * The previous month's FINAL master file (after the analyst's manual review).
 *
 * Its values override the portal's own history for every month it contains, so a
 * November run starts from the October numbers as finalised — not from the
 * October output the portal first generated. The same file is then the one the
 * new month is written into.
 */

export type SheetValues = Record<number, Record<string, number>>; // row → month → value

export interface FinalMasterInfo {
  name: string;
  uploadedAt: string;
  sheets: Record<string, { values: SheetValues; months: string[] }>;
}

/** Reads rows 2…lastRow of each named tab, for every month column in its first header block. */
export function readFinalMaster(data: ArrayBuffer, sheets: { name: string; lastRow: number }[]): FinalMasterInfo["sheets"] {
  const wb = XLSX.read(data, { type: "array", cellFormula: false, cellStyles: false });
  const out: FinalMasterInfo["sheets"] = {};
  for (const { name, lastRow } of sheets) {
    const sheetName = wb.SheetNames.find((s) => s.toLowerCase() === name.toLowerCase());
    if (!sheetName) continue;
    const ws = wb.Sheets[sheetName];
    const ref = XLSX.utils.decode_range(ws["!ref"] ?? "A1:A1");
    const cols: { c: number; month: string }[] = [];
    const seen = new Set<string>();
    const keyAt = (c: number) => {
      const cell = ws[XLSX.utils.encode_cell({ r: 0, c })];
      return monthKeyFromLabel(cell ? String(cell.w ?? cell.v ?? "") : null);
    };
    for (let c = 4; c <= ref.e.c; c++) {
      let key = keyAt(c);
      if (!key) continue;
      if (seen.has(key)) {
        // A one-off mislabel inside the month run (e.g. Meesho/Others "Jun'25" where Jul'25 belongs):
        // the previous column is the month before and the next column is the month after.
        const prev = cols[cols.length - 1];
        const expected = prev && prev.c === c - 1 ? shiftMonth(prev.month, 1) : null;
        if (expected && !seen.has(expected) && keyAt(c + 1) === shiftMonth(expected, 1)) key = expected;
        else break; // a repeat means we've reached the MoM / YoY blocks
      }
      seen.add(key);
      cols.push({ c, month: key });
    }
    const values: SheetValues = {};
    for (let r = 2; r <= lastRow; r++) {
      for (const { c, month } of cols) {
        const cell = ws[XLSX.utils.encode_cell({ r: r - 1, c })];
        if (cell && typeof cell.v === "number" && Number.isFinite(cell.v)) {
          (values[r] ??= {})[month] = cell.v;
        }
      }
    }
    out[name] = { values, months: cols.map((x) => x.month) };
  }
  return out;
}

/* ---------------- file storage (IndexedDB; too large for localStorage) ---------------- */

const DB = "cartway-files";
const STORE = "files";
const KEY = "final-master";

function idb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function putFile(buf: ArrayBuffer) {
  const db = await idb();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE, "readwrite");
    tx.objectStore(STORE).put(buf, KEY);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

async function getFile(): Promise<ArrayBuffer | null> {
  try {
    const db = await idb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, "readonly");
      const req = tx.objectStore(STORE).get(KEY);
      req.onsuccess = () => resolve((req.result as ArrayBuffer | undefined) ?? null);
      req.onerror = () => reject(req.error);
    });
  } catch {
    return null;
  }
}

async function dropFile() {
  try {
    const db = await idb();
    db.transaction(STORE, "readwrite").objectStore(STORE).delete(KEY);
  } catch {
    /* nothing stored */
  }
}

/* ---------------- store ---------------- */

export const MASTER_TABS = [
  { name: "Delhivery", lastRow: 47 },
  { name: "Xpressbees", lastRow: 44 },
  // all other player tabs, so a finalised month carries into the Main Output run
  ...["Shadowfax", "Valmo", "Ekart_Revised", "ATS", "Bluedart", "E-logistics Others"].map((name) => ({ name, lastRow: 51 })),
  ...["Meesho", "Flipkart", "Amazon", "Myntra", "Ajio", "Nykaa Group", "Snapdeal", "Others"].map((name) => ({ name, lastRow: 27 })),
];

interface FinalMasterState {
  info: FinalMasterInfo | null;
  load: (file: File) => Promise<FinalMasterInfo>;
  clear: () => Promise<void>;
}

export const useFinalMaster = create<FinalMasterState>()(
  persist(
    (set) => ({
      info: null,
      load: async (file) => {
        const buf = await file.arrayBuffer();
        const sheets = readFinalMaster(buf, MASTER_TABS);
        if (!Object.keys(sheets).length) throw new Error("This file has neither a Delhivery nor a Xpressbees tab.");
        await putFile(buf);
        const info: FinalMasterInfo = { name: file.name, uploadedAt: new Date().toISOString(), sheets };
        set({ info });
        return info;
      },
      clear: async () => {
        await dropFile();
        set({ info: null });
      },
    }),
    { name: "cartway-final-master-v1", skipHydration: true },
  ),
);

/** The master file to write into: the uploaded final master, else the built-in one. */
export async function masterForWriting(info: FinalMasterInfo | null): Promise<{ buf: ArrayBuffer; name: string }> {
  if (info) {
    const buf = await getFile();
    if (buf) return { buf, name: info.name };
  }
  const buf = await (await fetch(BUILT_IN_MASTER.url)).arrayBuffer();
  return { buf, name: BUILT_IN_MASTER.name };
}
