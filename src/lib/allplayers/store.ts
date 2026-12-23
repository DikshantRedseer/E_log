import { create } from "zustand";
import { persist } from "zustand/middleware";
import type { ParsedUpload } from "@/lib/logistics/engine";

/** The monthly input file for the Main Output run: parsed copy persisted, original bytes in IndexedDB. */

export interface RunAssumptions {
  festiveMonth: string | null;
  gapTarget: number;
  actualOverride: number | null;
  /** Total shipments (Mn) typed in for Delhivery / Xpressbees when their pages have not been run in this browser. */
  delhiveryOverride: number | null;
  xpressbeesOverride: number | null;
}

interface RunState {
  input: (ParsedUpload & { uploadedAt: string }) | null;
  /** Treat the uploaded file's data as this month instead of the one read from the sheet name. */
  monthOverride: string | null;
  assumptions: RunAssumptions;
  setInput: (input: ParsedUpload, file: ArrayBuffer) => Promise<void>;
  clearInput: () => Promise<void>;
  setMonthOverride: (month: string | null) => void;
  setAssumption: (patch: Partial<RunAssumptions>) => void;
}

const DB = "cartway-files";
const STORE = "files";
const KEY = "monthly-input";

function idb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function getInputFile(): Promise<ArrayBuffer | null> {
  try {
    const db = await idb();
    return await new Promise((resolve, reject) => {
      const req = db.transaction(STORE, "readonly").objectStore(STORE).get(KEY);
      req.onsuccess = () => resolve((req.result as ArrayBuffer | undefined) ?? null);
      req.onerror = () => reject(req.error);
    });
  } catch {
    return null;
  }
}

async function putInputFile(buf: ArrayBuffer | null) {
  const db = await idb();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE, "readwrite");
    if (buf) tx.objectStore(STORE).put(buf, KEY);
    else tx.objectStore(STORE).delete(KEY);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export const useMonthlyRun = create<RunState>()(
  persist(
    (set) => ({
      input: null,
      monthOverride: null,
      assumptions: { festiveMonth: null, gapTarget: 0.1, actualOverride: null, delhiveryOverride: null, xpressbeesOverride: null },
      setInput: async (input, file) => {
        await putInputFile(file);
        set({ input: { ...input, uploadedAt: new Date().toISOString() }, monthOverride: null });
      },
      clearInput: async () => {
        await putInputFile(null);
        set({ input: null, monthOverride: null });
      },
      setMonthOverride: (month) => set({ monthOverride: month }),
      setAssumption: (patch) => set((s) => ({ assumptions: { ...s.assumptions, ...patch } })),
    }),
    { name: "cartway-monthly-run-v1", skipHydration: true },
  ),
);
