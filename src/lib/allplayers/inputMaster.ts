import type ExcelJS from "exceljs";
import { create } from "zustand";
import { persist } from "zustand/middleware";

export interface MasterCellChange {
  sheet: string;
  cell: string;
  before: string;
  after: string;
}

export interface GeneratedMasterInfo {
  name: string;
  generatedAt: string;
}

export interface InputMasterInfo {
  name: string;
  uploadedAt: string;
  changeCount: number;
  changes: MasterCellChange[];
  changesTruncated: boolean;
}

export interface ClientFileInfo {
  name: string;
  generatedAt: string;
}

interface MasterCell {
  kind: "value" | "formula";
  value: string;
}

interface InputMasterState {
  generated: GeneratedMasterInfo | null;
  input: InputMasterInfo | null;
  client: ClientFileInfo | null;
  saveGenerated: (name: string, file: ArrayBuffer) => Promise<void>;
  loadInput: (file: File) => Promise<InputMasterInfo>;
  saveClient: (name: string, file: ArrayBuffer) => Promise<void>;
  clearInput: () => Promise<void>;
  clear: () => Promise<void>;
}

const DB = "cartway-files";
const STORE = "files";
const GENERATED_KEY = "automation-master";
const INPUT_KEY = "input-master";
const CLIENT_KEY = "client-file";
const MAX_STORED_CHANGES = 2000;

function idb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB, 1);
    request.onupgradeneeded = () => request.result.createObjectStore(STORE);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function writeFile(key: string, file: ArrayBuffer | null) {
  const db = await idb();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE, "readwrite");
    if (file) tx.objectStore(STORE).put(file, key);
    else tx.objectStore(STORE).delete(key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

async function readFile(key: string): Promise<ArrayBuffer | null> {
  const db = await idb();
  return new Promise((resolve, reject) => {
    const request = db.transaction(STORE, "readonly").objectStore(STORE).get(key);
    request.onsuccess = () => resolve((request.result as ArrayBuffer | undefined) ?? null);
    request.onerror = () => reject(request.error);
  });
}

function describeCell(cell: ExcelJS.Cell): MasterCell | null {
  if (cell.value == null) return null;
  if (cell.formula) return { kind: "formula", value: cell.formula };

  const value = cell.value;
  if (value instanceof Date) return { kind: "value", value: value.toISOString() };
  if (typeof value === "object") return { kind: "value", value: JSON.stringify(value) };
  return { kind: "value", value: String(value) };
}

function displayCell(value: MasterCell | null): string {
  if (!value) return "blank";
  if (value.kind === "formula") return `=${value.value}`;
  return value.value;
}

async function readCells(data: ArrayBuffer): Promise<Map<string, MasterCell>> {
  const ExcelJS = (await import("exceljs")).default;
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(data);
  const cells = new Map<string, MasterCell>();
  for (const sheet of workbook.worksheets) {
    sheet.eachRow({ includeEmpty: false }, (row) => {
      row.eachCell({ includeEmpty: false }, (cell) => {
        const value = describeCell(cell);
        if (value) cells.set(`${sheet.name}\u0000${cell.address}`, value);
      });
    });
  }
  if (!cells.size) throw new Error("The workbook has no readable cell data.");
  return cells;
}

export async function compareMasterFiles(baseline: ArrayBuffer, uploaded: ArrayBuffer) {
  const [before, after] = await Promise.all([readCells(baseline), readCells(uploaded)]);
  const changes: MasterCellChange[] = [];
  let changeCount = 0;
  const keys = new Set([...before.keys(), ...after.keys()]);

  for (const key of keys) {
    const oldValue = before.get(key) ?? null;
    const newValue = after.get(key) ?? null;
    if (oldValue?.kind === newValue?.kind && oldValue?.value === newValue?.value) continue;

    const [sheet, cell] = key.split("\u0000");
    changeCount++;
    if (changes.length < MAX_STORED_CHANGES) {
      changes.push({
        sheet,
        cell,
        before: displayCell(oldValue),
        after: displayCell(newValue),
      });
    }
  }

  return { changeCount, changes, changesTruncated: changeCount > changes.length };
}

async function loadInput(file: File): Promise<InputMasterInfo> {
  const baseline = await readFile(GENERATED_KEY);
  if (!baseline) throw new Error("Generate and download the automation Master Sheet before uploading your reviewed copy.");

  const uploaded = await file.arrayBuffer();
  const comparison = await compareMasterFiles(baseline, uploaded);
  await writeFile(INPUT_KEY, uploaded);
  return {
    name: file.name,
    uploadedAt: new Date().toISOString(),
    ...comparison,
  };
}

export async function getInputMasterFile(): Promise<ArrayBuffer | null> {
  return readFile(INPUT_KEY);
}

export async function getGeneratedMasterFile(): Promise<ArrayBuffer | null> {
  return readFile(GENERATED_KEY);
}

export async function getClientFile(): Promise<ArrayBuffer | null> {
  return readFile(CLIENT_KEY);
}

export const useInputMaster = create<InputMasterState>()(
  persist(
    (set) => ({
      generated: null,
      input: null,
      client: null,
      saveGenerated: async (name, file) => {
        await Promise.all([writeFile(GENERATED_KEY, file), writeFile(INPUT_KEY, null), writeFile(CLIENT_KEY, null)]);
        set({ generated: { name, generatedAt: new Date().toISOString() }, input: null, client: null });
      },
      loadInput: async (file) => {
        const info = await loadInput(file);
        await writeFile(CLIENT_KEY, null);
        set({ input: info, client: null });
        return info;
      },
      saveClient: async (name, file) => {
        await writeFile(CLIENT_KEY, file);
        set({ client: { name, generatedAt: new Date().toISOString() } });
      },
      clearInput: async () => {
        await writeFile(INPUT_KEY, null);
        await writeFile(CLIENT_KEY, null);
        set({ input: null, client: null });
      },
      clear: async () => {
        await Promise.all([writeFile(GENERATED_KEY, null), writeFile(INPUT_KEY, null), writeFile(CLIENT_KEY, null)]);
        set({ generated: null, input: null, client: null });
      },
    }),
    { name: "cartway-input-master-v1", skipHydration: true },
  ),
);
