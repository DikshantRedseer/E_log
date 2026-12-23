import { labelMonth, shiftMonth } from "@/lib/logistics/model";

/**
 * Writes one generated month into a player's tab of the user's E-Logistics master file.
 *
 * Only that tab's worksheet XML changes, and only the target month's column. Every other
 * tab, comment, format, pivot and external link is carried over byte-for-byte. Excel's
 * calculation-order cache (calcChain) is dropped so Excel rebuilds it on open.
 */

export const BUILT_IN_MASTER = {
  url: "/templates/eLogistics_Master.xlsx",
  name: "eLogistics_Mastersheet_Final - Nov26 FINAL.xlsx",
};

export function colLetter(n: number): string {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function colNumber(letters: string): number {
  return letters.split("").reduce((a, ch) => a * 26 + (ch.charCodeAt(0) - 64), 0);
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

export function decodeXml(s: string) {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
}

function sharedStrings(xml: string | null): string[] {
  if (!xml) return [];
  return Array.from(xml.matchAll(/<si>([\s\S]*?)<\/si>/g)).map((m) =>
    decodeXml(Array.from(m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)).map((t) => t[1]).join("")),
  );
}

function cellText(cellXml: string | undefined, strings: string[]): string | null {
  if (!cellXml) return null;
  const v = cellXml.match(/<v>([\s\S]*?)<\/v>/)?.[1];
  const inline = cellXml.match(/<is>[\s\S]*?<t[^>]*>([\s\S]*?)<\/t>/)?.[1];
  if (/t="s"/.test(cellXml) && v != null) return strings[Number(v)] ?? null;
  if (inline != null) return decodeXml(inline);
  return v != null ? decodeXml(v) : null;
}

const cellRe = (ref: string) => new RegExp(`<c r="${ref}"(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</c>)`);

export function normMonth(label: string | null | undefined) {
  return String(label ?? "")
    .replace(/’/g, "'")
    .replace(/June/i, "Jun")
    .replace(/July/i, "Jul")
    .replace(/Sept/i, "Sep")
    .trim()
    .toLowerCase();
}

function putCell(rowXml: string, ref: string, col: number, cellXml: string): string {
  const existing = rowXml.match(cellRe(ref));
  if (existing) return rowXml.replace(existing[0], cellXml);
  if (/\/>$/.test(rowXml) && !/<\/row>$/.test(rowXml)) return rowXml.replace(/\/>$/, `>${cellXml}</row>`);
  const cells = Array.from(rowXml.matchAll(/<c r="([A-Z]+)\d+"/g));
  const after = cells.find((m) => colNumber(m[1]) > col);
  if (after && after.index != null) return rowXml.slice(0, after.index) + cellXml + rowXml.slice(after.index);
  return rowXml.replace(/<\/row>$/, `${cellXml}</row>`);
}

export interface SheetLocation {
  path: string;
  xml: string;
  strings: string[];
}

export async function openSheet(master: ArrayBuffer, sheetName: string) {
  const JSZip = (await import("jszip")).default;
  const zip = await JSZip.loadAsync(master);
  const workbook = await zip.file("xl/workbook.xml")?.async("string");
  const rels = await zip.file("xl/_rels/workbook.xml.rels")?.async("string");
  if (!workbook || !rels) throw new Error("This file is not an Excel workbook (.xlsx).");
  const sheetTag = Array.from(workbook.matchAll(/<sheet [^>]*\/>/g))
    .map((m) => m[0])
    .find((t) => decodeXml(t.match(/name="([^"]*)"/)?.[1] ?? "").toLowerCase() === sheetName.toLowerCase());
  if (!sheetTag) throw new Error(`No “${sheetName}” tab in this master file.`);
  const rid = sheetTag.match(/r:id="([^"]+)"/)?.[1];
  const relTag = Array.from(rels.matchAll(/<Relationship [^>]*\/>/g))
    .map((m) => m[0])
    .find((t) => t.includes(`Id="${rid}"`));
  const target = relTag?.match(/Target="([^"]+)"/)?.[1];
  if (!target) throw new Error(`Could not locate the ${sheetName} worksheet inside the master file.`);
  const path = target.startsWith("/") ? target.slice(1) : `xl/${target.replace(/^\.?\/?/, "")}`;
  const file = zip.file(path);
  if (!file) throw new Error(`Worksheet part ${path} is missing.`);
  const xml = await file.async("string");
  const strings = sharedStrings((await zip.file("xl/sharedStrings.xml")?.async("string")) ?? null);
  return { zip, workbook, path, xml, strings };
}

/** Row-1 header text by column letter (first block of month labels is what matters). */
function headerCells(xml: string, strings: string[]) {
  const row1 = xml.match(/<row r="1"(?:\s[^>]*?)?(?:\/>|>[\s\S]*?<\/row>)/)?.[0] ?? "";
  return Array.from(row1.matchAll(/<c r="([A-Z]+)1"(?:\s[^>]*?)?(?:\/>|>[\s\S]*?<\/c>)/g)).map((m) => ({
    col: m[1],
    text: cellText(m[0], strings),
  }));
}

export interface MonthWrite {
  sheet: string;
  month: string;
  values: Record<number, number | null>;
  /** Excel formulas per row, given the target (T) and previous (P) column letters. */
  formulas: (T: string, P: string) => Record<number, string>;
  /** Last row of the parameter block; every target-column cell from row 1 to here is rewritten. */
  lastRow: number;
  /** Set when some formulas are written without a cached result. */
  recalcOnOpen?: boolean;
}

export interface MasterWriteResult {
  blob: Blob;
  fileName: string;
  column: string;
  cellsWritten: number;
}

export async function writeMonthIntoMaster(spec: MonthWrite, master: ArrayBuffer, masterName: string): Promise<MasterWriteResult> {
  const opened = await openSheet(master, spec.sheet);
  const { zip, path, strings } = opened;
  let xml = opened.xml;
  const prevLabel = labelMonth(shiftMonth(spec.month, -1));
  const monLabel = labelMonth(spec.month);

  // Locate the previous month by its header (first occurrence = the data block, not the MoM/YoY blocks).
  const heads = headerCells(xml, strings);
  const prevHead = heads.find((h) => normMonth(h.text) === normMonth(prevLabel));
  if (!prevHead) {
    throw new Error(`The ${spec.sheet} tab has no ${prevLabel} column. Use the master that already holds ${prevLabel}.`);
  }
  const P = prevHead.col;
  const tCol = colNumber(P) + 1;
  const T = colLetter(tCol);
  const tHead = heads.find((h) => h.col === T)?.text ?? null;
  if (tHead && tHead.trim() && normMonth(tHead) !== normMonth(monLabel)) {
    throw new Error(
      `In the ${spec.sheet} tab, the column after ${prevLabel} (${T}) holds “${tHead}”. Insert an empty column for ${monLabel} right after ${prevLabel} in the master, save it, and use that file.`,
    );
  }

  const row = (r: number) => xml.match(new RegExp(`<row r="${r}"(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</row>)`))?.[0];
  const styleOf = (r: number) => (row(r) ?? "").match(cellRe(`${P}${r}`))?.[0]?.match(/\ss="(\d+)"/)?.[1];
  const formulas = spec.formulas(T, P);

  // Shared-formula groups anchored in the target column must be fully rewritten (or the file breaks).
  const removedAnchors = new Set<string>();
  for (let r = 1; r <= spec.lastRow; r++) {
    const cur = (row(r) ?? "").match(cellRe(`${T}${r}`))?.[0];
    const si = cur?.match(/<f t="shared" ref="[^"]+" si="(\d+)"/)?.[1];
    if (si) removedAnchors.add(si);
  }

  let written = 0;
  for (let r = 1; r <= spec.lastRow; r++) {
    const current = row(r);
    if (!current) continue;
    const s = styleOf(r);
    const style = s ? ` s="${s}"` : "";
    let cellXml: string;
    if (r === 1) {
      cellXml = `<c r="${T}1"${style} t="inlineStr"><is><t>${esc(monLabel)}</t></is></c>`;
    } else {
      const value = spec.values[r];
      const f = formulas[r];
      if ((value == null || !Number.isFinite(value)) && f) cellXml = `<c r="${T}${r}"${style}><f>${esc(f)}</f></c>`;
      else if (value == null || !Number.isFinite(value)) cellXml = `<c r="${T}${r}"${style}/>`;
      else if (f) cellXml = `<c r="${T}${r}"${style}><f>${esc(f)}</f><v>${value}</v></c>`;
      else cellXml = `<c r="${T}${r}"${style}><v>${value}</v></c>`;
      if (value != null) written++;
    }
    xml = xml.replace(current, putCell(current, `${T}${r}`, tCol, cellXml));
  }

  for (const si of removedAnchors) {
    if (new RegExp(`<f t="shared" si="${si}"\\s*/>`).test(xml)) {
      throw new Error(
        `Column ${T} of the ${spec.sheet} tab has formulas that continue below row ${spec.lastRow}. Clear column ${T} in the master (or insert an empty column for ${monLabel}) and try again.`,
      );
    }
  }

  // Widen the sheet's recorded range when the new month sits past it (readers rely on it).
  xml = xml.replace(/<dimension ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"\s*\/>/, (whole, c1: string, r1: string, c2?: string, r2?: string) => {
    const endCol = c2 ?? c1;
    if (colNumber(endCol) >= tCol) return whole;
    return `<dimension ref="${c1}${r1}:${T}${Math.max(Number(r2 ?? r1), spec.lastRow)}"/>`;
  });
  zip.file(path, xml, { createFolders: false });
  if (spec.recalcOnOpen) {
    // formulas written without a cached result: ask Excel to recalculate everything on open
    const wbPath = "xl/workbook.xml";
    let wbXml = await zip.file(wbPath)!.async("string");
    if (/<calcPr(?=[\s/>])[^>]*fullCalcOnLoad=/.test(wbXml)) wbXml = wbXml.replace(/fullCalcOnLoad="[^"]*"/, 'fullCalcOnLoad="1"');
    else if (/<calcPr(?=[\s/>])/.test(wbXml)) wbXml = wbXml.replace(/<calcPr(?=[\s/>])/, '<calcPr fullCalcOnLoad="1"');
    else wbXml = wbXml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>');
    zip.file(wbPath, wbXml, { createFolders: false });
  }
  // Drop the calculation-order cache so Excel rebuilds it (prevents "repair" prompts after formulas change).
  if (zip.file("xl/calcChain.xml")) {
    zip.remove("xl/calcChain.xml");
    const relsPath = "xl/_rels/workbook.xml.rels";
    const rels = await zip.file(relsPath)!.async("string");
    zip.file(relsPath, rels.replace(/<Relationship [^>]*calcChain[^>]*\/>/, ""), { createFolders: false });
    const ct = await zip.file("[Content_Types].xml")!.async("string");
    zip.file("[Content_Types].xml", ct.replace(/<Override [^>]*calcChain[^>]*\/>/, ""), { createFolders: false });
  }

  const blob = await zip.generateAsync({
    type: "blob",
    compression: "DEFLATE",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const base = masterName.replace(/\.xlsx$/i, "").replace(/ - (Delhivery|Xpressbees) [A-Za-z]{3}\d{2}$/, "");
  return { blob, fileName: `${base} - ${spec.sheet} ${monLabel.replace("'", "")}.xlsx`, column: T, cellsWritten: written };
}

export function saveBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

/* ------------------------------------------------------------------ */
/* Reading a final master: every month column of one tab               */
/* ------------------------------------------------------------------ */

const MON = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

export function monthKeyFromLabel(label: string | null | undefined): string | null {
  const m = normMonth(label).match(/^([a-z]{3})[a-z]*'?(\d{2})$/);
  if (!m) return null;
  const i = MON.indexOf(m[1]);
  return i >= 0 ? `20${m[2]}-${String(i + 1).padStart(2, "0")}` : null;
}
