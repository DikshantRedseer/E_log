import type ExcelJS from "exceljs";

// One client template per month (the Python roll script adds the next month's columns and dashboards).
const TEMPLATES: Record<string, string> = {
  "Oct'26": "WF_Bluedart_Oct'26 VF_hu.xlsx",
  "Nov'26": "WF_Bluedart_Nov'26 VF_hu.xlsx",
};
// Master headers are text like "Oct'26" or "July'26".
const MONTH_LABEL = /^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*'(\d\d)$/i;

/** Latest month with a Shadowfax total (row 22) in the master: that is the month the client file shows. */
export function latestMasterMonth(master: ExcelJS.Workbook): string | null {
  const ws = master.worksheets.find((w) => w.name.trim().toLowerCase() === "shadowfax");
  if (!ws) return null;
  let best: string | null = null;
  for (let r = 1; r <= 6 && !best; r++) {
    const row = ws.getRow(r);
    // Only the first block of month headers: MoM / YoY blocks further right reuse the same labels.
    let started = false, ended = false;
    row.eachCell({ includeEmpty: false }, (cell, c) => {
      if (ended) return;
      const raw = cell.formula ? cell.result : cell.value;
      const text = String(raw ?? "").trim();
      const m = text.match(MONTH_LABEL);
      if (!m) {
        if (started) ended = true;
        return;
      }
      started = true;
      const total = ws.getRow(22).getCell(c);
      const v = total.formula ? total.result : total.value;
      if (typeof v === "number" && Number.isFinite(v) && v !== 0) best = `${m[1][0].toUpperCase()}${m[1].slice(1, 3).toLowerCase()}'${m[2]}`;
    });
  }
  return best;
}
const MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

function escapeSheetName(name: string) {
  return name.replace(/'/g, "''");
}

function normalizeSheetName(name: string) {
  return name.replace(/^'/, "").replace(/'$/, "").replace(/''/g, "'").toLocaleLowerCase();
}

function formulaRefsToLocal(formula: string, sheetNames: Map<string, string>, location: string) {
  const rewritten = formula.replace(/'?\[(?:\d+|[^\]]+)\]([^!]+)!/g, (_reference, rawName: string) => {
    const name = normalizeSheetName(rawName);
    const target = sheetNames.get(name);
    if (!target) throw new Error(`The client template refers to master tab “${rawName}” at ${location}, but that tab is missing.`);
    return `'${escapeSheetName(target)}'!`;
  });
  return rewritten;
}

function rewriteLocalSheetRefs(formula: string, sheetNames: Map<string, string>) {
  let rewritten = formula.replace(/'((?:[^']|'')+)'!/g, (reference, rawName: string) => {
    const name = normalizeSheetName(rawName);
    const target = sheetNames.get(name);
    return target ? `'${escapeSheetName(target)}'!` : reference;
  });

  for (const [normalized, target] of sheetNames) {
    if (normalized.includes(" ")) continue;
    const name = escapeRegExp(normalized);
    rewritten = rewritten.replace(new RegExp(`(^|[^A-Za-z0-9_'.])${name}!`, "gi"), (_match, prefix: string) => `${prefix}'${escapeSheetName(target)}'!`);
  }
  return rewritten;
}

function linkedMasterResult(
  formula: string,
  workbook: ExcelJS.Workbook,
  sourceNames: Map<string, string>,
): { found: boolean; value: ExcelJS.CellFormulaValue["result"] | undefined } {
  const reference = formula.match(/^'((?:[^']|'')+)'!\$?([A-Z]+)\$?(\d+)$/);
  if (!reference) return { found: false, value: undefined };
  const sourceName = sourceNames.get(normalizeSheetName(reference[1]));
  const sourceCell = sourceName ? workbook.getWorksheet(sourceName)?.getCell(`${reference[2]}${reference[3]}`) : undefined;
  if (!sourceCell) return { found: false, value: undefined };
  const value = sourceCell.formula ? sourceCell.result : sourceCell.value;
  if (value == null) return { found: true, value: undefined };
  if (typeof value === "object" && !(value instanceof Date)) {
    return "error" in value ? { found: true, value: { error: value.error } } : { found: true, value: undefined };
  }
  return { found: true, value };
}

function escapeRegExp(value: string) {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function uniqueSheetName(workbook: ExcelJS.Workbook, proposed: string) {
  const base = proposed.slice(0, 31);
  if (!workbook.getWorksheet(base)) return base;
  for (let suffix = 2; ; suffix++) {
    const label = ` (${suffix})`;
    const candidate = `${proposed.slice(0, 31 - label.length)}${label}`;
    if (!workbook.getWorksheet(candidate)) return candidate;
  }
}

function cloneValue<T>(value: T): T {
  if (value instanceof Date) return new Date(value.getTime()) as T;
  if (Array.isArray(value)) return value.map((item) => cloneValue(item)) as T;
  if (value && typeof value === "object") {
    return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, cloneValue(item)])) as T;
  }
  return value;
}

function copySourceWorksheet(
  source: ExcelJS.Worksheet,
  target: ExcelJS.Worksheet,
  sheetNames: Map<string, string>,
) {
  for (let columnNumber = 1; columnNumber <= source.columnCount; columnNumber++) {
    const sourceColumn = source.getColumn(columnNumber);
    const targetColumn = target.getColumn(columnNumber);
    targetColumn.width = sourceColumn.width;
    targetColumn.hidden = sourceColumn.hidden;
    targetColumn.outlineLevel = sourceColumn.outlineLevel;
    targetColumn.style = cloneValue(sourceColumn.style);
  }

  source.eachRow({ includeEmpty: false }, (sourceRow, rowNumber) => {
    const targetRow = target.getRow(rowNumber);
    targetRow.height = sourceRow.height;
    targetRow.hidden = sourceRow.hidden;
    targetRow.outlineLevel = sourceRow.outlineLevel;
    sourceRow.eachCell({ includeEmpty: false }, (sourceCell, columnNumber) => {
      const targetCell = targetRow.getCell(columnNumber);
      targetCell.style = cloneValue(sourceCell.style);
      if (sourceCell.formula) {
        if (/\[(?:\d+|[^\]]+)\][^!]+!/.test(sourceCell.formula)) {
          if (sourceCell.result == null) {
            throw new Error(`The uploaded master has an external formula without a cached value at ${source.name}!${sourceCell.address}.`);
          }
          targetCell.value = cloneValue(sourceCell.result);
        } else {
          const formula = rewriteLocalSheetRefs(sourceCell.formula, sheetNames);
          targetCell.value = { formula, result: sourceCell.result };
        }
      } else {
        targetCell.value = cloneValue(sourceCell.value);
      }
      if (sourceCell.note) targetCell.note = cloneValue(sourceCell.note);
    });
  });

  for (const merge of source.model.merges ?? []) target.mergeCells(merge);
  target.state = "veryHidden";
}

/** Month (e.g. "Nov'26") a master sheet's client file is for: its latest month with a Shadowfax total. */
export async function detectMasterMonth(masterFile: ArrayBuffer): Promise<string | null> {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(masterFile);
  return latestMasterMonth(wb);
}

export async function buildClientFile(masterFile: ArrayBuffer, masterName: string) {
  const ExcelJS = (await import("exceljs")).default;
  const [client, master] = [new ExcelJS.Workbook(), new ExcelJS.Workbook()];
  await master.xlsx.load(masterFile);
  if (!master.worksheets.length) throw new Error("The uploaded Input Master Sheet contains no worksheets.");
  const month = latestMasterMonth(master) ?? "Oct'26";
  const templateFile = TEMPLATES[month];
  if (!templateFile) {
    throw new Error(`The master's latest month is ${month}, but there is no ${month} client template yet (available: ${Object.keys(TEMPLATES).join(", ")}).`);
  }
  const templateResponse = await fetch(`/reference/${encodeURIComponent(templateFile)}`);
  if (!templateResponse.ok) throw new Error(`Could not load the ${templateFile} client template.`);
  await client.xlsx.load(await templateResponse.arrayBuffer());

  const templateNames = new Set(client.worksheets.map((sheet) => sheet.name.toLocaleLowerCase()));
  const sheetNames = new Map<string, string>();
  for (const source of master.worksheets) {
    const targetName = uniqueSheetName(client, templateNames.has(source.name.toLocaleLowerCase()) ? `Master - ${source.name}` : source.name);
    sheetNames.set(source.name.toLocaleLowerCase(), targetName);
  }
  const sourceNames = new Map(
    master.worksheets.flatMap((source) => {
      const target = sheetNames.get(source.name.toLocaleLowerCase());
      return target ? [[target.toLocaleLowerCase(), source.name] as const] : [];
    }),
  );

  for (const source of master.worksheets) {
    const targetName = sheetNames.get(source.name.toLocaleLowerCase());
    if (!targetName) throw new Error(`Could not prepare the “${source.name}” master tab for the client workbook.`);
    copySourceWorksheet(source, client.addWorksheet(targetName), sheetNames);
  }

  let linkedFormulaCount = 0;
  const embeddedNames = new Set(Array.from(sheetNames.values(), (name) => name.toLocaleLowerCase()));
  for (const worksheet of client.worksheets) {
    if (embeddedNames.has(worksheet.name.toLocaleLowerCase())) continue;
    worksheet.eachRow({ includeEmpty: false }, (row) => {
      row.eachCell({ includeEmpty: false }, (cell) => {
        if (!cell.formula) return;
        const formula = formulaRefsToLocal(cell.formula, sheetNames, `${worksheet.name}!${cell.address}`);
        if (formula !== cell.formula) {
          const linked = linkedMasterResult(formula, master, sourceNames);
          const result = linked.found ? linked.value ?? undefined : cell.result;
          cell.value = { formula, result };
          linkedFormulaCount++;
        }
      });
    });
  }

  if (!linkedFormulaCount) throw new Error("The client template contains no master-linked formulas to update.");
  client.calcProperties = { fullCalcOnLoad: true };
  const data = await client.xlsx.writeBuffer();
  const stem = masterName.replace(/\.xlsx$/i, "").replace(/ - All players .*$/i, "");
  const fileName = `${stem} - Client File ${month.replace("'", "")}.xlsx`;
  return { blob: new Blob([data], { type: MIME }), fileName, linkedFormulaCount, month };
}
