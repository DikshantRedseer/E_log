import assert from "node:assert/strict";
import { afterEach, test } from "node:test";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { buildClientFile } from "./clientFile.ts";
import { compareMasterFiles } from "./inputMaster.ts";

const originalFetch = globalThis.fetch;
afterEach(() => {
  globalThis.fetch = originalFetch;
});

async function workbookBytes(workbook: ExcelJS.Workbook) {
  return workbook.xlsx.writeBuffer();
}

test("master comparison reports changed inputs, not recalculated formulas or formatting", async () => {
  const baseline = new ExcelJS.Workbook();
  const baselineSheet = baseline.addWorksheet("Bluedart");
  baselineSheet.getCell("CT22").value = 29.86;
  baselineSheet.getCell("CT23").value = { formula: "CT22*2", result: 59.72 };

  const reviewed = new ExcelJS.Workbook();
  const reviewedSheet = reviewed.addWorksheet("Bluedart");
  reviewedSheet.getCell("CT22").value = 33.25;
  reviewedSheet.getCell("CT22").font = { bold: true };
  reviewedSheet.getCell("CT23").value = { formula: "CT22*2", result: 66.5 };

  const result = await compareMasterFiles(await workbookBytes(baseline), await workbookBytes(reviewed));
  assert.equal(result.changeCount, 1);
  assert.deepEqual(result.changes[0], {
    sheet: "Bluedart",
    cell: "CT22",
    before: "29.86",
    after: "33.25",
  });
});

test("client formulas link internally to the reviewed master and refresh direct values", async (t) => {
  const master = new ExcelJS.Workbook();
  master.addWorksheet("Bluedart").getCell("CT22").value = 33.25;
  master.addWorksheet("Support").getCell("A1").value = { formula: "[1]External!A1", result: 8.5 };

  const template = new ExcelJS.Workbook();
  template.addWorksheet("Bluedart_formatted").getCell("AL4").value = {
    formula: "'[2]Bluedart'!CT22",
    result: 29.86,
  };
  const templateData = await workbookBytes(template);
  globalThis.fetch = async () => new Response(templateData);
  t.after(() => {
    globalThis.fetch = originalFetch;
  });

  const output = await buildClientFile(await workbookBytes(master), "reviewed-master.xlsx");
  const outputBuffer = await output.blob.arrayBuffer();
  const generated = new ExcelJS.Workbook();
  await generated.xlsx.load(outputBuffer);
  const zip = await JSZip.loadAsync(outputBuffer);
  const workbookXml = await zip.file("xl/workbook.xml")?.async("string");

  const linkedCell = generated.getWorksheet("Bluedart_formatted")?.getCell("AL4");
  assert.equal(linkedCell?.formula, "'Bluedart'!CT22");
  assert.equal(linkedCell?.result, 33.25);
  assert.equal(generated.getWorksheet("Bluedart")?.state, "veryHidden");
  assert.equal(generated.getWorksheet("Support")?.getCell("A1").value, 8.5);
  assert.equal(generated.getWorksheet("Support")?.getCell("A1").formula, undefined);
  assert.match(workbookXml ?? "", /fullCalcOnLoad="1"/);
  assert.equal(output.linkedFormulaCount, 1);
});
