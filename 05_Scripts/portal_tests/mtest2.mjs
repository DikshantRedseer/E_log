import ExcelJS from "exceljs";
const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(process.argv[2]);
const ws = wb.worksheets.find((w) => w.name.trim().toLowerCase() === "shadowfax");
const RE = /^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*'(\d\d)$/i;
ws.getRow(1).eachCell({ includeEmpty: false }, (cell, c) => { if (c < 95) return; const raw = cell.formula ? cell.result : cell.value; const t = ws.getRow(22).getCell(c); console.log(c, JSON.stringify(raw), RE.test(String(raw)), typeof (t.formula ? t.result : t.value), t.formula ? t.result : t.value); });
