import ExcelJS from "exceljs";
const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(process.argv[2]);
const ws = wb.worksheets.find((w) => w.name.trim().toLowerCase() === "shadowfax");
for (const c of [97, 98, 99]) { const h = ws.getRow(1).getCell(c), t = ws.getRow(22).getCell(c); console.log(c, JSON.stringify(h.value), h.type, JSON.stringify(t.value), t.formula, t.result); }
