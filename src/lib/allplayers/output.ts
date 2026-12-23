import type { Workbook } from "exceljs";
import { writeDelhiveryIntoMaster } from "@/lib/delhivery/master";
import type { MonthResult as DelhiveryResult } from "@/lib/delhivery/engine";
import { labelMonth } from "@/lib/logistics/model";
import { saveBlob, writeMonthIntoMaster } from "@/lib/players/master";
import type { MonthResult as XbResult } from "@/lib/xpressbees/engine";
import { writeXbIntoMaster } from "@/lib/xpressbees/store";
import { all, tabs } from "./data";
import { shiftFormula, tabColumn, type MasterValues, type RunResult } from "./engine";

const colNum = (s: string) => s.split("").reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);

export interface MasterBuildLog {
  sheet: string;
  column: string;
  cells: number;
}

/**
 * One Master Sheet for the month: Delhivery and Xpressbees from their pages, every other player tab
 * from the run (total from the calculation, the master's own formulas copied across, inputs carried).
 */
export async function buildMaster(
  run: RunResult,
  base: { buf: ArrayBuffer; name: string },
  overrides: MasterValues,
  delhivery: DelhiveryResult | null,
  xpressbees: XbResult | null,
  /** Tabs whose target month is already finalised in the base master: left exactly as they are. */
  keep: { delhivery?: boolean; xpressbees?: boolean } = {},
): Promise<{ blob: Blob; fileName: string; log: MasterBuildLog[] }> {
  if (run.demandTotal == null) {
    throw new Error(`${labelMonth(run.target)} Total Shipment is missing. Upload the actual input containing Total Shipment / Actual.`);
  }
  if (run.gap < 0.01 || run.gap > 0.5) {
    throw new Error(`Supply − Demand is ${run.gap.toFixed(2)} Mn. Adjust supply to stay within 0.01–0.50 Mn before creating the master.`);
  }
  if (!keep.delhivery && (!delhivery || delhivery.month !== run.target)) {
    throw new Error(`Delhivery ${labelMonth(run.target)} data is missing. Upload/generate the ${labelMonth(run.target)} Expert file on the Delhivery page first.`);
  }
  if (!keep.xpressbees && (!xpressbees || xpressbees.month !== run.target)) {
    throw new Error(`Xpressbees ${labelMonth(run.target)} data is missing. Upload/generate the ${labelMonth(run.target)} Expert files on the Xpressbees page first.`);
  }
  let buf = base.buf;
  const log: MasterBuildLog[] = [];
  const step = async (sheet: string, fn: (b: ArrayBuffer) => Promise<{ blob: Blob; column: string; cellsWritten: number }>) => {
    const out = await fn(buf);
    buf = await out.blob.arrayBuffer();
    log.push({ sheet, column: out.column, cells: out.cellsWritten });
  };
  if (delhivery && !keep.delhivery) await step("Delhivery", (b) => writeDelhiveryIntoMaster(delhivery, b, base.name));
  if (xpressbees && !keep.xpressbees) await step("Xpressbees", (b) => writeXbIntoMaster(xpressbees, b, base.name));
  for (const [tab, vals] of Object.entries(run.tabValues)) {
    if (tab === "Delhivery" || tab === "Xpressbees" || !tabs[tab]) continue;
    const t = tabs[tab];
    const col = tabColumn(tab, vals[t.totalRow] ?? null, run.target, overrides, run.tabMetrics[tab]);
    await step(tab, (b) =>
      writeMonthIntoMaster(
        {
          sheet: tab,
          month: run.target,
          values: col.values,
          lastRow: col.lastRow,
          recalcOnOpen: true,
          formulas: (T) => {
            const by = colNum(T) - colNum(col.sepCol);
            return Object.fromEntries(Object.entries(col.formulaTemplates).map(([r, f]) => [Number(r), shiftFormula(f.replace(/^=/, ""), by)]));
          },
        },
        b,
        base.name,
      ),
    );
  }
  const stem = base.name.replace(/\.xlsx$/i, "").replace(/ - (Delhivery|Xpressbees|All players) [A-Za-z]{3}\d{2}$/, "");
  return { blob: new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), fileName: `${stem} - All players ${labelMonth(run.target).replace("'", "")}.xlsx`, log };
}

/* ------------------------------------------------------------------ */
/* Calculation workbook — every step of the run, as live formulas      */
/* ------------------------------------------------------------------ */

const NAVY = "FF1F3864";
const BLUE = "FF1F4E9A";

export async function downloadCalculation(
  run: RunResult,
  inputName: string,
  delhivery: DelhiveryResult | null = null,
  xpressbees: XbResult | null = null,
) {
  const ExcelJS = (await import("exceljs")).default;
  const wb: Workbook = new ExcelJS.Workbook();
  const P = labelMonth(run.prevMonth);
  const M0 = labelMonth(run.inputMonth);
  const T = labelMonth(run.target);
  const head = (ws: import("exceljs").Worksheet, r: number, labels: string[]) =>
    labels.forEach((l, i) => {
      const c = ws.getCell(r, i + 1);
      c.value = l;
      c.font = { bold: true, color: { argb: "FFFFFFFF" } };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: NAVY } };
      c.alignment = { wrapText: true, vertical: "middle" };
    });
  const title = (ws: import("exceljs").Worksheet, t: string, sub: string) => {
    ws.getCell("A1").value = t;
    ws.getCell("A1").font = { bold: true, size: 13, color: { argb: NAVY } };
    ws.getCell("A2").value = sub;
    ws.getCell("A2").font = { italic: true, size: 9, color: { argb: "FF6F675E" } };
  };

  // 1. Demand by company (Logistics Demand file › Demand_Data formulas)
  const d = wb.addWorksheet(`1 Demand by company`, { views: [{ state: "frozen", xSplit: 1, ySplit: 4 }] });
  title(d, `Demand by company — ${M0} input → ${T}`, `Input: ${inputName}. Formulas as in Logistics Demand file › Demand_Data (GMV INR '000 Cr, AOV/ASP INR '000). Blue = input.`);
  head(d, 4, ["Company", "Method", "GMV ('000 Cr)", "Cancel %", "AOV ('000)", "ASP ('000)", "RVP %", "O2S", "U2R", "Shipped GMV", "Shipped orders", "FWD", "REV", `Total ${M0}`, `${labelMonth(run.festive.analoguePrev)} (Mn)`, `${labelMonth(run.festive.analogue)} (Mn)`, "Festive ratio", `Projected ${T}`]);
  const r0 = 5;
  run.companies.forEach((c, i) => {
    const r = r0 + i;
    const blue = (col: number, v: number | null) => {
      const cell = d.getCell(r, col);
      cell.value = v;
      cell.font = { color: { argb: BLUE } };
    };
    d.getCell(r, 1).value = c.name;
    d.getCell(r, 2).value = c.method;
    if (c.method === "input") {
      blue(3, c.gmv != null ? c.gmv / 1000 : null);
      blue(4, c.cancel);
      blue(5, c.aov != null ? c.aov / 1000 : null);
      blue(6, c.asp != null ? c.asp / 1000 : null);
      blue(7, c.rvp ?? 0);
      blue(8, c.o2s);
      blue(9, c.u2r);
      d.getCell(r, 10).value = { formula: `C${r}*(1-D${r})`, result: c.gmv != null && c.cancel != null ? (c.gmv / 1000) * (1 - c.cancel) : undefined };
      d.getCell(r, 11).value = { formula: `IFERROR(J${r}*10/E${r},0)`, result: undefined };
      d.getCell(r, 12).value = { formula: `K${r}*H${r}`, result: c.fwd ?? undefined };
      d.getCell(r, 13).value = { formula: `IFERROR(J${r}*G${r}*10/(F${r}*I${r}),0)`, result: c.rev ?? undefined };
      d.getCell(r, 14).value = { formula: `L${r}+M${r}`, result: c.inputTotal };
    } else {
      blue(14, c.inputTotal);
    }
    blue(15, c.analoguePrev);
    blue(16, c.analogue);
    d.getCell(r, 17).value = c.ratioSource === "company" ? { formula: `MIN(3,MAX(0.3,P${r}/O${r}))`, result: c.ratio } : c.ratio;
    d.getCell(r, 18).value = { formula: `N${r}*Q${r}`, result: c.forecast };
  });
  const rEnd = r0 + run.companies.length - 1;
  const rTot = rEnd + 1;
  d.getCell(rTot, 1).value = "Bottom-up total";
  d.getCell(rTot, 14).value = { formula: `SUM(N${r0}:N${rEnd})`, result: run.bottomUpInput };
  d.getCell(rTot, 18).value = { formula: `SUM(R${r0}:R${rEnd})`, result: run.bottomUpTarget };
  d.getRow(rTot).font = { bold: true };
  d.getColumn(1).width = 34;
  d.getColumn(2).width = 12;
  for (let c = 3; c <= 18; c++) d.getColumn(c).width = 12;

  // 2. Demand total and named players (Data Model › Demand_vF / Demand_Shipped)
  const n = wb.addWorksheet("2 Demand total & players");
  title(n, `Demand side — ${T}`, "Demand total = bottom-up × average (Actual ÷ bottom-up) of the last three months; named players = their bottom-up × own calibration; Others = total − named.");
  head(n, 4, ["Month", "Actual (Shipment Number)", "Bottom-up", "Ratio"]);
  run.actualRatioMonths.forEach((m, i) => {
    const r = 5 + i;
    n.getCell(r, 1).value = labelMonth(m.month);
    n.getCell(r, 2).value = m.actual;
    n.getCell(r, 3).value = m.bottomUp;
    n.getCell(r, 4).value = { formula: `B${r}/C${r}`, result: m.actual / m.bottomUp };
  });
  const rr = 5 + run.actualRatioMonths.length;
  n.getCell(rr, 1).value = "Average ratio";
  n.getCell(rr, 4).value = { formula: `AVERAGE(D5:D${rr - 1})`, result: run.actualRatio };
  n.getCell(rr + 1, 1).value = `Bottom-up ${T}`;
  n.getCell(rr + 1, 4).value = { formula: `'1 Demand by company'!R${rTot}`, result: run.bottomUpTarget };
  n.getCell(rr + 2, 1).value = `Demand total ${T}`;
  n.getCell(rr + 2, 4).value = { formula: `D${rr}*D${rr + 1}`, result: run.demandTotal };
  n.getRow(rr + 2).font = { bold: true };
  const hn = rr + 4;
  head(n, hn, ["Player", `Bottom-up ${M0}`, `Bottom-up ${T}`, "Calibration (avg master ÷ bottom-up)", `${P} master`, `${T}`]);
  run.named.forEach((p, i) => {
    const r = hn + 1 + i;
    n.getCell(r, 1).value = p.name;
    n.getCell(r, 2).value = p.bottomUpInput;
    n.getCell(r, 3).value = p.bottomUpTarget;
    n.getCell(r, 4).value = p.calibration;
    n.getCell(r, 5).value = p.prev;
    n.getCell(r, 6).value = { formula: `C${r}*D${r}`, result: p.value };
  });
  const ro = hn + 1 + run.named.length;
  n.getCell(ro, 1).value = "Others";
  n.getCell(ro, 5).value = run.othersPrev;
  n.getCell(ro, 6).value = { formula: `D${rr + 2}-SUM(F${hn + 1}:F${ro - 1})`, result: run.others };
  n.getColumn(1).width = 26;
  for (let c = 2; c <= 6; c++) n.getColumn(c).width = 18;

  // 3. Supply and the constraint
  const s = wb.addWorksheet("3 Supply & check");
  title(s, `Supply side — ${T}`, "Captive = demand × share; Delhivery / Xpressbees from their pages; Shadowfax + Blue Dart = remainder so supply ≥ demand.");
  head(s, 4, ["Player", "Method", "Share", `${P}`, `${T}`, "MoM"]);
  run.supply.forEach((p, i) => {
    const r = 5 + i;
    s.getCell(r, 1).value = p.name;
    s.getCell(r, 2).value = p.method;
    s.getCell(r, 3).value = p.share;
    s.getCell(r, 4).value = p.prev;
    s.getCell(r, 5).value = p.value;
    s.getCell(r, 6).value = { formula: `IFERROR(E${r}/D${r}-1,"")`, result: undefined };
  });
  const se = 5 + run.supply.length;
  s.getCell(se, 1).value = "Supply total (in constraint)";
  s.getCell(se, 5).value = run.supplyTotal;
  s.getCell(se + 1, 1).value = "Demand total";
  s.getCell(se + 1, 5).value = { formula: `'2 Demand total & players'!D${rr + 2}`, result: run.demandTotal };
  s.getCell(se + 2, 1).value = "Supply − Demand (must be ≥ 0)";
  s.getCell(se + 2, 5).value = { formula: `E${se}-E${se + 1}`, result: run.gap };
  s.getRow(se + 2).font = { bold: true };
  s.getColumn(1).width = 30;
  s.getColumn(2).width = 70;
  for (let c = 3; c <= 6; c++) s.getColumn(c).width = 14;

  if (delhivery) {
    const dl = wb.addWorksheet("5 Delhivery calculation");
    title(dl, `Delhivery — ${T}`, `Expert upload month: ${labelMonth(delhivery.month)}. Final shipment and player values used in the ${T} master.`);
    head(dl, 4, ["Row", "Metric", "Value"]);
    Object.entries(delhivery.values).sort((a, b) => Number(a[0]) - Number(b[0])).forEach(([row, value], i) => {
      dl.getCell(5 + i, 1).value = Number(row);
      dl.getCell(5 + i, 2).value = `Master row ${row}`;
      dl.getCell(5 + i, 3).value = value;
    });
    dl.getColumn(1).width = 10;
    dl.getColumn(2).width = 24;
    dl.getColumn(3).width = 18;
  }

  if (xpressbees) {
    const xb = wb.addWorksheet("6 Xpressbees calculation");
    title(xb, `Xpressbees — ${T}`, `Expert upload month: ${labelMonth(xpressbees.month)}. Final shipment and player values used in the ${T} master.`);
    head(xb, 4, ["Row", "Metric", "Value"]);
    Object.entries(xpressbees.values).sort((a, b) => Number(a[0]) - Number(b[0])).forEach(([row, value], i) => {
      xb.getCell(5 + i, 1).value = Number(row);
      xb.getCell(5 + i, 2).value = `Master row ${row}`;
      xb.getCell(5 + i, 3).value = value;
    });
    xb.getColumn(1).width = 10;
    xb.getColumn(2).width = 24;
    xb.getColumn(3).width = 18;
  }

  const val = wb.addWorksheet("7 October validations");
  title(val, `October 2026 validations — ${T}`, "Direct actual totals, demand-player consistency, supply-side reconciliation and required deviation checks.");
  head(val, 4, ["Check", "Status", "Value", "Requirement"]);
  const checks = [
    ["Direct Total Shipment used", run.demandTotal != null ? "PASS" : "FAIL", run.demandTotal, "Actual input / Shipment Number Total Shipment"],
    ["Demand player total", run.named.reduce((a, p) => a + p.value, 0) + run.others, "INFO", "Named players + Others"],
    ["Supply > Demand", run.supplyTotal > run.demandTotal ? "PASS" : "FAIL", run.gap, "Supply − Demand > 0"],
    ["Deviation band", run.gap >= 0.01 && run.gap <= 0.5 ? "PASS" : "FAIL", run.gap, "0.01–0.50 Mn"],
  ];
  checks.forEach(([label, status, value, requirement], i) => {
    const r = 5 + i;
    val.getCell(r, 1).value = String(label);
    val.getCell(r, 2).value = String(status);
    val.getCell(r, 3).value = typeof value === "number" ? value : null;
    val.getCell(r, 4).value = String(requirement);
  });
  val.getColumn(1).width = 28;
  val.getColumn(2).width = 12;
  val.getColumn(3).width = 18;
  val.getColumn(4).width = 48;

  // 4. Sources
  const src = wb.addWorksheet("4 Sources");
  [
    ["Input file", inputName],
    ["Logistics Demand file", `${all.source.demand} — Demand_Data (company formulas, O2S/U2R), Shipment Number (Actual)`],
    ["E-Logistics Data Model", `${all.source.dataModel} — Demand_Shipped U 141025 rows 161–172 (demand), 239–256 (supply, captive shares); Demand_vF; Supply_vF_New`],
    ["Festive alignment", `${T} mirrors ${labelMonth(run.festive.analogue)} (last year's peak ${labelMonth(run.festive.last)}; this year's peak set to ${labelMonth(run.festive.current)})`],
    ["Correction", "Jul–Sep'26 company totals use the same month's cancellation (the Demand file's SGMV formulas for those months point at RVP Jan–Mar'24)."],
    ...run.checks.map((c) => [`Check (${c.level})`, `${c.title} — ${c.detail}`]),
  ].forEach(([a, b], i) => {
    src.getCell(i + 1, 1).value = a;
    src.getCell(i + 1, 2).value = b;
  });
  src.getColumn(1).width = 26;
  src.getColumn(2).width = 140;

  const buf = await wb.xlsx.writeBuffer();
  saveBlob(new Blob([buf]), `Main Output calculation ${T.replace("'", "")}.xlsx`);
}
