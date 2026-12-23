import type { Cell, Workbook, Worksheet } from "exceljs";
import { labelMonth, shiftMonth } from "@/lib/logistics/model";
import { backend, CLIENT_LABEL, GROUPS } from "./data";
import type { History, MonthResult } from "./engine";

const NAVY = "FF1F3864";
const COPPER = "FFB4532A";
const SOFT = "FFF6E4D6";
const LINE = "FFD9D2C5";

function colLetter(n: number): string {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Master tab column for a month: Jan'19 is column E. */
function monthCol(month: string): number {
  const [y, m] = month.split("-").map(Number);
  return 5 + (y - 2019) * 12 + (m - 1);
}

function masterLabel(month: string) {
  return labelMonth(month);
}

function header(cell: Cell, fill = NAVY) {
  cell.font = { name: "Arial", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
  cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fill } };
  cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
}

function title(ws: Worksheet, text: string, sub?: string) {
  ws.getCell("A1").value = text;
  ws.getCell("A1").font = { name: "Arial", size: 13, bold: true, color: { argb: NAVY } };
  if (sub) {
    ws.getCell("A2").value = sub;
    ws.getCell("A2").font = { name: "Arial", size: 9, italic: true, color: { argb: "FF6F675E" } };
  }
}

const f = (formula: string, result: number | null | undefined) => ({ formula, result: result ?? undefined });

export async function downloadDelhivery(result: MonthResult, history: History) {
  const ExcelJS = (await import("exceljs")).default;
  const wb: Workbook = new ExcelJS.Workbook();
  wb.creator = "Cartway — Delhivery automation";
  wb.created = new Date();
  const mon = labelMonth(result.month);
  const calcName = `Calculation ${mon}`.replace(/'/g, "");
  const ref = (cell: string) => `'${calcName}'!${cell}`;

  // Created first so it is the first tab; filled after the calculation sheet fixes its cell addresses.
  const master = wb.addWorksheet("Delhivery", { views: [{ state: "frozen", xSplit: 4, ySplit: 1 }] });

  /* ---------------- Calculation sheet ---------------- */
  const calc = wb.addWorksheet(calcName, { views: [{ state: "frozen", ySplit: 4 }] });
  title(calc, `Delhivery ${mon} — calculation`, `Expert data → player movement → category & weight mix → conversion. Base month ${labelMonth(result.prevMonth)}. Every number below is a live formula on the inputs in blue.`);
  const heads = ["Client (cl_cat)", "Category", "Delivered", "DTO", "RTO", "Total", `Total ${labelMonth(result.prevMonth)}`, "MoM", "Share", "Prev share", "Δ share", "Category impact", "Horizontal", "Vertical", "D2C"];
  heads.forEach((h, i) => header(calc.getCell(4, i + 1), i < 2 ? NAVY : NAVY));
  const first = 5;
  const n = result.clients.length;
  const last = first + n - 1;
  const totRow = last + 1;
  const BETA_F = "$C$" + (totRow + 13);
  const BETA_E = "$C$" + (totRow + 14);
  result.clients.forEach((c, i) => {
    const r = first + i;
    calc.getCell(r, 1).value = c.name;
    calc.getCell(r, 2).value = c.category;
    [c.delivered, c.dto, c.rto].forEach((v, j) => {
      const cell = calc.getCell(r, 3 + j);
      cell.value = v;
      cell.font = { color: { argb: "FF1F4E9A" } };
    });
    calc.getCell(r, 6).value = f(`SUM(C${r}:E${r})`, c.current);
    calc.getCell(r, 7).value = c.prev;
    calc.getCell(r, 7).font = { color: { argb: "FF1F4E9A" } };
    calc.getCell(r, 8).value = f(`IFERROR(F${r}/G${r}-1,"")`, c.growth);
    calc.getCell(r, 9).value = f(`F${r}/$F$${totRow}`, c.share);
    calc.getCell(r, 10).value = f(`G${r}/$G$${totRow}`, c.prevShare);
    calc.getCell(r, 11).value = f(`I${r}-J${r}`, c.deltaShare);
    calc.getCell(r, 12).value = f(`IF(B${r}="Fashion",K${r}*${BETA_F},IF(B${r}="Electronics",K${r}*${BETA_E},0))`, c.categoryImpact);
    calc.getCell(r, 13).value = (GROUPS.horizontal as readonly string[]).includes(c.name) ? 1 : 0;
    calc.getCell(r, 14).value = (GROUPS.verticals as readonly string[]).includes(c.name) ? 1 : 0;
    calc.getCell(r, 15).value = (GROUPS.d2c as readonly string[]).includes(c.name) ? 1 : 0;
  });
  calc.getCell(totRow, 1).value = "Total";
  for (const [col, v] of [[3, result.delivered], [4, result.dto], [5, result.rto], [6, result.expertTotalRaw], [7, result.clients.reduce((a, c) => a + c.prev, 0)]] as const) {
    calc.getCell(totRow, col).value = f(`SUM(${colLetter(col)}${first}:${colLetter(col)}${last})`, v);
  }
  calc.getCell(totRow, 8).value = f(`F${totRow}/G${totRow}-1`, result.expertTotalRaw / result.clients.reduce((a, c) => a + c.prev, 0) - 1);
  calc.getRow(totRow).font = { bold: true };
  for (let r = first; r <= totRow; r++) {
    for (const c of [3, 4, 5, 6, 7]) calc.getCell(r, c).numFmt = "#,##0";
    for (const c of [8, 9, 10]) calc.getCell(r, c).numFmt = "0.00%";
    for (const c of [11, 12]) calc.getCell(r, c).numFmt = "+0.000%;-0.000%;0.000%";
  }

  // Step block
  let s = totRow + 2;
  const step = (label: string) => {
    calc.getCell(s, 1).value = label;
    calc.getCell(s, 1).font = { bold: true, color: { argb: COPPER } };
    s++;
  };
  const line = (label: string, value: unknown, fmt: string, note = "") => {
    calc.getCell(s, 1).value = label;
    calc.getCell(s, 3).value = value as never;
    calc.getCell(s, 3).numFmt = fmt;
    if (note) {
      calc.getCell(s, 4).value = note;
      calc.getCell(s, 4).font = { italic: true, color: { argb: "FF6F675E" }, size: 9 };
    }
    return `C${s++}`;
  };
  step("Step 1 — Expert to final shipments");
  const cExpertMn = line("Expert total (Mn)", f(`F${totRow}/10^6`, result.expertTotalMn), "0.000");
  const cFactor = line(
    "Conversion factor",
    result.factor,
    "0.00%",
    result.alignment
      ? `Latest reported-aligned quarter ${labelMonth(result.alignment.months[0])}–${labelMonth(result.alignment.months[2])}: master ${result.alignment.shipments.toFixed(3)} Mn ÷ Expert ${result.alignment.expertMn.toFixed(3)} Mn`
      : `Final ÷ Expert in ${labelMonth(result.calibration.factorMonth)}`,
  );
  calc.getCell(cFactor).font = { color: { argb: "FF1F4E9A" } };
  const cTotal = line("Total Shipments (Mn)", f(`${cExpertMn}*${cFactor}`, result.total), "0.000");
  const cRto = line("RTO %", f(`E${totRow}/F${totRow}`, result.values[4]), "0.00%", "Expert RTO ÷ Expert total");
  const cRvp = line("RVP %", f(`D${totRow}/F${totRow}`, result.values[5]), "0.00%", "Expert DTO ÷ Expert total");
  s++;
  // β block must sit at the fixed rows referenced above (totRow + 13 / + 14)
  s = totRow + 11;
  step("Step 2 — Category & demand-side shares (prev master share + β × Δ client-group share)");
  ["Driver", "β (calibrated)", "Client share prev", "Client share now", "Δ client share", `Master ${labelMonth(result.prevMonth)}`, `${mon}`].forEach((h, i) => header(calc.getCell(s, i + 2)));
  s++;
  const shareCell: Record<string, string> = {};
  for (const d of result.drivers) {
    const r = s;
    calc.getCell(r, 1).value = d.label;
    calc.getCell(r, 2).value = d.label;
    calc.getCell(r, 3).value = d.beta;
    calc.getCell(r, 3).font = { color: { argb: "FF1F4E9A" } };
    const crit =
      d.key === "fashion"
        ? [`SUMIF($B$${first}:$B$${last},"Fashion",$J$${first}:$J$${last})`, `SUMIF($B$${first}:$B$${last},"Fashion",$I$${first}:$I$${last})`]
        : d.key === "electronics"
          ? [`SUMIF($B$${first}:$B$${last},"Electronics",$J$${first}:$J$${last})`, `SUMIF($B$${first}:$B$${last},"Electronics",$I$${first}:$I$${last})`]
          : (() => {
              const col = d.key === "horizontal" ? "M" : d.key === "verticals" ? "N" : "O";
              return [`SUMIF($${col}$${first}:$${col}$${last},1,$J$${first}:$J$${last})`, `SUMIF($${col}$${first}:$${col}$${last},1,$I$${first}:$I$${last})`];
            })();
    calc.getCell(r, 4).value = f(crit[0], d.prevClientShare);
    calc.getCell(r, 5).value = f(crit[1], d.clientShare);
    calc.getCell(r, 6).value = f(`E${r}-D${r}`, d.deltaClient);
    calc.getCell(r, 7).value = d.prevValue;
    calc.getCell(r, 7).font = { color: { argb: "FF1F4E9A" } };
    calc.getCell(r, 8).value = f(`G${r}+C${r}*F${r}`, d.value);
    calc.getCell(r, 3).numFmt = "0.000";
    for (const c of [4, 5, 7, 8]) calc.getCell(r, c).numFmt = "0.00%";
    calc.getCell(r, 6).numFmt = "+0.00%;-0.00%";
    shareCell[d.key] = `H${r}`;
    s++;
  }
  s++;
  const blue = (...cells: string[]) => cells.forEach((c) => (calc.getCell(c).font = { color: { argb: "FF1F4E9A" } }));
  step("Step 3 — Weight buckets: category mix + same-month seasonal response to the demand jump");
  const cdF = line("Δ Fashion share", f(`${shareCell.fashion}-G${totRow + 13}`, result.values[9]! - result.drivers[0].prevValue), "+0.00%;-0.00%");
  const cdE = line("Δ Electronics share", f(`${shareCell.electronics}-G${totRow + 14}`, result.values[10]! - result.drivers[1].prevValue), "+0.00%;-0.00%");
  const cPrevTot = line(`Total Shipments ${labelMonth(result.prevMonth)} (Mn)`, result.total / (1 + result.growth), "0.000");
  const cGrowth = line("Demand jump (MoM total)", f(`${cTotal}/${cPrevTot}-1`, result.growth), "0.0%");
  const b = result.calibration.bucket;
  const sy = result.trends.seasonal.years.map((y) => labelMonth(y.month)).join(", ");
  const cS1 = line("<3 kg response to Δ Fashion", b.small[0], "0.000", "Calibrated on all stored month-on-month changes");
  const cS2 = line("<3 kg response to Δ Electronics", b.small[1], "0.000");
  const cS3 = line("<3 kg seasonal response to demand jump", result.trends.seasonal.small, "0.000", `Same calendar month: ${sy}`);
  const cM1 = line("3–5 kg response to Δ Fashion", b.mid[0], "0.000");
  const cM2 = line("3–5 kg response to Δ Electronics", b.mid[1], "0.000");
  const cM3 = line("3–5 kg seasonal response to demand jump", result.trends.seasonal.mid, "0.000");
  const cSp = line(`<3 kg ${labelMonth(result.prevMonth)}`, result.buckets.prev[0], "0.00%");
  const cMp = line(`3–5 kg ${labelMonth(result.prevMonth)}`, result.buckets.prev[1], "0.00%");
  const cS = line(`<3 kg ${mon}`, f(`${cSp}+${cS1}*${cdF}+${cS2}*${cdE}+${cS3}*${cGrowth}`, result.buckets.small), "0.00%");
  const cM = line(`3–5 kg ${mon}`, f(`${cMp}+${cM1}*${cdF}+${cM2}*${cdE}+${cM3}*${cGrowth}`, result.buckets.mid), "0.00%");
  const cL = line(`>5 kg ${mon}`, f(`1-${cS}-${cM}`, result.buckets.large), "0.00%");
  blue(cPrevTot, cS1, cS2, cS3, cM1, cM2, cM3, cSp, cMp);
  s++;
  step("Step 4 — Air, COD, revenue per shipment and yields");
  const cAirP = line(`Air ${labelMonth(result.prevMonth)}`, result.air.prev, "0.00%");
  const cAirT = line("Air 12-month trend (per month)", result.air.trend, "+0.000%;-0.000%");
  const cNorm = line("Normal monthly growth (12-month average)", result.trends.normalGrowth, "0.0%");
  const cAirK = line("Air uplift per 10% surge above normal (pp)", result.air.perSurge, "0.00", "Assumption — editable in the portal");
  const cAir = line(`Air ${mon}`, f(`${cAirP}+${cAirT}+${cAirK}/100*MAX(0,${cGrowth}-${cNorm})/0.1`, result.air.value), "0.00%");
  const cCodP = line(`COD ${labelMonth(result.prevMonth)}`, result.cod.prev, "0.00%");
  const cCodT = line("COD 12-month trend (per month, capped at 0)", result.cod.trend, "+0.000%;-0.000%");
  const cCod = line(`COD ${mon}`, f(`${cCodP}+${cCodT}`, result.cod.value), "0.00%");
  const pr = result.pricing;
  const cY1 = line(`Yield <3 kg ${labelMonth(result.prevMonth)}`, pr.prevYields[0], "0.00");
  const cY2 = line(`Yield 3–5 kg ${labelMonth(result.prevMonth)}`, pr.prevYields[1], "0.00");
  const cY3 = line(`Yield >5 kg ${labelMonth(result.prevMonth)}`, pr.prevYields[2], "0.00");
  const cMixY = line("Prev yields at the new weight mix", f(`${cY1}*${cS}+${cY2}*${cM}+${cY3}*${cL}`, pr.mixAtPrevYields), "0.00");
  const cDrift = line("Price trend (median MoM, last 6 months)", result.trends.rpsDrift, "+0.00%;-0.00%");
  const cAnchor = line(
    `Revenue per shipment anchor (${pr.anchorLabel})`,
    pr.anchorRps,
    "0.00",
    result.alignment ? `₹${Math.round(result.alignment.revenueCr)} Cr ÷ ${result.alignment.shipments.toFixed(1)} Mn shipments` : "",
  );
  const cMixR = line("Weight-mix effect (prev yields: new mix ÷ prev mix)", pr.mixRatio, "0.0000");
  line("Suggested revenue per shipment", f(`${cAnchor}*${cMixR}*(1+${cDrift})`, pr.suggestedRps), "0.00");
  calc.getCell(cAnchor).font = { color: { argb: "FF1F4E9A" } };
  const cRps = line(`Revenue per shipment ${mon} (INPUT)`, pr.rps, "0.00", pr.rpsIsOverride ? "Entered in the portal" : "Suggested value used");
  calc.getCell(cRps).fill = { type: "pattern", pattern: "solid", fgColor: { argb: SOFT } };
  const cK = line("Yield scale", f(`${cRps}/${cMixY}`, pr.scale), "0.0000");
  line(`Yield <3 kg ${mon}`, f(`${cY1}*${cK}`, pr.yields[0]), "0.00");
  line(`Yield 3–5 kg ${mon}`, f(`${cY2}*${cK}`, pr.yields[1]), "0.00");
  line(`Yield >5 kg ${mon}`, f(`${cY3}*${cK}`, pr.yields[2]), "0.00");
  blue(cAirP, cAirT, cNorm, cAirK, cCodP, cCodT, cY1, cY2, cY3, cDrift, cRps);
  s++;
  step("Calibration window");
  calc.getCell(s++, 1).value = `Category β: last ${result.calibration.categoryWindow.length} stored months (${result.calibration.categoryWindow.map(labelMonth).join(", ")}), regression through origin, floored at 0.`;
  calc.getCell(s++, 1).value = `Raw β → ${result.calibration.betas.map((x) => `${x.label} ${x.rawBeta.toFixed(3)} (corr ${x.corr.toFixed(2)})`).join(" · ")}`;
  calc.getCell(s++, 1).value = `Conversion factor history → ${result.calibration.factorHistory.map((x) => `${labelMonth(x.month)} ${(x.factor * 100).toFixed(1)}%`).join(" · ")}`;
  calc.getColumn(1).width = 34;
  calc.getColumn(2).width = 14;
  for (let c = 3; c <= 15; c++) calc.getColumn(c).width = 14;

  /* ---------------- Delhivery tab in master format ---------------- */
  ["par_id", "parameter_name", "parent_parameter", "unit"].forEach((h, i) => {
    const cell = master.getCell(1, i + 1);
    cell.value = h;
    cell.font = { name: "Calibri", size: 11, bold: true };
  });
  const months: string[] = [];
  for (let m = "2019-01"; m < result.month; m = shiftMonth(m, 1)) months.push(m);
  const tc = monthCol(result.month);
  const T = colLetter(tc);
  const P = colLetter(tc - 1);
  for (const m of months) header(master.getCell(1, monthCol(m)));
  master.getCell(1, tc).value = mon;
  header(master.getCell(1, tc), COPPER);
  for (const m of months) master.getCell(1, monthCol(m)).value = masterLabel(m);

  const formulas: Record<number, string> = {
    2: `${P}2`, 3: `${P}3`, 12: ref(cAir), 38: ref(cCod), 18: ref(cRps),
    34: `${P}34*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    35: `${P}35*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    36: `${P}36*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    4: ref(cRto), 5: ref(cRvp), 22: ref(cTotal),
    6: ref(cS), 7: ref(cM), 8: `1-SUM(${T}6:${T}7)`,
    9: ref(shareCell.fashion), 10: ref(shareCell.electronics), 11: `1-SUM(${T}9:${T}10)`,
    13: `1-${T}12`,
    14: ref(shareCell.horizontal), 15: ref(shareCell.verticals), 16: ref(shareCell.d2c), 17: `1-SUM(${T}14:${T}16)`,
    19: `${T}18*${T}22/10`, 20: `${T}22-${T}21`, 21: `${T}5*${T}22`, 23: `${T}22/${T}30`,
    24: `${T}38*${T}22`, 25: `${T}22-${T}24`,
    30: `DAY(EOMONTH(DATE(RIGHT(${T}$1,2)+2000,MONTH(1&LEFT(${T}$1,3)),1),0))`,
    32: `(${T}18-1.2)*${T}20`, 39: `1-${T}38`, 41: `${T}43*${T}22/10`, 42: `${T}41-${T}19`,
    43: `SUMPRODUCT(${T}34:${T}36,${T}6:${T}8)`, 44: `${T}18`,
    45: `${T}$22*${T}6`, 46: `${T}$22*${T}7`, 47: `${T}$22*${T}8`,
  };
  for (const r of backend.master) {
    master.getCell(r.row, 1).value = r.parId ?? null;
    master.getCell(r.row, 2).value = r.name;
    master.getCell(r.row, 3).value = r.parent ?? null;
    master.getCell(r.row, 4).value = r.unit ?? null;
    const fmt = r.format === "General" ? (r.unit === "%" ? "0.00%" : "General") : r.format;
    for (const m of months) {
      const v = history.master(r.row, m);
      if (v == null) continue;
      const cell = master.getCell(r.row, monthCol(m));
      cell.value = v;
      cell.numFmt = fmt;
      cell.alignment = { horizontal: "center" };
    }
    const cell = master.getCell(r.row, tc);
    const value = result.values[r.row];
    if (formulas[r.row] && value != null) cell.value = f(formulas[r.row], value);
    cell.numFmt = fmt;
    cell.alignment = { horizontal: "center" };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: SOFT } };
    if (r.row === 22) {
      master.getRow(22).font = { bold: true };
    }
  }
  master.getCell("B43").font = { italic: true };
  master.getColumn(1).width = 8;
  master.getColumn(2).width = 58;
  master.getColumn(3).width = 30;
  master.getColumn(4).width = 9;
  for (let c = 5; c <= tc; c++) master.getColumn(c).width = 10.5;
  const note = master.getCell(1, tc + 2);
  note.value = `${mon} sits in column ${T}, the same position as the master file. Shaded cells are live formulas on '${calcName}'.`;
  note.font = { italic: true, size: 9, color: { argb: "FF6F675E" } };

  /* ---------------- Expert history (backend) ---------------- */
  const eh = wb.addWorksheet("Expert history", { views: [{ state: "frozen", xSplit: 1, ySplit: 3 }] });
  title(eh, "Delhivery Expert totals by client (raw shipments)", `Backend history from ${backend.source.history}; ${mon} from the uploaded Expert file.`);
  const expMonths = Object.keys(history.expert).filter((m) => m <= result.month).sort();
  header(eh.getCell(3, 1));
  eh.getCell(3, 1).value = "Client";
  expMonths.forEach((m, i) => {
    const c = eh.getCell(3, i + 2);
    c.value = labelMonth(m);
    header(c, m === result.month ? COPPER : NAVY);
  });
  const allClients = Array.from(new Set(expMonths.flatMap((m) => Object.keys(history.expert[m]))));
  allClients.forEach((name, i) => {
    const r = 4 + i;
    eh.getCell(r, 1).value = CLIENT_LABEL[name] ?? name;
    expMonths.forEach((m, j) => {
      const v = history.expert[m][name]?.total;
      const c = eh.getCell(r, j + 2);
      c.value = v ?? null;
      c.numFmt = "#,##0";
    });
  });
  const ehTot = 4 + allClients.length;
  eh.getCell(ehTot, 1).value = "Total";
  expMonths.forEach((_, j) => {
    const L = colLetter(j + 2);
    eh.getCell(ehTot, j + 2).value = { formula: `SUM(${L}4:${L}${ehTot - 1})` };
    eh.getCell(ehTot, j + 2).numFmt = "#,##0";
  });
  eh.getRow(ehTot).font = { bold: true };
  eh.getColumn(1).width = 18;
  for (let c = 2; c <= expMonths.length + 1; c++) eh.getColumn(c).width = 12;

  /* ---------------- Validation ---------------- */
  const va = wb.addWorksheet("Validation");
  title(va, `Delhivery ${mon} — validation against history`);
  ["Status", "Check", "Detail"].forEach((h, i) => header(va.getCell(3, i + 1)));
  result.checks.forEach((c, i) => {
    va.getCell(4 + i, 1).value = c.level === "ok" ? "OK" : c.level === "warn" ? "Review" : "Blocked";
    va.getCell(4 + i, 1).font = { bold: true, color: { argb: c.level === "ok" ? "FF1E6B48" : c.level === "warn" ? COPPER : "FF8E3B31" } };
    va.getCell(4 + i, 2).value = c.title;
    va.getCell(4 + i, 3).value = c.detail;
  });
  let tr = 6 + result.checks.length;
  ["Month", "Total Shipments (Mn)", "MoM", "YoY"].forEach((h, i) => header(va.getCell(tr, i + 1)));
  tr++;
  const tStart = tr;
  for (const t of result.trend) {
    va.getCell(tr, 1).value = labelMonth(t.month) + (t.month === result.month ? " (generated)" : t.generated ? " (generated)" : "");
    va.getCell(tr, 2).value = t.total;
    va.getCell(tr, 2).numFmt = "0.00";
    if (tr > tStart) va.getCell(tr, 3).value = { formula: `IFERROR(B${tr}/B${tr - 1}-1,"")` };
    va.getCell(tr, 3).numFmt = "0.0%";
    const ya = history.master(22, shiftMonth(t.month, -12));
    if (ya) va.getCell(tr, 4).value = { formula: `B${tr}/${ya}-1` };
    va.getCell(tr, 4).numFmt = "0.0%";
    tr++;
  }
  va.getColumn(1).width = 18;
  va.getColumn(2).width = 34;
  va.getColumn(3).width = 90;
  for (const sheet of [calc, eh, va]) {
    sheet.eachRow((row) => row.eachCell((cell) => {
      if (!cell.border) cell.border = { bottom: { style: "hair", color: { argb: LINE } } };
    }));
  }

  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `Delhivery_Output_${mon.replace("'", "")}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}
