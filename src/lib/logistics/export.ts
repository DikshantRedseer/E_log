import * as XLSX from "xlsx";
import type { MonthRun } from "./engine";
import { labelMonth, model, THREE_PL } from "./model";

function activateFormulas(ws: XLSX.WorkSheet) {
  const ref = ws["!ref"];
  if (!ref) return ws;
  const range = XLSX.utils.decode_range(ref);
  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (cell && typeof cell.v === "string" && cell.v.startsWith("=")) {
        ws[addr] = { t: "n", f: cell.v.slice(1) };
      }
    }
  }
  return ws;
}

function num(value: number | null | undefined): number | "" {
  return value == null || Number.isNaN(value) ? "" : Number(value.toFixed(6));
}

export function downloadMaster(run: MonthRun | null, month: string) {
  const wb = XLSX.utils.book_new();

  const auditRows: (string | number)[][] = [
    ["Cartway e-logistics master"],
    ["Month", labelMonth(month)],
    ["Generated", new Date().toISOString()],
    [],
    ["Field", "Detail"],
  ];
  if (run) {
    for (const line of run.audit) auditRows.push([line.field, line.detail]);
    auditRows.push([]);
    auditRows.push(["Flag", "Level"]);
    for (const flag of run.flags) auditRows.push([flag.text, flag.level]);
  } else {
    auditRows.push(["Source", "Historical master model. No staged month is overlaid."]);
  }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(auditRows), "Audit");

  const histHeader = ["Month", "Actual", "Demand other teams", "MoM actual", "Actual / demand other"];
  const hist: (string | number)[][] = [histHeader];
  const months = Object.keys(model.shipmentNumber.actual).sort();
  months.forEach((key, i) => {
    const row = i + 2;
    hist.push([
      labelMonth(key),
      num(model.shipmentNumber.actual[key]),
      num(model.shipmentNumber.demandOther[key]),
      i === 0 ? "" : `=IF(B${row - 1}=0,"",B${row}/B${row - 1}-1)`,
      `=IF(C${row}=0,"",B${row}/C${row})`,
    ]);
  });
  if (run) {
    const row = hist.length + 1;
    hist.push([
      labelMonth(run.month) + " staged",
      num(run.actual),
      num(run.demandOther),
      `=IF(B${row - 1}=0,"",B${row}/B${row - 1}-1)`,
      `=IF(C${row}=0,"",B${row}/C${row})`,
    ]);
  }
  const shipSheet = activateFormulas(XLSX.utils.aoa_to_sheet(hist));
  XLSX.utils.book_append_sheet(wb, shipSheet, "Shipment Number");

  if (run) {
    const header = [
      "Player",
      "Sector",
      "Gross GMV INR Cr",
      "AOV INR",
      "ASP INR",
      "Cancellation",
      "RVP",
      "O2S",
      "U2R",
      "Shipped orders Mn",
      "Forward Mn",
      "Reverse Mn",
      "Total shipments Mn",
      "Notes",
    ];
    const rows: (string | number)[][] = [header];
    run.companies.forEach((c, idx) => {
      const r = idx + 2;
      rows.push([
        c.name,
        c.sector ?? "",
        num(c.gmvCr),
        num(c.aovInr),
        num(c.aspInr),
        num(c.cancel),
        num(c.rvp),
        num(c.o2s),
        c.u2r,
        `=IF(OR(C${r}="",D${r}="",F${r}=""),"",C${r}*(1-F${r})/D${r}*10)`,
        `=IF(OR(J${r}="",H${r}=""),"",J${r}*H${r})`,
        `=IF(OR(C${r}="",F${r}="",G${r}="",E${r}="",E${r}=0),"",C${r}*(1-F${r})*G${r}/E${r}*10/I${r})`,
        `=IF(OR(K${r}="",L${r}=""),"",K${r}+L${r})`,
        c.notes.join(" "),
      ]);
    });
    const totalRow = run.companies.length + 2;
    rows.push([
      "Demand — other teams",
      "",
      "",
      "",
      "",
      "",
      "",
      "",
      "",
      "",
      "",
      "",
      `=SUM(M2:M${totalRow - 1})`,
      "Row 5 equivalent. Players without a total are blank, not zero.",
    ]);
    XLSX.utils.book_append_sheet(wb, activateFormulas(XLSX.utils.aoa_to_sheet(rows)), "Demand Players");

    const supply: (string | number)[][] = [
      ["Supply side", labelMonth(run.month)],
      [],
      ["Demand actual", num(run.actual), run.actualOrigin],
      ["Demand — other teams", num(run.demandOther), "computed"],
      [],
      ["Captive share", "Share", "Volume Mn", "Formula"],
      ["Ekart (Flipkart + Myntra)", run.captive.ekart, num(run.ekartVol), "=(Flipkart+Myntra)*share"],
      ["ATS (Amazon)", run.captive.ats, num(run.atsVol), "=Amazon*share"],
      ["Valmo (Meesho)", run.captive.valmo, num(run.valmoVol), "=Meesho*share"],
      [],
      ["Player", "Shipments Mn", "Origin"],
    ];
    for (const name of THREE_PL) {
      supply.push([name, num(run.supply[name].value), run.supply[name].origin]);
    }
    supply.push(["Ekart", num(run.ekartVol), "computed captive"]);
    supply.push(["ATS", num(run.atsVol), "computed captive"]);
    supply.push(["Valmo", num(run.valmoVol), "computed captive"]);
    supply.push(["Ecom Express", run.ecom, "held at zero unless restored"]);
    const supplyStart = 12;
    const supplyEnd = supplyStart + THREE_PL.length + 3;
    supply.push(["Supply total", `=SUM(B${supplyStart}:B${supplyEnd})`, run.supplyComplete ? "complete" : "partial"]);
    const totalLine = supply.length;
    supply.push(["Deviation Mn", `=IF(OR(B3="",B${totalLine}=""),"",B${totalLine}-B3)`, "Supply total − actual"]);
    supply.push([
      "Deviation %",
      `=IF(OR(B3="",B3=0,B${totalLine + 1}=""),"",ABS(B${totalLine + 1})/B3)`,
      "Target band 0% to 0.5%. Expert cells are not forced.",
    ]);
    supply.push(["Unallocated non-captive", num(run.unallocated), "Left open on purpose"]);
    supply.push(["RSC Delhivery", "", "Pending methodology"]);
    supply.push(["RSC Xpressbees", "", "Pending methodology"]);
    XLSX.utils.book_append_sheet(wb, activateFormulas(XLSX.utils.aoa_to_sheet(supply)), "Supply");

    if (run.sectorGT || run.sectorSU) {
      const names = Array.from(
        new Set([...Object.keys(run.sectorGT ?? {}), ...Object.keys(run.sectorSU ?? {})]),
      );
      const sector = [["Sector", "Gross transactions Mn", "Shipped units Mn"], ...names.map((n) => [n, num(run.sectorGT?.[n]), num(run.sectorSU?.[n])])];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sector), "Sector");
    }
  }

  const history: (string | number)[][] = [
    ["Month", "Demand actual", "Supply total", "Deviation Mn", "Delhivery", "Xpressbees", "Shadowfax", "Blue Dart", "Ekart", "ATS", "Valmo"],
  ];
  for (const key of model.months) {
    history.push([
      labelMonth(key),
      num(model.series["Demand total"]?.[key]),
      num(model.series["Supply total"]?.[key]),
      num(model.series.Deviation?.[key]),
      num(model.series.Delhivery?.[key]),
      num(model.series.Xpressbees?.[key]),
      num(model.series.Shadowfax?.[key]),
      num(model.series["Blue Dart"]?.[key]),
      num(model.series.Ekart?.[key]),
      num(model.series.ATS?.[key]),
      num(model.series.Valmo?.[key]),
    ]);
  }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(history), "History");

  XLSX.writeFile(wb, `cartway-elogistics-${month}.xlsx`);
}
