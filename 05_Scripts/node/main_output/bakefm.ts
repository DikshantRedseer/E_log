import fs from "node:fs";
import { readFinalMaster, MASTER_TABS } from "@/lib/players/finalMaster";
const b = fs.readFileSync("public/templates/eLogistics_Master.xlsx");
const s = readFinalMaster(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength), MASTER_TABS as any);
const out: any = {};
for (const [k, v] of Object.entries(s)) {
  const values: any = {};
  for (const [r, mv] of Object.entries(v.values)) { const keep = Object.fromEntries(Object.entries(mv as any).filter(([m]) => m >= "2025-01")); if (Object.keys(keep).length) values[r] = keep; }
  out[k] = { months: v.months.filter((m) => m >= "2025-01"), values };
  console.log(k.padEnd(18), v.months.slice(-2).join(","), "row total Oct/Nov:", [2, 20, 22].map(r => (v.values as any)[r]?.["2026-10"] != null ? `r${r} ${(v.values as any)[r]["2026-10"].toFixed(3)}/${(v.values as any)[r]["2026-11"]?.toFixed?.(3) ?? "-"}` : "").filter(Boolean).join(" "));
}
fs.writeFileSync("src/data/master_final.json", JSON.stringify({ source: "eLogistics_Mastersheet_Final_AJ VF (1).xlsx (Oct'26 final) + Delhivery Nov26 + Xpressbees Nov26 (1) tabs", sheets: out }));
