import fs from "node:fs";
import { parseDemandFile } from "@/lib/logistics/parse";
import { runAllPlayers } from "@/lib/allplayers/engine";
const M = "2026-10";
const file = "01_Inputs/Monthly Input - Elogistics data format/Elogistics data format- Oct'26 (1).xlsx";
const b = fs.readFileSync(file);
const p = parseDemandFile(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength), file);
const r = runAllPlayers({ inputMonth: M, players: p.players, actualTotalShipments: null, demandPlayerShipments: {}, delhivery: 1, xpressbees: 1, festiveMonth: M, gapTarget: 0.1, actualOverride: null, overrides: {} });
const all = JSON.parse(fs.readFileSync("src/data/allplayers.json", "utf8"));
let n = 0;
for (const c of r.companies) {
  const s = all.companies.find((x: any) => x.name === c.name).series;
  if (c.method === "stored") continue;
  if (c.method === "input" && c.fwd != null) {
    Object.assign(s.gmv, { [M]: c.gmv! / 1000 }); s.aov[M] = c.aov! / 1000; s.asp[M] = c.asp! / 1000; s.cancel[M] = c.cancel!;
    s.rvp[M] = c.rvp ?? 0; s.o2s[M] = c.o2s!; s.u2r[M] = c.u2r!; s.fwd[M] = c.fwd; s.rev[M] = c.rev ?? 0;
  } else if (c.gmv != null) s.gmv[M] = c.gmv / 1000;
  s.total[M] = c.inputTotal; n++;
}
if (!all.months.includes(M)) all.months.push(M);
all.source.octoberCompanies = "Elogistics data format- Oct'26 (1).xlsx (portal run, same Demand_Data formulas)";
fs.writeFileSync("src/data/allplayers.json", JSON.stringify(all));
console.log("companies with Oct'26 stored:", n, "bottom-up", r.bottomUpInput.toFixed(3));
