import { chromium } from "playwright";
const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1400, height: 1000 } }); const p = await ctx.newPage();
const errs = []; p.on("pageerror", (e) => errs.push(e.message)); p.on("console", (m) => m.type() === "error" && errs.push(m.text()));
await p.goto("http://127.0.0.1:5180/", { waitUntil: "networkidle", timeout: 240000 });
await p.waitForTimeout(1500);
await p.locator('input[type=file][accept=".xlsx,.xlsm,.xls"]').first().setInputFiles("01_Inputs/Monthly Input - Elogistics data format/Elogistics data format - Nov26.xlsx");
await p.waitForTimeout(4000);
const useCalc = p.getByRole("button", { name: /Use calculated total/ });
if (await useCalc.count()) { await useCalc.first().click(); await p.waitForTimeout(1500); }
const lines = (await p.locator("body").innerText()).split("\n");
console.log(lines.filter((l) => /finalised|Meesho|Flipkart|Shadowfax|Supply − Demand|built-in master/.test(l)).slice(0, 25).join("\n"));
await p.screenshot({ path: "05_Scripts/portal_tests/finalnov.png", fullPage: false });
console.log("errors", errs.slice(0, 5)); await b.close();
