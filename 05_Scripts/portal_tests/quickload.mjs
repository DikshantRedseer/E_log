import { chromium } from "playwright";
const b = await chromium.launch(); const p = await (await b.newContext()).newPage();
const errs = []; p.on("pageerror", (e) => errs.push(e.message)); p.on("console", (m) => m.type() === "error" && errs.push(m.text()));
await p.goto("http://127.0.0.1:5180/", { waitUntil: "networkidle", timeout: 600000 }); await p.waitForTimeout(2000);
console.log("title ok:", (await p.locator("body").innerText()).includes("INPUT FILE"), "errors", errs.slice(0, 3)); await b.close();
