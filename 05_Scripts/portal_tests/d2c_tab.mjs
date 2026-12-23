import { chromium } from "playwright";
const url = "http://127.0.0.1:5180/";
for (let i = 0; i < 90; i++) { try { const r = await fetch(url); if (r.ok) break; } catch {} await new Promise((r) => setTimeout(r, 1000)); }
const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 1440, height: 1000 } });
const errors = [];
page.on("pageerror", (e) => errors.push(String(e)));
page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
await page.goto(url, { waitUntil: "load", timeout: 120000 }); await page.getByRole("button", { name: "D2C Analysis" }).waitFor({ timeout: 120000 });
await page.getByRole("button", { name: "D2C Analysis" }).click();
const frame = page.frameLocator('iframe[title="D2C Analysis"]');
await frame.locator("#kpis .kpi").first().waitFor({ timeout: 30000 });
const f = page.frames().find((x) => x.url().includes("/d2c/"));
f.on?.("console", () => {});
const info = await f.evaluate(() => ({
  months: DATA.months, label: document.getElementById("srcLabel").textContent,
  periods: [...document.querySelectorAll("#period option")].map((o) => o.textContent),
}));
await page.screenshot({ path: "05_Scripts/portal_tests/d2c_tab_q.png" });
await f.click('#ptype button[data-v="M"]');
await page.waitForTimeout(800);
const periodsM = await f.evaluate(() => [...document.querySelectorAll("#period option")].map((o) => o.textContent));
await page.screenshot({ path: "05_Scripts/portal_tests/d2c_tab_m.png" });
console.log(JSON.stringify({ info, periodsM, errors: errors.slice(0, 8) }, null, 1));
await browser.close();
