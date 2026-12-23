import { chromium } from "playwright";

const url = "http://127.0.0.1:5180/";
for (let i = 0; i < 60; i++) {
  try {
    const r = await fetch(url);
    if (r.ok) break;
  } catch {}
  await new Promise((r) => setTimeout(r, 1000));
}
const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 1360, height: 900 } });
const errors = [];
page.on("pageerror", (e) => errors.push(String(e)));
page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
await page.goto(url, { waitUntil: "networkidle" });
await page.getByRole("button", { name: "Supply × Demand" }).click();
await page.waitForTimeout(2500);
await page.screenshot({ path: "05_Scripts/portal_tests/sxd_full.png", fullPage: true });
await page.selectOption("select >> nth=1", "2025-12").catch(() => {});
await page.waitForTimeout(1200);
await page.screenshot({ path: "05_Scripts/portal_tests/sxd_dec.png", fullPage: false });
console.log(JSON.stringify({ errors: errors.slice(0, 10) }));
await browser.close();
