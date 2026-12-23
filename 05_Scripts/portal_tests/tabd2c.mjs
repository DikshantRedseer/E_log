import { chromium } from "playwright";
const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1400, height: 1000 } });
await p.goto("http://127.0.0.1:5180/", { waitUntil: "networkidle", timeout: 240000 });
for (let i = 0; i < 5; i++) { await p.getByRole("button", { name: "D2C Analysis" }).click(); if (await p.locator("iframe[title='D2C Analysis']").count()) break; await p.waitForTimeout(2000); }
await p.waitForTimeout(6000);
const f = p.frameLocator("iframe[title='D2C Analysis']");
console.log(await f.locator("#srcLabel").textContent(), "| segment card:", (await f.locator("#segMix .hbar").count()));
await p.screenshot({ path: "05_Scripts/portal_tests/d2c_portal.png" });
await b.close();
