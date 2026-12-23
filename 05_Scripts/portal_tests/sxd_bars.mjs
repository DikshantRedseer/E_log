import { chromium } from "playwright";
const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1360, height: 900 } });
await p.goto("http://127.0.0.1:5180/", { waitUntil: "networkidle" });
await p.getByRole("button", { name: "Supply × Demand" }).click(); await p.waitForTimeout(2000);
const card = p.locator("h3", { hasText: "How each platform splits its parcels" }).locator("xpath=ancestor::div[contains(@class,'rounded-lg')][1]");
await card.screenshot({ path: "05_Scripts/portal_tests/sxd_bars.png" }); await b.close();
