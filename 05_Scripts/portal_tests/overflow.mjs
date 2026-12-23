import { chromium } from "playwright";
const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 390, height: 844 } });
await page.goto("http://127.0.0.1:5180/", { waitUntil: "networkidle" });
await page.getByRole("button", { name: "Supply × Demand" }).click();
await page.waitForTimeout(1500);
const r = await page.evaluate(() => {
  const W = window.innerWidth; const out = [];
  for (const el of document.querySelectorAll("body *")) { const b = el.getBoundingClientRect(); if (b.right > W + 1 && b.width > 0) { let p = el.parentElement, clipped = false; while (p) { const s = getComputedStyle(p); if (/(auto|scroll|hidden)/.test(s.overflowX)) { clipped = true; break; } p = p.parentElement; } if (!clipped) out.push(el.tagName + "." + String(el.className).slice(0, 60) + " " + Math.round(b.right)); } }
  return out.slice(0, 12);
});
console.log(r.join("\n"));
await browser.close();
