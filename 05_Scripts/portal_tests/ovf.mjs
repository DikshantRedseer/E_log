import { chromium } from "playwright";
const b = await chromium.launch(); const m = await b.newPage({ viewport: { width: 390, height: 844 } });
await m.goto("http://127.0.0.1:5180/d2c/index.html", { waitUntil: "load", timeout: 180000 }); await m.waitForTimeout(2000);
console.log(JSON.stringify(await m.evaluate(() => [...document.querySelectorAll("body *")].filter(e => e.getBoundingClientRect().right > 392 && !e.closest("#drawer,#kov,.tbl,.heat")).slice(0, 12).map(e => e.tagName + "." + e.className + "#" + e.id + " " + Math.round(e.getBoundingClientRect().right)))));
await b.close();
