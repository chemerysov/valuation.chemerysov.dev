// Hover a bar, focus one with the keyboard and hover a step of the explanation;
// screenshots of each: node test/interact.mjs page [engine]
import { chromium, firefox, webkit } from "playwright";
import { serve } from "../tools/serve.mjs";

// The built site, on a port of its own; BASE names another address instead.
const own = process.env.BASE ? null : await serve();
const base = process.env.BASE ?? own.url;
const [p = "/", engine = "chromium"] = process.argv.slice(2);
const b = await { chromium, firefox, webkit }[engine].launch();
const page = await b.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1 });
await page.goto(`${base}${p}`, { waitUntil: "networkidle" });
const bridge = page.locator(".viz-bridge");
await bridge.scrollIntoViewIfNeeded();
await page.waitForTimeout(1600);
const bar = page.locator('.viz-bridge .wide [data-step="newman"] rect');
await bar.hover();
const tip = await page.locator(".tip").textContent();
const visible = await page.locator(".tip").isVisible();
await page.screenshot({ path: `test/shots/hover${p.replaceAll("/", "_")}-${engine}.png` });
await page.locator("[data-steps]").nth(1).hover();
await page.waitForTimeout(400);
const lit = await page.locator(".viz-bridge .wide .step.is-lit").evaluateAll((els) => els.map((e) => e.getAttribute("data-step")));
await page.locator(".viz-bridge").screenshot({ path: `test/shots/linked${p.replaceAll("/", "_")}-${engine}.png` });
await page.mouse.move(5, 5);
await page.locator('.viz-bridge .wide [data-step="bear"] rect').focus();
const focusTip = await page.locator(".tip").textContent();
console.log(JSON.stringify({ p, engine, visible, tip, lit, focusTip }));
await b.close();
own?.close();
