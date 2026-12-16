// Screenshot of one element: node test/part.mjs /path/ selector index width [engine]
import { chromium, firefox, webkit } from "playwright";
import { serve } from "../tools/serve.mjs";

// The built site, on a port of its own; BASE names another address instead.
const own = process.env.BASE ? null : await serve();
const base = process.env.BASE ?? own.url;
const [p, sel, idx = "0", width = "1440", engine = "chromium"] = process.argv.slice(2);
const tag = sel.replace(/[^a-z]/gi, "");
const b = await { chromium, firefox, webkit }[engine].launch();
const page = await b.newPage({ viewport: { width: Number(width), height: 900 }, deviceScaleFactor: 2, reducedMotion: "reduce" });
await page.goto(`${base}${p}`, { waitUntil: "networkidle" });
await page.evaluate(() => document.fonts.ready);
const el = page.locator(sel).nth(Number(idx));
await el.scrollIntoViewIfNeeded();
await el.screenshot({ path: `test/shots/part${p.replaceAll("/", "_")}-${tag}-${idx}-${width}-${engine}.png` });
console.log(`test/shots/part${p.replaceAll("/", "_")}-${tag}-${idx}-${width}-${engine}.png`);
await b.close();
own?.close();
