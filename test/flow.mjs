// Moves through the site as a reader would: the strip to the full report and
// back, a summary link to a section of the report, the phone menu, hovering
// each kind of chart on the way, then the report without JavaScript. Prints
// what it found; node test/flow.mjs [engine]
import { chromium, firefox, webkit } from "playwright";
import { serve } from "../tools/serve.mjs";

const own = process.env.BASE ? null : await serve();
const base = process.env.BASE ?? own.url;
const engine = process.argv[2] ?? "chromium";
const type = { chromium, firefox, webkit }[engine];
const browser = await type.launch();
const out = { engine, errors: [] };

const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
page.on("console", (m) => m.type() === "error" && out.errors.push(m.text()));
page.on("pageerror", (e) => out.errors.push(String(e)));
await page.goto(`${base}/`, { waitUntil: "networkidle" });
out.headline = await page.locator("#hero-title").textContent();

// The strip to the full report, through the router, and back.
await page.locator("[data-header]").getByRole("link", { name: "Full report" }).click();
await page.waitForURL("**/report/");
await page.waitForTimeout(900);
out.report = await page.locator("h1").first().textContent();
out.marked = await page.locator('[data-header] [aria-current="page"]').textContent();

const hover = async (selector) => {
	const el = page.locator(selector).first();
	await el.scrollIntoViewIfNeeded();
	await page.waitForTimeout(700);
	await el.hover({ force: true });
	await page.waitForTimeout(150);
	return (await page.locator(".tip").isVisible()) ? (await page.locator(".tip").textContent()).slice(0, 60) : null;
};
out.lineTip = await hover("#fig-1-3 .wide .col >> nth=5");
out.barTip = await hover("#fig-1-2 .wide rect.m >> nth=3");
out.stepsTip = await hover("#fig-4-1 .wide rect.m >> nth=1");
out.scatterTip = await hover("#fig-8-1 .wide g[data-tip] >> nth=2");
out.leadersTip = await hover("#fig-3-2 td.lost >> nth=0");
out.bridgeTip = await hover("#fig-9-2 .wide rect.m >> nth=4");
out.revealed = await page.evaluate(async () => {
	const fig = document.querySelector("#fig-2-1");
	fig.scrollIntoView();
	await new Promise((r) => setTimeout(r, 1200));
	return fig.querySelector("[data-viz]").classList.contains("is-in");
});
await page.goBack();
await page.waitForURL(`${base}/`);
// The sheet drawn across takes about a second; a click before it has gone is
// not followed.
await page.waitForTimeout(1600);
out.back = await page.locator("#hero-title").textContent();

// A link from the summary to a section of the report lands on its opening.
await page.locator("a.read").first().click();
await page.waitForURL("**/report/#revenue-pricing");
await page.waitForTimeout(900);
out.landed = await page.evaluate(() => Math.round(document.getElementById("revenue-pricing").getBoundingClientRect().top));
out.strip = await page.locator("[data-now]").textContent();
await page.close();

// The phone menu.
const phone = await browser.newPage({ viewport: { width: 390, height: 844 } });
phone.on("pageerror", (e) => out.errors.push(String(e)));
await phone.goto(`${base}/`, { waitUntil: "networkidle" });
await phone.getByRole("button", { name: "Menu" }).click();
await phone.waitForTimeout(500);
out.menuOpen = await phone.locator("#menu").evaluate((d) => d.matches(":popover-open"));
await phone.locator("#menu").getByRole("link", { name: /Download/ }).click();
await phone.waitForURL("**/download/");
await phone.waitForTimeout(900);
out.download = await phone.locator("h1").first().textContent();
out.menuClosed = !(await phone.locator("#menu").evaluate((d) => d.matches(":popover-open")));
await phone.close();

// Without JavaScript every mark shows at once.
const ctx = await browser.newContext({ javaScriptEnabled: false, viewport: { width: 1440, height: 900 } });
const plain = await ctx.newPage();
await plain.goto(`${base}/report/`, { waitUntil: "networkidle" });
out.noJsHidden = await plain.evaluate(
	() => [...document.querySelectorAll(".viz .wide .m, .viz .wide .ln")].filter((e) => getComputedStyle(e).opacity === "0" || getComputedStyle(e).visibility === "hidden").length,
);
// The list of sections still opens, from a strip that names no section.
await plain.evaluate(() => document.getElementById("costs").scrollIntoView());
const open = await plain.locator(".section-open").boundingBox();
await plain.mouse.click(open.x + 60, open.y + open.height / 2);
await plain.waitForTimeout(500);
out.noJsList = await plain.locator("#sections").isVisible();
await ctx.close();

console.log(JSON.stringify(out, null, 1));
await browser.close();
own?.close();
