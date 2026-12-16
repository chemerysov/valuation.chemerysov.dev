// Moves through the site as a reader would: the chapter menu, a chapter, the
// next one and back, hovering each kind of chart on the way, then a chapter
// without JavaScript. Prints what it found; node test/flow.mjs [engine]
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

// The chapter menu, then the first chapter through the router.
await page.getByRole("button", { name: "Chapters" }).click();
await page.locator("#chapters").getByRole("link", { name: /The company and its market/ }).click();
await page.waitForURL("**/chapters/company/");
await page.waitForTimeout(900);
out.company = await page.locator("h1").textContent();
out.menuClosed = !(await page.locator("#chapters").evaluate((d) => d.matches(":popover-open")));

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

// Next chapter, through the link at the end, then back.
await page.locator(".chapter-nav a").last().click();
await page.waitForURL("**/chapters/revenue/");
await page.waitForTimeout(900);
out.revenue = await page.locator("h1").textContent();
out.revealed = await page.evaluate(async () => {
	const fig = document.querySelector("#fig-2-1");
	fig.scrollIntoView();
	await new Promise((r) => setTimeout(r, 1200));
	return fig.querySelector("[data-viz]").classList.contains("is-in");
});
await page.goBack();
await page.waitForURL("**/chapters/company/");
await page.waitForTimeout(900);
out.back = await page.locator("h1").textContent();

// The other kinds of chart.
for (const [name, path, selector] of [
	["stepsTip", "/chapters/cash/", "#fig-4-1 .wide rect.m >> nth=1"],
	["scatterTip", "/chapters/peers/", "#fig-8-1 .wide g[data-tip] >> nth=2"],
	["leadersTip", "/chapters/costs/", "#fig-3-2 .wide g.market >> nth=1"],
	["bridgeTip", "/chapters/claims-and-bids/", "#fig-9-2 .wide rect.m >> nth=4"],
]) {
	await page.goto(`${base}${path}`, { waitUntil: "networkidle" });
	out[name] = await hover(selector);
}
await page.close();

// Without JavaScript every mark shows at once.
const ctx = await browser.newContext({ javaScriptEnabled: false, viewport: { width: 1440, height: 900 } });
const plain = await ctx.newPage();
await plain.goto(`${base}/chapters/dcf/`, { waitUntil: "networkidle" });
out.noJsHidden = await plain.evaluate(
	() => [...document.querySelectorAll(".viz .wide .m, .viz .wide .ln")].filter((e) => getComputedStyle(e).opacity === "0" || getComputedStyle(e).visibility === "hidden").length,
);
await ctx.close();

console.log(JSON.stringify(out, null, 1));
await browser.close();
own?.close();
