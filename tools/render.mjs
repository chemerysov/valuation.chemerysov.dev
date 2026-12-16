// Renders files from the built site: each chapter, and the whole report, to
// PDF (dist/files/<number>-<slug>.pdf, dist/files/rightmove-valuation.pdf),
// the preview image that links to the site show (dist/og-image.png) and the
// icon for phones' home screens (dist/apple-touch-icon.png, 180 px, square,
// since iOS rounds the corners itself).
import { mkdir } from "node:fs/promises";
import { chromium } from "playwright";
import { serve } from "./serve.mjs";
import { chapters } from "../src/lib/chapters.ts";

const site = await serve("dist");
const browser = await chromium.launch();
const page = await browser.newPage();
await mkdir("dist/files", { recursive: true });

const jobs = [
	...chapters.map((c, i) => ({ path: `/chapters/${c.slug}/`, file: `${String(i + 1).padStart(2, "0")}-${c.slug}.pdf`, title: c.title })),
	{ path: "/report/", file: "rightmove-valuation.pdf", title: "Rightmove plc: an equity valuation" },
];

try {
	// bypassCSP for the style below, which the site's policy would refuse.
	const og = await browser.newPage({ viewport: { width: 1200, height: 630 }, deviceScaleFactor: 1, reducedMotion: "reduce", bypassCSP: true });
	await og.goto(site.url + "/", { waitUntil: "networkidle" });
	await og.evaluate(() => document.fonts.ready);
	// The row of facts under the hero would be cut by the image's edge.
	await og.addStyleTag({ content: ".titleblock { visibility: hidden }" });
	await og.screenshot({ path: "dist/og-image.png" });
	await og.close();
	console.log("dist/og-image.png");

	const icon = await browser.newPage({ viewport: { width: 180, height: 180 } });
	await icon.setContent(`<body style="margin:0"><img src="${site.url}/icon.svg" width="180" height="180" style="display:block"></body>`, { waitUntil: "load" });
	await icon.screenshot({ path: "dist/apple-touch-icon.png" });
	await icon.close();
	console.log("dist/apple-touch-icon.png");

	for (const job of jobs) {
		await page.goto(site.url + job.path, { waitUntil: "networkidle" });
		await page.emulateMedia({ media: "print" });
		// The page's own print handler opens the notes and settles the charts.
		await page.evaluate(async () => {
			window.dispatchEvent(new Event("beforeprint"));
			await document.fonts.ready;
		});
		await page.pdf({ path: `dist/files/${job.file}`, preferCSSPageSize: true, printBackground: true, tagged: true, outline: true });
		console.log(`dist/files/${job.file}`);
	}
} finally {
	await browser.close();
	site.close();
}
