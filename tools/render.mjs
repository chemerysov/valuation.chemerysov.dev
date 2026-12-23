// Renders files from the built site: the full report to PDF
// (dist/files/rightmove-valuation.pdf), the preview image that links to the site show (dist/og-image.png) and the
// icon for phones' home screens (dist/apple-touch-icon.png, 180 px, square,
// since iOS rounds the corners itself).
import { mkdir } from "node:fs/promises";
import { chromium } from "playwright";
import { serve } from "./serve.mjs";

const site = await serve("dist");
const browser = await chromium.launch();
const page = await browser.newPage();
await mkdir("dist/files", { recursive: true });

const jobs = [{ path: "/report/", file: "rightmove-valuation.pdf" }];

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
		const print = () => page.pdf({ preferCSSPageSize: true, printBackground: true, tagged: true, outline: true });
		const pages = (pdf) => (pdf.toString("latin1").match(/\/Type\s*\/Page[^s]/g) ?? []).length;
		// The page each part starts on, for the contents: every part opens a new
		// page, so it is one more than the pages of all that comes before it,
		// counted by printing each part on its own.
		const parts = await page.evaluate(() => [...document.querySelectorAll("main > section, [data-chapter]")].map((el) => el.id || el.querySelector("[id]")?.id || ""));
		const only = (k) =>
			page.evaluate((k) => {
				[...document.querySelectorAll("main > section, [data-chapter]")].forEach((el, i) => el.style.setProperty("display", k < 0 || i === k ? "" : "none", k < 0 || i === k ? "" : "important"));
			}, k);
		const starts = {};
		let at = 1;
		for (let k = 0; k < parts.length; k++) {
			starts[parts[k]] = at;
			if (k + 1 < parts.length) {
				await only(k);
				at += pages(await print());
			}
		}
		await only(-1);
		// A place inside a part: the page of the part, then of each heading in it.
		await page.evaluate((starts) => {
			for (const el of document.querySelectorAll("[data-page-of]")) {
				const id = el.getAttribute("data-page-of");
				const part = document.getElementById(id)?.closest("main > section, [data-chapter]");
				const key = part ? part.id || part.querySelector("[id]")?.id : "";
				if (starts[id] ?? starts[key]) el.textContent = String(starts[id] ?? starts[key]);
			}
		}, starts);
		const pdf = await print();
		const { writeFile } = await import("node:fs/promises");
		await writeFile(`dist/files/${job.file}`, pdf);
		console.log(`dist/files/${job.file}, ${pages(pdf)} pages`);
	}
} finally {
	await browser.close();
	site.close();
}
