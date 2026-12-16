// Prints each chapter, and the whole report, to PDF from the built site:
// dist/files/<number>-<slug>.pdf and dist/files/rightmove-valuation.pdf.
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
