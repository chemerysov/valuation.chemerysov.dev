// Chart text that collides: in every chart of the build's pages, at phone,
// tablet and computer widths, the pairs of labels whose boxes overlap and the
// labels and marks that leave their drawing.
//   node test/overlap.mjs [page ...]
import { chromium } from "playwright";
import { serve } from "../tools/serve.mjs";

const own = process.env.BASE ? null : await serve();
const base = process.env.BASE ?? own.url;
const pages = process.argv.slice(2).length ? process.argv.slice(2) : ["/", "/report/"];
const browser = await chromium.launch();
let found = 0;
for (const [size, width] of [["phone", 390], ["tablet", 820], ["computer", 1440]]) {
	const context = await browser.newContext({ viewport: { width, height: 900 }, reducedMotion: "reduce" });
	for (const p of pages) {
		const page = await context.newPage();
		await page.goto(`${base}${p}`, { waitUntil: "networkidle" });
		await page.evaluate(() => document.fonts.ready);
		const hits = await page.evaluate(() => {
			const out = [];
			document.querySelectorAll(".viz svg").forEach((svg) => {
				if (getComputedStyle(svg).display === "none") return;
				const frame = svg.getBoundingClientRect();
				if (!frame.width) return;
				const fig = svg.closest("figure, .fig, section")?.querySelector("h2, h3, .fig-title, figcaption")?.textContent?.trim().slice(0, 50) ?? "";
				const texts = [...svg.querySelectorAll("text")].filter((t) => t.textContent.trim() && getComputedStyle(t).visibility !== "hidden" && getComputedStyle(t).display !== "none" && Number(getComputedStyle(t).opacity) > 0);
				const boxes = texts.map((t) => ({ t: t.textContent.trim().slice(0, 28), r: t.getBoundingClientRect() })).filter((b) => b.r.width > 0);
				for (const b of boxes) if (b.r.left < frame.left - 1 || b.r.right > frame.right + 1 || b.r.top < frame.top - 1 || b.r.bottom > frame.bottom + 1) out.push(`${fig} | outside: ${b.t}`);
				for (const m of svg.querySelectorAll("circle, rect, line, path, polyline, polygon")) {
					if (getComputedStyle(m).display === "none" || getComputedStyle(m).visibility === "hidden") continue;
					const r = m.getBoundingClientRect();
					if (!r.width && !r.height) continue;
					if (r.left < frame.left - 1.5 || r.right > frame.right + 1.5 || r.top < frame.top - 1.5 || r.bottom > frame.bottom + 1.5) out.push(`${fig} | mark outside: ${m.tagName} ${m.getAttribute("class") ?? ""} ${m.getAttribute("data-tip")?.slice(0, 30) ?? ""}`);
				}
				for (let i = 0; i < boxes.length; i++)
					for (let j = i + 1; j < boxes.length; j++) {
						const a = boxes[i].r, c = boxes[j].r;
						const w = Math.min(a.right, c.right) - Math.max(a.left, c.left), h = Math.min(a.bottom, c.bottom) - Math.max(a.top, c.top);
						if (w > 2 && h > 4) out.push(`${fig} | ${boxes[i].t} × ${boxes[j].t}`);
					}
			});
			return out;
		});
		for (const h of hits) console.log(`${p} ${size}: ${h}`);
		found += hits.length;
		await page.close();
	}
	await context.close();
}
await browser.close();
own?.close();
console.log(`${found} collisions`);
