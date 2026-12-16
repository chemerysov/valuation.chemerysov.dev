// Screenshots of each page of the build (pnpm build first) at phone, tablet
// and computer widths in Chromium, WebKit and Firefox, with any console error
// and any sideways overflow.
//   node test/shoot.mjs [page ...]
import { chromium, firefox, webkit } from "playwright";
import { mkdir } from "node:fs/promises";
import { serve } from "../tools/serve.mjs";

// The built site, on a port of its own; BASE names another address instead.
const own = process.env.BASE ? null : await serve();
const base = process.env.BASE ?? own.url;

import { readdirSync } from "node:fs";
// Every page of the build, or the paths given.
const built = (dir, at = "/") =>
	readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
		e.isDirectory() ? built(`${dir}/${e.name}`, `${at}${e.name}/`) : e.name === "index.html" ? [at] : [],
	);
const pages = process.argv.slice(2).length ? process.argv.slice(2) : built("dist");
const sizes = [
	["phone", 390, 844],
	["tablet", 820, 1180],
	["computer", 1440, 900],
];
const engines = (process.env.ENGINES ?? "chromium,webkit,firefox").split(",");
const types = { chromium, webkit, firefox };
await mkdir("test/shots", { recursive: true });

for (const name of engines) {
	const browser = await types[name].launch();
	for (const [size, width, height] of sizes) {
		const context = await browser.newContext({ viewport: { width, height }, deviceScaleFactor: size === "computer" ? 1 : 2, reducedMotion: "reduce" });
		for (const p of pages) {
			const page = await context.newPage();
			const errors = [];
			page.on("console", (m) => m.type() === "error" && errors.push(m.text()));
			page.on("pageerror", (e) => errors.push(String(e)));
			await page.goto(`${base}${p}`, { waitUntil: "networkidle" });
			await page.evaluate(() => document.fonts.ready);
			const over = await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);
			// Taken before the screenshot: WebKit's adds a style of its own,
			// which the site's policy refuses.
			const logged = errors.slice();
			// Images are capped at 32,767 pixels; a longer page is shot from the top.
			const tall = await page.evaluate(() => document.documentElement.scrollHeight);
			const scale = size === "computer" ? 1 : 2;
			const shot = { path: `test/shots/${p.replaceAll("/", "_") || "home"}-${size}-${name}.png`, fullPage: true };
			if (tall * scale > 32000) Object.assign(shot, { clip: { x: 0, y: 0, width, height: Math.floor(32000 / scale) } });
			await page.screenshot(shot);
			console.log(`${p} ${size} ${name}: overflow ${over}px${logged.length ? ", errors: " + logged.join(" | ") : ""}`);
			await page.close();
		}
		await context.close();
	}
	await browser.close();
}
own?.close();
