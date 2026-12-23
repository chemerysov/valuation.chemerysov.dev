// The full report's strip of sections: in each browser and at three widths it
// names the section being read, opens its list, moves to a section from it,
// steps to the next and the one before, and follows a link within the page. Screenshots go to test/shots/.
//   node test/sections.mjs
import { chromium, firefox, webkit } from "playwright";
import { serve } from "../tools/serve.mjs";

const own = process.env.BASE ? null : await serve();
const base = process.env.BASE ?? own.url;
let failed = 0;
const check = (what, ok, got) => {
	if (!ok) failed++;
	console.log(`${ok ? "ok  " : "FAIL"} ${what}${ok ? "" : `: ${JSON.stringify(got)}`}`);
};
for (const [name, engine] of Object.entries({ chromium, webkit, firefox })) {
	const b = await engine.launch();
	for (const width of [390, 820, 1440]) {
		// With motion, so that the router is running, as it is for most readers.
		const page = await b.newPage({ viewport: { width, height: 844 } });
		const errors = [];
		page.on("pageerror", (e) => errors.push(e.message));
		await page.goto(`${base}/report/`, { waitUntil: "networkidle" });
		await page.evaluate(() => document.fonts.ready);
		const tag = `${name} ${width}`;
		const now = () => page.locator("[data-now]").textContent();
		const settle = () => page.waitForTimeout(600);
		// A click where the pointer would make it: Playwright's own click first
		// scrolls its target into view, which moves the page under a sticky strip.
		const press = async (sel) => {
			const box = await page.locator(sel).boundingBox();
			await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
		};
		// A part in the middle of section 3.
		await page.evaluate(() => document.getElementById("costs-shift").scrollIntoView());
		await settle();
		check(`${tag} names the section being read`, (await now()) === "Costs and the operating margin", await now());
		const bar = await page.locator(".section-bar").boundingBox();
		const head = await page.locator("#costs-shift h2").boundingBox();
		check(`${tag} the strip is at the top and the heading below it`, bar.y >= 0 && bar.y < 70 && head.y >= bar.y + bar.height - 1, { bar, head: head.y });
		await page.screenshot({ path: `test/shots/sections-${name}-${width}-strip.png` });
		await press(".section-open");
		await settle();
		check(`${tag} the list opens`, await page.locator("#sections").isVisible());
		check(`${tag} the list marks the section and its part`, (await page.locator('#sections a[aria-current="true"]').allTextContents()).join("|").includes("3.6"), await page.locator('#sections a[aria-current="true"]').allTextContents());
		await page.screenshot({ path: `test/shots/sections-${name}-${width}-list.png` });
		await page.locator('#sections a[href="#uncertainty"]').click();
		await settle();
		check(`${tag} a link closes the list and moves`, !(await page.locator("#sections").isVisible()) && (await now()) === "Scenarios and simulation", await now());
		await press('.section-bar [data-step="next"]');
		await settle();
		check(`${tag} the next section`, (await now()) === "Market and peers", await now());
		await press('.section-bar [data-step="prev"]');
		await settle();
		check(`${tag} the section before`, (await now()) === "Scenarios and simulation", await now());
		// A link in a section's own contents, and back from it.
		await press('#uncertainty .contents a[href="#uncertainty-runs"]');
		await settle();
		const top = await page.evaluate(() => Math.round(document.getElementById("uncertainty-runs").getBoundingClientRect().top));
		check(`${tag} a contents link lands on its part`, top > 0 && top < 130, top);
		await page.goBack();
		await settle();
		const back = await page.evaluate(() => Math.round(document.getElementById("uncertainty").getBoundingClientRect().top));
		check(`${tag} back returns to where the link was`, back > 0 && back < 130, back);
		await page.keyboard.press("End");
		await settle();
		check(`${tag} no next after the last`, await page.locator('.section-bar [data-step="next"]').isHidden());
		const over = await page.evaluate(() => document.documentElement.scrollWidth - innerWidth);
		check(`${tag} no sideways overflow`, over <= 0, over);
		check(`${tag} no script errors`, errors.length === 0, errors);
		await page.close();
	}
	await b.close();
}
own?.close();
console.log(failed ? `${failed} failed` : "all passed");
process.exit(failed ? 1 : 0);
