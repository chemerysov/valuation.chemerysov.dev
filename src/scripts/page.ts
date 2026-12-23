// What each page sets up, and takes down again before the router replaces it.
import { sections } from "./sections";

let cleanups: (() => void)[] = [];

export function start() {
	const main = document.querySelector("main");
	if (!main) return;

	// The stylesheet shows everything by itself after a while. If this script
	// came later than that, hiding it again would only flicker.
	const root = document.documentElement;
	const waiting = main.querySelector("[data-reveal]:not(.is-in)");
	if (!root.classList.contains("motion-ready") && waiting && getComputedStyle(waiting).opacity === "1") {
		main.querySelectorAll("[data-viz], [data-reveal]").forEach((el) => el.classList.add("is-in"));
	}
	root.classList.add("motion-ready");

	// Number the marks of each chart so that they draw in one after another.
	for (const svg of main.querySelectorAll("[data-viz] svg")) {
		svg.querySelectorAll<SVGElement>(".grow-x, .grow-y, .pop").forEach((m, i) => m.style.setProperty("--i", String(i)));
	}

	// Charts draw in, and parts come in, a little before they reach the
	// bottom of the window, so nothing waits to appear.
	const seen = new IntersectionObserver(
		(entries) => {
			for (const e of entries) {
				if (!e.isIntersecting) continue;
				e.target.classList.add("is-in");
				seen.unobserve(e.target);
			}
		},
		{ rootMargin: "0px 0px -6% 0px" },
	);
	main.querySelectorAll("[data-viz], [data-reveal]").forEach((el) => seen.observe(el));
	cleanups.push(() => seen.disconnect());

	const strip = sections(main);
	if (strip) cleanups.push(strip);

	// Steps of an explanation light up their part of the chart they belong to.
	for (const item of main.querySelectorAll<HTMLElement>("[data-steps]")) {
		const viz = item.closest("[data-linked]")?.querySelector<HTMLElement>("[data-viz]") ?? main.querySelector<HTMLElement>(".viz-bridge");
		if (!viz) continue;
		const keys = (item.dataset.steps ?? "").split(" ");
		const on = () => {
			viz.classList.add("is-linked");
			viz.querySelectorAll<SVGElement>(".step").forEach((s) => s.classList.toggle("is-lit", keys.includes(s.dataset.step ?? "")));
		};
		const off = () => viz.classList.remove("is-linked");
		item.addEventListener("pointerenter", on);
		item.addEventListener("pointerleave", off);
		item.addEventListener("focusin", on);
		item.addEventListener("focusout", off);
		cleanups.push(() => {
			item.removeEventListener("pointerenter", on);
			item.removeEventListener("pointerleave", off);
			item.removeEventListener("focusin", on);
			item.removeEventListener("focusout", off);
		});
	}
}

export function stop() {
	for (const f of cleanups) f();
	cleanups = [];
}

// A printed page shows every chart drawn and every working open, and puts
// the folded workings back as they were afterwards.
let opened: HTMLDetailsElement[] = [];
addEventListener("beforeprint", () => {
	document.querySelectorAll("[data-viz], [data-reveal]").forEach((el) => el.classList.add("is-in"));
	opened = [...document.querySelectorAll<HTMLDetailsElement>("details.how:not([open])")];
	opened.forEach((d) => (d.open = true));
});
addEventListener("afterprint", () => {
	opened.forEach((d) => (d.open = false));
	opened = [];
});
