// Number the marks of each chart so that they draw in one after another.
for (const viz of document.querySelectorAll<HTMLElement>("[data-viz]")) {
	for (const svg of viz.querySelectorAll("svg")) {
		svg.querySelectorAll<SVGElement>(".grow-x, .grow-y, .pop").forEach((m, i) => m.style.setProperty("--i", String(i)));
	}
}

const seen = new IntersectionObserver(
	(entries) => {
		for (const e of entries) {
			if (!e.isIntersecting) continue;
			e.target.classList.add("is-in");
			seen.unobserve(e.target);
		}
	},
	// Start a little before the bottom of the window, so nothing waits to appear.
	{ rootMargin: "0px 0px -6% 0px" },
);
document.querySelectorAll("[data-viz], [data-reveal]").forEach((el) => seen.observe(el));

// Steps of the explanation light up their part of the value bridge.
for (const item of document.querySelectorAll<HTMLElement>("[data-steps]")) {
	const viz = document.querySelector<HTMLElement>(".viz-bridge");
	if (!viz) break;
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
}
