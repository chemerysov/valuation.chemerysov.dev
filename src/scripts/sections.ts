// The full report's strip of sections: which one is being read, the steps to
// its neighbours, and the list that opens from it.
import { close } from "./popover";

export function sections(main: Element): (() => void) | undefined {
	const bar = main.querySelector<HTMLElement>("[data-section-bar]");
	const list = main.querySelector<HTMLElement>("#sections");
	if (!bar || !list) return;
	const heads = [...main.querySelectorAll<HTMLElement>("[data-chapter] > .chapter-head")];
	const parts = [...main.querySelectorAll<HTMLElement>("[data-chapter] .chapter-section[id]")];
	const no = bar.querySelector<HTMLElement>("[data-now-no]")!;
	const now = bar.querySelector<HTMLElement>("[data-now]")!;
	const prev = bar.querySelector<HTMLAnchorElement>('[data-step="prev"]')!;
	const next = bar.querySelector<HTMLAnchorElement>('[data-step="next"]')!;
	const items = [...list.querySelectorAll<HTMLElement>("[data-section]")];
	const title = (h: HTMLElement) => h.querySelector("h1")?.textContent ?? "";
	// The last of them to have passed under the strip.
	const passed = (els: HTMLElement[], line: number) => {
		let found = -1;
		els.forEach((el, i) => {
			if (el.getBoundingClientRect().top <= line) found = i;
		});
		return found;
	};
	const step = (a: HTMLAnchorElement, to: HTMLElement | undefined, word: string) => {
		a.hidden = !to;
		if (!to) return;
		a.href = `#${to.id}`;
		a.querySelector("span")!.textContent = `${word} section: ${title(to)}`;
	};
	let shown = -2;
	let part = "";
	function update() {
		const line = bar!.getBoundingClientRect().bottom + 40;
		const i = Math.max(passed(heads, line), 0);
		const p = parts[passed(parts, line)];
		const partId = p && heads[i].parentElement!.contains(p) ? p.id : "";
		if (i === shown && partId === part) return;
		shown = i;
		part = partId;
		no.textContent = String(i + 1);
		now.textContent = title(heads[i]);
		step(prev, heads[i - 1], "Previous");
		step(next, heads[i + 1], "Next");
		items.forEach((li, k) => li.classList.toggle("is-current", k === i));
		for (const a of list!.querySelectorAll("a")) {
			const id = a.getAttribute("href")!.slice(1);
			if (id === heads[i].id || id === partId) a.setAttribute("aria-current", "true");
			else a.removeAttribute("aria-current");
		}
	}
	let frame = 0;
	const onScroll = () => {
		cancelAnimationFrame(frame);
		frame = requestAnimationFrame(update);
	};
	// A link of the list closes it on the way to its section.
	const onClick = (e: Event) => {
		if ((e.target as Element).closest("a")) close(list);
	};
	update();
	addEventListener("scroll", onScroll, { passive: true });
	addEventListener("resize", onScroll);
	list.addEventListener("click", onClick);
	return () => {
		cancelAnimationFrame(frame);
		removeEventListener("scroll", onScroll);
		removeEventListener("resize", onScroll);
		list.removeEventListener("click", onClick);
	};
}
