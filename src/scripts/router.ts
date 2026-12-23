// Moving between pages without a page load, which would show a blank frame
// between them: the next page is fetched, its <main> takes the place of this
// one's, and a sheet of the page's grid paper is drawn across in between, its
// navy edge leading. Back and forward return to where a page was left; after
// a swipe from the screen's edge, which Safari animates itself, the page
// simply changes. With reduced motion, or if anything fails, links load pages
// as usual. The sheet is the colour of the page, so Safari's bands around an
// iPhone's screen never change with it.
import { start, stop } from "./page";
import { closeAll } from "./popover";

const cache = new Map<string, Promise<Document>>();

function load(url: URL): Promise<Document> {
	const key = url.pathname + url.search;
	let page = cache.get(key);
	if (!page) {
		page = fetch(key, { credentials: "same-origin" }).then(async (res) => {
			if (!res.ok || !(res.headers.get("content-type") ?? "").includes("text/html")) throw new Error("not a page");
			return new DOMParser().parseFromString(await res.text(), "text/html");
		});
		page.catch(() => cache.delete(key));
		cache.set(key, page);
	}
	return page;
}

// A link this router handles: on this site, to a page, opened in this tab.
function internal(a: HTMLAnchorElement | null, e?: MouseEvent): URL | undefined {
	if (!a || a.target === "_blank" || a.hasAttribute("download")) return;
	if (e && (e.defaultPrevented || e.button !== 0 || e.metaKey || e.ctrlKey || e.shiftKey || e.altKey)) return;
	const url = new URL(a.href, location.href);
	if (url.origin !== location.origin || /\.[a-z0-9]+$/i.test(url.pathname)) return;
	return url;
}

// The next page's head: title, description, address and social tags, and
// any stylesheet this page lacks, loaded before the content shows.
async function head(next: Document) {
	document.title = next.title;
	for (const sel of ['meta[name="description"]', 'link[rel="canonical"]', 'meta[property="og:title"]', 'meta[property="og:description"]', 'meta[property="og:url"]']) {
		const now = document.head.querySelector(sel);
		const then = next.head.querySelector(sel);
		if (!then) now?.remove();
		else if (now) now.replaceWith(document.importNode(then, true));
		else document.head.append(document.importNode(then, true));
	}
	const key = (el: Element) => (el instanceof HTMLLinkElement ? new URL(el.getAttribute("href") ?? "", location.href).href : (el.getAttribute("data-vite-dev-id") ?? el.textContent ?? ""));
	// Stylesheets the page lacks go in where the next page has them, after
	// the one before them there, so that the cascade keeps the same order.
	const have = new Map([...document.head.querySelectorAll('link[rel="stylesheet"], style')].map((el) => [key(el), el]));
	const waits: Promise<unknown>[] = [];
	let before: Element | null = null;
	for (const el of next.head.querySelectorAll('link[rel="stylesheet"], style')) {
		const found = have.get(key(el));
		if (found) {
			before = found;
			continue;
		}
		const copy = document.importNode(el, true);
		if (copy instanceof HTMLLinkElement) waits.push(new Promise((r) => (copy.onload = copy.onerror = r)));
		const first = document.head.querySelector('link[rel="stylesheet"], style');
		if (before) before.after(copy);
		else if (first) first.before(copy);
		else document.head.append(copy);
		before = copy;
	}
	await Promise.race([Promise.all(waits), new Promise((r) => setTimeout(r, 3000))]);
}

const EASE = "cubic-bezier(0.7, 0, 0.25, 1)";

export function initRouter() {
	if (matchMedia("(prefers-reduced-motion: reduce)").matches) return;
	history.scrollRestoration = "manual";
	history.replaceState({ y: scrollY }, "");
	let saving = 0;
	let busy = false;
	let shown = location.pathname;
	addEventListener(
		"scroll",
		() => {
			clearTimeout(saving);
			saving = window.setTimeout(() => !busy && history.replaceState({ y: scrollY }, ""), 150);
		},
		{ passive: true },
	);

	async function swap(url: URL, next: Document, pop?: { y: number }) {
		await head(next);
		const content = next.querySelector("main");
		if (!content) throw new Error("no main");
		stop();
		closeAll();
		document.documentElement.dataset.section = next.documentElement.dataset.section ?? "";
		// The header and the phone menu mark the page they are on.
		for (const sel of ["[data-header]", "#menu"]) {
			const now = document.querySelector(sel);
			const then = next.querySelector(sel);
			if (now && then) now.replaceWith(document.importNode(then, true));
		}
		const main = document.querySelector("main")!;
		main.replaceChildren(...[...content.childNodes].map((n) => document.importNode(n, true)));
		if (!pop) history.pushState({ y: 0 }, "", url.href);
		shown = url.pathname;
		const target = !pop && url.hash ? document.getElementById(decodeURIComponent(url.hash.slice(1))) : null;
		if (target) target.scrollIntoView();
		else window.scrollTo(0, pop?.y ?? 0);
		start();
		if (!pop) main.focus({ preventScroll: true });
	}

	async function sweep(url: URL, page: Promise<Document>, pop?: { y: number }) {
		const sheet = document.createElement("div");
		sheet.className = "sweep";
		sheet.setAttribute("aria-hidden", "true");
		document.body.append(sheet);
		await sheet.animate([{ transform: "translateX(100%)" }, { transform: "translateX(0)" }], { duration: 520, easing: EASE, fill: "forwards" }).finished;
		await swap(url, await page, pop);
		sheet.style.borderLeft = "0";
		sheet.style.borderRight = "1.5px solid var(--ink)";
		await sheet.animate([{ transform: "translateX(0)" }, { transform: "translateX(-100%)" }], { duration: 520, easing: EASE, fill: "forwards" }).finished;
		sheet.remove();
	}

	async function go(url: URL, pop?: { y: number }, still = false) {
		if (busy) return;
		busy = true;
		const page = load(url);
		try {
			if (still) await swap(url, await page, pop);
			else await sweep(url, page, pop);
		} catch {
			location.assign(url.href);
			return;
		}
		busy = false;
		history.replaceState({ y: scrollY }, "");
	}

	document.addEventListener("click", (e) => {
		const a = (e.target as Element).closest<HTMLAnchorElement>("a[href]");
		const url = internal(a, e);
		if (!url || url.pathname === location.pathname) return;
		e.preventDefault();
		history.replaceState({ y: scrollY }, "");
		go(url);
	});

	// Fetch a page as soon as its link is pointed at.
	document.addEventListener("pointerover", (e) => {
		const url = internal((e.target as Element).closest<HTMLAnchorElement>("a[href]"));
		if (url && url.pathname !== location.pathname) load(url).catch(() => {});
	});

	addEventListener("popstate", (e) => {
		const url = new URL(location.href);
		const y = (e.state as { y?: number } | null)?.y;
		if (busy) return location.reload();
		// A link to a part of this page arrives here too, with no state: Safari
		// and Firefox have by then scrolled to the part, and it is left there.
		if (url.pathname === shown) return y === undefined ? undefined : window.scrollTo(0, y);
		go(url, { y: y ?? 0 }, (e as PopStateEvent).hasUAVisualTransition);
	});
}
