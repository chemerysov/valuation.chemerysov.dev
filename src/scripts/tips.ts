const tip = document.createElement("div");
tip.className = "tip";
tip.setAttribute("role", "tooltip");
tip.hidden = true;
document.body.append(tip);

let current: Element | null = null;

function place(x: number, y: number) {
	const r = tip.getBoundingClientRect();
	const left = Math.min(Math.max(12, x - r.width / 2), window.innerWidth - r.width - 12);
	const top = y - r.height - 14 < 8 ? y + 18 : y - r.height - 14;
	tip.style.transform = `translate(${Math.round(left)}px, ${Math.round(top)}px)`;
}

function show(el: Element, x: number, y: number) {
	current = el;
	tip.textContent = el.getAttribute("data-tip");
	tip.hidden = false;
	place(x, y);
}

function hide() {
	current = null;
	tip.hidden = true;
}

const target = (e: Event) => (e.target instanceof Element ? e.target.closest("[data-tip]") : null);

document.addEventListener("pointermove", (e) => {
	const el = target(e);
	if (!el) {
		if (current && e.pointerType === "mouse") hide();
		return;
	}
	show(el, e.clientX, e.clientY);
});
document.addEventListener("pointerdown", (e) => {
	const el = target(e);
	if (el) show(el, e.clientX, e.clientY);
	else hide();
});
document.addEventListener("focusin", (e) => {
	const el = target(e);
	if (!el) return;
	const r = el.getBoundingClientRect();
	show(el, r.left + r.width / 2, r.top);
});
document.addEventListener("focusout", hide);
window.addEventListener("scroll", () => current && hide(), { passive: true });
