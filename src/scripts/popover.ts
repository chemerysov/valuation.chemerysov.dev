// The menu and the full report's list of sections are popovers, which browsers
// from before the Popover API (Safari before 17, Chrome before 114, Firefox
// before 125) do not have. The stylesheet keeps them closed there, and this
// opens and closes them by a class. Whatever asks about one asks here, since
// those browsers also throw on a selector with :popover-open.
const native = "popover" in HTMLElement.prototype;

export const isOpen = (el: HTMLElement) => (native ? el.matches(":popover-open") : el.classList.contains("is-open"));

export function close(el: HTMLElement) {
	if (!isOpen(el)) return;
	if (native) el.hidePopover();
	else el.classList.remove("is-open");
}

export const closeAll = () => document.querySelectorAll<HTMLElement>("[popover]").forEach(close);

if (!native) {
	document.addEventListener("click", (e) => {
		const target = e.target as Element;
		const button = target.closest("[popovertarget]");
		const own = button && document.getElementById(button.getAttribute("popovertarget") ?? "");
		for (const el of document.querySelectorAll<HTMLElement>("[popover]")) {
			if (el === own && button!.getAttribute("popovertargetaction") !== "hide") el.classList.toggle("is-open");
			else if (el === own || !el.contains(target)) close(el);
		}
	});
	document.addEventListener("keydown", (e) => {
		if (e.key === "Escape") closeAll();
	});
}
