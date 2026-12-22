// The menu is a popover, which browsers from before the Popover API (Safari
// before 17, Chrome before 114, Firefox before 125) do not have. The
// stylesheet keeps the menu closed there, and this opens and closes it by a
// class. Whatever asks about the menu asks here, since those browsers also
// throw on a selector with :popover-open.
const native = "popover" in HTMLElement.prototype;

export const isOpen = (menu: HTMLElement) => (native ? menu.matches(":popover-open") : menu.classList.contains("is-open"));

export function close(menu: HTMLElement) {
	if (!isOpen(menu)) return;
	if (native) menu.hidePopover();
	else menu.classList.remove("is-open");
}

if (!native) {
	document.addEventListener("click", (e) => {
		const target = e.target as Element;
		const menu = document.querySelector<HTMLElement>("[popover]");
		if (!menu) return;
		const button = target.closest("[popovertarget]");
		if (button && button.getAttribute("popovertargetaction") !== "hide") menu.classList.toggle("is-open");
		else if (button || !menu.contains(target)) close(menu);
	});
	document.addEventListener("keydown", (e) => {
		const menu = document.querySelector<HTMLElement>("[popover]");
		if (e.key === "Escape" && menu) close(menu);
	});
}
