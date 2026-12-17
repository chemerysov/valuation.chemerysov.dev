// Files offered for download, with their sizes read when the site is built.
import { existsSync, statSync } from "node:fs";
import { join } from "node:path";

const size = (bytes: number) => (bytes >= 1e6 ? `${(bytes / 1e6).toFixed(1)} MB` : `${Math.round(bytes / 1e3)} KB`);

function file(path: string) {
	const disk = join(process.cwd(), "public", path);
	return { href: `/${path}`, size: existsSync(disk) ? size(statSync(disk).size) : "" };
}

export const workbook = file("files/rightmove-valuation.xlsx");
// Printed from the built pages, so its size is not known when they are built.
export const report = { href: "/files/rightmove-valuation.pdf" };
