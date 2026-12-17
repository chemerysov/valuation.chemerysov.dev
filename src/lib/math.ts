// LaTeX set as MathML when the site is built (Temml), so formulas need no
// script and no font of the reader's own. The site's policy refuses style
// attributes: the one Temml puts on a formula of its own line is replaced by
// the stylesheet's math.tml-display, and any other stops the build.
import temml from "temml";

export function tex(latex: string, display = false) {
	const out = temml.renderToString(latex, { displayMode: display, throwOnError: true }).replace(' style="display:block math;"', "");
	if (/\sstyle=/.test(out)) throw new Error(`Temml wrote a style attribute for: ${latex}`);
	return out;
}

// A figure as the site prints it ("−1,234.5p", "9.58%"), written for LaTeX.
export const n = (s: string) =>
	s
		.replaceAll("−", "-")
		.replaceAll(",", "{,}")
		.replaceAll("%", String.raw`\%`)
		.replace(/^(-?)£/, String.raw`$1\text{£}`)
		.replace(/(\d)(p|m|bn|x)$/, String.raw`$1\text{$2}`);
