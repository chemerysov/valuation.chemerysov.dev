// The site's pages in the order of the menu. The header shows those marked
// `strip` on wider screens, the phone menu all of them; the sitemap and the
// 404 list them all.
export type Page = { href: string; title: string; summary: string; strip: boolean };

export const pages: Page[] = [
	{ href: "/", title: "Summary", summary: "The value per share against the share price, and the method in brief.", strip: true },
	{ href: "/report/", title: "Full report", summary: "Ten sections with every figure and chart, and the case for and against each key assumption.", strip: true },
	{ href: "/download/", title: "Download", summary: "The full report as a PDF, the workbook, and the sources with their terms.", strip: true },
	{ href: "/about/", title: "About", summary: "The author, and how this site presents the valuation.", strip: true },
	{ href: "/disclosures/", title: "Disclosures", summary: "What this valuation is, and is not.", strip: false },
];
