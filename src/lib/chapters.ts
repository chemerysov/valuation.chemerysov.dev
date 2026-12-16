// The chapters of the report, in reading order. Each has a page at
// /chapters/<slug>/, a PDF at /files/<number>-<slug>.pdf, and its body in
// src/chapters/, which the page and the whole report share.
export type Chapter = { slug: string; title: string; short: string; summary: string };

export const chapters: Chapter[] = [
	{ slug: "company", title: "The company and its market", short: "Company", summary: "What Rightmove sells, to whom, and how far it leads its two UK rivals." },
	{ slug: "revenue", title: "Revenue", short: "Revenue", summary: "Advertisers and the revenue from each, from their reported years to 2056." },
	{ slug: "costs", title: "Costs and the operating margin", short: "Costs", summary: "Pay, other costs and the fade of the margin above an ordinary company's." },
	{ slug: "cash", title: "From profit to free cash flow", short: "Cash", summary: "What turns operating profit into cash, calculated two ways for every year." },
	{ slug: "cost-of-capital", title: "Cost of capital", short: "Cost of capital", summary: "The gilt yield, the equity risk premium and a beta weighted against peers." },
	{ slug: "dcf", title: "Discounted cash flow", short: "DCF", summary: "Present values, the terminal value, the value per share and what the price implies." },
	{ slug: "uncertainty", title: "Scenarios and simulation", short: "Uncertainty", summary: "Three scenarios, their weights, and 1,000 runs with seven inputs drawn at random." },
	{ slug: "peers", title: "Market and peers", short: "Peers", summary: "Multiples of 14 listed peers, three regressions, price history and past takeovers." },
	{ slug: "claims-and-bids", title: "The claim and a possible bid", short: "Claim and bid", summary: "The Newman claim's possible outcomes and the chance and price of a takeover." },
	{ slug: "method", title: "Method, checks and sources", short: "Method", summary: "How the workbook is built, the 66 checks it passes and where each figure comes from." },
];

export const chapterBySlug = (slug: string) => {
	const i = chapters.findIndex((c) => c.slug === slug);
	if (i < 0) throw new Error(`No chapter ${slug}`);
	return { ...chapters[i], number: i + 1, prev: chapters[i - 1], next: chapters[i + 1] };
};
