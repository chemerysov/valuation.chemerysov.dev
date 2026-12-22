// The ten numbered sections of the full report, in reading order, after its opening part (components/report/Questions.astro), each with its body in
// src/chapters/<slug>.astro and its opening at /report/#<slug>.
export type Chapter = { slug: string; title: string };

export const chapters: Chapter[] = [
	{ slug: "company", title: "The company and its market" },
	{ slug: "revenue", title: "Revenue" },
	{ slug: "costs", title: "Costs and the operating margin" },
	{ slug: "cash", title: "From profit to free cash flow" },
	{ slug: "cost-of-capital", title: "Cost of capital" },
	{ slug: "dcf", title: "Discounted cash flow" },
	{ slug: "uncertainty", title: "Scenarios and simulation" },
	{ slug: "peers", title: "Market and peers" },
	{ slug: "claims-and-bids", title: "The claim and a possible bid" },
	{ slug: "method", title: "Method, checks and sources" },
];

export const chapterBySlug = (slug: string) => {
	const i = chapters.findIndex((c) => c.slug === slug);
	if (i < 0) throw new Error(`No section ${slug}`);
	return { ...chapters[i], number: i + 1 };
};
