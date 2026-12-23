// The words of the summary and of the full report's cover. Figures come from
// the workbook export; a sentence that depends on a figure checks it, so
// the build stops instead of publishing a claim the figures no longer support.
import { v, latest, field, portals, runStats, growth, years, lastReported, pence, pct, signedPct } from "./data";

export function claim(holds: boolean, sentence: string) {
	if (!holds) throw new Error(`The figures no longer support: "${sentence}"`);
	return sentence;
}

const s = v.scenarios;
const inRange = field.filter((f) => f.low <= latest.price && latest.price <= f.high).length;

// The finding, against a share price: the latest close on the summary, the
// close on the valuation date in the full report.
function verdict(price: number) {
	const gap = v.expected / price - 1;
	return claim(
		gap < 0 && gap > -0.1 && X.cost < 0 && X.meanWithout > price && v.expected > v.standalone,
		`The expected value is ${pence(v.expected)} a share, ${pct(-gap)} below the share price of ${pence(price, 1)}. The forecast alone would be worth ${pence(X.meanWithout)}. A ${pct(X.chance, 0)} chance that the search for a home moves to AI assistants takes ${pence(-X.cost)} off and the Newman claim ${pence(v.newman)}; the chance of a takeover bid adds ${pence(v.expected - v.standalone)}.`,
	);
}
const y2027 = years.indexOf(2027);
const revenue = v.base.revenue;
const cagr = ((revenue[lastReported] as number) / (revenue[0] as number)) ** (1 / lastReported) - 1;
const I = v.implied;
const X = v.shift;
const base = s.base.value;
const rate = field.find((f) => f.label.startsWith("DCF Base, WACC"))!;
const branches = v.oneAtATime.find((d) => d.driver.startsWith("Growth of Agency"))!;
const branchesLow = Math.min(branches.valueLow, branches.valueHigh);

export const copy = {
	company: "Rightmove PLC",
	listing: "London Stock Exchange: RMV",
	title: "An equity valuation",
	date: "4 December 2026",
	hero: {
		value: pence(v.expected),
		valueLabel: "Expected value per share",
		price: pence(latest.price, 1),
		priceLabel: `Share price on ${latest.date}`,
		upside: signedPct(v.expected / latest.price - 1),
		upsideLabel: v.expected >= latest.price ? "Expected value above the share price" : "Expected value below the share price",
		verdict: verdict(latest.price),
		callouts: [
			{ label: "Value of the business on its own", value: pence(v.standalone) },
			{ label: "Chance of a firm takeover offer within two years", value: pct(v.bidProbability) },
			{ label: "Assumed price of a takeover offer", value: pence(v.bidPrice) },
		],
	},
	// The full report's cover, at the price of the valuation date.
	cover: {
		price: pence(v.price, 1),
		verdict: verdict(v.price),
	},
	bridge: {
		title: "From the forecast to one value",
		intro: "The value per share is built in three steps, each marked in the chart.",
		steps: [
			{
				keys: "bear bull base skew shift weighted",
				title: "The forecast",
				text: `A discounted cash flow (DCF) forecast to 2056 is worth ${pence(s.base.value, 1)} a share with every driver at its central estimate; a thousand simulated runs around it average ${pence(X.meanWithout, 1)}, because growth compounds. In ${X.runs} of the runs the search for a home moves to AI assistants, as it once moved from print to the web, and Rightmove may lose the lead: that chance takes ${pence(-X.cost, 1)} off, for ${pence(v.expectedDcf, 1)}. Bear at ${pence(s.bear.value, 0)} and Bull at ${pence(s.bull.value, 0)} mark the tails.`,
			},
			{
				keys: "newman standalone",
				title: "The Newman claim",
				text: `A £1.6bn collective action alleging that Rightmove abused a dominant position awaits certification at the Competition Appeal Tribunal. Its expected cost after tax, weighted by the probability of each outcome, is ${pence(v.newman, 1)} a share, which leaves ${pence(v.standalone, 1)} as the value of the business on its own.`,
			},
			{
				keys: "bid expected",
				title: "A possible bid",
				text: `REA Group made four proposals for Rightmove in 2024, and Reuters reported in November 2026 that the activist investor Sachem Head was pressing for a sale. A ${pct(v.bidProbability)} chance of a firm offer within two years, at an assumed ${pence(v.bidPrice)}, adds ${pence(v.expected - v.standalone, 1)} in expectation, for ${pence(v.expected, 1)}.`,
			},
		],
	},
	field: {
		title: "Every method on one scale",
		intro: `Each bar is the range one method gives. ${inRange} of the ${field.length} ranges include the share price. The multiples of listed peers point higher, and past takeovers higher still, since they include the premium a buyer pays for control.`,
		legend: [
			{ cls: "m-accent", text: "Value of the business on its own" },
			{ cls: "m", text: "Market prices of comparable companies" },
			{ cls: "m-alt", text: "Prices paid for control" },
			{ cls: "m-outline", text: "Rightmove's own trading range" },
		],
	},
	// The assumptions that carry the value: the position taken on each, and what the share price implies.
	questions: {
		title: "The questions that decide the value",
		intro: claim(
			portals[0].share > 0.75,
			`Rightmove took ${pct(portals[0].share, 0)} of the revenue of the UK's three property portals in 2025, at an underlying operating margin of ${pct(v.base.underlyingMargin[lastReported] as number, 0)}. Five assumptions about how long that lasts carry the valuation; most other lines of the forecast hardly move it.`,
		),
		// What follows the introduction on the summary, and in the printed report.
		more: "The full report sets out the case for and against each.",
		printed: "Each is argued in the section named with it.",
		points: [
			{
				tag: "Q1",
				title: "How long can revenue per advertiser outgrow the economy?",
				href: "revenue-pricing",
				text: `Agents pay Rightmove a monthly fee for each branch, and that fee has long risen faster than their own income: revenue grew ${pct(cagr, 1)} a year from 2015 to 2025. The question is how long it can. The company guides about ${pct(growth.base[y2027] as number, 0)} for 2027; Base then lets growth slow each year towards ${pct(v.terminalGrowth)}, the long-run growth of the economy. By 2036 a branch would pay Rightmove ${pct(v.takeRate.share2036[1])} of its revenue, against ${pct(v.takeRate.share)} today. No other assumption moves the value as much.`,
			},
			{
				tag: "Q2",
				title: "Do AI assistants take the search away from the portal?",
				href: "costs-print",
				text: claim(
					X.fromPrint < X.markets / 2 && X.impliedChance < X.chance && X.titlesLost === 0,
					`Agents pay Rightmove because buyers start their search there. If buyers began by asking an AI assistant, that could change; today under 1% of Rightmove's visits come from one. The last time the starting point moved, from newspapers to websites, the old leader kept the lead in ${X.fromPrint} of ${X.markets} markets, though all ${X.titles} of those that most resembled Rightmove kept it. The valuation gives such a move a ${pct(X.chance, 0)} chance and Rightmove a ${pct(X.loss.base, 0)} chance of then losing the lead. The share price is consistent with ${pct(X.impliedChance, 0)}.`,
				),
				figures: [
					{ value: pence(X.value), label: "Base value per share if buyers move to AI assistants" },
					{ value: pence(-X.cost), label: "taken off the expected value for the chance of that" },
				],
			},
			{
				tag: "Q3",
				title: "What is the right discount rate?",
				href: "coc-question",
				text: claim(
					rate.low < base && base < rate.high && v.wacc > v.assumptions.riskFree,
					`Cash that arrives in the future is worth less than cash today, and most of Rightmove's value lies years ahead, so the rate used to discount it matters a great deal. The valuation uses ${pct(v.wacc, 1)} a year: the ${pct(v.assumptions.riskFree, 1)} that lending to the UK government pays, and ${((v.wacc - v.assumptions.riskFree) * 100).toFixed(1)} points more for the risk of owning the shares. The open question is the first part. Gilt yields are high against the last twenty years and ordinary against the last hundred, and nobody knows which is the better guide.`,
				),
				figures: [
					{ value: pence(rate.high), label: "Base value per share with the rate one point lower" },
					{ value: pence(rate.low), label: "Base value per share with the rate one point higher" },
				],
			},
			{
				tag: "Q4",
				title: "Do advertisers stay through a housing downturn?",
				href: "revenue-housing",
				text: `Agents pay per branch, whatever they sell, and revenue fell in only two of the last nineteen years. Sales agreed were 9% lower in the autumn of 2026 and forecasters expect recovery from 2028. Base holds the number of branches flat. If they shrank by ${pct(-branches.low, 0)} a year instead, which the record puts at a one-in-ten chance, the value would be ${pence(base - branchesLow, 0)} a share lower.`,
				figures: [
					{ value: pct(branches.low, 1), label: "a year: branch numbers in a one-in-ten bad decade" },
					{ value: pence(branchesLow), label: "Base value per share in that case" },
				],
			},
			{
				tag: "Q5",
				title: "How much are the claim and a bid worth?",
				href: "claims-and-bids",
				text: "Two events could change the value at a stroke. A £1.6bn claim over Rightmove's fees, brought on behalf of agents and housebuilders, is waiting for a tribunal's leave to proceed, and an activist investor is pressing for a sale of the company. Each is valued by how such cases have ended before: 78 collective actions at the Competition Appeal Tribunal, and the takeovers of 14 similar companies.",
				figures: [
					{ value: pence(v.newman), label: "expected cost of the Newman claim, after tax" },
					{ value: pct(v.bidProbability), label: "chance of a firm takeover offer within two years" },
				],
			},
			{
				tag: "P",
				title: "What does the share price assume?",
				href: "dcf-reverse",
				text: claim(
					X.impliedChance < X.chance && I.growth > I.baseGrowth && I.wacc < v.wacc && v.price > v.expected,
					`At ${pence(v.price, 1)} on the valuation date the shares cost more than the expected value of ${pence(v.expected)}. Investors may see something the valuation does not. Any one of three differences would explain the price: a ${pct(X.impliedChance, 0)} chance of a move to AI assistants where the valuation has ${pct(X.chance, 0)}, revenue growing ${((I.growth - I.baseGrowth) * 100).toFixed(1)} points a year faster to 2036, or a discount rate ${((v.wacc - I.wacc) * 100).toFixed(2)} points lower.`,
				),
				figures: [
					{ value: pct(X.impliedChance, 0), label: "chance of a move to AI assistants that the share price implies" },
					{ value: pct(X.chance, 0), label: "chance the valuation uses" },
				],
			},
		],
	},
	method: {
		title: "Method in brief",
		steps: [
			{ title: "Forecast", text: "Revenue is built from advertiser numbers and revenue per advertiser, and costs from headcount and pay, to 2056. Each driver runs as one line from its reported years; from 2037 every driver moves in a straight line to the steady state of the terminal value. A forecast balance sheet ties profit, cash and capital together in every year." },
			{ title: "Discounted cash flow", text: `Free cash flow to the firm, after share-based payments and lease payments, is discounted at a weighted average cost of capital (WACC) of ${pct(v.wacc, 2)}. The terminal value after 2056 grows at ${pct(v.terminalGrowth)} and makes up ${pct(v.terminalShare, 0)} of the enterprise value.` },
			{ title: "Value per share", text: `The expected value of the forecast, taken as the mean of 1,000 simulated runs, some of them with a shift of the search to AI assistants, less the expected cost of the Newman claim, plus the expected gain from a bid above the standalone value, over ${v.dilutedShares.toLocaleString("en-GB")}m diluted shares at 31 December 2026.` },
			{ title: "Cross-checks", text: "Trading multiples of 14 listed peers, 14 past takeovers, adjusted present value and free cash flow to equity, and what the share price itself implies for growth, the discount rate, the loss of the lead and the chance of a shift to AI assistants." },
		],
	},
	runs: {
		title: "One thousand runs",
		text: `Each run of the Base scenario draws seven drivers at random: growth in revenue per advertiser and how fast it slows, growth in advertisers, other operating costs, the terminal growth rate, the weighted average cost of capital and the fade of the margin. ${X.runs} of the runs also draw a shift of the search to AI assistants. The mean of the runs, ${pence(v.expectedDcf)}, is the expected value of the forecast. ${pct(runStats.above(latest.price), 0)} of the ${runStats.count.toLocaleString("en-GB")} values lie above the share price, and the middle 80% fall between ${pence(field.find((f) => f.label.startsWith("Monte Carlo"))!.low)} and ${pence(field.find((f) => f.label.startsWith("Monte Carlo"))!.high)}.`,
		note: "Values before the Newman claim and without a takeover bid. Each dot stands for ten runs.",
	},
	research: {
		title: "Research in numbers",
		items: [
			{ value: "20", label: "years of Rightmove's annual and half-year results, read in full" },
			{ value: "153", label: "company-years of history from 11 listed portals" },
			{ value: "2,115", label: "lines of peers' cash flow statements checked against the reports" },
			{ value: "78", label: "collective actions at the Competition Appeal Tribunal, coded one by one" },
			{ value: "22", label: "national markets for property and car classifieds, traced from print to the web and from 2010 to 2025" },
		],
	},
	report: {
		title: "The full report",
		text: "Ten sections, from the company and its market to the method and sources, with every figure and chart behind this summary. Each question above is argued where it arises: the case for and against, the position taken and what the share price implies.",
	},
	download: {
		title: "Download",
		text: "The full report as a PDF, and the workbook: fourteen sheets of formulas on figures typed in from public sources, each with its source named beside it.",
		abridged: "The download is abridged. The series of share prices and index levels and the analysts' forecasts are left out, since their licences (Yahoo Finance, FTSE Russell, Modular Finance) do not allow them to be passed on. The figures calculated from them, such as betas, returns and multiples, stay as values; every other formula stays.",
	},
};
