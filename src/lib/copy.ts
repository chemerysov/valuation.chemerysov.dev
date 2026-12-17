// The words of the summary and of the full report's cover. Figures come from
// the workbook export; a sentence that depends on a figure checks it, so
// the build stops instead of publishing a claim the figures no longer support.
import { v, latest, field, portals, runStats, growth, margin, years, lastReported, pence, pct } from "./data";

export function claim(holds: boolean, sentence: string) {
	if (!holds) throw new Error(`The figures no longer support: "${sentence}"`);
	return sentence;
}

const s = v.scenarios;
const inRange = field.filter((f) => f.low <= latest.price && latest.price <= f.high).length;

// The finding, against a share price: the latest close on the summary, the
// close on the valuation date in the full report.
function verdict(price: number) {
	const upside = v.expected / price - 1;
	return claim(
		Math.abs(price / v.standalone - 1) < 0.01 && upside > 0,
		`At ${pence(price, 1)} the shares trade within 1% of the value of the business on its own, ${pence(v.standalone)}. The chance of a takeover bid lifts the expected value to ${pence(v.expected)}, ${pct(upside)} above the share price.`,
	);
}
const y2027 = years.indexOf(2027);
const last = years.length - 1;
const revenue = v.base.revenue;
const cagr = ((revenue[lastReported] as number) / (revenue[0] as number)) ** (1 / lastReported) - 1;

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
		upside: `+${pct(v.expected / latest.price - 1)}`,
		upsideLabel: "Expected value above the share price",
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
		title: "From three scenarios to one value",
		intro: "The value per share is built in three steps, each marked in the chart.",
		steps: [
			{
				keys: "bear base bull weighted",
				title: "Three scenarios",
				text: `A discounted cash flow (DCF) forecast to 2056 in three scenarios: Bear at ${pence(s.bear.value, 1)}, Base at ${pence(s.base.value, 1)} and Bull at ${pence(s.bull.value, 1)} a share. They stand for the 10th, 50th and 90th percentiles of outcomes and are weighted ${pct(s.bear.weight, 0)}, ${pct(s.base.weight, 0)} and ${pct(s.bull.weight, 0)}, which gives ${pence(v.weighted, 1)}.`,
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
	case: {
		title: "The case in four parts",
		points: [
			{
				title: "A dominant position",
				text: claim(
					portals[0].share > 0.75,
					`Rightmove took ${pct(portals[0].share, 0)} of the revenue of the UK's three property portals in 2025, ${Math.round(portals[0].value / portals[1].value)} times Zoopla's, at an underlying operating margin of ${pct(v.base.underlyingMargin[lastReported] as number, 0)}.`,
				),
			},
			{
				title: "Growth that slows to the economy's",
				text: `Revenue grew ${pct(cagr, 1)} a year from 2015 to 2025. In the Base scenario growth is ${pct(growth.base[y2027] as number, 0)} in 2027 and slows each year towards ${pct(v.terminalGrowth)}: the Bank of England's 2% inflation target plus the 1.4% productivity growth the Office for Budget Responsibility expects. Bear ends at ${pct(growth.bear[last] as number)} and Bull at ${pct(growth.bull[last] as number)}.`,
			},
			{
				title: "A margin that fades",
				text: `From 2028 the part of the operating margin above an ordinary company's ${pct(v.ordinaryMargin)} shrinks by ${pct(v.fade, 2)} of itself each year: the rate at which national leaders of online property and car classifieds lost the lead from 2010 to 2025. The Base operating margin goes from ${pct(margin.base[lastReported] as number)} in 2025 to ${pct(margin.base[last] as number)} in 2056.`,
			},
			{
				title: "Two events valued apart",
				text: "The claim and a possible bid are valued outside the forecast, each from the record of comparable cases: 78 collective actions at the Competition Appeal Tribunal for the claim, and Takeover Panel statistics with 14 past takeovers of similar companies for the bid.",
				figures: [
					{ value: pence(v.newman), label: "expected cost of the Newman claim, after tax" },
					{ value: pct(v.bidProbability), label: "chance of a firm takeover offer within two years" },
				],
			},
		],
	},
	method: {
		title: "Method in brief",
		steps: [
			{ title: "Forecast", text: "Revenue is built from advertiser numbers and revenue per advertiser, and costs from headcount and pay, to 2056 in three scenarios. Each driver runs as one line from its reported years; from 2037 every driver moves in a straight line to the steady state of the terminal value." },
			{ title: "Discounted cash flow", text: `Free cash flow to the firm, after share-based payments and lease payments, is discounted at a weighted average cost of capital (WACC) of ${pct(v.wacc, 2)}. The terminal value after 2056 grows at ${pct(v.terminalGrowth)} and makes up ${pct(v.terminalShare, 0)} of the enterprise value.` },
			{ title: "Value per share", text: `The probability-weighted value, less the expected cost of the Newman claim, plus the expected gain from a bid above the standalone value, over ${v.dilutedShares.toLocaleString("en-GB")}m diluted shares at 31 December 2026.` },
			{ title: "Cross-checks", text: `Trading multiples of 14 listed peers, 14 past takeovers, 1,000 Monte Carlo runs, adjusted present value and free cash flow to equity. At the share price, revenue would have to grow ${pct(v.reverseGrowth)} a year from 2025 to 2056, against ${pct(v.baseGrowth)} in the Base scenario.` },
		],
	},
	runs: {
		title: "One thousand runs",
		text: `Each run of the Base scenario draws seven inputs at random: growth in revenue per advertiser and how fast it slows, growth in advertisers, other operating costs, the terminal growth rate, the weighted average cost of capital and the fade of the margin. ${pct(runStats.above(latest.price), 0)} of the ${runStats.count.toLocaleString("en-GB")} values lie above the share price, and the middle 80% fall between ${pence(field.find((f) => f.label.startsWith("Monte Carlo"))!.low)} and ${pence(field.find((f) => f.label.startsWith("Monte Carlo"))!.high)}.`,
		note: "Values before the Newman claim and without a takeover bid. Each dot stands for ten runs.",
	},
	research: {
		title: "Research in numbers",
		items: [
			{ value: "20", label: "years of Rightmove's annual and half-year results, read in full" },
			{ value: "153", label: "company-years of history from 11 listed portals" },
			{ value: "2,115", label: "lines of peers' cash flow statements checked against the reports" },
			{ value: "78", label: "collective actions at the Competition Appeal Tribunal, coded one by one" },
			{ value: "22", label: "national markets for online property and car classifieds, traced from 2010" },
		],
	},
	report: {
		title: "The full report",
		text: "The full report sets out the valuation in ten sections, from the company and its market to the method and sources, with every figure and chart behind this summary.",
	},
	download: {
		title: "Download",
		text: "The full report as a PDF, and the workbook: fourteen sheets of formulas on figures typed in from public sources, each with its source named beside it.",
		abridged: "The download is abridged. The series of share prices and index levels and the analysts' forecasts are left out, since their licences (Yahoo Finance, FTSE Russell, Modular Finance) do not allow them to be passed on. The figures calculated from them, such as betas, returns and multiples, stay as values; every other formula stays.",
	},
};
