// The words of the summary and of the full report's cover. Figures come from
// the workbook export; a sentence that depends on a figure checks it, so
// the build stops instead of publishing a claim the figures no longer support.
import { v, latest, field, portals, runStats, growth, years, lastReported, pence, pct } from "./data";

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
const revenue = v.base.revenue;
const cagr = ((revenue[lastReported] as number) / (revenue[0] as number)) ** (1 / lastReported) - 1;
const I = v.implied;
const base = s.base.value;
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
		title: "From the forecast to one value",
		intro: "The value per share is built in three steps, each marked in the chart.",
		steps: [
			{
				keys: "bear bull base skew weighted",
				title: "The forecast",
				text: `A discounted cash flow (DCF) forecast to 2056 is worth ${pence(s.base.value, 1)} a share with every driver at its central estimate. A thousand simulated runs around it average ${pence(v.expectedDcf, 1)}, because growth compounds and high outcomes add more than low ones take away. Bear at ${pence(s.bear.value, 0)} and Bull at ${pence(s.bull.value, 0)}, with every driver at its 10th or 90th percentile at once, mark the tails.`,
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
			portals[0].share > 0.75 && I.growth < I.baseGrowth && I.wacc > v.wacc && I.fade > v.fade,
			`Rightmove took ${pct(portals[0].share, 0)} of the revenue of the UK's three property portals in 2025, at an underlying operating margin of ${pct(v.base.underlyingMargin[lastReported] as number, 0)}. Five assumptions about how long that lasts carry the valuation; most other lines of the forecast hardly move it. The full report sets out the case for and against each.`,
		),
		points: [
			{
				tag: "Q1",
				title: "How long can revenue per advertiser outgrow the economy?",
				href: "q-pricing",
				text: `Revenue grew ${pct(cagr, 1)} a year from 2015 to 2025, but guidance for 2026 was cut twice. Base follows guidance to ${pct(growth.base[y2027] as number, 0)} in 2027 and lets growth slow each year towards ${pct(v.terminalGrowth)}; a branch would then pay Rightmove ${pct(v.takeRate.share2036[1])} of its revenue in 2036 against ${pct(v.takeRate.share)} today. This one assumption moves the value by more than any other. The share price implies revenue growth of ${pct(I.growth)} a year to 2036, against ${pct(I.baseGrowth)}.`,
			},
			{
				tag: "Q2",
				title: "Do AI assistants take the search away from the portal?",
				href: "q-ai",
				text: `Less than 1% of Rightmove's traffic comes from AI assistants, and the listings belong to agents who pay it for enquiries. The model still treats the lead as something that can be lost: from 2028 the margin above an ordinary company's ${pct(v.ordinaryMargin)} shrinks by ${pct(v.fade, 2)} of itself each year, the rate at which leading portals lost the lead from 2010 to 2025. The share price implies ${pct(I.fade, 2)}.`,
			},
			{
				tag: "Q3",
				title: "What is the right discount rate?",
				href: "q-rate",
				text: `The cash flows are discounted at ${pct(v.wacc, 2)}. The UK's credit risk is counted once, in the equity risk premium, and taken out of the gilt yield. The share price implies ${pct(I.wacc, 2)}.`,
				figures: [
					{ value: pct(v.wacc, 2), label: "weighted average cost of capital used" },
					{ value: pct(I.wacc, 2), label: "implied by the share price" },
				],
			},
			{
				tag: "Q4",
				title: "Do advertisers stay through a housing downturn?",
				href: "q-housing",
				text: `Agents pay per branch, whatever they sell, and revenue fell in only two of the last nineteen years. Sales agreed were 9% lower in the autumn of 2026 and forecasters expect recovery from 2028. Base holds the number of branches flat; a decade of decline at the 10th percentile would cost ${pence(base - branchesLow, 0)} a share.`,
				figures: [
					{ value: pct(branches.low, 1), label: "growth of agency branches a year at the 10th percentile" },
					{ value: pence(branchesLow), label: "Base value per share with it" },
				],
			},
			{
				tag: "Q5",
				title: "How much are the claim and a bid worth?",
				href: "q-events",
				text: "Both are valued outside the forecast, each from the record of comparable cases: 78 collective actions at the Competition Appeal Tribunal for the claim, and Takeover Panel statistics with 14 past takeovers of similar companies for the bid.",
				figures: [
					{ value: pence(v.newman), label: "expected cost of the Newman claim, after tax" },
					{ value: pct(v.bidProbability), label: "chance of a firm takeover offer within two years" },
				],
			},
			{
				tag: "P",
				title: "What does the share price assume?",
				href: "q-map",
				text: `Without the claim, the chance of a bid and the spread of outcomes, the share price stands for a Base value of ${pence(I.dcf)}, against ${pence(base)} calculated. Revenue growth ${((I.baseGrowth - I.growth) * 100).toFixed(1)} percentage points a year lower, a discount rate ${((I.wacc - v.wacc) * 100).toFixed(2)} points higher or a faster loss of the lead would each close the gap alone.`,
				figures: [
					{ value: pct(I.growth), label: "revenue growth a year to 2036 that the share price implies" },
					{ value: pct(I.baseGrowth), label: "in the Base scenario" },
				],
			},
		],
	},
	method: {
		title: "Method in brief",
		steps: [
			{ title: "Forecast", text: "Revenue is built from advertiser numbers and revenue per advertiser, and costs from headcount and pay, to 2056. Each driver runs as one line from its reported years; from 2037 every driver moves in a straight line to the steady state of the terminal value. A forecast balance sheet ties profit, cash and capital together in every year." },
			{ title: "Discounted cash flow", text: `Free cash flow to the firm, after share-based payments and lease payments, is discounted at a weighted average cost of capital (WACC) of ${pct(v.wacc, 2)}. The terminal value after 2056 grows at ${pct(v.terminalGrowth)} and makes up ${pct(v.terminalShare, 0)} of the enterprise value.` },
			{ title: "Value per share", text: `The expected value of the forecast, taken as the mean of 1,000 simulated runs, less the expected cost of the Newman claim, plus the expected gain from a bid above the standalone value, over ${v.dilutedShares.toLocaleString("en-GB")}m diluted shares at 31 December 2026.` },
			{ title: "Cross-checks", text: "Trading multiples of 14 listed peers, 14 past takeovers, adjusted present value and free cash flow to equity, and what the share price itself implies for growth, the discount rate and the loss of the lead." },
		],
	},
	runs: {
		title: "One thousand runs",
		text: `Each run of the Base scenario draws seven drivers at random: growth in revenue per advertiser and how fast it slows, growth in advertisers, other operating costs, the terminal growth rate, the weighted average cost of capital and the fade of the margin. The mean of the runs, ${pence(v.expectedDcf)}, is the expected value of the forecast. ${pct(runStats.above(latest.price), 0)} of the ${runStats.count.toLocaleString("en-GB")} values lie above the share price, and the middle 80% fall between ${pence(field.find((f) => f.label.startsWith("Monte Carlo"))!.low)} and ${pence(field.find((f) => f.label.startsWith("Monte Carlo"))!.high)}.`,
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
		text: "The full report opens with the questions that decide the value, the case for and against each and what the share price implies. Ten sections follow, from the company and its market to the method and sources, with every figure and chart behind this summary.",
	},
	download: {
		title: "Download",
		text: "The full report as a PDF, and the workbook: fourteen sheets of formulas on figures typed in from public sources, each with its source named beside it.",
		abridged: "The download is abridged. The series of share prices and index levels and the analysts' forecasts are left out, since their licences (Yahoo Finance, FTSE Russell, Modular Finance) do not allow them to be passed on. The figures calculated from them, such as betas, returns and multiples, stay as values; every other formula stays.",
	},
};
