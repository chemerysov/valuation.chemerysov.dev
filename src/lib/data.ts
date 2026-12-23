import v from "../data/valuation.json";
import close from "../data/latest.json";

export { v };

// The latest closing price on the London Stock Exchange, typed in by hand. The
// summary compares the value with it; the full report keeps v.price, the close
// on the valuation date, on which the workbook's figures are calculated.
export const latest = {
	price: close.close,
	date: new Date(`${close.date}T00:00:00Z`).toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric", timeZone: "UTC" }),
};

export const years = v.years.map((y) => Number(y.slice(0, 4)));
export const lastReported = years.indexOf(2025);
export const label = (i: number) => v.years[i];

const MINUS = "−";
// Halves round up, as in Excel: 17.55% shows as 17.6%, although 0.1755 * 100
// is stored as 17.549999...
const num = (x: number, d: number) =>
	(Math.round(Math.abs(x) * 10 ** d + 1e-7) / 10 ** d).toLocaleString("en-GB", { minimumFractionDigits: d, maximumFractionDigits: d });

export const pence = (x: number, d = 0) => `${x < 0 ? MINUS : ""}${num(x, d)}p`;
export const signedPence = (x: number, d = 1) => `${x < 0 ? MINUS : "+"}${num(x, d)}p`;
export const pct = (x: number, d = 1) => `${x < 0 ? MINUS : ""}${num(x * 100, d)}%`;
export const gbp = (x: number, d = 1) => `${x < 0 ? MINUS : ""}£${num(x, d)}m`;
export const gbpbn = (x: number, d = 2) => `${x < 0 ? MINUS : ""}£${num(x / 1000, d)}bn`;
export const mult = (x: number, d = 1) => `${num(x, d)}x`;
export const plain = (x: number, d = 0) => `${x < 0 ? MINUS : ""}${num(x, d)}`;
export const pp = (x: number, d = 1) => `${x < 0 ? MINUS : "+"}${num(x * 100, d)} pp`;
export const signedPct = (x: number, d = 1) => `${x < 0 ? MINUS : "+"}${num(x * 100, d)}%`;

// The year axes: Valuation and Bear_and_Bull run 2015-2056, Assumptions 2006-2056.
export const Y0 = 2015;
export const A0 = 2006;
export const at = (series: (number | null)[], year: number, from = Y0) => series[year - from] as number;
export const span = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, k) => from + k);
export const slice = (series: (number | null)[], start: number, end: number, from = Y0) => series.slice(start - from, end - from + 1);

export type Step = {
	key: string;
	label: string;
	sub: string;
	// A tail stands at its own value; the bridge then runs from the Base
	// value through each change to the expected value.
	kind: "scenario" | "delta" | "total";
	value: number;
	note: string;
};

const s = v.scenarios;
const tail = (key: "bear" | "bull", label: string, at: string): Step => ({
	key,
	label,
	sub: at,
	kind: "scenario",
	value: s[key].value,
	note: `${label} scenario, every driver at its ${at} percentile at once: ${pence(s[key].value, 1)} a share`,
});
export const bridge: Step[] = [
	tail("bear", "Bear", "10th"),
	tail("bull", "Bull", "90th"),
	{ key: "base", label: "Base", sub: "DCF value", kind: "total", value: s.base.value, note: "Base scenario: every driver at its central estimate" },
	{ key: "skew", label: "Spread", sub: "of runs", kind: "delta", value: v.shift.meanWithout - s.base.value, note: "The mean of 1,000 simulated values without a technology shift, less the Base value: outcomes above Base add more than those below take away" },
	{ key: "shift", label: "Chance", sub: "of AI shift", kind: "delta", value: v.shift.cost, note: `${pct(v.shift.chance, 0)} chance that AI assistants become the place where a search for a home starts, and ${pct(v.shift.loss.base, 0)} that Rightmove then loses the lead` },
	{ key: "weighted", label: "Expected", sub: "DCF value", kind: "total", value: v.expectedDcf, note: "Expected DCF value: the mean of 1,000 simulated values" },
	{ key: "newman", label: "Newman", sub: "claim", kind: "delta", value: -v.newman, note: "Expected cost of the Newman claim, after tax, present value" },
	{ key: "standalone", label: "Standalone", sub: "value", kind: "total", value: v.standalone, note: "Value of the business on its own" },
	{ key: "bid", label: "Chance", sub: "of a bid", kind: "delta", value: v.expected - v.standalone, note: `${pct(v.bidProbability)} chance of a firm offer within two years, at an assumed ${pence(v.bidPrice)}` },
	{ key: "expected", label: "Expected", sub: "value", kind: "total", value: v.expected, note: "Expected value with the chance of a takeover bid" },
];

export type Range = { label: string; group: "intrinsic" | "market" | "control" | "reference"; low: number; high: number; basis: string };

const SHORT: [string, string, Range["group"]][] = [
	["Discounted cash flow (DCF) value: Bear", "DCF, Bear to Bull", "intrinsic"],
	["Discounted cash flow (DCF) value, Base", "DCF Base, WACC 1 pp either side", "intrinsic"],
	["Monte Carlo", "Monte Carlo, 10th to 90th percentile", "intrinsic"],
	["Trading multiples: price", "Peers: price / FCF", "market"],
	["Trading multiples: enterprise", "Peers: EV / unlevered FCF", "market"],
	["Trading multiples, regression", "Peers, regression-adjusted", "market"],
	["Rightmove's price / earnings", "P/E relative to Auto Trader", "market"],
	["Precedent transactions", "Past takeovers of similar companies", "control"],
	["Price of a takeover offer", "Assumed price of a takeover offer", "control"],
	["Share price over the last 52 weeks", "52-week trading range", "reference"],
];

export const field: Range[] = v.field.map((f) => {
	const m = SHORT.find(([start]) => f.method.startsWith(start));
	return { label: m ? m[1] : f.method, group: m ? m[2] : "market", low: f.low, high: f.high, basis: f.basis };
});

type Series = { base: (number | null)[]; bear: (number | null)[]; bull: (number | null)[] };
const series = (k: "revenueGrowth" | "operatingMargin"): Series => ({ base: v.base[k], bear: v.bear[k], bull: v.bull[k] });
export const growth = series("revenueGrowth");
export const margin = series("operatingMargin");

export const portals = (() => {
	const p = v.portals2025;
	const total = p.rightmove + p.zoopla + p.onTheMarket;
	return [
		{ name: "Rightmove", value: p.rightmove, share: p.rightmove / total },
		{ name: "Zoopla", value: p.zoopla, share: p.zoopla / total },
		{ name: "OnTheMarket", value: p.onTheMarket, share: p.onTheMarket / total },
	];
})();

const runs = v.monteCarlo;
export const runStats = {
	count: runs.length,
	mean: runs.reduce((a, b) => a + b, 0) / runs.length,
	p10: runs[Math.floor(runs.length * 0.1)],
	p90: runs[Math.floor(runs.length * 0.9)],
	// The share of runs above a price.
	above: (price: number) => runs.filter((x) => x > price).length / runs.length,
};
// One dot for each tenth of a percentile band: the run at its middle.
export const runDots = Array.from({ length: 100 }, (_, i) => runs[Math.floor((i + 0.5) * (runs.length / 100))]);
