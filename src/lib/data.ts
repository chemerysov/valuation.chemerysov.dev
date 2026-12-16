import v from "../data/valuation.json";

export { v };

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
export const gbp = (x: number) => `£${num(x, 1)}m`;

export type Step = {
	key: string;
	label: string;
	sub: string;
	kind: "delta" | "total";
	value: number;
	note: string;
};

const s = v.scenarios;
export const bridge: Step[] = [
	{ key: "bear", label: "Bear", sub: `× ${pct(s.bear.weight, 0)}`, kind: "delta", value: s.bear.value * s.bear.weight, note: `Bear value ${pence(s.bear.value, 1)}, weighted ${pct(s.bear.weight, 0)}` },
	{ key: "base", label: "Base", sub: `× ${pct(s.base.weight, 0)}`, kind: "delta", value: s.base.value * s.base.weight, note: `Base value ${pence(s.base.value, 1)}, weighted ${pct(s.base.weight, 0)}` },
	{ key: "bull", label: "Bull", sub: `× ${pct(s.bull.weight, 0)}`, kind: "delta", value: s.bull.value * s.bull.weight, note: `Bull value ${pence(s.bull.value, 1)}, weighted ${pct(s.bull.weight, 0)}` },
	{ key: "weighted", label: "Weighted", sub: "DCF value", kind: "total", value: v.weighted, note: "Probability-weighted DCF value" },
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
	above: runs.filter((x) => x > v.price).length / runs.length,
};
// One dot for each tenth of a percentile band: the run at its middle.
export const runDots = Array.from({ length: 100 }, (_, i) => runs[Math.floor((i + 0.5) * (runs.length / 100))]);
