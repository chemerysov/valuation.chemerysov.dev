export type Variant = "swiss" | "drafting" | "couture" | "soft";

// Thickness and corner of bars in each direction.
export const bars: Record<Variant, { column: number; row: number; round: boolean }> = {
	swiss: { column: 30, row: 12, round: false },
	drafting: { column: 32, row: 12, round: false },
	couture: { column: 12, row: 6, round: false },
	soft: { column: 30, row: 14, round: true },
};

// Chart text is 12 units high. Each layout is drawn narrower than it is shown,
// so that the text reads at about 14px on a computer or tablet and 13px on a
// phone: drawn() gives the units for a shown width.
export const drawn = (shown: number) => Math.round(shown / 1.17);
export const MID = drawn(820);
export const PHONE = 332;

export const linear = (d0: number, d1: number, r0: number, r1: number) => (v: number) =>
	r0 + ((v - d0) / (d1 - d0)) * (r1 - r0);

export const r1 = (x: number) => Math.round(x * 10) / 10;

// Stops the build when a chart is given a value its scale does not reach,
// which would be drawn outside the chart or cut off at its edge.
export function within(chart: string, [d0, d1]: [number, number], values: (number | null | undefined)[]) {
	const out = values.filter((x): x is number => typeof x === "number" && Number.isFinite(x) && (x < d0 || x > d1));
	if (out.length) throw new Error(`${chart}: ${out.join(", ")} outside the scale ${d0} to ${d1}`);
}
