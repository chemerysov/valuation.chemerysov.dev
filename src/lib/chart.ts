export type Variant = "swiss" | "drafting" | "couture" | "soft";

// Thickness and corner of bars in each direction.
export const bars: Record<Variant, { column: number; row: number; round: boolean }> = {
	swiss: { column: 30, row: 12, round: false },
	drafting: { column: 32, row: 12, round: false },
	couture: { column: 12, row: 6, round: false },
	soft: { column: 30, row: 14, round: true },
};

export const linear = (d0: number, d1: number, r0: number, r1: number) => (v: number) =>
	r0 + ((v - d0) / (d1 - d0)) * (r1 - r0);

export const r1 = (x: number) => Math.round(x * 10) / 10;
