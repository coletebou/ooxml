// Arial Narrow's unhinted advances per 1000 em for printable ASCII (code points 32 to 126, in
// order), regular and bold, in the shape of design-advances.generated.ts. They are the advance
// widths (hmtx, 2048 units per em) of Liberation Sans Narrow 1.07.5, which is made
// metric-compatible with Arial Narrow (digits 934/2048 em in both), so a layout that measures
// Arial Narrow text gets its real widths instead of a guess that wraps early.
export const NARROW_DESIGN_ADVANCES: Readonly<
	Record<string, { readonly regular: string; readonly bold: string }>
> = {
	'arial narrow': {
		regular:
			'228.03 228.03 291.02 456.05 456.05 729 546.88 157.23 272.95 272.95 318.85 479 228.03 272.95 228.03 228.03 456.05 456.05 456.05 456.05 456.05 456.05 456.05 456.05 456.05 456.05 228.03 228.03 479 479 479 456.05 832.03 546.88 546.88 591.8 591.8 546.88 500.98 638.18 591.8 228.03 410.16 546.88 456.05 683.11 591.8 638.18 546.88 638.18 591.8 546.88 500.98 591.8 546.88 773.93 546.88 546.88 500.98 228.03 228.03 228.03 384.77 456.05 272.95 456.05 456.05 410.16 456.05 456.05 228.03 456.05 456.05 182.13 182.13 410.16 182.13 683.11 456.05 456.05 456.05 456.05 272.95 410.16 228.03 456.05 410.16 591.8 410.16 410.16 410.16 273.93 212.89 273.93 479',
		bold: '228.03 272.95 389.16 456.05 456.05 729 591.8 194.82 272.95 272.95 318.85 479 228.03 272.95 228.03 228.03 456.05 456.05 456.05 456.05 456.05 456.05 456.05 456.05 456.05 456.05 272.95 272.95 479 479 479 500.98 799.8 591.8 591.8 591.8 591.8 546.88 500.98 638.18 591.8 228.03 456.05 591.8 500.98 683.11 591.8 638.18 546.88 638.18 591.8 546.88 500.98 591.8 546.88 773.93 546.88 546.88 500.98 272.95 228.03 272.95 479 456.05 272.95 456.05 500.98 456.05 500.98 456.05 272.95 500.98 500.98 228.03 228.03 456.05 228.03 729 500.98 500.98 500.98 500.98 318.85 456.05 272.95 500.98 456.05 638.18 456.05 456.05 410.16 318.85 229.98 318.85 479',
	},
};

// A family's single line in em, from the font's own metrics, where the face a browser falls back to
// would measure it wrong.
export const DESIGN_LINE_HEIGHTS: Readonly<Record<string, number>> = {
	// hhea ascender 1916, descender 434 and line gap 0 of 2048 units, in every style: 1.1475 em
	// (Arial's is 1.15). The face a browser falls back to sets USE_TYPO_METRICS, so its line is the
	// typo box, 1.07 em, and every Arial Narrow line came out short. The browser is still asked for
	// the ascent, as it places the glyph.
	'arial narrow': (1916 + 434) / 2048,
	// Symbol, the face of Word's round list bullet, has no browser face, so its fallback measured an
	// Arial-sized line. Word gives a Symbol line of ascent 2059 plus descent 450 of 2048 units, no
	// line gap.
	symbol: (2059 + 450) / 2048,
	// Segoe UI Symbol, a face of Word's check box glyphs, has no browser face. Word gives it a line of
	// the face's own ascent 2210 plus descent 514 of 2048 units (no line gap).
	'segoe ui symbol': (2210 + 514) / 2048,
};

// A family's ascent in em where its line gap is known to be zero and the face a browser falls back
// to would place it wrong: Word raises a line holding a Symbol bullet larger than the text by
// 2059/2048 em of the bullet's size less the text's ascent and line gap.
export const DESIGN_ASCENTS: Readonly<Record<string, number>> = {
	symbol: 2059 / 2048,
	// An MS Gothic check box sits 1.01 em above its baseline, a Segoe UI Symbol one 2210/2048 em,
	// its own ascent.
	'ms gothic': 1.01,
	'segoe ui symbol': 2210 / 2048,
};
