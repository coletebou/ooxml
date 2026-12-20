// Arial Narrow text is measured with its own advance widths, and a few faces a browser cannot
// measure (Arial Narrow, Symbol, Segoe UI Symbol) carry their own line height and ascent. Without
// them a callout set in Arial Narrow was measured as a guess (half an em a character) and wrapped
// early.
import { describe, expect, it } from 'vitest';
import {
	designAscentEm,
	designLineHeightEm,
	designTextWidthEm,
	hasDesignAdvances,
} from './advance-width';

describe('Arial Narrow design advance widths', () => {
	it('measures Arial Narrow, regular and bold', () => {
		expect(hasDesignAdvances('Arial Narrow')).toBe(true);
		// A digit is 934 of 2048 units in Arial Narrow (Arial's 1139, condensed to 82 percent).
		expect(designTextWidthEm('0', 'Arial Narrow')).toBeCloseTo(934 / 2048, 3);
		expect(designTextWidthEm('0', 'arial narrow', true)).toBeCloseTo(934 / 2048, 3);
		// Bold is wider where the faces differ ("!" 467 vs 559 of 2048).
		expect(designTextWidthEm('!', 'Arial Narrow', true)!).toBeGreaterThan(
			designTextWidthEm('!', 'Arial Narrow')!,
		);
	});

	it('is narrower than Arial for the same text, and still does not guess', () => {
		const text = 'The quick brown fox jumps over the lazy dog.';
		const narrow = designTextWidthEm(text, 'Arial Narrow')!;
		expect(narrow / designTextWidthEm(text, 'Arial')!).toBeCloseTo(0.82, 2);
		expect(designTextWidthEm('é', 'Arial Narrow')).toBeUndefined();
	});

	// The face a browser falls back to for Arial Narrow measures a line as its typo box (1.07 em),
	// so its lines came out about a pixel short of Word's.
	it("gives Arial Narrow its own single line, as tall as Arial's, and nothing for other faces", () => {
		const narrow = designLineHeightEm(' Arial Narrow ')!;
		expect(narrow).toBeCloseTo(2350 / 2048, 4);
		expect(Math.abs(narrow - 1.15)).toBeLessThan(0.005);
		expect(designLineHeightEm('Arial')).toBeUndefined();
		expect(designLineHeightEm('Calibri')).toBeUndefined();
	});

	it('gives Symbol its own line height and ascent, and no ascent to other faces', () => {
		expect(designLineHeightEm('Symbol')).toBeCloseTo(2509 / 2048, 4);
		expect(designAscentEm(' symbol ')).toBeCloseTo(2059 / 2048, 4);
		expect(designAscentEm('Arial')).toBeUndefined();
		expect(designAscentEm('Arial Narrow')).toBeUndefined();
	});

	it('gives Segoe UI Symbol its own line height and ascent', () => {
		expect(designLineHeightEm('Segoe UI Symbol')).toBeCloseTo((2210 + 514) / 2048, 4);
		expect(designAscentEm('segoe ui symbol')).toBeCloseTo(2210 / 2048, 4);
	});
});
