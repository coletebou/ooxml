import { describe, expect, it } from 'vitest';

import { orderedColorTransforms } from './ordered-color-transforms';

const apply = (r: number, g: number, b: number, ...pairs: [string, string][]) => {
	const out = orderedColorTransforms(
		{ r, g, b },
		pairs.map(([name, value]) => ({ name, value })),
	);
	return [out.r, out.g, out.b].map(Math.round);
};

describe('document-order colour transforms', () => {
	it('applies the RGB channel transforms (ECMA-376 Part 1, 20.1.2.3)', () => {
		expect(apply(0, 255, 0, ['red', '100000'])).toEqual([255, 255, 0]);
		expect(apply(0, 0, 255, ['blueMod', '50000'])).toEqual([0, 0, 128]);
		expect(apply(0, 0, 255, ['blueOff', '-20000'])).toEqual([0, 0, 204]);
		expect(apply(0, 0, 255, ['greenOff', '100%'])).toEqual([0, 255, 255]);
	});

	it('clamps a channel to its range and ignores an unreadable value', () => {
		expect(apply(128, 64, 32, ['redMod', '300000'])).toEqual([255, 64, 32]);
		expect(apply(128, 64, 32, ['blueOff', '-50000'])).toEqual([128, 64, 0]);
		expect(apply(128, 64, 32, ['green', 'x'])).toEqual([128, 64, 32]);
		// Exact .5 ties round as in the fixed-order resolver.
		expect(apply(20, 0, 0, ['redOff', '50000'])).toEqual([148, 0, 0]);
		expect(apply(9, 0, 0, ['redMod', '250000'])).toEqual([23, 0, 0]);
	});

	it('applies them at their position in the list', () => {
		expect(apply(128, 64, 32, ['red', '0'], ['inv', ''])).toEqual([255, 191, 223]);
		expect(apply(128, 64, 32, ['inv', ''], ['red', '0'])).toEqual([0, 191, 223]);
	});
});
