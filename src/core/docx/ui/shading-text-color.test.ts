// Automatic text on a dark shading is white in Draft view, as Word draws it, and a light shading
// keeps the page's text color. The switch is `automaticTextColor`'s: 3B3B3B is dark, 3C3C3C is not.
import { describe, expect, it } from 'vitest';
import { paragraphBoxCss, shadingTextColor, tableCellStyle } from './table-render';

describe('automatic text color on a shading', () => {
	it('is white on a dark fill, with or without the hash', () => {
		for (const fill of ['#102040', '102040', '#000000', '3B3B3B', '#3b3b3b'])
			expect(shadingTextColor(fill), fill).toBe('#ffffff');
	});

	it('is left alone on a light fill and on anything that is not a color', () => {
		for (const fill of ['#DDEEFF', 'FFFF00', '3C3C3C', 'auto', '', 12, undefined, null])
			expect(shadingTextColor(fill), String(fill)).toBeUndefined();
	});

	it('colors a dark table cell and a dark paragraph shading, and only those', () => {
		expect(tableCellStyle({ shadingFill: '#102040' })).toContain('color:#ffffff');
		expect(tableCellStyle({ shadingFill: '#DDEEFF' })).not.toMatch(/(^|;)color:/);
		expect(tableCellStyle({})).not.toMatch(/(^|;)color:/);
		expect(paragraphBoxCss(undefined, '102040')).toContain('color:#ffffff');
		expect(paragraphBoxCss(undefined, 'FFEEAA').some((css) => css.startsWith('color:'))).toBe(
			false,
		);
	});
});
