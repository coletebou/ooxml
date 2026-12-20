import { describe, expect, it } from 'vitest';
import { symbolCharToUnicode } from '../text/symbol-fonts';
import { displayListLabel, symbolBulletWidthEm, symbolBullets } from './symbol-bullets';

describe('symbol bullet tables', () => {
	it.each(['Symbol', 'Wingdings'])('agree with the shared %s glyph table', (font) => {
		const table = symbolBullets(font)!;
		expect(table.size).toBeGreaterThan(10);
		for (const [byte, picture] of table) {
			const shared = symbolCharToUnicode(font, String.fromCharCode(0xf000 + byte));
			// Word names Wingdings F0FC U+2713 where the shared (PowerPoint) table has U+2714.
			if (font === 'Wingdings' && byte === 0xfc) expect(shared).toBe('✔');
			else expect([byte, picture]).toEqual([byte, shared]);
		}
	});
});

describe('displayListLabel', () => {
	it('draws a label that is only a soft hyphen as a hyphen (#433)', () => {
		expect(displayListLabel('­', 'Courier New')).toBe('-');
		expect(displayListLabel('a­b', 'Courier New')).toBe('a­b');
	});
});

describe('Symbol and Wingdings bullet labels', () => {
	it('draws the Wingdings diamonds Word draws', () => {
		expect(displayListLabel('\uf077', 'Wingdings')).toBe('\u2b25');
		expect(displayListLabel('\uf073', 'Wingdings')).toBe('\u2b27');
	});

	it('draws the Wingdings diamonds when the label has no font of its own', () => {
		expect(displayListLabel('\uf077')).toBe('\u2b25');
	});

	it('draws Symbol F02D as a minus sign and F0A8 as a diamond suit', () => {
		expect(displayListLabel('\uf02d', 'Symbol')).toBe('\u2212');
		expect(displayListLabel('\uf0a8', 'Symbol')).toBe('\u2666');
	});

	it('keeps the glyphs already mapped, in either font', () => {
		expect(displayListLabel('\uf0b7', 'Symbol')).toBe('\u2022');
		expect(displayListLabel('\uf0a7', 'Wingdings')).toBe('\u25aa');
		expect(displayListLabel('\uf0d8', 'Wingdings')).toBe('\u27a2');
		expect(displayListLabel('\uf0a7', 'Wingdings')).toBe('\u25aa');
	});

	it('keeps a round bullet for a code point the font does not know, and plain text as it is', () => {
		expect(displayListLabel('\uf02d', 'Wingdings')).toBe('\u2022');
		expect(displayListLabel('1.', 'Symbol')).toBe('1.');
	});
});

describe('symbolBulletWidthEm', () => {
	it("gives Symbol's bullets the widths of Word's PDFs, as code or picture", () => {
		expect(symbolBulletWidthEm('\u2022', 'Symbol')).toBeCloseTo(0.46, 3);
		expect(symbolBulletWidthEm('\uf0b7', 'Symbol')).toBeCloseTo(0.46, 3);
		expect(symbolBulletWidthEm('\u2212', 'Symbol')).toBeCloseTo(0.549, 3);
		expect(symbolBulletWidthEm('\u2192 ', 'symbol')).toBeCloseTo(0.986 + 0.25, 3);
	});

	it('leaves other fonts and characters to the measurer', () => {
		expect(symbolBulletWidthEm('\u2022', 'Calibri')).toBeUndefined();
		expect(symbolBulletWidthEm('\u2022a', 'Symbol')).toBeUndefined();
		expect(symbolBulletWidthEm('', 'Symbol')).toBeUndefined();
	});
});
