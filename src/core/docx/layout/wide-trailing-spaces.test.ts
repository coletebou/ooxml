// Word hangs trailing en spaces (U+2002) and em spaces (U+2003) past the end of a right-aligned or
// centred line, as it does ordinary spaces, and breaks after them. No-break (U+00A0) and thin (U+2009)
// spaces keep their width.
import { describe, expect, it } from 'vitest';
import { layoutParagraph } from './paragraph-layout';
import type { LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import { at } from './test-helpers';

// 10px per character, 20px lines.
const measurer: TextMeasurer = { widthOf: (text) => [...text].length * 10, lineHeightOf: () => 20 };
const noop = () => {};
const lines = (text: string, overrides: Partial<LayoutParagraph> = {}, width = 200) =>
	layoutParagraph(
		{ kind: 'paragraph', id: 'p', runs: [{ text }], ...overrides },
		width,
		measurer,
		noop,
	).lines;
const textOf = (fragments: { text: string }[]) => fragments.map((f) => f.text).join('');
const FIVE = (ch: string) => ch.repeat(5);

describe('wide trailing spaces', () => {
	for (const [name, ch] of [
		['en', '\u2002'],
		['em', '\u2003'],
	] as const) {
		it(`hang ${name} spaces after right-aligned and centred text`, () => {
			const right = at(lines(`Label${FIVE(ch)}`, { align: 'right' }), 0);
			expect(textOf(right.fragments)).toBe('Label');
			expect(at(right.fragments, 0).xPx).toBe(150);
			const centred = at(lines(`Label${FIVE(ch)}`, { align: 'center' }), 0);
			expect(at(centred.fragments, 0).xPx).toBe(75);
		});
	}

	for (const [name, ch] of [
		['no-break', '\u00a0'],
		['thin', '\u2009'],
	] as const) {
		it(`keep the width of ${name} spaces`, () => {
			const right = at(lines(`Label${FIVE(ch)}`, { align: 'right' }), 0);
			expect(textOf(right.fragments)).toBe(`Label${FIVE(ch)}`);
			expect(at(right.fragments, 0).xPx).toBe(100);
		});
	}

	it('break after an en space', () => {
		const wrapped = lines('aaaa\u2002bbbb', {}, 60);
		expect(wrapped.map((line) => textOf(line.fragments))).toEqual(['aaaa', 'bbbb']);
	});

	it('do not let a justified line squeeze en spaces to fit more text', () => {
		// 'a', ten en spaces, 'b', ' ', 'cc' is 150 px in 145: only the one ordinary space may squeeze, too little.
		const [first] = lines(`a${'\u2002'.repeat(10)}b cc dd`, { align: 'justify' }, 145);
		expect(textOf(first!.fragments)).toBe(`a${'\u2002'.repeat(10)}b`);
	});

	it('do not stretch en spaces in justified text', () => {
		const [first] = lines('aa\u2002bb cc dd ee', { align: 'justify' }, 120);
		const en = first!.fragments.find((fragment) => fragment.text === '\u2002');
		const space = first!.fragments.find((fragment) => fragment.text === ' ');
		expect(en?.widthPx).toBe(10);
		expect(space!.widthPx).toBeGreaterThan(10);
	});
});
