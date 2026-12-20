// A table of contents Word built with links (`\h`) marks every entry's text with the Hyperlink
// character style, yet Word draws the entries in their TOC styles, not as links. Outside the TOC
// field the same style still draws as a link.
import { describe, expect, it } from 'vitest';
import { resolveRunFormatting } from './run-formatting';
import type { RunStyleCatalog } from './run-style-model';

const catalogOf = (id: string): RunStyleCatalog => ({
	docDefaults: {},
	styles: {
		[id]: {
			id,
			type: 'character',
			name: 'Hyperlink',
			formatting: { underline: true, color: '#0563C1' },
		},
		Marked: { id: 'Marked', type: 'character', name: 'Marked', formatting: { color: '#FF0000' } },
	},
	warnings: [],
});

const toc = { instr: 'TOC \\o "1-3" \\h \\z \\u' };

describe('table of contents entries and the Hyperlink style', () => {
	it('leaves the Hyperlink style off a run in a TOC field result', () => {
		const runCatalog = catalogOf('Hyperlink');
		const entry = resolveRunFormatting(
			{ text: 'Entry', style: 'Hyperlink', field: toc },
			{ runCatalog },
		);
		expect(entry.underline).toBeUndefined();
		expect(entry.color).toBeUndefined();
	});

	it('knows the Hyperlink style by its name when the file gives it another id', () => {
		const runCatalog = catalogOf('Lienhypertexte');
		const entry = resolveRunFormatting(
			{ text: 'Entry', style: 'Lienhypertexte', field: toc },
			{ runCatalog },
		);
		expect(entry.underline).toBeUndefined();
	});

	it('keeps the style on a link outside a TOC and on a run of any other field', () => {
		const runCatalog = catalogOf('Hyperlink');
		const outside = resolveRunFormatting({ text: 'Site', style: 'Hyperlink' }, { runCatalog });
		const other = resolveRunFormatting(
			{ text: 'Site', style: 'Hyperlink', field: { instr: 'HYPERLINK "https://example.com"' } },
			{ runCatalog },
		);
		for (const found of [outside, other])
			expect(found).toMatchObject({ underline: true, color: '#0563C1' });
	});

	it('keeps another character style, and an entry formatted directly, in a TOC result', () => {
		const runCatalog = catalogOf('Hyperlink');
		expect(
			resolveRunFormatting({ text: 'Entry', style: 'Marked', field: toc }, { runCatalog }),
		).toMatchObject({ color: '#FF0000' });
		expect(
			resolveRunFormatting(
				{ text: 'Entry', style: 'Hyperlink', field: toc, underline: true },
				{ runCatalog },
			).underline,
		).toBe(true);
	});
});
