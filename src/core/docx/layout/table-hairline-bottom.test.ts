// The bottom rule of a row may run past the body's bottom only when it is a real rule (a double rule). A hairline
// does not: a row whose single 0.5 pt rule would end a fraction of a pixel below the body goes to the next page, as
// Word renders an empty last row of a table, with the header row repeated above it.
import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutBlock, LayoutBorder, LayoutTable } from './input';
import type { TextMeasurer } from './measure';
import { twips } from '../index';
import { pxToTwips } from './units';
import { at } from './test-helpers';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, text = 'x') => ({
	kind: 'paragraph' as const,
	id,
	runs: [{ text }],
});
const rule = (widthPx: number, style: LayoutBorder['style'] = 'solid'): LayoutBorder => ({
	style,
	widthPx,
	color: '#000000',
});

function pagesOf(border: LayoutBorder, spaceAfterPx: number, lines = 1) {
	const edges = { top: border, bottom: border, left: border, right: border };
	const table: LayoutTable = {
		kind: 'table',
		id: 't',
		widthPx: 600,
		rows: [
			{
				cells: [
					{
						paragraphs: Array.from({ length: lines }, (_, index) => paragraph(`l${index + 1}`)),
						widthPx: 600,
						borders: edges,
					},
				],
			},
		],
	};
	const blocks: LayoutBlock[] = [
		...Array.from({ length: 36 }, (_, index) => paragraph(`p${index}`)),
		{ ...paragraph('p36'), spacingAfterTwips: twips(pxToTwips(spaceAfterPx)) },
		table,
	];
	return layoutDocument({ sections: [{ page, blocks }] }, measurer).pages;
}

describe('a row whose bottom rule would pass the body bottom', () => {
	// 740 px of lines, 38.6 of space after, a 1 px top rule and a line (20): 799.6 of 800; the bottom rule ends at 800.6.
	it('moves on when the rule is a hairline', () => {
		expect(pagesOf(rule(1), 38.6)).toHaveLength(2);
		const second = at(at(pagesOf(rule(1), 38.6), 1).columns, 0).blocks;
		expect(second.some((box) => box.kind === 'table')).toBe(true);
	});

	it('stays when the rule is a double rule', () => {
		expect(pagesOf(rule(3, 'double'), 16, 2)).toHaveLength(1);
	});

	it('stays when the whole row, rule included, fits', () => {
		expect(pagesOf(rule(1), 37)).toHaveLength(1);
	});
});
