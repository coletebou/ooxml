import { describe, expect, it } from 'vitest';
import { twips } from '../index';
import type { LayoutBlock, LayoutTableRow } from './input';
import { layoutSections } from './page-flow';
import type { LayoutTableBox } from './result';

// Guard: a table row none of whose lines fit in the space left at the page foot moves to the next page whole, laid out
// as at its start, so its cell paragraphs keep their space before. In a Word document (Letter, Arial 10 pt,
// compatibility mode 15: a heading row and 45 one-line rows whose cell paragraphs have 4 pt before and after, set
// directly or by a paragraph style) the first row on every page is 25.92 pt below the heading. Splitting such a row
// into an empty piece and a continuation that starts at its first line would make the first row on the next page lose
// its space before (21.8 pt on page 2).
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };
type ParagraphBlock = Extract<LayoutBlock, { kind: 'paragraph' }>;
// 150 twips = 10 px before and after, so every one-line row is 40 px.
const spaced = (id: string): ParagraphBlock => ({
	kind: 'paragraph',
	id,
	runs: [{ text: id }],
	spacingBeforeTwips: twips(150),
	spacingAfterTwips: twips(150),
});
const plain = (id: string): ParagraphBlock => ({ kind: 'paragraph', id, runs: [{ text: id }] });
const row = (ids: string[], isHeader = false): LayoutTableRow => ({
	isHeader,
	cells: [{ paragraphs: ids.map(spaced) }],
});

/** Per page, each table row's id (a repeated heading starred), its height and its first paragraph's top. A page is 200 px. */
function rows(blocks: LayoutBlock[]) {
	const result = layoutSections(
		{
			sections: [
				{
					page: {
						widthPx: 400,
						heightPx: 200,
						marginTopPx: 0,
						marginRightPx: 0,
						marginBottomPx: 0,
						marginLeftPx: 0,
					},
					blocks,
				},
			],
		},
		measurer,
	);
	return result.pages.map((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'table'
					? (block as LayoutTableBox).rows.map((r) => ({
							id: `${r.cells[0]?.[0]?.blockId ?? '-'}${r.repeated ? '*' : ''}`,
							heightPx: r.heightPx,
							textTopPx: r.cells[0]?.[0]?.yPx,
						}))
					: [],
			),
		),
	);
}

describe('a table row whose first line does not fit at the page foot', () => {
	it('moves on whole with its space before, under the repeated heading', () => {
		// 20 px of text, then a 40 px heading and three 40 px rows leave 20 px: r4 needs 30 px for its first line.
		const pages = rows([
			plain('p'),
			{
				kind: 'table',
				id: 't',
				rows: [row(['h'], true), ...['r1', 'r2', 'r3', 'r4'].map((id) => row([id]))],
			},
		]);
		expect(pages).toHaveLength(2);
		expect(pages[0]!.map((r) => r.id)).toEqual(['h', 'r1', 'r2', 'r3']);
		expect(pages[1]).toEqual([
			{ id: 'h*', heightPx: 40, textTopPx: 10 },
			{ id: 'r4', heightPx: 40, textTopPx: 10 },
		]);
	});

	it('moves on whole when the table has no heading row', () => {
		const pages = rows([
			plain('p'),
			plain('q'),
			plain('s'),
			{ kind: 'table', id: 't', rows: ['r1', 'r2', 'r3', 'r4'].map((id) => row([id])) },
		]);
		expect(pages[1]).toEqual([{ id: 'r4', heightPx: 40, textTopPx: 10 }]);
	});

	it('still splits a row whose first line fits, continuing it on the next page', () => {
		// 30 px (p and its space after), the heading and two rows use 150 px; 50 px are left. In the last row a
		// ends at 30 px and fits; b would end at 60 px, so it continues on page 2.
		const pages = rows([
			{ ...plain('p'), spacingAfterTwips: twips(150) },
			{
				kind: 'table',
				id: 't',
				rows: [row(['h'], true), row(['r1']), row(['r2']), row(['a', 'b'])],
			},
		]);
		expect(pages[0]!.map((r) => r.id)).toEqual(['h', 'r1', 'r2', 'a']);
		expect(pages[1]!.map((r) => r.id)).toEqual(['h*', 'b']);
	});
});
