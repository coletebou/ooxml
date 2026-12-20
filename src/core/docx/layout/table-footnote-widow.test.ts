// A table in a document with footnotes splits its rows through the note-aware path, which chose a cut at any line
// bottom. A cell paragraph under widow and orphan control (Word's default) must still keep two lines on each side of
// the page break, as it does in a table without notes (`table-widow-cuts.test.ts`).
import { describe, expect, it } from 'vitest';
import type { LayoutParagraph, LayoutTable } from './input';
import { layoutSections } from './page-flow';

const measure = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 16 };
const lines = (id: string, count: number, widowControl?: boolean): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	...(widowControl === undefined ? {} : { widowControl }),
	runs: [{ text: Array.from({ length: count }, (_, i) => id + i).join('\n') }],
});
/** A header row that carries a footnote reference, then one row with a `count`-line paragraph. */
const table = (count: number, widowControl?: boolean): LayoutTable => ({
	kind: 'table',
	id: 'table',
	widthPx: 200,
	rows: [
		{
			cells: [
				{
					widthPx: 200,
					xPx: 0,
					paragraphs: [
						{
							kind: 'paragraph',
							id: 'head',
							runs: [{ text: 'H', footnoteReferenceId: 'n1' }],
							footnotes: [
								{
									id: 'n1',
									paragraphs: [{ kind: 'paragraph', id: 'n1p', runs: [{ text: 'note' }] }],
								},
							],
						},
					],
				},
			],
		},
		{ cells: [{ widthPx: 200, xPx: 0, paragraphs: [lines('body', count, widowControl)] }] },
	],
});
/** The lines of the body paragraph on each page, for a page whose room differs by `room` lines. */
function split(count: number, room: number, widowControl?: boolean) {
	const result = layoutSections(
		{
			sections: [
				{
					page: {
						widthPx: 200,
						heightPx: 16 * room,
						marginTopPx: 0,
						marginRightPx: 0,
						marginBottomPx: 0,
						marginLeftPx: 0,
					},
					blocks: [table(count, widowControl)],
				},
			],
		},
		measure,
	);
	return result.pages.map((page) =>
		page.columns[0]!.blocks.flatMap((block) =>
			block.kind === 'table'
				? block.rows.flatMap((row) =>
						row.cells.flatMap((cell) =>
							cell.filter((box) => box.blockId === 'body').map((box) => box.lines.length),
						),
					)
				: [],
		),
	);
}

/** A single row whose `count`-line paragraph carries its note marker on the last line. */
function markerSplit(count: number, room: number) {
	const table: LayoutTable = {
		kind: 'table',
		id: 'table',
		widthPx: 200,
		rows: [
			{
				cells: [
					{
						widthPx: 200,
						xPx: 0,
						paragraphs: [
							{
								...lines('body', count),
								runs: [
									{ text: Array.from({ length: count }, (_, i) => 'body' + i).join('\n') },
									{ text: 'M', footnoteReferenceId: 'n1' },
								],
								footnotes: [
									{
										id: 'n1',
										paragraphs: [{ kind: 'paragraph', id: 'n1p', runs: [{ text: 'note' }] }],
									},
								],
							},
						],
					},
				],
			},
		],
	};
	const result = layoutSections(
		{
			sections: [
				{
					page: {
						widthPx: 200,
						heightPx: 16 * room,
						marginTopPx: 0,
						marginRightPx: 0,
						marginBottomPx: 0,
						marginLeftPx: 0,
					},
					blocks: [table],
				},
			],
		},
		measure,
	);
	return result.pages.map((page) =>
		page.columns[0]!.blocks.flatMap((block) =>
			block.kind === 'table'
				? block.rows.flatMap((row) =>
						row.cells.flatMap((cell) =>
							cell.filter((box) => box.blockId === 'body').map((box) => box.lines.length),
						),
					)
				: [],
		),
	);
}

describe('a table row split beside footnotes and widow control', () => {
	it('leaves two lines behind rather than strand the last line on the next page', () => {
		// Six of the seven lines fit: widow control carries a second line over instead of one.
		expect(split(7, 9)).toEqual([[5], [2]]);
	});
	it('still splits after the sixth line when widow control is off', () => {
		expect(split(7, 9, false)).toEqual([[6], [1]]);
	});
	it('splits where the lines fit when widow control moves nothing', () => {
		// Eight lines, six fit, two remain: nothing to move.
		expect(split(8, 9)).toEqual([[6], [2]]);
	});
	it("keeps the cut the note gives when the moved last line carries the paragraph's own marker", () => {
		// The ninth line holds the marker and its note does not fit with it: one line moves, as in Word.
		const rows = markerSplit(9, 10);
		expect(rows).toEqual([[8], [1]]);
	});
});
