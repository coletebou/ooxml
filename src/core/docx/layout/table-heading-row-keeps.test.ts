import { describe, expect, it } from 'vitest';
import type { LayoutBlock, LayoutTableRow } from './input';
import { layoutSections } from './page-flow';
import type { LayoutTableBox } from './result';

// A table whose rows are all heading rows (w:tblHeader). Word repeats none of them; it moves the table to a new
// page when it does not fit where it is, then breaks it like any other table. A keep-with-next paragraph before
// such a table needs room for the whole table, or for as much as fits a page when it is taller, because the
// table moves on whole.
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };
const row = (id: string, isHeader: boolean, cantSplit = false): LayoutTableRow => ({
	isHeader,
	...(cantSplit ? { cantSplit } : {}),
	cells: [{ paragraphs: [{ kind: 'paragraph', id, runs: [{ text: id }] }] }],
});
type ParagraphBlock = Extract<LayoutBlock, { kind: 'paragraph' }>;
const paragraph = (id: string): ParagraphBlock => ({ kind: 'paragraph', id, runs: [{ text: id }] });

/** Row ids per page; a repeated row is marked with a star. A page is 60 px, a row 20 px. */
function pages(blocks: LayoutBlock[], heightPx = 60) {
	const result = layoutSections(
		{
			sections: [
				{
					page: {
						widthPx: 200,
						heightPx,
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
					? (block as LayoutTableBox).rows.flatMap((r) =>
							r.cells.flatMap((cell) => cell.map((p) => `${p.blockId}${r.repeated ? '*' : ''}`)),
						)
					: [block.blockId],
			),
		),
	);
}
const table = (rows: LayoutTableRow[]): LayoutBlock => ({ kind: 'table', id: 'table', rows });

describe('a table whose rows are all heading rows', () => {
	it('repeats none of them and moves the table to the next page when it does not fit', () => {
		const rows = ['r0', 'r1', 'r2', 'r3', 'r4'].map((id) => row(id, true));
		expect(pages([paragraph('before'), table(rows)])).toEqual([
			['before'],
			['r0', 'r1', 'r2'],
			['r3', 'r4'],
		]);
	});

	it('does the same when every row is also kept together', () => {
		const rows = ['r0', 'r1', 'r2', 'r3', 'r4'].map((id) => row(id, true, true));
		expect(pages([paragraph('before'), table(rows)])).toEqual([
			['before'],
			['r0', 'r1', 'r2'],
			['r3', 'r4'],
		]);
	});

	it('breaks without repeating when the table starts at the top of a page', () => {
		const rows = ['r0', 'r1', 'r2', 'r3', 'r4'].map((id) => row(id, true));
		expect(pages([table(rows)])).toEqual([
			['r0', 'r1', 'r2'],
			['r3', 'r4'],
		]);
	});

	it('takes a keep-with-next paragraph along when the table moves on whole', () => {
		const rows = ['r0', 'r1'].map((id) => row(id, true));
		const heading: LayoutBlock = { ...paragraph('heading'), keepNext: true };
		expect(pages([paragraph('before'), heading, table(rows)])).toEqual([
			['before'],
			['heading', 'r0', 'r1'],
		]);
	});

	it('moves a keep-with-next paragraph on even when the table is taller than a page', () => {
		const rows = ['r0', 'r1', 'r2', 'r3', 'r4'].map((id) => row(id, true));
		const heading: LayoutBlock = { ...paragraph('heading'), keepNext: true };
		// The heading goes to the next page, the table to the one after it.
		expect(pages([paragraph('before'), heading, table(rows)])).toEqual([
			['before'],
			['heading'],
			['r0', 'r1', 'r2'],
			['r3', 'r4'],
		]);
	});

	it('takes a chain of keep-with-next paragraphs along when the table moves on whole', () => {
		const k1: LayoutBlock = { ...paragraph('k1'), keepNext: true };
		const k2: LayoutBlock = { ...paragraph('k2'), keepNext: true };
		expect(pages([paragraph('before'), k1, k2, table([row('r0', true)])])).toEqual([
			['before'],
			['k1', 'k2', 'r0'],
		]);
	});

	it('keeps a chain of keep-with-next paragraphs together before a table taller than a page', () => {
		const rows = ['r0', 'r1', 'r2', 'r3', 'r4'].map((id) => row(id, true));
		const k1: LayoutBlock = { ...paragraph('k1'), keepNext: true };
		const k2: LayoutBlock = { ...paragraph('k2'), keepNext: true };
		expect(pages([paragraph('before'), k1, k2, table(rows)])).toEqual([
			['before'],
			['k1', 'k2'],
			['r0', 'r1', 'r2'],
			['r3', 'r4'],
		]);
	});

	it('moves a keep chain that cannot split on with the table when it fits a page', () => {
		const k1: LayoutBlock = {
			kind: 'paragraph',
			id: 'k1',
			runs: [{ text: 'k1 '.repeat(30) }],
			keepNext: true,
		};
		const k2: LayoutBlock = { ...paragraph('k2'), keepNext: true };
		const rows = ['r0', 'r1', 'r2'].map((id) => row(id, true));
		const before = [paragraph('b1'), paragraph('b2')];
		// Page 160 px: k1 takes three lines and widow control cannot split three lines, so the whole chain
		// moves on with the table.
		expect(pages([...before, k1, k2, table(rows)], 160)).toEqual([
			['b1', 'b2'],
			['k1', 'k2', 'r0', 'r1', 'r2'],
		]);
	});

	it('keeps a keep-with-next paragraph with the first row only of an ordinary table', () => {
		const rows = ['r0', 'r1'].map((id) => row(id, false));
		const heading: LayoutBlock = { ...paragraph('heading'), keepNext: true };
		expect(pages([paragraph('before'), heading, table(rows)])).toEqual([
			['before', 'heading', 'r0'],
			['r1'],
		]);
	});

	it('still repeats a heading group that ordinary rows follow', () => {
		const rows = [row('h', true), row('b1', false), row('b2', false), row('b3', false)];
		expect(pages([table(rows)])).toEqual([
			['h', 'b1', 'b2'],
			['h*', 'b3'],
		]);
	});
});
