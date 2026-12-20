import { describe, expect, it } from 'vitest';
import type { LayoutTableRow } from './input';
import { layoutSections } from './page-flow';
import type { LayoutTableBox } from './result';

// A cell that continues a vertical merge does not size its row, so its one placeholder line is not a reason
// to split the row at the page foot: a row whose own cell cannot fit a line even on an empty page stays whole,
// instead of leaving a piece holding only the placeholder.
const measurer = {
	widthOf: (text: string) => text.length * 5,
	lineHeightOf: (font: { sizePx: number }) => font.sizePx,
};
const page = {
	widthPx: 400,
	heightPx: 200,
	marginTopPx: 0,
	marginRightPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
};

describe('a row whose own cell cannot fit a line on a page', () => {
	it('is placed whole beside a merge continuation instead of leaving a placeholder piece', () => {
		const row: LayoutTableRow = {
			cells: [
				{
					paragraphs: [{ kind: 'paragraph', id: 'merged', runs: [{ text: 'm', fontSizePt: 6 }] }],
					widthPx: 100,
					mergedContinuation: true,
				},
				{
					// A 300 pt line is 400 px tall: more than the 200 px page.
					paragraphs: [{ kind: 'paragraph', id: 'tall', runs: [{ text: 't', fontSizePt: 300 }] }],
					widthPx: 300,
				},
			],
		};
		const result = layoutSections(
			{ sections: [{ page, blocks: [{ kind: 'table', id: 't', rows: [row] }] }] },
			measurer,
		);
		const parts = result.pages.flatMap((sheet) =>
			sheet.columns.flatMap((column) =>
				column.blocks.flatMap((block) =>
					block.kind === 'table'
						? (block as LayoutTableBox).rows.map((placed) =>
								placed.cells.map((cell) => cell.length),
							)
						: [],
				),
			),
		);
		expect(parts).toEqual([[1, 1]]);
	});
});
