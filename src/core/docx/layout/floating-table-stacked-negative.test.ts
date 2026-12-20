import { describe, expect, it } from 'vitest';
import { createLayoutSession } from './layout-session';
import { layoutDocument } from './layout';
import type { LayoutBlock, LayoutTable } from './input';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, text = '') => ({ kind: 'paragraph' as const, id, runs: [{ text }] });
const table = (id: string, rows: number, offsetYPx: number): LayoutTable => ({
	kind: 'table',
	id,
	widthPx: 600,
	rows: Array.from({ length: rows }, (_, index) => ({
		cells: [{ paragraphs: [paragraph(`${id}c${index}`, 'cell')], widthPx: 600 }],
	})),
	floating: {
		relativeFromH: 'margin',
		offsetXPx: 0,
		relativeFromV: 'paragraph',
		offsetYPx,
		distance: { topPx: 0, rightPx: 12, bottomPx: 0, leftPx: 12 },
	},
});

// A cover sheet of stacked full-width floating tables (w:tblpPr vertAnchor="text"), each anchored at the empty
// paragraph after it and a few pixels above that paragraph (a small negative w:tblpY): Word wraps each empty
// paragraph below the table before it, so every table starts below the one above.
describe('stacked floating tables with negative offsets, an empty paragraph between them', () => {
	for (const incremental of [false, true])
		it(`puts each table below the one before it (${incremental ? 'incremental' : 'full'} pass)`, () => {
			const blocks: LayoutBlock[] = [
				table('first', 2, 2),
				paragraph('p1'),
				table('second', 5, -0.5),
				paragraph('p2'),
				table('third', 2, -13),
				paragraph('p3'),
				paragraph('note', 'Sample closing text'),
			];
			// A second section after the cover sheet (the incremental path lays the section with floats out on its own).
			const input = {
				sections: [
					{ page, blocks },
					{ page, blocks: [paragraph('later', 'Second section text')], break: 'nextPage' as const },
				],
			};
			const { pages } = incremental
				? createLayoutSession(measurer, { incremental }).layoutDocument(input)
				: layoutDocument(input, measurer);
			const box = (id: string) => pages[0]!.columns[0]!.blocks.find((b) => b.blockId === id)!;
			const second = box('second');
			const third = box('third');
			expect(pages).toHaveLength(2);
			expect(third.yPx).toBeGreaterThanOrEqual(second.yPx + second.heightPx - 1e-6);
			const first = box('first');
			expect(second.yPx).toBeGreaterThanOrEqual(first.yPx + first.heightPx - 1e-6);
		});

	// Typing in a later section of a document with a floating table must not lay the cover sheet, or the rest of the
	// document, out again: the session resumes at the edited block.
	it('reuses the sections an edit leaves alone, and lays the cover sheet out as the full pass does', () => {
		const cover: LayoutBlock[] = [
			table('first', 2, 2),
			paragraph('p1'),
			table('second', 5, -0.5),
			paragraph('p2'),
			table('third', 2, -13),
			paragraph('p3'),
			paragraph('note', 'Sample closing text'),
		];
		const body = (edited: boolean): LayoutBlock[] =>
			Array.from({ length: 150 }, (_, index) =>
				paragraph(`b${index}`, edited && index === 75 ? 'edited' : `line ${index}`),
			);
		const document = (edited: boolean) => ({
			sections: [
				{ page, blocks: cover },
				{ page, blocks: body(edited), break: 'nextPage' as const },
			],
		});
		const session = createLayoutSession(measurer, { incremental: true });
		const first = session.layoutDocument(document(false));
		const full = layoutDocument(document(false), measurer);
		const tableTops = (pages: typeof first.pages) =>
			pages[0]!.columns[0]!.blocks.filter((block) => block.kind === 'table').map(
				(block) => block.yPx,
			);
		expect(tableTops(first.pages)).toEqual(tableTops(full.pages));
		session.layoutDocument(document(true));
		expect(session.lastPass()?.mode).toBe('incremental');
		// Only the edited section's tail is placed again, not the 7 blocks of the cover sheet.
		expect(session.lastPass()?.placed).toBeLessThan(100);
		expect(session.lastPass()?.fromPage).toBeGreaterThan(0);
	});
});
