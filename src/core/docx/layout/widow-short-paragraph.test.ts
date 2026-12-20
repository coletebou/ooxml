// Word's widow and orphan control never leaves one line of a paragraph alone at the bottom or the top of a page, so a
// two- or three-line paragraph that does not fit moves whole, and a keep-with-next heading moves with a paragraph
// that cannot leave its first legal lines on the page: room 2 for 3 lines moves the paragraph whole, a heading with
// room for itself and 2 of 3 lines moves with the paragraph, room 3 for 4 lines splits 2 and 2. A chain also ends at
// a forced break, a page break before the next paragraph, or the end of the document.
import { describe, expect, it } from 'vitest';
import { adjustForWidowOrphan } from './keep-rules';
import { layoutSections } from './page-flow';
import type { LayoutDocumentInput, LayoutPageGeometry, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import { twips } from '../index';
import { at } from './test-helpers';

// 10px/char, 20px lines: a 100px-tall, 0-margin page holds exactly 5 lines.
const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: () => 20,
};
const page: LayoutPageGeometry = {
	widthPx: 200,
	heightPx: 100,
	marginTopPx: 0,
	marginRightPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
};
function para(id: string, lines: number, extra: Partial<LayoutParagraph> = {}): LayoutParagraph {
	return {
		kind: 'paragraph',
		id,
		runs: [{ text: Array.from({ length: lines }, (_, i) => `L${i}`).join('\n') }],
		...extra,
	};
}
function pages(...blocks: LayoutParagraph[]) {
	return pagesOn(page, ...blocks);
}
function pagesOn(geometry: LayoutPageGeometry, ...blocks: LayoutParagraph[]) {
	const input: LayoutDocumentInput = { sections: [{ page: geometry, blocks }] };
	return layoutSections(input, measurer).pages.map((p) =>
		at(p.columns, 0).blocks.flatMap((b) => (b.kind === 'paragraph' ? b.lines.length : 0)),
	);
}

describe('widow and orphan control on short paragraphs', () => {
	it('places no lines when keeping off the widow would leave an orphan', () => {
		expect(adjustForWidowOrphan(3, 2, true)).toBe(0);
		expect(adjustForWidowOrphan(4, 3, true)).toBe(2);
		expect(adjustForWidowOrphan(3, 2, false)).toBe(2);
	});

	it('moves a three-line paragraph whole when only two lines fit', () => {
		expect(pages(para('filler', 3), para('body', 3))).toEqual([[3], [3]]);
	});

	it('moves a keep-with-next heading with a paragraph that cannot start on the page', () => {
		const heading = () => para('heading', 1, { keepNext: true });
		// Room 3: the heading and two of three lines fit, but the third would be a widow.
		expect(pages(para('filler', 2), heading(), para('body', 3))).toEqual([[2], [1, 3]]);
		// Room 2: the heading and one of two lines fit.
		expect(pages(para('filler', 3), heading(), para('body', 2))).toEqual([[3], [1, 2]]);
		// Room 3 for a heading and four lines: the heading and two lines stay, two move.
		expect(pages(para('filler', 2), heading(), para('body', 4))).toEqual([[2, 1, 2], [2]]);
	});

	it('needs only the lines before a forced break in the paragraph it keeps with', () => {
		const body = para('body', 1, {
			runs: [{ text: 'L0', breakAfter: 'page' }, { text: 'L1\nL2' }],
		});
		// Room 2: the heading and the one line before the page break fit, so the heading stays.
		expect(pages(para('filler', 3), para('heading', 1, { keepNext: true }), body)).toEqual([
			[3, 1, 1],
			[2],
		]);
	});

	it('does not leave the heading behind when the legal first lines exceed an empty page', () => {
		// A 3-line page: a heading and a three-line paragraph never fit one page, so the chain keeps its
		// old one-line minimum and the heading still leaves the foot of the first page.
		const short = { ...page, heightPx: 60 };
		const result = pagesOn(
			short,
			para('filler', 2),
			para('heading', 1, { keepNext: true }),
			para('body', 3),
		);
		expect(result[0]).toEqual([2]);
	});

	it('makes a keep-with-next heading fit whole, its space after too, above the next line', () => {
		// Room 2: the heading's line and the next line fit, but not with the heading's 20 px space after.
		const heading = para('heading', 1, { keepNext: true, spacingAfterTwips: twips(300) });
		expect(pages(para('filler', 3), heading, para('next', 1), para('then', 1))).toEqual([
			[3],
			[1, 1, 1],
		]);
	});

	it('ends the chain at a forced break, a page break before, or the end of the document', () => {
		const spaced = { keepNext: true, spacingAfterTwips: twips(300) };
		// Room 1 at the end of the document: nothing follows, so the space after need not fit.
		expect(pages(para('filler', 4), para('heading', 1, spaced))).toEqual([[4, 1]]);
		// Room 1 before a paragraph that starts its own page: the heading stays.
		expect(
			pages(
				para('filler', 4),
				para('heading', 1, spaced),
				para('next', 1, { pageBreakBefore: true }),
			),
		).toEqual([[4, 1], [1]]);
		// Room 2 for a two-line keep-with-next paragraph that ends in a page break.
		const broken = para('heading', 1, {
			keepNext: true,
			runs: [{ text: 'L0\nL1', breakAfter: 'page' }],
		});
		expect(pages(para('filler', 3), broken, para('next', 1))).toEqual([[3, 2], [1]]);
		// Room 1 for a keep-with-next paragraph whose first line ends in a page break.
		const early = para('heading', 1, {
			keepNext: true,
			runs: [{ text: 'L0', breakAfter: 'page' }, { text: 'L1' }],
		});
		expect(pages(para('filler', 4), early, para('next', 1))).toEqual([
			[4, 1],
			[1, 1],
		]);
	});

	it('still splits by height alone when widow control is off', () => {
		expect(pages(para('filler', 3), para('body', 3, { widowControl: false }))).toEqual([
			[3, 2],
			[1],
		]);
		expect(
			pages(
				para('filler', 3),
				para('heading', 1, { keepNext: true }),
				para('body', 2, { widowControl: false }),
			),
		).toEqual([[3, 1, 1], [1]]);
	});
});
