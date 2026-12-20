// Word lets the last paragraph of a keep chain end with its space after below the body, as it does for any paragraph
// at a page end; only a paragraph the chain continues past needs room for its space after, above the next
// paragraph's first line. With filler, an optional keep-with-next heading, then a one- or two-line keep-lines
// paragraph whose lines fit and whose space after does not, Word keeps the paragraph, and the heading with it, on the
// page in every case. Asking room for that space after moved both to the next page.
import { describe, expect, it } from 'vitest';
import { layoutSections } from './page-flow';
import type { LayoutDocumentInput, LayoutPageGeometry, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import { twips } from '../index';
import { at } from './test-helpers';

// 10px/char, 20px lines: a 120px-tall, 0-margin page holds exactly 6 lines.
const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: () => 20,
};
const page: LayoutPageGeometry = {
	widthPx: 200,
	heightPx: 120,
	marginTopPx: 0,
	marginRightPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
};
/** 20 px of space after (300 twips). */
const AFTER = twips(300);
function para(id: string, lines: number, extra: Partial<LayoutParagraph> = {}): LayoutParagraph {
	return {
		kind: 'paragraph',
		id,
		runs: [{ text: Array.from({ length: lines }, (_, i) => `L${i}`).join('\n') }],
		...extra,
	};
}
/** Each page's paragraph ids, in order. */
function pages(...blocks: LayoutParagraph[]): string[][] {
	const input: LayoutDocumentInput = { sections: [{ page, blocks }] };
	return layoutSections(input, measurer).pages.map((p) =>
		at(p.columns, 0).blocks.flatMap((b) => (b.kind === 'paragraph' ? [b.blockId] : [])),
	);
}
const heading = (extra: Partial<LayoutParagraph> = {}) =>
	para('heading', 1, { keepNext: true, keepLines: true, ...extra });

describe("the space after of a keep chain's last paragraph", () => {
	it('keeps a heading and its one-line keep-lines paragraph when only the space after overflows', () => {
		// 80 px of filler leaves 40 px: the heading and the body line fit, the body's 20 px after does not.
		expect(
			pages(
				para('filler', 4),
				heading(),
				para('body', 1, { keepLines: true, spacingAfterTwips: AFTER }),
				para('next', 1),
			),
		).toEqual([['filler', 'heading', 'body'], ['next']]);
	});

	it('keeps a heading and a two-line keep-lines paragraph', () => {
		expect(
			pages(
				para('filler', 3),
				heading(),
				para('body', 2, { keepLines: true, spacingAfterTwips: AFTER }),
				para('next', 1),
			),
		).toEqual([['filler', 'heading', 'body'], ['next']]);
	});

	it('keeps a keep-lines paragraph alone whose lines fit', () => {
		expect(
			pages(
				para('filler', 4),
				para('body', 2, { keepLines: true, spacingAfterTwips: AFTER }),
				para('next', 1),
			),
		).toEqual([['filler', 'body'], ['next']]);
	});

	it('keeps a keep-with-next, keep-lines paragraph before a page break', () => {
		const body = para('body', 1, { keepNext: true, keepLines: true, spacingAfterTwips: AFTER });
		expect(
			pages(para('filler', 4), heading(), body, para('next', 1, { pageBreakBefore: true })),
		).toEqual([['filler', 'heading', 'body'], ['next']]);
	});

	it('still moves the chain when its lines do not fit', () => {
		expect(
			pages(
				para('filler', 5),
				heading(),
				para('body', 1, { keepLines: true, spacingAfterTwips: AFTER }),
				para('next', 1),
			),
		).toEqual([['filler'], ['heading', 'body', 'next']]);
		expect(
			pages(
				para('filler', 5),
				para('body', 2, { keepLines: true, spacingAfterTwips: AFTER }),
				para('next', 1),
			),
		).toEqual([['filler'], ['body', 'next']]);
	});

	it('still asks room for the space after of a paragraph the chain continues past', () => {
		// The heading's 20 px after sits above the body's line: 20 + 20 + 20 > 40 px left.
		expect(
			pages(
				para('filler', 4),
				heading({ spacingAfterTwips: AFTER }),
				para('body', 1, { keepLines: true }),
				para('next', 1),
			),
		).toEqual([['filler'], ['heading', 'body', 'next']]);
		// A keep-with-next body keeps the next paragraph's first line with it, below its own space after:
		// 60 px left holds the three lines, not the 20 px after between them.
		const body = para('body', 1, { keepNext: true, keepLines: true, spacingAfterTwips: AFTER });
		expect(pages(para('filler', 3), heading(), body, para('next', 1))).toEqual([
			['filler'],
			['heading', 'body', 'next'],
		]);
	});
});
