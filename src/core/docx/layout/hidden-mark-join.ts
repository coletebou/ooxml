import type { Block } from '../model';
import { paragraphMarkRun } from '../paragraph-mark';
import type { LayoutBlock, LayoutParagraph } from './input';
import { NO_TWIPS } from './units';

/**
 * Joins paragraphs whose paragraph mark is hidden (`w:pPr/w:rPr/w:vanish`) with the following
 * paragraph, and drops empty paragraphs with a hidden mark (#588). A joined paragraph keeps its
 * place in the list numbering but its label is not drawn.
 *
 * The joined paragraph keeps the first one's space before and the last one's space after, with
 * nothing between. Before a table, the paragraph keeps its line but takes no space after, so the
 * table starts right under it. A paragraph for which `keepsMark` answers true (the one that ends a
 * section, the last one of a table cell) keeps its mark whatever its formatting.
 */
export function joinHiddenMarkParagraphs(
	sourceBlocks: readonly Block[],
	layoutBlocks: LayoutBlock[],
	keepsMark: (source: Block) => boolean = () => false,
): Set<LayoutBlock> {
	const dropped = new Set<LayoutBlock>();
	let head: LayoutParagraph | undefined;
	for (let i = 0; i < sourceBlocks.length; i++) {
		const source = sourceBlocks[i];
		const layout = layoutBlocks[i];
		if (!source || source.type !== 'paragraph' || !layout || layout.kind !== 'paragraph') {
			if (head && layout?.kind === 'table') head.spacingAfterTwips = NO_TWIPS;
			head = undefined;
			continue;
		}
		const markHidden = !keepsMark(source) && Boolean(paragraphMarkRun(source).vanish);
		const hasVisible =
			layout.runs.some((run) => !run.hidden && (run.text || run.object || run.breakAfter)) ||
			Boolean(layout.floats?.length);
		if (head) {
			// Word draws no list label for a paragraph joined to the one before (Word 16).
			head.runs = [...head.runs, ...layout.runs.filter((run) => !run.marker)];
			if (layout.footnotes?.length)
				head.footnotes = [...(head.footnotes ?? []), ...layout.footnotes];
			if (layout.floats?.length) head.floats = [...(head.floats ?? []), ...layout.floats];
			dropped.add(layout);
			// The last paragraph's space after ends the joined one (a hidden mark in the chain included).
			if (layout.spacingAfterTwips !== undefined) head.spacingAfterTwips = layout.spacingAfterTwips;
			else delete head.spacingAfterTwips;
			if (!markHidden) head = undefined;
			continue;
		}
		if (markHidden) {
			if (!hasVisible) {
				// Word retains the hidden mark's borders on the following shaded paragraph.
				const next = layoutBlocks[i + 1];
				if (layout.borders && next?.kind === 'paragraph' && next.shading) {
					next.borders = { ...next.borders, ...layout.borders };
				}
				dropped.add(layout);
			} else {
				head = { ...layout, runs: [...layout.runs] };
				layoutBlocks[i] = head;
			}
		}
	}
	return dropped;
}
