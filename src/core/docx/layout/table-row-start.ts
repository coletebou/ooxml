import { widowControlEnabled } from './keep-rules';
import { cellParagraphs } from './table-cell-layout';
import { splitRowAtHeight, type RowLayout, type RowSplitRules } from './table-layout';
import type { LayoutTable, LayoutTableRow } from './input';

/** The rules a row of `table` splits under at a page foot: each cell paragraph keeps its own widow control. */
export function rowSplitRules(table: LayoutTable): RowSplitRules {
	const widowControl = new Map(
		table.rows.flatMap((row) =>
			row.cells.flatMap((cell) =>
				cellParagraphs(cell).map(
					(paragraph) => [paragraph.id, widowControlEnabled(paragraph.widowControl)] as const,
				),
			),
		),
	);
	return { widowControl: (blockId) => widowControl.get(blockId) ?? true };
}

/**
 * The least height of `row`, laid out as `layout`, that the table flow keeps at a page foot, so the heading
 * rows above it may end the page there. A row kept together needs all of it. Any other row needs its set
 * height when it has one (a row whose set height does not fit moves on whole), and the least cut at which a
 * cell that sizes the row keeps a line under `rules` (widow and orphan control, space after, cell margins).
 */
export function rowStartHeightPx(
	row: LayoutTableRow,
	layout: RowLayout,
	rules: RowSplitRules,
): number {
	if (row.cantSplit) return layout.heightPx;
	// The set height as the table flow places it: an at-least row also takes its cell margins.
	const setPx =
		row.heightPx === undefined
			? 0
			: row.heightRule === 'exact'
				? row.heightPx
				: row.heightPx + (layout.insetPx ?? 0);
	const keepsLines = (cutPx: number) =>
		splitRowAtHeight(layout, cutPx, undefined, undefined, rules).before.cells.some(
			(cell, index) => cell.length > 0 && !layout.uncounted?.[index],
		);
	if (!keepsLines(layout.heightPx)) return Math.max(setPx, layout.heightPx);
	// Keeping a line only gets easier as the cut grows; a quarter pixel is finer than any line or margin.
	let low = 0;
	let high = layout.heightPx;
	while (high - low > 0.25) {
		const middle = (low + high) / 2;
		if (keepsLines(middle)) high = middle;
		else low = middle;
	}
	return Math.max(setPx, high);
}
