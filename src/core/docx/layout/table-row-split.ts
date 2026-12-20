import { cellContentBottom } from './table-content';
import { clipTableFrames } from './table-frames';
import type { LayoutParagraphBox } from './result';
import type { RowLayout } from './table-layout';
import { expectDefined } from '../expect-defined';
import { PAGE_BOTTOM_TOLERANCE_PX } from './units';
import { adjustForWidowOrphan } from './keep-rules';

interface CellSplit {
	before: LayoutParagraphBox[];
	after: LayoutParagraphBox[];
	beforeHeightPx: number;
	afterOrigin?: number;
	afterTrailingPx: number;
	/** The cell's final space after, when its whole story stays before the cut. */
	beforeTrailingPx: number;
	/** Widow and orphan control held back every line of the cell's first paragraph that fits by height. */
	firstHeldBack?: boolean;
}

/**
 * Where a row may split, as the table flow places it. Without these rules a split keeps every line that fits
 * and moves no line for widow and orphan control.
 */
export interface RowSplitRules {
	/** Whether a cell paragraph keeps widow and orphan control (on unless the paragraph turns it off). */
	widowControl: (blockId: string) => boolean;
}

/** Splits one cell's already-laid-out paragraph boxes at `cutHeightPx`, never mid-line. */
export function splitCellAtHeight(
	boxes: LayoutParagraphBox[],
	cutHeightPx: number,
	trailingPx: number,
	paragraphCuts?: ReadonlyMap<string, number>,
	widowControl?: (blockId: string) => boolean,
): CellSplit {
	const before: LayoutParagraphBox[] = [];
	const after: LayoutParagraphBox[] = [];
	let beforeHeightPx = 0;
	let afterTrailingPx = 0;
	let firstHeldBack = false;
	for (const [position, box] of boxes.entries()) {
		// The same twip boundary can round differently through page geometry and cell padding.
		const cut = (paragraphCuts?.get(box.blockId) ?? cutHeightPx) + PAGE_BOTTOM_TOLERANCE_PX;
		const trailing = box === boxes.at(-1) ? trailingPx : 0;
		const frameBottom = box.tableFragmentBottomPx ?? box.tableFrameInsets?.bottom ?? 0;
		const contentBottom = box.yPx + box.heightPx + frameBottom;
		const finalLine = box.lines.at(-1);
		// Word keeps a cell paragraph's space after with its final line when choosing a cut.
		const afterSpacing = finalLine?.spaceAfterPx ?? 0;
		if (contentBottom + afterSpacing <= cut) {
			before.push(box);
			beforeHeightPx = Math.max(beforeHeightPx, contentBottom);
			continue;
		}
		const fitting = box.lines.filter(
			(line) =>
				box.yPx +
					line.yPx +
					line.heightPx +
					(line === finalLine ? afterSpacing : 0) +
					frameBottom <=
				cut,
		).length;
		// A cell paragraph keeps widow and orphan control where the row splits, as in the body; a paragraph
		// with a cut of its own has that cut already decided.
		const kept =
			widowControl && !paragraphCuts?.has(box.blockId)
				? adjustForWidowOrphan(box.lines.length, fitting, widowControl(box.blockId))
				: fitting;
		if (position === 0 && kept === 0 && widowControl)
			firstHeldBack = box.lines.some(
				(line) => box.yPx + line.yPx + line.heightPx + frameBottom <= cut,
			);
		const beforeLines = box.lines.slice(0, kept);
		const afterLines = box.lines.slice(beforeLines.length);
		if (beforeLines.length) {
			const bottom = beforeLines.at(-1)!.yPx + beforeLines.at(-1)!.heightPx;
			before.push({ ...box, heightPx: bottom, lines: beforeLines });
			beforeHeightPx = Math.max(beforeHeightPx, box.yPx + bottom + frameBottom);
		}
		if (afterLines.length) {
			afterTrailingPx += trailing;
			const { spaceBeforePx, ...content } = box;
			const shift = expectDefined(afterLines[0], 'first line after split').yPx;
			after.push({
				...content,
				...(!beforeLines.length && spaceBeforePx ? { spaceBeforePx } : {}),
				yPx: box.yPx + shift,
				heightPx: afterLines.at(-1)!.yPx + afterLines.at(-1)!.heightPx - shift,
				lines: afterLines.map((line) => ({ ...line, yPx: line.yPx - shift })),
				...(box.frame?.topPx ? { frame: { ...box.frame, topPx: 0 } } : {}),
			});
		}
	}
	// Nested cells have paragraphs running in parallel, rather than a single sequential story.
	const afterOrigin = Math.min(
		...after.map((box) => box.yPx - (box.tableFrameInsets?.top ?? 0) - (box.spaceBeforePx ?? 0)),
	);
	for (const box of after) box.yPx -= afterOrigin;
	return {
		before,
		after,
		beforeHeightPx,
		afterTrailingPx,
		beforeTrailingPx: after.length || !before.length ? 0 : trailingPx,
		...(after.length ? { afterOrigin } : {}),
		...(firstHeldBack ? { firstHeldBack } : {}),
	};
}

export interface RowSplit {
	before: RowLayout;
	after: RowLayout | null;
}

/**
 * Splits a row that does not fit in `cutHeightPx` of remaining page/column
 * space, including bottom padding. Cells normally share the same cut; optional
 * individual cuts defer a marker without truncating neighboring unreferenced cells.
 * Paragraph-specific cuts are used for independently continued inner stories; their tail
 * must be source-reflowed by the table flow before placement to restore independent origins.
 * Splits never cut a line, and continuation fragments retain their top and bottom padding.
 * Returns `after: null` when every cell fit (nothing left to continue).
 */
export function splitRowAtHeight(
	row: RowLayout,
	cutHeightPx: number,
	cellCuts?: readonly number[],
	paragraphCuts?: ReadonlyMap<string, number>,
	rules?: RowSplitRules,
): RowSplit {
	const splits = row.cells.map((cell, index) => {
		const padding = row.cellPadding?.[index] ?? { top: 0, bottom: 0 };
		const cuts = paragraphCuts
			? new Map(
					cell.flatMap((box) => {
						const cut = paragraphCuts.get(box.blockId);
						return cut === undefined ? [] : [[box.blockId, cut - padding.bottom] as const];
					}),
				)
			: undefined;
		// Nested tables run their own stories beside the cell's paragraphs; the rules stay with plain cells.
		const plainCell = rules && !row.cellTables?.[index]?.length;
		const split = splitCellAtHeight(
			cell,
			(cellCuts?.[index] ?? cutHeightPx) - padding.bottom,
			row.trailingPx?.[index] ?? 0,
			cuts,
			plainCell ? rules.widowControl : undefined,
		);
		if (split.before.length) split.beforeHeightPx += padding.bottom;
		if (split.after.length)
			split.after = split.after.map((box) => ({ ...box, yPx: box.yPx + padding.top }));
		return split;
	});
	// A cell the row height leaves out sizes neither fragment, and its line alone does not
	// continue the row.
	const counted = (index: number) => !row.uncounted?.[index];
	// A cell whose first paragraph cannot start here holds the whole row back, the lines of the other cells
	// too.
	if (rules && splits.some((split, index) => counted(index) && split.firstHeldBack))
		return splitRowAtHeight(
			row,
			0,
			row.cells.map(() => 0),
		);
	const anyAfter = splits.some((split, index) => counted(index) && split.after.length > 0);
	const beforeHeightPx = Math.max(
		Math.min(cutHeightPx, row.minimumHeightPx ?? 0),
		...splits.map((split, index) => (counted(index) ? split.beforeHeightPx : 0)),
	);
	const before: RowLayout = {
		heightPx: beforeHeightPx,
		cells: splits.map((split) => split.before),
		...(row.rotatedCells ? { rotatedCells: row.rotatedCells } : {}),
		...(row.cellTables
			? {
					cellTables: row.cellTables.map((tables, index) =>
						clipTableFrames(
							tables,
							0,
							splits[index]!.beforeHeightPx - (row.cellPadding?.[index]?.bottom ?? 0),
						),
					),
				}
			: {}),
		geometry: row.geometry.map(({ mergeRows: _merge, ...geometry }, index) => ({
			...geometry,
			// Word aligns a cell that ends before the cut with its last paragraph's space after.
			contentHeightPx: splits[index]!.beforeHeightPx + splits[index]!.beforeTrailingPx,
			...(row.borderBottomPx !== undefined ? { alignmentHeightPx: beforeHeightPx } : {}),
		})),
		...(row.cellPadding ? { cellPadding: row.cellPadding } : {}),
		...(row.uncounted ? { uncounted: row.uncounted } : {}),
		...(row.borderBottomPx !== undefined ? { borderBottomPx: row.borderBottomPx } : {}),
	};
	// The rest of a merge's text continues below a row that grew to hold it (p08).
	const mergeContinues = row.mergedMinimum && (row.minimumHeightPx ?? 0) > beforeHeightPx + 1e-6;
	if (!anyAfter && !mergeContinues) return { before, after: null };
	// The tail of a cell story ends with the space after its last paragraph.
	const afterHeightPx = Math.max(
		row.mergedMinimum ? (row.minimumHeightPx ?? 0) - beforeHeightPx : (row.minimumHeightPx ?? 0),
		...splits.map((split, index) =>
			counted(index)
				? cellContentBottom(split.after, row.cellPadding?.[index]?.bottom ?? 0) +
					split.afterTrailingPx
				: 0,
		),
	);
	const after: RowLayout = {
		heightPx: afterHeightPx,
		...(row.minimumHeightPx && !row.mergedMinimum ? { minimumHeightPx: row.minimumHeightPx } : {}),
		cells: splits.map((split) => split.after),
		...(row.cellTables
			? {
					cellTables: row.cellTables.map((tables, index) =>
						splits[index]!.after.length
							? clipTableFrames(
									tables,
									splits[index]!.afterOrigin ?? 0,
									row.heightPx,
									row.cellPadding?.[index]?.top ?? 0,
								)
							: [],
					),
				}
			: {}),
		// Word 16 sets the rest of a split row at the top of its cells, whatever their alignment.
		geometry: row.geometry.map(
			({ mergeRows: _merge, verticalAlign: _align, ...geometry }, index) => ({
				...geometry,
				contentHeightPx:
					cellContentBottom(splits[index]!.after, row.cellPadding?.[index]?.bottom ?? 0) +
					splits[index]!.afterTrailingPx,
				...(row.borderBottomPx !== undefined ? { alignmentHeightPx: afterHeightPx } : {}),
			}),
		),
		...(row.cellPadding ? { cellPadding: row.cellPadding } : {}),
		...(row.uncounted ? { uncounted: row.uncounted } : {}),
		...(row.trailingPx ? { trailingPx: splits.map((split) => split.afterTrailingPx) } : {}),
		...(row.borderBottomPx !== undefined ? { borderBottomPx: row.borderBottomPx } : {}),
	};
	return { before, after };
}
