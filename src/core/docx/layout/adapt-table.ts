import { fixedTableGrid } from '../fixed-grid';
import {
	mergeOrigin,
	rowColumnCount,
	rowSpanOf,
	tableColumnCount,
	tableGrid,
	type GridCell,
	type TableGrid,
} from '../table-grid';
import { gridPrefixSums, spanWidth } from './grid-sums';
import { spanOf } from '../table-grid';
import {
	resolveCellVisuals,
	resolveThemeColorReference,
	twips,
	twipsToPixels,
	type DocumentModel,
	type Paragraph,
	type Table,
	type TableBorderSide,
	type TableCell,
} from '../index';
import {
	resolveTableStyleFormattingCached,
	bandingTableLook,
	hasTableStyle,
	resolveTableLevelProperties,
	tableLookForRow,
	tableStyleBands,
	tableStyleRegionMask,
} from '../resolve-table';
import { expectDefined } from '../expect-defined';
import { resolveSharedCellBorders } from './shared-cell-borders';

export { strongerBorder } from './shared-cell-borders';
import {
	addsParagraphSpacing,
	autofitOverhangsCellMargins,
	compatibilityProfile,
} from '../compatibility';
import { compoundBorder, groupParagraphBorders } from './adapt-paragraph-box';
import { floatingFrame } from './adapt-table-floating';
import { withAutoTextColor } from './auto-text-color';
import { resolveTableCellMargins } from '../table-margins';
import { cellSourceBlocks } from '../cell-blocks';
import {
	contextualSpacingTwips,
	contextualStyleId,
	suppressesContextualSpacing,
} from '../contextual-spacing';
import { isEmptyParagraph } from '../paragraph-content';
import { namesOnlyItsStyle } from './merge-mark';
import { fontOf } from './paragraph-tokens';
import { sameList } from './keep-rules';
import { NO_TWIPS, ptToPx } from './units';
import { reservedBorderPx } from './border-reserve';
import type { TableLook, TableStyleConditionalFormatting } from '../table-model';
import type {
	LayoutBorder,
	LayoutCellBorders,
	LayoutCellPadding,
	LayoutParagraph,
	LayoutParagraphBorders,
	LayoutTable,
	LayoutTableCell,
	LayoutTableRow,
} from './input';

const twipsToPx = twipsToPixels;

/**
 * Word drops automatic spacing at cell edges and compares the final paragraph with the end mark. The
 * first paragraph compares with the paragraph before it in the document, the last of the previous
 * cell (R-contextuel-debut-cellule: a cell's contextual space before goes beside its own style).
 */
function applyCellParagraphSpacing(
	blocks: (LayoutParagraph | LayoutTable)[],
	defaultStyle: { styleId: string },
	before?: LayoutParagraph,
): (LayoutParagraph | LayoutTable)[] {
	const withStyle = (paragraph: LayoutParagraph) =>
		paragraph.styleId ? paragraph : { ...paragraph, styleId: defaultStyle.styleId };
	const asParagraph = (block: LayoutParagraph | LayoutTable | undefined) =>
		block?.kind === 'paragraph' ? withStyle(block) : undefined;
	return blocks.map((block, index) => {
		if (block.kind !== 'paragraph') return block;
		const previous = asParagraph(blocks[index - 1]);
		const atEnd = index + 1 === blocks.length;
		const following = asParagraph(blocks[index + 1]);
		// An automatic space also goes next to an item of the same list, as in the body.
		const autoBefore =
			block.autoSpacing?.before && (index === 0 || (!!previous && sameList(previous, block)));
		const autoAfter =
			block.autoSpacing?.after && (atEnd || (!!following && sameList(block, following)));
		if (!autoBefore && !autoAfter && !block.contextualSpacing && !previous?.contextualSpacing)
			return block;
		// Before a nested table, Word 16 compares the first paragraph of its first cell, as in the body.
		const nextBlock = blocks[index + 1];
		const cell = nextBlock?.kind === 'table' ? nextBlock.rows[0]?.cells[0] : undefined;
		const first = cell?.blocks ? cell.blocks[0] : cell?.paragraphs[0];
		const next = atEnd
			? defaultStyle
			: (following ?? (first?.kind === 'paragraph' ? withStyle(first) : undefined));
		const { beforeTwips, afterTwips } = contextualSpacingTwips(previous, withStyle(block), next);
		const crossCell =
			index === 0 && before && suppressesContextualSpacing(withStyle(block), withStyle(before));
		// After a nested table, Word compares with the last paragraph of its last cell, as in the body
		// (2056 p. 2: an empty Normal paragraph under a table ending in Normal text loses its 4 pt).
		const tableBefore = blocks[index - 1];
		const tableEnd =
			tableBefore?.kind === 'table' && !tableBefore.floating
				? lastCellParagraph(tableBefore)
				: undefined;
		const afterTable =
			!!tableEnd && suppressesContextualSpacing(withStyle(block), withStyle(tableEnd));
		const spaceBefore = autoBefore || crossCell || afterTable ? 0 : beforeTwips;
		const after = autoAfter ? 0 : afterTwips;
		return {
			...block,
			...(spaceBefore !== undefined ? { spacingBeforeTwips: twips(spaceBefore) } : {}),
			...(after !== undefined ? { spacingAfterTwips: twips(after) } : {}),
		};
	});
}

/** The last paragraph of a table's last cell, where contextual spacing after the table compares. */
function lastCellParagraph(table: LayoutTable): LayoutParagraph | undefined {
	const cell = table.rows.at(-1)?.cells.at(-1);
	const last = cell?.blocks ? cell.blocks.at(-1) : cell?.paragraphs.at(-1);
	return last?.kind === 'paragraph' ? last : undefined;
}

function cellPaddingPx(margins: ReturnType<typeof resolveTableCellMargins>): LayoutCellPadding {
	// Word treats negative cell margins as zero, including margins inherited from a table.
	return {
		top: Math.max(0, twipsToPx(margins.top)),
		right: Math.max(0, twipsToPx(margins.right)),
		bottom: Math.max(0, twipsToPx(margins.bottom)),
		left: Math.max(0, twipsToPx(margins.left)),
	};
}

/** `#rrggbb` from a model color, which the parser stores with or without its `#`. */
export function cssHex(value: string | undefined): string | undefined {
	const hex = value?.replace(/^#/, '');
	return hex && /^[0-9a-f]{6}$/i.test(hex) ? `#${hex}` : undefined;
}

const NO_THEME = {};
interface BorderCacheEntry {
	normal?: LayoutBorder | null;
	preserve?: LayoutBorder | null;
	rowEdge?: LayoutBorder | null;
}
const borderCacheByTheme = new WeakMap<object, WeakMap<TableBorderSide, BorderCacheEntry>>();

export function border(
	side: TableBorderSide | undefined,
	theme: DocumentModel['theme'],
	preserveSingleWidth = false,
	/** A cell's top or bottom edge: the room a row reserves for it (a double takes its nominal width). */
	rowEdge = false,
): LayoutBorder | undefined {
	if (!side?.style || side.style === 'none' || side.style === 'nil') return undefined;
	const themeKey = theme ?? NO_THEME;
	let bySide = borderCacheByTheme.get(themeKey);
	if (!bySide) {
		bySide = new WeakMap();
		borderCacheByTheme.set(themeKey, bySide);
	}
	let entry = bySide.get(side);
	const cached = rowEdge ? entry?.rowEdge : preserveSingleWidth ? entry?.preserve : entry?.normal;
	if (cached !== undefined) return cached ?? undefined;

	const style: LayoutBorder['style'] = side.style.startsWith('double')
		? 'double'
		: /dot/i.test(side.style)
			? 'dotted'
			: /dash/i.test(side.style)
				? 'dashed'
				: 'solid';
	const themed =
		side.themeColor && theme
			? resolveThemeColorReference(
					{
						token: side.themeColor,
						...(side.themeTint !== undefined ? { tint: side.themeTint } : {}),
						...(side.themeShade !== undefined ? { shade: side.themeShade } : {}),
					},
					theme,
				)
			: undefined;
	const hex = cssHex(side.color);
	const compound = compoundBorder(side.style, side.sizeEighthPoints ?? 4);
	// Word reserves the authored width of a dotted or dashed stroke too (sz 4: 0.5 pt per row).
	const thinStroke = preserveSingleWidth && style !== 'double';
	// `sz` is in eighths of a point; a compound border takes the sum of its bands and gaps.
	const widthPx = compound
		? compound.reduce((sum, width) => sum + width, 0)
		: Math.max(
				style === 'double' ? 3 : thinStroke ? 0 : 1,
				(((side.sizeEighthPoints ?? 4) / 8) * 96) / 72,
			);
	// Word draws a double rule's bands floored to 0.12 pt steps, but a row lays its top or bottom
	// double out on the nominal three widths, 3 x sz / 8 pt (R-filet-double: rows 20 pt high stand
	// 20.75, 21.5, 22.25, 23, 24.5, 26.75 and 29 pt apart for sz 2 to 24; 2228). The drawing and
	// the weight a shared edge is decided by stay on the bands.
	const reservePx =
		rowEdge && compound && style === 'double'
			? (((side.sizeEighthPoints ?? 4) * 3) / 8) * (96 / 72)
			: undefined;
	const result: LayoutBorder = {
		widthPx,
		...(reservePx !== undefined && Math.abs(reservePx - widthPx) > 1e-9 ? { reservePx } : {}),
		style,
		color: themed ?? hex ?? '#000000',
		...(side.shadow ? { shadow: true } : {}),
		...(side.style === 'dashSmallGap' ? { shortDash: true } : {}),
		...(compound ? { compound } : {}),
	};
	if (!entry) {
		entry = {};
		bySide.set(side, entry);
	}
	if (rowEdge) entry.rowEdge = result;
	else if (preserveSingleWidth) entry.preserve = result;
	else entry.normal = result;
	return result;
}

/** Row height, keep-together and repeat-as-header flags for pagination. */
function rowLayout(
	props: NonNullable<Table['rowProperties']>[number] | undefined,
): Partial<LayoutTableRow> {
	if (!props) return {};
	return {
		...(props.gridBefore ? { gridBefore: props.gridBefore } : {}),
		...(props.gridAfter ? { gridAfter: props.gridAfter } : {}),
		...(props.widthBeforeTwips ? { widthBeforePx: twipsToPx(props.widthBeforeTwips) } : {}),
		...(props.widthAfterTwips ? { widthAfterPx: twipsToPx(props.widthAfterTwips) } : {}),
		...(props.heightTwips !== undefined ? { heightSpecified: true } : {}),
		...(props.heightTwips
			? { heightPx: twipsToPx(props.heightTwips), heightRule: props.heightRule ?? 'atLeast' }
			: {}),
		...(props.cantSplit ? { cantSplit: true } : {}),
		...(props.header ? { isHeader: true } : {}),
	};
}

/**
 * Word starts a vertical merge at a `continue` cell with no merged cell above it: M-114's header
 * table has only `continue` cells, and Word shows and sizes its first row's text, while the
 * content of a real continuation is neither drawn nor sized (R-vmerge-suite, Word 16).
 */
function startOrphanMerges(table: Table): Table {
	const starts = table.rows.map((row) => {
		let index = 0;
		return row.map((cell) => {
			const start = index;
			index += cell.gridSpan ?? 1;
			return start;
		});
	});
	let changed = false;
	const rows = table.rows.map((row, rowIndex) =>
		row.map((cell, cellIndex) => {
			if (cell.verticalMerge !== 'continue') return cell;
			const start = starts[rowIndex]![cellIndex]!;
			const aboveIndex = rowIndex > 0 ? starts[rowIndex - 1]!.indexOf(start) : -1;
			if (aboveIndex >= 0 && table.rows[rowIndex - 1]![aboveIndex]!.verticalMerge) return cell;
			changed = true;
			return { ...cell, verticalMerge: 'restart' as const };
		}),
	);
	return changed ? { ...table, rows } : table;
}

/**
 * Converts a model table for pagination: grid positions and widths (merged cells span grid
 * columns), cell margins, resolved borders and shading (table style, table and cell layers), and
 * vertical merges drawn as one cell by hiding the borders between the merged cells.
 */
export function adaptTable(
	table: Table,
	model: DocumentModel,
	adaptParagraph: (
		paragraph: Paragraph,
		markLabel?: string,
		tableStyle?: TableStyleConditionalFormatting,
		suppressAutoBefore?: boolean,
	) => LayoutParagraph,
	parentLayout?: NonNullable<Table['layout']>,
	betweenBorders: Map<LayoutParagraph, LayoutParagraphBorders['top']> = new Map(),
): LayoutTable {
	table = startOrphanMerges(table);
	const fixedGrid = fixedTableGrid(table);
	const grid = fixedGrid?.map(twipsToPx);
	const rowOverrides = table.rows.map((_, index) => table.rowProperties?.[index]?.tableOverrides);
	const layoutFor = (index: number) => rowOverrides[index]?.layout ?? table.layout;
	const autofit = table.rows.some((_, index) => layoutFor(index) === 'autofit');
	const level = resolveTableLevelProperties(table, model.tableStyles);
	const indent = rowOverrides[0]?.indentTwips ?? level.indentTwips;
	// Grid columns a row leaves empty before its first cell (`w:gridBefore`).
	const skippedBefore = (index: number) => table.rowProperties?.[index]?.gridBefore ?? 0;
	// The web font scan looks conditional regions up with the same count.
	const columnCount = tableColumnCount(table);
	// Running sums of the grid, so a cell's offset and spanned width cost one lookup however many
	// grid columns the table has (a row's work follows its cells, not its grid).
	const gridSums = grid && gridPrefixSums(grid);
	const gridWidth = (start: number, span: number) =>
		grid && gridSums ? spanWidth(grid, gridSums, start, span) : undefined;
	// Grid column of each cell, so vertical merges line up across rows with different spans.
	const gridIndexes = table.rows.map((row, rowIndex) => {
		let index = skippedBefore(rowIndex);
		return row.map((cell) => {
			const start = index;
			index += cell.gridSpan ?? 1;
			return start;
		});
	});
	const merges = tableGrid(table, { allowTrailingGaps: true });
	const hasVerticalMerge = table.rows.some((row) =>
		row.some((cell) => cell.verticalMerge === 'continue'),
	);
	const profile = compatibilityProfile(model);
	const addSpacing = addsParagraphSpacing(profile);
	// Default cell margins: the table's own, its style chain, then the default table style.
	const tableMargins = resolveTableCellMargins(table, model.tableStyles);
	const defaultPadding = cellPaddingPx(tableMargins);
	const styleByMask = new Map<number, TableStyleConditionalFormatting>();
	const bands = tableStyleBands(table.style, model.tableStyles);
	const defaultParagraphStyle = {
		styleId: contextualStyleId({}, model.paragraphStyles) ?? 'Normal',
	};
	const tableStyleFor = (
		rowIndex: number,
		start: number,
		look: TableLook,
	): TableStyleConditionalFormatting => {
		if (!table.style || !model.tableStyles) return {};
		const mask = tableStyleRegionMask(
			bandingTableLook(look, table.style, model.tableStyles),
			rowIndex,
			table.rows.length,
			start,
			columnCount,
			bands,
		);
		let cached = styleByMask.get(mask);
		if (!cached) {
			cached = resolveTableStyleFormattingCached(
				table.style,
				model.tableStyles,
				look,
				rowIndex,
				table.rows.length,
				start,
				columnCount,
				mask,
			);
			styleByMask.set(mask, cached);
		}
		return cached;
	};
	// A region's `w:tblCellMar` sits under the table's own margins, its `w:tcMar` above them
	// (measured, `tables-layout` s12).
	const cellMarginsFor = (
		rowIndex: number,
		cell: Table['rows'][number][number],
		tableStyle: TableStyleConditionalFormatting,
	) => ({
		...tableMargins,
		...tableStyle.cellMargins,
		...table.cellMargins,
		...rowOverrides[rowIndex]?.cellMargins,
		...tableStyle.margins,
		...cell.margins,
	});
	// Legacy Word aligns top-level tables by the first cell's text, including when no mode was saved.
	const firstRow = table.rows[0];
	const legacyCellPadding = (cellIndex: number) => {
		const cell = firstRow?.[cellIndex];
		const start = gridIndexes[0]?.[cellIndex];
		return profile.generation === 'legacy' && cell && start !== undefined
			? cellPaddingPx(cellMarginsFor(0, cell, tableStyleFor(0, start, tableLookForRow(table, 0))))
			: undefined;
	};
	const firstCellLeftMarginPx = legacyCellPadding(0)?.left ?? 0;
	// A fixed table with a percentage width takes that share of the column it is laid out in, its
	// authored grid scaled to it (R-pct-fixe-11/-15: a grid of 6000 twips or of the text width, at
	// 100 % or 80 %, comes out as wide in Word). Legacy Word takes the share of the column plus the
	// first cell's left and last cell's right margin, so the cells' text spans the share of the
	// column (M-87: columns 3-4 of a 100 % table 7.4 and 9 pt further right than its grid gives).
	const fixedWidthFraction =
		table.layout === 'fixed' && table.widthPercent !== undefined ? table.widthPercent : undefined;
	const fixedLegacyMarginsPx =
		fixedWidthFraction !== undefined && profile.generation === 'legacy'
			? firstCellLeftMarginPx + (legacyCellPadding((firstRow?.length ?? 0) - 1)?.right ?? 0)
			: undefined;
	const lastCellRightMarginPx = table.floating
		? (legacyCellPadding((firstRow?.length ?? 0) - 1)?.right ?? 0)
		: 0;
	const outerCellMarginsPx =
		firstCellLeftMarginPx || lastCellRightMarginPx
			? { left: firstCellLeftMarginPx, right: lastCellRightMarginPx }
			: undefined;
	// Word 16 moves the table even without a saved mode or indent, but only when a table style
	// applies (Word's default template always saves one).
	const movesForCellText =
		profile.generation === 'legacy' &&
		(indent !== undefined || hasTableStyle(table, model.tableStyles)) &&
		parentLayout === undefined &&
		!table.floating;
	const alignFirstCellText = movesForCellText && (!level.alignment || level.alignment === 'left');
	const effectiveIndentPx =
		(indent ? twipsToPx(indent) : 0) - (alignFirstCellText ? firstCellLeftMarginPx : 0);
	const cellAt = (rowIndex: number, gridIndex: number) => {
		const starts = gridIndexes[rowIndex];
		if (!starts) return undefined;
		// Leftmost match: a zero-span cell shares its start with the next one, and the first wins.
		let low = 0;
		let high = starts.length - 1;
		let found = -1;
		while (low <= high) {
			const mid = (low + high) >> 1;
			const at = starts[mid]!;
			if (at === gridIndex) found = mid;
			if (at < gridIndex) low = mid + 1;
			else high = mid - 1;
		}
		return found < 0 ? undefined : table.rows[rowIndex]?.[found];
	};
	let mergedRowParagraph: LayoutParagraph | undefined;
	// A continuation can be on another page with no text of its own. Keep the
	// visible cell's identity even when the page holding its start is unmounted.
	const mergeOrigins = new Map<TableCell, string>();
	// The cell that starts each vertical merge and its resolved fill, worked out once per merge as the
	// rows are adapted top to bottom.
	const origins = new Map<GridCell, GridCell>();
	const originOf = (grid: TableGrid, entry: GridCell): GridCell => {
		const above = entry.row > 0 ? grid.cellAt(entry.row - 1, entry.col) : undefined;
		const origin = above ? (origins.get(above) ?? mergeOrigin(grid, above)) : entry;
		origins.set(entry, origin);
		return origin;
	};
	const fills = new Map<GridCell, string | undefined>();
	const fillOf = (origin: GridCell): string | undefined => {
		if (!fills.has(origin))
			fills.set(
				origin,
				cssHex(
					resolveCellVisuals(
						table,
						origin.cell,
						{
							row: origin.row,
							lastRow: origin.row,
							column: origin.col,
							lastColumn: origin.col + origin.span - 1,
							rowCount: table.rows.length,
							columnCount,
						},
						model.tableStyles,
						model.theme,
						tableStyleFor(origin.row, origin.col, tableLookForRow(table, origin.row)),
					).shadingFill,
				),
			);
		return fills.get(origin);
	};
	// The last paragraph of the cell before, in document order, for contextual spacing.
	let previousCellLast: LayoutParagraph | undefined;
	const rows: LayoutTableRow[] = table.rows.map((row, rowIndex) => {
		const look = tableLookForRow(table, rowIndex);
		const overrides = rowOverrides[rowIndex];
		const props = table.rowProperties?.[rowIndex];
		const layout = rowLayout(props);
		// A conditional style supplies the default; an explicit row setting wins.
		if (props?.header === undefined && row.length && tableStyleFor(rowIndex, 0, look).header)
			layout.isHeader = true;
		const defaultMergeMark =
			layout.heightRule !== 'exact' &&
			merges &&
			row.some((cell) => cell.hideMark) &&
			row.every((cell, index) => {
				const entry = merges.rows[rowIndex]?.[index];
				return cell.verticalMerge === 'continue' || (entry && rowSpanOf(merges, entry) > 1);
			});
		let mergedRowTopBorderPx = 0;
		const tableBorders = overrides?.borders
			? { ...table, borders: { ...table.borders, ...overrides.borders } }
			: table;
		return {
			...layout,
			...(autofit && layoutFor(rowIndex) === 'fixed' ? { fixedGrid: true as const } : {}),
			cells: row.map((cell, cellIndex): LayoutTableCell => {
				const start = expectDefined(gridIndexes[rowIndex]?.[cellIndex], 'table cell grid index');
				const span = cell.gridSpan ?? 1;
				const tableStyle = tableStyleFor(rowIndex, start, look);
				const visuals = resolveCellVisuals(
					tableBorders,
					cell,
					{
						row: rowIndex,
						lastRow: rowIndex,
						column: start,
						lastColumn: start + span - 1,
						rowCount: table.rows.length,
						columnCount,
					},
					model.tableStyles,
					model.theme,
					tableStyle,
				);
				let borders: LayoutCellBorders | undefined;
				let mergeEdges: LayoutCellBorders | undefined;
				if (visuals.borders) {
					const declaredTop = border(visuals.borders.top, model.theme, true, true);
					if (defaultMergeMark)
						mergedRowTopBorderPx = Math.max(mergedRowTopBorderPx, reservedBorderPx(declaredTop));
					const top = cell.verticalMerge === 'continue' ? undefined : declaredTop;
					const right = border(visuals.borders.right, model.theme, true);
					const bottom =
						hasVerticalMerge && cellAt(rowIndex + 1, start)?.verticalMerge === 'continue'
							? undefined
							: border(visuals.borders.bottom, model.theme, true, true);
					const left = border(visuals.borders.left, model.theme, true);
					// The edges a merge hides inside it close and reopen it at a page break.
					const hiddenTop = top ? undefined : declaredTop;
					const hiddenBottom =
						bottom || !hasVerticalMerge
							? undefined
							: border(visuals.borders.bottom, model.theme, true, true);
					if (hiddenTop || hiddenBottom)
						mergeEdges = {
							...(hiddenTop ? { top: hiddenTop } : {}),
							...(hiddenBottom ? { bottom: hiddenBottom } : {}),
						};
					if (top || right || bottom || left) {
						borders = {};
						if (top) borders.top = top;
						if (right) borders.right = right;
						if (bottom) borders.bottom = bottom;
						if (left) borders.left = left;
					}
				}
				const padding =
					overrides?.cellMargins || cell.margins || tableStyle.margins || tableStyle.cellMargins
						? cellPaddingPx(cellMarginsFor(rowIndex, cell, tableStyle))
						: defaultPadding;
				const verticalAlign = cell.verticalAlign ?? tableStyle.verticalAlign;
				const width =
					gridWidth(start, span) ?? (cell.widthTwips ? twipsToPx(cell.widthTwips) : undefined);
				const xPx = grid ? gridWidth(0, start) : undefined;
				// Word fills the whole merged cell with the fill of the cell that starts it, resolved for that
				// cell's own row (a first-row or band fill included); a continuation's own fill never shows.
				const mergeEntry = merges?.rows[rowIndex]?.[cellIndex];
				const mergeStart =
					merges && cell.verticalMerge === 'continue' && mergeEntry
						? originOf(merges, mergeEntry)
						: undefined;
				const fill =
					mergeStart && mergeStart !== mergeEntry
						? fillOf(mergeStart)
						: cssHex(visuals.shadingFill);
				// Layout can size a valid merge even if a different row prevents structure edits.
				let rowSpan = 1;
				if (cell.verticalMerge === 'restart') {
					const origin = cell.paragraphs[0]?.id;
					for (let index = rowIndex + 1; index < table.rows.length; index++) {
						const below = cellAt(index, start);
						if (below?.verticalMerge !== 'continue' || spanOf(below) !== span) break;
						if (origin) mergeOrigins.set(below, origin);
						rowSpan++;
					}
				}
				const mergeOriginId = rowSpan > 1 ? cell.paragraphs[0]?.id : mergeOrigins.get(cell);
				const blocks = cellSourceBlocks(cell);
				const first = blocks[0];
				const last = blocks.at(-1);
				const nestedTableEnd = blocks.at(-2)?.type === 'table';
				const bareMergeMark =
					cell.verticalMerge === 'continue' &&
					blocks.length === 1 &&
					first?.type === 'paragraph' &&
					namesOnlyItsStyle(first.sourceParagraphPropertiesXml) &&
					namesOnlyItsStyle(first.restoredParagraphPropertiesXml) &&
					first.lineSpacingTwips === undefined &&
					first.spacingBeforeTwips === undefined &&
					first.spacingAfterTwips === undefined &&
					!first.spacingBeforeAuto &&
					!first.spacingAfterAuto &&
					isEmptyParagraph(first) &&
					first.runs.length <= 1 &&
					first.runs.every(
						(run) =>
							run.text === '' &&
							run.fontSize === undefined &&
							run.fontSizeComplexScript === undefined &&
							run.positionHalfPoints === undefined,
					);
				const adaptCellParagraph = (paragraph: Paragraph): LayoutParagraph => {
					// An exact-height cell starts its first paragraph without automatic space above it.
					const suppressAutoBefore = layout.heightRule === 'exact' && first?.id === paragraph.id;
					const laidOut = adaptParagraph(paragraph, undefined, tableStyle, suppressAutoBefore);
					// Word ignores explicit page-break runs inside cells. Keep their source offsets.
					if (laidOut.runs.some((run) => run.breakAfter === 'page')) {
						laidOut.runs = laidOut.runs.map((run) => {
							if (run.breakAfter !== 'page') return run;
							const { breakAfter: _ignored, ...text } = run;
							return text;
						});
					}
					const adapted = withAutoTextColor(laidOut, laidOut.shading ?? fill);
					adapted.inTableCell = true;
					const between = betweenBorders.get(laidOut);
					if (between) betweenBorders.set(adapted, between);
					if (last?.id !== paragraph.id) return adapted;
					if (cell.hideMark) {
						const hidden: LayoutParagraph = { ...adapted, hideCellEndMark: true };
						if (between) betweenBorders.set(hidden, between);
						return hidden;
					}
					if (
						!nestedTableEnd ||
						!isEmptyParagraph(paragraph) ||
						adapted.runs.some((run) => run.text || run.object || run.breakAfter)
					)
						return adapted;
					// Word gives the required empty paragraph immediately after a nested table no
					// layout height, but writes its mark as a half-point space in the PDF.
					return {
						...adapted,
						emptyLineFont: {
							...(adapted.emptyLineFont ?? fontOf({ text: '' })),
							sizePx: ptToPx(0.5),
						},
						spacingBeforeTwips: NO_TWIPS,
						spacingAfterTwips: NO_TWIPS,
						lineSpacingRule: 'exact',
						lineSpacingTwips: NO_TWIPS,
					};
				};
				const adaptedBlocks = blocks.map((block) =>
					block.type === 'paragraph'
						? adaptCellParagraph(block)
						: adaptTable(
								block,
								model,
								adaptParagraph,
								layoutFor(rowIndex) ?? 'fixed',
								betweenBorders,
							),
				);
				// Consecutive paragraphs of a cell with identical borders share one box, as in the body
				// (M-123: bordered form lines in a cell; Word adds no border gaps between them).
				groupParagraphBorders(adaptedBlocks, betweenBorders);
				const cellBlocks = applyCellParagraphSpacing(
					adaptedBlocks,
					defaultParagraphStyle,
					previousCellLast,
				);
				const lastBlock = cellBlocks.at(-1);
				previousCellLast = lastBlock?.kind === 'paragraph' ? lastBlock : undefined;
				const textRotation =
					parentLayout === undefined &&
					cellBlocks.every(
						(block) =>
							block.kind === 'paragraph' && !block.floats?.length && !block.footnotes?.length,
					)
						? cell.textDirection === 'tbRl'
							? 90
							: cell.textDirection === 'btLr'
								? 270
								: undefined
						: undefined;
				return {
					paragraphs: cellBlocks.filter((block) => block.kind === 'paragraph'),
					...(cell.gridSpan !== undefined ? { gridSpan: cell.gridSpan } : {}),
					...(cell.verticalMerge ? { verticalMerge: cell.verticalMerge } : {}),
					...(mergeOriginId ? { mergeOriginId } : {}),
					...(bareMergeMark ? { bareMergeMark: true as const } : {}),
					// A nested table has no merged-row growth, so its continuation lines still make room
					// for the merged text there.
					...(parentLayout !== undefined && cell.verticalMerge === 'continue'
						? { mergedContinuation: false }
						: {}),
					...(mergeEdges ? { mergeEdges } : {}),
					...(rowSpan > 1 ? { rowSpan } : {}),
					...(cell.sourceBlocks ? { blocks: cellBlocks } : {}),
					...(width !== undefined ? { widthPx: width } : {}),
					...(grid && xPx !== undefined ? { xPx } : {}),
					...(cell.widthTwips ? { preferredWidthPx: twipsToPx(cell.widthTwips) } : {}),
					...(cell.widthPercent ? { preferredFraction: cell.widthPercent } : {}),
					...(cell.noWrap ? { noWrap: true as const } : {}),
					...(addSpacing ? { addParagraphSpacing: true as const } : {}),
					padding,
					...(borders ? { borders } : {}),
					...(fill ? { shading: fill } : {}),
					...(textRotation ? { textRotation } : {}),
					// `both` (vertically justified) has no layout support yet and renders as top, as before.
					...(verticalAlign
						? { verticalAlign: verticalAlign === 'both' ? 'top' : verticalAlign }
						: {}),
				};
			}),
			...(defaultMergeMark
				? {
						mergedRowMark: {
							paragraph: (mergedRowParagraph ??= adaptParagraph({
								type: 'paragraph',
								id: '',
								runs: [],
							})),
							topBorderPx: mergedRowTopBorderPx,
						},
					}
				: {}),
		};
	});
	resolveSharedCellBorders(rows, gridIndexes);
	return {
		kind: 'table',
		id: table.id,
		...(grid ? { widthPx: grid.reduce((sum, width) => sum + width, 0) } : {}),
		...(fixedWidthFraction !== undefined ? { fixedWidthFraction } : {}),
		...(fixedLegacyMarginsPx !== undefined ? { fixedLegacyMarginsPx } : {}),
		...(effectiveIndentPx ? { indentPx: effectiveIndentPx } : {}),
		...(alignFirstCellText ? { alignFirstCellText: true } : {}),
		...(profile.generation === 'legacy'
			? { rowSplitIgnoresParagraphKeeps: true as const, allHeaderTableStaysInPlace: true as const }
			: {}),
		...(level.alignment ? { alignment: level.alignment } : {}),
		...(autofit
			? {
					autofit: {
						columns: Math.max(
							columnCount,
							...table.rows.map((_, index) => rowColumnCount(table, index)),
						),
						...(table.widthTwips ? { widthPx: twipsToPx(table.widthTwips) } : {}),
						...(table.widthPercent ? { widthFraction: table.widthPercent } : {}),
						...(parentLayout === 'autofit'
							? { fitParentCell: true as const }
							: autofitOverhangsCellMargins(profile)
								? {
										legacyMargins: true,
										...(movesForCellText && level.alignment === 'center'
											? { leftMarginRoom: true as const }
											: {}),
									}
								: {}),
					},
				}
			: {}),
		...(table.floating
			? {
					floating: {
						...floatingFrame(
							table.floating,
							parentLayout === undefined ? outerCellMarginsPx : undefined,
						),
						...(table.floating.horizontalAnchor === 'margin' &&
							!table.floating.xAlign &&
							table.floating.xTwips === undefined &&
							firstCellLeftMarginPx !== 0 && { offsetXPx: -firstCellLeftMarginPx }),
						// Word 2013 and later ignore the option (measured, `table-word-layout` p22, p23).
						...(model.doNotBreakWrappedTables && profile.generation === 'legacy'
							? { keepWhole: true as const }
							: {}),
						...(profile.generation === 'legacy' ? { spaceAfterAbove: true as const } : {}),
					},
				}
			: {}),
		rows,
	};
}

/**
 * The first paragraph of a table's first cell compares its contextual space before with the
 * paragraph before the table (R-contextuel-debut-cellule, cases D to D4 and D8).
 */
export function suppressTableStartSpacing<
	T extends LayoutParagraph | LayoutTable | { kind: string },
>(blocks: T[]): T[] {
	return blocks.map((block, index) => {
		const before = blocks[index - 1];
		if (block.kind !== 'table' || before?.kind !== 'paragraph') return block;
		const table = block as unknown as LayoutTable;
		const paragraph = before as unknown as LayoutParagraph;
		if (table.floating || paragraph.textFrame) return block;
		const [row, ...rows] = table.rows;
		const [cell, ...cells] = row?.cells ?? [];
		const own = cell?.blocks ?? cell?.paragraphs;
		const first = own?.[0];
		if (
			!row ||
			!cell ||
			first?.kind !== 'paragraph' ||
			!first.spacingBeforeTwips ||
			!suppressesContextualSpacing(first, paragraph)
		)
			return block;
		const spaced = { ...first, spacingBeforeTwips: NO_TWIPS };
		const replaced = {
			...cell,
			...(cell.blocks ? { blocks: [spaced, ...cell.blocks.slice(1)] } : {}),
			...(cell.paragraphs ? { paragraphs: [spaced, ...cell.paragraphs.slice(1)] } : {}),
		};
		return { ...table, rows: [{ ...row, cells: [replaced, ...cells] }, ...rows] } as unknown as T;
	});
}
