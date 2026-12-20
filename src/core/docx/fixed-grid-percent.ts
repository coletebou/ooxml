import type { Table } from './model';

/** The text column `fixedTableGrid` assumes for a percentage table width (Letter, 1in margins). */
export const NOMINAL_TEXT_COLUMN_TWIPS = 9360;
/** Word's half outer strokes (0.5 pt rules) inside a percentage table width, in twips. */
const OUTER_STROKES_TWIPS = 8;
const DEFAULT_SIDE_MARGIN_TWIPS = 108;

type Source = Pick<
	Table,
	'grid' | 'widthTwips' | 'widthPercent' | 'rows' | 'rowProperties' | 'cellMargins'
>;

/**
 * Whether every percentage-width cell, merged ones included, is the share of the saved grid that the grid columns
 * under it add up to. A table whose rows merge a fine grid (columns narrower than the cell margins under cells of
 * several columns) names a column's own share in no row; Word draws the grid it saved, narrow columns and all.
 */
function cellSharesMatchGrid(table: Source, grid: readonly number[], savedWidth: number): boolean {
	let counted = 0;
	for (const [index, row] of table.rows.entries()) {
		let start = table.rowProperties?.[index]?.gridBefore ?? 0;
		for (const cell of row) {
			const span = cell.gridSpan ?? 1;
			if (cell.widthPercent && cell.verticalMerge !== 'continue') {
				if (start + span > grid.length) return false;
				const under = grid.slice(start, start + span).reduce((sum, width) => sum + width, 0);
				if (Math.abs(cell.widthPercent * savedWidth - under) > savedWidth / 10000 + 1) return false;
				counted++;
			}
			start += span;
		}
	}
	return counted > 0;
}

/**
 * The columns of a fixed-layout table whose cells have percentage widths (`w:tcW type="pct"`),
 * as Word 16 lays them out (measured, `table-word-layout` w03 and w10-w27). Percentages are of
 * the table width. With a width of its own (`w:tblW`), shares that add up to less than the whole
 * grow in proportion and shares past it run out left to right. Without one, columns sized in
 * twips keep their width and the percentages take their share of the total; a table sized only
 * by percentages is as wide as makes its smallest share Word's narrowest column (both cell
 * margins and 20 twips). No column is narrower than that. Returns undefined when no cell has a
 * percentage width.
 */
export function percentFixedGrid(
	table: Source,
	sized: readonly (number | undefined)[],
	textColumnTwips = NOMINAL_TEXT_COLUMN_TWIPS,
): number[] | undefined {
	const grid = table.grid!;
	const shares: (number | undefined)[] = grid.map(() => undefined);
	for (const [index, row] of table.rows.entries()) {
		let start = table.rowProperties?.[index]?.gridBefore ?? 0;
		for (const cell of row) {
			const span = cell.gridSpan ?? 1;
			if (
				span === 1 &&
				cell.verticalMerge !== 'continue' &&
				cell.widthPercent &&
				start < grid.length
			)
				shares[start] = Math.max(shares[start] ?? 0, cell.widthPercent);
			start += span;
		}
	}
	if (shares.every((share) => share === undefined)) return undefined;
	// The grid Word saved, when every share agrees with it.
	const saved = grid.reduce((sum, width) => sum + width, 0);
	if (saved > 0 && cellSharesMatchGrid(table, grid, saved)) return undefined;
	if (table.widthPercent !== undefined && table.widthPercent > 1) {
		const savedWidth = grid.reduce((sum, width) => sum + width, 0);
		// Word keeps the saved over-wide grid when its columns already match the cell shares
		// (tdf164907_rowHeightAtLeast). A cell share is rounded to the nearest 1/5000.
		if (
			savedWidth > 0 &&
			shares.every(
				(share, index) =>
					share !== undefined && Math.abs(share * savedWidth - grid[index]!) <= savedWidth / 10000,
			)
		)
			return undefined;
	}
	const margins = table.cellMargins;
	const narrowest = Math.max(
		30,
		(margins?.left ?? DEFAULT_SIDE_MARGIN_TWIPS) +
			(margins?.right ?? DEFAULT_SIDE_MARGIN_TWIPS) +
			20,
	);
	const shareSum = shares.reduce<number>((sum, share) => sum + (share ?? 0), 0);
	const allPercent = shares.every((share) => share !== undefined);
	const own =
		table.widthTwips ??
		(table.widthPercent !== undefined
			? table.widthPercent * (textColumnTwips - OUTER_STROKES_TWIPS)
			: undefined);
	const other = (index: number) => sized[index] ?? grid[index]!;
	let total: number;
	let room: number;
	const widths = grid.map(() => 0);
	if (own === undefined && !allPercent && shareSum >= 1) {
		// The percentages leave no room: the table fills the text column and the other columns
		// keep only Word's narrowest width.
		total = textColumnTwips - OUTER_STROKES_TWIPS;
		room = total;
		shares.forEach((share, index) => {
			if (share === undefined) room -= widths[index] = narrowest;
		});
		total = room;
	} else {
		shares.forEach((share, index) => {
			if (share === undefined) widths[index] = other(index);
		});
		const fixed = widths.reduce((sum, width) => sum + width, 0);
		const smallest = Math.min(...shares.filter((share): share is number => share !== undefined));
		total = own ?? (allPercent ? narrowest / smallest : fixed / Math.max(1e-6, 1 - shareSum));
		room = (own ?? total) - (allPercent ? 0 : fixed);
	}
	// Shares of a table sized only by percentages that add up to less than the whole grow in
	// proportion; shares past the whole run out left to right.
	// The same for a table with a width of its own whose other columns keep their grid width (the cells of 0
	// percent): the shares that leave part of the table empty grow into the room those columns leave, as Word draws
	// a table whose tracked grid change left stale shares (well under the whole in all) beside a grid filling the table.
	const mixedFill =
		own !== undefined && !allPercent && shareSum > 0 && shareSum * own < room - 1
			? room / (shareSum * own)
			: 1;
	const grow = allPercent && shareSum < 1 ? 1 / shareSum : mixedFill;
	shares.forEach((share, index) => {
		if (share === undefined) return;
		const width = Math.max(0, Math.min(share * grow * total, room));
		room -= width;
		widths[index] = width;
	});
	// The columns that keep their saved width in a table with stale shares stay as narrow as Word saved them.
	return widths.map((width, index) =>
		mixedFill !== 1 && shares[index] === undefined
			? Math.round(width)
			: Math.max(narrowest, Math.round(width)),
	);
}
