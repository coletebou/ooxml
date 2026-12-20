import type { Paragraph, Table } from '../model';

const OFF = new Set(['0', 'false', 'off']);

/** Whether row `index` carries `w:trPr/w:hidden` (an on/off element, on unless it says otherwise). */
function marksRowHidden(table: Table, index: number): boolean {
	const written = table.rowProperties?.[index]?.writtenProperties?.hidden;
	if (!written) return false;
	const value = written.val?.toLowerCase();
	return value === undefined || !OFF.has(value);
}

/**
 * The table as Print Layout shows it. Word leaves out a row marked hidden whose cells hold only hidden
 * text, with the paragraph marks included, whatever its height. A hidden row with anything visible in
 * it, and a row of hidden text that is not marked hidden, keep their room. A row in a vertical merge
 * stays, so the merge keeps its rows. Returns the table itself when nothing is left out and
 * `undefined` when no row is left.
 */
export function withoutHiddenRows(
	table: Table,
	isHiddenParagraph: (paragraph: Paragraph) => boolean,
): Table | undefined {
	const leftOut = (index: number) =>
		marksRowHidden(table, index) &&
		table.rows[index]!.every(
			(cell) =>
				!cell.verticalMerge &&
				!cell.nestedTables?.length &&
				cell.paragraphs.every(isHiddenParagraph),
		);
	if (!table.rows.some((_, index) => leftOut(index))) return table;
	const kept = table.rows.flatMap((_, index) => (leftOut(index) ? [] : [index]));
	if (!kept.length) return undefined;
	return {
		...table,
		rows: kept.map((index) => table.rows[index]!),
		rowProperties: kept.map((index) => table.rowProperties?.[index] ?? {}),
	};
}
