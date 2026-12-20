import { describe, expect, it } from 'vitest';
import type { CellRange } from '../address';
import { getCell, putCell } from '../cells';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';

// An edit of part of a legacy array formula is refused, but a sort that has at most one line to
// reorder writes nothing, so it refuses nothing. The session guard looked at the range a sort was
// asked for, not at the lines it moves.

const range = (r0: number, c0: number, r1: number, c1: number): CellRange => ({
	start: { row: r0, col: c0 },
	end: { row: r1, col: c1 },
});

/** D7 is a header, D8:D10 a legacy array formula ({=ROW(A1:A3)*2}: 2, 4, 6). */
function withArray() {
	const wb = createWorkbook();
	const sheet = wb.sheets[0]!;
	putCell(sheet, 6, 3, { value: 'h' });
	putCell(sheet, 7, 3, { formula: 'ROW(A1:A3)*2', arrayRange: range(7, 3, 9, 3), value: 2 });
	putCell(sheet, 8, 3, { value: 4 });
	putCell(sheet, 9, 3, { value: 6 });
	const session = createEditSession(wb, { autoRowHeight: false });
	return { sheet, session };
}

const column = (sheet: ReturnType<typeof withArray>['sheet']) =>
	[7, 8, 9].map((row) => getCell(sheet, row, 3)?.value);

describe('sorting beside part of an array formula', () => {
	it('lets a sort of a one-row filter body through, as nothing is written', () => {
		const { sheet, session } = withArray();
		session.setAutoFilter(0, range(6, 3, 7, 3));
		session.sortByColumn(0, 3, false);
		expect(column(sheet)).toEqual([2, 4, 6]);
		expect(getCell(sheet, 7, 3)?.arrayRange).toEqual(range(7, 3, 9, 3));
	});

	it('lets a sort of one line through (a range, no header)', () => {
		const { sheet, session } = withArray();
		session.sort(0, range(7, 3, 7, 3), [{ col: 3 }], false);
		expect(column(sheet)).toEqual([2, 4, 6]);
	});

	it('still refuses a sort that reorders part of the array', () => {
		const { sheet, session } = withArray();
		session.setAutoFilter(0, range(6, 3, 8, 3));
		expect(() => session.sortByColumn(0, 3, true)).toThrow('Cannot change part of an array.');
		expect(column(sheet)).toEqual([2, 4, 6]);
		expect(() => session.sort(0, range(7, 3, 8, 3), [{ col: 3, descending: true }], false)).toThrow(
			'Cannot change part of an array.',
		);
	});
});
