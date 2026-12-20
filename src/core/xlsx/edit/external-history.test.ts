// `EditSessionOptions.keepHistoryOnExternal`. A change applied through `applyExternal` trims the
// undo history by default (a structural change clears it, a cell change drops the steps that
// touched those cells). A host that applies the undo and redo images of its own recorded entries
// through `applyExternal`, and rolls the engine's history back by step count afterwards, asks for
// the history to stay as it is.
import { describe, expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';

function sessionWith(keepHistoryOnExternal?: boolean) {
	const session = createEditSession(createWorkbook(), {
		...(keepHistoryOnExternal === undefined ? {} : { keepHistoryOnExternal }),
	});
	session.setCellInput(0, 0, 0, '1');
	session.setCellInput(0, 5, 5, '2');
	return session;
}

describe('applyExternal and the undo history', () => {
	it('by default a structural external change clears the history', () => {
		const session = sessionWith();
		session.applyExternal(() => ({ label: 'Remote', structural: true, sheet: 0 }));
		expect(session.canUndo()).toBe(false);
	});

	it('by default a cell change drops the step that touched those cells and the older ones', () => {
		const session = sessionWith();
		const sheet = session.workbook.sheets[0]!;
		session.applyExternal(() => {
			putCell(sheet, 5, 5, { value: 9 });
			return { label: 'Remote', sheet: 0, cells: [{ sheet: 0, row: 5, col: 5 }] };
		});
		expect(session.canUndo()).toBe(false);
	});

	it('with the option, a structural external change leaves both steps to undo, in order', () => {
		const session = sessionWith(true);
		session.applyExternal(() => ({ label: 'Remote', structural: true, sheet: 0 }));
		const sheet = session.workbook.sheets[0]!;
		expect(session.undo()).toBe(true);
		expect(getCell(sheet, 5, 5)).toBeUndefined();
		expect(session.undo()).toBe(true);
		expect(getCell(sheet, 0, 0)).toBeUndefined();
		expect(session.undo()).toBe(false);
	});

	it('with the option, a cell change and a failed apply leave the history alone too', () => {
		const session = sessionWith(true);
		const sheet = session.workbook.sheets[0]!;
		session.applyExternal(() => {
			putCell(sheet, 5, 5, { value: 9 });
			return { label: 'Remote', sheet: 0, cells: [{ sheet: 0, row: 5, col: 5 }] };
		});
		expect(() =>
			session.applyExternal(() => {
				throw new Error('half applied');
			}),
		).toThrow('half applied');
		expect(session.undo()).toBe(true);
		expect(session.undo()).toBe(true);
		expect(session.canUndo()).toBe(false);
	});
});
