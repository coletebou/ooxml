// Clear All and Clear Formats rebase a conditional format's relative formulas when they trim its
// first range, as the clipboard paths already do, and undo restores it.
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { createWorkbook } from '../workbook';
import { rebaseConditionalFormat } from './clipboard-conditional';
import { createEditSession } from './session';

const range = (ref: string) => {
	const result = parseRange(ref);
	if (!result) throw new Error(ref);
	return result;
};

interface Rule {
	formula?: string;
}
interface Format {
	ranges: ReturnType<typeof range>[];
	rules: Rule[];
}

function open(ref = 'A1:A10', formula = 'B1>5') {
	const workbook = createWorkbook({ sheets: ['S'] });
	const session = createEditSession(workbook, { autoRowHeight: false });
	session.addConditionalFormat(0, {
		ranges: [range(ref)],
		rules: [{ type: 'expression', formula, style: { font: { bold: true } }, priority: 1 }],
	} as never);
	const sheet = workbook.sheets[0]!;
	const formats = () => sheet.conditionalFormats as unknown as Format[];
	return { session, formats };
}

describe('Clear All and Clear Formats rebase conditional formats', () => {
	for (const what of ['all', 'formats'] as const) {
		it(`clear '${what}' of the first range's start moves the formula with the new start`, () => {
			const { session, formats } = open();
			session.clearRange(0, range('A1'), what);
			expect(formats()[0]!.ranges).toEqual([range('A2:A10')]);
			// A2 still reads B2: the rule's anchor moved one row down, so its formula did too.
			expect(formats()[0]!.rules[0]!.formula).toBe('B2>5');
		});
	}

	it('a clear that leaves the first range start alone keeps the formula', () => {
		const { session, formats } = open();
		session.clearRange(0, range('A5'), 'all');
		expect(formats()[0]!.ranges).toEqual([range('A1:A4'), range('A6:A10')]);
		expect(formats()[0]!.rules[0]!.formula).toBe('B1>5');
	});

	it('clearing contents or comments leaves the format alone', () => {
		const { session, formats } = open();
		session.clearRange(0, range('A1'), 'contents');
		session.clearRange(0, range('A1'), 'comments');
		expect(formats()[0]!.ranges).toEqual([range('A1:A10')]);
		expect(formats()[0]!.rules[0]!.formula).toBe('B1>5');
	});

	it('a clear over the whole range removes the format, and undo restores range and formula', () => {
		const { session, formats } = open('A1:A3');
		session.clearRange(0, range('A1:A3'), 'all');
		expect(formats()).toEqual([]);
		session.undo();
		expect(formats()[0]!.ranges).toEqual([range('A1:A3')]);
		expect(formats()[0]!.rules[0]!.formula).toBe('B1>5');
	});

	it('undo of a clear that rebased brings back the original start and formula', () => {
		const { session, formats } = open();
		session.clearRange(0, range('A1:A2'), 'formats');
		expect(formats()[0]!.rules[0]!.formula).toBe('B3>5');
		session.undo();
		expect(formats()[0]!.ranges).toEqual([range('A1:A10')]);
		expect(formats()[0]!.rules[0]!.formula).toBe('B1>5');
	});

	it('rebases a format onto new ranges without changing the input', () => {
		const { formats } = open();
		const rebased = rebaseConditionalFormat(formats()[0] as never, [range('A3:A10')]);
		expect((rebased as unknown as Format).rules[0]!.formula).toBe('B3>5');
		// The input is not changed.
		expect(formats()[0]!.rules[0]!.formula).toBe('B1>5');
	});
});

describe('rebaseConditionalFormat anchors at the bounding box and wraps rule offsets', () => {
	const format = (refs: string[], formula: string) =>
		({
			ranges: refs.map(range),
			rules: [{ type: 'expression', formula, style: { font: { bold: true } }, priority: 1 }],
		}) as never;
	const formulaOf = (f: { rules: unknown[] }) => (f.rules[0] as Rule).formula;

	it('keeps the formula when the removed first range does not hold the bounding start', () => {
		// Excel writes a rule's relative references against the top-left of the bounding box of all
		// its ranges (A1 here, whichever range is listed first), so dropping C1:D2 leaves it at A1.
		const next = rebaseConditionalFormat(format(['C1:D2', 'A1:A2'], 'C1<>""'), [range('A1:A2')]);
		expect(formulaOf(next)).toBe('C1<>""');
	});

	it('moves the formula when the removed range held the bounding start', () => {
		// The bounding start goes from A1 to A3 (not from C1, the first range's start, to A3).
		const next = rebaseConditionalFormat(format(['C1:D2', 'A3:A4'], 'C1<>""'), [range('A3:A4')]);
		expect(formulaOf(next)).toBe('C3<>""');
	});

	it('stores a reference moved past the last row modulo the grid, as the evaluator reads it', () => {
		// A rule keeps offsets modulo the 1,048,576-row grid (compileRuleTemplate), so a move that
		// pushes C600000 off the sheet wraps to row 75711 instead of becoming #REF!.
		const next = rebaseConditionalFormat(format(['C1:C10'], 'C600000<>""'), [
			range('C524288:C524297'),
		]);
		expect(formulaOf(next)).toBe('C75711<>""');
	});
});
