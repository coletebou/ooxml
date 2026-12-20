// Insert page number ignores a PAGE field a tracked deletion removes.
import { createDocument, type Paragraph } from 'ooxml-core/docx';
import { describe, expect, it } from 'vitest';
import { withPageNumber } from './header-footer-commands';

let n = 0;
const id = () => `t${n++}`;

describe('withPageNumber with a tracked-deleted PAGE field', () => {
	it('adds a live page number instead of re-aligning the deleted one', () => {
		const base = createDocument();
		base.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Body' }] }];
		const model = withPageNumber(base, 'bottom', 'left', id);
		const revision = {
			kind: 'delete' as const,
			id: '1',
			author: 'Reviewer',
			date: '2026-01-01T00:00:00Z',
		};
		const footer = () => model.sections![0]!.footers!.default!.blocks as Paragraph[];
		footer()[0]!.runs = [
			{ text: '', fieldChar: 'begin', revision },
			{ text: '', fieldCode: ' PAGE ', revision },
			{ text: '', fieldChar: 'separate', revision },
			{ text: '4', revision },
			{ text: '', fieldChar: 'end', revision },
		];
		const changed = withPageNumber(model, 'bottom', 'center', id);
		const paragraphs = changed.sections![0]!.footers!.default!.blocks as Paragraph[];
		expect(paragraphs).toHaveLength(2);
		expect(paragraphs[0]!.runs.every((run) => run.revision?.kind === 'delete')).toBe(true);
		expect(paragraphs[1]!.align).toBe('center');
		expect(paragraphs[1]!.runs[0]?.field).toEqual({ instr: ' PAGE ', simple: true });
	});
});
