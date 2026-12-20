import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { markSpecs } from './schema-marks';
import { pageBreakNodeSpec } from './break-note-schema';
import { inlineNodeRun, mayCarryRevision } from './run-adapter';

const schema = new Schema({
	nodes: {
		doc: { content: 'inline*' },
		text: { group: 'inline' },
		pageBreak: pageBreakNodeSpec,
	},
	marks: markSpecs,
});
const mark = (name: string, attrs?: Record<string, unknown>) => schema.marks[name]!.create(attrs);
const insertion = () => mark('insertion', { author: 'Ada', id: 'i1', date: '' });

describe('mayCarryRevision', () => {
	it('is false for text without a revision mark, whatever else it carries', () => {
		expect(mayCarryRevision(schema.text('plain'))).toBe(false);
		expect(mayCarryRevision(schema.text('bold', [mark('bold'), mark('italic')]))).toBe(false);
	});

	it('is true for an insertion, a deletion, kept run properties and every atom', () => {
		expect(mayCarryRevision(schema.text('new', [insertion()]))).toBe(true);
		expect(
			mayCarryRevision(
				schema.text('old', [mark('deletion', { author: 'Ada', id: 'd1', date: '' })]),
			),
		).toBe(true);
		expect(
			mayCarryRevision(schema.text('kept', [mark('runProperties', { props: { caps: true } })])),
		).toBe(true);
		expect(mayCarryRevision(schema.nodes.pageBreak!.create({ kind: 'page' }))).toBe(true);
	});

	it('agrees with the run: only a node that may carry one has a revision', () => {
		const carrying = [
			schema.text('new', [insertion()]),
			schema.text('fmt', [
				mark('runProperties', {
					props: { revision: { kind: 'formatChange', author: 'Ada', id: 'f1' } },
				}),
			]),
		];
		for (const node of carrying) {
			const run = inlineNodeRun(node)!;
			expect(Boolean(run.revision || run.formatRevision)).toBe(true);
			expect(mayCarryRevision(node)).toBe(true);
		}
		const plain = [schema.text('a'), schema.text('b', [mark('bold')])];
		for (const node of plain) {
			const run = inlineNodeRun(node)!;
			expect(Boolean(run.revision || run.formatRevision)).toBe(false);
			expect(mayCarryRevision(node)).toBe(false);
		}
	});
});
