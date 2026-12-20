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
	const props = (value: Record<string, unknown>) => mark('runProperties', { props: value });
	const formatChange = { kind: 'formatChange', author: 'Ada', id: 'f1' };

	it('is false for text without a revision mark, whatever else it carries', () => {
		expect(mayCarryRevision(schema.text('plain'))).toBe(false);
		expect(mayCarryRevision(schema.text('bold', [mark('bold'), mark('italic')]))).toBe(false);
	});

	it('is false for kept run properties that hold no revision', () => {
		expect(mayCarryRevision(schema.text('caps', [props({ caps: true })]))).toBe(false);
		expect(
			mayCarryRevision(schema.text('spaced', [props({ characterSpacingTwips: 20, vanish: true })])),
		).toBe(false);
		expect(mayCarryRevision(schema.text('empty', [mark('runProperties')]))).toBe(false);
	});

	it('is true for an insertion, a deletion and kept run properties with a revision', () => {
		expect(mayCarryRevision(schema.text('new', [insertion()]))).toBe(true);
		expect(
			mayCarryRevision(
				schema.text('old', [mark('deletion', { author: 'Ada', id: 'd1', date: '' })]),
			),
		).toBe(true);
		expect(
			mayCarryRevision(schema.text('kept', [props({ caps: true, revision: formatChange })])),
		).toBe(true);
		expect(mayCarryRevision(schema.text('kept', [props({ formatRevision: formatChange })]))).toBe(
			true,
		);
	});

	it('looks at an atom only through its marks and its format', () => {
		const withFormat = (value: Record<string, unknown> | null) =>
			schema.nodes.pageBreak!.create({ kind: 'page', format: value && JSON.stringify(value) });
		expect(mayCarryRevision(schema.nodes.pageBreak!.create({ kind: 'page' }))).toBe(false);
		expect(mayCarryRevision(withFormat({ caps: true }))).toBe(false);
		expect(mayCarryRevision(withFormat({ formatRevision: formatChange }))).toBe(true);
		expect(mayCarryRevision(withFormat({ revision: formatChange }))).toBe(true);
		const marked = schema.nodes.pageBreak!.create({ kind: 'page' }, undefined, [insertion()]);
		expect(mayCarryRevision(marked)).toBe(true);
	});

	it('agrees with the run: only a node that may carry one has a revision', () => {
		const revisionNodes = [
			schema.text('new', [insertion()]),
			schema.text('fmt', [props({ revision: formatChange })]),
			schema.text('fmt', [props({ formatRevision: formatChange })]),
			schema.nodes.pageBreak!.create({
				kind: 'page',
				format: JSON.stringify({ formatRevision: formatChange }),
			}),
			schema.nodes.pageBreak!.create({ kind: 'page' }, undefined, [insertion()]),
		];
		for (const node of revisionNodes) {
			const run = inlineNodeRun(node)!;
			expect(Boolean(run.revision || run.formatRevision)).toBe(true);
			expect(mayCarryRevision(node)).toBe(true);
		}
		const plainNodes = [
			schema.text('a'),
			schema.text('b', [mark('bold')]),
			schema.text('c', [props({ caps: true, characterSpacingTwips: 20 })]),
			schema.nodes.pageBreak!.create({ kind: 'page' }),
			schema.nodes.pageBreak!.create({ kind: 'column', format: JSON.stringify({ caps: true }) }),
		];
		for (const node of plainNodes) {
			const run = inlineNodeRun(node)!;
			expect(Boolean(run.revision || run.formatRevision)).toBe(false);
			expect(mayCarryRevision(node)).toBe(false);
		}
	});
});
