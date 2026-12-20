import { describe, expect, it, vi } from 'vitest';
import { Schema } from 'prosemirror-model';
import type { TextRun } from '../model';
import { markSpecs } from './schema-marks';
import { pageBreakNodeSpec } from './break-note-schema';
import { appendInlineNode, inlineNodeRun } from './run-adapter';

// Reading a document's inline nodes as runs happens several times while it opens (the review display,
// the change list, the style pass). `appendInlineNode` used to build `extraRunProperties` and six JSON
// strings for each node, even when the node stood alone or its formatting already differed from the
// run before it. These tests count that work instead of timing it.
const extra = vi.hoisted(() => ({ calls: 0 }));
vi.mock('./run-extra-mark', async (importOriginal) => {
	const original = await importOriginal<typeof import('./run-extra-mark')>();
	return {
		...original,
		extraRunProperties: (run: TextRun) => {
			extra.calls += 1;
			return original.extraRunProperties(run);
		},
	};
});

const schema = new Schema({
	nodes: {
		doc: { content: 'inline*' },
		text: { group: 'inline' },
		pageBreak: pageBreakNodeSpec,
	},
	marks: markSpecs,
});
const mark = (name: string, attrs?: Record<string, unknown>) => schema.marks[name]!.create(attrs);
const runsOf = (...nodes: ReturnType<typeof schema.text>[]): TextRun[] => {
	const runs: TextRun[] = [];
	for (const node of nodes) appendInlineNode(runs, node);
	return runs;
};
const insertion = () => mark('insertion', { author: 'Ada', id: 'i1', date: '' });

describe('appendInlineNode work', () => {
	it('builds no extra run properties for a node read on its own', () => {
		extra.calls = 0;
		expect(inlineNodeRun(schema.text('plain'))).toEqual({ text: 'plain' });
		expect(extra.calls).toBe(0);
	});

	it('does not look at the extra run properties when the formatting already differs', () => {
		extra.calls = 0;
		const runs = runsOf(schema.text('a'), schema.text('b', [mark('bold')]));
		expect(runs.map((run) => run.text)).toEqual(['a', 'b']);
		expect(extra.calls).toBe(0);
	});
});

describe('appendInlineNode joins', () => {
	it('joins neighbouring text with the same formatting', () => {
		const bold = [mark('bold')];
		expect(runsOf(schema.text('a', bold), schema.text('b', bold)).map((r) => r.text)).toEqual([
			'ab',
		]);
		expect(runsOf(schema.text('a'), schema.text('b')).map((r) => r.text)).toEqual(['ab']);
	});

	it('keeps text with a different revision, link or extra run properties apart', () => {
		const props = (value: Record<string, unknown>) => mark('runProperties', { props: value });
		expect(runsOf(schema.text('a'), schema.text('b', [insertion()]))).toHaveLength(2);
		expect(
			runsOf(
				schema.text('a', [mark('link', { href: 'https://a.example' })]),
				schema.text('b', [mark('link', { href: 'https://b.example' })]),
			),
		).toHaveLength(2);
		expect(runsOf(schema.text('a'), schema.text('b', [props({ caps: true })]))).toHaveLength(2);
		expect(
			runsOf(schema.text('a', [props({ caps: true })]), schema.text('b', [props({ caps: true })])),
		).toHaveLength(1);
	});

	it('keeps text apart across a break', () => {
		const runs: TextRun[] = [];
		appendInlineNode(runs, schema.text('a'));
		appendInlineNode(runs, schema.nodes.pageBreak!.create({ kind: 'page' }));
		appendInlineNode(runs, schema.text('b'));
		expect(runs.map((run) => run.text)).toEqual(['a', '', 'b']);
	});
});
