import { describe, expect, it, vi } from 'vitest';
import { Schema } from 'prosemirror-model';
import { markSpecs } from './schema-marks';
import { pageBreakNodeSpec } from './break-note-schema';
import { collectRevisionRanges } from './review-commands';
import { formattingRevision } from './review-formatting';
import { inlineTextRevision } from './review-inline-revisions';

// The change list and the review display read every inline node of a document for its tracked change
// while it opens. Plain text has none, so those readers must not build its run. These tests count the
// runs built instead of timing them.
const built = vi.hoisted(() => ({ runs: 0 }));
vi.mock('./run-adapter', async (importOriginal) => {
	const original = await importOriginal<typeof import('./run-adapter')>();
	return {
		...original,
		inlineNodeRun: (...args: Parameters<typeof original.inlineNodeRun>) => {
			built.runs += 1;
			return original.inlineNodeRun(...args);
		},
	};
});

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*', group: 'block' },
		text: { group: 'inline' },
		pageBreak: pageBreakNodeSpec,
	},
	marks: markSpecs,
});
const mark = (name: string, attrs?: Record<string, unknown>) => schema.marks[name]!.create(attrs);
const insertion = () => mark('insertion', { author: 'Ada', id: 'i1', date: '' });
const formatChange = () =>
	mark('runProperties', {
		props: { formatRevision: { kind: 'formatChange', author: 'Bo', id: 'f1' } },
	});
const doc = (...paragraphs: ReturnType<typeof schema.text>[][]) =>
	schema.node(
		'doc',
		null,
		paragraphs.map((content) => schema.node('paragraph', null, content)),
	);

describe('revision readers on plain text', () => {
	it('read no run for text that carries no revision mark', () => {
		built.runs = 0;
		const plain = schema.text('plain');
		const bold = schema.text('bold', [mark('bold'), mark('italic')]);
		expect(formattingRevision(plain)).toBeUndefined();
		expect(formattingRevision(bold)).toBeUndefined();
		expect(inlineTextRevision(plain)).toBeUndefined();
		expect(inlineTextRevision(bold)).toBeUndefined();
		expect(built.runs).toBe(0);
	});

	it('read no run for kept run properties or an atom that hold no revision', () => {
		built.runs = 0;
		const caps = schema.text('caps', [mark('runProperties', { props: { caps: true } })]);
		const stop = schema.nodes.pageBreak!.create({ kind: 'page', format: '{"caps":true}' });
		expect(formattingRevision(caps)).toBeUndefined();
		expect(inlineTextRevision(caps)).toBeUndefined();
		expect(formattingRevision(stop)).toBeUndefined();
		expect(inlineTextRevision(stop)).toBeUndefined();
		expect(built.runs).toBe(0);
	});

	it('read the run of an atom whose format holds a formatting revision', () => {
		built.runs = 0;
		const format = JSON.stringify({
			formatRevision: { kind: 'formatChange', author: 'Bo', id: 'f2' },
		});
		const stop = schema.nodes.pageBreak!.create({ kind: 'page', format });
		expect(formattingRevision(stop)).toMatchObject({ kind: 'formatChange', author: 'Bo' });
		expect(built.runs).toBeGreaterThan(0);
	});

	it('list the changes of a document without reading a plain paragraph', () => {
		const plain = doc(
			[schema.text('One '), schema.text('two', [mark('bold')])],
			[schema.text('Three')],
		);
		built.runs = 0;
		expect(collectRevisionRanges(plain)).toEqual([]);
		expect(built.runs).toBe(0);
	});

	it('still find an insertion, a deletion and a kept formatting change', () => {
		built.runs = 0;
		const inserted = schema.text('new', [insertion()]);
		expect(inlineTextRevision(inserted)).toMatchObject({ kind: 'insert', author: 'Ada' });
		const deleted = schema.text('old', [mark('deletion', { author: 'Cy', id: 'd1', date: '' })]);
		expect(inlineTextRevision(deleted)).toMatchObject({ kind: 'delete', author: 'Cy' });
		expect(formattingRevision(schema.text('fmt', [formatChange()]))).toMatchObject({
			kind: 'formatChange',
			author: 'Bo',
		});
		expect(built.runs).toBeGreaterThan(0);
	});

	it('list the changes of a mixed document in order, reading only the marked text', () => {
		const mixed = doc(
			[schema.text('Keep '), schema.text('new', [insertion()]), schema.text(' tail')],
			[schema.text('Plain')],
			[schema.text('Fmt', [formatChange()])],
		);
		built.runs = 0;
		const ranges = collectRevisionRanges(mixed);
		expect(ranges.map((range) => [range.kind, range.author])).toEqual([
			['insert', 'Ada'],
			['formatChange', 'Bo'],
		]);
		// One read for each marked node's insertion and its formatting, none for the plain text.
		expect(built.runs).toBeLessThanOrEqual(4);
	});
});
