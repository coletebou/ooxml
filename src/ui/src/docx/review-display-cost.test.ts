// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { schema } from './schema';
import { reviewDisplayPlugin, type ReviewDisplayMode } from './review-display';

// Opening a document draws the review marks of every paragraph, and the display reads each inline node
// for a tracked change. Plain text has none, so the display must not build a run for it. The test
// counts the runs the display builds instead of timing the open (the core's own readers are counted
// in `revision-readers-plain-text.test.ts`).
const built = vi.hoisted(() => ({ runs: 0 }));
vi.mock(import('ooxml-core/docx/ui'), async (original) => {
	const real = await original();
	return {
		...real,
		inlineNodeRun: (...args: Parameters<typeof real.inlineNodeRun>) => {
			built.runs += 1;
			return real.inlineNodeRun(...args);
		},
	};
});

const insertion = schema.marks.insertion!.create({ author: 'Ada', id: 'i', date: '' });
const bold = schema.marks.bold!.create();
const p = (...content: ReturnType<typeof schema.text>[]) =>
	schema.nodes.paragraph!.create(null, content);
const plainDoc = schema.nodes.doc!.create(
	null,
	Array.from({ length: 12 }, (_, index) =>
		p(schema.text(`Line ${index} `), schema.text('bold', [bold])),
	),
);
const trackedDoc = schema.nodes.doc!.create(null, [
	p(schema.text('Plain')),
	p(schema.text('Keep '), schema.text('new', [insertion])),
	p(schema.text('Also plain')),
]);

function decorate(doc: typeof plainDoc, mode: ReviewDisplayMode) {
	built.runs = 0;
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({ doc, plugins: [reviewDisplayPlugin(() => mode)] }),
	});
	const hidden = [...view.dom.querySelectorAll('.dve-revision-hidden')].map((el) => el.textContent);
	view.destroy();
	return { hidden, runs: built.runs };
}

describe('review display cost', () => {
	it('builds no run for a document without tracked changes, in every mode', () => {
		for (const mode of ['all', 'simple', 'final', 'original'] as const) {
			expect(decorate(plainDoc, mode).runs).toBe(0);
		}
	});

	it('reads only the text that can hold a change, and still draws its mark', () => {
		const { runs } = decorate(trackedDoc, 'all');
		expect(runs).toBeGreaterThan(0);
		// The marked text is read for the marks and the balloons, never the plain pieces.
		expect(runs).toBeLessThanOrEqual(2);
		// Original view hides the inserted word, so the mark is still found.
		expect(decorate(trackedDoc, 'original').hidden).toEqual(['new']);
	});
});
