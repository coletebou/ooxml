// Insert caption adds a paragraph, renumbers the captions after it, then renumbers its own SEQ field, all in
// one transaction. With Track Changes on, a step that edits what an earlier step of the same batch inserted has
// no place in the document before the batch, so the tracker mapped it to the edge of that insertion and left it
// as a stray paragraph. The batch must be tracked as the one insertion it amounts to.
import { describe, expect, it } from 'vitest';
import { Schema, type Node } from 'prosemirror-model';
import { EditorState, type Transaction } from 'prosemirror-state';
import { markSpecs } from './schema-marks';
import { paragraphAttrs } from './paragraph-attributes';
import { collectRevisionRanges } from './review-commands';
import { trackChangesPlugin } from './track-changes-mode';

const attrs = Object.fromEntries(
	Object.entries(paragraphAttrs({ type: 'paragraph', id: '', runs: [] })).map(([key, value]) => [
		key,
		{ default: value },
	]),
);
const schema = new Schema({
	nodes: {
		doc: { content: 'block+', attrs: { sections: { default: null } } },
		paragraph: { content: 'inline*', group: 'block', attrs },
		text: { group: 'inline' },
	},
	marks: markSpecs,
});
const paragraph = (text: string) => schema.node('paragraph', null, text ? schema.text(text) : []);
const start = (...texts: string[]) => schema.node('doc', null, texts.map(paragraph));
const editor = (doc: Node) =>
	EditorState.create({
		doc,
		plugins: [
			trackChangesPlugin(
				() => 'Ada',
				() => true,
			),
		],
	});
/** The text each paragraph shows with every tracked deletion left out. */
function visible(doc: Node): string[] {
	const out: string[] = [];
	doc.forEach((block) => {
		let text = '';
		block.descendants((node) => {
			if (node.isText && !node.marks.some((mark) => mark.type.name === 'deletion'))
				text += node.text;
		});
		out.push(text);
	});
	return out;
}
/** Where the first paragraph holding `text` starts (its position before the node). */
function at(doc: Node, text: string): number {
	let found = -1;
	doc.forEach((block, offset) => {
		if (found < 0 && block.textContent === text) found = offset;
	});
	if (found < 0) throw new Error(`no paragraph "${text}"`);
	return found;
}
/** Replaces the one character `from` the text of the paragraph at `paragraphAt`, as a caption renumber does. */
function renumber(tr: Transaction, paragraphAt: number, offset: number, to: string) {
	const from = paragraphAt + 1 + offset;
	tr.replaceWith(from, from + 1, schema.text(to));
}

describe('a tracked step that edits inside an insertion of the same batch', () => {
	it('folds the renumber of a new caption into its one insertion', () => {
		const state = editor(start('Intro', 'Figure 1: First', 'End'));
		const tr = state.tr;
		// Insert caption below the first caption: the paragraph comes with number 1, then is renumbered 2.
		tr.insert(at(tr.doc, 'Figure 1: First') + tr.doc.child(1).nodeSize, paragraph('Figure 1: New'));
		renumber(tr, at(tr.doc, 'Figure 1: New'), 7, '2');
		const next = state.apply(tr);
		expect(visible(next.doc)).toEqual(['Intro', 'Figure 1: First', 'Figure 2: New', 'End']);
		const inserted = collectRevisionRanges(next.doc).filter((range) => range.kind === 'insert');
		expect(inserted).toHaveLength(1);
		expect(collectRevisionRanges(next.doc).filter((range) => range.kind === 'delete')).toHaveLength(
			0,
		);
	});

	it('folds it when a later caption is renumbered between the two steps', () => {
		const state = editor(start('Intro', 'Figure 1: A', 'Figure 2: B', 'End'));
		const tr = state.tr;
		// A caption between A and B: inserted as number 1, the later caption B moves 2 -> 3, then it takes 2.
		tr.insert(at(tr.doc, 'Figure 2: B'), paragraph('Figure 1: New'));
		renumber(tr, at(tr.doc, 'Figure 2: B'), 7, '3');
		renumber(tr, at(tr.doc, 'Figure 1: New'), 7, '2');
		const next = state.apply(tr);
		expect(visible(next.doc)).toEqual([
			'Intro',
			'Figure 1: A',
			'Figure 2: New',
			'Figure 3: B',
			'End',
		]);
		// The new paragraph is one insertion; B's old number is one deletion and its new number one insertion.
		const ranges = collectRevisionRanges(next.doc);
		expect(ranges.filter((range) => range.kind === 'delete')).toHaveLength(1);
		expect(ranges.filter((range) => range.kind === 'insert')).toHaveLength(2);
	});

	it('keeps the batch as it was when the edit does not sit inside an insertion', () => {
		const state = editor(start('Intro', 'Figure 1: A', 'End'));
		const tr = state.tr;
		renumber(tr, at(tr.doc, 'Figure 1: A'), 7, '2');
		tr.insert(at(tr.doc, 'End'), paragraph('Tail'));
		const next = state.apply(tr);
		expect(visible(next.doc)).toEqual(['Intro', 'Figure 2: A', 'Tail', 'End']);
		const ranges = collectRevisionRanges(next.doc);
		expect(ranges.filter((range) => range.kind === 'delete')).toHaveLength(1);
	});
});
