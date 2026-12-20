// @vitest-environment jsdom
// As in Word, formatting a selection that covers a paragraph's whole text or runs past its end
// also formats the paragraph mark (w:pPr/w:rPr), which the list number is drawn with.
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx, type Paragraph } from 'ooxml-core/docx';
import {
	applyRunFormattingPatch,
	paragraphMarkFormatPlugin,
	paragraphMarkRun,
	trackChangesPlugin,
} from 'ooxml-core/docx/ui';
import { history, undo } from 'prosemirror-history';
import { EditorState, TextSelection, type Command } from 'prosemirror-state';
import { docToModel, modelToDoc } from './model-adapter';
import { toggleFormat } from './toggle-commands';
import { paragraphAt } from './test-support';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const LIST_MARK = `<w:pPr ${W}><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:i/></w:rPr></w:pPr>`;

function setup(paragraphs: Paragraph['runs'][], tracked = false) {
	const model = createDocument();
	model.blocks = paragraphs.map((runs, index) => ({
		type: 'paragraph',
		id: `p${index}`,
		runs,
		sourceParagraphPropertiesXml: LIST_MARK,
	}));
	const doc = modelToDoc(model);
	const state = EditorState.create({
		doc,
		plugins: [
			history(),
			trackChangesPlugin(
				() => 'Ada',
				() => tracked,
			),
			paragraphMarkFormatPlugin(),
		],
	});
	return { model, state };
}
/** Text positions: paragraph `index`'s text starts at `start(index)`. */
function start(state: EditorState, index: number): number {
	let pos = 0;
	for (let i = 0; i < index; i++) pos += state.doc.child(i).nodeSize;
	return pos + 1;
}
function run(state: EditorState, command: Command, from: number, to: number): EditorState {
	let next = state.apply(state.tr.setSelection(TextSelection.create(state.doc, from, to)));
	command(next, (tr) => (next = next.apply(tr)));
	return next;
}
const markOf = (state: EditorState, model: ReturnType<typeof createDocument>, index: number) =>
	paragraphMarkRun(paragraphAt(docToModel(state.doc, model).blocks, index));

describe('formatting a paragraph mark with its text', () => {
	it('bolds the mark of a paragraph whose whole text is bolded, keeping its own formatting', () => {
		const { model, state } = setup([[{ text: 'First item' }]]);
		const bold = run(state, toggleFormat('bold'), 1, 1 + 'First item'.length);
		expect(markOf(bold, model, 0)).toMatchObject({ bold: true, italic: true });
		// Bolding it again removes the bold from the mark too.
		const plain = run(bold, toggleFormat('bold'), 1, 1 + 'First item'.length);
		expect(markOf(plain, model, 0).bold).toBeUndefined();
	});

	it('saves the mark formatting, so Word draws the list number the same way', async () => {
		const { model, state } = setup([[{ text: 'First item' }]]);
		const sized = run(state, applyRunFormattingPatch({ fontSize: 14 }), 1, 1 + 'First item'.length);
		const { model: reopened } = await loadDocx(await saveDocx(docToModel(sized.doc, model)));
		const paragraph = paragraphAt(reopened.blocks, 0);
		expect(paragraphMarkRun(paragraph)).toMatchObject({ fontSize: 14, italic: true });
	});

	it('bolds the mark when the first word was bold already and the runs merge', () => {
		const { model, state } = setup([[{ text: 'Term', bold: true }, { text: ' definition' }]]);
		const bold = run(state, toggleFormat('bold'), 1, 1 + 'Term definition'.length);
		expect(markOf(bold, model, 0).bold).toBe(true);
	});

	it('leaves the mark alone when only part of the text is formatted', () => {
		const { model, state } = setup([[{ text: 'First item' }]]);
		const bold = run(state, toggleFormat('bold'), 1, 6);
		expect(markOf(bold, model, 0).bold).toBeUndefined();
	});

	it('formats each mark the selection runs past, empty paragraphs too, but not the last one it ends inside', () => {
		const { model, state } = setup([[{ text: 'One' }], [], [{ text: 'Three' }]]);
		const sized = run(state, applyRunFormattingPatch({ fontSize: 14 }), 2, start(state, 2) + 2);
		expect([0, 1, 2].map((index) => markOf(sized, model, index).fontSize)).toEqual([
			14,
			14,
			undefined,
		]);
	});

	it('sets only a value the runs now share', () => {
		const { model, state } = setup([
			[
				{ text: 'Big', fontSize: 16 },
				{ text: ' small', fontSize: 9 },
			],
		]);
		const bold = run(state, toggleFormat('bold'), 1, 1 + 'Big small'.length);
		expect(markOf(bold, model, 0)).toMatchObject({ bold: true });
		expect(markOf(bold, model, 0).fontSize).toBeUndefined();
	});

	it('is undone with the text in one step', () => {
		const { model, state } = setup([[{ text: 'First item' }]]);
		const bold = run(state, toggleFormat('bold'), 1, 1 + 'First item'.length);
		let undone = bold;
		undo(bold, (tr) => (undone = bold.apply(tr)));
		expect(markOf(undone, model, 0).bold).toBeUndefined();
		expect(paragraphAt(docToModel(undone.doc, model).blocks, 0).runs[0]!.bold).toBeUndefined();
	});

	it('leaves the mark alone when the formatting is recorded as a tracked change', () => {
		const { model, state } = setup([[{ text: 'First item' }]], true);
		const bold = run(state, toggleFormat('bold'), 1, 1 + 'First item'.length);
		const paragraph = paragraphAt(docToModel(bold.doc, model).blocks, 0);
		expect(paragraph.runs[0]!.bold).toBe(true);
		expect(paragraph.runs[0]!.formatRevision ?? paragraph.runs[0]!.revision).toBeDefined();
		expect(markOf(bold, model, 0).bold).toBeUndefined();
	});
});
