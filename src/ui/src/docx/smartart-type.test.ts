// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { history } from 'prosemirror-history';
import { EditorState, NodeSelection, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { loadDocx } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core';
import { DocxEditorElement, registerDocxEditor } from './index';
import { modelToDoc } from './model-adapter';
import { selectedDiagram } from './smartart-selection';
import { SmartArtSlot } from './smartart-slot';

registerDocxEditor();

const fixture = () =>
	new Uint8Array(
		readFileSync(
			path.join(import.meta.dirname, '../../../core/docx/__fixtures__/smartart-word.docx'),
		),
	);

async function editor() {
	const loaded = await loadDocx(fixture());
	const doc = modelToDoc(loaded.model);
	let pos = -1;
	doc.descendants((node, at) => {
		if (pos < 0 && node.type.name === 'image' && node.attrs.diagram) pos = at;
	});
	const host = document.createElement('div');
	document.body.append(host);
	let slot: SmartArtSlot | undefined;
	const view = new EditorView(host, {
		state: EditorState.create({
			doc,
			selection: NodeSelection.create(doc, pos),
			plugins: [history()],
		}),
		// As the editor wires it (`editor-render.ts`).
		handleTextInput: (_view, _from, _to, text) => slot!.typeInto(text),
	});
	slot = new SmartArtSlot({
		view: () => view,
		contentWidth: () => 600,
		reportError: (error) => {
			throw error;
		},
		refresh: () => {},
	});
	document.body.append(slot.pane);
	return { view, slot, pos, host };
}

const type = (view: EditorView, text: string) =>
	view.someProp('handleTextInput', (handle) =>
		handle(view, view.state.selection.from, view.state.selection.to, text, () =>
			view.state.tr.insertText(text),
		),
	);

describe('typing while a SmartArt is selected', () => {
	it('types into its first node and opens the text pane there, keeping the diagram', async () => {
		const { view, slot, host } = await editor();
		expect(type(view, 'x')).toBe(true);
		await slot.load();
		await Promise.resolve();
		const diagram = selectedDiagram(view.state)!.diagram;
		expect(diagram.nodes.map((node) => node.text)).toEqual([
			'Alphax',
			'Beta',
			'Gamma',
			'Delta',
			'Epsilon',
		]);
		expect(slot.textPaneOpen).toBe(true);
		const input = slot.pane.shadowRoot!.activeElement as HTMLInputElement;
		expect(input.value).toBe('Alphax');
		expect(input.selectionStart).toBe(6);
		slot.pane.remove();
		host.remove();
	});

	it('leaves typing alone when no SmartArt is selected', async () => {
		const { view, slot, host } = await editor();
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)));
		expect(slot.typeInto('x')).toBe(false);
		slot.pane.remove();
		host.remove();
	});

	it('is wired into the editor, so a key typed on a selected SmartArt does not replace it', async () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		await editor.load(fixture());
		const view = (editor as unknown as { view: EditorView }).view;
		const core = (editor as unknown as { core: EditorCore }).core;
		let pos = -1;
		view.state.doc.descendants((node, at) => {
			if (pos < 0 && node.type.name === 'image' && node.attrs.diagram) pos = at;
		});
		view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
		expect(type(view, 'x')).toBe(true);
		await core.inserts.smartArt.load();
		await Promise.resolve();
		expect(selectedDiagram(view.state)!.diagram.nodes[0]!.text).toBe('Alphax');
		editor.remove();
	});
});
