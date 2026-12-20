// @vitest-environment jsdom
// SmartArt in a shared (Yjs) session. Insert > SmartArt used to publish the layout, colors and quick
// style definitions through the shared picture channel, which refuses anything but a picture
// ("Unsupported shared picture part."), so no diagram was inserted.
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { diagramsIn, loadDocx } from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { DocxEditorElement } from './index';
import './index';
import type { EditorCore } from './editor-core';

const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];
afterEach(() => {
	vi.unstubAllGlobals();
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	return editor;
}
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;

function pair() {
	const hub = createMemoryHub({});
	const join = (name: string) => {
		const session = createCollabSession({
			roomId: 'word',
			provider: transportProvider({ transport: hub.createTransport('word') }),
			user: { name },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	};
	return [join('Ada'), join('Bob')] as const;
}

/**
 * jsdom's `Uint8Array` is not Node's, so the editor's `new TextEncoder().encode(...)` would fail the
 * shared media `instanceof Uint8Array` check here, which no browser does. Encode in the test's realm
 * so the staged diagram parts reach the same validation they reach in a browser.
 */
function encodeInThisRealm() {
	vi.stubGlobal(
		'TextEncoder',
		class {
			encode(text: string) {
				return Uint8Array.from(Buffer.from(text, 'utf8'));
			}
		},
	);
}

/** Two peers in one room, `bytes` loaded in both when given. */
async function room(bytes?: Uint8Array) {
	encodeInThisRealm();
	const peers = pair();
	const a = mount();
	const b = mount();
	if (bytes) {
		await a.load(bytes);
		await b.load(bytes);
	}
	a.startYjsCollaboration(peers[0], { documentId: 'source', initializeIfEmpty: true });
	b.startYjsCollaboration(peers[1], { documentId: 'source' });
	const errors: string[] = [];
	for (const editor of [a, b])
		editor.addEventListener('document-error', (event) =>
			errors.push((event as CustomEvent<Error>).detail.message),
		);
	return { a, b, errors };
}

/** Opens the SmartArt dialog from the ribbon action and confirms `layout` (the first when omitted). */
async function chooseSmartArt(
	editor: DocxEditorElement,
	action: 'insertSmartArt' | 'changeLayout',
	layout?: string,
) {
	const smartArt = coreOf(editor).inserts.smartArt;
	// The SmartArt UI loads on the first SmartArt command (smartart-slot.ts); the picker needs it.
	await smartArt.load();
	if (action === 'insertSmartArt') smartArt.handle({ type: 'insertSmartArt' });
	else smartArt.handle({ type: 'smartArt', key: 'changeLayout' });
	const picker = smartArt.dialog.element.querySelector(
		'office-ui-smartart-picker',
	) as HTMLElement & {
		value: { layout: string; items: string[] };
	};
	if (layout) picker.value = { layout, items: [] };
	const ok = [...smartArt.dialog.element.querySelectorAll('button')].find(
		(button) => button.textContent?.trim() === 'OK',
	)!;
	ok.click();
}

const smartArtNodes = (view: EditorView) => {
	const found: { pos: number; diagram: string }[] = [];
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'image' && node.attrs.diagram)
			found.push({ pos, diagram: node.attrs.diagram as string });
	});
	return found;
};

describe('SmartArt in a shared Word session', () => {
	it('inserts a SmartArt, shows it to the other editor and saves it with its four parts', async () => {
		const { a, b, errors } = await room();
		await chooseSmartArt(a, 'insertSmartArt', 'basicBlockList');
		await vi.waitFor(() =>
			expect(smartArtNodes(viewOf(a)).length + errors.length).toBeGreaterThan(0),
		);
		expect(errors).toEqual([]);
		expect(smartArtNodes(viewOf(a))).toHaveLength(1);
		// The other editor shows the same diagram.
		await vi.waitFor(() => expect(smartArtNodes(viewOf(b))).toHaveLength(1));
		expect(viewOf(b).state.doc.eq(viewOf(a).state.doc)).toBe(true);
		// Nothing but pictures goes through the shared picture channel.
		const media = wordYjsPluginKey.getState(viewOf(a).state)!.media;
		expect([...media.all().keys()]).toEqual([]);

		// Either editor saves a package Word can open: data, layout, colors and quick style.
		for (const editor of [a, b]) {
			const zip = await JSZip.loadAsync(await editor.saveBytes());
			const names = Object.keys(zip.files).filter((name) => name.startsWith('word/diagrams/'));
			for (const kind of ['data', 'layout', 'colors', 'quickStyle'])
				expect(names.filter((name) => name.startsWith(`word/diagrams/${kind}`))).toHaveLength(1);
			const types = await zip.file('[Content_Types].xml')!.async('string');
			expect(types).toContain('diagramData+xml');
			expect(types).toContain('diagramLayout+xml');
			expect(types).toContain('diagramColors+xml');
			expect(types).toContain('diagramStyle+xml');
			const layout = await zip.file(names.find((name) => /layout/.test(name))!)!.async('string');
			expect(layout).toContain('<dgm:layoutDef');
			const reloaded = diagramsIn(
				(await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model.blocks,
			);
			expect(reloaded).toHaveLength(1);
			expect(reloaded[0]!.nodes).toHaveLength(3);
		}
	});

	it('changes the layout of a loaded SmartArt and saves the new layout from either editor', async () => {
		const bytes = new Uint8Array(
			await readFile(resolve('../core/docx/__fixtures__/smartart-word.docx')),
		);
		const original = diagramsIn((await loadDocx(bytes)).model.blocks)[0]!;
		const { a, b, errors } = await room(bytes);
		const [first] = smartArtNodes(viewOf(a));
		viewOf(a).dispatch(
			viewOf(a).state.tr.setSelection(NodeSelection.create(viewOf(a).state.doc, first!.pos)),
		);
		await chooseSmartArt(a, 'changeLayout', 'basicCycle');
		const layoutOf = (editor: DocxEditorElement) =>
			JSON.parse(smartArtNodes(viewOf(editor))[0]!.diagram).layout.uniqueId as string;
		await vi.waitFor(() =>
			expect(layoutOf(a) !== original.layout?.uniqueId || errors.length > 0).toBe(true),
		);
		expect(errors).toEqual([]);
		await vi.waitFor(() => expect(layoutOf(b)).not.toBe(original.layout?.uniqueId));
		const layoutId = layoutOf(b);
		for (const editor of [a, b]) {
			const zip = await JSZip.loadAsync(await editor.saveBytes());
			const layout = await zip.file(original.parts.layout!.partName)!.async('string');
			expect(layout).toContain(`uniqueId="${layoutId}"`);
			const reloaded = diagramsIn(
				(await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model.blocks,
			)[0]!;
			expect(reloaded.layout?.uniqueId).toBe(layoutId);
		}
	});
});
