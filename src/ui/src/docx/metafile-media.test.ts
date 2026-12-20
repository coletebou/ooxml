// @vitest-environment jsdom
// EMF and WMF pictures in the editor: the picture cache plays a metafile back once per its bytes,
// draws the PNG the converter answers, and views redraw when it lands. The converter is mocked.
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
	createDocument,
	loadDocx,
	signedTwips,
	twips,
	type DocumentModel,
	type InlineImage,
} from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { ImageMediaCache, imageNodeView } from './image-media';
import type { EditorCore } from './editor-core';
import { DocxEditorElement, registerDocxEditor } from './index';
import { MAX_METAFILE_BYTES } from './metafile-picture';
import { runToInlineNodes } from './run-adapter';
import { registerSmartArt, smartArtNodeView } from './smartart-node-view';
import { parseDiagram } from './smartart-selection';

const PNG = 'data:image/png;base64,iVBORw0KGgo=';
// The editor's own converter (made with no arguments) is this mock.
const convert = vi.hoisted(() => vi.fn());
vi.mock('./metafile-picture', async (original) => {
	const actual = await original<typeof import('./metafile-picture')>();
	return {
		...actual,
		createMetafileConverter: () => convert,
	};
});

registerDocxEditor();

/** EMR_HEADER's record type and the " EMF" signature at byte 40, enough for a part to look like EMF. */
function emfBytes(): Uint8Array {
	const bytes = new Uint8Array(108);
	bytes.set([1, 0, 0, 0, 108, 0, 0, 0]);
	bytes.set([0x20, 0x45, 0x4d, 0x46], 40);
	return bytes;
}

const flush = () => new Promise((resolve) => setTimeout(resolve, 0));

const emfImage = (partName = 'word/media/image5.emf'): InlineImage => ({
	relId: 'rId5',
	partName,
	contentType: 'image/x-emf',
	widthPx: 120,
	heightPx: 80,
	altText: 'Flowchart',
});

const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;

function mount(model: DocumentModel, media: Map<string, Uint8Array>) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.setLoadedDocument({ model, media, save: async () => new Uint8Array() });
	document.body.append(editor);
	return editor;
}

function editorWithPicture(partName: string, contentType: string, bytes: Uint8Array) {
	const model = createDocument();
	model.blocks[0] = {
		type: 'paragraph',
		id: 'p1',
		runs: [{ text: '', image: { ...emfImage(partName), contentType } }],
	};
	return mount(model, new Map([[partName, bytes]]));
}

afterEach(() => {
	document.body.replaceChildren();
	convert.mockReset();
	vi.useRealTimers();
});

describe('the picture cache', () => {
	it('converts each part once, again only when its bytes change, and redraws when it lands', async () => {
		let current = emfBytes();
		const converter = vi.fn(async () => PNG);
		const resolved = vi.fn();
		const cache = new ImageMediaCache(() => current, resolved, converter);
		const changed = vi.fn();
		cache.onChange(changed);
		expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBeUndefined();
		expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBeUndefined();
		await flush();
		expect(converter).toHaveBeenCalledTimes(1);
		expect(changed).toHaveBeenCalledTimes(1);
		expect(resolved).toHaveBeenCalledTimes(1);
		expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBe(PNG);
		current = emfBytes();
		expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBeUndefined();
		await flush();
		expect(converter).toHaveBeenCalledTimes(2);
		expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBe(PNG);
	});

	it('leaves a metafile that does not play back missing, without asking again', async () => {
		const bytes = emfBytes();
		for (const fn of [
			vi.fn(async () => null),
			vi.fn(async () => {
				throw new Error('bad record');
			}),
			vi.fn(() => {
				throw new Error('sync');
			}),
			// Never a result that is not an image data URL.
			vi.fn(async () => 'javascript:alert(1)'),
		]) {
			const resolved = vi.fn();
			const cache = new ImageMediaCache(() => bytes, resolved, fn as never);
			expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBeUndefined();
			await flush();
			expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBeUndefined();
			expect(fn).toHaveBeenCalledTimes(1);
			expect(resolved).not.toHaveBeenCalled();
		}
	});

	it('does not play back a metafile over the size limit', () => {
		const converter = vi.fn(async () => PNG);
		const big = new Uint8Array(MAX_METAFILE_BYTES + 1);
		const cache = new ImageMediaCache(() => big, undefined, converter);
		expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBeUndefined();
		expect(converter).not.toHaveBeenCalled();
	});

	it('plays back a scanned page saved as a 32 MiB metafile', async () => {
		// A page scanned into a metafile is far larger than a drawn one; the worker plays it back in
		// well under its deadline, which bounds a crafted one.
		const converter = vi.fn(async () => PNG);
		const scan = new Uint8Array(32 * 1024 * 1024);
		const cache = new ImageMediaCache(() => scan, undefined, converter);
		expect(cache.urlFor('word/media/image3.emf', 'image/x-emf')).toBeUndefined();
		await flush();
		expect(converter).toHaveBeenCalledTimes(1);
		expect(cache.urlFor('word/media/image3.emf', 'image/x-emf')).toBe(PNG);
	});

	it('aborts its conversions on release and drops one that lands later', async () => {
		let finish: (url: string) => void = () => undefined;
		let signal: AbortSignal | undefined;
		const converter = vi.fn(
			(_bytes: Uint8Array, given?: AbortSignal) =>
				new Promise<string>((resolve) => {
					signal = given;
					finish = resolve;
				}),
		);
		const resolved = vi.fn();
		const bytes = emfBytes();
		const cache = new ImageMediaCache(() => bytes, resolved, converter);
		cache.urlFor('word/media/image5.emf', 'image/x-emf');
		expect(signal?.aborted).toBe(false);
		cache.release();
		expect(signal?.aborted).toBe(true);
		finish(PNG);
		await flush();
		expect(resolved).not.toHaveBeenCalled();
		expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBeUndefined();
		expect(converter).toHaveBeenCalledTimes(2);
		expect(signal?.aborted).toBe(false);
	});

	it('keeps played-back metafiles when the picture URLs are refreshed', async () => {
		const converter = vi.fn(async () => PNG);
		const bytes = emfBytes();
		const cache = new ImageMediaCache(() => bytes, undefined, converter);
		cache.urlFor('word/media/image5.emf', 'image/x-emf');
		await flush();
		cache.refresh();
		expect(cache.urlFor('word/media/image5.emf', 'image/x-emf')).toBe(PNG);
		expect(converter).toHaveBeenCalledTimes(1);
	});

	it('does not run a listener that subscribes while the listeners run', () => {
		const cache = new ImageMediaCache(() => undefined);
		const late = vi.fn();
		const unsubscribe = cache.onChange(() => {
			cache.onChange(late);
			unsubscribe();
		});
		cache.refresh();
		expect(late).not.toHaveBeenCalled();
		cache.refresh();
		expect(late).toHaveBeenCalledTimes(1);
	});

	it('keeps PNG pictures on their object URL', () => {
		URL.createObjectURL = vi.fn(() => 'blob:png');
		const converter = vi.fn(async () => PNG);
		const cache = new ImageMediaCache(
			() => new Uint8Array([137, 80, 78, 71]),
			undefined,
			converter,
		);
		expect(cache.urlFor('word/media/image1.png', 'image/png')).toBe('blob:png');
		expect(converter).not.toHaveBeenCalled();
	});
});

function headerModel(parts: string[]): DocumentModel {
	const model = createDocument();
	model.sections = [
		{
			endsAtBlockId: 'p1',
			type: 'nextPage',
			pageWidthTwips: twips(12240),
			pageHeightTwips: twips(15840),
			orientation: 'portrait',
			marginTopTwips: signedTwips(1440),
			marginRightTwips: twips(1440),
			marginBottomTwips: signedTwips(1440),
			marginLeftTwips: twips(1440),
			columns: { count: 1, equalWidth: true },
			headers: {
				default: {
					partName: 'word/header1.xml',
					blocks: [
						{
							type: 'paragraph',
							id: 'h1',
							runs: parts.map((part) => ({
								text: '',
								image: {
									...emfImage(part),
									contentType: part.endsWith('.png') ? 'image/png' : 'image/x-emf',
								},
							})),
						},
					],
				},
			},
		},
	];
	return model;
}

describe('EMF and WMF pictures in the editor', () => {
	beforeEach(() => {
		URL.createObjectURL = vi.fn(() => 'blob:raw');
		URL.revokeObjectURL = vi.fn();
	});

	it('draws an inline EMF picture from its played-back PNG', async () => {
		convert.mockResolvedValue(PNG);
		const editor = editorWithPicture('word/media/image5.emf', 'image/x-emf', emfBytes());
		const image = () => editor.shadowRoot!.querySelector<HTMLImageElement>('img[data-docx-image]')!;
		// Never the raw metafile bytes as an image: a browser draws nothing for them.
		expect(image().getAttribute('src')).not.toBe('blob:raw');
		await flush();
		await flush();
		expect(image().getAttribute('src')).toBe(PNG);
		expect(image().classList.contains('dve-image-missing')).toBe(false);
		expect(convert).toHaveBeenCalledTimes(1);
		// Refreshing the picture URLs does not play the picture back again.
		coreOf(editor).imageMedia.refresh();
		await flush();
		expect(image().getAttribute('src')).toBe(PNG);
		expect(convert).toHaveBeenCalledTimes(1);
	});

	it('draws a WMF picture the same way', async () => {
		convert.mockResolvedValue(PNG);
		const editor = editorWithPicture(
			'word/media/image7.wmf',
			'image/x-wmf',
			new Uint8Array([0xd7, 0xcd, 0xc6, 0x9a, 0, 0]),
		);
		await flush();
		await flush();
		expect(editor.shadowRoot!.querySelector('img[data-docx-image]')!.getAttribute('src')).toBe(PNG);
	});

	it('draws a header EMF picture in the header preview when it lands', async () => {
		convert.mockResolvedValue(PNG);
		const editor = mount(
			headerModel(['word/media/logo.emf']),
			new Map([['word/media/logo.emf', emfBytes()]]),
		);
		const image = () =>
			editor.shadowRoot!.querySelector<HTMLImageElement>('.dve-header img[data-docx-image]');
		expect(image()).not.toBeNull();
		expect(image()!.getAttribute('src')).not.toBe(PNG);
		await flush();
		await flush();
		expect(image()!.getAttribute('src')).toBe(PNG);
	});

	it('waits for a header picture still missing without subscribing again and again', async () => {
		// A subscription loop runs on the page's thread without end: fail it instead.
		const subscribe = ImageMediaCache.prototype.onChange;
		const subscriptions = vi
			.spyOn(ImageMediaCache.prototype, 'onChange')
			.mockImplementation(function (this: ImageMediaCache, listener: () => void) {
				if (subscriptions.mock.calls.length > 500) throw new Error('subscribed without end');
				return subscribe.call(this, listener);
			});
		const guard = () => expect(subscriptions.mock.calls.length).toBeLessThan(500);
		let finishSecond: (url: string) => void = () => undefined;
		convert.mockImplementation(async (bytes: Uint8Array) => {
			guard();
			return bytes.byteLength === 108
				? PNG
				: new Promise<string>((resolve) => (finishSecond = resolve));
		});
		const editor = mount(
			headerModel(['word/media/one.emf', 'word/media/two.emf', 'word/media/gone.png']),
			new Map([
				['word/media/one.emf', emfBytes()],
				['word/media/two.emf', new Uint8Array(200).fill(1)],
			]),
		);
		await flush();
		await flush();
		// One picture landed, one is converting, one part is missing for good: each change
		// re-decorates the preview once.
		const before = subscriptions.mock.calls.length;
		coreOf(editor).imageMedia.refresh();
		guard();
		finishSecond(PNG);
		await flush();
		guard();
		expect(subscriptions.mock.calls.length - before).toBeLessThan(10);
		const sources = [
			...editor.shadowRoot!.querySelectorAll<HTMLImageElement>('.dve-header img[data-docx-image]'),
		].map((image) => image.getAttribute('src'));
		expect(sources.filter((src) => src === PNG)).toHaveLength(2);
		subscriptions.mockRestore();
	});

	it('repaints a drawing group when its metafile picture lands, and stops on destroy', async () => {
		const group: InlineImage = {
			relId: '',
			partName: '',
			contentType: 'application/octet-stream',
			widthPx: 100,
			heightPx: 100,
			// A drawing group is a composite shape whose children draw as one SVG.
			shape: {
				preset: 'rect',
				groupExtent: { xPx: 0, yPx: 0, widthPx: 100, heightPx: 100 },
				groupChildren: [
					{
						xPx: 0,
						yPx: 0,
						widthPx: 100,
						heightPx: 100,
						picture: { relId: 'rId1', partName: 'word/media/icon.emf', contentType: 'image/x-emf' },
					},
				],
			},
		};
		const converter = vi.fn(async () => PNG);
		const bytes = emfBytes();
		const cache = new ImageMediaCache(
			(part) => (part === 'word/media/icon.emf' ? bytes : undefined),
			undefined,
			converter,
		);
		const node = runToInlineNodes({ text: '', image: group })[0]!;
		const view = imageNodeView(cache)(node, { editable: true } as unknown as EditorView, () => 0);
		const dom = view.dom as HTMLElement;
		const href = () => {
			const image = dom.querySelector('svg image');
			return image?.getAttribute('href') ?? image?.getAttribute('xlink:href') ?? undefined;
		};
		expect(href()).not.toBe(PNG);
		await flush();
		expect(href()).toBe(PNG);
		const painted = dom.querySelector('svg');
		view.destroy?.();
		cache.refresh();
		expect(dom.querySelector('svg')).toBe(painted);
	});

	it('gives a SmartArt diagram a new picture resolver when pictures land, and stops on destroy', async () => {
		const { model } = await loadDocx(
			new Uint8Array(readFileSync(join(process.cwd(), 'src/docx/__fixtures__/smartart.docx'))),
		);
		const run = model.blocks
			.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
			.find((each) => each.image?.diagram)!;
		const node = runToInlineNodes(run)[0]!;
		const diagram = parseDiagram(node.attrs.diagram)!;
		const listeners = new Set<() => void>();
		const view = smartArtNodeView(
			node,
			diagram,
			model.theme,
			undefined,
			() => undefined,
			(listener) => {
				listeners.add(listener);
				return () => listeners.delete(listener);
			},
		);
		// The SmartArt UI loads on first use: the diagram is drawn once it has arrived.
		await registerSmartArt();
		const element = (view.dom as HTMLElement).querySelector('office-ui-smartart') as unknown as {
			pictureResolver?: unknown;
		};
		const before = element.pictureResolver as (part: string) => string | undefined;
		expect(before).toBeTypeOf('function');
		// Nothing was missing: no redraw.
		for (const listener of listeners) listener();
		expect(element.pictureResolver).toBe(before);
		expect(before('word/media/late.emf')).toBeUndefined();
		for (const listener of listeners) listener();
		expect(element.pictureResolver).not.toBe(before);
		view.destroy?.();
		expect(listeners.size).toBe(0);
	});
});
