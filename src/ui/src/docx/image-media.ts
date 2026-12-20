import { imageContentType } from 'ooxml-core/drawingml';
import { normalizeMimeType, pictureUrl } from 'ooxml-core/opc';
import { DOMSerializer, type Node as ProseMirrorNode } from 'prosemirror-model';
import type { Decoration, EditorView, NodeView } from 'prosemirror-view';
import { NodeSelection } from 'prosemirror-state';
import { closeHistory } from 'prosemirror-history';
import { createResizeHandle } from './resize-handle';
import { schema } from './schema';
import { chartNodeSpec } from 'ooxml-core/docx/ui';
import { smartArtNodeView } from './smartart-node-view';
import { parseDiagram } from './smartart-selection';
import { shapeNodeView } from './shape-node-view';
import { inkNodeView } from './ink-view';
import { pictureTransformCss } from './picture-transform';
import { paintPicture } from './picture-paint';
import { placePicture } from './picture-frame';
import type { DocumentModel, ThemeCatalog } from 'ooxml-core/docx';
import type { EditorLocale } from './localization';
import {
	createMetafileConverter,
	isMetafilePicture,
	MAX_METAFILE_BYTES,
	type MetafileConverter,
} from './metafile-picture';

/**
 * The type a picture's URL is created with. The node's `contentType` can come from a collaboration
 * peer, so only an image type is used; anything else falls back to the type of the part name.
 */
function pictureType(partName: string, contentType: string): string {
	const type = normalizeMimeType(contentType);
	return type?.startsWith('image/') ? type : imageContentType(partName);
}

/**
 * Resolves inline picture bytes (kept off the JSON model by docx-core) into URLs: object URLs for
 * raster pictures, opaque-origin `data:` URLs for SVG ones (see `pictureUrl`). URLs are cached per
 * package part and revoked together when the owning editor releases the cache.
 * An EMF or WMF part, which a browser cannot decode, is played back into a PNG data URL
 * (`convertMetafile`, in a worker under a deadline), drawn once the conversion resolves, and kept
 * while the part's bytes are the same array; `release` aborts the conversions under way.
 */
export class ImageMediaCache {
	private readonly urls = new Map<string, string>();
	/** Metafile parts played back (url null: not drawn), per their bytes. */
	private readonly metafiles = new Map<string, { bytes: Uint8Array; url: string | null }>();
	private readonly converting = new Map<string, Uint8Array>();
	/** Aborts the metafile conversions under way on `release`. */
	private conversions = new AbortController();
	/** Fired over a copy: a listener may subscribe again while it runs. */
	private readonly listeners = new Set<() => void>();
	constructor(
		private readonly lookup: (partName: string) => Uint8Array | undefined,
		/** Called when a played-back metafile lands, for views that are not subscribed (Print Layout). */
		private readonly resolved?: () => void,
		private readonly convertMetafile: MetafileConverter = createMetafileConverter(),
	) {}

	urlFor(partName: string, contentType: string): string | undefined {
		const cached = this.urls.get(partName);
		if (cached) return cached;
		const bytes = this.lookup(partName);
		if (bytes && isMetafilePicture(partName, contentType)) return this.metafileUrl(partName, bytes);
		if (!bytes || typeof URL.createObjectURL !== 'function') return undefined;
		const url = pictureUrl(bytes, pictureType(partName, contentType));
		this.urls.set(partName, url);
		return url;
	}

	/**
	 * The PNG of a metafile part, undefined while it converts (the views and Print Layout redraw
	 * when it lands) and when it is not drawn (not a drawable metafile, over the size limit, out of
	 * time). Each part's bytes are converted once.
	 */
	private metafileUrl(partName: string, bytes: Uint8Array): string | undefined {
		const done = this.metafiles.get(partName);
		if (done && done.bytes === bytes) return done.url ?? undefined;
		if (this.converting.get(partName) === bytes) return undefined;
		if (bytes.byteLength > MAX_METAFILE_BYTES) {
			this.metafiles.set(partName, { bytes, url: null });
			return undefined;
		}
		const { signal } = this.conversions;
		this.converting.set(partName, bytes);
		const settle = (url: string | null) => {
			if (signal.aborted || this.converting.get(partName) !== bytes) return;
			this.converting.delete(partName);
			this.metafiles.set(partName, { bytes, url });
			if (!url) return;
			for (const listener of [...this.listeners]) listener();
			this.resolved?.();
		};
		let conversion: Promise<string | null>;
		try {
			conversion = this.convertMetafile(bytes, signal);
		} catch {
			settle(null);
			return undefined;
		}
		void Promise.resolve(conversion).then(
			(url) => settle(typeof url === 'string' && url.startsWith('data:image/') ? url : null),
			() => settle(null),
		);
		return undefined;
	}

	release(): void {
		this.revokeOwn();
		this.metafiles.clear();
		this.converting.clear();
		this.conversions.abort();
		this.conversions = new AbortController();
	}
	/** Refresh mounted images when their bytes arrive after the document reference. */
	refresh(): void {
		// Metafile pictures stay: their bytes did not change.
		this.revokeOwn();
		for (const listener of [...this.listeners]) listener();
	}
	onChange(listener: () => void): () => void {
		this.listeners.add(listener);
		return () => {
			this.listeners.delete(listener);
		};
	}

	private revokeOwn(): void {
		if (typeof URL.revokeObjectURL === 'function')
			for (const url of this.urls.values()) URL.revokeObjectURL(url);
		this.urls.clear();
	}
}

export interface ImageNodeViewOptions {
	/** Opens Format Picture for the picture at `pos` (double-click). */
	editPicture?(pos: number): void;
	/** Opens Edit Data for the selected chart (double-click on a chart). */
	editChart?(): void;
	/** The widest a picture may be resized to, in CSS pixels. */
	maxWidth?(): number;
	/** The document theme, for resolving SmartArt and chart colours. */
	theme?(): ThemeCatalog | undefined;
	/** The document, whose styles a text box's paragraphs are drawn with. */
	model?(): DocumentModel | undefined;
	/** The editor's locale, for the notes beside a SmartArt. */
	locale?(): EditorLocale;
	/** What a verified signature put on the signature line `spec` (JSON), drawn over its picture. */
	signedLine?(spec: string): HTMLElement | undefined;
	/** Opens the Sign dialog for the signature line `spec` (double-click, as in Word). */
	signLine?(spec: string): void;
}

const MIN_SIZE = 16;

/**
 * Sets a picture's or chart's size in the document, keeping every other attribute and the node
 * selected; one undo step. Saving writes the size to the drawing's `wp:extent` (and `a:ext`).
 */
export function resizePicture(view: EditorView, pos: number, widthPx: number, heightPx: number) {
	const node = view.state.doc.nodeAt(pos);
	if (!node || node.type !== schema.nodes.image) return;
	const selected =
		view.state.selection instanceof NodeSelection && view.state.selection.from === pos;
	const tr = view.state.tr.setNodeMarkup(pos, undefined, {
		...node.attrs,
		widthPx: Math.max(MIN_SIZE, Math.round(widthPx)),
		heightPx: Math.max(MIN_SIZE, Math.round(heightPx)),
	});
	if (selected) tr.setSelection(NodeSelection.create(tr.doc, pos));
	view.dispatch(closeHistory(tr));
}

/** The size, limits and commit every inline drawing's resize handle shares. */
function sizeOf(
	node: ProseMirrorNode,
	view: EditorView,
	getPos: () => number | undefined,
	options: ImageNodeViewOptions,
) {
	return {
		editable: () => view.editable,
		size: () => ({ width: Number(node.attrs.widthPx), height: Number(node.attrs.heightPx) }),
		min: MIN_SIZE,
		maxWidth: () => options.maxWidth?.() ?? Number.POSITIVE_INFINITY,
		commit: (width: number, height: number) => {
			const pos = getPos();
			if (pos !== undefined) resizePicture(view, pos, width, height);
		},
	};
}

/**
 * A chart: painted with the document theme inside a frame with Word's corner resize handle (free,
 * Shift keeps the aspect ratio). An edit or resize replaces the node, which repaints it at its
 * size. A right press selects it first, so the context menu offers the chart commands.
 */
function chartNodeView(
	node: ProseMirrorNode,
	view: EditorView,
	getPos: () => number | undefined,
	options: ImageNodeViewOptions,
): NodeView {
	const chart = DOMSerializer.renderSpec(document, chartNodeSpec(node, options.theme?.()))
		.dom as HTMLElement;
	const dom = document.createElement('span');
	dom.className = 'dve-chart-frame';
	dom.append(chart);
	const select = () => {
		const pos = getPos();
		if (pos === undefined) return false;
		view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
		return true;
	};
	chart.addEventListener('dblclick', () => {
		if (view.editable && select()) options.editChart?.();
	});
	chart.addEventListener('contextmenu', () => {
		const { selection } = view.state;
		if (!(selection instanceof NodeSelection && selection.from === getPos())) select();
	});
	const handle = createResizeHandle('dve-picture-handle', {
		...sizeOf(node, view, getPos, options),
		keepRatio: (event) => event.shiftKey,
		zoomOf: () => chart,
		preview: (width, height) => {
			chart.style.width = `${width}px`;
			chart.style.height = `${height}px`;
		},
	});
	dom.append(handle);
	return {
		dom,
		ignoreMutation: () => true,
		selectNode: () => dom.classList.add('dve-chart-selected'),
		deselectNode: () => dom.classList.remove('dve-chart-selected'),
		stopEvent: (event) => event.target === handle,
	};
}

function renderSpec(node: ProseMirrorNode): HTMLElement {
	// The placeholder spec carries child spans (a text box's lines), so render the whole spec.
	return DOMSerializer.renderSpec(document, schema.nodes.image.spec.toDOM!(node))
		.dom as HTMLElement;
}

/**
 * Renders pictures from package media and, for editable real pictures, adds Word's proportional
 * corner resize handle. The new size is applied as one step when the pointer is released.
 */
export function imageNodeView(cache: ImageMediaCache, options: ImageNodeViewOptions = {}) {
	return (
		node: ProseMirrorNode,
		view: EditorView,
		getPos: () => number | undefined,
		decorations: readonly Decoration[] = [],
	): NodeView => {
		if (node.attrs.ink || node.attrs.legacyInk) return inkNodeView(node);
		if (node.attrs.shape)
			return shapeNodeView(
				node,
				view,
				getPos,
				() => options.theme?.(),
				() => options.model?.(),
				cache,
				decorations,
			);
		const diagram = parseDiagram(node.attrs.diagram);
		if (diagram)
			return smartArtNodeView(
				node,
				diagram,
				options.theme?.(),
				options.locale?.(),
				(part) => cache.urlFor(part, imageContentType(part)),
				(listener) => cache.onChange(listener),
			);
		if (node.attrs.chart) return chartNodeView(node, view, getPos, options);
		const content = renderSpec(node);
		// A placeholder (unsupported drawing or text box) shows static child text that ProseMirror must leave alone.
		if (content.tagName !== 'IMG') return { dom: content, ignoreMutation: () => true };
		let painted: SVGSVGElement | undefined;
		const urlFor = (part: string, type: string) => cache.urlFor(part, type);
		const refresh = () => {
			painted = paintPicture(content, node, urlFor, painted, options.theme?.());
		};
		refresh();
		const unsubscribe = cache.onChange(refresh);
		const dom = document.createElement('span');
		placePicture(dom, node);
		if (node.attrs.transform)
			dom.style.setProperty(
				'--dve-picture-transform',
				pictureTransformCss(JSON.parse(node.attrs.transform)),
			);
		dom.append(content);
		if (painted) dom.append(painted);
		const line =
			typeof node.attrs.signatureLine === 'string' ? node.attrs.signatureLine : undefined;
		const signed = line ? options.signedLine?.(line) : undefined;
		if (signed) dom.append(signed);
		dom.addEventListener('click', (event) => {
			if (
				event.target === handle ||
				event.shiftKey ||
				(node.attrs.anchored && (event.ctrlKey || event.metaKey))
			)
				return;
			const pos = getPos();
			const { selection } = view.state;
			if (pos === undefined || (selection instanceof NodeSelection && selection.from === pos))
				return;
			view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
		});
		dom.addEventListener('dblclick', () => {
			if (line && options.signLine) {
				options.signLine(line);
				return;
			}
			const pos = getPos();
			if (pos !== undefined && view.editable && !node.attrs.payload) options.editPicture?.(pos);
		});
		const handle = createResizeHandle('dve-picture-handle', {
			...sizeOf(node, view, getPos, options),
			keepRatio: () => true,
			zoomOf: () => dom,
			preview: (width, height) => {
				content.setAttribute('width', String(width));
				content.setAttribute('height', String(height));
				if (painted) {
					painted.setAttribute('width', String(width));
					painted.setAttribute('height', String(height));
				}
			},
		});
		dom.append(handle);
		return {
			dom,
			destroy: unsubscribe,
			selectNode: () => dom.classList.add('dve-picture-selected'),
			deselectNode: () => dom.classList.remove('dve-picture-selected'),
			stopEvent: (event) => event.target === handle,
			ignoreMutation: () => true,
		};
	};
}
