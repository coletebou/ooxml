// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// What Print Layout and the PDF export draw for a SmartArt graphic: its drawing (the cached
// `dsp:drawing` or the one this editor generated) as a Word drawing group (`diagram-shapes.ts`).
// A diagram without one is drawn with the approximate layout of its nodes. That engine is part of
// the SmartArt editing UI (`ui/smartart-approximate.ts` registers it), so a program that only lays
// out or exports documents does not carry it and draws such a diagram as its labelled frame.
// Layout is synchronous, so the engine is loaded ahead (`prepareDocxDiagramPreview`, which the PDF
// export waits for); a diagram that reaches layout before that is drawn as its frame while it loads,
// and `onDocxDiagramPreview` tells the editor to lay out again, as the chart painter's listener does.
import type { DiagramDrawing } from '../diagram/types';
import type { DocxDiagram } from './diagram';
import { diagramsIn } from './diagram-document';
import { diagramGroupShape } from './diagram-shapes';
import { documentDrawingBlocks } from './chart-model';
import type { DocumentModel } from './model';
import type { ShapeSpec } from './shape-model';
import { sharedRecord, sharedWeakMap } from './shared-state';
import type { ThemeCatalog } from './theme-model';

type Preview = typeof import('./diagram-preview');

/** Shared by every copy of this module, since each published entry is a bundle of its own. */
const state = sharedRecord('docx.diagramPreview.v1', () => ({
	preview: undefined as Preview | undefined,
	loader: undefined as (() => Promise<Preview>) | undefined,
	loading: undefined as Promise<Preview> | undefined,
	listeners: new Set<() => void>(),
}));

/** Projections already made, per diagram object and theme (layout runs again on every edit). */
const projected = sharedWeakMap<
	DocxDiagram,
	{ theme: ThemeCatalog | undefined; shape: ShapeSpec | undefined }
>('docx.diagramShapes.v1');

/** Registers how the approximate layout engine loads (the SmartArt editing UI does). */
export function registerDocxDiagramPreview(load: () => Promise<Preview>): void {
	state.loader = load;
}

/** Loads the approximate layout engine once, when a program registered it; otherwise nothing. */
export function loadDocxDiagramPreview(): Promise<void> {
	if (!state.loader) return Promise.resolve();
	state.loading ??= state.loader().then((loaded) => {
		state.preview = loaded;
		for (const listener of [...state.listeners]) listener();
		return loaded;
	});
	return state.loading.then(() => undefined);
}

/**
 * Whether the approximate layout engine has loaded. Print Layout keeps the blocks it laid out
 * while it was loading, so it lays them out again once this changes.
 */
export const docxDiagramPreviewLoaded = (): boolean => state.preview !== undefined;

/** Calls `listener` once the approximate layout engine has loaded. */
export function onDocxDiagramPreview(listener: () => void): () => void {
	state.listeners.add(listener);
	return () => state.listeners.delete(listener);
}

/** The drawing the diagram saved (or this editor generated), when it has shapes. */
function savedDrawing(diagram: DocxDiagram): DiagramDrawing | undefined {
	return (diagram.rendering === 'cached-drawing' || diagram.rendering === 'generated-drawing') &&
		diagram.drawing?.shapes.length
		? diagram.drawing
		: undefined;
}

/** Loads the approximate layout engine when `model` has a diagram without a drawing. */
export async function prepareDocxDiagramPreview(model: DocumentModel): Promise<void> {
	if (state.preview) return;
	const diagrams = diagramsIn(documentDrawingBlocks(model));
	if (diagrams.some((diagram) => !savedDrawing(diagram) && diagram.nodes.length))
		await loadDocxDiagramPreview();
}

/**
 * The diagram as a Word drawing group the size of its frame, or undefined when there is nothing to
 * draw yet (no drawing, and the approximate layout has not loaded or has no shapes).
 */
export function docxDiagramShape(
	diagram: DocxDiagram,
	theme: ThemeCatalog | undefined,
): ShapeSpec | undefined {
	const known = projected.get(diagram);
	if (known && known.theme === theme && known.shape) return known.shape;
	let drawing = savedDrawing(diagram);
	if (!drawing && diagram.nodes.length) {
		if (!state.preview) {
			void loadDocxDiagramPreview();
			return undefined;
		}
		try {
			drawing = state.preview.previewDocxDiagram(diagram, theme).drawing;
		} catch {
			drawing = undefined;
		}
	}
	const shape = drawing
		? diagramGroupShape(drawing, diagram.extentEmu, theme, `smartart${diagram.id ?? ''}-`)
		: undefined;
	projected.set(diagram, { theme, shape });
	return shape;
}
