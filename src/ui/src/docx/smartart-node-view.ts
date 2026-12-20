// The node view of an image node that carries a SmartArt `diagram`. The frame (size, accessible
// name, the notes button) is made at once; the drawing comes from the SmartArt UI
// (`smartart-view.ts`), which loads with the SmartArt engine the first time a document shows a
// diagram and draws synchronously from then on.
import type { DocxDiagram, ThemeCatalog } from 'ooxml-core/docx';
import { placementClass } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { NodeView } from 'prosemirror-view';
import type { EditorLocale } from './localization';
import { loadedSmartArtKit, loadSmartArtKit, type SmartArtKit } from './smartart-loader';

/**
 * Registers `<office-ui-smartart>` once, loading the SmartArt UI and the element's renderer on
 * first use; a no-op without a DOM (server rendering). Elements made before it resolves upgrade.
 */
export const registerSmartArt = (): Promise<void> =>
	typeof customElements === 'undefined'
		? Promise.resolve()
		: loadSmartArtKit().then((kit) => kit.registerSmartArt());

/** The accessible name: alt text, then title, then the object name, then a generic label. */
export function diagramLabel(node: ProseMirrorNode, diagram: DocxDiagram): string {
	return (
		String(node.attrs.altText || '') ||
		String(node.attrs.title || '') ||
		diagram.name ||
		'SmartArt diagram'
	);
}

function box(node: ProseMirrorNode, diagram: DocxDiagram): HTMLElement {
	const dom = document.createElement('span');
	dom.className = ['dve-smartart', placementClass(node.attrs.placement)].filter(Boolean).join(' ');
	dom.dataset.docxSmartart = '1';
	dom.dataset.placement = diagram.placement;
	dom.dataset.rendering = diagram.rendering;
	dom.tabIndex = 0;
	dom.setAttribute('role', 'group');
	dom.setAttribute('aria-roledescription', 'SmartArt diagram');
	dom.setAttribute('aria-label', diagramLabel(node, diagram));
	dom.style.width = `${node.attrs.widthPx}px`;
	dom.style.height = `${node.attrs.heightPx}px`;
	return dom;
}

/** A labelled box listing the node text, for a diagram with no drawing to show. */
export function smartArtPlaceholder(diagram: DocxDiagram): HTMLElement {
	const body = document.createElement('span');
	body.className = 'dve-smartart-placeholder';
	const heading = document.createElement('span');
	heading.className = 'dve-smartart-heading';
	heading.textContent = 'SmartArt diagram (no drawing to show)';
	body.append(heading);
	const list = document.createElement('ul');
	for (const entry of diagram.nodes) {
		if (!entry.text) continue;
		const item = document.createElement('li');
		item.textContent = entry.text;
		list.append(item);
	}
	body.append(list);
	return body;
}

let infoCounter = 0;

/**
 * Node view for an image node that carries a SmartArt `diagram`: mounts `<office-ui-smartart>`
 * with the cached drawing (theme colours resolved), scaled from the diagram frame to the run's
 * size. A diagram without a cached drawing (inserted or edited here, or saved without one) is
 * drawn with the core's approximate layout instead. The node stays an atom: SmartArt Design and
 * the text pane edit it, and a changed node is rebuilt.
 */
export function smartArtNodeView(
	node: ProseMirrorNode,
	diagram: DocxDiagram,
	theme: ThemeCatalog | undefined,
	locale: EditorLocale = 'en',
	pictureResolver?: (partName: string) => string | undefined,
	/** Subscribes to pictures arriving later (a metafile played back), to redraw. */
	picturesChanged?: (listener: () => void) => () => void,
): NodeView {
	const dom = box(node, diagram);
	const info = document.createElement('button');
	info.type = 'button';
	info.className = 'dve-smartart-info';
	info.textContent = 'i';
	info.setAttribute('aria-label', 'About this SmartArt rendering');
	info.setAttribute('aria-expanded', 'false');
	const panel = document.createElement('span');
	panel.className = 'dve-smartart-notes';
	panel.id = `dve-smartart-notes-${++infoCounter}`;
	panel.setAttribute('role', 'status');
	panel.hidden = true;
	info.setAttribute('aria-controls', panel.id);
	info.addEventListener('click', (event) => {
		event.preventDefault();
		panel.hidden = !panel.hidden;
		info.setAttribute('aria-expanded', String(!panel.hidden));
	});
	dom.append(info, panel);
	const parts = {
		dom,
		info,
		panel,
		node,
		diagram,
		theme,
		locale,
		pictureResolver,
		picturesChanged,
	};
	let unsubscribe: (() => void) | undefined;
	let destroyed = false;
	const draw = (kit: SmartArtKit) => {
		// The node view may be gone before the SmartArt UI arrives.
		if (destroyed) return;
		unsubscribe = kit.renderSmartArtView(parts);
	};
	const kit = loadedSmartArtKit();
	if (kit) draw(kit);
	else
		loadSmartArtKit().then(draw, () => {
			// Offline before the SmartArt UI arrived: the node text, as for a diagram with no drawing.
			dom.classList.add('dve-smartart-box');
			dom.insertBefore(smartArtPlaceholder(diagram), info);
		});
	return {
		dom,
		selectNode: () => dom.classList.add('dve-smartart-selected'),
		deselectNode: () => dom.classList.remove('dve-smartart-selected'),
		stopEvent: (event) => event.target === info,
		ignoreMutation: () => true,
		// Nothing about a diagram is edited in place; a changed node is rebuilt.
		update: () => false,
		destroy: () => {
			destroyed = true;
			unsubscribe?.();
		},
	};
}
