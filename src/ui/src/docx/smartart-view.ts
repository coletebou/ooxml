// What a SmartArt node view shows (`smartart-node-view.ts` makes the frame): `<office-ui-smartart>`
// with the cached drawing (theme colours resolved), or the core's approximate layout of the nodes
// for a diagram without one, and the honest notes beside it. Part of the SmartArt UI, so it loads
// with the SmartArt engine (`smartart-kit.ts`).
import { DEFAULT_GENERATED_DIAGRAM_SCHEME } from 'ooxml-core/diagram/ui';
import type { DocxDiagram, ThemeCatalog } from 'ooxml-core/docx';
import { previewDocxDiagram, themeDrawing } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	translate,
	translateTemplate,
	type EditorLocale,
	type LocalizationKey,
} from './localization';
import { diagramLabel, smartArtPlaceholder } from './smartart-node-view';

const EMU_PER_PX = 9525;

/** What the shared renderer reports (`office-smartart-render`), as far as this view reads it. */
interface RenderReport {
	approximatedGeometries?: string[];
	approximatedFills?: string[];
	flattened3d?: number;
	approximated3d?: number;
}

type SmartArtElement = HTMLElement & {
	drawing: unknown;
	schemeColors: Record<string, string>;
	schemeFonts: { major?: string; minor?: string };
	pictureResolver?: (partName: string) => string | undefined;
};

let smartArtElement: Promise<void> | undefined;

/**
 * Registers `<office-ui-smartart>` once, loading its renderer on first use; a no-op without a DOM
 * (server rendering). Elements made before it resolves upgrade then.
 */
export function registerSmartArt(): Promise<void> {
	if (typeof customElements === 'undefined') return Promise.resolve();
	smartArtElement ??= import('../smartart/smartart').then(
		({ defineSmartArt }) => defineSmartArt(),
		(error: unknown) => {
			smartArtElement = undefined;
			throw error;
		},
	);
	return smartArtElement;
}

/** Honest, human-readable notes shown beside the diagram (never a fidelity claim). */
export function diagramNotes(
	diagram: DocxDiagram,
	report: RenderReport | undefined,
	themed?: { unappliedTransforms: string[]; alphaDropped: boolean },
	approximate?: string,
	locale: EditorLocale = 'en',
): string[] {
	const notes = [diagram.notice];
	for (const issue of diagram.issues) notes.push(`${issue.code}: ${issue.message}`);
	if (report?.approximatedGeometries?.length)
		notes.push(`Shapes drawn as rectangles: ${report.approximatedGeometries.join(', ')}.`);
	if (report?.approximatedFills?.length)
		notes.push(`Fills approximated: ${report.approximatedFills.join(', ')}.`);
	// Counted notes, one key per count form (as `dyn.line` / `dyn.lines`), in every locale.
	const counted = (n: number, key: 'flat3d' | 'approximate3d') =>
		translateTemplate(locale, `smartart.note.${key}.${n === 1 ? 'one' : 'other'}`, { n });
	if (report?.flattened3d) notes.push(counted(report.flattened3d, 'flat3d'));
	if (report?.approximated3d) notes.push(counted(report.approximated3d, 'approximate3d'));
	if (themed?.alphaDropped) notes.push('Transparent colours are drawn opaque.');
	if (themed?.unappliedTransforms.length)
		notes.push(`Colour transforms not applied: ${themed.unappliedTransforms.join(', ')}.`);
	notes.push(
		approximate ?? 'Shown read-only from the saved drawing; not recomputed and not Word-identical.',
	);
	return notes.filter(Boolean);
}

/** The node view's frame and the parts of it this module fills. */
export interface SmartArtViewParts {
	dom: HTMLElement;
	/** The "i" button; the drawing goes before it. */
	info: HTMLElement;
	/** The notes the button shows. */
	panel: HTMLElement;
	node: ProseMirrorNode;
	diagram: DocxDiagram;
	theme: ThemeCatalog | undefined;
	locale: EditorLocale;
	pictureResolver: ((partName: string) => string | undefined) | undefined;
	/** Subscribes to pictures arriving later (a metafile played back), to redraw. */
	picturesChanged?: ((listener: () => void) => () => void) | undefined;
}

/**
 * Draws the diagram into the node view's frame: the cached drawing scaled from the diagram frame to
 * the run's size, else the approximate layout, else a labelled box listing the node text.
 * Returns what to call when the node view is destroyed: it stops listening for pictures that
 * arrive later.
 */
export function renderSmartArtView(parts: SmartArtViewParts): (() => void) | undefined {
	const { dom, info, panel, node, diagram, theme, locale, pictureResolver, picturesChanged } =
		parts;
	void registerSmartArt().catch(() => undefined);
	let themed: ReturnType<typeof themeDrawing> | undefined;
	const writeNotes = (report?: RenderReport) => {
		const list = document.createElement('ul');
		for (const note of [
			...diagramNotes(diagram, report, themed, approximate, locale),
			...(preview?.issues.map((issue) => `${issue.code}: ${issue.message}`) ?? []),
		]) {
			const item = document.createElement('li');
			item.textContent = translate(locale, note as LocalizationKey);
			list.append(item);
		}
		panel.replaceChildren(list);
		dom.title = diagram.notice;
	};

	const cached =
		(diagram.rendering === 'cached-drawing' || diagram.rendering === 'generated-drawing') &&
		(diagram.drawing?.shapes.length ?? 0) > 0
			? diagram.drawing
			: undefined;
	const preview = cached ? undefined : previewDocxDiagram(diagram, theme);
	const drawing = cached ?? preview?.drawing;
	const approximate = cached
		? undefined
		: translate(locale, 'Drawn with an approximate layout computed here; not Word-identical.');
	if (!drawing) {
		dom.classList.add('dve-smartart-box');
		dom.insertBefore(smartArtPlaceholder(diagram), info);
		writeNotes();
		return undefined;
	}
	dom.dataset.rendering = cached ? diagram.rendering : (preview?.mode ?? 'placeholder');
	themed = themeDrawing(drawing, theme);
	const element = document.createElement('office-ui-smartart') as SmartArtElement;
	element.className = 'dve-smartart-drawing';
	element.setAttribute('label', diagramLabel(node, diagram));
	const frameWidth = diagram.extentEmu.width / EMU_PER_PX;
	const frameHeight = diagram.extentEmu.height / EMU_PER_PX;
	element.addEventListener('office-smartart-render', (event) => {
		// The renderer fits the shapes' bounding box; scale the whole frame to the run size instead.
		const svg = element.shadowRoot?.querySelector('svg');
		if (svg && frameWidth > 0 && frameHeight > 0) {
			svg.setAttribute('viewBox', `0 0 ${frameWidth} ${frameHeight}`);
			svg.setAttribute('preserveAspectRatio', 'xMidYMid meet');
			svg.style.height = '100%';
		}
		writeNotes((event as CustomEvent<RenderReport>).detail);
	});
	writeNotes();
	element.schemeColors =
		diagram.rendering === 'generated-drawing'
			? { ...DEFAULT_GENERATED_DIAGRAM_SCHEME, ...themed.schemeColors }
			: themed.schemeColors;
	element.schemeFonts = {
		...(theme?.fonts.major.latin ? { major: theme.fonts.major.latin } : {}),
		...(theme?.fonts.minor.latin ? { minor: theme.fonts.minor.latin } : {}),
	};
	let unsubscribe: (() => void) | undefined;
	if (pictureResolver) {
		let missing = false;
		const resolve = () => (partName: string) => {
			const url = pictureResolver(partName);
			if (!url) missing = true;
			return url;
		};
		element.pictureResolver = resolve();
		// A new resolver function makes the element draw its pictures again, when one was missing.
		unsubscribe = picturesChanged?.(() => {
			if (!missing) return;
			missing = false;
			element.pictureResolver = resolve();
		});
	}
	element.drawing = themed.drawing;
	dom.insertBefore(element, info);
	return unsubscribe;
}
