// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// SmartArt editing in a Word document: applies the shared node commands (`diagram/edit`,
// `applyDiagramNodeEdit`, which Excel uses too) to a `DocxDiagram`, and creates a new diagram from
// an Insert SmartArt preset. An edit returns a new diagram (the editor keeps the old one for undo)
// with the nodes in tree order and its cached drawing dropped: Word lays an edited diagram out
// again from its data and layout parts and ignores a stale drawing (docs/shared/agnostic-core-plan.md),
// so the save removes it. A text edit keeps a cached drawing whose shapes for the node it can
// retext (`withNodeText`), as Word keeps its layout while text is typed.
import {
	applyDiagramNodeEdit,
	createDiagramNodes,
	diagramFormatChangeId,
	formatDiagramSource,
	retextDiagramDrawing,
	type DiagramFormatChange,
	type DiagramEditOptions,
	type DiagramLayoutType,
	type DiagramNodeEdit,
	type DiagramLayoutSource,
} from '../diagram/index';
import { diagramNotice, type DocxDiagram, type DocxDiagramNode } from './diagram';
import { treeOrderDiagramNodes } from './diagram-nodes';

/** One SmartArt Design or text pane command (the shared `DiagramNodeEdit`). */
export type DocxDiagramEdit = DiagramNodeEdit;

/** One undoable global formatting change; node markup and direct overrides are preserved. */
export function formatDocxDiagram(diagram: DocxDiagram, change: DiagramFormatChange): DocxDiagram {
	const current = change.kind === 'colors' ? diagram.colorsId : diagram.quickStyleId;
	if (current === diagramFormatChangeId(change)) return diagram;
	const next = formatDiagramSource(diagram.layoutSource, change);
	return {
		...withDiagramNodes(diagram, diagram.nodes),
		layoutSource: next.source,
		...(next.colorsId ? { colorsId: next.colorsId } : {}),
		...(next.quickStyleId ? { quickStyleId: next.quickStyleId } : {}),
	};
}

export interface DocxDiagramEditResult {
	diagram: DocxDiagram;
	/** The node the command created, or the node it acted on (for selection). */
	nodeId?: string;
	/** False when the command did not apply (unknown node, first sibling demoted, ...). */
	changed: boolean;
}

/** The diagram as edited: new nodes, no cached drawing. */
export function withDiagramNodes(diagram: DocxDiagram, nodes: DocxDiagramNode[]): DocxDiagram {
	const { drawing: _drawing, ...rest } = diagram;
	const parts = { ...diagram.parts };
	const drawingRelId = parts.drawing?.ownerPart ? undefined : parts.drawing?.relId;
	delete parts.drawing;
	const hostRelationships = { ...diagram.hostRelationships };
	if (drawingRelId) delete hostRelationships[drawingRelId];
	return {
		...rest,
		parts,
		hostRelationships,
		nodes: treeOrderDiagramNodes(nodes),
		rendering: 'placeholder',
		notice: diagramNotice('placeholder'),
		issues: diagram.issues.filter((issue) => !issue.code.startsWith('DIAGRAM_DRAWING')),
	};
}

/**
 * Applies one command. Returns the diagram unchanged (`changed: false`) when the command does not
 * apply; otherwise a new diagram with the edited nodes and the cached drawing dropped.
 */
export function editDocxDiagram(
	diagram: DocxDiagram,
	edit: DocxDiagramEdit,
	options?: DiagramEditOptions,
): DocxDiagramEditResult {
	const result = applyDiagramNodeEdit(diagram.nodes, edit, options);
	const nodeId = result.nodeId ? { nodeId: result.nodeId } : {};
	if (!result.changed) return { diagram, changed: false, ...nodeId };
	const retexted = edit.kind === 'text' ? withNodeText(diagram, result.nodes, edit) : undefined;
	return { diagram: retexted ?? withDiagramNodes(diagram, result.nodes), changed: true, ...nodeId };
}

/**
 * Typing in a node of a diagram drawn from Office's cached drawing keeps that drawing, with the
 * node's shapes retexted, as Word does; the save writes the same text into the drawing part
 * (`diagram-save.ts`). Undefined when the shapes of the node cannot be told apart.
 */
function withNodeText(
	diagram: DocxDiagram,
	nodes: DocxDiagramNode[],
	edit: { nodeId: string; text: string },
): DocxDiagram | undefined {
	const dataXml = diagram.layoutSource?.dataXml;
	const before = diagram.nodes.find((node) => node.id === edit.nodeId)?.text;
	if (
		diagram.rendering !== 'cached-drawing' ||
		!diagram.drawing ||
		!dataXml ||
		before === undefined
	)
		return undefined;
	const drawing = retextDiagramDrawing(diagram.drawing, dataXml, [
		{ nodeId: edit.nodeId, before, after: edit.text },
	]);
	return drawing ? { ...diagram, nodes: treeOrderDiagramNodes(nodes), drawing } : undefined;
}

/**
 * The diagram laid out with another layout (SmartArt Design > Change Layout). The caller supplies
 * the new definition as pending media under the diagram's layout part name; the save writes it,
 * names it on the data part and drops the presentation points laid out for the old layout.
 */
export function changeDocxDiagramLayout(
	diagram: DocxDiagram,
	layoutId: string,
	family?: DiagramLayoutType,
	layoutXml?: string,
): DocxDiagram {
	if (diagram.layout?.uniqueId === layoutId) return diagram;
	const { layoutXml: _oldLayout, ...layoutSource } = diagram.layoutSource ?? {};
	return {
		...withDiagramNodes(diagram, diagram.nodes),
		layout: { uniqueId: layoutId, ...(family ? { family } : {}) },
		layoutSource: { ...layoutSource, ...(layoutXml ? { layoutXml } : {}) },
	};
}

/** What Insert SmartArt needs to create a diagram. */
export interface DocxDiagramCreation {
	layoutSource?: DiagramLayoutSource;
	/** `uniqueId` of the layout definition supplied as the layout part. */
	layoutId: string;
	/** Category of the layout (`list`, `process`...), for the approximate drawing. */
	family?: DiagramLayoutType;
	colorsId: string;
	quickStyleId: string;
	/** The node texts the diagram starts with (top level, in order). */
	items: readonly string[];
	widthPx: number;
	heightPx: number;
	/**
	 * Unique suffix of the new part names (`word/diagrams/data<suffix>.xml`...). The caller
	 * supplies the layout, colour and quick-style parts under these names as pending media.
	 */
	partSuffix: string;
	/** `wp:docPr/@name`; `Diagram` by default. */
	name?: string;
	createModelId?: () => string;
}

const EMU_PER_PX = 9525;

/** The four part names a new diagram is saved under. */
export function insertedDiagramPartNames(
	suffix: string,
): Record<'data' | 'layout' | 'quickStyle' | 'colors', string> {
	return {
		data: `word/diagrams/data${suffix}.xml`,
		layout: `word/diagrams/layout${suffix}.xml`,
		quickStyle: `word/diagrams/quickStyle${suffix}.xml`,
		colors: `word/diagrams/colors${suffix}.xml`,
	};
}

/** A new SmartArt graphic, not yet in any package, with `items` as its top-level nodes. */
export function createDocxDiagram(creation: DocxDiagramCreation): DocxDiagram {
	const names = insertedDiagramPartNames(creation.partSuffix);
	const options = creation.createModelId ? { createModelId: creation.createModelId } : undefined;
	const part = (partName: string) => ({ relId: '', partName });
	return {
		placement: 'inline',
		...(creation.layoutSource ? { layoutSource: creation.layoutSource } : {}),
		extentEmu: {
			width: Math.round(creation.widthPx * EMU_PER_PX),
			height: Math.round(creation.heightPx * EMU_PER_PX),
		},
		name: creation.name ?? 'Diagram',
		relationshipIds: {},
		parts: {
			data: part(names.data),
			layout: part(names.layout),
			quickStyle: part(names.quickStyle),
			colors: part(names.colors),
		},
		hostRelationships: {},
		layout: {
			uniqueId: creation.layoutId,
			...(creation.family ? { family: creation.family } : {}),
		},
		colorsId: creation.colorsId,
		quickStyleId: creation.quickStyleId,
		// A hierarchy starts as one top node over the others, as Word's own Insert does.
		nodes: createDiagramNodes(creation.items, creation.family, options),
		rendering: 'placeholder',
		notice: diagramNotice('placeholder'),
		issues: [],
		inserted: true,
	};
}
