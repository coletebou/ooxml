/**
 * Typing in a SmartArt node of a diagram whose drawing Office cached (`dsp:drawing`): the shapes
 * laid out for the node take the new text and keep Office's layout, as Word does for its own
 * text edits, instead of the whole drawing being dropped and laid out again by an engine.
 *
 * A shape belongs to a node through its presentation point (`dsp:sp/@modelId` is a `pres` point
 * whose `presAssocID` is the node). The text is replaced only when that is unambiguous: every
 * shape of the node shows exactly its old text, and no other shape shows that text (a layout
 * that lists a node's text in its parent's shape, as bulleted layouts do). Otherwise the caller
 * drops the drawing as for any other edit.
 *
 * @module diagram/edit/drawing-text
 */

import type { DrawingParagraph } from '../../drawingml/text-model';
import type { DrawingTextBody } from '../../drawingml/types';
import { buildXml, parseXml, type XmlElement } from '../../xml/index';
import { parseDiagramDataModel } from '../data-model';
import type { DiagramDrawing, DiagramDrawingShape, DiagramPoint } from '../types';

const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/** One node whose text changed: its text before and after the edit. */
export interface DiagramTextChange {
	nodeId: string;
	before: string;
	after: string;
}

/** Presentation point id -> the content node it was laid out for. */
export function diagramPresentationNodes(points: readonly DiagramPoint[]): Map<string, string> {
	const nodes = new Map<string, string>();
	for (const point of points)
		if (point.type === 'pres' && point.presAssocId) nodes.set(point.modelId, point.presAssocId);
	return nodes;
}

/**
 * Text compared with white space collapsed: a data point's text reads its runs only, while the
 * drawing Office laid out from it can break the same text with `a:br` (a newline here).
 */
const spaced = (text: string) => text.replace(/\s+/gu, ' ').trim();

interface TextShape {
	modelId: string;
	/** Paragraph texts joined by a newline; undefined for a shape without a text body. */
	text: string | undefined;
}

/**
 * Which shape takes which change, or undefined when a change cannot be placed unambiguously.
 * Shapes without a text body never take text.
 */
function placeChanges(
	shapes: readonly TextShape[],
	presentation: ReadonlyMap<string, string>,
	changes: readonly DiagramTextChange[],
): Map<number, DiagramTextChange> | undefined {
	const placed = new Map<number, DiagramTextChange>();
	for (const change of changes) {
		const own: number[] = [];
		shapes.forEach((shape, index) => {
			if (shape.text !== undefined && presentation.get(shape.modelId) === change.nodeId)
				own.push(index);
		});
		const before = spaced(change.before);
		if (!own.length || own.some((index) => spaced(shapes[index]!.text!) !== before))
			return undefined;
		if (before) {
			const elsewhere = shapes.some(
				(shape, index) =>
					!own.includes(index) &&
					(spaced(shape.text ?? '') === before ||
						(shape.text ?? '').split('\n').some((line) => spaced(line) === before)),
			);
			if (elsewhere) return undefined;
		}
		for (const index of own) {
			if (placed.has(index)) return undefined;
			placed.set(index, change);
		}
	}
	return placed;
}

const lines = (text: string) => text.split('\n');

/** The neutral text body with `text`, in the first paragraph's and first run's formatting. */
function retextBody(shape: DiagramDrawingShape, text: string): Partial<DiagramDrawingShape> {
	const next: Partial<DiagramDrawingShape> = {};
	if (shape.body) {
		const template = shape.body.paragraphs[0];
		const run = template?.items.find((item) => item.kind === 'run');
		const runProperties = run?.kind === 'run' ? run.properties : undefined;
		const paragraphs: DrawingParagraph[] = lines(text).map((line) => {
			// An empty paragraph keeps the run formatting on its end mark, as Word writes it.
			const endProperties = template?.endProperties ?? (line ? undefined : runProperties);
			return {
				...(template?.properties ? { properties: template.properties } : {}),
				items: line
					? [{ kind: 'run', text: line, ...(runProperties ? { properties: runProperties } : {}) }]
					: [],
				...(endProperties ? { endProperties } : {}),
			};
		});
		next.body = { ...shape.body, paragraphs };
	}
	if (shape.text) {
		const template = shape.text.paragraphs[0];
		const run = template?.runs[0];
		const summary: DrawingTextBody = {
			...shape.text,
			paragraphs: lines(text).map((line) => ({
				...template,
				runs: line ? [{ ...run, text: line }] : [],
			})),
			text,
		};
		next.text = summary;
	}
	return next;
}

const parsedPoints = { xml: '', points: [] as DiagramPoint[] };
function pointsOf(dataXml: string): DiagramPoint[] {
	if (parsedPoints.xml !== dataXml) {
		parsedPoints.points = parseDiagramDataModel(dataXml).points;
		parsedPoints.xml = dataXml;
	}
	return parsedPoints.points;
}

/**
 * The cached drawing with `changes` applied to the shapes laid out for those nodes, or undefined
 * when one of them cannot be placed (the caller then drops the drawing). `dataXml` is the data
 * part the drawing was laid out from (its presentation points).
 */
export function retextDiagramDrawing(
	drawing: DiagramDrawing,
	dataXml: string,
	changes: readonly DiagramTextChange[],
): DiagramDrawing | undefined {
	let presentation: Map<string, string>;
	try {
		presentation = diagramPresentationNodes(pointsOf(dataXml));
	} catch {
		return undefined;
	}
	const placed = placeChanges(
		drawing.shapes.map((shape) => ({
			modelId: shape.modelId,
			text: shape.body || shape.text ? (shape.text?.text ?? '') : undefined,
		})),
		presentation,
		changes,
	);
	if (!placed) return undefined;
	return {
		...drawing,
		shapes: drawing.shapes.map((shape, index) => {
			const change = placed.get(index);
			return change ? { ...shape, ...retextBody(shape, change.after) } : shape;
		}),
	};
}

const childrenNamed = (parent: XmlElement, ns: string, name: string): XmlElement[] =>
	Array.from(parent.childNodes).filter(
		(node): node is XmlElement =>
			node.nodeType === 1 &&
			(node as XmlElement).namespaceURI === ns &&
			(node as XmlElement).localName === name,
	);

/** A paragraph's text: its runs and fields, a line break as a newline. */
function paragraphText(paragraph: XmlElement): string {
	let text = '';
	for (const item of Array.from(paragraph.childNodes)) {
		const element = item as XmlElement;
		if (item.nodeType !== 1 || element.namespaceURI !== A) continue;
		if (element.localName === 'br') text += '\n';
		else if (element.localName === 'r' || element.localName === 'fld')
			text += childrenNamed(element, A, 't')
				.map((t) => t.textContent ?? '')
				.join('');
	}
	return text;
}

/** Rewrites the paragraphs of `body` to `text`, keeping the first paragraph's formatting. */
function writeBodyText(body: XmlElement, text: string): void {
	const doc = body.ownerDocument;
	const paragraphs = childrenNamed(body, A, 'p');
	const template = paragraphs[0];
	const pPr = template ? childrenNamed(template, A, 'pPr')[0] : undefined;
	const firstRun = template ? childrenNamed(template, A, 'r')[0] : undefined;
	const rPr = firstRun ? childrenNamed(firstRun, A, 'rPr')[0] : undefined;
	const endRPr = template ? childrenNamed(template, A, 'endParaRPr')[0] : undefined;
	for (const paragraph of paragraphs) body.removeChild(paragraph);
	for (const line of lines(text)) {
		const p = doc.createElementNS(A, 'a:p');
		if (pPr) p.appendChild(pPr.cloneNode(true));
		if (line) {
			const r = doc.createElementNS(A, 'a:r');
			if (rPr) r.appendChild(rPr.cloneNode(true));
			const t = doc.createElementNS(A, 'a:t');
			t.textContent = line;
			r.appendChild(t);
			p.appendChild(r);
		}
		// An empty paragraph keeps the run formatting on its end mark, as Word writes it.
		const end = endRPr ?? (line ? undefined : rPr);
		if (end) {
			const copy = end.cloneNode(true) as XmlElement;
			if (copy.localName !== 'endParaRPr') {
				const renamed = doc.createElementNS(A, 'a:endParaRPr');
				for (const attribute of Array.from(copy.attributes))
					renamed.setAttribute(attribute.name, attribute.value);
				p.appendChild(renamed);
			} else p.appendChild(copy);
		}
		body.appendChild(p);
	}
}

/**
 * The cached drawing part `drawingXml` with `changes` written into the text bodies of the shapes
 * laid out for those nodes, or undefined when one of them cannot be placed. `dataXml` is the data
 * part the drawing was laid out from.
 */
export function retextDiagramDrawingXml(
	drawingXml: string,
	dataXml: string,
	changes: readonly DiagramTextChange[],
): string | undefined {
	let presentation: Map<string, string>;
	let doc: ReturnType<typeof parseXml>;
	try {
		presentation = diagramPresentationNodes(parseDiagramDataModel(dataXml).points);
		doc = parseXml(drawingXml, { label: 'diagram drawing' });
	} catch {
		return undefined;
	}
	const shapes = Array.from(doc.getElementsByTagNameNS(DSP, 'sp')) as XmlElement[];
	const bodies = shapes.map((shape) => childrenNamed(shape, DSP, 'txBody')[0]);
	const placed = placeChanges(
		shapes.map((shape, index) => {
			const body = bodies[index];
			return {
				modelId: shape.getAttribute('modelId') ?? '',
				text: body ? childrenNamed(body, A, 'p').map(paragraphText).join('\n') : undefined,
			};
		}),
		presentation,
		changes,
	);
	if (!placed) return undefined;
	for (const [index, change] of placed) writeBodyText(bodies[index]!, change.after);
	return buildXml(doc);
}
