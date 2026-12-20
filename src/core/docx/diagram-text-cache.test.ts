import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	diagramsIn,
	editDocxDiagram,
	loadDocx,
	type DocxDiagram,
	type DocumentModel,
} from './index';

// Word's own Basic Block List, Alpha..Epsilon (PROVENANCE.md).
const fixture = () =>
	new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '__fixtures__', 'smartart-word.docx')),
	);

function withFirstDiagram(model: DocumentModel, next: DocxDiagram): DocumentModel {
	const edited = structuredClone(model);
	for (const block of edited.blocks) {
		if (block.type !== 'paragraph') continue;
		const run = block.runs.find((candidate) => candidate.image?.diagram);
		if (run?.image) {
			run.image.diagram = next;
			return edited;
		}
	}
	throw new Error('no diagram');
}

const shapeTexts = (xml: string) =>
	[...xml.matchAll(/<dsp:sp [\s\S]*?<\/dsp:sp>/gu)].map((shape) =>
		[...shape[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(''),
	);
const frames = (xml: string) =>
	[...xml.matchAll(/<a:off [^>]*\/><a:ext [^>]*\/>/gu)].map((m) => m[0]);

describe('typing in a Word SmartArt keeps its cached drawing', () => {
	it('retexts the shape of the node in the editor, keeping the cached layout', async () => {
		const { model } = await loadDocx(fixture());
		const diagram = diagramsIn(model.blocks)[0]!;
		const beta = diagram.nodes[1]!;
		const { diagram: next, changed } = editDocxDiagram(diagram, {
			kind: 'text',
			nodeId: beta.id,
			text: 'Beta edited',
		});
		expect(changed).toBe(true);
		expect(next.rendering).toBe('cached-drawing');
		expect(next.parts.drawing).toEqual(diagram.parts.drawing);
		expect(next.drawing!.shapes.map((shape) => shape.text?.text ?? '')).toEqual(
			diagram.drawing!.shapes.map((shape) =>
				shape.text?.text === 'Beta' ? 'Beta edited' : (shape.text?.text ?? ''),
			),
		);
		expect(next.drawing!.shapes.map((shape) => shape.frame)).toEqual(
			diagram.drawing!.shapes.map((shape) => shape.frame),
		);
		const body = next.drawing!.shapes.find((shape) => shape.text?.text === 'Beta edited')!.body!;
		expect(body.paragraphs).toHaveLength(1);
		expect(body.paragraphs[0]!.items).toMatchObject([{ kind: 'run', text: 'Beta edited' }]);
	});

	it('saves the new text into the data part and the drawing part, and reloads it as cached', async () => {
		const original = fixture();
		const loaded = await loadDocx(original);
		const diagram = diagramsIn(loaded.model.blocks)[0]!;
		let next = editDocxDiagram(diagram, {
			kind: 'text',
			nodeId: diagram.nodes[1]!.id,
			text: 'Beta & more',
		}).diagram;
		next = editDocxDiagram(next, {
			kind: 'text',
			nodeId: diagram.nodes[3]!.id,
			text: 'Two\nlines',
		}).diagram;
		const saved = await loaded.save(withFirstDiagram(loaded.model, next));
		const zip = await JSZip.loadAsync(saved);
		const before = await JSZip.loadAsync(original);
		const drawing = await zip.file('word/diagrams/drawing1.xml')!.async('string');
		const oldDrawing = await before.file('word/diagrams/drawing1.xml')!.async('string');
		expect(shapeTexts(drawing)).toEqual([
			'Alpha',
			'Beta &amp; more',
			'Gamma',
			'Twolines',
			'Epsilon',
		]);
		expect(drawing).toContain('<a:t>lines</a:t>');
		// Office's layout is kept: every frame as Word saved it, and not a generated cache.
		expect(frames(drawing)).toEqual(frames(oldDrawing));
		const data = await zip.file('word/diagrams/data1.xml')!.async('string');
		expect(data).toContain('<a:t>Beta &amp; more</a:t>');
		expect(data).toContain('dataModelExt');
		expect(data).not.toContain('generatedCache');
		const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
		expect(rels).toContain('diagramDrawing');
		const types = await zip.file('[Content_Types].xml')!.async('string');
		expect(types).toContain('/word/diagrams/drawing1.xml');

		const reloaded = diagramsIn((await loadDocx(saved)).model.blocks)[0]!;
		expect(reloaded.rendering).toBe('cached-drawing');
		expect(reloaded.nodes.map((node) => node.text)).toEqual([
			'Alpha',
			'Beta & more',
			'Gamma',
			'Two\nlines',
			'Epsilon',
		]);
		expect(reloaded.drawing!.shapes.map((shape) => shape.text?.text)).toEqual([
			'Alpha',
			'Beta & more',
			'Gamma',
			'Two\nlines',
			'Epsilon',
		]);
	});

	it('still drops the drawing once a node is added, removed or moved', async () => {
		const { model } = await loadDocx(fixture());
		const diagram = diagramsIn(model.blocks)[0]!;
		const typed = editDocxDiagram(diagram, {
			kind: 'text',
			nodeId: diagram.nodes[0]!.id,
			text: 'A',
		}).diagram;
		const moved = editDocxDiagram(typed, {
			kind: 'move',
			nodeId: diagram.nodes[0]!.id,
			direction: 1,
		}).diagram;
		expect(moved.drawing).toBeUndefined();
		expect(moved.parts.drawing).toBeUndefined();
		expect(moved.rendering).toBe('placeholder');
	});
});
