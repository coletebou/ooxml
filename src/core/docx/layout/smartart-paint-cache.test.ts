import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { diagramsIn, editDocxDiagram, loadDocx, loadDocxDiagramPreview } from '../index';
import type { DocumentModel } from '../model';
import { createFakeMeasurer, createLayoutSession } from './index';

// Word's own Basic Block List (PROVENANCE.md).
const fixture = () =>
	new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '../__fixtures__/smartart-word.docx')),
	);

interface PreviewState {
	preview: unknown;
	loader: (() => Promise<unknown>) | undefined;
	loading: Promise<unknown> | undefined;
}
const state = () =>
	(globalThis as unknown as Record<symbol, PreviewState>)[
		Symbol.for('ooxml-core.docx.diagramPreview.v1')
	]!;

function svgs(value: unknown, found: string[] = [], depth = 0): string[] {
	if (!value || typeof value !== 'object' || depth > 14) return found;
	const chart = (value as { chart?: { svg?: string; label?: unknown } }).chart;
	if (chart && typeof chart.label === 'string') found.push(chart.svg ?? '');
	for (const entry of Object.values(value)) svgs(entry, found, depth + 1);
	return found;
}

describe('SmartArt in Print Layout once its layout engine loads', () => {
	let saved: PreviewState;
	beforeEach(async () => {
		await loadDocxDiagramPreview();
		saved = { ...state() };
		// As in the editor before the first edit of a cached diagram: registered, not loaded.
		Object.assign(state(), {
			preview: undefined,
			loading: undefined,
			loader: () => import('../diagram-preview'),
		});
	});
	afterEach(() => {
		Object.assign(state(), saved);
	});

	it('draws an edited diagram on the next layout of the same session, not its frame', async () => {
		const { model } = await loadDocx(fixture());
		const diagram = diagramsIn(model.blocks)[0]!;
		const edited = editDocxDiagram(diagram, {
			kind: 'add',
			position: 'after',
			nodeId: diagram.nodes[0]!.id,
		}).diagram;
		const paragraph = model.blocks.find(
			(block) => block.type === 'paragraph' && block.runs.some((run) => run.image?.diagram),
		)!;
		if (paragraph.type !== 'paragraph') throw new Error('no diagram paragraph');
		for (const run of paragraph.runs) if (run.image?.diagram) run.image.diagram = edited;
		const next: DocumentModel = { ...model };
		const session = createLayoutSession(createFakeMeasurer(), { incremental: true });
		const first = svgs(session.layoutDocumentModel(next));
		expect(first.filter(Boolean)).toHaveLength(0);
		await loadDocxDiagramPreview();
		const second = svgs(session.layoutDocumentModel(next));
		expect(second.some((svg) => svg.startsWith('<svg'))).toBe(true);
	});
});
