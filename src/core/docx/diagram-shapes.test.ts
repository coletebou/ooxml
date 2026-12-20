import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../pdf/index';
import type { DrawingRichTextBody } from '../drawingml/text-model';
import { diagramsIn, loadDocx, loadDocxDiagramPreview } from './index';
import { diagramTextBoxContent } from './diagram-text';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';
import type { DocumentModel } from './model';
import { exportDocxPdf } from './pdf-export';
import { expectParagraph } from './test-support/access';
// The editing UI registers the approximate SmartArt layout for Print Layout and the PDF export.
import './ui/smartart-approximate';

// Provenance and the build script: scripts/docx/build-smartart-fixture.mjs (PROVENANCE.md).
const fixture = () =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__/smartart.docx')));

interface PaintedObject {
	chart?: { svg?: string; label: string };
	groupTextBoxes?: { textBox: { blocks: { type: string; runs?: { text: string }[] }[] } }[];
}

/** Every drawing object Print Layout lays out, in page order. */
function laidOutObjects(model: DocumentModel): PaintedObject[] {
	const found: PaintedObject[] = [];
	const walk = (value: unknown, depth: number): void => {
		if (!value || typeof value !== 'object' || depth > 14) return;
		const object = value as PaintedObject;
		if (object.chart && typeof object.chart.label === 'string') found.push(object);
		for (const entry of Object.values(value)) walk(entry, depth + 1);
	};
	walk(layoutDocumentModel(model, createFakeMeasurer()), 0);
	return found;
}

const labelText = (object: PaintedObject) =>
	(object.groupTextBoxes ?? []).flatMap((box) =>
		box.textBox.blocks.flatMap((block) => (block.runs ?? []).map((run) => run.text).join('')),
	);

describe('SmartArt in Print Layout and the PDF export', () => {
	it('draws the saved drawing as shapes with its labels laid out as text', async () => {
		const { model } = await loadDocx(fixture());
		const objects = laidOutObjects(model).filter((object) => object.chart?.label !== 'Shape');
		// The inline diagram and the floating one, both drawn (not a missing-picture box).
		expect(objects).toHaveLength(2);
		for (const object of objects) expect(object.chart?.svg).toMatch(/^<svg/u);
		expect(objects.map((object) => object.chart?.label)).toEqual([
			'Organisation chart with assistants',
			'Second organisation chart',
		]);
		// In drawing order: the reports, then the assistant.
		expect(labelText(objects[0]!)).toEqual([
			'Manager',
			'Report 1',
			'Report 2',
			'Report 3',
			'Asst 1',
		]);
	});

	it('writes the diagrams into the PDF as vector shapes with real text', async () => {
		const { model, media } = await loadDocx(fixture());
		const exported = await exportDocxPdf(model, media ? { media } : {});
		expect(exported.report.omitted).toEqual([]);
		const pdf = await openPdf(exported.bytes);
		const text = [0, 1].map(async (index) =>
			(await pdf.page(index)).spans
				.map((span) => span.text)
				.join(' ')
				.replace(/\s+/gu, ' '),
		);
		const [first, second] = await Promise.all(text);
		expect(first).toContain('Manager');
		expect(first).toContain('Report 3');
		expect(second).toContain('Asst 3');
	});

	it('draws a diagram without a saved drawing from the approximate layout of its nodes', async () => {
		const zip = await JSZip.loadAsync(fixture());
		zip.remove('word/diagrams/drawing1.xml');
		const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
		zip.file(
			'word/_rels/document.xml.rels',
			rels.replace(/<Relationship [^>]*drawing1\.xml"[^>]*\/>/u, ''),
		);
		const { model, media } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(diagramsIn(model.blocks)[0]!.rendering).toBe('placeholder');
		await loadDocxDiagramPreview();
		const [first] = laidOutObjects(model).filter((object) => object.chart?.label !== 'Shape');
		expect(first?.chart?.svg).toMatch(/^<svg/u);
		expect(labelText(first!)).toContain('Manager');
		const exported = await exportDocxPdf(model, media ? { media } : {});
		const page = await (await openPdf(exported.bytes)).page(0);
		expect(page.spans.map((span) => span.text).join(' ')).toMatch(/Report\s+2/u);
	});
});

describe('diagramTextBoxContent', () => {
	it('sets every paragraph property and resolves the run formatting', () => {
		const body: DrawingRichTextBody = {
			bodyProperties: {
				anchor: 'ctr',
				insetLeftEmu: 12700,
				autofit: { kind: 'normal', fontScale: 0.5 },
			},
			paragraphs: [
				{
					properties: { align: 'ctr', lineSpacing: { unit: 'percent', value: 0.9 } },
					items: [
						{
							kind: 'run',
							text: 'Plan',
							properties: {
								sizePt: 40,
								bold: true,
								latin: { typeface: '+mn-lt' },
								fill: { kind: 'solid', color: { kind: 'srgb', value: 'FF0000', transforms: [] } },
							},
						},
					],
				},
				{
					properties: {
						bullet: { kind: 'char', char: '•' },
						marginLeftEmu: 228600,
						indentEmu: -228600,
					},
					items: [{ kind: 'run', text: 'Step', properties: { sizePt: 20 } }],
				},
			],
		};
		const content = diagramTextBoxContent(body, 'd-', {
			colors: {},
			fonts: { major: { latin: 'Aptos Display' }, minor: { latin: 'Aptos' } },
		} as never)!;
		expect(content).toMatchObject({ anchor: 'ctr', insetLeftEmu: 12700 });
		const [plan, step] = content.blocks.map((block) => expectParagraph(block));
		expect(plan).toMatchObject({
			id: 'd-p0',
			align: 'center',
			spacingBeforeTwips: 0,
			spacingAfterTwips: 0,
			lineSpacingRule: 'auto',
			lineSpacingTwips: 216,
		});
		// The autofit font scale applies to the cached sizes.
		expect(plan!.runs[0]).toMatchObject({
			text: 'Plan',
			fontSize: 20,
			bold: true,
			fontFamily: 'Aptos',
			color: '#FF0000',
		});
		expect(step).toMatchObject({ align: 'left', indentLeftTwips: 360, hangingTwips: 360 });
		expect(step!.runs.map((run) => run.text)).toEqual(['•\t', 'Step']);
	});

	it('gives no content for a body without text', () => {
		expect(diagramTextBoxContent({ paragraphs: [{ items: [] }] }, 'd-', undefined)).toBeUndefined();
	});
});
