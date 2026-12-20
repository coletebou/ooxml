import { describe, expect, it } from 'vitest';
import { retextDiagramDrawingXml } from './drawing-text';

const data = (pres: [string, string][]) =>
	`<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>` +
	`<dgm:pt modelId="doc" type="doc"><dgm:prSet/></dgm:pt>` +
	`<dgm:pt modelId="n1"><dgm:prSet/><dgm:t><a:p><a:r><a:t>One</a:t></a:r></a:p></dgm:t></dgm:pt>` +
	`<dgm:pt modelId="n2"><dgm:prSet/><dgm:t><a:p><a:r><a:t>Two</a:t></a:r></a:p></dgm:t></dgm:pt>` +
	pres
		.map(
			([id, node]) =>
				`<dgm:pt modelId="${id}" type="pres"><dgm:prSet presAssocID="${node}" presName="node"/></dgm:pt>`,
		)
		.join('') +
	`</dgm:ptLst><dgm:cxnLst/></dgm:dataModel>`;
const sp = (id: string, text: string) =>
	`<dsp:sp modelId="${id}"><dsp:spPr/><dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"/>` +
	`<a:r><a:rPr lang="en-US" sz="3500"/><a:t>${text}</a:t></a:r></a:p></dsp:txBody></dsp:sp>`;
const drawing = (...shapes: string[]) =>
	`<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree>${shapes.join('')}</dsp:spTree></dsp:drawing>`;

describe('retextDiagramDrawingXml', () => {
	it('writes the text into the shape laid out for the node, in its formatting', () => {
		const xml = retextDiagramDrawingXml(
			drawing(sp('p1', 'One'), sp('p2', 'Two')),
			data([
				['p1', 'n1'],
				['p2', 'n2'],
			]),
			[{ nodeId: 'n2', before: 'Two', after: 'Deux' }],
		)!;
		expect(xml).toContain('<a:t>One</a:t>');
		expect(xml).toContain(
			'<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="3500"/><a:t>Deux</a:t></a:r></a:p>',
		);
	});

	it('writes an empty node as an empty paragraph with the run formatting on its end mark', () => {
		const xml = retextDiagramDrawingXml(drawing(sp('p1', 'One')), data([['p1', 'n1']]), [
			{ nodeId: 'n1', before: 'One', after: '' },
		])!;
		expect(xml).toContain('<a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US" sz="3500"/></a:p>');
	});

	it('matches a shape that breaks the node text over lines as the data text does not', () => {
		// The data point's text reads its runs only; the drawing shows the same text with `a:br`.
		const broken =
			`<dsp:sp modelId="p1"><dsp:spPr/><dsp:txBody><a:bodyPr/><a:lstStyle/><a:p>` +
			`<a:r><a:rPr lang="en-US"/><a:t>One </a:t></a:r><a:br><a:rPr lang="en-US"/></a:br>` +
			`<a:r><a:rPr lang="en-US"/><a:t>two</a:t></a:r></a:p></dsp:txBody></dsp:sp>`;
		const xml = retextDiagramDrawingXml(drawing(broken), data([['p1', 'n1']]), [
			{ nodeId: 'n1', before: 'One two', after: 'Three' },
		]);
		expect(xml).toContain('<a:t>Three</a:t>');
		expect(xml).not.toContain('<a:t>two</a:t>');
	});

	it('declines when another shape shows the same text, or the shape shows other text', () => {
		const presentation = data([
			['p1', 'n1'],
			['p2', 'n2'],
		]);
		// A parent shape listing its child's text (bulleted layouts) is not the child's own shape.
		expect(
			retextDiagramDrawingXml(
				drawing(sp('p1', 'One'), sp('p2', 'Two'), sp('p3', 'Two')),
				presentation,
				[{ nodeId: 'n2', before: 'Two', after: 'Deux' }],
			),
		).toBeUndefined();
		expect(
			retextDiagramDrawingXml(drawing(sp('p1', 'One'), sp('p2', 'Other')), presentation, [
				{ nodeId: 'n2', before: 'Two', after: 'Deux' },
			]),
		).toBeUndefined();
		// No shape laid out for the node.
		expect(
			retextDiagramDrawingXml(drawing(sp('p1', 'One')), data([['p1', 'n1']]), [
				{ nodeId: 'n2', before: 'Two', after: 'Deux' },
			]),
		).toBeUndefined();
	});
});
