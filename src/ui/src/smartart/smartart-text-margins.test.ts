// @vitest-environment jsdom
// SmartArt text keeps its paragraphs' margins. A callout
// whose paragraphs are set 40 px in (`marL="381000"`), clear of an icon beside it, used to be drawn
// from the text box's inset edge, under the icon.
import { parseDiagramDrawing } from 'ooxml-core/diagram';
import { describe, expect, it } from 'vitest';
import { renderDiagramDrawing } from './smartart-svg';

const PX = 9525;

// A 500 x 100 px shape whose text box starts 10 px in and is 480 px wide, with 30 px insets: the
// text area is 420 px wide and starts 40 px from the shape's left edge.
const drawing = (font: string, paragraphs: string) =>
	`<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>` +
	`<dsp:sp modelId="{1}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${500 * PX}" cy="${100 * PX}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></dsp:spPr>` +
	`<dsp:txBody><a:bodyPr wrap="square" lIns="${30 * PX}" tIns="45720" rIns="${30 * PX}" bIns="45720" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>${paragraphs.replaceAll('FONT', font)}</dsp:txBody>` +
	`<dsp:txXfrm><a:off x="${10 * PX}" y="0"/><a:ext cx="${480 * PX}" cy="${100 * PX}"/></dsp:txXfrm></dsp:sp></dsp:spTree></dsp:drawing>`;

const run = (text: string) =>
	`<a:r><a:rPr lang="en-US" sz="1200" b="0"><a:latin typeface="FONT"/></a:rPr><a:t>${text}</a:t></a:r>`;
const paragraph = (content: string, pPr: string) => `<a:p>${pPr}${content}</a:p>`;

// 65 characters: about 480 px in Arial 12, so it wraps in the text area.
const SENTENCE = 'The quick brown fox jumps over the lazy dog and keeps on running.';
const callout = (font: string, pPr = '<a:pPr marL="381000" indent="0" algn="l"/>') =>
	drawing(font, paragraph(run(SENTENCE), pPr));

function lines(xml: string): SVGTSpanElement[] {
	const { svg } = renderDiagramDrawing(document, parseDiagramDrawing(xml));
	return [...svg.querySelectorAll('text > tspan')] as SVGTSpanElement[];
}
const x = (line: SVGTSpanElement | undefined) => Number(line?.getAttribute('x'));

describe('SmartArt paragraph margins', () => {
	it("starts each line at the paragraph's left margin, inside the text box inset", () => {
		const drawn = lines(callout('Arial'));
		expect(drawn.length).toBeGreaterThan(1);
		for (const line of drawn) expect(x(line)).toBeCloseTo(40 + 40, 3);
	});

	it('puts a first-line indent on the first line only, and a right-aligned line at the right margin', () => {
		const indented = lines(callout('Arial', '<a:pPr marL="190500" indent="95250" algn="l"/>'));
		expect(x(indented[0])).toBeCloseTo(40 + 20 + 10, 3);
		expect(x(indented[1])).toBeCloseTo(40 + 20, 3);
		const right = lines(callout('Arial', '<a:pPr marR="190500" algn="r"/>'));
		expect(x(right[0])).toBeCloseTo(10 + 480 - 30 - 20, 3);
	});

	it('starts a bulleted hanging paragraph at its margin on every line (the bullet is not painted)', () => {
		const drawn = lines(
			callout(
				'Arial',
				'<a:pPr marL="171450" lvl="0" indent="-171450" algn="l"><a:buChar char="&#8226;"/></a:pPr>',
			),
		);
		expect(drawn.length).toBeGreaterThan(1);
		for (const line of drawn) expect(x(line)).toBeCloseTo(40 + 18, 3);
	});
});
