// @vitest-environment jsdom
// SmartArt text is wrapped with its font's real widths. Arial Narrow text used to be measured as
// a guess (half an em a character) and wrapped early.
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

// 65 characters: about 393 px in Arial Narrow 12 and about 480 px in Arial 12.
const SENTENCE = 'The quick brown fox jumps over the lazy dog and keeps on running.';
const callout = (font: string, pPr = '<a:pPr marL="0" indent="0" algn="l"/>') =>
	drawing(font, paragraph(run(SENTENCE), pPr));

function lines(xml: string): SVGTSpanElement[] {
	const { svg } = renderDiagramDrawing(document, parseDiagramDrawing(xml));
	return [...svg.querySelectorAll('text > tspan')] as SVGTSpanElement[];
}

describe('SmartArt text widths', () => {
	it('wraps Arial Narrow text with its own widths, on one line where Arial needs two', () => {
		// Measured as a guess (half an em a character) the sentence is 520 px and wraps here too.
		const narrow = lines(callout('Arial Narrow'));
		expect(narrow.map((line) => line.textContent?.trim())).toEqual([SENTENCE]);
		const arial = lines(callout('Arial'));
		expect(arial.length).toBe(2);
	});
});
