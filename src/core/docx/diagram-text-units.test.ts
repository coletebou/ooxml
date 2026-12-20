// SmartArt labels read from a cached drawing keep the line spacing and the autofit the drawing
// sets. The DrawingML reader reports a percentage as a fraction (100% is 1), and the label's
// paragraphs were built as if it were 100, so a callout set to `spcPct 100000` was laid out at
// 1/100 of a line and its lines were drawn on top of each other in Print Layout.
import { describe, expect, it } from 'vitest';
import { parseDiagramDrawing } from '../diagram/drawing';
import { diagramTextBoxContent } from './diagram-text';
import { expectParagraph } from './test-support/access';

const drawing = (bodyPr: string, pPr: string, sz = 1200) =>
	`<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>` +
	`<dsp:sp modelId="{1}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5486400" cy="609600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></dsp:spPr>` +
	`<dsp:txBody>${bodyPr}<a:lstStyle/><a:p>${pPr}<a:r><a:rPr lang="en-US" sz="${sz}"/><a:t>First line</a:t></a:r></a:p></dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>`;

function labelOf(bodyPr: string, pPr: string, sz?: number) {
	const body = parseDiagramDrawing(drawing(bodyPr, pPr, sz)).shapes[0]!.body!;
	const content = diagramTextBoxContent(body, 'd-', {
		colors: {},
		fonts: { major: { latin: 'Arial' }, minor: { latin: 'Arial' } },
	} as never)!;
	return expectParagraph(content.blocks[0]!);
}

const plain = '<a:bodyPr wrap="square"><a:noAutofit/></a:bodyPr>';

describe('SmartArt label units from a parsed drawing', () => {
	it('lays a 100% line out at one line, not a hundredth of one', () => {
		const paragraph = labelOf(
			plain,
			'<a:pPr><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef></a:pPr>',
		);
		expect(paragraph).toMatchObject({ lineSpacingRule: 'auto', lineSpacingTwips: 240 });
	});

	it('lays a 90% line out at 0.9 of a line', () => {
		const paragraph = labelOf(plain, '<a:pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr>');
		expect(paragraph).toMatchObject({ lineSpacingRule: 'auto', lineSpacingTwips: 216 });
	});

	it('takes the autofit line spacing reduction off the line', () => {
		const paragraph = labelOf(
			'<a:bodyPr><a:normAutofit lnSpcReduction="10000"/></a:bodyPr>',
			'<a:pPr><a:lnSpc><a:spcPct val="100000"/></a:lnSpc></a:pPr>',
		);
		expect(paragraph).toMatchObject({ lineSpacingRule: 'auto', lineSpacingTwips: 216 });
	});

	it('spaces a percentage of the line before the paragraph, in twips', () => {
		// 20% of a 12 pt line (1.2 x 12 pt) is 2.88 pt, 58 twips.
		const paragraph = labelOf(plain, '<a:pPr><a:spcBef><a:spcPct val="20000"/></a:spcBef></a:pPr>');
		expect(paragraph.spacingBeforeTwips).toBe(58);
	});

	it('applies the autofit font scale to the sizes', () => {
		const paragraph = labelOf(
			'<a:bodyPr><a:normAutofit fontScale="50000"/></a:bodyPr>',
			'<a:pPr/>',
			2000,
		);
		expect(paragraph.runs[0]).toMatchObject({ fontSize: 10 });
	});
});
