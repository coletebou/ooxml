// A list marker raises its line's top as Word does, and the raise is not multiplied by the line
// spacing: a Symbol bullet at the text's size makes each line taller by the same amount at single,
// 1.5 and double spacing; a larger bullet raises it more; a smaller one leaves it alone; exact
// spacing ignores the marker; a Symbol run inside the text counts like any text and doubles with
// the line. A number marker larger than the text raises it the same way. Print Layout used to
// measure the marker with the text and multiply both, or, with no Symbol face, not at all.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { LayoutFontSpec, TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const isSymbol = (font: LayoutFontSpec) => font.family.trim().toLowerCase() === 'symbol';
// Two faces with round metrics: text is 1.2 em tall with its ascent 0.9 em, and Word counts a 1.0 em
// ascent above it (the line gap included); Symbol is 1.3 em tall with a 1.0 em ascent, counted as 1.2 em.
const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 5,
	lineHeightOf: (font) => font.sizePx * (isSymbol(font) ? 1.3 : 1.2),
	ascentOf: (font) => font.sizePx * (isSymbol(font) ? 1.0 : 0.9),
	wordAscentOf: (font) => font.sizePx * (isSymbol(font) ? 1.2 : 1.0),
};
const pt = (size: number) => (size * 4) / 3;
const spacing = (twips: number, rule = 'auto') =>
	`<w:spacing w:before="0" w:after="0" w:line="${twips}" w:lineRule="${rule}"/>`;
const bullet = (markerHalfPoints?: number) =>
	`<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="648" w:hanging="432"/></w:pPr><w:rPr><w:sz w:val="28"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="648" w:hanging="216"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/>${markerHalfPoints ? `<w:sz w:val="${markerHalfPoints}"/>` : ''}</w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;

async function lineHeights(body: string, markerHalfPoints?: number) {
	return lineHeightsWith(measurer, body, markerHalfPoints);
}
async function lineHeightsWith(using: TextMeasurer, body: string, markerHalfPoints?: number) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${ns}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
	);
	zip.file(
		'word/numbering.xml',
		`<w:numbering xmlns:w="${ns}">${bullet(markerHalfPoints)}</w:numbering>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocument(adaptDocumentModel(model), using);
	return result.pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				'lines' in block ? block.lines.map((line) => line.heightPx) : [],
			),
		),
	);
}
const item = (ppr: string, numId = 1) =>
	`<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>${ppr}</w:pPr><w:r><w:t>item Hxg</w:t></w:r></w:p>`;
// Word counts the text's line gap above it: 1.0 em; the raise is 1.2 em of the marker less that.
const raiseOf = (markerPt: number) => Math.max(0, 1.2 * pt(markerPt) - 1.0 * pt(10));

describe('a list marker raises its line as Word does', () => {
	it.each([
		['single', 240, 1],
		['1.15 lines', 276, 1.15],
		['1.5 lines', 360, 1.5],
		['double', 480, 2],
	])('adds the same raise for a text-size Symbol bullet at %s', async (_name, twips, factor) => {
		const [height] = await lineHeights(item(spacing(twips)));
		expect(height).toBeCloseTo(1.2 * pt(10) * factor + raiseOf(10), 3);
	});

	it('raises the line by a 14 pt bullet over 10 pt text', async () => {
		const [height] = await lineHeights(item(spacing(240)), 28);
		expect(height).toBeCloseTo(1.2 * pt(10) + raiseOf(14), 3);
	});

	it('leaves the line alone for a bullet within the text ascent (8 pt)', async () => {
		const [height] = await lineHeights(item(spacing(240)), 16);
		expect(height).toBeCloseTo(1.2 * pt(10), 3);
	});

	it('ignores the marker at exact spacing', async () => {
		const [height] = await lineHeights(item(spacing(240, 'exact')), 28);
		expect(height).toBeCloseTo(pt(12), 3);
	});

	it('scales a Symbol run inside the text with the line, as any text', async () => {
		const run = (text: string, rpr = '') =>
			`<w:r><w:rPr>${rpr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
		const [height] = await lineHeights(
			`<w:p><w:pPr>${spacing(480)}</w:pPr>${run('item ')}${run('&#xF0B7;', '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>')}${run(' Hxg')}</w:p>`,
		);
		// The tallest extents: Symbol's ascent 1.0 em and its descent 0.3 em, doubled.
		expect(height).toBeCloseTo((1.0 + 0.3) * pt(10) * 2, 3);
	});

	it.each([
		['single', 240, 1],
		['double', 480, 2],
	])(
		'raises a 14 pt Arial number marker over 10 pt text the same way at %s',
		async (_name, twips, factor) => {
			const [height] = await lineHeights(item(spacing(twips), 2));
			expect(height).toBeCloseTo(1.2 * pt(10) * factor + 1.0 * (pt(14) - pt(10)), 3);
		},
	);
});

describe('a measurer without wordAscentOf', () => {
	it('keeps a list marker in its line like the text beside it', async () => {
		const { wordAscentOf: _omit, ...plain } = measurer;
		const heights = await lineHeightsWith(plain, item(spacing(480)));
		// With any measurer the label only raises the line's top by the ascent it has over the text's
		// (Symbol 1.0 em, text 0.9), without its descent, and the spacing multiplies the text's line alone.
		expect(heights[0]).toBeCloseTo(1.2 * pt(10) * 2 + (1.0 - 0.9) * pt(10), 3);
	});
});
