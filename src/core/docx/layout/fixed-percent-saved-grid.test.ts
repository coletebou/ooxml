// A fixed-layout table of 100 percent whose cells are sized in percent and merge a fine saved grid (cells of several
// columns over twelve, five of them narrower than the cell margins plus 20 twips) is laid out on the grid Word saved.
// Only some columns had a cell of their own with a share, so the grid was rebuilt from the shares and every narrow
// column raised to the cell margins plus 20 twips: the table came out wider than the text column, where Word keeps
// the saved grid.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = {
	widthOf: (text) => [...text].length * 5,
	lineHeightOf: (font) => font.sizePx * 1.15,
};
const single = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
const margins =
	'<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const portrait = `<w:pgSz w:w="12240" w:h="15840"/>${margins}`;
async function load(body: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>',
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${ns}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
	);
	// Compatibility mode 15 (Word 2013 and later); a document without a mode is laid out as a legacy one.
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${ns}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

const para = (text: string) =>
	`<w:p><w:pPr>${single}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

// A pattern of wide columns with narrow ones between them; the grid fills the 9360-twip text column.
const grid = [1200, 60, 90, 1500, 70, 1100, 50, 800, 1400, 80, 2000, 1010];
const GRID_TWIPS = grid.reduce((sum, w) => sum + w, 0);
// How many grid columns each cell spans; single-column cells are the only ones that name a column's own share.
const spans = [3, 1, 2, 2, 1, 2, 1];
// Each cell's width is the share of the saved grid that the columns under it add up to, in fiftieths of a percent.
const cells = (() => {
	let start = 0;
	return spans.map((span) => {
		const under = grid.slice(start, start + span).reduce((sum, w) => sum + w, 0);
		start += span;
		return [Math.round((under / GRID_TWIPS) * 5000), span] as const;
	});
})();
const tc = (w: number, span: number, text: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="pct"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}</w:tcPr>${para(text)}</w:tc>`;
const tbl = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="58" w:type="dxa"/><w:right w:w="58" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid><w:tr>${cells.map(([w, span]) => tc(w, span, 'x')).join('')}</w:tr></w:tbl>`;

describe('fixed table whose percentage cells merge a fine saved grid', () => {
	it('keeps the grid columns Word saved, narrow ones included', async () => {
		const model = await load(`${tbl}<w:sectPr>${portrait}</w:sectPr>`);
		const result = layoutDocument(adaptDocumentModel(model), measurer);
		const box = result.pages
			.flatMap((p) => p.columns.flatMap((c) => c.blocks))
			.find((b): b is LayoutTableBox => b.kind === 'table')!;
		const widths = (box.rows[0]!.geometry ?? []).map((cell) => Math.round(cell.widthPx));
		// Each cell is the grid columns under it (15 twips per pixel).
		let start = 0;
		const expected = spans.map((span) => {
			const twips = grid.slice(start, start + span).reduce((sum, w) => sum + w, 0);
			start += span;
			return Math.round(twips / 15);
		});
		expect(widths).toEqual(expected);
		expect(widths.reduce((sum, w) => sum + w, 0)).toBeLessThanOrEqual(624);
	});
});
