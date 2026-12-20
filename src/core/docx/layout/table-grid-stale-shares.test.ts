// A fixed-layout table that fills the text column (tblW 5000 pct) and whose cells hold stale percentage widths (for
// example after a tracked grid change: 0, 1200, 600, 0 and 0 fiftieths of a percent, 36 percent in all) next to the
// saved grid of 300 + 5100 + 3360 + 300 + 300 twips. Word draws the saved grid: shares that add up to less than the
// table grow in proportion, and the 0 percent columns stay at the grid's own narrow width.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = {
	widthOf: (text) => [...text].length * 2.6,
	lineHeightOf: (font) => font.sizePx * 1.15,
};
const single = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';

async function lay(cellPct: number[], grid: number[]) {
	const cell = (text: string, pct: number) =>
		`<w:tc><w:tcPr><w:tcW w:w="${pct}" w:type="pct"/></w:tcPr><w:p><w:pPr>${single}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
	const table =
		`<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr>` +
		`<w:tblGrid>${grid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>` +
		['row', 'row']
			.map(() => `<w:tr>${cellPct.map((pct) => cell('x', pct)).join('')}</w:tr>`)
			.join('') +
		'</w:tbl>';
	const body =
		`${table}<w:p><w:pPr>${single}</w:pPr></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/>` +
		'<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>',
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${ns}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	const model = (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
	const result = layoutDocument(adaptDocumentModel(model), measurer);
	const box = result.pages
		.flatMap((page) => page.columns.flatMap((column) => column.blocks))
		.find((block): block is LayoutTableBox => block.kind === 'table')!;
	return box.rows[0]!.geometry!.map((cell) => Math.round(cell.widthPx * 15));
}

const GRID = [300, 5100, 3360, 300, 300];

describe('a fixed percentage table with stale cell shares and a saved grid', () => {
	it('grows the shares into the room the 0 percent columns leave, as Word draws the saved grid', async () => {
		const widths = await lay([0, 1200, 600, 0, 0], GRID);
		const total = widths.reduce((sum, width) => sum + width, 0);
		// The table fills its 100 percent of the 9360-twip column, less the outer strokes.
		expect(Math.abs(total - 9352)).toBeLessThan(40);
		// The shares keep their 1200 : 600 ratio and share the 8452 twips the narrow columns leave.
		expect(Math.abs(widths[1]! - 5635)).toBeLessThan(40);
		expect(Math.abs(widths[2]! - 2817)).toBeLessThan(40);
		for (const index of [0, 3, 4]) expect(Math.abs(widths[index]! - 300)).toBeLessThan(15);
	});

	it('keeps shares that already fill the table as they are', async () => {
		const widths = await lay([0, 2900, 1619, 0, 0], GRID);
		expect(Math.abs(widths[1]! - 5424)).toBeLessThan(40);
		expect(Math.abs(widths[2]! - 3028)).toBeLessThan(40);
	});
});
