// APEX (#apex/13642): guard for a fixed-layout table with a percentage width (`w:tblW w:type="pct"`) in a Word 2007
// (mode 12) document. A 75 percent table in a 3060-twip text column saved at 1308 + 431 + 718 = 2457 twips looked
// 7 percent wider than its share of the column (2295), but Word's share before mode 15 is of the column plus the outer
// cell margins: 0.75 * (3060 + 216) = 2457, so Word draws it at its saved grid with its two-word cell on one line each
// (a public Word 16 sample: 1 page). The 1.38.0 line took the share of the column alone and narrowed it to 2295, which
// broke the cell's words over five lines and pushed the last row to a second page. 2.21.0 already takes the margins
// (`fixedLegacyMarginsPx`), so these cases pass there; the mode 15 case is the same table by the 2.21.0 rule (the
// share of the column less the outer strokes), kept to show the two modes differ, not a Word measurement of a wider grid.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// 2.6 px a character: a five-letter word is 13 px, which fits the 431-twip column less its 108-twip cell margins
// (14.3 px) and not that column scaled to the 2295-twip share (12.4 px).
const measurer: TextMeasurer = {
	widthOf: (text) => [...text].length * 2.6,
	lineHeightOf: (font) => font.sizePx * 1.15,
};
const single = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';

interface Case {
	/** Text column in twips (the page is this plus the 1440-twip margins on each side). */
	column?: number;
	/** `w:tblW` in fiftieths of a percent. */
	share?: number;
	fixed?: boolean;
	grid?: number[];
	/** The saved `compatibilityMode`; the document in the report is a Word 2007 one (12). */
	mode?: number;
}

async function load({
	column = 3060,
	share = 3750,
	fixed = true,
	grid = [1308, 431, 718],
	mode = 12,
}: Case) {
	const cell = (text: string, width: number) =>
		`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p><w:pPr>${single}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
	const table =
		`<w:tbl><w:tblPr><w:tblW w:w="${share}" w:type="pct"/>${fixed ? '<w:tblLayout w:type="fixed"/>' : ''}</w:tblPr>` +
		`<w:tblGrid>${grid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>` +
		['row', 'row']
			.map(
				() =>
					`<w:tr>${grid.map((width, i) => cell(i === 1 ? 'alpha bravo' : 'x', width)).join('')}</w:tr>`,
			)
			.join('') +
		'</w:tbl>';
	const pageWidth = column + 2880;
	const body =
		`${table}<w:p><w:pPr>${single}</w:pPr></w:p><w:sectPr><w:pgSz w:w="${pageWidth}" w:h="15840"/>` +
		'<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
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
		`<w:styles xmlns:w="${ns}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${ns}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

/** The table's width in twips, its cells' widths in twips and the line count of the second column's cell. */
async function lay(options: Case) {
	const model = await load(options);
	const result = layoutDocument(adaptDocumentModel(model), measurer);
	const box = result.pages
		.flatMap((page) => page.columns.flatMap((column) => column.blocks))
		.find((block): block is LayoutTableBox => block.kind === 'table')!;
	const geometry = box.rows[0]!.geometry!;
	const cells = geometry.map((cell) => cell.widthPx * 15);
	return {
		width: cells.reduce((sum, width) => sum + width, 0),
		cells,
		lines: box.rows[0]!.cells[1]!.reduce((sum, paragraph) => sum + paragraph.lines.length, 0),
		pages: result.pages.length,
	};
}

// One pixel is 15 twips.
const PX = 15;

describe('a fixed table with a percentage width and a wider saved grid (#apex/13642)', () => {
	it('is drawn at its saved grid, its two-word cell on one line each', async () => {
		// Word 2007 mode (12): the share is of the column plus the outer cell margins, 0.75 * (3060 + 216) = 2457.
		const table = await lay({});
		expect(Math.abs(table.width - 2457)).toBeLessThan(PX);
		expect(Math.abs(table.cells[1]! - 431)).toBeLessThan(PX);
		expect(table.lines).toBe(2);
		expect(table.pages).toBe(1);
	});

	it('takes the share of the column plus the outer cell margins in every column width', async () => {
		for (const column of [3060, 6060, 9360]) {
			const table = await lay({ column });
			expect(Math.abs(table.width - 0.75 * (column + 216))).toBeLessThan(PX);
		}
	});

	it('scales a grid that is narrower or wider than that share to it, in proportion', async () => {
		for (const grid of [
			[1000, 400, 600],
			[1308, 431, 718],
			[2000, 700, 1100],
		]) {
			const table = await lay({ grid });
			const total = grid.reduce((sum, width) => sum + width, 0);
			expect(Math.abs(table.width - 2457)).toBeLessThan(PX);
			grid.forEach((width, i) =>
				expect(Math.abs(table.cells[i]! - (width / total) * 2457)).toBeLessThan(PX),
			);
		}
	});

	it('keeps the share of the column plus the cell margins when the table is autofit', async () => {
		const table = await lay({ fixed: false });
		expect(Math.abs(table.width - 2457)).toBeLessThan(PX);
	});

	it('takes the share of the column alone from mode 15 (no outer margins)', async () => {
		const table = await lay({ mode: 15 });
		expect(Math.abs(table.width - 2295)).toBeLessThan(PX);
	});
});
