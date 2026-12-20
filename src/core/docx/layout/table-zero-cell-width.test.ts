// A cell width of `w:w="0" w:type="dxa"` is a preferred width of nothing, which Word reads as "as narrow as the
// content allows"; it is not an unset width. When a table's first column is written so, beside a column of 4000 dxa,
// Word sizes it to its longest unbreakable word (the header wraps), leaving the rest of the table width to the other
// column. A merged cell (`w:gridSpan`) written so states nothing: it is a header over every column, and Word sizes
// the columns as if it had no width.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';
import { at } from './test-helpers';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// Every character 5 px wide, every line 20 px.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const cell = (width: string, text: string) =>
	`<w:tc><w:tcPr><w:tcW ${width}/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

async function columnWidths(firstCellWidth: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	const row = (a: string, b: string) =>
		`<w:tr>${cell(firstCellWidth, a)}${cell('w:w="4000" w:type="dxa"', b)}</w:tr>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1400"/><w:gridCol w:w="4600"/></w:tblGrid>${row('Item type and name', 'Details')}${row('ABCDEFGHIJKL', 'More')}</w:tbl><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocument(adaptDocumentModel(model), measurer);
	const block = at(at(at(result.pages, 0).columns, 0).blocks, 0);
	if (block.kind !== 'table') throw new Error('expected a table');
	return at(block.rows, 0).geometry!.map((cellGeometry) => cellGeometry.widthPx);
}

describe('a cell width of zero twips', () => {
	it('sizes the column to its longest unbreakable word', async () => {
		const [first] = await columnWidths('w:w="0" w:type="dxa"');
		// The 12 characters of the code, 60 px, plus the cell padding; not the 90 px of the header on one line.
		expect(first).toBeLessThan(90);
		expect(first).toBeGreaterThan(60);
	});

	it('leaves an automatic width alone', async () => {
		const [first] = await columnWidths('w:w="0" w:type="auto"');
		expect(first).toBeGreaterThan(90);
	});
});

// A header cell merged over all six grid columns, then rows that merge the columns differently, each naming its
// cells' widths and holding text of its own length. The header's own width is the variable.
const formGrid = [1000, 1000, 1500, 1500, 2000, 2360];
type FormCell = [width: number, span: number, characters: number];
const formRows: FormCell[][] = [
	[
		[2000, 2, 3],
		[3000, 2, 8],
		[4360, 2, 5],
	],
	[
		[1000, 1, 2],
		[4000, 3, 10],
		[4360, 2, 4],
	],
	[
		[3500, 3, 6],
		[1500, 1, 1],
		[4360, 2, 12],
	],
	[
		[7000, 5, 9],
		[2360, 1, 3],
	],
];
const formCell = ([width, span, characters]: FormCell) =>
	`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}</w:tcPr><w:p><w:r><w:t>${'x'.repeat(characters)}</w:t></w:r></w:p></w:tc>`;

async function formColumns(headerWidth: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	const header = `<w:tr><w:tc><w:tcPr>${headerWidth}<w:gridSpan w:val="6"/></w:tcPr><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:tc></w:tr>`;
	const body = formRows.map((row) => `<w:tr>${row.map(formCell).join('')}</w:tr>`).join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid>${formGrid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${header}${body}</w:tbl><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocument(adaptDocumentModel(model), measurer);
	const block = at(at(at(result.pages, 0).columns, 0).blocks, 0);
	if (block.kind !== 'table') throw new Error('expected a table');
	return block.rows.map((row) =>
		row.geometry!.map((cellGeometry) => Math.round(cellGeometry.widthPx)),
	);
}

describe('a merged cell with a width of zero twips', () => {
	it('states no width: the columns are those of a merged cell with no width', async () => {
		// The header cell spans the whole table, so a width of nothing cannot be a preferred width for its
		// columns; Word sizes them from the rows below, as with no width at all.
		const unset = await formColumns('');
		expect(await formColumns('<w:tcW w:w="0" w:type="dxa"/>')).toEqual(unset);
	});

	it('matches a merged cell that names the whole table width', async () => {
		expect(await formColumns('<w:tcW w:w="0" w:type="dxa"/>')).toEqual(
			await formColumns('<w:tcW w:w="9360" w:type="dxa"/>'),
		);
	});
});
