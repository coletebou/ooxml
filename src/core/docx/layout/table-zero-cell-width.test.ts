// A cell width of `w:w="0" w:type="dxa"` is a preferred width of nothing, which Word reads as "as narrow as the
// content allows"; it is not an unset width. When a table's first column is written so, beside a column of 4000 dxa,
// Word sizes it to its longest unbreakable word (the header wraps), leaving the rest of the table width to the other
// column.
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
