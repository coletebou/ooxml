// A page or column break inside a table cell does nothing in Word: the text around it stays on one line and
// the row is no taller. A break at the start, in the middle and at the end of a cell's text leaves the cell one
// line tall, and a paragraph holding only the break is one empty line, like any empty paragraph.

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutParagraphBox, LayoutTableBox } from './result';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// Every line is 20 px.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const BR = '<w:r><w:br w:type="page"/></w:r>';
const COLUMN_BR = '<w:r><w:br w:type="column"/></w:r>';
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const paragraph = (runs: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${runs}</w:p>`;
const table = (cell: string) =>
	`<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${cell}</w:tc></w:tr></w:tbl>`;
const sect =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

async function layOut(cell: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	const body = paragraph(text('Top')) + table(cell) + paragraph(text('Next'));
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}${sect}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocument(adaptDocumentModel(model), measurer);
	expect(result.pages).toHaveLength(1);
	const blocks = result.pages[0]!.columns.flatMap((column) => column.blocks);
	const next = blocks.find((block) => block.blockId === model.blocks.at(-1)?.id)!;
	const box = blocks.find((block) => block.kind === 'table') as LayoutTableBox;
	const cellParagraphs = box.rows[0]!.cells[0] as LayoutParagraphBox[];
	return {
		nextY: next.yPx,
		lines: cellParagraphs.map((p) =>
			p.lines.map((line) =>
				line.fragments
					.filter((fragment) => fragment.text)
					.map((fragment) => `${fragment.text}@${fragment.sourceStart}`)
					.join(' '),
			),
		),
	};
}

describe('a page or column break inside a table cell', () => {
	it('leaves a cell whose text starts with a page break one line tall', async () => {
		const plain = await layOut(paragraph(text('Rec')));
		const broken = await layOut(paragraph(BR + text('Rec')));
		expect(broken.nextY).toBe(plain.nextY);
		// The break keeps its place in the paragraph's text, so 'Rec' still starts after it.
		expect(broken.lines).toEqual([['Rec@1']]);
	});

	it('keeps the text on both sides of a break in the middle on one line', async () => {
		const broken = await layOut(paragraph(text('Mid1') + BR + text('Mid2')));
		expect(broken.nextY).toBe((await layOut(paragraph(text('Mid1Mid2')))).nextY);
		expect(broken.lines).toEqual([['Mid1@0 Mid2@5']]);
	});

	it('adds no line for a break at the end of the text', async () => {
		const broken = await layOut(paragraph(text('End') + BR));
		expect(broken.nextY).toBe((await layOut(paragraph(text('End')))).nextY);
		expect(broken.lines).toEqual([['End@0']]);
	});

	it('treats a column break the same way', async () => {
		const broken = await layOut(paragraph(text('Mid1') + COLUMN_BR + text('Mid2')));
		expect(broken.lines).toEqual([['Mid1@0 Mid2@5']]);
	});

	it('keeps a paragraph holding only the break as one empty line', async () => {
		const broken = await layOut(paragraph(BR) + paragraph(text('Next')));
		expect(broken.nextY).toBe((await layOut(paragraph('') + paragraph(text('Next')))).nextY);
		expect(broken.lines).toEqual([[''], ['Next@0']]);
	});

	it('ignores a page break in a nested table cell too', async () => {
		const nested = (cell: string) => table(cell) + paragraph('');
		const broken = await layOut(nested(paragraph(BR + text('Rec'))));
		expect(broken.nextY).toBe((await layOut(nested(paragraph(text('Rec'))))).nextY);
	});
});
