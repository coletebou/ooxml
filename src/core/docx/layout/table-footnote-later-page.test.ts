// A footnote referenced in a row of a table that runs over several pages belongs to the page of that row; the earlier
// pages of the table keep their whole body, as Word draws a long table.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutResult } from './result';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// 20 px lines on a 864 px body: 43 lines a page.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const SECT =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const SP = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
const p = (value: string) =>
	`<w:p><w:pPr>${SP}</w:pPr>${value ? `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>` : ''}</w:p>`;
const tc = (content: string, merge = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/>${merge}</w:tcPr>${content}</w:tc>`;
const lines = (count: number, name: string) =>
	Array.from({ length: count }, (_, index) => p(`${name} ${index + 1}`)).join('');

const FOOTNOTES = `<w:footnotes xmlns:w="${ns}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:pPr>${SP}</w:pPr><w:r><w:t>note text</w:t></w:r></w:p></w:footnote></w:footnotes>`;

async function layoutOf(body: string, footnotes = false) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}${SECT}</w:body></w:document>`,
	);
	if (footnotes) {
		zip.file(
			'[Content_Types].xml',
			'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>',
		);
		zip.file(
			'_rels/.rels',
			'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
		);
		zip.file(
			'word/_rels/document.xml.rels',
			'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>',
		);
		zip.file('word/footnotes.xml', FOOTNOTES);
	}
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const ids = new Map<string, string>();
	const walk = (value: unknown): void => {
		if (!value || typeof value !== 'object') return;
		if (Array.isArray(value)) return value.forEach(walk);
		const node = value as { type?: string; id?: string; runs?: { text?: string }[] };
		if (node.type === 'paragraph' && node.id && Array.isArray(node.runs))
			ids.set(node.id, node.runs.map((run) => run.text ?? '').join('') || '(empty)');
		Object.values(node).forEach(walk);
	};
	walk(model.blocks);
	return { ids, result: layoutDocumentModel(model, measurer) };
}

const rowOf = (text: string, note = false) =>
	`<w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr><w:p><w:pPr>${SP}</w:pPr><w:r><w:t>${text}</w:t></w:r>${note ? '<w:r><w:footnoteReference w:id="1"/></w:r>' : ''}</w:p></w:tc></w:tr>`;

/** A one-column table of `count` single-line rows (20 px each); the footnote is referenced in row `noteRow`. */
function table(count: number, noteRow?: number): string {
	const rows = Array.from({ length: count }, (_, i) =>
		rowOf(`row ${i + 1}`, i + 1 === noteRow),
	).join('');
	return `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>${rows}</w:tbl>${p('After')}`;
}

function rowsOnPage(result: LayoutResult, page: number): number {
	return result.pages[page]!.columns.flatMap((column) =>
		column.blocks.flatMap((block) => (block.kind === 'table' ? block.rows : [])),
	).length;
}

describe('a footnote referenced in a later row of a multi-page table', () => {
	it('does not shorten the pages before it', async () => {
		const plain = await layoutOf(table(100), true);
		const noted = await layoutOf(table(100, 70), true);
		// Row 70 is on page 2: page 1 holds as many rows as without any footnote.
		expect(rowsOnPage(noted.result, 0)).toBe(rowsOnPage(plain.result, 0));
		expect(rowsOnPage(plain.result, 0)).toBe(43);
	});

	it('still keeps the footnote of its own page', async () => {
		const noted = await layoutOf(table(100, 10), true);
		expect(rowsOnPage(noted.result, 0)).toBeLessThan(43);
	});
});

/** A two-column table whose right column starts with one merge over three rows; the footnote is in a later row. */
function mergedTable(note: boolean): string {
	const left = (text: string, count = 1) => tc(lines(count, text));
	let body = `<w:tr>${left('head')}${tc(p('head right'))}</w:tr>`;
	body += `<w:tr>${left('a', 2)}${tc(lines(30, 'merged'), '<w:vMerge w:val="restart"/>')}</w:tr>`;
	body += `<w:tr>${left('b', 2)}${tc(p(''), '<w:vMerge/>')}</w:tr>`;
	body += `<w:tr>${left('c', 2)}${tc(p(''), '<w:vMerge/>')}</w:tr>`;
	body += `<w:tr>${left('d')}${tc(lines(4, 'd right'))}</w:tr>`;
	const noted = `<w:p><w:pPr>${SP}</w:pPr><w:r><w:t>note here</w:t></w:r>${note ? '<w:r><w:footnoteReference w:id="1"/></w:r>' : ''}</w:p>${lines(6, 'e right')}`;
	body += `<w:tr>${left('e')}${tc(noted)}</w:tr>`;
	body += `<w:tr>${left('f')}${tc(lines(40, 'f right'))}</w:tr>`;
	return (
		lines(30, 'filler') +
		'<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
		body +
		'</w:tbl>' +
		p('After')
	);
}

function tableHeight(result: LayoutResult, page: number): number {
	return result.pages[page]!.columns.flatMap((column) =>
		column.blocks.flatMap((block) => (block.kind === 'table' ? [block.heightPx] : [])),
	)[0]!;
}

describe('a footnote in a later row below a vertically merged cell', () => {
	it('does not shorten the first page of the table', async () => {
		const plain = await layoutOf(mergedTable(false), true);
		const noted = await layoutOf(mergedTable(true), true);
		expect(tableHeight(noted.result, 0)).toBe(tableHeight(plain.result, 0));
	});
});
