// The text of a vertically merged cell that the page cuts goes on beside the rows it spans on the next page.
// A spanned row of exact height cannot take more text, so the row above it holds the rest.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// 20 px lines on a 864 px body: 43 lines a page.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const SECT =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const SP = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
const p = (text: string) =>
	`<w:p><w:pPr>${SP}</w:pPr>${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;
const tc = (content: string, merge = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/>${merge}</w:tcPr>${content}</w:tc>`;
const lines = (count: number, name: string) =>
	Array.from({ length: count }, (_, index) => p(`${name}${index + 1}`)).join('');

async function layoutOf(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}${SECT}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const texts = new Map<string, string>();
	const walk = (value: unknown): void => {
		if (!value || typeof value !== 'object') return;
		if (Array.isArray(value)) return value.forEach(walk);
		const node = value as { type?: string; id?: string; runs?: { text?: string }[] };
		if (node.type === 'paragraph' && node.id && Array.isArray(node.runs))
			texts.set(node.id, node.runs.map((run) => run.text ?? '').join(''));
		Object.values(node).forEach(walk);
	};
	walk(model.blocks);
	return { texts, result: layoutDocumentModel(model, measurer) };
}

function tableBody(rows: string, fillers: number): string {
	return (
		lines(fillers, 'filler') +
		'<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
		rows +
		'</w:tbl>' +
		p('After')
	);
}

describe('the text of a merged cell cut by a page break', () => {
	it.each([
		['of exact height', '<w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr>'],
		['of natural height', ''],
	])('goes on in full when the last spanned row is %s', async (_name, rowProps) => {
		const rows =
			`<w:tr>${tc(p('top'))}${tc(lines(20, 'line'), '<w:vMerge w:val="restart"/>')}</w:tr>` +
			`<w:tr>${rowProps}${tc(p('bottom'))}${tc(p(''), '<w:vMerge/>')}</w:tr>`;
		const { texts, result } = await layoutOf(tableBody(rows, 40));
		const counts = new Map<string, number>();
		for (const page of result.pages)
			for (const column of page.columns)
				for (const block of column.blocks) {
					if (block.kind !== 'table') continue;
					for (const row of block.rows)
						for (const cell of row.cells)
							for (const box of cell) {
								const text = texts.get(box.blockId) ?? '';
								counts.set(text, (counts.get(text) ?? 0) + box.lines.length);
								// No line runs past its table fragment onto what follows.
								expect(row.yPx + box.yPx + box.heightPx).toBeLessThanOrEqual(block.heightPx + 1e-6);
							}
				}
		expect(result.pages.length).toBeGreaterThan(1);
		expect(counts.get('top')).toBe(1);
		expect(counts.get('bottom')).toBe(1);
		for (let line = 1; line <= 20; line++) expect(counts.get(`line${line}`)).toBe(1);
	});
});
