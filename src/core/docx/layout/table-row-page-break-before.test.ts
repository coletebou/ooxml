// "Page break before" on the first paragraph of a table row's first cell starts that row on a new page in Word;
// on the first row the whole table moves. The same setting on another cell, or on a later paragraph of the first
// cell, changes nothing. A repeated header row repeats above the moved row.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const SECT =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const SP = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
const BREAK = '<w:pageBreakBefore/>';
const p = (value: string, ppr = '') =>
	`<w:p><w:pPr>${SP}${ppr}</w:pPr>${value ? `<w:r><w:t>${value}</w:t></w:r>` : ''}</w:p>`;
const cell = (content: string, width = 9360) =>
	`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (rows: string[][], header = false) => {
	const width = 9360 / (rows[0]?.length ?? 1);
	return (
		`<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid>${rows[0]!
			.map(() => `<w:gridCol w:w="${width}"/>`)
			.join('')}</w:tblGrid>` +
		rows
			.map(
				(cells, index) =>
					`<w:tr>${header && index === 0 ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cells
						.map((content) => cell(content, width))
						.join('')}</w:tr>`,
			)
			.join('') +
		'</w:tbl>'
	);
};
const STYLES = `<w:styles xmlns:w="${ns}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="NewPage"><w:name w:val="New page"/><w:basedOn w:val="Normal"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style></w:styles>`;

async function layoutOf(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}${SECT}</w:body></w:document>`,
	);
	zip.file('word/styles.xml', STYLES);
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

/** The text of every paragraph, body and cell, on each page, in order (a repeated header row included). */
async function pagesOf(body: string): Promise<string[][]> {
	const { ids, result } = await layoutOf(body);
	return result.pages.map((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'table'
					? block.rows.flatMap((row) =>
							row.cells.flatMap((paragraphs) =>
								paragraphs.map((paragraph) => ids.get(paragraph.blockId) ?? paragraph.blockId),
							),
						)
					: [ids.get(block.blockId) ?? block.blockId],
			),
		),
	);
}

describe('page break before on the first paragraph of a table row', () => {
	it('starts a later row on a new page', async () => {
		expect(
			await pagesOf(p('Before') + table([[p('row1')], [p('row2', BREAK)]]) + p('After')),
		).toEqual([
			['Before', 'row1'],
			['row2', 'After'],
		]);
	});

	it('moves a second table right after the first to the next page', async () => {
		expect(
			await pagesOf(
				p('Before') + table([[p('table one')]]) + table([[p('table two', BREAK)]]) + p('After'),
			),
		).toEqual([
			['Before', 'table one'],
			['table two', 'After'],
		]);
	});

	it('moves the whole table when the first row has it', async () => {
		expect(
			await pagesOf(p('Before') + table([[p('row1', BREAK)], [p('row2')]]) + p('After')),
		).toEqual([['Before'], ['row1', 'row2', 'After']]);
	});

	it('moves a row whose first-cell paragraph is empty', async () => {
		const pages = await pagesOf(
			p('Before') +
				table([
					[p('r1 left'), p('r1 right')],
					[p('', BREAK), p('r2 right')],
				]) +
				p('After'),
		);
		expect(pages).toEqual([
			['Before', 'r1 left', 'r1 right'],
			['(empty)', 'r2 right', 'After'],
		]);
	});

	it('changes nothing on the second cell', async () => {
		const pages = await pagesOf(
			p('Before') +
				table([
					[p('r1 left'), p('r1 right')],
					[p('r2 left'), p('r2 right', BREAK)],
				]) +
				p('After'),
		);
		expect(pages).toHaveLength(1);
	});

	it('changes nothing on a later paragraph of the first cell', async () => {
		const pages = await pagesOf(
			p('Before') + table([[p('row1')], [p('row2 first') + p('row2 second', BREAK)]]) + p('After'),
		);
		expect(pages).toHaveLength(1);
	});

	it('repeats a header row above the moved row', async () => {
		expect(
			await pagesOf(
				p('Before') + table([[p('header')], [p('row2')], [p('row3', BREAK)]], true) + p('After'),
			),
		).toEqual([
			['Before', 'header', 'row2'],
			['header', 'row3', 'After'],
		]);
	});

	it('does not move a table that already starts the page', async () => {
		expect(await pagesOf(table([[p('row1', BREAK)], [p('row2')]]) + p('After'))).toEqual([
			['row1', 'row2', 'After'],
		]);
	});

	it('places a second header row that has it once, under the first', async () => {
		const pages = await pagesOf(
			p('Before') +
				table([[p('header one')], [p('header two', BREAK)], [p('row3')]], true).replace(
					'<w:tr><w:tc>',
					'<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>',
				) +
				p('After'),
		);
		expect(pages.flat().filter((text) => text === 'header two')).toHaveLength(1);
	});

	it('runs the text of a merged cell on beside the rest of its rows after the moved row cuts it', async () => {
		const merged = (content: string, restart: boolean) =>
			`<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/><w:vMerge${restart ? ' w:val="restart"' : ''}/></w:tcPr>${content}</w:tc>`;
		const left = (content: string) =>
			`<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
		const tall = ['m1', 'm2', 'm3', 'm4', 'm5'].map((line) => p(line)).join('');
		const body =
			p('Before') +
			'<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
			`<w:tr>${left(p('r1'))}${merged(tall, true)}</w:tr>` +
			`<w:tr>${left(p('r2', BREAK))}${merged(p(''), false)}</w:tr>` +
			`<w:tr>${left(p('r3'))}${merged(p(''), false)}</w:tr>` +
			'</w:tbl>' +
			p('After');
		// Page 1 holds row 1 beside the first merged line only; page 2 starts with row 2 beside the rest of the
		// merged text, then row 3, which grows to hold it.
		const pages = (await pagesOf(body)).map((page) =>
			page.filter((text) => text !== '(empty)' && !text.endsWith(':merged')),
		);
		expect(pages).toEqual([
			['Before', 'r1', 'm1'],
			['r2', 'm2', 'm3', 'm4', 'm5', 'r3', 'After'],
		]);
		const { result } = await layoutOf(body);
		for (const page of result.pages)
			for (const column of page.columns)
				for (const block of column.blocks) {
					if (block.kind !== 'table') continue;
					for (const row of block.rows)
						for (const cell of row.cells)
							for (const paragraph of cell)
								expect(row.yPx + paragraph.yPx + paragraph.heightPx).toBeLessThanOrEqual(
									block.heightPx + 1e-6,
								);
				}
	});

	it('keeps a header row that already starts the page there, with no blank page', async () => {
		expect(
			await pagesOf(table([[p('header')], [p('row2', BREAK)], [p('row3')]], true) + p('After')),
		).toEqual([['header'], ['header', 'row2', 'row3', 'After']]);
	});

	it('moves a floating table with it on row 1 to the next page', async () => {
		const floating = table([[p('row1', BREAK)], [p('row2')]]).replace(
			'<w:tblW ',
			'<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="200"/><w:tblW ',
		);
		const pages = await pagesOf(p('Before') + floating + p('After'));
		expect(pages).toHaveLength(2);
		expect(pages[0]).toEqual(['Before']);
		expect([...pages[1]!].sort()).toEqual(['After', 'row1', 'row2']);
	});

	it('moves a row whose first paragraph takes it from its style', async () => {
		expect(
			await pagesOf(
				p('Before') + table([[p('row1')], [p('row2', '<w:pStyle w:val="NewPage"/>')]]) + p('After'),
			),
		).toEqual([
			['Before', 'row1'],
			['row2', 'After'],
		]);
	});
});

describe('page break before and the layout around it', () => {
	const many = (count: number, name: string) =>
		Array.from({ length: count }, (_, index) => p(`${name}${index + 1}`)).join('');
	const rowsOf = (...rows: string[]) =>
		`<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>${rows.join('')}</w:tbl>`;
	const row = (content: string, properties = '') =>
		`<w:tr>${properties ? `<w:trPr>${properties}</w:trPr>` : ''}${cell(content)}</w:tr>`;

	it('adds no blank page after a row kept together that is taller than a page', async () => {
		const pages = await pagesOf(
			rowsOf(
				row(p('header'), '<w:tblHeader/>'),
				row(many(50, 'tall'), '<w:cantSplit/>'),
				row(p('last', BREAK)),
			),
		);
		expect(pages.every((page) => page.length > 0)).toBe(true);
	});

	it('leaves a header row with it where the table starts', async () => {
		const pages = await pagesOf(
			p('Before') +
				rowsOf(
					row(p('header one'), '<w:tblHeader/>'),
					row(p('header two', BREAK), '<w:tblHeader/>'),
					row(p('row3')),
				) +
				p('After'),
		);
		expect(pages).toEqual([['Before', 'header one', 'header two', 'row3', 'After']]);
	});

	it('does not break before a later row of a floating table', async () => {
		const floating = rowsOf(row(p('row1')), row(p('row2', BREAK))).replace(
			'<w:tblW ',
			'<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="200"/><w:tblW ',
		);
		expect(await pagesOf(p('Before') + floating + p('After'))).toHaveLength(1);
	});

	it('does not break before a later row of a floating table that runs over a page', async () => {
		const floating = rowsOf(
			row(many(30, 'one')),
			row(p('row2', BREAK)),
			row(many(30, 'three')),
		).replace(
			'<w:tblW ',
			'<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="200"/><w:tblW ',
		);
		const pages = await pagesOf(p('Before') + floating + p('After'));
		expect(pages.flat()).toContain('row2');
		expect(pages[0]).toContain('one30');
	});
});
