// Word sizes a table row without the paragraphs of a cell that continues a vertical merge: with a number
// cell merged down over three rows, every row stays as tall as its other cells whether the continuation
// paragraph has 20 pt space after, holds three saved paragraphs, or has a 20 pt paragraph mark. A row
// that splits at a page end leaves the same cells out of both fragments, so the rows on the following
// pages keep that height too.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { LayoutTableRow } from './input';
import { layoutSections } from './page-flow';
import type { LayoutTableBox } from './result';
import type { TextMeasurer } from './measure';
import { at } from './test-helpers';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
// 400 twips (26.7 px) after every paragraph that does not set its own spacing.
const styles = `<w:styles xmlns:w="${ns}"><w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="400"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`;
const tight = '<w:spacing w:before="0" w:after="0"/>';
const paragraph = (text: string, ppr = tight) =>
	`<w:p><w:pPr>${ppr}</w:pPr>${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;
const cell = (content: string, merge = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${merge}</w:tcPr>${content}</w:tc>`;

const tableXml = (rows: string[]) =>
	`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows
		.map((row) => `<w:tr>${row}</w:tr>`)
		.join('')}</w:tbl>`;

async function layout(body: string, sectPr = '<w:sectPr/>') {
	const zip = new JSZip();
	zip.file('word/styles.xml', styles);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}${paragraph('end')}${sectPr}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocument(adaptDocumentModel(model), measurer);
}

async function rowHeights(rows: string[]) {
	const result = await layout(tableXml(rows));
	const box = at(at(at(result.pages, 0).columns, 0).blocks, 0) as LayoutTableBox;
	return box.rows.map((row) => row.heightPx);
}

const merged = (continuation: string) => [
	cell(paragraph('1.'), '<w:vMerge w:val="restart"/>') + cell(paragraph('one')),
	cell(continuation, '<w:vMerge/>') + cell(paragraph('two')),
	cell(continuation, '<w:vMerge/>') + cell(paragraph('three')),
];

describe('rows under a vertically merged cell', () => {
	it.each([
		['an empty paragraph in the default formatting', '<w:p/>'],
		['an empty paragraph with its own space after', paragraph('', '<w:spacing w:after="400"/>')],
		['three saved paragraphs', paragraph('a') + paragraph('b') + paragraph('c')],
		[
			'an empty paragraph with a 20 pt mark',
			'<w:p><w:pPr><w:rPr><w:sz w:val="40"/></w:rPr></w:pPr></w:p>',
		],
	])(
		'are as tall as their other cells when the continuation holds %s',
		async (_name, continuation) => {
			expect(await rowHeights(merged(continuation))).toEqual([20, 20, 20]);
		},
	);

	it('still grows the last row for merged text taller than the rows it covers', async () => {
		const tall = [
			cell(
				paragraph('a') + paragraph('b') + paragraph('c') + paragraph('d'),
				'<w:vMerge w:val="restart"/>',
			) + cell(paragraph('one')),
			cell('<w:p/>', '<w:vMerge/>') + cell(paragraph('two')),
		];
		expect(await rowHeights(tall)).toEqual([20, 60]);
	});

	it('keeps the rows as tall as their other cells on every page a merged table crosses', async () => {
		// A 200 px page with no margins holds 10 rows of 20 px; the first column is merged over all 24.
		const rows = Array.from(
			{ length: 24 },
			(_, r) =>
				cell(r ? '<w:p/>' : paragraph('1.'), r ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>') +
				cell(paragraph(`r${r}`)),
		);
		const page =
			'<w:sectPr><w:pgSz w:w="4000" w:h="3000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
		const result = await layout(tableXml(rows), page);
		const heights = result.pages.flatMap((p) =>
			at(p.columns, 0).blocks.flatMap((block) =>
				block.kind === 'table' ? (block as LayoutTableBox).rows.map((row) => row.heightPx) : [],
			),
		);
		expect(heights).toEqual(Array(24).fill(20));
	});

	it('still makes room for the continuation lines in a nested table, which has no merged-row growth', async () => {
		const nested = tableXml([
			cell(paragraph('a') + paragraph('b') + paragraph('c'), '<w:vMerge w:val="restart"/>') +
				cell(paragraph('x')),
			cell('<w:p/>', '<w:vMerge/>') + cell(paragraph('y')),
		]);
		const outer = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${nested}${paragraph('z')}</w:tc></w:tr></w:tbl>`;
		const result = await layout(outer);
		const [table] = at(at(result.pages, 0).columns, 0).blocks;
		// The nested rows: 20 px, then the continuation's line and its default space after, then the
		// paragraph under the nested table.
		expect(table!.heightPx).toBeCloseTo(20 + 20 + 400 / 15 + 20, 5);
	});

	it('counts a continuation cell with no merged cell above it', async () => {
		expect(await rowHeights([cell('<w:p/>', '<w:vMerge/>') + cell(paragraph('one'))])).toEqual([
			20 + 400 / 15,
		]);
	});
});

describe('a row split at the page end whose vertical merge continues in one cell', () => {
	const lines = (prefix: string, count: number) =>
		Array.from({ length: count }, (_, i) => ({
			kind: 'paragraph' as const,
			id: `${prefix}${i + 1}`,
			runs: [{ text: `${prefix}${i + 1}` }],
		}));

	it('leaves the continuation cell out of both parts', () => {
		// The page holds ten 20 px lines. The row's own cell has ten lines and the continuation has fourteen,
		// so only nine of the row's ten lines fit under the paragraph before it.
		const row: LayoutTableRow = {
			cells: [
				{ paragraphs: lines('c', 14), widthPx: 100, mergedContinuation: true },
				{ paragraphs: lines('o', 10), widthPx: 300 },
			],
		};
		const result = layoutSections(
			{
				sections: [
					{
						page: {
							widthPx: 400,
							heightPx: 200,
							marginTopPx: 0,
							marginRightPx: 0,
							marginBottomPx: 0,
							marginLeftPx: 0,
						},
						blocks: [
							{ kind: 'paragraph', id: 'before', runs: [{ text: 'before' }] },
							{ kind: 'table', id: 't', rows: [row] },
						],
					},
				],
			},
			measurer,
		);
		const heights = result.pages.map((page) =>
			page.columns.flatMap((column) =>
				column.blocks.flatMap((block) =>
					block.kind === 'table' ? (block as LayoutTableBox).rows.map((r) => r.heightPx) : [],
				),
			),
		);
		// The tenth line is all the next page's part holds: the continuation's tail does not size it.
		expect(heights).toEqual([[180], [20]]);
	});
});
