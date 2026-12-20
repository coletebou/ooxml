// Spacing around a paragraph whose mark is hidden text (`w:vanish` on `w:pPr/w:rPr`), with Normal
// setting 12 pt before and after. Followed by a paragraph, the two run on as one paragraph with the
// first one's space before, the last one's space after and nothing between; followed by a table, the
// paragraph keeps its line and the table starts right under it; a visible mark keeps both spaces.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { WORD_NS } from '../xml';
import { adaptDocumentModel } from './adapter';
import type { LayoutBlock } from './input';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 7, lineHeightOf: () => 20 };
const HIDDEN = '<w:rPr><w:vanish/></w:rPr>';
const SPEC = '<w:rPr><w:vanish/><w:specVanish/></w:rPr>';

const STYLES =
	`<w:styles xmlns:w="${WORD_NS}"><w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
	'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:before="240" w:after="240"/></w:pPr></w:style></w:styles>';

const para = (text: string, ppr = '') =>
	`<w:p><w:pPr>${ppr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (cells: string[]) =>
	`<w:tbl><w:tblPr><w:tblW w:w="${3000 * cells.length}" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(cells.length)}</w:tblGrid>` +
	`<w:tr>${cells.map((content) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${content}</w:tc>`).join('')}</w:tr></w:tbl>`;

async function load(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	zip.file('word/styles.xml', STYLES);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

/** Each paragraph's text with its space before and after (twips), in reading order across sections. */
async function spacing(body: string): Promise<[string, number, number][]> {
	const out: [string, number, number][] = [];
	const walk = (blocks: LayoutBlock[]) => {
		for (const block of blocks)
			if (block.kind === 'paragraph')
				out.push([
					block.runs.map((run) => run.text).join(''),
					block.spacingBeforeTwips ?? 0,
					block.spacingAfterTwips ?? 0,
				]);
			else
				for (const row of block.rows)
					for (const cell of row.cells) walk(cell.blocks ?? cell.paragraphs);
	};
	for (const section of adaptDocumentModel(await load(body)).sections) walk(section.blocks);
	return out;
}

describe('a paragraph whose mark is hidden', () => {
	it('takes no space after before a table, which starts right under its line', async () => {
		expect(await spacing(para('A', HIDDEN) + table([para('X')]) + para('Z'))).toEqual([
			['A', 240, 0],
			['X', 240, 240],
			['Z', 240, 240],
		]);
		const result = layoutDocumentModel(
			await load(para('A', HIDDEN) + table([para('X')]) + para('Z')),
			measurer,
		);
		const shown = layoutDocumentModel(
			await load(para('A') + table([para('X')]) + para('Z')),
			measurer,
		);
		const tableTop = (layout: typeof result) => {
			const block = layout.pages[0]!.columns[0]!.blocks.find((item) => item.kind === 'table');
			return (block as { yPx: number }).yPx;
		};
		// The visible mark's 12 pt (16 px) space after is all that moves the table.
		expect(tableTop(shown) - tableTop(result)).toBeCloseTo(16, 5);
	});

	it('runs on into the next paragraph with nothing between, keeping the outer spaces', async () => {
		expect(await spacing(para('A', HIDDEN) + para('B') + para('C'))).toEqual([
			['AB', 240, 240],
			['C', 240, 240],
		]);
	});

	it('drops the spacing inside a chain of hidden marks', async () => {
		expect(await spacing(para('A', HIDDEN) + para('B', HIDDEN) + para('C'))).toEqual([
			['ABC', 240, 240],
		]);
	});

	it('treats a style separator (specVanish) as a hidden mark', async () => {
		expect(await spacing(para('A', SPEC) + para('B'))).toEqual([['AB', 240, 240]]);
	});

	it('leaves a visible mark alone', async () => {
		expect(await spacing(para('A') + para('B'))).toEqual([
			['A', 240, 240],
			['B', 240, 240],
		]);
	});

	it('applies within a table cell, and not across the cell edge', async () => {
		expect(
			await spacing(table([para('A', HIDDEN) + para('B'), para('C', HIDDEN)]) + para('Z')),
		).toEqual([
			['AB', 240, 240],
			['C', 240, 240],
			['Z', 240, 240],
		]);
	});

	it('keeps the spacing of a paragraph that ends a section, the last one included', async () => {
		expect(
			await spacing(
				`<w:p><w:pPr>${HIDDEN}<w:sectPr/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>` +
					para('B') +
					para('C', HIDDEN),
			),
		).toEqual([
			['A', 240, 240],
			['B', 240, 240],
			['C', 240, 240],
		]);
	});
});
