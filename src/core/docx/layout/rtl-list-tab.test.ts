// The tab after a right-to-left paragraph's list number goes to the hanging indent, as in a left-to-right one. In a
// right-to-left form the label cells of a fixed table (a narrow column) are numbered "1." with a hanging indent of 360
// twips, and the paragraphs carry a stray left stop far past the cell (9810 twips). Word puts the label on the number's
// line, at the hanging indent. The right-to-left paragraph had no hanging stop at all, so the tab ran to the far stop,
// nothing fit beside it, the first word of the label was broken one letter at a time, the rest wrapped under the
// number, and the rows grew until the table ran to a second page.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../parse';
import { adaptDocumentModel } from './adapter';
import type { LayoutParagraph } from './input';
import { createFakeMeasurer } from './measure';
import { layoutParagraph } from './paragraph-layout';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
/** The text width of the narrow column below: 1980 twips less 115 twips of cell margin on each side. */
const CELL_WIDTH_PX = (1980 - 2 * 115) / 15;
const HANGING_PX = 360 / 15;

/** A one-row fixed table whose second cell holds `paragraph`, numbered "1." (left 360, hanging 360). */
async function cellParagraph(paragraph: string, tableLayout = 'fixed'): Promise<LayoutParagraph> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>',
	);
	zip.file(
		'word/styles.xml',
		`<?xml version="1.0"?><w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
	);
	zip.file(
		'word/numbering.xml',
		`<?xml version="1.0"?><w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
	);
	const cell = (width: number, content: string) =>
		`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document ${NS}><w:body><w:tbl><w:tblPr><w:tblW w:w="10800" w:type="dxa"/><w:tblLayout w:type="${tableLayout}"/><w:tblCellMar><w:left w:w="115" w:type="dxa"/><w:right w:w="115" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="8820"/><w:gridCol w:w="1980"/></w:tblGrid><w:tr>${cell(8820, '<w:p/>')}${cell(1980, paragraph)}</w:tr></w:tbl><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
	const table = adaptDocumentModel(model).sections[0]!.blocks[0]!;
	if (table.kind !== 'table') throw new Error('not a table');
	return table.rows[0]!.cells[1]!.paragraphs[0]!;
}

const RTL_LABEL = (tabs: string) =>
	`<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${tabs}<w:bidi/><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>\u0643\u062a\u0627\u0628 \u0637\u0627\u0644\u0628</w:t></w:r></w:p>`;
const FAR_STOP = '<w:tabs><w:tab w:val="left" w:pos="9810"/></w:tabs>';

const layOut = (paragraph: LayoutParagraph) =>
	layoutParagraph(paragraph, CELL_WIDTH_PX, createFakeMeasurer(), () => {});
/** The label's words as laid out, in source order, with the line each is on. */
const wordFragments = (result: ReturnType<typeof layOut>) =>
	result.lines.flatMap((line, lineIndex) =>
		line.fragments
			.filter((fragment) => /[\u0600-\u06ff]/.test(fragment.text))
			.map((fragment) => ({ text: fragment.text, lineIndex })),
	);

describe('a right-to-left numbered label in a narrow fixed cell', () => {
	it("keeps its words whole on the number's line when a stray stop lies far past the cell", async () => {
		const paragraph = await cellParagraph(RTL_LABEL(FAR_STOP));
		expect(paragraph.direction).toBe('rtl');
		const result = layOut(paragraph);
		expect(result.lines).toHaveLength(1);
		// Left to right as drawn: the second word of the label is the one on the left.
		expect(wordFragments(result).map(({ text }) => text)).toEqual([
			'\u0637\u0627\u0644\u0628',
			'\u0643\u062a\u0627\u0628',
		]);
	});

	it('puts the number against the right edge and the label at the hanging indent from it', async () => {
		const result = layOut(await cellParagraph(RTL_LABEL(FAR_STOP)));
		const fragments = result.lines[0]!.fragments;
		const number = fragments.find(({ text }) => text === '1.')!;
		const label = fragments.filter(({ text }) => /[\u0600-\u06ff]/.test(text));
		expect(number.xPx + number.widthPx).toBeCloseTo(CELL_WIDTH_PX, 1);
		expect(Math.max(...label.map(({ xPx, widthPx }) => xPx + widthPx))).toBeCloseTo(
			CELL_WIDTH_PX - HANGING_PX,
			1,
		);
	});

	it('does the same without a stray stop', async () => {
		const result = layOut(await cellParagraph(RTL_LABEL('')));
		expect(result.lines).toHaveLength(1);
	});

	it('breaks a word wider than the cell between characters in a fixed table, as before', async () => {
		const wide = '\u0643'.repeat(40);
		const paragraph = await cellParagraph(
			`<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>${wide}</w:t></w:r></w:p>`,
		);
		const result = layOut(paragraph);
		expect(result.lines.length).toBeGreaterThan(1);
		expect(
			wordFragments(result)
				.map(({ text }) => text)
				.join(''),
		).toBe(wide);
	});

	it('lays the label out the same when the paragraph is not justified', async () => {
		const justified = layOut(await cellParagraph(RTL_LABEL(FAR_STOP)));
		const plain = layOut(
			await cellParagraph(RTL_LABEL(FAR_STOP).replace('<w:jc w:val="both"/>', '')),
		);
		const place = (result: typeof justified) =>
			result.lines[0]!.fragments.map(({ text, xPx }) => [text, Math.round(xPx * 100)]);
		expect(place(justified)).toEqual(place(plain));
	});
});

describe('the last line of a justified right-to-left paragraph', () => {
	// Word starts the line a justified paragraph does not fill at its start edge: the right one when
	// the paragraph is right-to-left. Lines it fills are still stretched to both edges.
	const layoutJustified = (direction: 'rtl' | 'ltr') =>
		layoutParagraph(
			{
				kind: 'paragraph',
				id: 'p',
				direction,
				align: 'justify',
				runs: [{ text: 'aaaa bbbb cccc dddd eeee' }],
			},
			100,
			{ widthOf: (text) => text.length * 10, lineHeightOf: () => 20 },
			() => {},
		);

	it('is against the right edge', () => {
		const { lines } = layoutJustified('rtl');
		const last = lines.at(-1)!.fragments;
		expect(last.map(({ text, xPx }) => [text, xPx])).toEqual([['eeee', 60]]);
	});

	it('still fills the lines before it', () => {
		const { lines } = layoutJustified('rtl');
		for (const line of lines.slice(0, -1)) {
			const end = line.fragments.at(-1)!;
			expect(end.xPx + end.widthPx).toBeCloseTo(100, 6);
		}
	});

	it('stays against the left edge in a left-to-right paragraph', () => {
		const last = layoutJustified('ltr').lines.at(-1)!.fragments;
		expect(last.map(({ text, xPx }) => [text, xPx])).toEqual([['eeee', 0]]);
	});
});
