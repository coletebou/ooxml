// A keep-with-next paragraph before a table whose first rows are heading rows stays with the heading rows and
// the first body row under them, as Word keeps it: when they do not all fit at the page foot, the paragraph goes
// on with the table. With no heading rows it stays with the first row and the table splits; when the caption,
// the headings and one body row fit, all stay. Measuring only the first row left a caption alone at the page
// foot while its table, whose heading rows never stand alone, started on the next page.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const PAGE =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const exact = (px: number) =>
	`<w:spacing w:before="0" w:after="0" w:line="${px * 15}" w:lineRule="exact"/>`;
const para = (text: string, pPr = '') =>
	`<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** A table of `headings` heading rows and 3 body rows, each row exactly 20 px. */
function table(headings: number, merged = false, breakFirst = false): string {
	const rows = Array.from({ length: headings + 3 }, (_, k) => {
		const heading = k < headings;
		const merge =
			merged && heading ? (k === 0 ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>') : '';
		const cells = [0, 1]
			.map(
				(c) =>
					`<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/>${c === 0 ? merge : ''}</w:tcPr>${para(c === 0 && merge && k > 0 ? '' : `r${k}c${c}`, breakFirst && k === 0 && c === 0 ? '<w:pageBreakBefore/>' : '')}</w:tc>`,
			)
			.join('');
		return `<w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/>${heading ? '<w:tblHeader/>' : ''}</w:trPr>${cells}</w:tr>`;
	}).join('');
	return `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>${rows}</w:tbl>`;
}

/** The body is 864 px; the filler leaves `room` px. Returns the page of the caption and of the table's first cell. */
async function pages(room: number, tbl: string, keepNext = true) {
	const body =
		para('Fill', exact(864 - room)) +
		para('Caption', `${keepNext ? '<w:keepNext/>' : ''}${exact(20)}`) +
		tbl +
		para('After');
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}${PAGE}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const texts = layoutDocumentModel(model, measurer).pages.map((page) => JSON.stringify(page));
	const pageOf = (text: string) => texts.findIndex((page) => page.includes(`"text":"${text}"`));
	return {
		caption: pageOf('Caption'),
		table: pageOf('r0c0'),
		body: pageOf(`r${tbl.split('<w:tblHeader/>').length - 1}c0`),
	};
}

describe('a keep-with-next paragraph before a table with heading rows', () => {
	it('moves on with three heading rows when they and a body row do not fit', async () => {
		expect(await pages(60, table(3))).toMatchObject({ caption: 1, table: 1 });
	});

	it('moves on with one heading row when it and a body row do not fit', async () => {
		expect(await pages(50, table(1))).toMatchObject({ caption: 1, table: 1 });
	});

	it('moves on with vertically merged heading cells', async () => {
		expect(await pages(60, table(3, true))).toMatchObject({ caption: 1, table: 1 });
	});

	it('stays with the first row of a table without heading rows, which splits', async () => {
		expect(await pages(60, table(0))).toMatchObject({ caption: 0, table: 0 });
	});

	it('stays when the heading rows and a body row fit', async () => {
		expect(await pages(100, table(3))).toMatchObject({ caption: 0, table: 0, body: 0 });
	});

	/** One heading row of 20 px, then a body row (properties `trPr`) whose cell holds `lines` 20 px lines (`pPr`). */
	const splittable = (lines: number, pPr = '', trPr = '', tblPr = '', spacing = exact(20)) =>
		`<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${para('r0c0', exact(20))}</w:tc></w:tr><w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}<w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr><w:p><w:pPr>${pPr}${spacing}</w:pPr>${Array.from({ length: lines }, (_, k) => `<w:r><w:t>${k ? `line${k}` : 'r1c0'}</w:t></w:r>`).join('<w:r><w:br/></w:r>')}</w:p></w:tc></w:tr></w:tbl>`;

	it('stays with the heading row and the first line of a body row that can split', async () => {
		// Widow control off: 60 px holds the caption, the heading and one line, so the row splits under the heading.
		expect(await pages(60, splittable(4, '<w:widowControl w:val="0"/>'))).toMatchObject({
			caption: 0,
			table: 0,
			body: 0,
		});
	});

	it('moves on when widow control keeps two lines of the body row together', async () => {
		expect(await pages(60, splittable(4))).toMatchObject({ caption: 1, table: 1 });
	});

	it('moves on when widow control keeps a three-line paragraph whole', async () => {
		expect(await pages(70, splittable(3))).toMatchObject({ caption: 1, table: 1 });
	});

	it('stays when the lines widow control keeps fit', async () => {
		expect(await pages(80, splittable(4))).toMatchObject({ caption: 0, table: 0, body: 0 });
	});

	it('moves on when the body row has an at-least height that does not fit', async () => {
		expect(
			await pages(60, splittable(1, '<w:widowControl w:val="0"/>', '<w:trHeight w:val="900"/>')),
		).toMatchObject({ caption: 1, table: 1 });
	});

	it('moves on when the body row has an exact height that does not fit', async () => {
		expect(
			await pages(
				60,
				splittable(1, '<w:widowControl w:val="0"/>', '<w:trHeight w:val="900" w:hRule="exact"/>'),
			),
		).toMatchObject({ caption: 1, table: 1 });
	});

	it('moves on when the line under the heading needs its space after too', async () => {
		const spacing = '<w:spacing w:before="0" w:after="150" w:line="300" w:lineRule="exact"/>';
		expect(
			await pages(60, splittable(1, '<w:widowControl w:val="0"/>', '', '', spacing)),
		).toMatchObject({ caption: 1, table: 1 });
	});

	it('moves on when the line under the heading needs the cell margin too', async () => {
		const margin = '<w:tblCellMar><w:bottom w:w="150" w:type="dxa"/></w:tblCellMar>';
		expect(await pages(60, splittable(1, '<w:widowControl w:val="0"/>', '', margin))).toMatchObject(
			{ caption: 1, table: 1 },
		);
	});

	it('counts the cell margins in an at-least height when the body row has one', async () => {
		// The 10 px margins also lengthen the heading row to 30 px. A 40 px minimum inside the margins takes
		// 60 px, which the 50 px left under the caption and the heading do not hold; its single line and
		// margins alone (40 px) would have.
		const margins =
			'<w:tblCellMar><w:top w:w="150" w:type="dxa"/><w:bottom w:w="150" w:type="dxa"/></w:tblCellMar>';
		expect(
			await pages(
				100,
				splittable(1, '<w:widowControl w:val="0"/>', '<w:trHeight w:val="600"/>', margins),
			),
		).toMatchObject({ caption: 1, table: 1 });
	});

	/** A heading row, then a body row whose first cell holds `lines` 20 px lines and whose second holds one. */
	const twoCells = (lines: number) =>
		`<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${para('r0c0', exact(20))}</w:tc><w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${para('r0c1', exact(20))}</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr><w:p><w:pPr>${exact(20)}</w:pPr>${Array.from({ length: lines }, (_, k) => `<w:r><w:t>${k ? `line${k}` : 'r1c0'}</w:t></w:r>`).join('<w:r><w:br/></w:r>')}</w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${para('r1c1', exact(20))}</w:tc></w:tr></w:tbl>`;

	it('moves on when a cell cannot start here, although another cell of the row could', async () => {
		// Widow control keeps the four lines of the first cell from starting with one, and the single line of
		// the second cell does not stay without it: the row needs two lines of room.
		expect(await pages(60, twoCells(4))).toMatchObject({ caption: 1, table: 1 });
	});

	it('keeps only the first row when that row breaks to a new page, so the caption does not move on alone', async () => {
		expect(await pages(60, table(3, false, true))).toMatchObject({ caption: 0, table: 1 });
	});
});
