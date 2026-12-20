// Word lets the empty paragraph that carries a section break hang below the body when the next section starts
// on a new page, so it never makes a page of its own: it keeps a cover on one page while every paragraph but the
// section-break one fits, and adds a page when an empty paragraph before it does not fit.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const SP = (before = 0) =>
	`<w:spacing w:before="${before}" w:after="0" w:line="240" w:lineRule="auto"/>`;
const PAGE =
	'<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const sect = (type?: string) =>
	`<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}${PAGE}</w:sectPr>`;
const text = (value: string, before = 0) =>
	`<w:p><w:pPr>${SP(before)}</w:pPr><w:r><w:t>${value}</w:t></w:r></w:p>`;
const empty = (sectPr = '') => `<w:p><w:pPr>${SP()}${sectPr}</w:pPr></w:p>`;

/** The body is 864 px (11 in less 1 in margins); each line, empty or not, is 20 px. */
async function layoutOf(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, measurer);
}

async function pageCount(body: string): Promise<number> {
	return (await layoutOf(body)).pages.length;
}

/** The number of blocks on the last page. */
async function lastPageBlocks(body: string): Promise<number> {
	const { pages } = await layoutOf(body);
	return pages.at(-1)!.columns.reduce((sum, column) => sum + column.blocks.length, 0);
}

// 810 px before the cover line leaves 34 px: room for one more 20 px line, not two.
const COVER = text('Cover', 810 * 15);

describe('the empty paragraph that ends a section', () => {
	it('hangs below the body instead of starting a page when the next section starts on a new page', async () => {
		// Cover line, one empty paragraph that fits, the section-break paragraph that does not.
		expect(await pageCount(COVER + empty() + empty(sect()) + text('Next') + sect('nextPage'))).toBe(
			2,
		);
	});

	it('hangs before an odd-page section as well', async () => {
		expect(await pageCount(COVER + empty() + empty(sect()) + text('Next') + sect('oddPage'))).toBe(
			3,
		);
		// Page 2 is the blank page an odd-page section needs, not a page for the section-break paragraph.
		expect(await pageCount(COVER + empty(sect()) + text('Next') + sect('oddPage'))).toBe(3);
	});

	it('hangs before an even-page section, so the next section starts on page 2', async () => {
		// Without the hang the section-break paragraph took page 2, so the even page was page 4.
		expect(await pageCount(COVER + empty() + empty(sect()) + text('Next') + sect('evenPage'))).toBe(
			2,
		);
	});

	it('does not hang before a next-column section, which runs on as continuous', async () => {
		// Hung, the next section's text would follow it into the bottom margin of page 1.
		expect(
			await pageCount(COVER + empty() + empty(sect()) + text('Next') + sect('nextColumn')),
		).toBe(2);
	});

	it('still moves an empty paragraph before it that does not fit', async () => {
		// Two empty paragraphs before the section-break one: the second of them does not fit.
		expect(
			await pageCount(COVER + empty() + empty() + empty(sect()) + text('Next') + sect('nextPage')),
		).toBe(3);
	});

	it('still moves a section-break paragraph that has text', async () => {
		expect(
			await pageCount(
				COVER +
					empty() +
					`<w:p><w:pPr>${SP()}${sect()}</w:pPr><w:r><w:t>Text</w:t></w:r></w:p>` +
					text('Next') +
					sect('nextPage'),
			),
		).toBe(3);
	});

	// A cover ending in a table, then the section-break paragraph and a continuous section. Word keeps 2 pages
	// when the next paragraph starts a new page (page break before), so the section-break paragraph never takes a
	// page of its own.
	const TABLE =
		'<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>' +
		`<w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${text('Table')}</w:tc></w:tr></w:tbl>`;
	const pageBreakNext = `<w:p><w:pPr>${SP()}<w:pageBreakBefore/></w:pPr><w:r><w:t>Next</w:t></w:r></w:p>`;

	it('hangs before a continuous section whose first paragraph starts a new page', async () => {
		expect(
			await pageCount(COVER + TABLE + empty(sect()) + pageBreakNext + sect('continuous')),
		).toBe(2);
	});

	it('keeps the section-break paragraph with the text of a continuous section that runs on', async () => {
		// The mark goes on to page 2 with the text; it hangs only when that text starts the page anyway.
		expect(
			await lastPageBlocks(COVER + TABLE + empty(sect()) + text('Next') + sect('continuous')),
		).toBe(2);
		expect(
			await lastPageBlocks(COVER + TABLE + empty(sect()) + pageBreakNext + sect('continuous')),
		).toBe(1);
	});

	it('does not hang before a continuous section that runs on', async () => {
		// The section-break paragraph and the next text go on to page 2 together.
		expect(await pageCount(COVER + TABLE + empty(sect()) + text('Next') + sect('continuous'))).toBe(
			2,
		);
		expect(
			await pageCount(
				COVER + TABLE + empty(sect()) + text('Next') + text('More') + sect('continuous'),
			),
		).toBe(2);
	});

	it("leaves the document's last paragraph alone", async () => {
		expect(await pageCount(COVER + empty() + empty() + sect())).toBe(2);
	});
});
