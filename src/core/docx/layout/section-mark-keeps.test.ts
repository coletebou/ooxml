// The empty paragraph that ends a section hangs below the body when the next section starts on a new page, and
// keep with next or keep lines on it, or a keep-with-next paragraph before it, does not move it onto a page of its
// own first. Only a section-break paragraph with text, or a page break before, adds a page.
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
const text = (value: string, before = 0, keeps = '') =>
	`<w:p><w:pPr>${keeps}${SP(before)}</w:pPr><w:r><w:t>${value}</w:t></w:r></w:p>`;
const mark = (keeps = '', before = 0, type?: string) =>
	`<w:p><w:pPr>${keeps}${SP(before)}${sect(type)}</w:pPr></w:p>`;
const KEEP_NEXT = '<w:keepNext/>';
const KEEP_LINES = '<w:keepLines/>';

/** The body is 864 px (11 in less 1 in margins); each line, empty or not, is 20 px. */
async function pageCount(body: string): Promise<number> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, measurer).pages.length;
}

// 810 px before the cover line leaves 34 px: room for one more 20 px line, not two.
const COVER = text('Cover', 810 * 15);
// 790 px before it leaves 54 px: room for a keep-with-next line (20 px) and the section-break line, but not
// with 24 px before it.
const COVER_HIGH = text('Cover', 790 * 15);

describe('a section-break paragraph with keeps at a page end', () => {
	it('hangs with keep with next, whether its space before or its line does not fit', async () => {
		// The line fits, its 24 pt space before does not.
		expect(await pageCount(COVER + mark(KEEP_NEXT, 480) + text('Next') + sect())).toBe(2);
		// One more line fills the page, so the section-break line itself does not fit.
		expect(await pageCount(COVER + text('Full') + mark(KEEP_NEXT) + text('Next') + sect())).toBe(2);
	});

	it('hangs with keep lines', async () => {
		expect(await pageCount(COVER + mark(KEEP_LINES, 480) + text('Next') + sect())).toBe(2);
	});

	it('leaves a keep-with-next paragraph before it on the page', async () => {
		// The keep-with-next line fits; the section-break paragraph after it hangs.
		expect(
			await pageCount(
				COVER_HIGH + text('Keep', 0, KEEP_NEXT) + mark(KEEP_NEXT, 480) + text('Next') + sect(),
			),
		).toBe(2);
		expect(
			await pageCount(
				COVER_HIGH + text('Keep', 0, KEEP_NEXT) + mark('', 480) + text('Next') + sect(),
			),
		).toBe(2);
	});

	it('does not ask room for the space after of a keep-with-next line before it', async () => {
		// The keep-with-next line fits, its 40 pt space after does not; Word keeps it and hangs the break.
		const keepAfter = (keeps: string) =>
			`<w:p><w:pPr>${keeps}<w:spacing w:before="0" w:after="800" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:t>Keep</w:t></w:r></w:p>`;
		expect(
			await pageCount(
				COVER_HIGH + keepAfter(KEEP_NEXT) + mark(KEEP_NEXT, 480) + text('Next') + sect(),
			),
		).toBe(2);
		expect(
			await pageCount(COVER_HIGH + keepAfter('') + mark(KEEP_NEXT, 480) + text('Next') + sect()),
		).toBe(2);
	});

	it('still moves a keep-with-next section-break paragraph that has text', async () => {
		expect(
			await pageCount(
				COVER +
					text('Full') +
					`<w:p><w:pPr>${KEEP_NEXT}${SP()}${sect()}</w:pPr><w:r><w:t>Text</w:t></w:r></w:p>` +
					text('Next') +
					sect(),
			),
		).toBe(3);
	});

	it('still moves an empty paragraph that ends no section', async () => {
		// The same empty paragraph without the section break, then a paragraph that starts a new page.
		const pageBreakNext = `<w:p><w:pPr><w:pageBreakBefore/>${SP()}</w:pPr><w:r><w:t>Next</w:t></w:r></w:p>`;
		expect(await pageCount(COVER + text('', 480) + pageBreakNext + sect())).toBe(3);
	});
});
