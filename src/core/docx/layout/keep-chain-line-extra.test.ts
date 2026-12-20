// The extra of multiple line spacing on a page's last line may hang below the body, and so it may at the end of a
// keep-with-next chain: with room for a keep-with-next heading and the single height of a one-line body spaced at
// 1.15, Word keeps the heading and its body on the page once the body's single height fits, and moves both when it
// does not. Asking room for the body's whole 1.15 height moved both. With a note below the chain the extra cannot
// hang over it, and a line that is not the chain's last gets no such allowance.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// Every line is 20 px single, so 1.15 spacing gives 23 px (3 px below the text).
const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const exact = (twips: number) =>
	`<w:spacing w:before="0" w:after="0" w:line="${twips}" w:lineRule="exact"/>`;
const auto = (twips: number) =>
	`<w:spacing w:before="0" w:after="0" w:line="${twips}" w:lineRule="auto"/>`;
const paragraph = (text: string, ppr: string, runs = '') =>
	`<w:p><w:pPr>${ppr}</w:pPr><w:r><w:t>${text}</w:t></w:r>${runs}</w:p>`;
const heading = paragraph('heading', `<w:keepNext/>${exact(300)}`);
const body = (ppr = '') => paragraph('body', `${ppr}${auto(276)}`);
// A 1056 px page with 96 px margins leaves an 864 px body.
const sect =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const reference = '<w:r><w:footnoteReference w:id="2"/></w:r>';
const note = (text: string) => paragraph(text, exact(300));
const footnotes = `<w:footnotes xmlns:w="${ns}"><w:footnote w:type="separator" w:id="-1">${note('separator')}</w:footnote><w:footnote w:type="continuationSeparator" w:id="0">${note('continued')}</w:footnote><w:footnote w:id="2">${note('note')}</w:footnote></w:footnotes>`;

/**
 * Page index of the heading, the body and the closing paragraph, for a body of `fillers` exact 20 px lines, a spacer,
 * and `chain`; `fillerNote` puts a note reference on the first filler line, `notes` adds the notes part alone.
 */
async function pagesOf(
	fillers: number,
	spacerPx: number,
	chain: string,
	{ notes = false, fillerNote = false } = {},
) {
	const filler = Array.from({ length: fillers }, (_, i) =>
		paragraph(`line ${i}`, exact(300), fillerNote && i === 0 ? reference : ''),
	).join('');
	const spacer = paragraph('spacer', exact(spacerPx * 15));
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${filler}${spacer}${chain}${paragraph('after', exact(300))}${sect}</w:body></w:document>`,
	);
	if (notes || fillerNote) zip.file('word/footnotes.xml', footnotes);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocument(adaptDocumentModel(model), measurer);
	// The chain is the heading and the body, then the closing paragraph.
	const textOf = new Map(
		(['heading', 'body', 'after'] as const).map((name, i) => [model.blocks.at(i - 3)?.id, name]),
	);
	const page: Record<string, number> & { bodyPages?: number[] } = {};
	const bodyPages = new Set<number>();
	result.pages.forEach((p, index) => {
		for (const column of p.columns)
			for (const box of column.blocks) {
				const text = 'blockId' in box ? textOf.get(box.blockId) : undefined;
				if (text === 'body') bodyPages.add(index);
				if (text && !(text in page)) page[text] = index;
			}
	});
	return { ...page, bodyPages: [...bodyPages] };
}

describe("a keep-with-next chain whose last line's spacing extra hangs below the body", () => {
	it('keeps the heading and its 1.15 body on the page once the single heights fit', async () => {
		// 41 lines and a 3 px spacer leave 41 px: the heading (20) and the body's single 20 px fit, its 23 px do not.
		expect(await pagesOf(41, 3, heading + body())).toMatchObject({ heading: 0, body: 0, after: 1 });
	});

	it('still moves both when the single heights do not fit', async () => {
		expect(await pagesOf(41, 5, heading + body())).toMatchObject({ heading: 1, body: 1, after: 1 });
	});

	it('keeps the body alone where it fits by its single height', async () => {
		expect(await pagesOf(41, 3, paragraph('heading', exact(300)) + body())).toMatchObject({
			heading: 0,
			body: 0,
			after: 1,
		});
	});

	it('lets a line placed alone hang its extra into the margin, but not over a note below', async () => {
		// 21 px are left: the body's single 20 px fit, its 23 px do not.
		expect(await pagesOf(39, 63, body())).toMatchObject({ body: 0 });
		// With a note on the page the same room is above the separator and the note, so the line moves on.
		expect(await pagesOf(39, 23, body(), { fillerNote: true })).toMatchObject({ body: 1 });
	});

	it('needs the whole height when a note sits below: the extra does not hang over it', async () => {
		// A 20 px separator and a 20 px note leave an 824 px body; 39 lines and a 3 px spacer leave 41 px again.
		expect(await pagesOf(39, 3, heading + body(), { fillerNote: true })).toMatchObject({
			heading: 1,
			body: 1,
		});
	});

	it("needs the whole height when the chain's own note would sit below it", async () => {
		// The note mark leaves the body line 20 px single, 23 at 1.15, as plain text; 40 lines and a 22 px
		// spacer leave 42 px, room for the heading and that single height but not the whole 23 px. The note sits below
		// the body line, so its extra may not hang: the body moves on, and the heading keeps with it.
		const noted = paragraph('body', auto(276), reference);
		expect(await pagesOf(40, 22, heading + noted, { notes: true })).toMatchObject({
			heading: 1,
			body: 1,
		});
	});

	it("needs the heading's whole height when it is spaced at 1.15 too: only the chain's last line may hang", async () => {
		const spaced = paragraph('heading', `<w:keepNext/>${auto(276)}`);
		// 41 lines and a 3 px spacer leave 41 px: the heading's 23 px and the body's single 20 px need 43.
		expect(await pagesOf(41, 3, spaced + body())).toMatchObject({ heading: 1, body: 1 });
		// A 1 px spacer leaves 43 px, so both stay.
		expect(await pagesOf(41, 1, spaced + body())).toMatchObject({ heading: 0, body: 0, after: 1 });
	});

	it("needs the whole height when the heading's own note would sit below the body", async () => {
		// 39 lines and a 3 px spacer leave 81 px: the heading (20), its note with the separator (40) and the body's
		// single 20 px fit, the body's 23 px do not, so the heading and its note move with the body.
		const noted = paragraph('heading', `<w:keepNext/>${exact(300)}`, reference);
		expect(await pagesOf(39, 3, noted + body(), { notes: true })).toMatchObject({
			heading: 1,
			body: 1,
		});
	});

	it('lets the last line the chain must fit hang when the body splits after it', async () => {
		// A four-line body at 1.15 with widow control keeps two lines with the heading: 20 + 23 + 20 px fit in the 64
		// px 39 lines and a 20 px spacer leave, and the other two lines start the next page.
		const long = paragraph('words that wrap '.repeat(28), auto(276));
		expect(await pagesOf(39, 20, heading + long)).toMatchObject({ heading: 0, bodyPages: [0, 1] });
		// A 23 px spacer leaves 61 px: the chain moves.
		expect(await pagesOf(39, 23, heading + long)).toMatchObject({ heading: 1, bodyPages: [1] });
	});

	it('needs the whole height when the body has a bottom border', async () => {
		const bordered = body(
			'<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:pBdr>',
		);
		expect(await pagesOf(41, 3, heading + bordered)).toMatchObject({ heading: 1, body: 1 });
	});
});
