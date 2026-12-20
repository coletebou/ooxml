// A keep-with-next chain needs room on the page for the footnotes of the lines it keeps, or its head moves on with
// the paragraph that carries them: with a heading of exactly 15 pt and a one-line body with a footnote leaving 33 pt,
// Word puts the heading and the body on the next page. Measuring the chain without the body's note kept the heading
// on the first page and moved the body on alone. Without keep with next, or without the note, both layouts agree.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// Every line is 20 px.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const exact = (twips: number) =>
	`<w:spacing w:before="0" w:after="0" w:line="${twips}" w:lineRule="exact"/>`;
const single = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
const paragraph = (text: string, ppr: string, runs = '') =>
	`<w:p><w:pPr>${ppr}</w:pPr><w:r><w:t>${text}</w:t></w:r>${runs}</w:p>`;
const reference = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const note = (id: number, text: string) =>
	`<w:footnote w:id="${id}">${paragraph(text, exact(300))}</w:footnote>`;
// Notes of one 20 px line under the separator.
const footnotes = `<w:footnotes xmlns:w="${ns}"><w:footnote w:type="separator" w:id="-1">${paragraph('separator', exact(300))}</w:footnote><w:footnote w:type="continuationSeparator" w:id="0">${paragraph('continued', exact(300))}</w:footnote>${note(2, 'first')}${note(3, 'second')}<w:footnote w:id="4">${Array.from({ length: 80 }, (_, i) => paragraph(`long ${i}`, exact(300))).join('')}</w:footnote></w:footnotes>`;
// A 1056 px page with 96 px margins leaves an 864 px body.
const sect =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const heading = (text = 'heading', keep = true) =>
	paragraph(text, `${keep ? '<w:keepNext/>' : ''}${exact(300)}`);
const body = (runs = reference(2)) => paragraph('body', single, runs);

/** The page of the first line starting with each word, for `fillers` exact 20 px lines, a spacer, then `chain`. */
async function pagesOf(fillers: number, spacerPx: number, chain: string) {
	const filler = Array.from({ length: fillers }, (_, i) => paragraph(`line ${i}`, exact(300))).join(
		'',
	);
	const spacer = paragraph('spacer', exact(spacerPx * 15));
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${filler}${spacer}${chain}${paragraph('after', exact(300))}${sect}</w:body></w:document>`,
	);
	zip.file('word/footnotes.xml', footnotes);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocument(adaptDocumentModel(model), measurer);
	const page: Record<string, number> = {};
	result.pages.forEach((p, index) => {
		for (const column of p.columns)
			for (const box of column.blocks)
				for (const line of 'lines' in box ? box.lines : []) {
					const word = line.fragments[0]?.text.trim();
					if (word && !(word in page)) page[word] = index;
				}
	});
	return page;
}

describe('a keep-with-next chain counts the footnotes of the lines it keeps', () => {
	it("moves the heading on with its body when the body's note does not fit", async () => {
		// 40 lines and a 19 px spacer leave 45 px: the heading (20) and the body (20) fit, with the separator and the
		// note below them they do not.
		expect(await pagesOf(40, 19, heading() + body())).toMatchObject({ heading: 1, body: 1 });
	});

	it('leaves a heading without keep with next on the page', async () => {
		expect(await pagesOf(40, 19, heading('heading', false) + body())).toMatchObject({
			heading: 0,
			body: 1,
		});
	});

	it('keeps the heading and a body without a note on the page', async () => {
		expect(await pagesOf(40, 19, heading() + body(''))).toMatchObject({
			heading: 0,
			body: 0,
			after: 1,
		});
	});

	it('keeps the heading and its noted body where the note fits too', async () => {
		// 38 lines and a 14 px spacer leave 90 px: room for the heading, the body, the separator and the note (80 px,
		// a few more while a superscript reference raises the body line), not for the paragraph after them.
		expect(await pagesOf(38, 14, heading() + body())).toMatchObject({
			heading: 0,
			body: 0,
			after: 1,
		});
	});

	it('keeps the heading with a body whose note is taller than the page, the note running on', async () => {
		// A 1.22 line (24.4 px) makes the room the chain needs fractional; the 80-line note cannot fit any page,
		// so it starts beside its reference and goes on to the next page, as without keep with next.
		const lined = paragraph(
			'body',
			'<w:spacing w:before="0" w:after="0" w:line="293" w:lineRule="auto"/>',
			reference(4),
		);
		for (const fillers of [10, 20, 30]) {
			expect(await pagesOf(fillers, 1, heading() + lined)).toMatchObject({ heading: 0, body: 0 });
			expect(await pagesOf(fillers, 1, heading('heading', false) + lined)).toMatchObject({
				heading: 0,
				body: 0,
			});
		}
	});

	it('counts the notes of every paragraph the chain keeps', async () => {
		// 39 lines and a 19 px spacer leave 65 px: the two headings and the body (60) fit, their notes do not. The
		// subheading's own note and the body's both count.
		const chain =
			heading() + paragraph('subheading', `<w:keepNext/>${exact(300)}`, reference(3)) + body();
		expect(await pagesOf(39, 19, chain)).toMatchObject({ heading: 1, subheading: 1, body: 1 });
		// 36 lines and a 4 px spacer leave 140 px: room for the chain, the separator and both notes.
		expect(await pagesOf(36, 4, chain)).toMatchObject({ heading: 0, subheading: 0, body: 0 });
	});
});
