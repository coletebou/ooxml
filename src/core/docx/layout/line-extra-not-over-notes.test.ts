// The extra of multiple line spacing hangs below the body only into the bottom margin, never into the
// footnote area. A body of exact lines ends with a separator and a one-line note, then a double or 1.15
// spaced last line with room for its single height but not its full one: with no note on the page the
// line stays and its extra hangs; with a note from an earlier line, or on the line itself, the line moves
// to the next page, its note with it.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// Every line is 20 px single, so 1.15 spacing gives 23 px and double gives 40.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const exact = (twips: number) =>
	`<w:spacing w:before="0" w:after="0" w:line="${twips}" w:lineRule="exact"/>`;
const auto = (twips: number) =>
	`<w:spacing w:before="0" w:after="0" w:line="${twips}" w:lineRule="auto"/>`;
const reference = '<w:r><w:footnoteReference w:id="2"/></w:r>';
const paragraph = (text: string, ppr: string, note = false) =>
	`<w:p><w:pPr>${ppr}</w:pPr><w:r><w:t>${text}</w:t></w:r>${note ? reference : ''}</w:p>`;
// A 1056 px page with 96 px margins leaves an 864 px body; the separator and the one-line note take 40 px of it.
const sect =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const footnotes = `<w:footnotes xmlns:w="${ns}"><w:footnote w:type="separator" w:id="-1">${paragraph('separator', exact(300))}</w:footnote><w:footnote w:type="continuationSeparator" w:id="0">${paragraph('continued', exact(300))}</w:footnote><w:footnote w:id="2">${paragraph('note', exact(300))}</w:footnote></w:footnotes>`;

/** Fills the body so `roomPx` is left above the notes (or the bottom margin), then places the last line. */
async function layout(note: 'none' | 'earlier' | 'own', roomPx: number, spacing: string) {
	const available = 864 - (note === 'none' ? 0 : 40);
	const lines = Math.floor((available - roomPx) / 20);
	const filler = Array.from({ length: lines }, (_, i) =>
		paragraph(`line ${i}`, exact(300), note === 'earlier' && i === 0),
	).join('');
	const spacerPx = available - roomPx - lines * 20;
	const spacer = spacerPx ? paragraph('spacer', exact(spacerPx * 15)) : '';
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${filler}${spacer}${paragraph('last', spacing, note === 'own')}${paragraph('after', exact(300))}${sect}</w:body></w:document>`,
	);
	zip.file('word/footnotes.xml', footnotes);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocument(adaptDocumentModel(model), measurer);
	const lastId = model.blocks.at(-2)?.id;
	const last = result.pages.findIndex((page) =>
		page.columns.some((column) =>
			column.blocks.some((block) => 'blockId' in block && block.blockId === lastId),
		),
	);
	const notes = result.pages.map((page) => (page.footnotes ?? []).length);
	return { last, notes };
}

describe('the extra of multiple line spacing and the footnote area', () => {
	it('lets the extra hang into the bottom margin when the page has no notes', async () => {
		expect((await layout('none', 30, auto(480))).last).toBe(0);
		expect((await layout('none', 21, auto(276))).last).toBe(0);
	});

	it('moves the line when a note from an earlier line sits below it', async () => {
		expect(await layout('earlier', 30, auto(480))).toEqual({ last: 1, notes: [1, 0] });
		expect(await layout('earlier', 21, auto(276))).toEqual({ last: 1, notes: [1, 0] });
	});

	it('moves the line with its own note when only its single height fits above it', async () => {
		expect(await layout('own', 30, auto(480))).toEqual({ last: 1, notes: [0, 1] });
	});

	it('keeps the line when its full height fits above the notes', async () => {
		expect(await layout('earlier', 40, auto(480))).toEqual({ last: 0, notes: [1, 0] });
		// The reference mark's raise makes this line taller than 40 px at double spacing.
		expect(await layout('own', 50, auto(480))).toEqual({ last: 0, notes: [1, 0] });
	});
});
