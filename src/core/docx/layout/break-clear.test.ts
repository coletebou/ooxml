import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.5,
	lineHeightOf: (font) => font.sizePx * 1.2,
	ascentOf: (font) => font.sizePx * 0.9,
};
const cell = (w: number, t: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const rows = (n: number) =>
	Array.from({ length: n }, (_, i) => `<w:tr>${cell(3000, 'r' + i)}${cell(3000, 'v')}</w:tr>`).join(
		'',
	);
const ftbl = `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="1"/><w:tblOverlap w:val="never"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows(6)}</w:tbl>`;
async function blocks(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const page = layoutDocumentModel(model, measurer).pages[0]!;
	return page.columns[0]!.blocks as unknown as { kind: string; yPx: number; heightPx: number }[];
}
const middle = (br: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="1560"/></w:pPr><w:r>${br}</w:r></w:p>`;
const after = '<w:p><w:r><w:t>Two</w:t></w:r></w:p>';

// A page anchors a floating table, then a paragraph that holds only a line break with clear="all" and a large space
// after, then another paragraph.
describe('a trailing line break that clears floating objects', () => {
	it('restarts the text below the floating table, then adds the space after', async () => {
		const [table, para, next] = await blocks(
			ftbl + middle('<w:br w:type="textWrapping" w:clear="all"/>') + after,
		);
		const tableBottom = table!.yPx + table!.heightPx;
		// The cleared line is 16px high; the paragraph's 78pt space after (104px) follows it.
		expect(next!.yPx).toBeCloseTo(tableBottom + 16 + 104, 0);
		expect(para!.yPx).toBe(0);
	});

	it('leaves a line break without clear beside the table', async () => {
		const [, , next] = await blocks(ftbl + middle('<w:br/>') + after);
		expect(next!.yPx).toBeCloseTo(32 + 104, 0);
	});

	it('does nothing when no floating object reaches the line', async () => {
		const [para, next] = await blocks(
			middle('<w:br w:type="textWrapping" w:clear="all"/>') + after,
		);
		expect(para!.heightPx).toBe(32);
		expect(next!.yPx).toBeCloseTo(32 + 104, 0);
	});
});
