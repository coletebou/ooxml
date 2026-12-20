// Word gives a paragraph whose first content is a page break no space before. A paragraph holding only a page
// break sits directly under the line above, in mid page and at the page foot; with room for its line but not for
// the space before it stays on the page, so no blank page follows; with no room for the line it moves and Word
// makes a blank page too. A space before the break keeps the space before, and so does a paragraph with text.
// Templates end sections with such a paragraph in the normal style (6 pt before), so a nearly full page gained
// a blank page.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const SP = (before = 0, after = 0) =>
	`<w:spacing w:before="${before}" w:after="${after}" w:line="240" w:lineRule="auto"/>`;
const PAGE =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const BR = '<w:r><w:br w:type="page"/></w:r>';
const run = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const para = (runs: string, pPr = SP()) => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`;

interface Box {
	page: number;
	yPx: number;
	text: string;
}

/** The body is 864 px (11 in less 1 in margins); every line is 20 px. Returns each paragraph box in order. */
async function boxes(body: string): Promise<{ pages: number; boxes: Box[] }> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}${PAGE}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocumentModel(model, measurer);
	const out: Box[] = [];
	const walk = (node: unknown, page: number) => {
		if (Array.isArray(node)) {
			for (const item of node) walk(item, page);
			return;
		}
		if (!node || typeof node !== 'object') return;
		const record = node as Record<string, unknown>;
		if (
			record.kind === 'paragraph' &&
			typeof record.yPx === 'number' &&
			Array.isArray(record.lines)
		) {
			const lines = record.lines as { fragments: { text?: string }[] }[];
			out.push({
				page,
				yPx: record.yPx,
				text: lines.map((line) => line.fragments.map((f) => f.text ?? '').join('')).join('|'),
			});
			return;
		}
		for (const value of Object.values(record)) walk(value, page);
	};
	result.pages.forEach((page, index) => walk(page.columns, index));
	return { pages: result.pages.length, boxes: out };
}

const textBox = (all: Box[], text: string) => all.find((box) => box.text.includes(text));
// The filler line ends at 840 px: 24 px are left, room for one 20 px line but not for 8 px before it too.
const NEAR_FULL = para(run('Near'), SP(820 * 15));
// The filler line ends at 850 px: 14 px are left, less than one line.
const FULL = para(run('Full'), SP(830 * 15));

describe('a paragraph that starts with a page break takes no space before', () => {
	it('lays a break-only paragraph directly under the line above, in mid page', async () => {
		const { boxes: all } = await boxes(para(run('Top')) + para(BR, SP(240)) + para(run('After')));
		const top = textBox(all, 'Top')!;
		const brk = all[1]!;
		expect(brk.page).toBe(top.page);
		expect(brk.yPx).toBe(top.yPx + 20);
	});

	it('keeps a break-only paragraph on a nearly full page, so no blank page follows', async () => {
		const { pages, boxes: all } = await boxes(NEAR_FULL + para(BR, SP(120)) + para(run('After')));
		expect(pages).toBe(2);
		expect(textBox(all, 'After')!.page).toBe(1);
	});

	it('still moves it when its line does not fit, as Word does (a blank page)', async () => {
		const { pages, boxes: all } = await boxes(FULL + para(BR, SP(120)) + para(run('After')));
		expect(pages).toBe(3);
		expect(textBox(all, 'After')!.page).toBe(2);
	});

	it('keeps the space after of the paragraph above, and only that', async () => {
		// 6 pt after, 12 pt before: the larger would leave 16 px; Word leaves the 8 px after alone.
		const { boxes: all } = await boxes(
			para(run('Top'), SP(0, 120)) + para(BR, SP(240)) + para(run('After')),
		);
		expect(all[1]!.yPx).toBe(textBox(all, 'Top')!.yPx + 20 + 8);
	});

	it('keeps the space before when a space comes before the break', async () => {
		const { boxes: all } = await boxes(
			para(run('Top')) + para(run(' ') + BR, SP(240)) + para(run('After')),
		);
		expect(all[1]!.yPx).toBe(textBox(all, 'Top')!.yPx + 20 + 16);
	});

	it('keeps the space before of a paragraph with text (control)', async () => {
		const { boxes: all } = await boxes(
			para(run('Top')) + para(run('Text'), SP(240)) + para(run('After')),
		);
		expect(textBox(all, 'Text')!.yPx).toBe(textBox(all, 'Top')!.yPx + 20 + 16);
	});

	it('keeps the space before of an empty paragraph with no break (control)', async () => {
		const { boxes: all } = await boxes(para(run('Top')) + para('', SP(240)) + para(run('After')));
		expect(all[1]!.yPx).toBe(textBox(all, 'Top')!.yPx + 20 + 16);
	});

	it('keeps the space before of a paragraph whose text comes before the break', async () => {
		const { boxes: all } = await boxes(
			para(run('Top')) + para(run('Text') + BR, SP(240)) + para(run('After')),
		);
		expect(textBox(all, 'Text')!.yPx).toBe(textBox(all, 'Top')!.yPx + 20 + 16);
	});
});
