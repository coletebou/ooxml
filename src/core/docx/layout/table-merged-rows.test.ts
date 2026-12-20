// The text of a vertically merged cell grows the LAST row it spans (measured in Word, see
// `word-table.test.ts`); a merge too tall for the room left keeps its text in the first row, where
// the row splitter can cut it across pages.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const p = (text: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tc = (body: string, props = '') => `<w:tc><w:tcPr>${props}</w:tcPr>${body}</w:tc>`;
const tr = (cells: string, trPr = '') => `<w:tr><w:trPr>${trPr}</w:trPr>${cells}</w:tr>`;

async function tableDocument(
	mergedLines: number,
	properties: string[],
	section: string,
	shortLastRow = false,
) {
	const merged = Array.from({ length: mergedLines }, (_, i) => p(`m${i}`)).join('');
	const body = [
		tr(tc(merged, '<w:vMerge w:val="restart"/>') + tc(p('a'))),
		tr(tc('<w:p/>', '<w:vMerge/>') + tc(p('b'))),
		tr(tc(p('c')) + (shortLastRow ? '' : tc(p('d')))),
	].join('');
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${properties.map((props) => `<w:tbl><w:tblPr>${props}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${body}</w:tbl>`).join('')}<w:sectPr>${section}</w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, measurer).pages.map((page) =>
		page.columns.flatMap((column) =>
			column.blocks.filter((block): block is LayoutTableBox => block.kind === 'table'),
		),
	);
}

async function tables(mergedLines: number, properties = ['']): Promise<LayoutTableBox[]> {
	return (await tableDocument(mergedLines, properties, '')).flat();
}

describe('rows spanned by a vertical merge', () => {
	it('measures hidden marks in fully merged rows with the default paragraph style', async () => {
		const rowHeight = '<w:trHeight w:val="293"/>';
		const rowHeightExact = '<w:trHeight w:val="293" w:hRule="exact"/>';
		const start = '<w:vMerge w:val="restart"/><w:hideMark/>';
		const next = '<w:vMerge/><w:hideMark/>';
		const rows =
			tr(tc(p('Heading'), start) + tc(p('Value'), start), rowHeight) +
			tr(tc(p(''), next) + tc(p(''), next), rowHeightExact) +
			tr(tc(p('Following')) + tc(p('After')));
		const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
		const docx = await JSZip.loadAsync(await packProbe(xml, undefined, 15, false));
		const styles = await docx.file('word/styles.xml')!.async('string');
		docx.file('word/styles.xml', styles.replace('w:after="0"', 'w:after="160"'));
		const { model } = await loadDocx(await docx.generateAsync({ type: 'uint8array' }));
		const box = layoutDocumentModel(model, measurer).pages[0]?.columns[0]?.blocks[0];
		expect(box?.kind).toBe('table');
		if (box?.kind !== 'table') return;
		// The mark adds the default 8 pt of after-spacing to its 20 px line. The exact row keeps 293 twips.
		expect(box.rows[0]?.heightPx).toBeCloseTo(20 + 160 / 15, 6);
		expect(box.rows[1]?.heightPx).toBeCloseTo(293 / 15, 6);
	});

	it('ignores the content of a continuing cell in a row with a cell of its own', async () => {
		const rows =
			tr(tc(p('m0'), '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
			tr(tc(p('x') + p('y') + p('z'), '<w:vMerge/>') + tc(p('b'))) +
			tr(tc(p('c')) + tc(p('d')));
		const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
		const { model } = await loadDocx(await packProbe(xml, undefined, 15, false));
		const box = layoutDocumentModel(model, measurer).pages[0]?.columns[0]?.blocks[0];
		if (box?.kind !== 'table') throw new Error('Expected the table');
		// Word 16: the three paragraphs of the continuing cell are neither drawn nor sized.
		expect(box.rows.map((row) => row.heightPx)).toEqual([20, 20, 20]);
		expect(box.rows[1]?.cells[0]).toEqual([]);
	});

	it.each(['', '<w:trHeight w:val="300" w:hRule="exact"/>'])(
		'ignores rotated continuation text in natural and exact-height rows (%s)',
		async (rowHeight) => {
			const rotated = '<w:tcW w:type="dxa" w:w="2000"/><w:vMerge/><w:textDirection w:val="tbRl"/>';
			const large = p('hidden').replace('<w:r>', '<w:r><w:rPr><w:sz w:val="80"/></w:rPr>');
			const rows =
				tr(tc(p('merged'), '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
				tr(tc(large, rotated) + tc(p('b')), rowHeight);
			const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
			const { model } = await loadDocx(await packProbe(xml, undefined, 15, false));
			const variableHeight: TextMeasurer = {
				...measurer,
				lineHeightOf: (font) => font.sizePx * 1.2,
			};
			const box = layoutDocumentModel(model, variableHeight).pages[0]?.columns[0]?.blocks[0];
			if (box?.kind !== 'table') throw new Error('Expected the table');
			const continued = box.rows[1]!;
			expect(continued.cells[0]).toEqual([]);
			expect(continued.cells[1]).toHaveLength(1);
			expect(continued.heightPx).toBeCloseTo(rowHeight ? 20 : box.rows[0]!.heightPx, 6);
			expect(continued.geometry?.[0]?.textRotation).toBeUndefined();
			expect(continued.geometry?.[0]?.textFrame).toBeUndefined();
		},
	);

	it('ignores the line and spacing of a blank continuing cell', async () => {
		// Word 16, mode 15: the second row is as tall as the first whether the empty paragraph of
		// the continuing cell has 6 pt of space before and after, 24 pt after, or a 36 pt mark;
		// the same paragraph in a cell of the row's own adds its spacing to the row.
		const empty = '<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr></w:p>';
		const rows =
			tr(tc(p('merged'), '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
			tr(tc(empty, '<w:vMerge/>') + tc(p('b')));
		const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
		const { model } = await loadDocx(await packProbe(xml, undefined, 15, false));
		const box = layoutDocumentModel(model, measurer).pages[0]?.columns[0]?.blocks[0];
		if (box?.kind !== 'table') throw new Error('Expected the table');
		expect(box.rows[1]?.cells[0]).toEqual([]);
		expect(box.rows[1]?.heightPx).toBeCloseTo(box.rows[0]!.heightPx, 6);
	});

	it.each([14, 15] as const)(
		'keeps blank continuation metrics when an authored minimum height is present (mode %i)',
		async (mode) => {
			// Both pinned #843 regressions used minimum-height rows whose blank marks have spacing.
			// An omitted hRule on w:trHeight defaults to atLeast.
			const empty = '<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr></w:p>';
			const rows =
				tr(tc(p('merged'), '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
				tr(tc(empty, '<w:vMerge/>') + tc(p('b')), '<w:trHeight w:val="20"/>');
			const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
			const { model } = await loadDocx(await packProbe(xml, undefined, mode, false));
			const box = layoutDocumentModel(model, measurer).pages[0]?.columns[0]?.blocks[0];
			if (box?.kind !== 'table') throw new Error('Expected the table');
			expect(box.rows[1]?.cells[0]).toHaveLength(1);
			expect(box.rows[1]?.heightPx).toBeCloseTo(36, 6);
		},
	);

	it('keeps the authored spacing of a blank, visible neighboring cell in a minimum-height row', async () => {
		const empty = '<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr></w:p>';
		const rows =
			tr(tc(p('merged'), '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
			tr(tc('<w:p/>', '<w:vMerge/>') + tc(empty), '<w:trHeight w:val="20"/>');
		const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
		const { model } = await loadDocx(await packProbe(xml, undefined, 15, false));
		const box = layoutDocumentModel(model, measurer).pages[0]?.columns[0]?.blocks[0];
		if (box?.kind !== 'table') throw new Error('Expected the table');
		expect(box.rows[1]?.cells[0]).toEqual([]);
		expect(box.rows[1]?.cells[1]).toHaveLength(1);
		expect(box.rows[1]?.heightPx).toBeCloseTo(36, 6);
	});

	it('keeps a row with a continuing cell on its page before text and a break-only paragraph', async () => {
		// Word 16, mode 15, A4 page with 1134-twip margins (971 px of text height): 46 lines, a table
		// whose last row continues a merge with 20 px of space after in that cell, 46 lines and a
		// break-only paragraph. Word keeps the row on page 1 and the break line on page 2, so the
		// text after the break starts page 3; a row grown by the hidden paragraph moves to page 2
		// and leaves no room there for the break line.
		const after = `<w:p><w:pPr><w:spacing w:before="0" w:after="300"/></w:pPr></w:p>`;
		const lines = (prefix: string) =>
			Array.from({ length: 46 }, (_, i) => p(`${prefix}${i}`)).join('');
		const rows =
			tr(tc(p('m'), '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
			tr(tc(after, '<w:vMerge/>') + tc(p('b')));
		const xml =
			lines('f') +
			`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>` +
			lines('t') +
			'<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
			p('Next');
		const sect =
			'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>';
		const { model } = await loadDocx(await packProbe(xml, sect, 15, false));
		const pages = layoutDocumentModel(model, measurer).pages.map((page) =>
			page.columns.flatMap((column) => column.blocks.map((block) => block.kind)),
		);
		expect(pages.map((kinds) => kinds.includes('table'))).toEqual([true, false, false]);
		expect(pages[2]).toEqual(['paragraph']);
	});

	it('leaves rows alone when the merged text fits the rows it covers', async () => {
		const [table] = await tables(2);
		expect(table!.rows.map((row) => row.heightPx)).toEqual([20, 20, 20]);
	});

	it('grows only the last spanned row for taller merged text', async () => {
		const [table] = await tables(5);
		// Five lines (100 px) over two rows of one line each: the first keeps its own height.
		expect(table!.rows.map((row) => row.heightPx)).toEqual([20, 80, 20]);
		expect(table!.heightPx).toBe(120);
	});

	it('keeps a locally valid vertical merge when another row is shorter than the grid', async () => {
		const [page] = await tableDocument(5, [''], '', true);
		const table = page?.[0];
		expect(table?.rows.map((row) => row.heightPx)).toEqual([20, 80, 20]);
		expect(table?.rows[0]?.geometry?.[0]?.mergeRows).toBe(2);
	});

	it('keeps a whole table with a vertical merge at its floating anchor', async () => {
		const [table] = await tables(5, [
			'<w:tblpPr w:horzAnchor="text" w:vertAnchor="text" w:tblpX="1200" w:tblpY="900"/>',
		]);
		expect(table).toMatchObject({ xPx: 80, yPx: 60, heightPx: 120, floating: {} });
		expect(table?.rows.map((row) => row.heightPx)).toEqual([20, 80, 20]);
		expect(table?.rows[0]?.geometry?.[0]?.mergeRows).toBe(2);
	});

	it('keeps disjoint floats alongside one another and moves a float that would overlap', async () => {
		const anchor = (x: number) =>
			`<w:tblpPr w:horzAnchor="text" w:vertAnchor="text" w:tblpX="${x}"/>`;
		const floats = await tables(5, [
			anchor(0) + '<w:tblOverlap w:val="never"/>',
			anchor(5000),
			anchor(0),
		]);
		expect(floats.map(({ xPx, yPx }) => [Math.round(xPx ?? 0), yPx])).toEqual([
			[0, 0],
			[333, 0],
			[0, 120],
		]);
	});

	it('shares a continuation page between side-by-side floating tables with merges', async () => {
		const anchor = (x: number) =>
			`<w:tblpPr w:horzAnchor="text" w:vertAnchor="text" w:tblpX="${x}"/><w:tblOverlap w:val="never"/>`;
		const pages = await tableDocument(
			2,
			[anchor(0), anchor(5000)],
			'<w:pgSz w:w="12000" w:h="675"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/>',
		);
		expect(
			pages.map((blocks) =>
				blocks.map(({ xPx, yPx, rows, floating }) => ({
					x: Math.round(xPx ?? 0),
					y: yPx,
					rows: rows.length,
					floating: Boolean(floating),
				})),
			),
		).toEqual([
			[{ x: 0, y: 0, rows: 2, floating: true }],
			[
				{ x: 0, y: 0, rows: 1, floating: true },
				{ x: 333, y: 0, rows: 2, floating: true },
			],
			[{ x: 333, y: 0, rows: 1, floating: true }],
		]);
	});

	it('grows the nearest spanned row above a last row of exact height', async () => {
		// Five 20 px lines of merged text over a 20 px row and a row fixed at 20 px: the exact row cannot grow,
		// so the first row takes the other 80 px.
		const merged = ['m0', 'm1', 'm2', 'm3', 'm4'].map(p).join('');
		const rows =
			tr(tc(merged, '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
			tr(tc('<w:p/>', '<w:vMerge/>') + tc(p('b')), '<w:trHeight w:val="300" w:hRule="exact"/>') +
			tr(tc(p('c')) + tc(p('d')));
		const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
		const { model } = await loadDocx(await packProbe(xml, undefined, 15, false));
		const box = layoutDocumentModel(model, measurer).pages[0]?.columns[0]?.blocks[0];
		if (box?.kind !== 'table') throw new Error('Expected the table');
		expect(box.rows.map((row) => row.heightPx)).toEqual([80, 20, 20]);
	});

	it('skips every exact row below the first when the merge is taller than its rows', async () => {
		const merged = ['m0', 'm1', 'm2', 'm3', 'm4', 'm5'].map(p).join('');
		const exact = '<w:trHeight w:val="300" w:hRule="exact"/>';
		const rows =
			tr(tc(merged, '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
			tr(tc('<w:p/>', '<w:vMerge/>') + tc(p('b')), exact) +
			tr(tc('<w:p/>', '<w:vMerge/>') + tc(p('c')), exact) +
			tr(tc(p('d')) + tc(p('e')));
		const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
		const { model } = await loadDocx(await packProbe(xml, undefined, 15, false));
		const box = layoutDocumentModel(model, measurer).pages[0]?.columns[0]?.blocks[0];
		if (box?.kind !== 'table') throw new Error('Expected the table');
		expect(box.rows.map((row) => row.heightPx)).toEqual([80, 20, 20, 20]);
	});

	it('keeps a merge that cannot fit the page in its first row, split across pages', async () => {
		const fragments = await tables(120);
		expect(fragments.length).toBeGreaterThan(1);
		const lines = fragments.flatMap((table) =>
			table.rows.flatMap((row) => row.cells[0]!.flatMap((box) => box.lines)),
		);
		expect(lines.length).toBeGreaterThanOrEqual(120);
	});
});
