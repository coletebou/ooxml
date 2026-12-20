// Word fills a vertically merged table cell, all of it, with the fill of the cell that starts the merge,
// resolved for that cell's own row: a table style's first-row fill covers the whole merge; an explicit fill on
// the first cell covers it and the continuation cells' own fills never show; with no fill on the first cell the
// merge is unfilled; a merge that starts in a banded row takes that band's fill throughout. Each part used to
// take its own row's formatting, so a merged heading cell showed a coloured top over grey or white parts.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import type { LayoutBlock } from './input';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const styles = `<w:styles xmlns:w="${ns}"><w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr><w:tblStylePr w:type="firstRow"><w:tblPr/><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="FFD966"/></w:tcPr></w:tblStylePr><w:tblStylePr w:type="band1Horz"><w:tblPr/><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="C0C0C0"/></w:tcPr></w:tblStylePr></w:style></w:styles>`;
const shd = (fill?: string) =>
	fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : '';

/** A 3-column, 4-row table whose column 0 is merged over rows `start` to `start + 2`. */
function table(styled: boolean, first?: string, rest?: string, start = 0): string {
	const rows = [0, 1, 2, 3]
		.map((k) => {
			const cells = [0, 1, 2]
				.map((c) => {
					const merged = c === 0 && k >= start && k <= start + 2;
					const pr = merged
						? (k === start ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>') +
							shd(k === start ? first : rest)
						: '';
					return `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr><w:p><w:r><w:t>r${k}c${c}</w:t></w:r></w:p></w:tc>`;
				})
				.join('');
			return `<w:tr>${cells}</w:tr>`;
		})
		.join('');
	const tblPr = styled
		? '<w:tblStyle w:val="Grid"/><w:tblLook w:val="0420" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
		: '';
	return `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
}

/** The fill of every cell, row by row, as the layout input carries it. */
async function fills(tbl: string): Promise<(string | undefined)[][]> {
	const zip = new JSZip();
	zip.file('word/styles.xml', styles);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${tbl}<w:p/><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const block = adaptDocumentModel(model).sections[0]!.blocks.find(
		(candidate): candidate is Extract<LayoutBlock, { kind: 'table' }> => candidate.kind === 'table',
	)!;
	return block.rows.map((row) => row.cells.map((cell) => cell.shading?.toUpperCase()));
}

const column = (rows: (string | undefined)[][], index: number) => rows.map((row) => row[index]);

describe('a vertically merged cell takes the fill of the cell that starts it', () => {
	it("fills the whole merge with the table style's first-row fill", async () => {
		const rows = await fills(table(true));
		expect(column(rows, 0).slice(0, 3)).toEqual(['#FFD966', '#FFD966', '#FFD966']);
		// Cells outside the merge keep their own row's fill.
		expect(column(rows, 1)).toEqual(['#FFD966', '#C0C0C0', undefined, '#C0C0C0']);
		expect(rows[3]![0]).toBe('#C0C0C0');
	});

	it("fills the whole merge with the first cell's own fill, ignoring the continuations' own", async () => {
		expect(column(await fills(table(false, 'FFFF00', '00FF00')), 0)).toEqual([
			'#FFFF00',
			'#FFFF00',
			'#FFFF00',
			undefined,
		]);
	});

	it('leaves the merge unfilled when the first cell sets no fill, whatever the continuations set', async () => {
		expect(column(await fills(table(false, undefined, '00FF00')), 0)).toEqual([
			undefined,
			undefined,
			undefined,
			undefined,
		]);
	});

	it("carries the first cell's fill into continuations that set none", async () => {
		expect(column(await fills(table(false, 'FFFF00')), 0)).toEqual([
			'#FFFF00',
			'#FFFF00',
			'#FFFF00',
			undefined,
		]);
	});

	it('takes the band fill of the row the merge starts in', async () => {
		expect(column(await fills(table(true, undefined, undefined, 1)), 0)).toEqual([
			'#FFD966',
			'#C0C0C0',
			'#C0C0C0',
			'#C0C0C0',
		]);
	});
});
