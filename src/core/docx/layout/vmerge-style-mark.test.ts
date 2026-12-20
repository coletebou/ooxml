// A form whose label columns are vertical merges. The merged cells' continuing paragraphs are empty marks that
// name only a style (4 pt before and after), the rows ask for a minimum height, and the cells beside them carry
// their own top and bottom margins. Word draws each row as tall as those cells alone: a continuing mark that
// names only its style is not counted. A continuing mark with spacing of its own, or set in a larger size, is
// still counted.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = {
	widthOf: (text) => [...text].length * 5,
	lineHeightOf: (font) => font.sizePx * 1.15,
};
const margins =
	'<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
async function load(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${ns}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="LabelText"><w:name w:val="Label Text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="80" w:after="80"/></w:pPr></w:style></w:styles>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${ns}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

const text = (value: string) =>
	`<w:p><w:pPr><w:pStyle w:val="LabelText"/><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>${value}</w:t></w:r></w:p>`;
const padded =
	'<w:tcMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/></w:tcMar>';
const cell = (value: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${padded}</w:tcPr>${text(value)}</w:tc>`;
const merged = (kind: 'restart' | 'continue', mark: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${kind === 'restart' ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>'}</w:tcPr>${mark}</w:tc>`;
const row = (...cells: string[]) =>
	`<w:tr><w:trPr><w:trHeight w:val="200"/></w:trPr>${cells.join('')}</w:tr>`;
const grid = '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid>';
const styled = '<w:p><w:pPr><w:pStyle w:val="LabelText"/></w:pPr></w:p>';
const formatted =
	'<w:p><w:pPr><w:pStyle w:val="LabelText"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:lang w:val="en-US"/></w:rPr></w:pPr></w:p>';
const large =
	'<w:p><w:pPr><w:pStyle w:val="LabelText"/><w:rPr><w:sz w:val="72"/></w:rPr></w:pPr></w:p>';
const spaced =
	'<w:p><w:pPr><w:pStyle w:val="LabelText"/><w:spacing w:before="160" w:after="160"/></w:pPr></w:p>';

async function rowHeights(mark: string): Promise<number[]> {
	const rows = [
		row(merged('restart', styled), cell('one')),
		row(merged('continue', mark), cell('two')),
		row(merged('continue', mark), cell('three')),
	].join('');
	const body = `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>${grid}${rows}</w:tbl><w:sectPr><w:pgSz w:w="12240" w:h="15840"/>${margins}</w:sectPr>`;
	const result = layoutDocument(adaptDocumentModel(await load(body)), measurer);
	const box = result.pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	return box.rows.map((r) => r.heightPx);
}

// One 10 pt line plus the cell's margins above and below, nothing from the merged column.
const own = 10 * (96 / 72) * 1.15 + 2 * 100 * (96 / 1440);

describe('a vertical merge continuing through minimum-height rows', () => {
	it('does not size a row with a continuing mark that names only its style', async () => {
		const [, second, third] = await rowHeights(styled);
		expect(second).toBeCloseTo(own, 1);
		expect(third).toBeCloseTo(own, 1);
	});

	it('does not size a row with a mark whose own formatting leaves its line alone', async () => {
		const [, second] = await rowHeights(formatted);
		expect(second).toBeCloseTo(own, 1);
	});

	it('still counts a continuing mark set in a large size', async () => {
		const [, second] = await rowHeights(large);
		expect(second).toBeGreaterThan(own + 5);
	});

	it('still counts a continuing mark with spacing of its own', async () => {
		const [, second] = await rowHeights(spaced);
		expect(second).toBeGreaterThan(own + 5);
	});
});
