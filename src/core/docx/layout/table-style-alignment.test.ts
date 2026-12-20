// A table that sets no alignment of its own takes it from its table style (its `w:tblPr/w:jc`, else its
// `w:trPr/w:jc`, through `basedOn`, or the default table style when the table names none), and an indent the same
// way. The tables are 4000 twips wide with one cell each, in a 9360-twip text column.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, saveDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const SECT =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const MAR =
	'<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>';
const style = (
	id: string,
	tblPr: string,
	trPr = '',
	basedOn: string | null = 'TableNormal',
	isDefault = false,
) =>
	`<w:style w:type="table"${isDefault ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${id}"/>` +
	(basedOn ? `<w:basedOn w:val="${basedOn}"/>` : '') +
	`<w:tblPr>${tblPr}</w:tblPr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}</w:style>`;
const styles = (normal: string, extra = '') =>
	`<w:styles xmlns:w="${ns}">` +
	style('TableNormal', `<w:tblInd w:w="0" w:type="dxa"/>${normal}${MAR}`, '', null, true) +
	extra +
	'</w:styles>';
const ALIGNED_STYLES =
	style('C', '<w:jc w:val="center"/>') +
	style('RParent', '<w:jc w:val="right"/>') +
	style('RChild', '', '', 'RParent') +
	style('RowC', '', '<w:jc w:val="center"/>') +
	style('CInd', '<w:jc w:val="center"/><w:tblInd w:w="720" w:type="dxa"/>') +
	style('Ind', '<w:tblInd w:w="720" w:type="dxa"/>');
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (name: string, styleId?: string, own = '') =>
	p(name) +
	`<w:tbl><w:tblPr>${styleId ? `<w:tblStyle w:val="${styleId}"/>` : ''}<w:tblW w:w="4000" w:type="dxa"/>${own}<w:tblLayout w:type="fixed"/></w:tblPr>` +
	`<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(`${name} cell`)}</w:tc></w:tr></w:tbl>`;

const CONTENT_TYPES =
	'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>';
const RELS =
	'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC_RELS =
	'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>';

async function packageOf(stylesXml: string, body: string) {
	const zip = new JSZip();
	zip.file('[Content_Types].xml', CONTENT_TYPES);
	zip.file('_rels/.rels', RELS);
	zip.file('word/_rels/document.xml.rels', DOC_RELS);
	zip.file('word/styles.xml', stylesXml);
	// Compatibility mode 15: an earlier mode moves a table left to line its first cell's text up with the margin.
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${ns}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}${p('After')}${SECT}</w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Each table's offset from the column's left edge, in points, in document order. */
async function offsetsPt(bytes: Uint8Array): Promise<number[]> {
	const { model } = await loadDocx(bytes);
	const result = layoutDocumentModel(model, measurer);
	return result.pages
		.flatMap((page) => page.columns.flatMap((column) => column.blocks))
		.filter((block): block is LayoutTableBox => block.kind === 'table')
		.map((box) => Math.round((box.xPx ?? 0) * 0.75 * 10) / 10);
}

// The column is 468 pt wide and the table 200 pt: centred it starts 134 pt in, right-aligned 268 pt in.
const CENTRE = 134;
const RIGHT = 268;

describe('a table takes its alignment and indent from its table style', () => {
	it("takes the style's alignment through basedOn and row properties; the table's own jc wins; centring beats any indent", async () => {
		const body =
			table('Centred', 'C') +
			table('Right through basedOn', 'RChild') +
			table('Own left', 'C', '<w:jc w:val="left"/>') +
			table('Row properties', 'RowC') +
			table('Centred with indent', 'CInd') +
			table('Indent only', 'Ind') +
			table('Own indent', 'C', '<w:tblInd w:w="1440" w:type="dxa"/>');
		expect(await offsetsPt(await packageOf(styles('', ALIGNED_STYLES), body))).toEqual([
			CENTRE,
			RIGHT,
			0,
			CENTRE,
			CENTRE,
			36,
			CENTRE,
		]);
	});

	it("takes the default table style's alignment when the table names no style", async () => {
		expect(
			await offsetsPt(await packageOf(styles('<w:jc w:val="center"/>'), table('Unstyled'))),
		).toEqual([CENTRE]);
	});

	it("reads a right-to-left table's style start as right and end as left", async () => {
		const sty = style('REnd', '<w:jc w:val="end"/>') + style('RStart', '<w:jc w:val="start"/>');
		const body =
			table('End', 'REnd', '<w:bidiVisual/>') +
			table('Start', 'RStart', '<w:bidiVisual/>') +
			table('Left to right', 'REnd');
		expect(await offsetsPt(await packageOf(styles('', sty), body))).toEqual([0, RIGHT, RIGHT]);
	});

	it("takes the default table style's alignment when the named style is not defined", async () => {
		expect(
			await offsetsPt(
				await packageOf(styles('<w:jc w:val="center"/>'), table('Missing', 'Missing')),
			),
		).toEqual([CENTRE]);
	});

	it("lets a style's row properties jc win over its table properties jc", async () => {
		const sty = style('Both', '<w:jc w:val="right"/>', '<w:jc w:val="center"/>');
		expect(await offsetsPt(await packageOf(styles('', sty), table('Both', 'Both')))).toEqual([
			CENTRE,
		]);
	});

	it('leaves a table with no table style and no alignment at the margin', async () => {
		expect(await offsetsPt(await packageOf(styles(''), table('Plain')))).toEqual([0]);
	});

	it('saves no w:jc or w:tblInd the table did not have', async () => {
		const { model } = await loadDocx(
			await packageOf(styles('', ALIGNED_STYLES), table('Centred', 'C') + table('Indent', 'Ind')),
		);
		const xml = await (
			await JSZip.loadAsync(await saveDocx(model))
		)
			.file('word/document.xml')!
			.async('string');
		const tblPrs = [...xml.matchAll(/<w:tblPr>(.*?)<\/w:tblPr>/g)].map((match) => match[1]!);
		expect(tblPrs).toHaveLength(2);
		for (const tblPr of tblPrs) {
			expect(tblPr).not.toContain('<w:jc');
			expect(tblPr).not.toContain('<w:tblInd');
		}
	});
});
