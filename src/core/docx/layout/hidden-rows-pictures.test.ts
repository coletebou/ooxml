// Word leaves out a table row marked hidden (`w:trPr/w:hidden`) when everything in it is hidden text,
// and it neither draws nor wraps text around a picture in hidden text.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { adaptDocumentModel } from './adapter';
import type { LayoutBlock } from './input';
import { loadDocx } from '../index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS =
	`xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
// A 1 by 1 pixel PNG.
const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYPgPAAEDAQAIicLsAAAAAElFTkSuQmCC',
	),
	(c) => c.charCodeAt(0),
);
const graphic =
	'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
	'<pic:nvPicPr><pic:cNvPr id="1" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
	'<pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
	'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
	'</pic:pic></a:graphicData></a:graphic>';
const inline = `<w:drawing><wp:inline><wp:extent cx="1828800" cy="457200"/><wp:docPr id="1" name="Picture 1"/>${graphic}</wp:inline></w:drawing>`;
const anchor =
	'<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" ' +
	'locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
	'<wp:positionH relativeFrom="margin"><wp:posOffset>914400</wp:posOffset></wp:positionH>' +
	'<wp:positionV relativeFrom="paragraph"><wp:posOffset>914400</wp:posOffset></wp:positionV>' +
	'<wp:extent cx="1828800" cy="457200"/><wp:wrapSquare wrapText="bothSides"/>' +
	`<wp:docPr id="2" name="Picture 2"/>${graphic}</wp:anchor></w:drawing>`;
const VANISH = '<w:rPr><w:vanish/></w:rPr>';
const p = (body: string, ppr = '') => `<w:p><w:pPr>${ppr}</w:pPr>${body}</w:p>`;
const r = (text: string, rpr = '') => `<w:r>${rpr}<w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A paragraph whose text and mark are hidden text. */
const hiddenPara = (text: string) => p(r(text, VANISH), VANISH);
const tr = (content: string, trPr = '') =>
	`<w:tr><w:trPr>${trPr}</w:trPr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const tbl = (...rows: string[]) =>
	'<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
	`<w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const HIDDEN_ROW = '<w:hidden/>';

async function load(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${body}<w:p/><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
			'<w:style w:type="paragraph" w:customStyle="1" w:styleId="HiddenNote"><w:name w:val="Hidden Note"/><w:basedOn w:val="Normal"/>' +
			'<w:rPr><w:vanish/></w:rPr></w:style></w:styles>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
			'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' +
			'</Relationships>',
	);
	zip.file('word/media/image1.png', PNG);
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
			'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
			'<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
			'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
			'<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

type Model = Awaited<ReturnType<typeof load>>['model'];
const blocks = (model: Model) => adaptDocumentModel(model).sections[0]!.blocks;
const tables = (model: Model) =>
	blocks(model).filter((b): b is Extract<LayoutBlock, { kind: 'table' }> => b.kind === 'table');
/** Each laid-out row's text, its cells joined. */
const rowTexts = (model: Model) =>
	tables(model)[0]!.rows.map((row) =>
		row.cells
			.map((cell) =>
				cell.paragraphs.map((para) => para.runs.map((run) => run.text).join('')).join('|'),
			)
			.join(' '),
	);
const paragraphs = (model: Model) =>
	blocks(model).filter(
		(b): b is Extract<LayoutBlock, { kind: 'paragraph' }> => b.kind === 'paragraph',
	);
const objects = (model: Model) =>
	paragraphs(model).flatMap((para) => para.runs.filter((run) => run.object));
const cellObjects = (model: Model) =>
	tables(model).flatMap((t) =>
		t.rows.flatMap((row) =>
			row.cells.flatMap((cell) =>
				cell.paragraphs.flatMap((para) => para.runs.filter((run) => run.object)),
			),
		),
	);

describe('hidden rows and hidden pictures', () => {
	it('a row marked hidden whose paragraph style hides its picture takes no room, its height ignored', async () => {
		const { model } = await load(
			tbl(
				tr(p(r('Row 1'))),
				tr(
					p(`<w:r>${inline}</w:r>`, '<w:pStyle w:val="HiddenNote"/>'),
					`<w:trHeight w:val="1440"/>${HIDDEN_ROW}`,
				),
				tr(p(r('Row 3'))),
			),
		);
		expect(rowTexts(model)).toEqual(['Row 1', 'Row 3']);
	});

	it('a row marked hidden whose text and paragraph marks are hidden text takes no room', async () => {
		const { model } = await load(
			tbl(tr(p(r('Row 1'))), tr(hiddenPara('a') + hiddenPara('b'), HIDDEN_ROW), tr(p(r('Row 3')))),
		);
		expect(rowTexts(model)).toEqual(['Row 1', 'Row 3']);
	});

	it('a row marked hidden with visible text is shown, its height kept', async () => {
		const { model } = await load(
			tbl(
				tr(p(r('Row 1'))),
				tr(p(r('Row 2')), `<w:trHeight w:val="1440"/>${HIDDEN_ROW}`),
				tr(p(r('Row 3'))),
			),
		);
		expect(rowTexts(model)).toEqual(['Row 1', 'Row 2', 'Row 3']);
		expect(tables(model)[0]!.rows[1]!.heightPx).toBe(96);
	});

	it('a row marked hidden whose text is hidden but whose paragraph mark is not is shown', async () => {
		const { model } = await load(
			tbl(tr(p(r('Row 1'))), tr(p(r('hidden', VANISH)), HIDDEN_ROW), tr(p(r('Row 3')))),
		);
		expect(rowTexts(model)).toHaveLength(3);
	});

	it('a row of hidden text that is not marked hidden keeps its room', async () => {
		const { model } = await load(
			tbl(tr(p(r('Row 1'))), tr(hiddenPara('hidden'), '<w:trHeight w:val="1440"/>')),
		);
		expect(rowTexts(model)).toHaveLength(2);
		expect(tables(model)[0]!.rows[1]!.heightPx).toBe(96);
	});

	it('a hidden element switched off leaves the row in place', async () => {
		const { model } = await load(
			tbl(tr(p(r('Row 1'))), tr(hiddenPara('a'), '<w:hidden w:val="0"/>'), tr(p(r('Row 3')))),
		);
		expect(rowTexts(model)).toHaveLength(3);
	});

	it('a table whose rows are all hidden like that takes no room', async () => {
		const { model } = await load(
			`${p(r('Before'))}${tbl(tr(hiddenPara('a'), HIDDEN_ROW))}${p(r('After'))}`,
		);
		expect(tables(model)).toHaveLength(0);
		expect(paragraphs(model).map((para) => para.runs.map((run) => run.text).join(''))).toContain(
			'After',
		);
	});

	it('a hidden row in a vertical merge stays, so the merge keeps its rows', async () => {
		const merged = (content: string, merge: string, trPr = '') =>
			`<w:tr><w:trPr>${trPr}</w:trPr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/><w:vMerge${merge}/></w:tcPr>${content}</w:tc></w:tr>`;
		const { model } = await load(
			tbl(
				merged(p(r('Row 1')), ' w:val="restart"'),
				merged(hiddenPara(''), '', HIDDEN_ROW),
				tr(p(r('Row 3'))),
			),
		);
		expect(tables(model)[0]!.rows).toHaveLength(3);
	});

	it('an inline picture in a hidden run is not drawn, in the body and in a cell', async () => {
		const { model } = await load(
			`${p(`<w:r>${VANISH}${inline}</w:r>`)}${p(`<w:r>${inline}</w:r>`)}` +
				tbl(tr(p(`<w:r>${VANISH}${inline}</w:r>`) + p(r('text'))), tr(p(`<w:r>${inline}</w:r>`))),
		);
		expect(objects(model)).toHaveLength(1);
		expect(cellObjects(model)).toHaveLength(1);
	});

	it('a floating picture in a hidden run is neither drawn nor wrapped around', async () => {
		const { model } = await load(
			`${p(`<w:r>${VANISH}${anchor}</w:r>${r('beside')}`)}${p(`<w:r>${anchor}</w:r>${r('beside')}`)}`,
		);
		expect(
			paragraphs(model)
				.map((para) => para.floats?.length ?? 0)
				.slice(0, 2),
		).toEqual([0, 1]);
	});

	it('a visible float after a hidden one keeps its run-order index, so the editor finds its own picture', async () => {
		const { model } = await load(
			p(`<w:r>${VANISH}${anchor}</w:r><w:r>${anchor}</w:r>${r('beside')}`),
		);
		expect(paragraphs(model)[0]!.floats?.map((float) => float.index)).toEqual([1]);
	});
});
