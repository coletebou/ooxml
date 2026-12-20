// @vitest-environment jsdom
// Word paints a run's shading behind an inline picture in that run, over the object's whole box, the
// room its wp:effectExtent keeps around it included: a 200 x 40 pt picture with an effect extent of
// 18 pt above and 12 pt below, in a shaded run, is shaded from 18 pt above to 12 pt below it.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from 'ooxml-core/docx';
import { layoutDocumentModel } from 'ooxml-core/docx/layout';
import { renderPrintLayout } from './print-layout';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU = 12700;
const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);
const measurer = { widthOf: (text: string) => text.length * 7, lineHeightOf: () => 20 };

function inlinePicture(id: number, effect: string, rot = '') {
	return (
		`<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">` +
		`<wp:extent cx="${200 * EMU}" cy="${40 * EMU}"/>${effect}<wp:docPr id="${id}" name="p${id}"/>` +
		`<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
		`<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="p${id}.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
		`<pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
		`<pic:spPr><a:xfrm${rot}><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${40 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
		`</a:graphicData></a:graphic></wp:inline></w:drawing>`
	);
}

async function render(shaded: boolean, effect: string, rot = '') {
	const shd = shaded ? '<w:rPr><w:shd w:val="clear" w:color="auto" w:fill="FFEE00"/></w:rPr>' : '';
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>',
	);
	zip.file('word/media/p.png', PNG);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p><w:r><w:t>Above</w:t></w:r></w:p><w:p><w:r>${shd}${inlinePicture(1, effect, rot)}</w:r></w:p><w:p><w:r><w:t>Below</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const element = renderPrintLayout(layoutDocumentModel(model, measurer), () => undefined).element;
	const picture = element.querySelector<HTMLElement>('.dve-print-picture');
	const shading = element.querySelector<HTMLElement>('.dve-print-object-shading');
	return { picture, shading };
}

const px = (value: string | undefined) => Math.round(Number.parseFloat(value ?? 'NaN') * 100) / 100;

describe('run shading behind an inline picture', () => {
	it('shades the picture and its effect extent', async () => {
		const { picture, shading } = await render(
			true,
			`<wp:effectExtent l="0" t="${18 * EMU}" r="0" b="${12 * EMU}"/>`,
		);
		expect(picture).not.toBeNull();
		expect(shading).not.toBeNull();
		expect(shading!.style.backgroundColor).toMatch(/#ffee00|rgb\(255, 238, 0\)/iu);
		// 200 x 40 pt is 266.67 x 53.33 px (a drawing's extent is read exactly); the effect extent adds
		// 24 px above and 16 px below.
		expect(px(shading!.style.width)).toBeCloseTo(266.67, 2);
		expect(px(picture!.style.width)).toBeCloseTo(266.67, 2);
		expect(px(shading!.style.height)).toBeCloseTo(53.33 + 24 + 16, 2);
		expect(px(shading!.style.top) + 24).toBeCloseTo(px(picture!.style.top), 1);
		expect(px(shading!.style.left)).toBeCloseTo(px(picture!.style.left), 1);
	});

	it('shades the picture box alone when there is no effect extent', async () => {
		const { picture, shading } = await render(true, '');
		expect(shading).not.toBeNull();
		expect(px(shading!.style.height)).toBeCloseTo(53.33, 2);
		expect(px(shading!.style.top)).toBeCloseTo(px(picture!.style.top), 1);
	});

	it('draws no shading behind a picture in an unshaded run', async () => {
		const { picture, shading } = await render(
			false,
			`<wp:effectExtent l="0" t="${18 * EMU}" r="0" b="${12 * EMU}"/>`,
		);
		expect(picture).not.toBeNull();
		expect(shading).toBeNull();
	});

	it('shades a picture turned a quarter by its sideways box', async () => {
		const { picture, shading } = await render(
			true,
			`<wp:effectExtent l="0" t="${18 * EMU}" r="0" b="${12 * EMU}"/>`,
			' rot="5400000"',
		);
		expect(shading).not.toBeNull();
		// The 266.67 x 53.33 px picture is laid out as 53.33 wide and 266.67 high, plus the 24 and 16 px.
		expect(px(shading!.style.width)).toBeCloseTo(53.33, 2);
		expect(px(shading!.style.height)).toBeCloseTo(266.67 + 24 + 16, 2);
		expect(picture).not.toBeNull();
	});
});
