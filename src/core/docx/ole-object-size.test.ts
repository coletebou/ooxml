// An embedded OLE object (`w:object`) is drawn at the size of its preview shape: the `width` and
// `height` of its `v:shape` style, in whatever unit the style gives, else the size Word saved on the
// object in twips. The reader marks every such picture, a legacy `.bin` object (no package payload)
// included.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import type { Paragraph } from './model';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
	'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const object = (style: string, progId = 'Equation.3') =>
	'<w:object w:dxaOrig="2880" w:dyaOrig="1440">' +
	`<v:shape id="_x0000_i1025" type="#_x0000_t75" style="${style}" o:ole="">` +
	'<v:imagedata r:id="rId9" o:title=""/></v:shape>' +
	`<o:OLEObject Type="Embed" ProgID="${progId}" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1" r:id="rId10"/>` +
	'</w:object>';

async function imageOf(markup: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
			'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
			'<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
			'<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>' +
			'<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>' +
			'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' +
			'<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>' +
			'<Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/Sheet1.xlsx"/>' +
			'</Relationships>',
	);
	zip.file('word/media/image1.png', new Uint8Array([137, 80, 78, 71]));
	zip.file('word/embeddings/oleObject1.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]));
	zip.file('word/embeddings/Sheet1.xlsx', new Uint8Array([0x50, 0x4b, 3, 4]));
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p><w:r>${markup}</w:r></w:p>` +
			'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return (model.blocks[0] as Paragraph).runs[0]!.image!;
}

describe('the size of an embedded OLE object', () => {
	it('reads the shape size in points', async () => {
		expect(await imageOf(object('width:72pt;height:36pt'))).toMatchObject({
			widthPx: 96,
			heightPx: 48,
		});
	});

	it('reads the shape size in inches and metric units, not the size saved in twips', async () => {
		expect(await imageOf(object('width:1in;height:.5in'))).toMatchObject({
			widthPx: 96,
			heightPx: 48,
		});
		expect(await imageOf(object('width:2.54cm;height:12.7mm'))).toMatchObject({
			widthPx: 96,
			heightPx: 48,
		});
	});

	it('takes the size saved in twips for a style that gives no length', async () => {
		// A bare number is a coordinate in the shape's own space, not a length.
		for (const style of ['width:96;height:48', 'width:1.2.3pt;height:-5pt', 'color:red'])
			expect(await imageOf(object(style))).toMatchObject({ widthPx: 192, heightPx: 96 });
	});
});

describe('the picture of an embedded OLE object is marked', () => {
	it('for a legacy .bin object, which has no package payload', async () => {
		const image = await imageOf(object('width:72pt;height:36pt'));
		expect(image.embeddedObject).toBe(true);
		expect(image.payload).toBeUndefined();
	});

	it('for an object that is an Office package, which has one', async () => {
		const markup = object('width:72pt;height:36pt', 'Excel.Sheet.12').replace(
			'r:id="rId10"/>',
			'r:id="rId11"/>',
		);
		const image = await imageOf(markup);
		expect(image.embeddedObject).toBe(true);
		expect(image.payload).toMatchObject({ kind: 'officePackage' });
	});

	it('not for a plain picture', async () => {
		const picture =
			'<w:pict><v:shape id="_x0000_s2001" type="#_x0000_t75" style="width:72pt;height:36pt"><v:imagedata r:id="rId9" o:title=""/></v:shape></w:pict>';
		expect((await imageOf(picture)).embeddedObject).toBeUndefined();
	});
});
