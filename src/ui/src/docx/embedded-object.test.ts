// @vitest-environment jsdom
// Every picture read from a `w:object` (an embedded OLE object) is marked, a legacy `.bin` object too,
// which carries no `payload`. Without the mark such an object's picture node looks like any picture:
// a double-click opens the picture editor and picture formatting and cropping apply to it, though the
// writer keeps the object's run as it was read. The marker survives the editor round trip (an inline
// object's key for key in the parser's order), and the editor's picture gates leave it alone.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, type Paragraph } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { isObjectDrawing } from './embedded-object';
import { docToModel, modelToDoc } from './model-adapter';
import { isPictureNode } from './picture-format-commands';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
	'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const INLINE = 'width:72pt;height:36pt';
const FLOATING = 'position:absolute;margin-left:10pt;margin-top:5pt;width:72pt;height:36pt';
const object = (imageId: string, objectId: string, progId: string, style = INLINE) =>
	'<w:object w:dxaOrig="1440" w:dyaOrig="720">' +
	`<v:shape id="ole_${imageId}" type="#_x0000_t75" style="${style}" o:ole="">` +
	`<v:imagedata r:id="${imageId}" o:title=""/></v:shape>` +
	`<o:OLEObject Type="Embed" ProgID="${progId}" ShapeID="ole_${imageId}" DrawAspect="Content" ObjectID="_${objectId}" r:id="${objectId}"/>` +
	'</w:object>';

/**
 * One paragraph each: a legacy .bin object (Equation 3.0), an OOXML package object (an Excel sheet), a plain picture
 * and a floating legacy .bin object (a Visio drawing).
 */
async function open() {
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
			`<Relationship Id="rId9" Type="${IMAGE_REL}" Target="media/image1.png"/>` +
			'<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>' +
			`<Relationship Id="rId11" Type="${IMAGE_REL}" Target="media/image2.png"/>` +
			'<Relationship Id="rId12" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/Sheet1.xlsx"/>' +
			`<Relationship Id="rId13" Type="${IMAGE_REL}" Target="media/image3.png"/>` +
			`<Relationship Id="rId14" Type="${IMAGE_REL}" Target="media/image4.png"/>` +
			'<Relationship Id="rId15" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject2.bin"/>' +
			'</Relationships>',
	);
	for (const n of [1, 2, 3, 4])
		zip.file(`word/media/image${n}.png`, new Uint8Array([137, 80, 78, 71]));
	zip.file('word/embeddings/oleObject1.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]));
	zip.file('word/embeddings/oleObject2.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]));
	zip.file('word/embeddings/Sheet1.xlsx', new Uint8Array([0x50, 0x4b, 3, 4]));
	const picture =
		'<w:pict><v:shape id="_x0000_s2001" type="#_x0000_t75" style="width:72pt;height:36pt"><v:imagedata r:id="rId13" o:title=""/></v:shape></w:pict>';
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>` +
			`<w:p><w:r><w:t>Equation </w:t></w:r><w:r>${object('rId9', 'rId10', 'Equation.3')}</w:r></w:p>` +
			`<w:p><w:r><w:t>Sheet </w:t></w:r><w:r>${object('rId11', 'rId12', 'Excel.Sheet.12')}</w:r></w:p>` +
			`<w:p><w:r><w:t>Picture </w:t></w:r><w:r>${picture}</w:r></w:p>` +
			`<w:p><w:r><w:t>Drawing </w:t></w:r><w:r>${object('rId14', 'rId15', 'Visio.Drawing.11', FLOATING)}</w:r></w:p>` +
			'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const imageNodes = (doc: ProseMirrorNode) => {
	const found: ProseMirrorNode[] = [];
	doc.descendants((node) => {
		if (node.type.name === 'image') found.push(node);
	});
	return found;
};
const imageRuns = (blocks: readonly unknown[]) =>
	(blocks as Paragraph[]).map((block) => block.runs.find((run) => run.image)?.image);

describe('the picture of an embedded OLE object is marked', () => {
	it('in the model, for a legacy .bin object and a package object alike, and not for a plain picture', async () => {
		const [equation, sheet, picture, drawing] = imageRuns((await open()).model.blocks);
		expect(equation).toMatchObject({ partName: 'word/media/image1.png', embeddedObject: true });
		expect(equation?.payload).toBeUndefined();
		expect(sheet).toMatchObject({
			embeddedObject: true,
			payload: { kind: 'officePackage', progId: 'Excel.Sheet.12' },
		});
		expect(picture?.embeddedObject).toBeUndefined();
		expect(drawing).toMatchObject({ embeddedObject: true, vmlFloat: true });
		expect(drawing?.payload).toBeUndefined();
	});

	it('on the editor node, and back in the model exactly as the parser read it', async () => {
		const loaded = await open();
		const doc = modelToDoc(loaded.model);
		expect(imageNodes(doc).map((node) => node.attrs.embeddedObject)).toEqual([
			true,
			true,
			false,
			true,
		]);
		const after = docToModel(doc, loaded.model);
		const read = imageRuns(loaded.model.blocks);
		const back = imageRuns(after.blocks);
		expect(back).toEqual(read);
		// An inline object comes back key for key in the parser's order (`embeddedObject` after `payload`).
		expect(JSON.stringify(back.slice(0, 2))).toBe(JSON.stringify(read.slice(0, 2)));
	});

	it('so the picture editor, picture formatting and cropping leave every object alone, and a plain picture not', async () => {
		const [equation, sheet, picture, drawing] = imageNodes(modelToDoc((await open()).model));
		expect([equation, sheet, picture, drawing].map((node) => isObjectDrawing(node))).toEqual([
			true,
			true,
			false,
			true,
		]);
		// A floating picture is one Format Picture and Crop take (vmlFloat); a floating legacy object is not one.
		expect(drawing?.attrs.vmlFloat).toBe(true);
		expect(isPictureNode(drawing)).toBe(false);
	});
});
