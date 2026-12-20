import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import {
	inlinePicture,
	PICTURE_NS,
	picturePackage,
} from '../../src/core/docx/test-support/picture-package';
import { reopenDocument } from './helpers';

const FRAMEWORKS = ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'];

/** A synthetic EMF: header with the given device size, one rectangle, end of file. */
function emf(width: number, height: number): Uint8Array {
	const header = 108;
	const rectangle = 24;
	const eof = 20;
	const view = new DataView(new ArrayBuffer(header + rectangle + eof));
	let at = 0;
	const int = (value: number) => {
		view.setInt32(at, value, true);
		at += 4;
	};
	int(1); // EMR_HEADER
	int(header);
	[0, 0, width - 1, height - 1].forEach(int); // bounds, device pixels
	[0, 0, Math.round(width * 26.4583), Math.round(height * 26.4583)].forEach(int); // frame, 0.01 mm
	int(0x464d4520); // " EMF"
	int(0x10000);
	int(header + rectangle + eof);
	int(3); // records
	view.setUint16(at, 1, true); // handles
	at += 4;
	[0, 0, 0, 1920, 1080, 508, 286, 0, 0, 0, 0, 0].forEach(int);
	int(43); // EMR_RECTANGLE
	int(rectangle);
	[10, 10, width - 10, height - 10].forEach(int);
	int(14); // EMR_EOF
	int(eof);
	[0, 16, eof].forEach(int);
	return new Uint8Array(view.buffer);
}

/** A package whose only picture is an EMF. */
async function metafilePackage(): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="emf" ContentType="image/x-emf"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document ${PICTURE_NS}><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:p>${inlinePicture()}</w:p>` +
			'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.emf"/></Relationships>',
	);
	zip.file('word/media/image1.emf', emf(300, 200));
	return zip.generateAsync({ type: 'uint8array' });
}

for (const framework of FRAMEWORKS)
	test(`${framework}: an EMF picture is played back by the metafile worker into a PNG`, async ({
		page,
	}) => {
		const workers: string[] = [];
		page.on('worker', (worker) => workers.push(worker.url()));
		await page.goto(`/?framework=${framework}`);
		const editor = page.locator('docx-editor');
		const pictures = editor.locator('.ProseMirror img[data-docx-image]');

		// Control: a PNG picture is drawn from an object URL, and no metafile worker starts.
		await reopenDocument(page, 'png.docx', await picturePackage(`<w:p>${inlinePicture()}</w:p>`));
		await expect(pictures.first()).toHaveAttribute('src', /^blob:/);
		expect(workers.filter((url) => url.includes('metafile-worker'))).toEqual([]);

		// The EMF: the browser cannot decode it, so the picture is drawn from the worker's PNG.
		await reopenDocument(page, 'emf.docx', await metafilePackage());
		await expect(pictures.first()).toHaveAttribute('src', /^data:image\/png;base64,/);
		const decoded = await pictures
			.first()
			.evaluate((image) => [
				(image as HTMLImageElement).naturalWidth,
				(image as HTMLImageElement).naturalHeight,
			]);
		expect(decoded[0]).toBeGreaterThan(0);
		expect(decoded[1]).toBeGreaterThan(0);
		// The conversion ran in a worker, not on the page's thread.
		expect(workers.filter((url) => url.includes('metafile-worker')).length).toBeGreaterThan(0);
	});
