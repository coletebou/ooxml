// Print Layout draws an underline in its own style and color, and a double strikethrough as two
// lines, as Word does. The layout carries the style, the color and the double strike to the painter;
// the reader keeps camel-case styles such as dottedHeavy, which it used to lower-case into a value it
// then did not know and so drew as a single line.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { parseRunProperties } from '../run-properties';
import { parseXml, WORD_NS } from '../xml';
import { adaptDocumentModel } from './adapter';
import type { LayoutRun } from './input';

const ns = WORD_NS;
const props = (xml: string) =>
	parseRunProperties(parseXml(`<w:rPr xmlns:w="${ns}">${xml}</w:rPr>`).documentElement);

const CONTENT_TYPES =
	'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS =
	'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';

async function runs(body: string): Promise<LayoutRun[]> {
	const zip = new JSZip();
	zip.file('[Content_Types].xml', CONTENT_TYPES);
	zip.file('_rels/.rels', RELS);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return adaptDocumentModel(model)
		.sections.flatMap((section) => section.blocks)
		.flatMap((block) => (block.kind === 'paragraph' ? block.runs : []));
}
const run = (rPr: string, text = 'Mm gap') =>
	`<w:p><w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

describe('underline styles in Print Layout', () => {
	it.each([
		'dottedHeavy',
		'dashedHeavy',
		'dashLong',
		'dashLongHeavy',
		'dotDash',
		'dashDotHeavy',
		'dotDotDash',
		'dashDotDotHeavy',
		'wavyHeavy',
		'wavyDouble',
	] as const)('reads the camel-case underline style %s', (style) => {
		expect(props(`<w:u w:val="${style}"/>`)).toMatchObject({
			underline: true,
			underlineStyle: style,
		});
	});

	it('reads a style written in another case as its own token', () => {
		expect(props('<w:u w:val="DOTTEDHEAVY"/>')).toMatchObject({ underlineStyle: 'dottedHeavy' });
		expect(props('<w:u w:val="Single"/>').underlineStyle).toBeUndefined();
		expect(props('<w:u w:val="unknown"/>')).toMatchObject({ underline: true });
		expect(props('<w:u w:val="unknown"/>').underlineStyle).toBeUndefined();
	});

	it('carries the underline style and color to the layout', async () => {
		const [double, red, plain] = await runs(
			run('<w:u w:val="double"/>') +
				run('<w:u w:val="single" w:color="FF0000"/>') +
				run('<w:u w:val="single"/>'),
		);
		expect(double).toMatchObject({ underline: true, underlineStyle: 'double' });
		expect(red).toMatchObject({ underline: true, underlineColor: '#FF0000' });
		expect(red?.underlineStyle).toBeUndefined();
		expect(plain?.underlineStyle).toBeUndefined();
		expect(plain?.underlineColor).toBeUndefined();
	});

	it('carries a double strikethrough as a strike drawn twice', async () => {
		const [double, single] = await runs(run('<w:dstrike/>') + run('<w:strike/>'));
		expect(double).toMatchObject({ strike: true, doubleStrike: true });
		expect(single).toMatchObject({ strike: true });
		expect(single?.doubleStrike).toBeUndefined();
	});

	it('passes only a Word underline style to the layout', async () => {
		const zip = new JSZip();
		zip.file('[Content_Types].xml', CONTENT_TYPES);
		zip.file('_rels/.rels', RELS);
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${ns}"><w:body>${run('<w:u w:val="dotted"/>')}</w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		// Pasted run properties reach the model unchecked: put a value no reader would make.
		const visit = (value: unknown): void => {
			if (!value || typeof value !== 'object') return;
			const record = value as Record<string, unknown>;
			if (record.underlineStyle === 'dotted') record.underlineStyle = 7;
			for (const child of Object.values(record)) visit(child);
		};
		visit(model);
		const [pasted] = adaptDocumentModel(model)
			.sections.flatMap((section) => section.blocks)
			.flatMap((block) => (block.kind === 'paragraph' ? block.runs : []));
		expect(pasted?.underline).toBe(true);
		expect(pasted?.underlineStyle).toBeUndefined();
	});

	it('leaves the style off a run whose underline is turned off', async () => {
		const [off] = await runs(run('<w:u w:val="none" w:color="FF0000"/>'));
		expect(off?.underline).toBeUndefined();
		expect(off?.underlineStyle).toBeUndefined();
		expect(off?.underlineColor).toBeUndefined();
	});
});
