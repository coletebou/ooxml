// Some producers write a tracked formatting change as an empty element, with no copy of the
// properties before the change (`<w:rPrChange w:id=".." w:author=".."/>`). Word opens such files;
// a run or paragraph change is read as a change from empty properties, so the document saves after
// an edit and Reject restores the empty properties.
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { twips } from '../units/units';
import type { Paragraph, Table } from './model';
import { loadDocx } from './parse';
import { rejectRevision } from './revision-commands';
import { saveDocx } from './save';
import { WORD_NS } from './xml';

const meta = (id: number) => `w:id="${id}" w:author="Example Author" w:date="2026-01-01T00:00:00Z"`;

async function fixture(body: string): Promise<Uint8Array> {
	const zip = new JSZip();
	const rel = 'http://schemas.openxmlformats.org/package/2006/relationships';
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');

const runChange = `<w:p><w:r><w:rPr><w:b/><w:rPrChange ${meta(1)}/></w:rPr><w:t>Bold text</w:t></w:r></w:p>`;

it('saves an edited run whose tracked formatting change records no prior properties', async () => {
	const loaded = await loadDocx(await fixture(runChange));
	const paragraph = loaded.model.blocks[0] as Paragraph;
	const run = paragraph.runs[0]!;
	expect(run.revision?.kind).toBe('formatChange');
	const edited = {
		...loaded.model,
		blocks: [{ ...paragraph, runs: [{ ...run, text: `${run.text}!` }] }],
	};
	for (const bytes of [await loaded.save(edited), await saveDocx(edited)]) {
		expect(await documentXml(bytes)).toMatch(
			/<w:rPr><w:b\/><w:rPrChange w:id="1"[^>]*><w:rPr\/><\/w:rPrChange><\/w:rPr><w:t>Bold text!<\/w:t>/,
		);
		const reopened = (await loadDocx(bytes)).model.blocks[0] as Paragraph;
		expect(reopened.runs[0]).toMatchObject({
			bold: true,
			revision: { kind: 'formatChange', id: '1' },
		});
	}
});

it('rejects such a change back to empty run properties', async () => {
	const loaded = await loadDocx(await fixture(runChange));
	const rejected = rejectRevision(loaded.model, '1');
	const run = (rejected.blocks[0] as Paragraph).runs[0]!;
	expect(run.bold).toBeUndefined();
	expect(run.revision).toBeUndefined();
	const xml = await documentXml(await loaded.save(rejected));
	expect(xml).not.toContain('rPrChange');
	expect(xml).not.toContain('<w:b/>');
});

it('saves an edited paragraph whose tracked paragraph change records no prior properties', async () => {
	const loaded = await loadDocx(
		await fixture(
			`<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange ${meta(2)}/></w:pPr><w:r><w:t>Centred</w:t></w:r></w:p>`,
		),
	);
	const paragraph = loaded.model.blocks[0] as Paragraph;
	expect(paragraph.formatRevision?.kind).toBe('paragraphChange');
	const edited = {
		...loaded.model,
		blocks: [
			{
				...paragraph,
				spacingAfterTwips: twips(240),
				runs: paragraph.runs.map((run) => ({ ...run, text: `${run.text}!` })),
			},
		],
	};
	const xml = await documentXml(await loaded.save(edited));
	expect(xml).toMatch(/<w:pPrChange w:id="2"[^>]*><w:pPr\/><\/w:pPrChange>/);
});

it('rejects an empty paragraph change back to empty paragraph properties', async () => {
	const loaded = await loadDocx(
		await fixture(
			`<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange ${meta(4)}/></w:pPr><w:r><w:t>Centred</w:t></w:r></w:p>`,
		),
	);
	const xml = await documentXml(await loaded.save(rejectRevision(loaded.model, '4')));
	expect(xml).not.toContain('pPrChange');
	expect(xml).not.toContain('w:jc');
});

it('leaves an empty cell property change as it was through an edit of the cell', async () => {
	const loaded = await loadDocx(
		await fixture(
			`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:tcPrChange ${meta(3)}/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
		),
	);
	const table = loaded.model.blocks[0] as Table;
	const cell = table.rows[0]![0]!;
	expect(cell.formatRevision?.previousPropertiesXml).toBeUndefined();
	const paragraph = cell.paragraphs[0]!;
	const edited = {
		...loaded.model,
		blocks: [
			{
				...table,
				rows: [
					[
						{
							...cell,
							paragraphs: [
								{ ...paragraph, runs: paragraph.runs.map((run) => ({ ...run, text: 'Cell!' })) },
							],
						},
					],
				],
			},
		],
	};
	const xml = await documentXml(await loaded.save(edited));
	expect(xml).toContain(`<w:tcW w:w="4000" w:type="dxa"/><w:tcPrChange ${meta(3)}/>`);
	expect(xml).toContain('Cell!');
});
