import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './parse';
import type { Paragraph } from './model';
import { WORD_NS } from './xml';

// Word refuses to open a file whose plain-text content control (combo box, drop-down list, plain
// text, date, checkbox, picture) holds a comment anchor in its w:sdtContent: such a control holds
// runs only.
const rel = 'http://schemas.openxmlformats.org/package/2006/relationships';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const anchorEnd = (id: string) =>
	`<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const control = (kind: string, text: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="12345"/>${kind}</w:sdtPr><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`;
const comboBox =
	'<w:comboBox><w:listItem w:value="Choose an item."/><w:listItem w:displayText="Alpha" w:value="Alpha"/><w:listItem w:displayText="Beta" w:value="Beta"/></w:comboBox>';

async function fixture(body: string, commentIds: string[]): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${office}/comments" Target="comments.xml"/></Relationships>`,
	);
	zip.file(
		'word/comments.xml',
		`<w:comments xmlns:w="${WORD_NS}">${commentIds
			.map(
				(id) =>
					`<w:comment w:id="${id}" w:author="Example Author" w:date="2026-01-01T00:00:00Z" w:initials="EA"><w:p><w:r><w:t>Note ${id}</w:t></w:r></w:p></w:comment>`,
			)
			.join('')}</w:comments>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Chooses another value in the paragraph's control, so the paragraph is rewritten. */
async function chooseAndSave(bytes: Uint8Array, paragraphIndex: number, value: string) {
	const loaded = await loadDocx(bytes);
	const blocks = loaded.model.blocks.map((block, index) => {
		if (index !== paragraphIndex) return block;
		const paragraph = block as Paragraph;
		return {
			...paragraph,
			runs: paragraph.runs.map((run) => (run.contentControl ? { ...run, text: value } : run)),
		};
	});
	const saved = await loaded.save({ ...loaded.model, blocks });
	const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
	return { saved, xml };
}

const controlContents = (xml: string) =>
	[...xml.matchAll(/<w:sdtContent>([\s\S]*?)<\/w:sdtContent>/g)].map((match) => match[1]!);

it('writes a comment that ends after a combo box outside the control (the comment began in an earlier paragraph)', async () => {
	const bytes = await fixture(
		`<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>Owner</w:t></w:r></w:p><w:p>${control(comboBox, 'Alpha')}${anchorEnd('7')}</w:p>`,
		['7'],
	);
	const { saved, xml } = await chooseAndSave(bytes, 1, 'Beta');
	for (const content of controlContents(xml)) expect(content).not.toMatch(/comment/);
	expect(xml).toContain(`<w:t>Beta</w:t></w:r></w:sdtContent></w:sdt>${anchorEnd('7')}`);
	const reloaded = await loadDocx(saved);
	const second = reloaded.model.blocks[1] as Paragraph;
	expect(second.runs.find((run) => run.contentControl)?.commentIds).toEqual(['7']);
});

it('encloses a combo box whose whole text a comment covers', async () => {
	const bytes = await fixture(
		`<w:p><w:r><w:t xml:space="preserve">Owner: </w:t></w:r><w:commentRangeStart w:id="3"/>${control(comboBox, 'Alpha')}${anchorEnd('3')}</w:p>`,
		['3'],
	);
	const { saved, xml } = await chooseAndSave(bytes, 0, 'Beta');
	for (const content of controlContents(xml)) expect(content).not.toMatch(/comment/);
	expect(xml).toMatch(
		/<w:commentRangeStart w:id="3"\/><w:sdt>[\s\S]*<\/w:sdt><w:commentRangeEnd w:id="3"\/>/,
	);
	const runs = ((await loadDocx(saved)).model.blocks[0] as Paragraph).runs;
	expect(runs.map((run) => [run.text, run.commentIds])).toEqual([
		['Owner: ', undefined],
		['Beta', ['3']],
	]);
});

it('widens a comment on part of a plain text control to the whole control', async () => {
	const bytes = await fixture(
		`<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r>${control('<w:text/>', 'Example Name')}</w:p>`,
		['5'],
	);
	const loaded = await loadDocx(bytes);
	const paragraph = loaded.model.blocks[0] as Paragraph;
	const [label, value] = paragraph.runs;
	const runs = [
		{ ...label!, commentIds: ['5'] },
		{ ...value!, text: 'Example ' },
		{ ...value!, text: 'Name', commentIds: ['5'] },
	];
	const saved = await loaded.save({
		...loaded.model,
		blocks: [{ ...paragraph, runs }],
		comments: [{ id: '5', author: 'Example Author', text: 'Note 5' }],
	});
	const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
	for (const content of controlContents(xml)) expect(content).not.toMatch(/comment/);
	expect(xml).toMatch(/<\/w:sdt><w:commentRangeEnd w:id="5"\/>/);
});

it('writes a comment that ends after a picture control outside the control', async () => {
	const bytes = await fixture(
		`<w:p><w:commentRangeStart w:id="9"/><w:r><w:t xml:space="preserve">Logo: </w:t></w:r>${control('<w:picture/>', 'Logo')}${anchorEnd('9')}</w:p>`,
		['9'],
	);
	const { xml } = await chooseAndSave(bytes, 0, 'New logo');
	for (const content of controlContents(xml)) expect(content).not.toMatch(/comment/);
	expect(xml).toContain(`</w:sdtContent></w:sdt>${anchorEnd('9')}`);
});

it('widens a comment on part of a picture control to the whole control', async () => {
	const bytes = await fixture(
		`<w:p><w:r><w:t xml:space="preserve">Logo: </w:t></w:r>${control('<w:picture/>', 'Example Logo')}</w:p>`,
		['6'],
	);
	const loaded = await loadDocx(bytes);
	const paragraph = loaded.model.blocks[0] as Paragraph;
	const [label, value] = paragraph.runs;
	const runs = [
		{ ...label!, commentIds: ['6'] },
		{ ...value!, text: 'Example ', commentIds: ['6'] },
		{ ...value!, text: 'Logo' },
	];
	const saved = await loaded.save({
		...loaded.model,
		blocks: [{ ...paragraph, runs }],
		comments: [{ id: '6', author: 'Example Author', text: 'Note 6' }],
	});
	const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
	for (const content of controlContents(xml)) expect(content).not.toMatch(/comment/);
	expect(xml).toMatch(/<\/w:sdt><w:commentRangeEnd w:id="6"\/>/);
});

it('keeps a comment on part of a rich text control inside the control, where Word allows it', async () => {
	const bytes = await fixture(`<w:p>${control('', 'Alpha and more')}</w:p>`, ['2']);
	const loaded = await loadDocx(bytes);
	const paragraph = loaded.model.blocks[0] as Paragraph;
	const [value] = paragraph.runs;
	const runs = [
		{ ...value!, text: 'Alpha', commentIds: ['2'] },
		{ ...value!, text: ' and more' },
	];
	const saved = await loaded.save({
		...loaded.model,
		blocks: [{ ...paragraph, runs }],
		comments: [{ id: '2', author: 'Example Author', text: 'Note 2' }],
	});
	const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
	expect(controlContents(xml).join('')).toMatch(
		/<w:commentRangeStart w:id="2"\/><w:r><w:t>Alpha<\/w:t><\/w:r><w:commentRangeEnd w:id="2"\/>/,
	);
});
