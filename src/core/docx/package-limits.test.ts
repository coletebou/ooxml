import { deflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { deflateZeros, lyingZipOf, type LyingEntry } from '../opc/__fixtures__/lying-zip';
import { DEFAULT_DOCX_LOAD_LIMITS } from './package-limits';
import { readPackage } from './parse';

const MiB = 1024 * 1024;

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const picture = (i: number) =>
	`<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="${i}" name="Picture ${i}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId${i}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

function deflated(name: string, text: string): LyingEntry {
	const bytes = Buffer.from(text, 'utf8');
	return { name, data: deflateRawSync(bytes), declared: bytes.length };
}

/**
 * A document whose body shows `count` drawings, each a media part of `size` zero bytes. `declared`
 * is what the headers claim for each drawing (the real size unless a test makes them lie).
 */
async function drawings(count: number, size: number, declared = size): Promise<LyingEntry[]> {
	const ids = Array.from({ length: count }, (_, i) => i + 1);
	const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body><w:p>${ids.map(picture).join('')}</w:p></w:body></w:document>`;
	const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${ids
		.map(
			(i) =>
				`<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image${i}.emf"/>`,
		)
		.join('')}</Relationships>`;
	const data = await deflateZeros(size);
	return [
		deflated('word/document.xml', document),
		deflated('word/_rels/document.xml.rels', rels),
		...ids.map((i) => ({ name: `word/media/image${i}.emf`, data, declared })),
	];
}

const declaredTotal = (entries: readonly LyingEntry[]) =>
	entries.reduce((sum, entry) => sum + entry.declared, 0);

describe('DOCX package limits', () => {
	// Word opens a document whose large metafile drawings add up to more than 200 MiB unpacked,
	// from a file a tenth of that size.
	it('opens a document whose drawings unpack to more than 200 MiB, inflating every drawing', async () => {
		const { media } = await readPackage(lyingZipOf(await drawings(4, 60 * MiB)));
		expect([...media.values()].map((bytes) => bytes.byteLength)).toEqual(Array(4).fill(60 * MiB));
	});

	it('refuses a package declaring more than the unpacked total before inflating it', async () => {
		const entries = await drawings(5, 60 * MiB);
		await expect(readPackage(lyingZipOf(entries))).rejects.toMatchObject({
			name: 'ZipLimitError',
			kind: 'maxTotalBytes',
			limit: DEFAULT_DOCX_LOAD_LIMITS.maxTotalBytes,
			// The declared sum, not a running count: refused before any part was inflated.
			actual: declaredTotal(entries),
		});
	});

	it('refuses a drawing that inflates past the size its headers declare', async () => {
		// Five 60 MiB drawings declared as 1 MiB each: the declared sum passes, inflating does not.
		const bytes = lyingZipOf(await drawings(5, 60 * MiB, MiB));
		await expect(readPackage(bytes)).rejects.toMatchObject({ kind: 'declaredSize' });
	});

	it('keeps the per-part cap', async () => {
		const [document, rels, part] = await drawings(1, 16);
		await expect(
			readPackage(lyingZipOf([document!, rels!, { ...part!, declared: 201 * MiB }])),
		).rejects.toMatchObject({ kind: 'maxEntryBytes' });
	});
});
