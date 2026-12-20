// A TOC field inside a tracked deletion is not the document's TOC.
import { describe, expect, it } from 'vitest';
import type { Revision } from './model-run';
import {
	createDocument,
	findTableOfContents,
	updateTableOfContents,
	type Paragraph,
} from './index';

const revision = (kind: 'delete' | 'moveFrom' | 'moveTo'): Revision => ({
	kind,
	id: '1',
	author: 'Reviewer',
	date: '2026-01-01T00:00:00Z',
});
const deleted = revision('delete');
const tocParagraph = (id: string, text: string, revision?: Revision): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [
		{ text: '', fieldChar: 'begin' },
		{ text: '', fieldCode: ' TOC \\o "1-1" ' },
		{ text: '', fieldChar: 'separate' },
		{ text },
		{ text: '', fieldChar: 'end' },
	].map((run) => (revision ? { ...run, revision } : run)) as Paragraph['runs'],
});

function model(...blocks: Paragraph[]) {
	const doc = createDocument();
	doc.blocks = [
		...blocks,
		{ type: 'paragraph', id: 'h1', style: 'Heading1', runs: [{ text: 'Introduction' }] },
	];
	return doc;
}

describe('a table of contents inside a tracked deletion', () => {
	it('finds the live TOC after a deleted one, as Word writes a tracked TOC replacement', () => {
		const doc = model(tocParagraph('old', 'OLD', deleted), tocParagraph('live', 'LIVE STALE'));
		expect(findTableOfContents(doc.blocks)).toMatchObject({ start: 1, end: 1 });
		const updated = updateTableOfContents(doc, { newId: () => 'n1' })!;
		const old = updated.blocks[0] as Paragraph;
		expect(old.id).toBe('old');
		expect(old.runs.every((run) => run.revision?.kind === 'delete')).toBe(true);
		const texts = updated.blocks.map((block) =>
			(block as Paragraph).runs.map((run) => run.text).join(''),
		);
		expect(texts).not.toContain('LIVE STALE');
	});

	it('finds no TOC when the only one is deleted', () => {
		const doc = model(tocParagraph('old', 'OLD', deleted));
		expect(findTableOfContents(doc.blocks)).toBeUndefined();
		expect(findTableOfContents(doc.blocks, () => true)).toBeUndefined();
	});

	it('skips a TOC moved away, but not one moved here', () => {
		const doc = model(
			tocParagraph('from', 'A', revision('moveFrom')),
			tocParagraph('to', 'A', revision('moveTo')),
		);
		expect(findTableOfContents(doc.blocks)).toMatchObject({ start: 1 });
	});
});
