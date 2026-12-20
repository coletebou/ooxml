// Word often saves a field's last result over two runs (a proofing mark or a format change splits
// it, such as `v` and `i` for a page last shown as "vi"). Print Layout draws the recalculated value
// once, in the result's first run, as Word does: "Page 1", not "Page 11", and a body DATE field
// shows its date once.
import { describe, expect, it } from 'vitest';
import { createDocument } from '../index';
import type { Block, Paragraph, Revision, TextRun } from '../model';
import { adaptDocumentModel } from './adapter';
import type { LayoutParagraph } from './input';
import type { PageFieldContext } from './page-fields';
import { fillFields } from './story-flow';

const values: PageFieldContext = { page: '1', numPages: '12', sectionPages: '3' };
const complex = (instr: string, result: string[], extra: Partial<TextRun> = {}): TextRun[] => [
	{ text: '', fieldChar: 'begin', ...(extra.fieldFlags ? { fieldFlags: extra.fieldFlags } : {}) },
	{ text: '', fieldCode: ` ${instr} ` },
	{ text: '', fieldChar: 'separate' },
	...result.map((text) => ({ text, field: { instr }, ...extra })),
	{ text: '', fieldChar: 'end' },
];
const footerBlocks = (...runs: TextRun[]): Block[] => [{ type: 'paragraph', id: 'p1', runs }];
const filled = (blocks: Block[]) => fillFields(blocks, values, createDocument())[0] as Paragraph;
const shown = (blocks: Block[]): string =>
	filled(blocks)
		.runs.map((run) => run.text)
		.join('');

describe('a page field whose saved result spans several runs', () => {
	it('shows the page number once', () => {
		expect(
			shown(footerBlocks({ text: 'Page ' }, ...complex('PAGE   \\* MERGEFORMAT', ['v', 'i']))),
		).toBe('Page 1');
	});

	it('shows the page count and section page count once', () => {
		expect(
			shown(
				footerBlocks(
					...complex('NUMPAGES', ['2', '0']),
					{ text: ' / ' },
					...complex('SECTIONPAGES', ['1', '1', '1']),
				),
			),
		).toBe('12 / 3');
	});

	it('puts the value in the first result run, which keeps its formatting', () => {
		const runs = filled(footerBlocks(...complex('PAGE', ['x', 'v'], { bold: true }))).runs;
		expect(runs.slice(3, 5).map((run) => [run.text, run.bold])).toEqual([
			['1', true],
			['', true],
		]);
	});

	it('shows a simple field split over two runs once', () => {
		const simple = (text: string): TextRun => ({
			text,
			field: { instr: 'PAGE', simple: true },
			fieldInstanceId: 'f1',
		});
		expect(shown(footerBlocks({ text: 'Page ' }, simple('1'), simple('2')))).toBe('Page 1');
	});

	it('still shows two adjacent page fields twice (control)', () => {
		expect(shown(footerBlocks(...complex('PAGE', ['4']), ...complex('PAGE', ['4'])))).toBe('11');
		const simple = (id: string): TextRun => ({
			text: '9',
			field: { instr: 'PAGE', simple: true },
			fieldInstanceId: id,
		});
		expect(shown(footerBlocks(simple('a'), simple('b')))).toBe('11');
	});

	it('keeps a locked field saved text in every run (control)', () => {
		expect(
			shown(footerBlocks(...complex('PAGE', ['v', 'i'], { fieldFlags: { locked: true } }))),
		).toBe('vi');
	});

	it('keeps a field that Print Layout does not recalculate as saved (control)', () => {
		expect(shown(footerBlocks(...complex('STYLEREF Heading1', ['Intro', 'duction'])))).toBe(
			'Introduction',
		);
	});

	it('gives a deleted and an inserted result run each the value, so the shown one keeps it', () => {
		const deleted = { kind: 'delete', author: 'A', date: '2026-01-01T00:00:00Z' } as Revision;
		const inserted = { kind: 'insert', author: 'A', date: '2026-01-01T00:00:00Z' } as Revision;
		const runs = filled(
			footerBlocks(
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' PAGE ' },
				{ text: '', fieldChar: 'separate' },
				{ text: '5', field: { instr: 'PAGE' }, revision: deleted },
				{ text: '6', field: { instr: 'PAGE' }, revision: inserted },
				{ text: '', fieldChar: 'end' },
			),
		).runs;
		expect(runs.slice(3, 5).map((run) => run.text)).toEqual(['1', '1']);
	});
});

describe('a body DATE field whose saved result spans several runs', () => {
	it('shows the date once', () => {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'p1',
				runs: [
					{ text: 'Dated ' },
					...complex('DATE \\@ "MMMM d, yyyy"', ['December 1', '1, 2026']),
				],
			},
		];
		const paragraph = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutParagraph;
		const texts = paragraph.runs.map((run) => run.text).filter((text) => text !== '');
		expect(texts).toHaveLength(2);
		expect(texts[0]).toBe('Dated ');
		expect(texts[1]).toMatch(/^[A-Z][a-z]+ \d{1,2}, \d{4}$/);
	});
});
