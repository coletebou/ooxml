// Formatting applied across a paragraph's end reaches its paragraph mark (`w:pPr/w:rPr`), as in Word,
// so its list number and text typed after it take that formatting, and the saved file records it.
import { describe, expect, it } from 'vitest';
import type { Paragraph } from './model';
import { paragraphMarkRun } from './paragraph-mark';
import { withParagraphMarkFormatting } from './write-paragraph-mark-run';

/** The run formatting the paragraph mark of a `w:pPr` snapshot carries. */
const markOf = (xml: string | undefined) =>
	paragraphMarkRun({ sourceParagraphPropertiesXml: xml } as Paragraph);

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

describe('withParagraphMarkFormatting', () => {
	it('sets formatting on a paragraph with no properties', () => {
		const xml = withParagraphMarkFormatting(undefined, { bold: true, fontSize: 14 });
		expect(markOf(xml)).toMatchObject({ bold: true, fontSize: 14 });
	});

	it('changes only the patched keys and keeps the paragraph properties', () => {
		const pPr = `<w:pPr ${W}><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr><w:rPr><w:i/><w:sz w:val="20"/></w:rPr></w:pPr>`;
		const xml = withParagraphMarkFormatting(pPr, { fontSize: 14 })!;
		expect(markOf(xml)).toMatchObject({ italic: true, fontSize: 14 });
		expect(xml).toContain('w:pStyle w:val="ListParagraph"');
		expect(xml).toContain('<w:numId w:val="3"/>');
		// w:rPr stays after the numbering, where the schema puts it.
		expect(xml.indexOf('<w:numPr>')).toBeLessThan(xml.indexOf('<w:rPr>'));
	});

	it('removes a key patched to undefined', () => {
		const pPr = `<w:pPr ${W}><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:pPr>`;
		const run = markOf(withParagraphMarkFormatting(pPr, { bold: undefined }));
		expect(run.bold).toBeUndefined();
		expect(run.fontSize).toBe(14);
	});

	it('keeps the mark revision and a tracked format change on it', () => {
		const pPr =
			`<w:pPr ${W}><w:rPr><w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/><w:sz w:val="20"/>` +
			'<w:rPrChange w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrChange></w:rPr></w:pPr>';
		const xml = withParagraphMarkFormatting(pPr, { bold: true })!;
		// The mark's revision marker stays first in its w:rPr, as CT_ParaRPr orders it.
		expect(xml).toMatch(/<w:rPr><w:ins w:id="1"/);
		expect(xml).toContain('<w:rPrChange w:id="2"');
		expect(markOf(xml)).toMatchObject({ bold: true, fontSize: 10 });
	});

	it('returns the snapshot itself when nothing changes', () => {
		const pPr = `<w:pPr ${W}><w:rPr><w:b/></w:rPr></w:pPr>`;
		expect(withParagraphMarkFormatting(pPr, { bold: true })).toBe(pPr);
		expect(withParagraphMarkFormatting(undefined, { bold: undefined })).toBeUndefined();
	});
});
