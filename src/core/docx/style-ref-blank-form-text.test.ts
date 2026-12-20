// Word stores a text form field that holds no text as five en spaces (U+2002). A STYLEREF whose
// matching paragraph's text comes from such a blank field shows nothing for it, as Word does ("Label:
// <STYLEREF> end" prints "Label: end"). A field with text, and en spaces typed as plain text, keep
// their text.
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import { parseStyleReference, styleRefSource, styleTarget } from './style-ref';
import { paragraph, styleRefFixture } from './test-support/style-ref-fixture';

const EN = '\u2002';
const BLANK = [EN, EN, EN, EN, EN];

/** A legacy text form field (FORMTEXT) whose result is `result`, one run per entry, as Word writes a blank. */
const formText = (result: string[]) =>
	'<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val=""/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput/></w:ffData></w:fldChar></w:r>' +
	'<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
	result.map((text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`).join('') +
	'<w:r><w:fldChar w:fldCharType="end"/></w:r>';

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;

async function results(inner: string) {
	const model = (await loadDocx(await styleRefFixture({ body: paragraph('', 'DocNumber', inner) })))
		.model;
	const source = styleRefSource(model);
	return source.results(
		0,
		parseStyleReference('STYLEREF "Doc Number"')!,
		styleTarget(model, 'Doc Number')!,
	);
}

describe('STYLEREF of a blank text form field', () => {
	it('shows nothing for a paragraph that is only a blank form field', async () => {
		expect(await results(formText(BLANK))).toEqual(['']);
	});

	it('keeps the rest of the paragraph around a blank form field', async () => {
		expect(await results(text('Label: ') + formText(BLANK) + text(' end'))).toEqual([
			'Label:  end',
		]);
	});

	it('leaves out a blank written as one run of en spaces', async () => {
		expect(await results(formText([BLANK.join('')]))).toEqual(['']);
	});

	it('keeps the text of a form field that holds text', async () => {
		expect(await results(formText(['ABC']))).toEqual(['ABC']);
		expect(await results(formText([`A${EN}B`]))).toEqual([`A${EN}B`]);
	});

	it('treats side-by-side simple form fields apart', async () => {
		const simple = (value: string) =>
			`<w:fldSimple w:instr=" FORMTEXT "><w:r><w:t xml:space="preserve">${value}</w:t></w:r></w:fldSimple>`;
		expect(await results(simple(BLANK.join('')) + simple('ABC'))).toEqual(['ABC']);
		expect(await results(formText(BLANK) + formText(['ABC']))).toEqual(['ABC']);
	});

	it('keeps en spaces typed as plain text', async () => {
		expect(await results(text(`X${EN}${EN}`))).toEqual([`X${EN}${EN}`]);
	});

	it('keeps the en spaces of a result of another field', async () => {
		const other =
			'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DOCPROPERTY Title </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
			`<w:r><w:t xml:space="preserve">${BLANK.join('')}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
		expect(await results(other)).toEqual([BLANK.join('')]);
	});
});
