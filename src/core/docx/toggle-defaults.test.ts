// Word starts each style type's toggle chain from the document default. With caps and bold on in the document
// defaults, a style that sets the toggle off turns it off, one that sets it on keeps it on, a paragraph style plus a
// character style that both set it on keep it on, and two that both set it off flip it back on. XOR-ing the styles on
// top of the default instead gave a template with caps on in its defaults the wrong runs in capitals (a style that
// says caps on turned them off).
import { describe, expect, it } from 'vitest';
import { parseParagraphStyleCatalog, parseRunStyleCatalog, resolveRunFormatting } from './index';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const styles = (defaults: string) => `<w:styles xmlns:w="${ns}">
<w:docDefaults><w:rPrDefault><w:rPr>${defaults}</w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="POff"><w:basedOn w:val="Normal"/><w:rPr><w:caps w:val="0"/><w:b w:val="0"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="POn"><w:basedOn w:val="Normal"/><w:rPr><w:caps/><w:b/></w:rPr></w:style>
<w:style w:type="character" w:styleId="COn"><w:rPr><w:caps/><w:b/></w:rPr></w:style>
<w:style w:type="character" w:styleId="COff"><w:rPr><w:caps w:val="0"/><w:b w:val="0"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="COffOnOn"><w:basedOn w:val="COn"/><w:rPr><w:caps w:val="0"/><w:b w:val="0"/></w:rPr></w:style>
</w:styles>`;

function resolver(defaults: string) {
	const xml = styles(defaults);
	const runCatalog = parseRunStyleCatalog(xml);
	const paragraphCatalog = parseParagraphStyleCatalog(xml);
	return (
		paragraphStyleId: string | undefined,
		characterStyle?: string,
		direct: { caps?: boolean } = {},
	) => {
		const resolved = resolveRunFormatting(
			{ text: 'x', ...(characterStyle !== undefined && { style: characterStyle }), ...direct },
			{ runCatalog, paragraphCatalog, ...(paragraphStyleId !== undefined && { paragraphStyleId }) },
		);
		return { caps: Boolean(resolved.caps), bold: Boolean(resolved.bold) };
	};
}

describe('toggle properties on in the document defaults', () => {
	const on = resolver('<w:caps/><w:b/>');

	it.each([
		['no style', undefined, undefined, true],
		['a paragraph style that sets it off', 'POff', undefined, false],
		['a paragraph style that sets it on', 'POn', undefined, true],
		['a character style that sets it on', undefined, 'COn', true],
		['a character style that sets it off', undefined, 'COff', false],
		['a character style off, based on one that is on', undefined, 'COffOnOn', false],
		['paragraph and character styles that both set it on', 'POn', 'COn', true],
		['a paragraph style off and a character style on', 'POff', 'COn', false],
		['a paragraph style on and a character style off', 'POn', 'COff', false],
		['paragraph and character styles that both set it off', 'POff', 'COff', true],
	])('follows Word with %s', (_name, paragraph, character, expected) => {
		expect(on(paragraph, character)).toEqual({ caps: expected, bold: expected });
	});

	it('still lets direct formatting decide outright', () => {
		expect(on('POff', undefined, { caps: true }).caps).toBe(true);
		expect(on('POn', 'COn', { caps: false }).caps).toBe(false);
	});
});

describe('toggle properties off in the document defaults, unchanged', () => {
	const off = resolver('');

	it.each([
		['no style', undefined, undefined, false],
		['a paragraph style that sets it on', 'POn', undefined, true],
		['a character style off, based on one that is on', undefined, 'COffOnOn', false],
		['paragraph and character styles that both set it on', 'POn', 'COn', false],
		['a paragraph style off and a character style on', 'POff', 'COn', true],
	])('XORs the style types with %s', (_name, paragraph, character, expected) => {
		expect(off(paragraph, character)).toEqual({ caps: expected, bold: expected });
	});
});
