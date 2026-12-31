import { describe, expect, it } from 'vitest';

import { convertLatexToOmml } from './latex-to-omml';
import { latexToOmmlXml } from './omml-to-xml';

describe('stray closing brace', () => {
	// Regression: the parser loops never consumed the brace, so each of these hung forever.
	it.each([
		'a}b',
		'}',
		'\\left(a}\\right)',
		'\\sqrt[3}]{x}',
		'\\begin{pmatrix}a}&b\\end{pmatrix}',
		'{\\left(a}',
	])('rejects %s with a clear error', (latex) => {
		expect(() => convertLatexToOmml(latex)).toThrow(/Unexpected "}"/);
	});
});

describe('child order in the emitted markup', () => {
	// ECMA-376 Part 1, 22.1: CT_R and CT_F are sequences with the properties element first.
	it('writes run properties before the run text', () => {
		expect(latexToOmmlXml('\\text{a}', false)).toContain(
			'<m:r><m:rPr><m:nor m:val="1"/></m:rPr><m:t>a</m:t></m:r>',
		);
	});

	it.each([
		['\\binom{n}{k}', 'noBar'],
		['\\sfrac{n}{k}', 'lin'],
		['{n \\atop k}', 'noBar'],
	])('writes fraction properties before the numerator of %s', (latex, type) => {
		expect(latexToOmmlXml(latex, false)).toContain(
			`<m:f><m:fPr><m:type m:val="${type}"/></m:fPr><m:num>`,
		);
	});
});
