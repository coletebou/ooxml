// Parse warnings are kept once each, in the order first raised, and keeping them is linear in
// their number: a file with tens of thousands of distinct invalid attribute values must not spend
// its load time looking each new warning up in the whole list.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import { reportParseWarning, withParseWarnings } from './parse-diagnostics';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function load(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const invalidJc = (value: string) => `<w:p><w:pPr><w:jc w:val="${value}"/></w:pPr></w:p>`;

describe('parse warnings', () => {
	it('keeps each warning once, in the order first raised', async () => {
		const { model } = await load(
			['b', 'a', 'b', 'c', 'a'].map((value) => invalidJc(`bad-${value}`)).join(''),
		);
		const jcWarnings = model.warnings.filter((warning) => warning.includes('w:jc'));
		expect(jcWarnings).toHaveLength(3);
		expect(jcWarnings.map((warning) => /bad-(\w)/.exec(warning)?.[1])).toEqual(['b', 'a', 'c']);
	});

	it('a nested sink and a sink shared by two sections keep their own warnings once each', () => {
		const outer: string[] = [];
		const inner: string[] = [];
		withParseWarnings(outer, () => {
			reportParseWarning('one');
			withParseWarnings(inner, () => {
				reportParseWarning('one');
				reportParseWarning('two');
			});
			reportParseWarning('one');
		});
		withParseWarnings(outer, () => reportParseWarning('one'));
		outer.push('pushed directly');
		withParseWarnings(outer, () => {
			reportParseWarning('pushed directly');
			reportParseWarning('three');
		});
		expect(outer).toEqual(['one', 'pushed directly', 'three']);
		expect(inner).toEqual(['one', 'two']);
	});

	it('30,000 distinct invalid values load about as fast as 30,000 copies of one', async () => {
		const count = 30_000;
		const timed = async (value: (index: number) => string) => {
			const body = Array.from({ length: count }, (_, index) => invalidJc(value(index))).join('');
			const started = performance.now();
			const { model } = await load(body);
			return {
				elapsed: performance.now() - started,
				warnings: model.warnings.filter((w) => w.includes('w:jc')).length,
			};
		};
		// The same parsing work either way; only the number of distinct warnings differs.
		const same = await timed(() => 'x');
		const distinct = await timed((index) => `x${index}`);
		expect(same.warnings).toBe(1);
		expect(distinct.warnings).toBe(count);
		// A scan of the whole list for each new warning makes the distinct document far slower.
		expect(distinct.elapsed).toBeLessThan(Math.max(3 * same.elapsed, 1_000));
	}, 60_000);
});
