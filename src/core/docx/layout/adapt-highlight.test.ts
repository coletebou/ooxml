// A run's highlight and shading are drawn behind its text, and automatic text takes its color from
// what is behind it, as in Word: white on a dark fill, black on a light one.
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import type { LayoutParagraph } from './input';
import { paragraph, styleRefFixture } from '../test-support/style-ref-fixture';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string, rPr: string) =>
	`<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const styles = `<w:styles xmlns:w="${w}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="character" w:styleId="Marked"><w:name w:val="Marked"/><w:rPr><w:highlight w:val="cyan"/></w:rPr></w:style></w:styles>`;

async function adaptRuns(inner: string) {
	const { model } = await loadDocx(
		await styleRefFixture({ body: paragraph('', undefined, inner), styles }),
	);
	const block = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutParagraph;
	return block.runs.filter((r) => r.text);
}

describe('run highlight and shading in Print Layout', () => {
	it('draws a highlight, from the run or its character style, in Word colors', async () => {
		const runs = await adaptRuns(
			run('plain ', '') +
				run('yellow ', '<w:highlight w:val="yellow"/>') +
				run('dark ', '<w:highlight w:val="darkGreen"/>') +
				run('styled ', '<w:rStyle w:val="Marked"/>') +
				run('cleared', '<w:rStyle w:val="Marked"/><w:highlight w:val="none"/>'),
		);
		expect(runs.map(({ text, background }) => ({ text, background }))).toEqual([
			{ text: 'plain ', background: undefined },
			{ text: 'yellow ', background: '#ffff00' },
			{ text: 'dark ', background: '#008000' },
			{ text: 'styled ', background: '#00ffff' },
			{ text: 'cleared', background: undefined },
		]);
	});

	it('draws run shading, with the highlight over it', async () => {
		const runs = await adaptRuns(
			run('shaded ', '<w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>') +
				run('auto ', '<w:shd w:val="clear" w:color="auto" w:fill="auto"/>') +
				run(
					'both',
					'<w:highlight w:val="yellow"/><w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>',
				),
		);
		expect(runs.map(({ text, background }) => ({ text, background }))).toEqual([
			{ text: 'shaded ', background: '#DDEEFF' },
			{ text: 'auto ', background: undefined },
			{ text: 'both', background: '#ffff00' },
		]);
	});

	it('draws automatic text white on a dark highlight or shading, as Word does', async () => {
		const runs = await adaptRuns(
			run('black ', '<w:highlight w:val="black"/>') +
				run('navy ', '<w:shd w:val="clear" w:color="auto" w:fill="102040"/>') +
				run('red', '<w:highlight w:val="darkBlue"/><w:color w:val="FF0000"/>') +
				run(' light', '<w:highlight w:val="yellow"/>') +
				run(' green', '<w:highlight w:val="green"/>'),
		);
		expect(runs.map(({ text, color }) => ({ text, color }))).toEqual([
			{ text: 'black ', color: '#ffffff' },
			{ text: 'navy ', color: '#ffffff' },
			{ text: 'red', color: '#FF0000' },
			{ text: ' light', color: '#000000' },
			{ text: ' green', color: '#000000' },
		]);
	});

	it('takes the color from the highlight, not the shading beneath it', async () => {
		const runs = await adaptRuns(
			run(
				'over dark',
				'<w:highlight w:val="yellow"/><w:shd w:val="clear" w:color="auto" w:fill="102040"/>',
			) +
				run(
					' over light',
					'<w:highlight w:val="darkBlue"/><w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>',
				),
		);
		expect(runs.map(({ text, color }) => ({ text, color }))).toEqual([
			{ text: 'over dark', color: '#000000' },
			{ text: ' over light', color: '#ffffff' },
		]);
	});

	it('sets automatic text black on a light highlight so a dark cell cannot turn it white', async () => {
		// With no color of its own the run would take the cell's white text and draw white on yellow.
		const runs = await adaptRuns(
			run('yellow', '<w:highlight w:val="yellow"/>') +
				run(' shaded', '<w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>') +
				run(' plain', ''),
		);
		expect(runs.map(({ text, color }) => ({ text, color }))).toEqual([
			{ text: 'yellow', color: '#000000' },
			{ text: ' shaded', color: '#000000' },
			{ text: ' plain', color: undefined },
		]);
	});
});
