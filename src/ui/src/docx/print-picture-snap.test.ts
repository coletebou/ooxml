// @vitest-environment jsdom
// A cropped picture, drawn through an SVG pattern, is snapped to whole pixels. At a fractional size
// the hairlines of a hatched drawing fall between pixels and print well below Word's ink; at whole
// pixels they match.
import { describe, expect, it } from 'vitest';
import { pictureElement } from './print-picture';

const cropped = (widthPx: number, heightPx: number) =>
	pictureElement(
		{
			partName: 'word/media/image1.png',
			contentType: 'image/png',
			widthPx,
			heightPx,
			pictureFill: { kind: 'picture', relId: 'rId1', crop: { cropBottom: 0.1 } },
		},
		(partName) => `blob:${partName}`,
	);

describe('a cropped picture drawn as SVG', () => {
	it('is snapped to whole pixels, box and svg alike', () => {
		const element = cropped(240.4, 120.6);
		expect(element.style.width).toBe('240px');
		expect(element.style.height).toBe('121px');
		const svg = element.querySelector('svg')!;
		expect(svg.getAttribute('width')).toBe('240');
		expect(svg.getAttribute('height')).toBe('121');
	});

	it('keeps a hairline-thin picture at least a pixel tall', () => {
		expect(cropped(624, 0.2).style.height).toBe('1px');
	});
});
