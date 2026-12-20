// @vitest-environment jsdom
// An Arial Narrow line is as tall as Arial Narrow makes it. The face a browser falls back to sets
// USE_TYPO_METRICS, so the browser measured its line as the typo box (about 1.07 em, not 1.15) and
// every Arial Narrow row drew a pixel short. The browser still draws that face, centred in the
// taller box, so the baseline stays where it lands.
import { describe, expect, it, vi } from 'vitest';
import { createCanvasMeasurer } from './canvas-measurer';

// What the fallback face reports at 1000 px: a 1.0 em typo box, ascent 0.8 em.
const TYPO_ASCENT = 0.8;
const TYPO_BOX = 1.0;
const typoBox = () => ({
	width: 20,
	fontBoundingBoxAscent: TYPO_ASCENT * 1000,
	fontBoundingBoxDescent: (TYPO_BOX - TYPO_ASCENT) * 1000,
});

/** The fonts the canvas measured text in, as the measurer set them, in order. */
function withCanvas(run: (fonts: string[]) => void) {
	const fonts: string[] = [];
	const context = {
		font: '',
		measureText() {
			fonts.push(this.font);
			return typoBox();
		},
	};
	const spy = vi
		.spyOn(HTMLCanvasElement.prototype, 'getContext')
		.mockReturnValue(context as unknown as CanvasRenderingContext2D);
	try {
		run(fonts);
	} finally {
		spy.mockRestore();
	}
}

describe('canvas measurer line metrics for Arial Narrow', () => {
	it("makes an Arial Narrow line the font's own height, in every style", () => {
		withCanvas(() => {
			const measurer = createCanvasMeasurer();
			const size = 40 / 3;
			for (const style of [{}, { bold: true }, { italic: true }]) {
				const font = { family: 'Arial Narrow', sizePx: size, ...style };
				expect(measurer.lineHeightOf(font)).toBeCloseTo(size * (2350 / 2048), 4);
			}
		});
	});

	it('keeps the baseline where the browser draws the face: its ascent plus half the extra height', () => {
		withCanvas(() => {
			const measurer = createCanvasMeasurer();
			const font = { family: 'Arial Narrow', sizePx: 20 };
			const height = 2350 / 2048;
			expect(measurer.ascentOf!(font)).toBeCloseTo(20 * (TYPO_ASCENT + (height - TYPO_BOX) / 2), 4);
		});
	});

	it('still measures every other face from the browser', () => {
		withCanvas((fonts) => {
			const measurer = createCanvasMeasurer();
			expect(measurer.lineHeightOf({ family: 'Arial', sizePx: 16 })).toBeCloseTo(16 * TYPO_BOX, 4);
			// One measurement of the face itself: the others size the reference the measurer scales from.
			expect(fonts.filter((font) => font.includes('Arial'))).toHaveLength(1);
		});
	});
});
