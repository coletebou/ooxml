// @vitest-environment jsdom
// Word writes its check box glyphs in MS Gothic or Segoe UI Symbol, and neither face exists in a
// browser. The face the browser falls back to measured the line, so a check box row in a form table
// came out at the height of its Calibri text, shorter than Word's, and the page below it moved up.
import { describe, expect, it, vi } from 'vitest';
import { createCanvasMeasurer } from './canvas-measurer';

// The fallback face, as the browser reports it at 1000 px: a 1.0 em box, ascent 0.88 em.
const fallbackBox = () => ({ width: 20, fontBoundingBoxAscent: 880, fontBoundingBoxDescent: 120 });

function withCanvas(run: (measureText: ReturnType<typeof vi.fn>) => void) {
	const measureText = vi.fn(fallbackBox);
	const context = vi
		.spyOn(HTMLCanvasElement.prototype, 'getContext')
		.mockReturnValue({ measureText } as unknown as CanvasRenderingContext2D);
	try {
		run(measureText);
	} finally {
		context.mockRestore();
	}
}

// Word's MS Gothic line is 332/256 em (220 + 36 of 256 units and 38 more above and below, the line
// every legacy East Asian face gets), 14.27 pt at 11 pt, or 14.25 pt to a quarter point.
const MS_GOTHIC_EM = 332 / 256;

describe('canvas measurer line metrics for the check box faces', () => {
	it('makes an MS Gothic line 14.25 pt and a Segoe UI Symbol line 14.63 pt at 11 pt, as Word does', () => {
		withCanvas(() => {
			const measurer = createCanvasMeasurer();
			const size = 11 * (4 / 3);
			const gothic = measurer.lineHeightOf({ family: 'MS Gothic', sizePx: size });
			expect(gothic).toBeCloseTo(MS_GOTHIC_EM * size, 4);
			expect((gothic * 3) / 4).toBeCloseTo(14.25, 1);
			expect(measurer.lineHeightOf({ family: 'Segoe UI Symbol', sizePx: size })).toBeCloseTo(
				((2210 + 514) / 2048) * 11 * (4 / 3),
				4,
			);
		});
	});

	it('scales with the font size', () => {
		withCanvas(() => {
			const measurer = createCanvasMeasurer();
			expect(measurer.lineHeightOf({ family: 'ms gothic', sizePx: 20 })).toBeCloseTo(
				20 * MS_GOTHIC_EM,
				4,
			);
		});
	});

	it("counts Word's ascent for a check box face used as a list marker", () => {
		withCanvas(() => {
			const measurer = createCanvasMeasurer();
			const size = 11 * (4 / 3);
			expect(measurer.wordAscentOf?.({ family: 'MS Gothic', sizePx: size })).toBeCloseTo(
				1.01 * size,
				4,
			);
			expect(measurer.wordAscentOf?.({ family: 'Segoe UI Symbol', sizePx: size })).toBeCloseTo(
				(2210 / 2048) * size,
				4,
			);
		});
	});

	it('still measures a face it has no Word height for from the browser', () => {
		withCanvas(() => {
			const measurer = createCanvasMeasurer();
			expect(measurer.lineHeightOf({ family: 'Example Sans', sizePx: 16 })).toBeCloseTo(16, 4);
		});
	});
});
