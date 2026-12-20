// @vitest-environment jsdom
// Word kerns text only when its run turns kerning on (w:kern, "Kerning for fonts") and the text is
// at or above that size. The browser kerns by default, so lines without w:kern were measured and
// drawn narrower than Word's, and pages broke in other places. The measurer, the drawn fragments and
// the page and paper styles all default to unkerned, and a run shown in Original review mode keeps
// that default.
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { LayoutLine, LayoutResult } from 'ooxml-core/docx/layout';
import documentCss from './styles/document.css?raw';
import printCss from './styles/print.css?raw';
import { createCanvasMeasurer } from './canvas-measurer';
import { renderPrintLayout } from './print-layout';
import { NEUTRAL_FORMAT } from './review-run-marks';

afterEach(() => {
	vi.restoreAllMocks();
});

function render(fragments: LayoutLine['fragments']) {
	const result: LayoutResult = {
		approximations: [],
		pages: [
			{
				index: 0,
				sectionIndex: 0,
				pageInSection: 0,
				widthPx: 300,
				heightPx: 200,
				marginTopPx: 10,
				marginRightPx: 10,
				marginBottomPx: 10,
				marginLeftPx: 10,
				columns: [
					{
						xPx: 0,
						widthPx: 280,
						blocks: [
							{
								kind: 'paragraph',
								blockId: 'p1',
								yPx: 0,
								heightPx: 20,
								lines: [{ yPx: 0, heightPx: 20, sourceStart: 0, sourceEnd: 20, fragments }],
							},
						],
					},
				],
			},
		],
	};
	return [
		...renderPrintLayout(result).element.querySelectorAll<HTMLElement>('.dve-print-line > *'),
	];
}

const rule = (css: string, selector: string) =>
	new RegExp(`(^|\\n)${selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*\\{([^}]*)\\}`).exec(
		css,
	)?.[2] ?? '';

describe('kerning only where the document turns it on', () => {
	it('measures a font that names no kerning mode unkerned', () => {
		const modes: string[] = [];
		const context = {
			font: '',
			set fontKerning(mode: string) {
				modes.push(mode);
			},
			textRendering: 'auto',
			measureText: (text: string) => ({ width: text.length * 6 }),
		};
		vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(context as never);
		// The reference measurer measures on the canvas only for a face whose canvas width agrees with a
		// span's (it checks once, with a test string): the span's width is made to agree with the context's.
		vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(function (
			this: HTMLElement,
		) {
			const width = (this.textContent ?? '').length * 6;
			return { width, height: 0, top: 0, left: 0, right: width, bottom: 0, x: 0, y: 0 } as DOMRect;
		});
		const measurer = createCanvasMeasurer();
		measurer.widthOf('AV', { family: 'Arial', sizePx: 48 });
		measurer.widthOf('AV', { family: 'Arial', sizePx: 48, kerning: 'normal' });
		expect(modes).toEqual(['none', 'normal']);
	});

	it('draws a piece without w:kern unkerned, and a kerned piece kerned', () => {
		const [plain, kerned, small] = render([
			{
				text: 'AV',
				xPx: 0,
				widthPx: 30,
				runIndex: 0,
				sourceStart: 0,
				sourceEnd: 2,
				fontSizePt: 36,
			},
			{
				text: 'AV',
				xPx: 30,
				widthPx: 28,
				runIndex: 1,
				sourceStart: 2,
				sourceEnd: 4,
				fontSizePt: 36,
				kerningThresholdPt: 1,
			},
			{
				text: 'AV',
				xPx: 58,
				widthPx: 10,
				runIndex: 2,
				sourceStart: 4,
				sourceEnd: 6,
				fontSizePt: 10,
				kerningThresholdPt: 12,
			},
		]);
		expect(plain!.style.fontKerning).toBe('none');
		expect(kerned!.style.fontKerning).toBe('normal');
		expect(small!.style.fontKerning).toBe('none');
	});

	it('turns the browser default off on the page and the paper, so unstyled text is unkerned too', () => {
		expect(rule(printCss, '.dve-print-page')).toMatch(/font-kerning:\s*none/);
		expect(rule(documentCss, '.dve-paper')).toMatch(/font-kerning:\s*none/);
		// The flow view's header, footer and notes panes sit beside the paper and set their own font.
		expect(rule(documentCss, '.dve-header,\n.dve-footer')).toMatch(/font-kerning:\s*none/);
		expect(rule(documentCss, '.dve-notes')).toMatch(/font-kerning:\s*none/);
	});

	it('lets a run shown in Original review mode keep the unkerned default', () => {
		expect(NEUTRAL_FORMAT).toMatch(/font-kerning:inherit/);
	});
});
