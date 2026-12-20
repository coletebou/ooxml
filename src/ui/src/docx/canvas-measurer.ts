import {
	angsanaNewWidthEm,
	createFakeMeasurer,
	cssFontStack,
	wordFaceVerticalMetrics,
	wordOwnVerticalMetrics,
	ligatureCss,
	symbolBulletWidthEm,
	type LayoutFontSpec,
	type TextMeasurer,
} from 'ooxml-core/docx/layout';
import { smallCapsRuns } from 'ooxml-core/docx/ui';
import { usesSyntheticItalic } from './print-font-style';
import {
	designAscentEm,
	designLineHeightEm,
	typoLineGapEm,
	wordEastAsianLineMetrics,
} from 'ooxml-core/text';
import {
	createReferenceTextMeasurer,
	REFERENCE_FONT_PX,
	type ReferenceTextMeasurer,
} from '../fonts/reference-measure';
import { isFontFamilyInstalledLocally } from '../fonts/webfonts-browser';

/**
 * The CSS normal line, in ems, of the Office faces whose hhea ascender, descender and gap make a
 * box more than 3% off their Windows one, as a browser reading hhea metrics measures them.
 * Segoe UI Emoji: `hhea` ascender 1491, descender 431 and line gap 269 of 2048 units, read from
 * the `hhea` table of the Windows font file (Windows build 26300; its `OS/2` `usWinAscent` and
 * `usWinDescent`, 2210 + 514, are the 1.079 + 0.251 em of the Office metrics table).
 */
const HHEA_LINE_EM = new Map([['segoe ui emoji', (1491 + 431 + 269) / 2048]]);

export interface CanvasMeasurerOptions {
	/**
	 * Measure widths at the drawn size, as the browser lays DOM text out, instead of Word's exact
	 * widths. For spans the browser draws itself (the editing view's scaled text), which must
	 * match its layout even where it hints advances to whole pixels (Linux Chromium).
	 */
	drawnWidths?: boolean;
}

/**
 * Browser measurer backed by an offscreen `<canvas>` 2D context. Falls back to
 * the fake measurer's formula if no canvas is available (SSR, jsdom without
 * canvas support), so callers never need to branch on environment.
 */
export function createCanvasMeasurer(options: CanvasMeasurerOptions = {}): TextMeasurer {
	let context: CanvasRenderingContext2D | null | undefined;
	let reference: ReferenceTextMeasurer | undefined;
	const widthCache = new Map<string, number>();
	const unitWidthCache = new Map<string, number>();
	const metricCache = new Map<string, { ascent: number; height: number; wordAscent: number }>();
	const stackCache = new Map<string, string>();
	const fallback = createFakeMeasurer();
	let angsanaInstalled: boolean | undefined;
	const ctx = (): CanvasRenderingContext2D | null => {
		if (context !== undefined) return context;
		try {
			context =
				typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d');
		} catch {
			context = null;
		}
		return context;
	};
	// Widths and metrics are measured at a reference size and scaled (fonts/reference-measure).
	// The browser rounds a font's ascender, descender and line box to whole pixels: at 100 px that
	// cost Century Gothic 0.6% of its line height (1.22 em for Word's 1.2261), enough to fit one
	// more line on a page than Word (#383). Text measured at its own size comes back narrow: Chromium
	// measures 11 pt (14.6667 px) at 14.66 px (#445).
	const measure = (c: CanvasRenderingContext2D) =>
		(reference ??= createReferenceTextMeasurer(c, document));
	// Complex-script text in a font Word lacks takes another stack than Latin text (cssFontStack).
	const faceName = (font: LayoutFontSpec) =>
		font.complexScript ? `${font.family}\u0001cs` : font.family;
	const fontStack = (font: LayoutFontSpec) => {
		const stackKey = `${faceName(font)}\u0000${font.fallback ?? ''}`;
		let stack = stackCache.get(stackKey);
		if (stack === undefined) {
			stack = cssFontStack(font.family, font.fallback, font.complexScript);
			if (stackCache.size >= 256) stackCache.delete(stackCache.keys().next().value!);
			stackCache.set(stackKey, stack);
		}
		return stack;
	};
	const fontString = (font: LayoutFontSpec, sizePx = font.sizePx) =>
		`${font.italic && (options.drawnWidths || !usesSyntheticItalic(font.family, font.bold, font.italic)) ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${sizePx}px ${fontStack(font)}`;
	const metricsOf = (c: CanvasRenderingContext2D, font: LayoutFontSpec) => {
		// Measure a reference size once per face. Canvas rounds the ascender and descender
		// separately and doesn't include the font's line gap; the span's line box does. That gap is
		// the typographic one for a font with USE_TYPO_METRICS, split above and below the text, and
		// otherwise the hhea leading the Windows metrics leave out, which Word puts all above the
		// ascent (#382: Times New Roman and Arial first lines sat up to 1.6 pt high with it split).
		const faceKey = `${faceName(font)}\u0000${font.fallback ?? ''}\u0000${font.bold ? 1 : 0}${font.italic ? 1 : 0}`;
		const cached = metricCache.get(faceKey);
		if (cached) return cached;
		const key = fontString(font, REFERENCE_FONT_PX);
		const prevFont = c.font;
		c.font = key;
		const measured = c.measureText('Mg');
		if (prevFont) c.font = prevFont;
		// Firefox draws the reference size at 2000 px.
		const referencePx = measure(c).referencePx;
		const ascent = measured.fontBoundingBoxAscent ?? referencePx * 0.95;
		const fontBox = ascent + (measured.fontBoundingBoxDescent ?? referencePx * 0.27);
		const span = document.createElement('span');
		span.style.cssText =
			'position:fixed;visibility:hidden;display:inline-block;padding:0;border:0;margin:0';
		span.style.font = key;
		span.style.lineHeight = 'normal';
		span.textContent = 'Mg';
		document.body?.append(span);
		let height: number;
		try {
			height = span.getBoundingClientRect().height || fontBox;
		} finally {
			span.remove();
		}
		// A face whose fallback measures its line wrong carries its own line height. The browser still
		// draws the fallback face, centred in the taller box as CSS centres it, so the ascent stays
		// the browser's plus half the extra and the baseline is where the glyph lands.
		const design = designLineHeightEm(font.family);
		if (design !== undefined) height = design * referencePx;
		const gap = height - fontBox;
		const above = design !== undefined || typoLineGapEm(font.family) > 0 ? gap / 2 : gap;
		const metrics = {
			ascent: (ascent + above) / referencePx,
			height: height / referencePx,
			// Word counts a face's whole line gap above its ascent when a list marker raises a line; a
			// face with design metrics carries its own ascent.
			wordAscent: designAscentEm(font.family) ?? (ascent + Math.max(0, gap)) / referencePx,
		};
		// Word lays an Office font's line out on its Windows metrics (and the hhea leading past
		// them): ascent + descent + leading from the Office table. A browser that reads the hhea
		// ascender and descender instead (Chromium on Linux) splits Calibri's 1950 + 550 units as
		// 1536 + 452 of gap above and 512 below, each line's baseline 0.019 em low and a Symbol
		// bullet's line 0.019 em short (M-104); and it makes Corbel's line its hhea 2473 units
		// rather than Windows' 2500, 1.1% short (2149). When the browser's box is within 3% of the
		// table's, the table's height and descent place the line; a box further off is another
		// face than the one the table describes. The table of a font's alternate or of Word's
		// default face describes the face the browser measured only when the boxes agree: a font
		// the browser has (Roboto Light, alternate Times New Roman, in 52; Source Sans Pro, taken
		// for a font Word draws with Calibri, in 3270) keeps its own height, as in Word, which
		// has these fonts too; only its descent may follow the table.
		const word = wordFaceVerticalMetrics(font.family, font.fallback);
		// A face with design metrics keeps them: the table does not move its line.
		if (word && !word.lineGap && design === undefined) {
			const total = word.ascent + word.descent;
			const off = Math.abs(metrics.height - total);
			const own = wordOwnVerticalMetrics(font.family) !== undefined;
			// A face whose hhea box is not its Windows one: the browser's box matching the hhea box
			// is the face the table describes (Segoe UI Emoji: hhea 0.728 + 0.210 + 0.131, Windows
			// 1.079 + 0.251, the line Word gives an emoji: R-emoji-ligne).
			const hhea = own ? HHEA_LINE_EM.get(font.family.trim().toLowerCase()) : undefined;
			if (hhea !== undefined && Math.abs(metrics.height - hhea) < 0.005 * hhea) {
				metrics.height = total;
				metrics.ascent = word.ascent;
			}
			// The table keeps four decimals: within them, the browser's box is the table's already.
			const heightOff = off > 0.002;
			const descentOff = Math.abs(metrics.height - metrics.ascent - word.descent) > 0.002;
			if (off < (own ? 0.03 * total : 0.005) && (heightOff || descentOff)) {
				if (heightOff && own) metrics.height = total;
				metrics.ascent = metrics.height - word.descent;
			}
		}
		// Word gives a legacy East Asian font (MS Gothic, MS Mincho, SimSun…) a line 0.3 em taller
		// than its glyph box, as the PDF export's file measurer does: a browser reads 1 em.
		const eastAsian = wordEastAsianLineMetrics(font.family);
		if (eastAsian) {
			metrics.ascent = eastAsian.ascent;
			metrics.height = eastAsian.ascent + eastAsian.descent;
		}
		if (metricCache.size >= 256) metricCache.delete(metricCache.keys().next().value!);
		metricCache.set(faceKey, metrics);
		return metrics;
	};
	const measurer: TextMeasurer = {
		get handlesGlyphFallback() {
			return ctx() !== null;
		},
		widthOf(text, font) {
			const c = ctx();
			if (!c) return fallback.widthOf(text, font);
			// Word draws small caps as capitals at 0.8 of the size (#450), not as the browser's
			// small-cap glyphs or synthesized capitals, so each piece is measured as capitals.
			if (font.smallCaps)
				return smallCapsRuns(text, font.sizePx).reduce(
					(sum, run) =>
						sum + measurer.widthOf(run.text, { ...font, sizePx: run.sizePx, smallCaps: false }),
					0,
				);
			if (!options.drawnWidths && font.family.trim().toLowerCase() === 'angsana new') {
				angsanaInstalled ??= isFontFamilyInstalledLocally(font.family);
				if (!angsanaInstalled) {
					const em = angsanaNewWidthEm(text, !!font.bold, !!font.italic);
					if (em !== undefined) return em * font.sizePx;
				}
			}
			// Word lays a Symbol bullet out at Symbol's width, whatever face draws its picture here.
			if (!options.drawnWidths) {
				const symbolEm = symbolBulletWidthEm(text, font.family);
				if (symbolEm !== undefined) return symbolEm * font.sizePx;
			}
			const kerning = font.kerning ?? 'auto';
			const ligatures = font.ligatures ?? 'auto';
			if (!options.drawnWidths) {
				// Width per px is independent of sizePx, so caching it reuses measurements across sizes.
				const unitKey = `${faceName(font)}\u0000${font.fallback ?? ''}\u0000${font.bold ? 1 : 0}${font.italic ? 1 : 0}\u0000${kerning}\u0000${ligatures}\u0000${text}`;
				let perPx = unitWidthCache.get(unitKey);
				if (perPx === undefined) {
					const shaping = {
						kerning,
						// Word joins no ligatures unless a run asks for them (w14:ligatures, #444).
						ligatures:
							font.ligatures === undefined || font.ligatures === 'none'
								? 'none'
								: ligatureCss(font.ligatures),
					} as const;
					perPx = measure(c).widthPerPx(text, (sizePx) => fontString(font, sizePx), shaping);
					if (unitWidthCache.size >= 20000)
						unitWidthCache.delete(unitWidthCache.keys().next().value!);
					unitWidthCache.set(unitKey, perPx);
				}
				return perPx * font.sizePx;
			}
			const key = `${faceName(font)}\u0000${font.fallback ?? ''}\u0000${font.sizePx}\u0000${font.bold ? 1 : 0}${font.italic ? 1 : 0}\u0000${kerning}\u0000${ligatures}\u0000${text}`;
			const cached = widthCache.get(key);
			if (cached !== undefined) return cached;
			const shaping = {
				kerning,
				// Word joins no ligatures unless a run asks for them (w14:ligatures, #444).
				ligatures:
					font.ligatures === undefined || font.ligatures === 'none'
						? 'none'
						: ligatureCss(font.ligatures),
			} as const;
			const width = measure(c).widthAt(text, fontString(font), shaping);
			if (widthCache.size >= 20000) widthCache.delete(widthCache.keys().next().value!);
			widthCache.set(key, width);
			return width;
		},
		ascentOf(font) {
			const c = ctx();
			if (!c) return fallback.lineHeightOf(font) * 0.8;
			return metricsOf(c, font).ascent * font.sizePx;
		},
		lineHeightOf(font) {
			const c = ctx();
			if (!c) return fallback.lineHeightOf(font);
			return metricsOf(c, font).height * font.sizePx;
		},
		wordAscentOf(font) {
			const c = ctx();
			if (!c) return fallback.lineHeightOf(font) * 0.8;
			return metricsOf(c, font).wordAscent * font.sizePx;
		},
	};
	return measurer;
}
