import type { NumberTypography } from '../number-typography';

/** A font as the measurer needs it; sizes are already in CSS pixels. */
export interface LayoutFontSpec extends NumberTypography {
	family: string;
	authoredFamily?: string;
	fallback?: import('../font-table').FontFallback;
	sizePx: number;
	bold?: boolean;
	italic?: boolean;
	kerning?: 'normal' | 'none';
	ligatures?: import('../ligatures').Ligatures;
	smallCaps?: boolean;
	/**
	 * Right-to-left complex-script text (`w:rtl`): Word does not draw a font it lacks with its Latin
	 * default faces here (see `cssFontStack`).
	 */
	complexScript?: boolean;
}

/** Injectable text measurer: a host supplies canvas or font tables, tests use the fake below. The engine never touches the DOM. */
export interface TextMeasurer {
	/** The host measures each glyph using its own font fallback chain. */
	handlesGlyphFallback?: boolean;
	/** Glyph width in CSS pixels, including the requested kerning mode, before scale/spacing. */
	widthOf(text: string, font: LayoutFontSpec): number;
	/** Natural single-spaced line height for `font`, in CSS pixels (ascent + descent + leading). */
	lineHeightOf(font: LayoutFontSpec): number;
	/** Height above the baseline within that line height; about 80% when not provided. */
	ascentOf?(font: LayoutFontSpec): number;
	/** The font's average character width (`OS/2` `xAvgCharWidth`) in CSS pixels, when known. */
	averageCharWidthOf?(font: LayoutFontSpec): number | undefined;
	/**
	 * The height above the baseline as Word counts it when a list marker raises a line, with the
	 * face's whole line gap above its ascent. Without it a marker counts in its line's height like
	 * the text beside it.
	 */
	wordAscentOf?(font: LayoutFontSpec): number;
}

/** A font's ascent and descent (together its single line height), for baseline alignment. */
export function fontMetrics(
	measurer: TextMeasurer,
	font: LayoutFontSpec,
): { ascent: number; descent: number } {
	const height = measurer.lineHeightOf(font);
	const ascent = Math.min(height, measurer.ascentOf?.(font) ?? height * 0.8);
	return { ascent, descent: height - ascent };
}

/**
 * Deterministic measurer for unit tests: fixed per-character advance and line
 * height derived only from font size, so line-breaking and pagination tests
 * never depend on host font metrics or canvas availability.
 */
export function createFakeMeasurer(
	options: { charWidthFactor?: number; lineHeightFactor?: number } = {},
): TextMeasurer {
	const charWidthFactor = options.charWidthFactor ?? 0.6;
	const lineHeightFactor = options.lineHeightFactor ?? 1.15;
	return {
		widthOf(text, font) {
			let width = 0;
			for (const ch of text) {
				if (ch === '\t' || ch === '\n') continue;
				width += font.sizePx * charWidthFactor * (font.bold ? 1.08 : 1) * (ch === ' ' ? 0.6 : 1);
			}
			return width;
		},
		lineHeightOf(font) {
			return font.sizePx * lineHeightFactor;
		},
	};
}
