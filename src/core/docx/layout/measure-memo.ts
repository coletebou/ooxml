import type { LayoutFontSpec, TextMeasurer } from './measure';

/** What one face (every field of a `LayoutFontSpec`) has measured so far. */
interface Face {
	widths: Map<string, number>;
	kerns?: Map<string, number>;
	lineHeight?: number;
	ascent?: number;
	/** The ascent Word counts when a list marker raises a line. */
	wordAscent?: number;
	averageCharWidth?: number | undefined;
}

interface Memo {
	/** The measurer whose answers are remembered. */
	source: TextMeasurer;
	faces: Map<string, Face>;
	/** Layout builds one spec per run and measures all its tokens with it: skip the key there. */
	bySpec: WeakMap<LayoutFontSpec, Face>;
	/** Widths and kerning pairs remembered, to bound the memory a long session can hold. */
	entries: number;
}

const memos = new WeakMap<TextMeasurer, Memo>();
const ENTRY_LIMIT = 200_000;

// One character each, so the flags of a key never run into each other.
const flag = (value: boolean | undefined) => (value === undefined ? '-' : value ? '1' : '0');
// A missing value is told apart from an empty one.
const optional = (value: string | undefined) => (value === undefined ? '\u0001' : value);

/**
 * Every field a measurer may read, separated, so specs that differ in any of them never share a
 * face. A field added to `LayoutFontSpec` must be added here.
 */
function faceKey(font: LayoutFontSpec): string {
	const fallback = font.fallback;
	const fallbackKey = fallback
		? `${optional(fallback.alternate)}\u0002${optional(fallback.panose)}\u0002${optional(fallback.generic)}`
		: '\u0001';
	return `${font.family}\0${optional(font.authoredFamily)}\0${fallbackKey}\0${font.sizePx}\0${flag(font.bold)}${flag(font.italic)}${flag(font.smallCaps)}${flag(font.complexScript)}\0${optional(font.kerning)}\0${optional(font.ligatures)}\0${optional(font.numSpacing)}\0${optional(font.numForm)}`;
}

function faceOf(memo: Memo, font: LayoutFontSpec): Face {
	let face = memo.bySpec.get(font);
	if (face) return face;
	const key = faceKey(font);
	face = memo.faces.get(key);
	if (!face) {
		face = { widths: new Map() };
		memo.faces.set(key, face);
	}
	memo.bySpec.set(font, face);
	return face;
}

function remember(memo: Memo, map: Map<string, number>, key: string, value: number): number {
	if (++memo.entries > ENTRY_LIMIT) {
		// Start over rather than track recency: a session this large measures new text anyway.
		memo.faces = new Map();
		memo.bySpec = new WeakMap();
		memo.entries = 0;
	}
	map.set(key, value);
	return value;
}

/**
 * `measurer` with every width, line height, ascent and average character width remembered per face
 * and text, for the lifetime of the returned object. Layout asks for the same few hundred widths (single glyphs and
 * kerning pairs above all) over a million times on a long document. The measurer must give the
 * same answer for the same text and face while the wrapper lives: a layout session is renewed
 * when font metrics change, and a single layout call never outlives a font load. Wrapping a
 * memoized measurer again shares its memory.
 */
export function memoizedMeasurer(
	measurer: TextMeasurer,
	extra: Partial<Pick<TextMeasurer, 'handlesGlyphFallback'>> = {},
): TextMeasurer {
	const memo: Memo = memos.get(measurer) ?? {
		source: measurer,
		faces: new Map(),
		bySpec: new WeakMap(),
		entries: 0,
	};
	const source = memo.source;
	const wrapped: TextMeasurer = {
		...extra,
		widthOf(text, font) {
			const widths = faceOf(memo, font).widths;
			const known = widths.get(text);
			return known ?? remember(memo, widths, text, source.widthOf(text, font));
		},
		lineHeightOf(font) {
			const face = faceOf(memo, font);
			return (face.lineHeight ??= source.lineHeightOf(font));
		},
	};
	if (source.ascentOf)
		wrapped.ascentOf = (font) => {
			const face = faceOf(memo, font);
			return (face.ascent ??= source.ascentOf!(font));
		};
	// The ascent a list marker raises its line by (line-metrics.ts reads it).
	if (source.wordAscentOf)
		wrapped.wordAscentOf = (font) => {
			const face = faceOf(memo, font);
			return (face.wordAscent ??= source.wordAscentOf!(font));
		};
	if (source.averageCharWidthOf)
		wrapped.averageCharWidthOf = (font) => {
			const face = faceOf(memo, font);
			if (!('averageCharWidth' in face)) face.averageCharWidth = source.averageCharWidthOf!(font);
			return face.averageCharWidth;
		};
	memos.set(wrapped, memo);
	return wrapped;
}

export function isMemoizedMeasurer(measurer: TextMeasurer): boolean {
	return memos.has(measurer);
}

/**
 * The kerning between two glyphs from `measure` (its three widths), remembered per face when
 * `measurer` is memoized: one lookup instead of three.
 */
export function memoizedPair(
	measurer: TextMeasurer,
	font: LayoutFontSpec,
	left: string,
	right: string,
	measure: () => number,
): number {
	const memo = memos.get(measurer);
	if (!memo) return measure();
	const face = faceOf(memo, font);
	const kerns = (face.kerns ??= new Map());
	const key = `${left}\0${right}`;
	const known = kerns.get(key);
	return known ?? remember(memo, kerns, key, measure());
}
