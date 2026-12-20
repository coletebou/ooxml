import type { LayoutFontSpec, TextMeasurer } from './measure';
import { gluedCarry, tokenPosition, type BreakToken, type TokenPosition } from './text-breaks';
import { findHyphenSplit, lineUsedWidthPx } from './hyphenate-line';
import { fittingWordPrefix } from './word-overflow';
import { paragraphShadowInsets } from './paragraph-shadow';
import { PARAGRAPH_BORDER_SIDE_INSET_PX, paragraphBorderIndents } from './adapt-paragraph-box';
import type { LayoutFragment, LayoutLine, LayoutParagraphFrame } from './result';
import type { LayoutObject, LayoutParagraph } from './input';
import { NO_TWIPS, ptToPx, twipsToPx } from './units';
import { legacyTextStartPx } from './legacy-marker';
import { contentControlTagMetrics } from './content-control-tag-metrics';
import { goesToCustomStop, placePositionalTab, placeTab } from './tab-stops';
import {
	fontOf,
	pairKerningPx,
	sameKerningFace,
	visibleHyphenText,
	runTextWidth,
	resolveIndents,
	tokenizeParagraph,
	prefixBeforeHangingMark,
	sourceLengthOf,
	type PlacedToken,
} from './paragraph-tokens';
import { lineMetrics, tokenExtent } from './line-metrics';
import { compressTagLine } from './tag-line-compress';
import {
	alignedTextWidth,
	alignFragments,
	alignSplitFragments,
	buildFragments,
	reorderBidiFragments,
} from './paragraph-fragments';
import { expectDefined } from '../expect-defined';
import { effectiveTextScalePercent } from '../simple-types';
import { cachedParagraphLayout } from './paragraph-cache';
import { SOFT_HYPHEN, stripSoftHyphens } from '../../text/hyphenation';

// Word 16 mode 15 justified line-breaking (issues #369, #381, #428, #691; Calibri, Arial and
// Courier New sweeps, 1 to 60 spaces, 7.5 to 24.5 pt).
// Each space may shrink by up to 1/4 of its width (rounded to 1/4096 pt) or expand by 1/2 of its
// width before hyphenation. Word compares keeping the overflowing word (shrinking the line's spaces
// by the overflow) against wrapping it (expanding the remaining spaces by word - overflow) using
// TeX-style integer cubic badness: floor(r^3 / 100000), where r = floor(1000 * delta / capacity).
/** 1/4096 pt expressed in CSS px (1 pt = 4/3 px): Word's integer advance unit (advance * half-pt). */
const JUSTIFY_UNITS_PER_PX = 3072;
const JUSTIFY_RATIO_SCALE = 1000;
const JUSTIFY_BADNESS_DIVISOR = 100_000;
/** Modern justification can widen interword spaces by half before considering a hyphen. */
const SPACE_EXPANSION_BEFORE_HYPHEN = 0.5;

function spaceShrinkUnits(spacePx: number): number {
	return Math.round(Math.round(spacePx * JUSTIFY_UNITS_PER_PX) / 4);
}

function spaceExpandUnits(spacePx: number): number {
	return Math.round(Math.round(spacePx * JUSTIFY_UNITS_PER_PX) / 2);
}

function justifyBadness(ratioMilli: number): number {
	return Math.floor((ratioMilli * ratioMilli * ratioMilli) / JUSTIFY_BADNESS_DIVISOR);
}

function squeezeUnitsWithinBadness(
	squeezeUnits: number,
	wordUnits: number,
	maxShrinkUnits: number,
	maxExpandUnits: number,
): boolean {
	if (squeezeUnits <= 0) return true;
	if (squeezeUnits > maxShrinkUnits) return false;
	if (maxExpandUnits <= 0) return true;
	const gapUnits = wordUnits - squeezeUnits;
	if (gapUnits <= 0) return false;
	const expandRatio = Math.floor((JUSTIFY_RATIO_SCALE * gapUnits) / maxExpandUnits);
	if (expandRatio >= JUSTIFY_RATIO_SCALE) return true;
	const shrinkRatio = Math.floor((JUSTIFY_RATIO_SCALE * squeezeUnits) / maxShrinkUnits);
	return justifyBadness(shrinkRatio) <= justifyBadness(expandRatio);
}

function fitsJustifiedSqueeze(
	overflowPx: number,
	wordPx: number,
	maxShrinkUnits: number,
	maxExpandUnits: number,
): boolean {
	if (maxShrinkUnits <= 0 || wordPx <= 0) return false;
	return squeezeUnitsWithinBadness(
		Math.round(overflowPx * JUSTIFY_UNITS_PER_PX),
		Math.round(wordPx * JUSTIFY_UNITS_PER_PX),
		maxShrinkUnits,
		maxExpandUnits,
	);
}

function maxJustifiedSqueezePx(
	wordPx: number,
	maxShrinkUnits: number,
	maxExpandUnits: number,
): number {
	if (maxShrinkUnits <= 0 || wordPx <= 0) return 0;
	if (maxExpandUnits <= 0) return maxShrinkUnits / JUSTIFY_UNITS_PER_PX;
	const wordUnits = Math.round(wordPx * JUSTIFY_UNITS_PER_PX);
	let lo = 0;
	let hi = maxShrinkUnits;
	while (lo < hi) {
		const mid = Math.floor((lo + hi + 1) / 2);
		if (squeezeUnitsWithinBadness(mid, wordUnits, maxShrinkUnits, maxExpandUnits)) lo = mid;
		else hi = mid - 1;
	}
	return lo / JUSTIFY_UNITS_PER_PX;
}

/** An inline object's width; a horizontal line spans a share of the paragraph's body width. */
function objectWidth(object: LayoutObject | undefined, bodyWidth: number): number {
	if (!object) return 0;
	if (object.rule) return bodyWidth * object.rule.fraction;
	const frame = object.inlinePictureFrame;
	if (frame) return (frame.sideways ? object.heightPx : object.widthPx) + frame.left + frame.right;
	const effect = object.inlineEffectExtentPx;
	return Math.max(0, object.widthPx + (effect?.left ?? 0) + (effect?.right ?? 0));
}

/**
 * How far a justified line holding `spaceCount` equal spaces `spacePx` wide in total may squeeze
 * them to keep a word `wordPx` wide (with the space before it) at its end.
 */
export function justifiedSqueezeBudgetPx(
	spacePx: number,
	spaceCount: number,
	wordPx: number,
): number {
	if (spacePx <= 0 || spaceCount <= 0) return 0;
	const count = Math.max(1, Math.round(spaceCount));
	const perSpacePx = spacePx / count;
	return maxJustifiedSqueezePx(
		wordPx,
		spaceShrinkUnits(perSpacePx) * count,
		spaceExpandUnits(perSpacePx) * (count - 1),
	);
}

/**
 * The squeeze budget for the part of a word after a hyphen or dash, `partPx` wide: breaking after
 * the dash keeps all spaces on the line, so shrinking and expanding share the same space count.
 */
export function justifiedSqueezeAfterDashPx(spacePx: number, partPx: number): number {
	if (spacePx <= 0) return 0;
	return maxJustifiedSqueezePx(partPx, spaceShrinkUnits(spacePx), spaceExpandUnits(spacePx));
}

/** A hyphen (U+002D), en dash (U+2013) and em dash (U+2014): a line may break after each. */
const DASHES = new Set([0x2d, 0x2013, 0x2014]);

/** Whether `text` ends with a hyphen or dash a line may break after. */
function endsWithDash(text: string): boolean {
	return DASHES.has(text.charCodeAt(text.length - 1));
}

export interface ParagraphLayoutResult {
	/** Lines with `yPx` relative to the paragraph box's own top (0 for the first line). */
	lines: LayoutLine[];
	spacingBeforePx: number;
	spacingAfterPx: number;
	contentHeightPx: number;
	/** Indices (into `lines`) after which an explicit page break token was consumed. */
	pageBreakAfterLine: Set<number>;
	/** Indices after which an explicit column break token was consumed. */
	columnBreakAfterLine: Set<number>;
	/** Space above the first line and below the last taken by top and bottom borders. */
	insetTopPx: number;
	insetBottomPx: number;
	frame?: LayoutParagraphFrame;
}

/**
 * Lays out one paragraph's lines within `contentWidthPx` (the column/table
 * cell width available to the paragraph, before indents are subtracted).
 * Page and column breaks are reported back as line indices; the page-flow
 * stage decides what to do with them (start a new page/column) since only it
 * knows the current page/column state.
 */
/**
 * Space taken from one line by wrapped floating pictures: insets from the line's left and right
 * (beyond the paragraph indents) and a gap to skip first (text below a picture). `yPx` is the
 * line's top relative to the paragraph's first line. `firstLine` remains true when retrying that
 * line below a float.
 */
export type LineBoxFn = (
	yPx: number,
	heightPx: number,
	firstLine?: boolean,
	/** How far down to retry a line a wrap contour blocks (a single line height of its text). */
	stepPx?: number,
	/** The line holds only the paragraph mark (an empty paragraph). */
	markOnly?: boolean,
) => {
	leftInsetPx: number;
	rightInsetPx: number;
	gapBeforePx: number;
	pageSpanningWrap?: true;
	besideWrappedDrawing?: true;
	ownBottomClampedWrap?: true;
	clearsLegacyFloatingTable?: true;
	/** A picture the line runs around: text fills the space before it, then the space after it. */
	hole?: { startPx: number; endPx: number };
};

export function layoutParagraph(
	paragraph: LayoutParagraph,
	contentWidthPx: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	lineBox?: LineBoxFn,
	startToken: TokenPosition = 0,
	suppressHyphenOnLines?: ReadonlySet<number>,
): ParagraphLayoutResult {
	if (lineBox || suppressHyphenOnLines)
		return measureParagraph(
			paragraph,
			contentWidthPx,
			measurer,
			note,
			lineBox,
			startToken,
			suppressHyphenOnLines,
		);
	return cachedParagraphLayout(measurer, paragraph, contentWidthPx, startToken, note, (report) =>
		measureParagraph(paragraph, contentWidthPx, measurer, report, undefined, startToken),
	);
}

function measureParagraph(
	paragraph: LayoutParagraph,
	contentWidthPx: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	lineBox?: LineBoxFn,
	startToken: TokenPosition = 0,
	suppressHyphenOnLines?: ReadonlySet<number>,
): ParagraphLayoutResult {
	const rtl = paragraph.direction === 'rtl';
	const { leftPx, rightPx, firstLineExtraPx: initialIndent } = resolveIndents(paragraph);
	const bodyWidth = Math.max(1, contentWidthPx - leftPx - rightPx);
	const fonts = paragraph.runs.map(fontOf);
	const { tokens, runOffsets } = tokenizeParagraph(paragraph);
	const halfAverageSqueeze = paragraph.squeezeSpacesToHalfAverage === true;
	if (halfAverageSqueeze) {
		// Word does not wrap at a literal hyphen in this compatibility mode (#858).
		// Use the same character-level overflow path as a word split across runs.
		for (let index = 1; index < tokens.length; index++) {
			const token = tokens[index];
			const previous = tokens[index - 1];
			if (
				token?.kind !== 'word' ||
				previous?.kind !== 'word' ||
				!previous.text.endsWith('-') ||
				(previous.text.length === 1 && previous.glue !== 'word')
			)
				continue;
			const before = paragraph.runs[previous.runIndex];
			const after = paragraph.runs[token.runIndex];
			if (before?.synthetic || before?.marker || after?.synthetic || after?.marker) continue;
			token.glue ??= 'word';
		}
	}
	const startIndex = typeof startToken === 'number' ? startToken : startToken.index;
	const isPageOrColumnBreak = (token: BreakToken | undefined) =>
		token?.kind === 'pageBreak' || token?.kind === 'columnBreak';
	// Word lays the text that follows page or column breaks opening a paragraph out as its first
	// line, with the first-line or hanging indent (Word 16, modes 14 and 15). A line break does not.
	const firstLineExtraPx =
		!startToken ||
		(typeof startToken === 'number' && tokens.slice(0, startIndex).every(isPageOrColumnBreak))
			? initialIndent
			: 0;
	let firstLineIndex = 0;
	const originalWordStarts = new Map<number, number>();
	const resumeWord = (index: number, offset: number) => {
		const word = tokens[index];
		if (word?.kind !== 'word') return;
		const { glue: _glue, ...rest } = word;
		originalWordStarts.set(index, originalWordStarts.get(index) ?? word.sourceStart);
		tokens[index] = {
			...rest,
			sourceStart: word.sourceStart + offset,
			text: word.text.slice(offset),
		};
	};
	if (typeof startToken !== 'number') resumeWord(startToken.index, startToken.offset);
	else if (startToken && tokens[startToken]?.glue === 'word') resumeWord(startToken, 0);
	const globalOffset = (token: BreakToken, advance = 0) => {
		const run = expectDefined(paragraph.runs[token.runIndex], 'source run');
		const length = sourceLengthOf(run);
		const offset = run.synthetic
			? 0
			: Math.max(
					0,
					Math.min(
						length,
						Math.round(((token.sourceStart + advance) * length) / Math.max(1, run.text.length)),
					),
				);
		return expectDefined(runOffsets[token.runIndex], 'run offset index') + offset;
	};
	const effectiveAlign = paragraph.align ?? (paragraph.direction === 'rtl' ? 'right' : 'left');

	const lines: LayoutLine[] = [];
	const pageBreakAfterLine = new Set<number>();
	const columnBreakAfterLine = new Set<number>();

	let placed: PlacedToken[] = [];
	let lineWidthPx = 0;
	// Width and shrink/expand capacities (in 1/4096 pt) of the spaces on the current line.
	let lineSpacePx = 0;
	let lineSpaceShrinkUnits = 0;
	let lineSpaceExpandUnits = 0;
	// How far the line's spaces may shrink before mode 15, each to half its font's average
	// character width (#751).
	let lineSpaceHalfAverageShrinkPx = 0;
	// Width of the tags on the line that Word does not count when it breaks it (#415).
	let lineUncountedPx = 0;
	const compressedLines = new Set<number>();
	// Where the current line continues past a picture, and how far its later fragments move for it.
	let jump: { index: number; shiftPx: number } | undefined;
	// How far a line holding a positional tab relative to the margins may reach: to the margin.
	let marginReachPx = 0;
	// Where the text after the line's last right, centre or decimal tab ends (see `TabPlacement`).
	let alignedEndPx: number | undefined;
	// Whether the current line holds a right, centre or decimal tab.
	let lineHasAlignedTab = false;
	/** The tab being placed follows a right, centre or decimal tab on its line. */
	let followsAlignedTab = false;
	// The current line holds a tab past its right limit that stays on it (`tabsPastMarginStayOnLine`):
	// the rest of the line is not wrapped.
	let pastMargin = false;
	let consecutiveHyphens = 0;
	let tokenCursor: TokenPosition = startToken;
	// The font of the line break that ends the line being flushed.
	let lineBreakFont: LayoutFontSpec | undefined;
	let firstToken: TokenPosition = startToken;
	const wordPosition = (index: number, token: BreakToken, advance = 0): TokenPosition => {
		const start = originalWordStarts.get(index) ?? token.sourceStart;
		const offset = token.sourceStart - start + advance;
		return tokenPosition(index, offset);
	};

	// Per-line boxes around wrapped floats, computed when each line starts (its top is then known).
	const boxes: {
		leftInsetPx: number;
		rightInsetPx: number;
		gapBeforePx: number;
		pageSpanningWrap?: true;
		besideWrappedDrawing?: true;
		ownBottomClampedWrap?: true;
		clearsLegacyFloatingTable?: true;
		splitAt?: number;
		hole?: { startPx: number; endPx: number };
	}[] = [];
	let runningY = 0;
	// What the lines' tags raise them by without adding to their height (#427, #434).
	let tagLiftPx = 0;
	const naturalGuess = measurer.lineHeightOf(fonts[0] ?? fontOf({ text: '' }));
	const gridPitch = paragraph.lineSpacingRule === 'exact' ? undefined : paragraph.gridLinePitchPx;
	const guessHeight =
		paragraph.lineSpacingRule === 'exact' && paragraph.lineSpacingTwips !== undefined
			? twipsToPx(paragraph.lineSpacingTwips)
			: gridPitch
				? Math.ceil(naturalGuess / gridPitch) * gridPitch
				: naturalGuess;
	// Word retries a line a wrap contour blocks one single line height of its text lower each time.
	const contourStepPx = lineBox
		? Math.max(naturalGuess, ...fonts.map((font) => measurer.lineHeightOf(font)))
		: undefined;
	// A paragraph with no content: its only line is the paragraph mark.
	const markOnly =
		!!lineBox &&
		!tokens
			.slice(startIndex)
			.some(
				(token) =>
					token.kind === 'object' ||
					token.kind === 'tab' ||
					token.kind === 'space' ||
					(token.kind === 'word' && token.text.length > 0),
			);
	const boxFor = (lineIndex: number) => {
		if (!boxes[lineIndex]) {
			let gap = 0;
			let ownBottomClampedWrap = false;
			let clearsLegacyFloatingTable = false;
			let box = lineBox?.(runningY, guessHeight, lineIndex === 0, contourStepPx, markOnly);
			// Skipping below one picture can reach another; settle within a few steps.
			for (let step = 0; box && box.gapBeforePx > 0 && step < 8; step++) {
				gap += box.gapBeforePx;
				ownBottomClampedWrap ||= box.ownBottomClampedWrap === true;
				clearsLegacyFloatingTable ||= box.clearsLegacyFloatingTable === true;
				box = lineBox!(runningY + gap, guessHeight, lineIndex === 0, contourStepPx, markOnly);
			}
			boxes[lineIndex] = {
				leftInsetPx: box?.leftInsetPx ?? 0,
				rightInsetPx: box?.rightInsetPx ?? 0,
				gapBeforePx: gap,
				...(box?.besideWrappedDrawing ? { besideWrappedDrawing: true } : {}),
				...(box?.pageSpanningWrap ? { pageSpanningWrap: true } : {}),
				...(ownBottomClampedWrap ? { ownBottomClampedWrap: true } : {}),
				...(clearsLegacyFloatingTable ? { clearsLegacyFloatingTable: true } : {}),
				...(box?.hole ? { hole: box.hole } : {}),
			};
		}
		return expectDefined(boxes[lineIndex], 'line box');
	};
	/**
	 * Where a line's text starts, from the column's left edge: the paragraph's indent (plus the
	 * first-line offset) or the edge of a wrapped float, whichever is further in. The indent is
	 * not added to the float's edge: Word measures it from the margin.
	 */
	const leftIndent = (lineIndex: number) =>
		leftPx + (!rtl && lineIndex === firstLineIndex ? firstLineExtraPx : 0);
	const lineStart = (lineIndex: number) => {
		const indented = leftIndent(lineIndex);
		const inset = boxFor(lineIndex).leftInsetPx;
		// Only beside a float does its edge limit the indent; negative indents stay in the margin.
		return inset > 0 ? Math.max(indented, inset) : indented;
	};
	const lineEnd = (lineIndex: number) => {
		const indented = rightPx + (rtl && lineIndex === firstLineIndex ? firstLineExtraPx : 0);
		const inset = boxFor(lineIndex).rightInsetPx;
		return inset > 0 ? Math.max(indented, inset) : indented;
	};
	const availableWidth = (lineIndex: number) =>
		Math.max(1, contentWidthPx - lineStart(lineIndex) - lineEnd(lineIndex));
	const balancedSpacePx = (balanced: 'average' | number, font: LayoutFontSpec | undefined) =>
		font === undefined
			? undefined
			: balanced === 'average'
				? measurer.averageCharWidthOf?.(font)
				: balanced * font.sizePx;
	const tokenWidth = (token: BreakToken): number => {
		const run = token.kind === 'word' ? paragraph.runs[token.runIndex] : undefined;
		const font = fonts[token.runIndex];
		if (run?.contentControlTag) {
			if (run.contentControlTag === 'end' && !run.blockContentControlTag)
				return ptToPx(contentControlTagMetrics.inlineEndWidthPt);
			return Math.max(
				ptToPx(contentControlTagMetrics.minLabelWidthPt),
				runTextWidth(run.text, run, measurer, font) +
					ptToPx(contentControlTagMetrics.labelPaddingPt),
			);
		}
		// A picture bullet takes its picture's width, not the fallback glyph's.
		if (run?.marker?.widthPx !== undefined && token.kind === 'word' && token.sourceStart === 0)
			if (token.text === run.text.slice(0, run.marker.length)) return run.marker.widthPx;
		return token.kind === 'word' || token.kind === 'space'
			? runTextWidth(
					token.text,
					expectDefined(paragraph.runs[token.runIndex], 'token run'),
					measurer,
					font,
				)
			: token.kind === 'object'
				? objectWidth(paragraph.runs[token.runIndex]?.object, bodyWidth)
				: 0;
	};
	/**
	 * Pair adjustments belong to the advance of the glyph on their left. A word can
	 * kern across a paint-only run boundary, including its pair with a neighboring space.
	 */
	const pairKernCache = new Map<string, number>();
	const lastChar = (raw: string): string => {
		const text = raw.includes('\u00ad') || raw.includes('\u2011') ? visibleHyphenText(raw) : raw;
		const len = text.length;
		if (len === 0) return '';
		const lastCode = text.charCodeAt(len - 1);
		if (lastCode >= 0xdc00 && lastCode <= 0xdfff && len >= 2) return text.slice(len - 2);
		return text.charAt(len - 1);
	};
	const firstChar = (raw: string): string => {
		const text = raw.includes('\u00ad') || raw.includes('\u2011') ? visibleHyphenText(raw) : raw;
		const len = text.length;
		if (len === 0) return '';
		const firstCode = text.charCodeAt(0);
		if (firstCode >= 0xd800 && firstCode <= 0xdbff && len >= 2) return text.slice(0, 2);
		return text.charAt(0);
	};
	const kernAfter = (index: number): number => {
		const token = tokens[index];
		const next = tokens[index + 1];
		if (
			(token?.kind !== 'word' && token?.kind !== 'space') ||
			(next?.kind !== 'word' && next?.kind !== 'space')
		)
			return 0;
		const font = fonts[token.runIndex];
		if (!font || font.kerning !== 'normal') return 0;
		const joinsRuns = token.runIndex !== next.runIndex;
		const joinsWord = joinsRuns && next.kind === 'word' && next.glue === 'word';
		if (token.kind === next.kind && !joinsWord) return 0;
		const run = paragraph.runs[token.runIndex];
		if (!run || run.synthetic || run.marker || run.contentControlTag) return 0;
		const scale = effectiveTextScalePercent(run.textScalePercent);
		if (joinsRuns) {
			const rightRun = paragraph.runs[next.runIndex];
			const rightFont = fonts[next.runIndex];
			if (
				!rightRun ||
				rightRun.synthetic ||
				rightRun.marker ||
				rightRun.contentControlTag ||
				!rightFont ||
				!sameKerningFace(font, rightFont) ||
				scale !== effectiveTextScalePercent(rightRun.textScalePercent)
			)
				return 0;
		}
		const left = lastChar(token.text);
		const right = firstChar(next.text);
		if (!left || !right) return 0;
		const cacheKey = `${token.runIndex}\0${left}\0${right}`;
		let pairPx = pairKernCache.get(cacheKey);
		if (pairPx === undefined) {
			pairPx = pairKerningPx(measurer, font, left, right);
			pairKernCache.set(cacheKey, pairPx);
		}
		return (pairPx * scale) / 100;
	};
	const kerns = new Float64Array(tokens.length);
	const widths: number[] = new Array(tokens.length);
	const balanced = paragraph.balancedSpaces;
	const fixedSpaces = balanced === undefined ? undefined : new Set<number>();
	/** The stretch a wrapped word's trailing spaces would no longer offer. */
	const trailingExpandUnits = (placed: PlacedToken) =>
		placed.fixedWidth ? 0 : spaceExpandUnits(placed.spaceRunPx ?? placed.widthPx);
	const isSpace = (token: BreakToken | undefined) => token?.kind === 'space' && token.text === ' ';
	const isBalancedSpace = (i: number) =>
		balanced !== undefined &&
		isSpace(tokens[i]) &&
		(isSpace(tokens[i - 1]) || isSpace(tokens[i + 1]));
	for (let i = 0; i < tokens.length; i++) {
		const k = kernAfter(i);
		kerns[i] = k;
		const token = tokens[i]!;
		// w:balanceSingleByteDoubleByteWidth: a space next to another one measures an average character.
		const balancedPx = isBalancedSpace(i)
			? balancedSpacePx(balanced!, fonts[token.runIndex])
			: undefined;
		if (balancedPx === undefined) {
			widths[i] = tokenWidth(token) + k;
		} else {
			const run = expectDefined(paragraph.runs[token.runIndex], 'balanced space run');
			widths[i] = runTextWidth(' ', run, measurer, fonts[token.runIndex], balancedPx) + k;
			// Word 16 keeps widened runs fixed when modern justification squeezes (#841).
			// Legacy half-average squeezing already excludes the spaces balanced to half an em.
			if (!halfAverageSqueeze || typeof balanced === 'number') fixedSpaces?.add(i);
		}
	}
	const ends = new Set(['tab', 'lineBreak', 'pageBreak', 'columnBreak']);
	const beforeStart = tokens[startIndex - 1]?.kind;
	let keepLeadingSpaces =
		startIndex === 0 ||
		beforeStart === 'lineBreak' ||
		beforeStart === 'pageBreak' ||
		beforeStart === 'columnBreak';
	/** Width of the text after the tab at `index`, whole and up to its first decimal separator. */
	function segmentAfter(index: number): { followingPx: number; beforeDecimalPx: number } {
		let followingPx = 0;
		let beforeDecimalPx: number | undefined;
		let trailingSpacePx = 0;
		for (let next = index + 1; next < tokens.length; next++) {
			const token = expectDefined(tokens[next], 'token index');
			if (ends.has(token.kind)) break;
			if (beforeDecimalPx === undefined && token.kind === 'word' && /[.,]/.test(token.text)) {
				const prefix = token.text.slice(0, token.text.search(/[.,]/));
				beforeDecimalPx =
					followingPx +
					runTextWidth(
						prefix,
						expectDefined(paragraph.runs[token.runIndex], 'decimal run'),
						measurer,
					);
			}
			const w = widths[next] ?? 0;
			followingPx += w;
			trailingSpacePx = token.kind === 'space' ? trailingSpacePx + w : 0;
		}
		// Trailing spaces hang past a right tab stop (#605), at the end of the line and before the
		// next tab alike: Word 16 ends `0,00 ` + tab at the stop, as `0,00` alone.
		if (trailingSpacePx > 0) followingPx -= trailingSpacePx;
		return { followingPx, beforeDecimalPx: beforeDecimalPx ?? followingPx };
	}
	// The hanging indent is the implicit stop of a right-to-left paragraph too, at its start (right) indent: the line
	// is laid out from the start margin and mirrored (see `mirrorTabbedLine`).
	const hangingStopPx = firstLineExtraPx < 0 ? (rtl ? rightPx : leftPx) : undefined;
	const placedTokens = () => placed.map((entry) => entry.token);
	// Width of the punctuation hanging past each line's end, which alignment does not count.
	const hangingPx = new Map<number, number>();
	const squeezedLines = new Set<number>();
	// The first fragment after each line's last tab, where justification starts (#442).
	const afterTabs = new Map<number, number>();
	const flushTabLines = new Set<number>();
	const forgottenTabWidths = paragraph.forgetLastTabAlignment
		? new Map<number, number>()
		: undefined;
	const softBreakLines = paragraph.doNotExpandShiftReturn ? new Set<number>() : undefined;

	function flushLine(
		forceEmpty: boolean,
		forcedByBreak: 'page' | 'column' | undefined,
		endedWithAutoHyphen = false,
	) {
		if (!placed.length && !forceEmpty) return;
		const lineIndex = lines.length;
		// Trailing whitespace at a wrap point is consumed (counts toward sourceEnd)
		// but never rendered or measured, so it cannot skew alignment/justification.
		const rendered = [...placed];
		for (
			let trailing = rendered.at(-1)?.token;
			trailing?.kind === 'space' && trailing.text === ' ';
			trailing = rendered.at(-1)?.token
		) {
			rendered.pop();
		}
		// The pair a last word makes with the token after it (consumed or on the next line) is not drawn.
		const lastRendered = rendered.at(-1);
		if (lastRendered?.kernAfterPx)
			rendered[rendered.length - 1] = {
				...lastRendered,
				widthPx: lastRendered.widthPx - lastRendered.kernAfterPx,
				kernAfterPx: 0,
			};
		// A justified line that ends because the next tab does not fit, after the text of a right,
		// centre or decimal tab: Word 16 drops that line's tabs and justifies the whole line from its
		// start (fixtures jtab-m24 and jtab-m200: the first word at the indent, the last at the margin).
		// Without a space after its first character to stretch, the line keeps its tabs instead of
		// running its words together.
		const nextIndex = typeof tokenCursor === 'number' ? tokenCursor : tokenCursor.index;
		const isSpace = ({ token }: (typeof rendered)[number]) =>
			token.kind === 'space' && token.text === ' ';
		const firstText = rendered.findIndex((entry) => !isSpace(entry));
		const dropTabs =
			effectiveAlign === 'justify' &&
			!forcedByBreak &&
			lineHasAlignedTab &&
			tokens[nextIndex]?.kind === 'tab' &&
			rendered.some(({ token }) => token.kind === 'tab') &&
			firstText !== -1 &&
			rendered.slice(firstText + 1).some(isSpace);
		if (dropTabs)
			for (const [index, entry] of rendered.entries())
				if (entry.token.kind === 'tab') {
					const { leader: _dropped, ...tab } = entry;
					rendered[index] = { ...tab, widthPx: 0 };
				}
		const fragments = buildFragments(rendered, paragraph);
		if (!dropTabs)
			for (const [index, entry] of rendered.entries()) {
				if (entry.token.kind !== 'tab') continue;
				afterTabs.set(lineIndex, index + 1);
				if (entry.forgetAlignment) forgottenTabWidths?.set(lineIndex, entry.widthPx);
				else forgottenTabWidths?.delete(lineIndex);
			}
		const [firstPlaced] = placed;
		// The first line of a paragraph starts at its first character, even when that is an anchor or
		// field code that draws nothing in the line (Word reports offset 0 there too).
		const start =
			lines.length === 0 && startToken === 0
				? 0
				: firstPlaced
					? globalOffset(firstPlaced.token)
					: 0;
		const last = placed.at(-1)?.token;
		const end = last
			? globalOffset(last, last.kind === 'word' || last.kind === 'space' ? last.text.length : 1)
			: start;
		const box = boxFor(lineIndex);
		const gapBeforePx = box.gapBeforePx;
		let needsOwnPage = false;
		if (box.pageSpanningWrap) {
			const objectWidthLimit = box.hole
				? Math.max(
						box.hole.startPx - lineStart(lineIndex),
						contentWidthPx - lineEnd(lineIndex) - box.hole.endPx,
					)
				: availableWidth(lineIndex);
			needsOwnPage = rendered.some(
				({ token, widthPx }) => token.kind === 'object' && widthPx > objectWidthLimit + 1e-6,
			);
		}
		const { heightPx, baselinePx, extraBelowPx, uncountedPx } = lineMetrics(
			placed,
			fonts,
			paragraph,
			measurer,
			nextIndex >= tokens.length,
			lineBreakFont,
		);
		tagLiftPx += uncountedPx;
		// Each fragment's box is placed so its baseline sits on the line's.
		rendered.forEach(({ token }, index) => {
			const extent = tokenExtent(token, paragraph, fonts, measurer);
			const fragment = expectDefined(fragments[index], 'fragment for rendered token');
			fragment.sourceStart = globalOffset(token);
			fragment.sourceEnd = globalOffset(
				token,
				token.kind === 'word' || token.kind === 'space' ? token.text.length : 1,
			);
			fragment.topPx =
				token.kind !== 'object' && fragment.object
					? baselinePx - fragment.object.heightPx // a picture bullet sits on the baseline
					: baselinePx - (fragment.contentControlTag ? extent.ascent : extent.above);
			if (token.kind !== 'object') fragment.boxHeightPx = extent.ascent + extent.descent;
			// A horizontal line's box runs from the top of its line to the line's bottom.
			else if (fragment.object?.rule)
				fragment.object = { ...fragment.object, heightPx: extent.above + extent.below };
		});
		if (jump) {
			box.splitAt = jump.index;
			for (const fragment of fragments.slice(jump.index)) fragment.xPx += jump.shiftPx;
		}
		lines.push({
			...(pastMargin ? { pastMargin: true as const } : {}),
			yPx: 0,
			heightPx,
			baselinePx,
			fragments,
			...(paragraph.direction === 'rtl' ? { rightToLeft: true } : {}),
			sourceStart: start,
			sourceEnd: end,
			...(endedWithAutoHyphen ? { autoHyphenated: true } : {}),
			...(needsOwnPage ? { needsOwnPage: true } : {}),
			...(typeof tokenCursor === 'number'
				? { nextToken: tokenCursor }
				: { nextToken: tokenCursor.index, nextTokenOffset: tokenCursor.offset }),
			...(typeof firstToken === 'number'
				? { firstToken }
				: { firstToken: firstToken.index, firstTokenOffset: firstToken.offset }),
			...(gapBeforePx ? { gapBeforePx } : {}),
			...(box.ownBottomClampedWrap ? { ownBottomClampedWrap: true } : {}),
			...(box.clearsLegacyFloatingTable ? { clearsLegacyFloatingTable: true } : {}),
			...(box.besideWrappedDrawing ? { besideWrap: true } : {}),
			...(extraBelowPx ? { extraBelowPx } : {}),
		});
		runningY += gapBeforePx + heightPx;
		if (forcedByBreak === 'page') pageBreakAfterLine.add(lineIndex);
		if (forcedByBreak === 'column') columnBreakAfterLine.add(lineIndex);
		placed = [];
		lineWidthPx = 0;
		lineSpacePx = 0;
		lineSpaceShrinkUnits = 0;
		lineSpaceExpandUnits = 0;
		lineSpaceHalfAverageShrinkPx = 0;
		lineUncountedPx = 0;
		keepLeadingSpaces = false;
		jump = undefined;
		marginReachPx = 0;
		alignedEndPx = undefined;
		lineHasAlignedTab = false;
		pastMargin = false;
		consecutiveHyphens = endedWithAutoHyphen ? consecutiveHyphens + 1 : 0;
	}

	function tryHyphenate(
		index: number,
		limitPx: number,
		squeezePx = 0,
		carry = 0,
	): number | undefined {
		const wordIndex = index - carry;
		const wordToken = tokens[wordIndex];
		if (wordToken?.kind !== 'word' || wordToken.glue) return undefined;
		const run = paragraph.runs[wordToken.runIndex];
		if (run?.synthetic || run?.marker || run?.contentControlTag) return undefined;
		const pieces = [wordToken];
		for (let i = wordIndex + 1; i < tokens.length; i++) {
			const next = tokens[i];
			if (next?.kind !== 'word' || next.glue !== 'word') break;
			pieces.push(next);
		}
		const beforeWord = placed.length - carry;
		if (index >= wordIndex + pieces.length) return undefined;
		const word = pieces.length === 1 ? wordToken.text : pieces.map((piece) => piece.text).join('');
		const hyphenation =
			suppressHyphenOnLines?.has(lines.length) ||
			pieces.some((piece) => paragraph.runs[piece.runIndex]?.suppressAutoHyphens)
				? undefined
				: paragraph.hyphenation;
		const hasSoftHyphen = word.includes(SOFT_HYPHEN);
		if (!hyphenation && !hasSoftHyphen) return undefined;
		let prefixWidth = lineWidthPx;
		for (let i = beforeWord; i < placed.length; i++) {
			const piece = expectDefined(placed[i], 'placed word piece');
			prefixWidth -= piece.advancePx ?? piece.widthPx;
		}
		const usedWithoutWord = lineUsedWidthPx(placed, prefixWidth, beforeWord);
		const gapPx = limitPx - usedWithoutWord;
		const spacesWithoutWord = lineSpacePx - (prefixWidth - usedWithoutWord);
		const smartHyphenation =
			effectiveAlign === 'justify' && paragraph.squeezeJustifiedSpaces !== false;
		if (
			smartHyphenation &&
			spacesWithoutWord > 0 &&
			gapPx <= spacesWithoutWord * SPACE_EXPANSION_BEFORE_HYPHEN &&
			!hasSoftHyphen
		)
			return undefined;
		// Locate a break in the whole word, then render each piece in its own run. A
		// hyphen at a run boundary takes the preceding piece's formatting.
		// Word 16 admits a new automatic hyphen with less compression than a whole word.
		const hyphenSqueeze =
			smartHyphenation && !hasSoftHyphen
				? Math.min(squeezePx, (fonts[wordToken.runIndex]?.sizePx ?? 0) / 2)
				: squeezePx;
		const split = findHyphenSplit(
			word,
			limitPx + hyphenSqueeze - prefixWidth,
			gapPx,
			hyphenation,
			consecutiveHyphens,
			(offset) => {
				let width = 0;
				for (const [pieceIndex, piece] of pieces.entries()) {
					const endIndex = wordIndex + pieceIndex;
					if (offset <= piece.text.length) {
						const prefix = piece.text.slice(0, offset);
						const displayText = `${stripSoftHyphens(prefix)}-`;
						const endWidth = tokenWidth({ ...piece, text: displayText });
						return { endIndex, endWidth, piece, prefix, displayText, widthPx: width + endWidth };
					}
					width += expectDefined(widths[endIndex], 'word piece width');
					offset -= piece.text.length;
				}
				return undefined;
			},
			smartHyphenation ? limitPx - prefixWidth : undefined,
			run?.language,
		);
		if (!split) return undefined;
		const { endIndex, endWidth, piece, prefix, displayText } = split;
		if (!beforeWord) firstToken = wordPosition(wordIndex, wordToken);
		placed.length = beforeWord;
		for (let i = wordIndex; i < endIndex; i++) {
			const piece = expectDefined(tokens[i], 'word piece');
			const kernAfterPx = kerns[i] ?? 0;
			placed.push({
				token: piece,
				widthPx: expectDefined(widths[i], 'word piece width'),
				...(kernAfterPx ? { kernAfterPx } : {}),
			});
		}
		placed.push({
			token: { ...piece, text: prefix },
			widthPx: endWidth,
			displayText,
		});
		const atBoundary = prefix.length === piece.text.length;
		const resumeIndex = atBoundary ? endIndex + 1 : endIndex;
		tokenCursor = atBoundary ? resumeIndex : wordPosition(endIndex, piece, prefix.length);
		flushLine(false, undefined, split.automatic);
		resumeWord(resumeIndex, atBoundary ? 0 : prefix.length);
		const resumedKern = kernAfter(resumeIndex);
		kerns[resumeIndex] = resumedKern;
		widths[resumeIndex] =
			tokenWidth(expectDefined(tokens[resumeIndex], 'resumed word token')) + resumedKern;
		return resumeIndex;
	}

	function placeWordPrefix(
		index: number,
		token: Extract<BreakToken, { kind: 'word' }>,
		prefix: string,
		widthPx: number,
	) {
		if (!placed.length) firstToken = wordPosition(index, token);
		placed.push({ token: { ...token, text: prefix }, widthPx });
		tokenCursor = wordPosition(index, token, prefix.length);
		flushLine(false, undefined);
		resumeWord(index, prefix.length);
		// Fit the remainder's prefix on the next line without shaping all of it again.
		widths[index] = Infinity;
	}

	// Measure words split across runs once. Legacy space squeezing treats pieces on either
	// side of a dash as one candidate after a space (#819).
	const wordStart: number[] = [];
	const wordWidth = new Map<number, number>();
	const legacyHyphenatedStarts = new Set<number>();
	tokens.forEach((token, index) => {
		const previous = tokens[index - 1];
		const continuesAfterDash =
			halfAverageSqueeze &&
			token.kind === 'word' &&
			previous?.kind === 'word' &&
			endsWithDash(previous.text);
		const start =
			token.kind === 'word' && (token.glue || continuesAfterDash) && previous?.kind === 'word'
				? (wordStart[index - 1] ?? index)
				: index;
		if (continuesAfterDash) legacyHyphenatedStarts.add(start);
		wordStart[index] = start;
		const width = widths[index] ?? 0;
		wordWidth.set(start, (wordWidth.get(start) ?? 0) + (Number.isFinite(width) ? width : 0));
	});
	const pieceWidths = [...widths];
	function wholeWordAdvancePx(index: number, advance: number): number {
		const start = wordStart[index] ?? index;
		const own = pieceWidths[index] ?? 0;
		return (wordWidth.get(start) ?? 0) - (Number.isFinite(own) ? own : 0) + advance;
	}
	/**
	 * Advance of the word `tokens[index]` belongs to, with the space before it: the squeeze budget of
	 * a word split across runs is the whole word's, so a run boundary inside it never moves a break.
	 */
	function wholeWordPx(index: number, advance: number): number {
		const before = tokenBeforeWord(index);
		return (
			wholeWordAdvancePx(index, advance) +
			(before?.token.kind === 'space' ? (before.spaceRunPx ?? before.widthPx) : 0)
		);
	}
	/** The placed token before the word `tokens[index]` belongs to, when that word began on this line. */
	function tokenBeforeWord(index: number): PlacedToken | undefined {
		// The pieces before this one are the last ones placed when the word started on this line.
		const back = index - (wordStart[index] ?? index);
		return back < placed.length ? placed[placed.length - back - 1] : undefined;
	}
	const hasPrecedingContent = () => placed.some(({ token }) => token.kind !== 'space');

	for (let tokenIndex = startIndex; tokenIndex < tokens.length; tokenIndex++) {
		const token = expectDefined(tokens[tokenIndex], 'token index');
		tokenCursor = tokenIndex + 1;
		if (token.kind === 'lineBreak') {
			if (!placed.length) firstToken = tokenIndex;
			softBreakLines?.add(lines.length);
			lineBreakFont = fonts[token.runIndex];
			flushLine(true, undefined);
			lineBreakFont = undefined;
			keepLeadingSpaces = true;
			continue;
		}
		if (token.kind === 'pageBreak' || token.kind === 'columnBreak') {
			if (!placed.length) firstToken = tokenIndex;
			const opensParagraph = !placed.length && lines.length === firstLineIndex;
			flushLine(
				true,
				paragraph.breaksEndLines ? undefined : token.kind === 'pageBreak' ? 'page' : 'column',
			);
			if (opensParagraph) firstLineIndex = lines.length;
			keepLeadingSpaces = true;
			continue;
		}
		let leader: LayoutFragment['leader'];
		let forgetAlignment: true | undefined;
		let positionalTab: LayoutFragment['positionalTab'];
		let width = expectDefined(widths[tokenIndex], 'token width');
		const marker = paragraph.runs[token.runIndex]?.marker;
		// A right-aligned number with a space suffix ends, space included, at the number's stop.
		const first = tokens[0];
		const spaceSuffixPx =
			marker?.alignment === 'right' &&
			first?.kind === 'word' &&
			first.text.length === marker.length &&
			tokens[1]?.kind === 'space' &&
			tokens[1].runIndex === first.runIndex
				? (widths[1] ?? 0)
				: 0;
		const markerFactor =
			marker && token.kind === 'word' && tokenIndex === 0
				? marker.alignment === 'right'
					? 1
					: marker.alignment === 'center'
						? 0.5
						: 0
				: spaceSuffixPx && tokenIndex === 1
					? 1
					: 0;
		const markerShiftPx = width * markerFactor + (tokenIndex === 0 ? spaceSuffixPx : 0);
		let advance = width * (1 - markerFactor);
		// Automatic East Asian/Western spacing follows the word; it never decides whether it fits.
		const spacePx = token.kind === 'word' ? (token.spaceAfterPx ?? 0) : 0;
		const positional = token.kind === 'tab' && paragraph.runs[token.runIndex]?.positionalTab;
		if (positional) {
			const { followingPx } = segmentAfter(tokenIndex);
			// Word centres between the chosen left edge and the right margin. A right tab
			// stops at the paragraph's right indent when it sits inside that margin.
			const { alignment, relativeTo } = positional;
			const indentStartPx = alignment === 'center' ? leftPx : Math.max(leftPx, 0);
			const startPx = relativeTo === 'indent' ? indentStartPx : 0;
			const endPx = alignment === 'right' ? contentWidthPx - Math.max(rightPx, 0) : contentWidthPx;
			const placeAt = (positionPx: number) =>
				placePositionalTab(positionPx, positional, startPx, endPx, followingPx);
			let tab = placeAt(lineStart(lines.length) + lineWidthPx);
			if (!tab && placed.length) {
				// The line is past the tab's point: the tab goes to that point on the next line.
				tokenCursor = tokenIndex;
				flushLine(false, undefined);
				tokenCursor = tokenIndex + 1;
				tab = placeAt(lineStart(lines.length));
			}
			width = tab?.widthPx ?? 0;
			leader = tab?.leader === 'none' ? undefined : tab?.leader;
			alignedEndPx = tab?.endPx;
			if (alignedEndPx !== undefined && followingPx > 0 && alignment !== 'left')
				positionalTab = { alignment, followingPx };
			if (positional.relativeTo === 'margin')
				marginReachPx = contentWidthPx - lineStart(lines.length);
		} else if (token.kind === 'tab' && paragraph.runs[token.runIndex]?.marker?.legacy) {
			// The text after a legacy marker starts at its legacy indent, not at a tab stop.
			const legacy = expectDefined(paragraph.runs[token.runIndex]?.marker?.legacy, 'legacy');
			const here = lineStart(lines.length) + lineWidthPx;
			width = Math.max(0, legacyTextStartPx(lineStart(lines.length), here, legacy) - here);
			alignedEndPx = undefined;
		} else if (token.kind === 'tab') {
			const { followingPx, beforeDecimalPx } = segmentAfter(tokenIndex);
			const tab = placeTab(
				lineStart(lines.length) + lineWidthPx,
				paragraph.tabStops ?? [],
				hangingStopPx,
				followingPx,
				beforeDecimalPx,
				paragraph.defaultTabStopPx,
				contentWidthPx - lineEnd(lines.length),
				marker || paragraph.forgetLastTabAlignment
					? {
							listSuffix: marker !== undefined,
							...(paragraph.forgetLastTabAlignment ? { forgetLastAlignment: true } : {}),
						}
					: undefined,
				contentWidthPx - Math.max(0, boxFor(lines.length).rightInsetPx),
			);
			if (tab.reachPx !== undefined)
				marginReachPx = Math.max(marginReachPx, tab.reachPx - lineStart(lines.length));
			alignedEndPx = tab.endPx;
			followsAlignedTab = lineHasAlignedTab;
			if (tab.endPx !== undefined) lineHasAlignedTab = true;
			forgetAlignment = tab.forgetAlignment;
			width = tab.widthPx;
			leader = tab.leader === 'none' ? undefined : tab.leader;
			if (tab.flush) flushTabLines.add(lines.length);
		}
		const lineIndex = lines.length;
		const hole = boxFor(lineIndex).hole;
		const beforeHole = hole && !jump ? hole.startPx - lineStart(lineIndex) : undefined;
		const limit = Math.max(
			beforeHole ?? availableWidth(lineIndex) - (jump?.shiftPx ?? 0),
			marginReachPx,
		);
		// A pending trailing space only ever gets counted once it turns out to be
		// internal (i.e. this token fits after it); a trailing space at an actual
		// wrap point is trimmed in flushLine instead, so it must not be
		// pre-subtracted here.
		// Word squeezes a line to keep a word that follows a space, or the part of a word after a
		// hyphen or dash (measured, #428), with a smaller budget for the part.
		// Before mode 15 the squeeze can keep a word after a space on a line of any alignment (#751).
		const beforePlaced =
			(halfAverageSqueeze ||
				(effectiveAlign === 'justify' && paragraph.squeezeJustifiedSpaces !== false)) &&
			token.kind === 'word'
				? tokenBeforeWord(tokenIndex)
				: undefined;
		const before = beforePlaced?.token;
		const uncounted = paragraph.runs[token.runIndex]?.contentControlTagUncounted === true;
		const border = paragraph.runs[token.runIndex]?.textBorder;
		const borderRoom =
			border && placed.at(-1)?.token.runIndex !== token.runIndex
				? 2 * (border.widthPx + border.spacePx)
				: 0;
		const countedWidthPx = lineWidthPx - lineUncountedPx + borderRoom;
		// After a space, Word moves the entire hyphenated word if its full advance is too wide.
		const fitAdvance =
			legacyHyphenatedStarts.has(tokenIndex) && before?.kind === 'space' && hasPrecedingContent()
				? wholeWordAdvancePx(tokenIndex, advance)
				: advance;
		const overflowPx =
			token.kind === 'word' && !uncounted ? countedWidthPx + fitAdvance - limit : 0;
		const squeezed =
			overflowPx > 0 &&
			// Spaces that open the line do not squeeze: the word goes to the next line (Word 16).
			hasPrecedingContent() &&
			(halfAverageSqueeze
				? before?.kind === 'space' && overflowPx <= lineSpaceHalfAverageShrinkPx + 1e-9
				: before?.kind === 'space'
					? fitsJustifiedSqueeze(
							overflowPx,
							wholeWordPx(tokenIndex, advance),
							lineSpaceShrinkUnits,
							lineSpaceExpandUnits - trailingExpandUnits(beforePlaced!),
						)
					: before?.kind === 'word' && endsWithDash(before.text)
						? fitsJustifiedSqueeze(
								overflowPx,
								wholeWordPx(tokenIndex, advance),
								lineSpaceShrinkUnits,
								lineSpaceExpandUnits,
							)
						: false);
		// Only a tab that goes to a custom stop, or that follows a right, centre or decimal tab on its
		// line, stays on the line, and only when the first word after it ends before the page's right
		// edge (a table cell has no such limit): otherwise the tab moves to the next line, as in mode
		// 15. A tab that ends at the line's right limit also keeps the text after it on the line.
		if (
			token.kind === 'tab' &&
			paragraph.tabsPastMarginStayOnLine &&
			(paragraph.pageEdgeRoomPx !== undefined || paragraph.inTableCell) &&
			placed.length > 0 &&
			countedWidthPx + width > limit - 0.5
		) {
			const tabStartPx = lineStart(lineIndex) + lineWidthPx;
			const stopPx = tabStartPx + width;
			let nextIndex = tokenIndex + 1;
			let next = tokens[nextIndex];
			let spaceAfterTabPx = 0;
			// Word also keeps a word after ordinary spaces on this line. Include those
			// spaces in the body page-edge check, and do not look past a forced break.
			while (next?.kind === 'space' && next.text === ' ') {
				spaceAfterTabPx += pieceWidths[nextIndex] ?? 0;
				next = tokens[++nextIndex];
			}
			const firstWordPx =
				next?.kind === 'word'
					? spaceAfterTabPx +
						(wordWidth.get(wordStart[nextIndex] ?? nextIndex) ?? pieceWidths[nextIndex] ?? 0)
					: 0;
			if (
				(followsAlignedTab ||
					goesToCustomStop(tabStartPx, paragraph.tabStops ?? [], hangingStopPx)) &&
				(countedWidthPx + width > limit ||
					next?.kind === 'word' ||
					(nextIndex === tokenIndex + 1 && next?.kind === 'tab')) &&
				(paragraph.pageEdgeRoomPx === undefined ||
					stopPx + firstWordPx <= contentWidthPx + paragraph.pageEdgeRoomPx + 0.5)
			)
				pastMargin = true;
		}
		// The tab sized the text after it to end at its stop, so that text fits when the stop does:
		// summing its widths again would differ from the stop by floating point noise.
		// Word lets ideographic spaces hang past the line end with their full advance. A tab whose
		// stop is the line's right limit ends there too: from a negative indent, the sum of the line
		// and the tab can pass the limit by floating point noise, which must not wrap the tab.
		const fits =
			pastMargin ||
			squeezed ||
			(token.kind === 'word' && token.text === '\u3000') ||
			(alignedEndPx !== undefined &&
				token.kind !== 'tab' &&
				alignedEndPx - lineStart(lineIndex) <= limit) ||
			(token.kind === 'tab'
				? countedWidthPx + width <= limit + 1e-6
				: countedWidthPx + (uncounted ? 0 : fitAdvance) <= limit);
		// A word wider than a whole line, after only the tabs that start the line, breaks there: Word
		// does not leave the tabs alone on a line (R-tab-mot-long, 36's FILLIN field and its dots).
		const onlyLeadingTabs = (kept: number) =>
			kept > 0 &&
			placed
				.slice(0, kept)
				.every(
					({ token: t }) => t.kind === 'tab' || paragraph.runs[t.runIndex]?.synthetic === true,
				) &&
			placed.slice(0, kept).some(({ token: t }) => t.kind === 'tab');
		const overlongAfterTabs = (kept: number) =>
			token.kind === 'word' &&
			!jump &&
			!hole &&
			onlyLeadingTabs(kept) &&
			wholeWordAdvancePx(tokenIndex, advance) > availableWidth(lineIndex);
		const breaksAfterTabs = !fits && overlongAfterTabs(placed.length);
		const wouldFit =
			fits ||
			breaksAfterTabs ||
			placed.every((placed) => paragraph.runs[placed.token.runIndex]?.synthetic);
		// A word that no longer fits before a picture continues after it, on the same line.
		const pastHole =
			!fits && hole && !jump && token.kind === 'word'
				? hole.endPx - lineStart(lineIndex) - lineWidthPx
				: undefined;
		// Line-end punctuation that may not start the next line hangs past the margin instead.
		const hangingPrefix =
			!wouldFit && !hole && !jump && placed.length > 0 && token.kind === 'word'
				? prefixBeforeHangingMark(paragraph, tokens, tokenIndex)
				: undefined;
		const prefixWidth =
			hangingPrefix && token.kind === 'word' ? tokenWidth({ ...token, text: hangingPrefix }) : 0;
		const hanging =
			hangingPrefix !== undefined && (prefixWidth === 0 || countedWidthPx + prefixWidth <= limit);
		if (hanging) hangingPx.set(lineIndex, advance - prefixWidth);
		if (
			pastHole !== undefined &&
			lineWidthPx + pastHole + fitAdvance <= availableWidth(lineIndex)
		) {
			jump = { index: placed.length, shiftPx: pastHole };
		} else if (!wouldFit && token.kind !== 'space' && !hanging) {
			// The first word after a left tab does not fit: Word moves the tab to the next line, where
			// it goes to the first stop after the line's start, instead of leaving it behind (#420).
			const carry = jump || !token.glue ? 0 : gluedCarry(tokens, tokenIndex, placedTokens(), true);
			// The same when the word is split across runs (page fields, R-coupure-pied-17): the tab goes
			// down with the pieces of the word already on the line.
			const tabAt = placed.length - 1 - (carry < placed.length ? carry : 0);
			const tabRun = tabAt > 0 ? placed[tabAt] : undefined;
			if (
				token.kind === 'word' &&
				!jump &&
				tabRun?.token.kind === 'tab' &&
				alignedEndPx === undefined &&
				!paragraph.runs[tabRun.token.runIndex]?.positionalTab &&
				!paragraph.runs[tabRun.token.runIndex]?.marker?.legacy
			) {
				const moved = placed.length - tabAt;
				placed.splice(tabAt);
				tokenCursor = tokenIndex - moved;
				flushLine(false, undefined);
				tokenIndex -= moved + 1;
				continue;
			}
			if (token.kind === 'word' && !jump) {
				// Legacy squeezing accounts for existing hyphens above. Its interaction with automatic
				// hyphenation is unmeasured.
				const hyphenSqueezePx = halfAverageSqueeze
					? 0
					: before?.kind === 'space'
						? maxJustifiedSqueezePx(
								wholeWordPx(tokenIndex, advance),
								lineSpaceShrinkUnits,
								lineSpaceExpandUnits - trailingExpandUnits(beforePlaced!),
							)
						: before?.kind === 'word' && endsWithDash(before.text)
							? maxJustifiedSqueezePx(
									wholeWordPx(tokenIndex, advance),
									lineSpaceShrinkUnits,
									lineSpaceExpandUnits,
								)
							: 0;
				const resume = tryHyphenate(tokenIndex, limit, hyphenSqueezePx, carry);
				if (resume !== undefined) {
					tokenIndex = resume - 1;
					continue;
				}
			}
			// Kinsoku and words split across runs: the glued tokens before this one go down with it.
			if (carry && carry < placed.length && !overlongAfterTabs(placed.length - carry)) {
				placed.splice(placed.length - carry);
				tokenCursor = tokenIndex - carry;
				flushLine(false, undefined);
				tokenIndex -= carry + 1;
				continue;
			}
			// An overlong word already on its own line can break inside its next run.
			if (
				!jump &&
				token.kind === 'word' &&
				token.glue === 'word' &&
				placed.at(-1)?.token === tokens[tokenIndex - 1]
			) {
				const available = limit - lineWidthPx;
				const measure = (text: string) => tokenWidth({ ...token, text });
				const prefix = fittingWordPrefix(token.text, available, measure);
				const prefixWidth = measure(prefix);
				if (prefix.length < token.text.length && prefixWidth <= available) {
					placeWordPrefix(tokenIndex, token, prefix, prefixWidth);
					tokenIndex--;
					continue;
				}
			}
			// On an otherwise unbreakable line, keep the control tag attached even if it overhangs.
			if (token.glue !== 'controlTag') {
				tokenCursor = tokenIndex;
				if (token.kind === 'word') tokenCursor = wordPosition(tokenIndex, token);
				flushLine(false, undefined);
				tokenIndex--;
				continue;
			}
		}
		if (
			token.kind === 'word' &&
			!marker &&
			!paragraph.runs[token.runIndex]?.synthetic &&
			!hanging
		) {
			const available = jump
				? availableWidth(lineIndex) - jump.shiftPx - lineWidthPx
				: limit - lineWidthPx;
			if (
				width > available &&
				(breaksAfterTabs || placed.every(({ token }) => paragraph.runs[token.runIndex]?.synthetic))
			) {
				const resume = jump ? undefined : tryHyphenate(tokenIndex, limit);
				if (resume !== undefined) {
					tokenIndex = resume - 1;
					continue;
				}
				const prefix = fittingWordPrefix(token.text, available, (text) =>
					tokenWidth({ ...token, text }),
				);
				if (prefix.length < token.text.length) {
					placeWordPrefix(tokenIndex, token, prefix, tokenWidth({ ...token, text: prefix }));
					tokenIndex--;
					continue;
				}
				const updatedKern = kernAfter(tokenIndex);
				kerns[tokenIndex] = updatedKern;
				width = advance = tokenWidth(token) + updatedKern;
				widths[tokenIndex] = width;
			}
		}
		if (token.kind === 'space' && token.text === ' ' && placed.length === 0 && !keepLeadingSpaces)
			continue;
		if (!placed.length) firstToken = wordPosition(tokenIndex, token);
		const kernAfterPx = kerns[tokenIndex] ?? 0;
		const previousSpace = token.kind === 'space' ? placed.at(-1) : undefined;
		placed.push({
			token,
			widthPx: width,
			...(kernAfterPx ? { kernAfterPx } : {}),
			...(leader ? { leader } : {}),
			...(forgetAlignment ? { forgetAlignment } : {}),
			...(positionalTab ? { positionalTab } : {}),
			...(markerShiftPx ? { xOffsetPx: -markerShiftPx } : {}),
			...(markerFactor || spacePx ? { advancePx: advance + spacePx } : {}),
			...(fixedSpaces?.has(tokenIndex) ? { fixedWidth: true } : {}),
			...(previousSpace?.token.kind === 'space'
				? { spaceRunPx: advance + (previousSpace.spaceRunPx ?? previousSpace.widthPx) }
				: {}),
		});
		if (squeezed && lineWidthPx + advance > limit) squeezedLines.add(lineIndex);
		lineWidthPx += borderRoom + (token.kind === 'tab' ? width : advance + spacePx);
		if (uncounted) {
			lineUncountedPx += advance;
			compressedLines.add(lines.length);
		}
		if (token.kind === 'space') {
			lineSpacePx += advance;
			if (!fixedSpaces?.has(tokenIndex)) lineSpaceShrinkUnits += spaceShrinkUnits(advance);
			// Widened consecutive spaces keep their width when Word weighs stretching the line
			// instead of squeezing it, as when it squeezes (#841).
			if (!fixedSpaces?.has(tokenIndex)) lineSpaceExpandUnits += spaceExpandUnits(advance);
			// With half an em balanced against (a double-byte font named in the defaults), a single space
			// squeezes down to a quarter em and a balanced one not at all (Word 16, mode 12).
			const halfEm = typeof balanced === 'number';
			if (paragraph.squeezeSpacesToHalfAverage && !(halfEm && isBalancedSpace(tokenIndex))) {
				const font = fonts[token.runIndex];
				const average = halfEm
					? balancedSpacePx(balanced, font)
					: font
						? measurer.averageCharWidthOf?.(font)
						: undefined;
				// Without the font's average Word's limit is unknown: the space keeps its width.
				if (average !== undefined)
					lineSpaceHalfAverageShrinkPx += Math.max(0, advance - average / 2);
			}
		} else if (token.kind === 'tab') {
			// Only the spaces after a line's last tab may be squeezed (and stretched), as in Word (#442).
			lineSpacePx = 0;
			lineSpaceShrinkUnits = 0;
			lineSpaceExpandUnits = 0;
			lineSpaceHalfAverageShrinkPx = 0;
		}
	}
	// A cell's terminal paragraph with no content consists solely of its end mark.
	const hiddenCellMark = paragraph.hideCellEndMark && tokens.length === 0;
	// Measured in Word 16: a text-wrapping break that ends the paragraph ends its line and the
	// paragraph mark takes one more, empty, line (a page or column break does not, except in a
	// footnote, where it acts as a text-wrapping break). A hidden cell end mark takes none (Word
	// COM, cell-end-marker fixture).
	const lastKind = tokens.at(-1)?.kind;
	const endsWithLineBreak =
		(lastKind === 'lineBreak' ||
			(paragraph.breaksEndLines === true &&
				(lastKind === 'pageBreak' || lastKind === 'columnBreak'))) &&
		!paragraph.hideCellEndMark;
	if (!hiddenCellMark) flushLine(lines.length === 0 || endsWithLineBreak, undefined);

	const lastIndex = lines.length - 1;
	for (let index = 0; index < lines.length; index++) {
		const line = lines[index]!;
		const hole = boxes[index]?.hole;
		const startX = lineStart(index);
		if (endsWithLineBreak && index === lastIndex && !line.fragments.length) {
			line.trailingBreakMark = {
				xPx: startX,
				font: paragraph.emptyLineFont ?? fonts.at(-1) ?? fontOf({ text: '' }),
			};
		}
		const width = hole
			? Math.min(availableWidth(index), hole.startPx - startX)
			: availableWidth(index);
		const compress = compressedLines.has(index);
		const compressed = compress ? compressTagLine(line.fragments, width) : line.fragments;
		const splitAt = boxes[index]?.splitAt;
		const ordered =
			afterTabs.has(index) || splitAt !== undefined
				? compressed
				: reorderBidiFragments(compressed, paragraph);
		const alignmentWidth = width + (hangingPx.get(index) ?? 0);
		if (
			(effectiveAlign === 'center' || effectiveAlign === 'right') &&
			splitAt === undefined &&
			!squeezedLines.has(index) &&
			!afterTabs.has(index) &&
			!compress &&
			ordered.length > 0 &&
			ordered.every(({ object, leader, listTab }) => !object && !leader && !listTab)
		) {
			const lastFragment = line.fragments.at(-1);
			line.horizontalAlignment = {
				kind: effectiveAlign,
				leftPx: startX,
				rightPx: startX + alignmentWidth,
				textWidthPx: alignedTextWidth(ordered),
				...(paragraph.inTableCell && !line.rightToLeft && lastFragment?.sourceEnd === line.sourceEnd
					? { roundCellWidth: true }
					: {}),
			};
		}
		// A line split around a float, compressed or past the margin keeps its natural spacing.
		const keepsNaturalSpacing =
			splitAt !== undefined || compressed !== line.fragments || line.pastMargin === true;
		// Measured in Word 16: a line ending in a page or column break keeps its natural
		// width with or without doNotExpandShiftReturn.
		const unexpanded =
			(index === lastIndex && !paragraph.justifySectionEnd) ||
			softBreakLines?.has(index) === true ||
			pageBreakAfterLine.has(index) ||
			columnBreakAfterLine.has(index);
		// The line a justified right-to-left paragraph does not fill starts at its start (right) edge, as in Word: it is
		// laid out and mirrored like a right-aligned one.
		const alignment = keepsNaturalSpacing
			? 'left'
			: rtl && effectiveAlign === 'justify' && unexpanded
				? 'right'
				: effectiveAlign;
		const forgottenTabWidth = forgottenTabWidths?.get(index);
		// A right-to-left paragraph measures its tab stops from the right margin: the line laid out
		// from the start edge is mirrored, each part between tabs keeping its own bidi order (M-150:
		// a right tab at the text width puts « Logo partenaire » against the left margin). Only
		// lines whose indents match on both sides mirror onto the same stops.
		const mirrored =
			rtl &&
			afterTabs.has(index) &&
			!hole &&
			splitAt === undefined &&
			!compress &&
			alignment !== 'justify' &&
			Math.abs(startX - lineEnd(index)) < 0.5;
		const aligned = alignFragments(
			ordered,
			alignmentWidth,
			unexpanded,
			// The line is laid out from the start edge, so right (start) alignment needs no shift: mirroring puts it
			// against the right edge.
			mirrored && alignment === 'right' ? 'left' : alignment,
			// Filling the width would squeeze the whole line into the part before the float.
			!keepsNaturalSpacing && squeezedLines.has(index),
			afterTabs.get(index),
			flushTabLines.has(index),
			forgottenTabWidth,
		);
		if (
			splitAt !== undefined &&
			compressed === line.fragments &&
			(effectiveAlign === 'center' || effectiveAlign === 'right')
		) {
			alignSplitFragments(aligned, splitAt, width, availableWidth(index), effectiveAlign);
		}
		if (mirrored) mirrorTabbedLine(aligned, width, paragraph);
		const end = aligned.at(-1);
		// The legacy setting has already shifted this line using the forgotten tab width.
		if (
			!mirrored &&
			forgottenTabWidth === undefined &&
			end &&
			end.xPx + end.widthPx <= width + 1e-6
		) {
			if (alignment === 'right') line.rightAlignEdgePx = startX + width;
			if (alignment === 'center')
				line.centerAlignEdgesPx = {
					left: startX,
					right: startX + width,
					...(index > 0 && index === lastIndex && { wrappedTail: true }),
				};
		}
		if (alignment === 'justify') line.justifyAlign = true;
		const indent = leftIndent(index);
		if (indent !== 0 && startX === indent && alignment !== 'center' && alignment !== 'right')
			line.textIndentPx = indent;
		if (startX !== 0) {
			for (let f = 0; f < aligned.length; f++) aligned[f]!.xPx += startX;
		}
		line.fragments = aligned;
		if (tokens.length === 0 && paragraph.runs.every((run) => !run.text && !run.object)) {
			const font = paragraph.emptyLineFont ?? fonts[0] ?? fontOf({ text: '' });
			const space = measurer.widthOf(' ', font);
			const room = Math.max(0, width - space);
			line.emptyMark = {
				text: ' ',
				runIndex: 0,
				xPx:
					startX + (effectiveAlign === 'center' ? room / 2 : effectiveAlign === 'right' ? room : 0),
				widthPx: space,
				fontFamily: font.family,
				fontSizePt: font.sizePx * 0.75,
				...(font.fallback ? { fontFallback: font.fallback } : {}),
				...(font.bold ? { bold: true } : {}),
				...(font.italic ? { italic: true } : {}),
			};
		}
		const last = aligned.at(-1);
		const breakToken = line.nextToken === undefined ? undefined : tokens[line.nextToken - 1];
		const lineBreak = breakToken?.kind === 'lineBreak';
		const markFont = paragraph.paragraphMarkFont;
		if (markFont && last && (index === lastIndex || lineBreak)) {
			const base = lineBreak ? (fonts[breakToken.runIndex] ?? markFont) : markFont;
			const complexSize =
				line.rightToLeft && lineBreak
					? paragraph.runs[breakToken.runIndex]?.lineBreakFontSizeComplexScriptPt
					: undefined;
			const endFont = complexSize === undefined ? base : { ...base, sizePx: ptToPx(complexSize) };
			const widthPx = measurer.widthOf(' ', endFont);
			line.endMark = {
				text: ' ',
				runIndex: -1,
				xPx: line.rightToLeft ? (aligned[0]?.xPx ?? startX) : last.xPx + last.widthPx,
				...(line.rightToLeft
					? { rtlMarkAdvancePx: lineBreak ? ptToPx(9) : measurer.widthOf('¶', endFont) }
					: {}),
				widthPx,
				fontFamily: endFont.family,
				fontSizePt: endFont.sizePx * 0.75,
				...(endFont.fallback ? { fontFallback: endFont.fallback } : {}),
				...(endFont.bold ? { bold: true } : {}),
				...(endFont.italic ? { italic: true } : {}),
			};
		}
	}

	// Borders sit outside the text: top and bottom lines (with their gaps) add to the height, and
	// side lines are drawn beyond the indents.
	const borders = paragraph.borders;
	const extent = (side: keyof NonNullable<typeof borders>) =>
		borders?.[side] ? borders[side]!.widthPx + borders[side]!.spacePx : 0;
	const shadow = paragraphShadowInsets(borders);
	const insetTopPx = extent('top') + shadow.topPx;
	const insetBottomPx = extent('bottom') + shadow.bottomPx + (paragraph.borderGapBelowPx ?? 0);
	// Word takes what uncounted tags raise a line by off the paragraph's last line, wherever the
	// tags are (#434).
	const lastLine = lines.at(-1);
	if (lastLine && tagLiftPx) lastLine.heightPx = Math.max(0, lastLine.heightPx - tagLiftPx);
	let y = insetTopPx;
	for (const line of lines) {
		y += line.gapBeforePx ?? 0;
		line.yPx = y;
		y += line.heightPx;
	}
	const frameIndents =
		borders || paragraph.shading ? paragraphBorderIndents(paragraph) : { leftPx, rightPx };
	const sideInset = borders ? PARAGRAPH_BORDER_SIDE_INSET_PX : 0;
	const frameLeft = frameIndents.leftPx - extent('left') - sideInset;
	const frameRight = frameIndents.rightPx - extent('right') - sideInset;
	const frame =
		borders || paragraph.shading
			? {
					leftPx: frameLeft,
					widthPx: bodyWidth + (leftPx - frameLeft) + (rightPx - frameRight),
					...(borders ? { borders } : {}),
					...(shadow.topPx ? { shadowTopPx: shadow.topPx } : {}),
					...(shadow.bottomPx ? { shadowBottomPx: shadow.bottomPx } : {}),
					...(paragraph.shading ? { shading: paragraph.shading } : {}),
				}
			: undefined;

	return {
		lines,
		spacingBeforePx:
			hiddenCellMark || startToken ? 0 : twipsToPx(paragraph.spacingBeforeTwips ?? NO_TWIPS),
		spacingAfterPx: hiddenCellMark ? 0 : twipsToPx(paragraph.spacingAfterTwips ?? NO_TWIPS),
		contentHeightPx: y + insetBottomPx,
		insetTopPx,
		insetBottomPx,
		...(frame ? { frame } : {}),
		pageBreakAfterLine,
		columnBreakAfterLine,
	};
}

/** Mirrors a tabbed line across its width; the text between two tabs keeps its visual order. */
function mirrorTabbedLine(
	fragments: LayoutFragment[],
	widthPx: number,
	paragraph: LayoutParagraph,
): void {
	const segments: LayoutFragment[][] = [[]];
	for (const fragment of fragments) {
		if (fragment.tab) {
			fragment.xPx = widthPx - fragment.xPx - fragment.widthPx;
			segments.push([]);
		} else segments.at(-1)!.push(fragment);
	}
	for (const segment of segments) {
		if (!segment.length) continue;
		let endPx = -Infinity;
		for (const fragment of segment) endPx = Math.max(endPx, fragment.xPx + fragment.widthPx);
		let x = widthPx - endPx;
		for (const fragment of segment) {
			fragment.xPx = x;
			x += fragment.widthPx;
		}
		reorderBidiFragments(segment, paragraph);
	}
	fragments.sort((a, b) => a.xPx - b.xPx);
}
