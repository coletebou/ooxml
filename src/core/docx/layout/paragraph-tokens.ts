import { NON_BREAKING_HYPHEN } from '../special-characters';
import { effectiveTextScalePercent } from '../simple-types';
import type { LayoutFontSpec, TextMeasurer } from './measure';
import { memoizedPair } from './measure-memo';
import type { LayoutFragment } from './result';
import {
	hangsAtLineEnd,
	kinsokuSets,
	prohibitedAtLineStart,
	type KinsokuSets,
} from '../../text/kinsoku';
import { AUTO_SPACE_EM, eastAsianAutoSpace } from '../../text/east-asian';
import { stripEmojiSelectors, stripSoftHyphens } from '../../text/hyphenation';
import {
	appendBreakMarker,
	breakAllowedBetween,
	graphemesOf,
	kinsokuForbids,
	tokenizeRun,
	type BreakToken,
} from './text-breaks';
import type { LayoutParagraph, LayoutRun } from './input';
import {
	NO_TWIPS,
	DEFAULT_FONT_FAMILY,
	DEFAULT_FONT_SIZE_PT,
	ptToPx,
	runFontSizePt,
	twipsToPx,
} from './units';
import { wrapsText } from './wrap';

export function fontOf(run: LayoutRun): LayoutFontSpec {
	const spec: LayoutFontSpec = {
		family: run.fontFamily || DEFAULT_FONT_FAMILY,
		sizePx: ptToPx(runFontSizePt(run.fontSizePt, Boolean(run.script))),
	};
	if (run.bold !== undefined) spec.bold = run.bold;
	if (run.authoredFontFamily !== undefined) spec.authoredFamily = run.authoredFontFamily;
	if (run.italic !== undefined) spec.italic = run.italic;
	if (run.ligatures !== undefined) spec.ligatures = run.ligatures;
	if (run.numSpacing !== undefined) spec.numSpacing = run.numSpacing;
	if (run.numForm !== undefined) spec.numForm = run.numForm;
	if (run.smallCaps !== undefined) spec.smallCaps = run.smallCaps;
	if (run.fontFallback !== undefined) spec.fallback = run.fontFallback;
	if (run.rtl) spec.complexScript = true;
	// Word kerns only text whose run turns kerning on (w:kern) at or above its threshold; without
	// w:kern it lays text out unkerned, so the measurer is not left to the browser's kerning default.
	spec.kerning = kerningMode(run.kerningThresholdPt, run.fontSizePt) ?? 'none';
	return spec;
}

/** Whether a run kerns: "Kerning for fonts" is on and the text is at least the threshold's size. */
export function kerningMode(
	thresholdPt: number | undefined,
	sizePt: number | undefined,
): 'normal' | 'none' | undefined {
	if (thresholdPt === undefined) return undefined;
	return thresholdPt > 0 && (sizePt ?? DEFAULT_FONT_SIZE_PT) >= thresholdPt ? 'normal' : 'none';
}

/**
 * The pair adjustment between the last glyph of `left` and the first of `right` in `font`, in
 * pixels (negative pulls them together): what measuring both together adds to measuring them apart.
 * Zero unless the font kerns.
 */
export function pairKerningPx(
	measurer: TextMeasurer,
	font: LayoutFontSpec,
	left: string,
	right: string,
): number {
	if (font.kerning !== 'normal' || !left || !right) return 0;
	return memoizedPair(
		measurer,
		font,
		left,
		right,
		() =>
			measurer.widthOf(left + right, font) -
			measurer.widthOf(left, font) -
			measurer.widthOf(right, font),
	);
}

/** Word paints a nonbreaking hyphen with the same glyph as an ordinary dash. */
export function visibleHyphenText(text: string): string {
	if (!text.includes('\u00ad') && !text.includes(NON_BREAKING_HYPHEN)) return text;
	const visible = stripSoftHyphens(text);
	return visible.includes(NON_BREAKING_HYPHEN)
		? visible.replaceAll(NON_BREAKING_HYPHEN, '-')
		: visible;
}

/** Paint-only changes can split a word into runs without changing the face used to kern it. */
export function sameKerningFace(left: LayoutFontSpec, right: LayoutFontSpec): boolean {
	return (
		right.kerning === 'normal' &&
		left.family === right.family &&
		left.sizePx === right.sizePx &&
		Boolean(left.bold) === Boolean(right.bold) &&
		Boolean(left.italic) === Boolean(right.italic) &&
		Boolean(left.smallCaps) === Boolean(right.smallCaps) &&
		left.ligatures === right.ligatures &&
		left.numSpacing === right.numSpacing &&
		left.numForm === right.numForm &&
		left.fallback?.alternate === right.fallback?.alternate &&
		left.fallback?.panose === right.fallback?.panose &&
		left.fallback?.generic === right.fallback?.generic
	);
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
/** Word applies additional character spacing after scaling the glyph advances. */
export function runTextWidth(
	text: string,
	run: LayoutRun,
	measurer: TextMeasurer,
	font = fontOf(run),
	glyphWidthPx?: number,
): number {
	const visible =
		text.includes('\u00ad') ||
		text.includes(NON_BREAKING_HYPHEN) ||
		text.includes('\ufe0f') ||
		text.includes('\ufe0e')
			? stripEmojiSelectors(visibleHyphenText(text))
			: text;
	let characters = 0;
	if (run.characterSpacingPx) {
		for (const _segment of graphemes.segment(visible)) characters++;
	}
	return Math.max(
		0,
		((glyphWidthPx ?? measurer.widthOf(visible, font)) *
			effectiveTextScalePercent(run.textScalePercent)) /
			100 +
			characters * (run.characterSpacingPx ?? 0),
	);
}

export function resolveIndents(paragraph: LayoutParagraph): {
	leftPx: number;
	rightPx: number;
	firstLineExtraPx: number;
} {
	const rtl = paragraph.direction === 'rtl';
	// Word treats the legacy w:left and w:right names as start and end as well.
	const startTwips = paragraph.indentStartTwips ?? paragraph.indentLeftTwips ?? NO_TWIPS;
	const endTwips = paragraph.indentEndTwips ?? paragraph.indentRightTwips ?? NO_TWIPS;
	const leftTwips = rtl ? endTwips : startTwips;
	const rightTwips = rtl ? startTwips : endTwips;
	const firstLineExtraPx =
		paragraph.hangingTwips != null
			? -twipsToPx(paragraph.hangingTwips)
			: twipsToPx(paragraph.firstLineTwips ?? NO_TWIPS);
	return {
		leftPx: twipsToPx(leftTwips),
		rightPx: twipsToPx(rightTwips),
		firstLineExtraPx,
	};
}

/** Source atoms occupy one editor position even when they have no visible text. */
export function sourceLengthOf(run: LayoutRun): number {
	return run.sourceLength ?? (run.object ? 1 : run.text.length || (run.breakAfter ? 1 : 0));
}

/** The kinsoku sets for a run's characters, or undefined when kinsoku does not apply to it. */
function runKinsoku(
	paragraph: LayoutParagraph,
	run: LayoutRun | undefined,
): KinsokuSets | undefined {
	if (paragraph.kinsoku === false || !run?.kinsokuLanguage || run.synthetic) return undefined;
	return kinsokuSets(run.kinsokuLanguage, paragraph.kinsokuSettings);
}

/**
 * Marks the first word of a run that continues the previous run's word: glued when the boundary
 * between the two runs is no break opportunity, or kinsoku forbids it.
 */
function glueAcrossRuns(paragraph: LayoutParagraph, tokens: BreakToken[], start: number): void {
	const token = tokens[start];
	const previous = tokens[start - 1];
	if (token?.kind !== 'word' || previous?.kind !== 'word') return;
	const before = paragraph.runs[previous.runIndex];
	const after = paragraph.runs[token.runIndex];
	if (before?.synthetic || before?.marker) return;
	if (paragraph.breaksAtPageFields && !!before?.pageField !== !!after?.pageField) return;
	const last = graphemesOf(previous.text).at(-1) ?? '';
	const first = graphemesOf(token.text)[0] ?? '';
	if (!breakAllowedBetween(last, first)) token.glue = 'word';
	else if (kinsokuForbids(last, first, runKinsoku(paragraph, before), runKinsoku(paragraph, after)))
		token.glue = 'kinsoku';
}

const NO_BREAK_SPACE = ' ';

/** Word joins the words on both sides of spaces touching a no-break character. */
function glueSpacesAtNoBreakCharacters(tokens: BreakToken[]): void {
	for (let index = 0; index < tokens.length; index++) {
		const space = tokens[index];
		if (space?.kind !== 'space' || space.text !== ' ' || space.glue) continue;
		const before = tokens[index - 1];
		if (before?.kind !== 'word') continue;
		let end = index + 1;
		while (tokens[end]?.kind === 'space') end++;
		const after = tokens[end];
		if (after?.kind !== 'word') continue;
		const hyphen =
			before.text.endsWith(NON_BREAKING_HYPHEN) || after.text.startsWith(NON_BREAKING_HYPHEN);
		const nbsp =
			end === index + 1 &&
			(before.text.endsWith(NO_BREAK_SPACE) || after.text.startsWith(NO_BREAK_SPACE));
		if (hyphen || nbsp) {
			for (let glued = index; glued <= end; glued++) {
				const token = tokens[glued]!;
				if (hyphen) token.glue = 'nonBreakingHyphen';
				else token.glue ??= 'nbsp';
			}
		}
		index = end - 1;
	}
}

/** Keep tags with adjacent content unless a breakable space follows a start tag. */
function glueControlTags(tokens: BreakToken[], paragraph: LayoutParagraph): void {
	const canJoin = (token: BreakToken | undefined) =>
		token?.kind === 'word' || token?.kind === 'object' || token?.kind === 'tab';
	for (const [index, token] of tokens.entries()) {
		const edge = paragraph.runs[token.runIndex]?.contentControlTag;
		if (!edge) continue;
		// A start tag that follows a word with no space is no line break opportunity either: Word
		// keeps the word, the tag and the content together (#410).
		const previous = tokens[index - 1];
		if (edge === 'start' && (previous?.kind === 'word' || previous?.kind === 'object'))
			token.glue = 'controlTag';
		if (edge === 'start' && tokens[index + 1]?.kind === 'space' && !tokens[index + 1]?.glue)
			continue;
		const step = edge === 'start' ? 1 : -1;
		let neighbor = index + step;
		while (tokens[neighbor]?.kind === 'space') neighbor += step;
		if (!canJoin(tokens[neighbor])) continue;
		for (let join = Math.min(index, neighbor) + 1; join <= Math.max(index, neighbor); join++) {
			const next = tokens[join];
			if (next) next.glue = 'controlTag';
		}
	}
}

/**
 * Word's automatic space between East Asian letters and Western letters or digits, a quarter em
 * of the preceding character, recorded on the word before each such boundary.
 */
function applyAutoSpace(paragraph: LayoutParagraph, tokens: BreakToken[]): void {
	if (paragraph.autoSpaceDE === false && paragraph.autoSpaceDN === false) return;
	for (let index = 1; index < tokens.length; index++) {
		const previous = tokens[index - 1];
		const token = tokens[index];
		if (previous?.kind !== 'word' || token?.kind !== 'word') continue;
		const prevLen = previous.text.length;
		const nextLen = token.text.length;
		if (prevLen === 0 || nextLen === 0) continue;
		// East Asian characters start at U+2E80 (CJK Radicals); skip pure Western boundaries fast.
		if (previous.text.charCodeAt(prevLen - 1) < 0x2e80 && token.text.charCodeAt(0) < 0x2e80)
			continue;
		const run = paragraph.runs[previous.runIndex];
		if (!run || run.synthetic || paragraph.runs[token.runIndex]?.synthetic) continue;
		const kind = eastAsianAutoSpace(
			graphemesOf(previous.text).at(-1) ?? '',
			graphemesOf(token.text)[0] ?? '',
		);
		if (!kind || (kind === 'alpha' ? paragraph.autoSpaceDE : paragraph.autoSpaceDN) === false)
			continue;
		previous.spaceAfterPx = fontOf(run).sizePx * AUTO_SPACE_EM;
	}
}

/**
 * The text before a single hanging East Asian mark (`w:overflowPunct`), which may be part of a
 * word or a separate kinsoku-glued token. Undefined when the last mark cannot hang. A Latin mark
 * (below U+0100: `,` `.` `;` `)`) never hangs, even in a run with an East Asian language: Word 16
 * wraps the word it ends, in modes 11 and 15, ja-JP and zh-CN alike (R-ponct-pendante; 20's
 * « compte rendu, »). Other marks, such as the closing curly quotes, follow `hangsAtLineEnd`.
 */
export function prefixBeforeHangingMark(
	paragraph: LayoutParagraph,
	tokens: readonly BreakToken[],
	index: number,
): string | undefined {
	const token = tokens[index];
	if (token?.kind !== 'word' || paragraph.overflowPunct === false || paragraph.align !== 'justify')
		return undefined;
	const run = paragraph.runs[token.runIndex];
	const language = run?.kinsokuLanguage;
	const sets = runKinsoku(paragraph, run);
	if (!language || !sets) return undefined;
	const chars = graphemesOf(token.text);
	const mark = chars.pop();
	if (!mark || mark.codePointAt(0)! < 0x100 || !hangsAtLineEnd(mark, language)) return undefined;
	const previous = chars.at(-1);
	if (
		previous
			? prohibitedAtLineStart(previous, sets) || !prohibitedAtLineStart(mark, sets)
			: token.glue !== 'kinsoku'
	)
		return undefined;
	const next = tokens[index + 1];
	return next?.kind === 'word' && next.glue ? undefined : token.text.slice(0, -mark.length);
}

export function tokenizeParagraph(paragraph: LayoutParagraph): {
	tokens: BreakToken[];
	runOffsets: number[];
} {
	const tokens: BreakToken[] = [];
	const runOffsets: number[] = [];
	let cursor = 0;
	let hasTags = false;
	let pastPageBreak = false;
	const lastFlowRun = paragraph.allowWrappingPictureContinuation
		? paragraph.runs.reduce(
				(last, run, index) =>
					!run.hidden && (run.text || run.object || run.breakAfter) ? index : last,
				-1,
			)
		: -1;
	const wrappingContinuation =
		lastFlowRun >= 0 && paragraph.runs[lastFlowRun]?.breakAfter === 'page';
	const pageTextBoxOffsets =
		paragraph.floats &&
		new Set(
			paragraph.floats
				.filter((float) => float.relativeFromV === 'page' && float.textBox)
				.map((float) => float.sourceOffset),
		);
	const wrappingOffsets =
		wrappingContinuation &&
		new Set(
			paragraph.floats
				?.filter(
					(float) => float.contentType.startsWith('image/') && !float.textBox && wrapsText(float),
				)
				.map((float) => float.sourceOffset),
		);
	paragraph.runs.forEach((run, runIndex) => {
		const start = tokens.length;
		runOffsets.push(cursor);
		if (run.hidden) {
			if (!run.synthetic) cursor += sourceLengthOf(run);
			return;
		}
		if (run.contentControlTag) {
			hasTags = true;
			tokens.push({ kind: 'word', runIndex, sourceStart: 0, text: run.text });
		} else if (run.object) tokens.push({ kind: 'object', runIndex, sourceStart: 0 });
		else if (run.marker) {
			// A marker such as "Chapter 1.2" is indivisible; its separator still acts
			// as a real tab or space after the aligned glyphs.
			tokens.push({
				kind: 'word',
				runIndex,
				sourceStart: 0,
				text: run.text.slice(0, run.marker.length),
			});
			tokens.push(...tokenizeRun(run.text.slice(run.marker.length), runIndex));
		} else {
			tokens.push(
				...tokenizeRun(
					run.text,
					runIndex,
					runKinsoku(paragraph, run),
					paragraph.ideographicSpaceIsPadding,
				),
			);
			glueAcrossRuns(paragraph, tokens, start);
			// Word reserves a continuation line for a wrapping picture left after the last break.
			if (
				pastPageBreak &&
				tokens.length === start &&
				(pageTextBoxOffsets?.has(cursor) ||
					(runIndex > lastFlowRun && wrappingOffsets && wrappingOffsets.has(cursor)))
			)
				tokens.push({ kind: 'word', text: '', runIndex, sourceStart: 0 });
		}
		if (run.breakAfter) appendBreakMarker(tokens, runIndex, run.text.length, run.breakAfter);
		if (run.breakAfter === 'page') pastPageBreak = true;
		// A list label maps to the start of the paragraph's text for click-to-cursor.
		if (run.synthetic) {
			for (const token of tokens) if (token.runIndex === runIndex) token.sourceStart = 0;
		} else cursor += sourceLengthOf(run);
	});
	glueSpacesAtNoBreakCharacters(tokens);
	if (hasTags) glueControlTags(tokens, paragraph);
	applyAutoSpace(paragraph, tokens);
	return { tokens, runOffsets };
}

export interface PlacedToken {
	/** A widened space which justification neither stretches nor shrinks. */
	fixedWidth?: true;
	token: BreakToken;
	widthPx: number;
	/** Rendered text when it differs from `token.text` (e.g. a hyphenated prefix with `-`). */
	displayText?: string;
	/** Glyph position and consumed advance differ for centered/right-aligned list markers. */
	xOffsetPx?: number;
	advancePx?: number;
	/** Part of `widthPx`: the kerning pair this token's last glyph makes with the next token's first. */
	kernAfterPx?: number;
	/** Total advance when this token is the second or later space in a row. */
	spaceRunPx?: number;
	forgetAlignment?: true;
	leader?: LayoutFragment['leader'];
	positionalTab?: LayoutFragment['positionalTab'];
}
