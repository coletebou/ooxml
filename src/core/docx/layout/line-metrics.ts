import { normaliseFamily } from '../../text/symbol-font-names';
import { fontMetrics, type LayoutFontSpec, type TextMeasurer } from './measure';
import type { BreakToken } from './text-breaks';
import type { LayoutParagraph, LayoutRun } from './input';
import { DEFAULT_FONT_SIZE_PT, ptToPx, twipsToPx } from './units';
import { fontOf, type PlacedToken } from './paragraph-tokens';
import { contentControlTagMetrics } from './content-control-tag-metrics';

/** How far superscript text is raised and subscript lowered, as a share of the run's size. */
const SUPER_RAISE = 0.33;
const SUB_DROP = 0.14;

/**
 * The share of a `w14:shadow`'s blur radius (and of its offset's vertical part) that Word adds to
 * the line, by the run's size in points. It grows with the size and not with the face: Arial,
 * Times New Roman and Calibri give the same steps (R-effets-taille, Word 16: 0.28 at 11 pt,
 * 0.44 at 22 pt, 0.71 at 44 pt for blur radii of 3, 6 and 12 pt and offsets of 3 pt; #397: 0.345
 * at 14 pt). Interpolated between those sizes, extended along the overall slope outside them.
 */
const SHADOW_ROOM_SHARE: readonly (readonly [sizePt: number, share: number])[] = [
	[11, 0.28],
	[14, 0.345],
	[22, 0.437],
	[44, 0.71],
];
const SHADOW_ROOM_SLOPE = 0.0124;

export function shadowRoomShare(sizePt: number): number {
	const first = SHADOW_ROOM_SHARE[0]!;
	if (sizePt <= first[0]) return Math.max(0, first[1] - (first[0] - sizePt) * SHADOW_ROOM_SLOPE);
	for (let i = 1; i < SHADOW_ROOM_SHARE.length; i++) {
		const [size, share] = SHADOW_ROOM_SHARE[i]!;
		if (sizePt <= size) {
			const [lowSize, lowShare] = SHADOW_ROOM_SHARE[i - 1]!;
			return lowShare + ((share - lowShare) * (sizePt - lowSize)) / (size - lowSize);
		}
	}
	const last = SHADOW_ROOM_SHARE.at(-1)!;
	return last[1] + (sizePt - last[0]) * SHADOW_ROOM_SLOPE;
}

/**
 * The room a `w14:shadow` takes above and below its text: a share of the blur radius, moved down
 * by the same share of the offset's vertical part (#397), the share set by the run's size.
 */
function shadowRoomPx(
	shadow: LayoutRun['textShadow'],
	sizePt: number,
): { above: number; below: number } {
	if (!shadow) return { above: 0, below: 0 };
	const emuToPx = 96 / 914400;
	const blur = shadow.blurRad * emuToPx;
	const drop = shadow.dist * emuToPx * Math.sin(((shadow.dir / 60000) * Math.PI) / 180);
	const share = shadowRoomShare(sizePt);
	return {
		above: Math.max(0, share * (blur - drop)),
		below: Math.max(0, share * (blur + drop)),
	};
}

/**
 * The room a `w14:reflection` takes below its text: the text above the baseline mirrored under it,
 * cut at `endPos` and scaled by `sy`, pushed down by `dist` and spread by its blur like a glow, less
 * the descent already there; nothing above. Word 16 (R-reflet, Arial, Times New Roman and Calibri,
 * 11 to 60 pt, end 0 to 100 %, distance 0 to 4 pt, blur 0 to 6 pt, sy -50 and -100 %): within 0.12 pt
 * for the end, size and scale; blur and distance measured at 22 pt.
 */
function reflectionRoomPx(
	reflection: LayoutRun['textReflection'],
	sizePt: number,
	{ ascent, descent }: { ascent: number; descent: number },
): number {
	if (!reflection || reflection.endPos <= 0) return 0;
	const emuToPx = 96 / 914400;
	const mirrored = (Math.abs(reflection.sy) / 100000) * (reflection.endPos / 100000) * ascent;
	const blur = reflection.blurRad * emuToPx * 0.77 * shadowRoomShare(sizePt);
	const dist = reflection.dist * emuToPx * 1.26;
	return Math.max(0, mirrored + blur + dist - descent);
}

/**
 * The room a run's `w14:shadow` and `w14:glow` take above and below its text, the larger of the
 * two on each side. A glow takes the room of a shadow blurred to 0.77 of its radius, at 11, 22
 * and 44 pt (R-effets-texte, R-effets-taille, Word 16).
 */
function effectRoomPx(
	run: LayoutRun | undefined,
	sizePt: number,
	metrics: { ascent: number; descent: number },
): { above: number; below: number } {
	const shadow = shadowRoomPx(run?.textShadow, sizePt);
	const reflection = reflectionRoomPx(run?.textReflection, sizePt, metrics);
	if (!run?.textGlow) return { above: shadow.above, below: Math.max(shadow.below, reflection) };
	const glow = (run.textGlow.rad * 96 * 0.77 * shadowRoomShare(sizePt)) / 914400;
	return {
		above: Math.max(shadow.above, glow),
		below: Math.max(shadow.below, glow, reflection),
	};
}

const tagExtent = {
	above: ptToPx(contentControlTagMetrics.lineAscentPt),
	below: ptToPx(contentControlTagMetrics.lineDescentPt),
	ascent: ptToPx(contentControlTagMetrics.boxAscentPt),
	descent: ptToPx(contentControlTagMetrics.boxHeightPt - contentControlTagMetrics.boxAscentPt),
};

/** Where a token's box sits relative to the baseline: its extent above and below it. */
export function tokenExtent(
	token: BreakToken,
	paragraph: LayoutParagraph,
	fonts: LayoutFontSpec[],
	measurer: TextMeasurer,
	forLine = false,
): { above: number; below: number; ascent: number; descent: number } {
	const run = paragraph.runs[token.runIndex];
	if (
		forLine &&
		token.kind === 'object' &&
		(run?.object?.fixedFormCheckboxSize || run?.object?.autoFormCheckboxUsesBoxFontMetrics)
	) {
		// A checkbox with box-font metrics contributes the line metrics of the font at its size.
		const { ascent, descent } = fontMetrics(measurer, {
			...(fonts[token.runIndex] ?? fontOf(run)),
			sizePx: run.object.heightPx,
		});
		return { above: ascent, below: descent, ascent, descent };
	}
	if (token.kind === 'object' && run?.object) {
		// A horizontal line's room ends at the line's bottom, which is at least the run's own line.
		if (run.object.rule) {
			const { ascent, descent } = fontMetrics(
				measurer,
				fonts[token.runIndex] ?? fontOf({ text: '' }),
			);
			const above = Math.max(ascent, run.object.heightPx - descent);
			return { above, below: descent, ascent: above, descent };
		}
		const { inlinePictureFrame: frame } = run.object;
		const effects = frame ?? run.object.inlineEffectExtentPx;
		const height = frame?.sideways ? run.object.widthPx : run.object.heightPx;
		// Only an inline picture follows `w:position`; rendered objects such as equations keep
		// their own baseline and line metrics. Image-filled shapes still have a chart paint payload.
		const isPicture = !!run.object.partName && !run.object.chart;
		const shift = isPicture ? (run.positionPx ?? 0) : 0;
		const below = Math.min(run.object.descentPx ?? 0, height) - shift;
		const ascent = height - below;
		const above = ascent + (effects?.bottom ?? 0) + (forLine ? (effects?.top ?? 0) : 0);
		return { above, below, ascent, descent: below };
	}
	if (run?.contentControlTag) return tagExtent;
	const font = fonts[token.runIndex] ?? fontOf({ text: '' });
	const { ascent, descent } = fontMetrics(
		measurer,
		forLine && run?.script
			? { ...font, sizePx: ptToPx(run.fontSizePt ?? DEFAULT_FONT_SIZE_PT) }
			: font,
	);
	const size = ptToPx(run?.fontSizePt ?? DEFAULT_FONT_SIZE_PT);
	const scriptShift =
		run?.script === 'super' ? SUPER_RAISE * size : run?.script === 'sub' ? -SUB_DROP * size : 0;
	const shift = scriptShift + (run?.positionPx ?? 0);
	if (forLine) {
		// A script measures at its unscaled size for line height. Its rise or drop only moves the glyph.
		const lineShift = run?.positionPx ?? 0;
		const room = effectRoomPx(run, run?.fontSizePt ?? DEFAULT_FONT_SIZE_PT, { ascent, descent });
		const border = run?.textBorder;
		const inset = border ? border.widthPx + border.spacePx : 0;
		const mark = run?.emphasis;
		const roomForMark = mark && mark !== 'none' ? font.sizePx * 0.5 : 0;
		return {
			above: ascent + lineShift + room.above + inset + (mark === 'underDot' ? 0 : roomForMark),
			below: descent - lineShift + room.below + inset + (mark === 'underDot' ? roomForMark : 0),
			ascent,
			descent,
		};
	}
	return { above: ascent + shift, below: descent - shift, ascent, descent };
}

/**
 * How much more of a token's face Word counts above the baseline than `tokenExtent` does (the
 * face's whole line gap above its ascent), for the measurers that report it (`wordAscentOf`).
 */
function gapAbove(
	token: BreakToken,
	paragraph: LayoutParagraph,
	fonts: LayoutFontSpec[],
	measurer: TextMeasurer,
): number {
	const run = paragraph.runs[token.runIndex];
	if (!measurer.wordAscentOf || (token.kind === 'object' && run?.object)) return 0;
	const font = fonts[token.runIndex] ?? fontOf(run ?? { text: '' });
	const sized = run?.script
		? { ...font, sizePx: ptToPx(run.fontSizePt ?? DEFAULT_FONT_SIZE_PT) }
		: font;
	return measurer.wordAscentOf(sized) - fontMetrics(measurer, sized).ascent;
}

/** Where Word puts the baseline of a line with exact spacing, as a share of the line height. */
const EXACT_BASELINE_RATIO = 0.8;

/** Word treats en, em and four-per-em spaces like ordinary spaces for line height. */
export function isLineHeightSpacing(text: string): boolean {
	return /^[ \t\n\u2002\u2003\u2005]*$/u.test(text);
}

/**
 * A chart part (`c:chart`) drawn inline. Word spaces its line like a picture's: the line spacing
 * multiple adds room from the surrounding font, not from the chart's height. Shapes, groups and
 * ink painted the same way keep the plain multiple.
 */
function isDataChart(object: NonNullable<LayoutRun['object']>): boolean {
	const chart = object.chart;
	return (
		!!chart &&
		!chart.shape &&
		!chart.groupShape &&
		!chart.lockedCanvas &&
		!chart.ink &&
		!chart.pageShape
	);
}

/**
 * A line's height and baseline: the tallest extent above and below the baseline over its tokens
 * (inline pictures sit on the baseline), scaled by the paragraph's line spacing. At-least
 * spacing adds its extra space above the text, so the baseline sits one descent above the line's
 * bottom; exact spacing puts the baseline at 80 % of the line height. Multiple spacing above single (`w:lineRule="auto"`, `w:line` > 240) adds it
 * below the text instead: Word keeps the baseline one ascent below the line's top and lets that
 * extra space (`extraBelowPx`) of a page's last line run past the bottom margin (#360).
 */
export function lineMetrics(
	placed: PlacedToken[],
	fonts: LayoutFontSpec[],
	paragraph: LayoutParagraph,
	measurer: TextMeasurer,
	lastLine = false,
	/** The font of the line break that ends this line, if one does. */
	breakFont?: LayoutFontSpec,
): { heightPx: number; baselinePx: number; extraBelowPx: number; uncountedPx: number } {
	// A run that holds only spaces or tabs does not make a line taller than its other text (#393, #602).
	const spaceOnly = (token: BreakToken) => {
		const text = paragraph.runs[token.runIndex]?.text;
		if (token.kind === 'space' || token.kind === 'tab') return !text?.trim();
		return token.kind === 'word' && !!text && isLineHeightSpacing(text);
	};
	const isSpacingNeutral = (token: BreakToken) =>
		paragraph.runs[token.runIndex]?.keepLineSpacing === true;
	const lastMarkFont =
		lastLine &&
		paragraph.blankLastLineFont &&
		placed.every(
			({ token }) =>
				token.kind === 'space' ||
				token.kind === 'tab' ||
				spaceOnly(token) ||
				isSpacingNeutral(token) ||
				paragraph.runs[token.runIndex]?.marker,
		)
			? paragraph.blankLastLineFont
			: undefined;
	const ignoredSpace = (token: BreakToken) =>
		(lastMarkFont && (token.kind === 'space' || token.kind === 'tab')) || spaceOnly(token);
	const hasText = placed.some(
		({ token }) =>
			!ignoredSpace(token) && !isSpacingNeutral(token) && !paragraph.runs[token.runIndex]?.marker,
	);
	const lineFont = lastMarkFont ?? paragraph.emptyLineFont;
	// A line left empty by a line break takes the height of the break's run, not of the paragraph
	// mark (M-144: « INSA.<w:br/><w:br/>L'étudiant » in 11 pt under a 12 pt mark, 12.65 pt in Word).
	const markFont = hasText
		? undefined
		: (breakFont ?? lineFont ?? fonts[0] ?? fontOf({ text: '' }));
	const mark = markFont ? fontMetrics(measurer, markFont) : undefined;
	// A shadowed paragraph mark makes the line it supplies taller, as a shadowed run does (2159).
	const markRoom =
		markFont && markFont === paragraph.emptyLineFont
			? shadowRoomPx(paragraph.emptyLineShadow, (markFont.sizePx * 3) / 4)
			: undefined;
	let above = (mark?.ascent ?? 0) + (markRoom?.above ?? 0);
	let below = (mark?.descent ?? 0) + (markRoom?.below ?? 0);
	// Tags Word does not count when it breaks a line (#415) keep their place above the baseline but
	// add nothing to the paragraph's height (#427): the lift is returned as `uncountedPx`, and the
	// paragraph takes it off its last line, not off the line that holds the tag (#434).
	let countedAbove = above;
	let objectAscent = 0;
	let objectDescent = 0;
	let pictureFontHeight = 0;
	let textAscent = 0;
	let textDescent = 0;
	let textSizePx = markFont?.sizePx ?? 0;
	let marker: { above: number; below: number; sizePx: number; symbol: boolean } | undefined;
	// With a measurer that reports the ascent Word counts, a list marker beside text (or alone on a
	// paragraph's last line) only raises the line's top, by how far its ascent passes the text's
	// (below); any other measurer keeps the marker in the line as above.
	const wordMarkers: LayoutFontSpec[] = [];
	const wordMode = !!measurer.wordAscentOf && (hasText || lastLine);
	// The text's ascent as Word counts it against a marker: its face's whole line gap above (the
	// paragraph mark's, on a line with no text of its own).
	let wordAbove =
		wordMode && !hasText && markFont ? (measurer.wordAscentOf?.(markFont) ?? mark?.ascent ?? 0) : 0;
	for (const { token } of placed) {
		if (isSpacingNeutral(token)) continue;
		const run = paragraph.runs[token.runIndex];
		if (!run?.marker && (hasText || lineFont) && ignoredSpace(token)) continue;
		const metrics = run?.object?.noteSeparator
			? fontMetrics(measurer, fonts[token.runIndex] ?? fontOf(run))
			: undefined;
		const extent = metrics
			? { above: metrics.ascent, below: metrics.descent }
			: tokenExtent(token, paragraph, fonts, measurer, true);
		const sizePx = run?.script
			? ptToPx(run.fontSizePt ?? DEFAULT_FONT_SIZE_PT)
			: (fonts[token.runIndex]?.sizePx ?? 0);
		if (run?.marker) {
			// A picture bullet stands on the baseline in place of its level's font, whose line
			// height Word does not take (3395).
			const picture = run.marker.picture;
			if (wordMode && !picture) {
				if (token.kind === 'word') wordMarkers.push(fonts[token.runIndex] ?? fontOf(run));
				continue;
			}
			marker = picture
				? { above: picture.heightPx, below: 0, sizePx, symbol: false }
				: { ...extent, sizePx, symbol: normaliseFamily(run.fontFamily) === 'symbol' };
			continue;
		}
		if (token.kind === 'object' && !metrics) {
			objectAscent = Math.max(objectAscent, extent.above);
			objectDescent = Math.max(objectDescent, extent.below);
			const object = run?.object;
			if (
				run &&
				object &&
				(object.textBox ||
					isDataChart(object) ||
					(!object.chart && object.contentType.startsWith('image/')))
			) {
				const pictureFont =
					object.textBox || paragraph.usePictureRunFontForLeading || placed.length > 1
						? (fonts[token.runIndex] ?? fontOf(run))
						: (paragraph.emptyLineFont ?? fonts[token.runIndex] ?? fontOf(run));
				const { ascent, descent } = fontMetrics(measurer, pictureFont);
				pictureFontHeight = Math.max(pictureFontHeight, ascent + descent);
				// A picture alone on its line is not shorter than a line of that font (Word 16, modes 14
				// and 15): a thin picture still takes a full line, a taller one only its own height.
				if (
					placed.length === 1 &&
					!object.textBox &&
					Math.max(above, extent.above) + Math.max(below, extent.below) < ascent + descent
				) {
					above = Math.max(above, ascent);
					below = Math.max(below, descent);
					countedAbove = Math.max(countedAbove, ascent);
				}
			}
		} else {
			textSizePx = Math.max(textSizePx, sizePx);
			textAscent = Math.max(textAscent, extent.above);
			textDescent = Math.max(textDescent, extent.below);
		}
		above = Math.max(above, extent.above);
		below = Math.max(below, extent.below);
		if (wordMode)
			wordAbove = Math.max(wordAbove, extent.above + gapAbove(token, paragraph, fonts, measurer));
		if (!run?.contentControlTagUncounted) countedAbove = Math.max(countedAbove, extent.above);
	}
	countedAbove = Math.min(countedAbove, above);
	// A list label adds room above the text without increasing its descent, whatever its size or
	// font: Word's line under a label with a deeper descent keeps the text's (R-etiquette-2454: an
	// Univers "-" over Cambria 10 pt is Univers' ascent plus Cambria's descent, 12.11 pt, not
	// 12.39; R-fleche-titre: a Cambria Math label raises a 72 pt Arial heading 1 pt, not 1.7).
	// In an empty numbered item, the paragraph mark takes the place of the text (#632).
	// The line's own height before an oversized label raises it: Word spaces the line from it.
	const unraisedHeight = above + below;
	const raisedByMarker = !!marker && marker.above > above;
	if (marker && marker.above > above) {
		below = Math.max(below, objectDescent);
		above = marker.above;
		countedAbove = Math.max(countedAbove, above);
	}
	const lift = above - countedAbove;
	above = countedAbove;
	// Word raises a line by how far a list marker's ascent passes the text's: a Symbol bullet larger
	// than the text beside it adds the same height at single, 1.5 and double spacing, and a smaller
	// one adds nothing. Beside text the raise is not multiplied by the line spacing, the marker's
	// descent does not count, and exact spacing ignores it. A line that holds only a number is as
	// tall as the mark raised by the number, and Word applies the line spacing to that whole height.
	let raise = 0;
	for (const font of wordMarkers)
		raise = Math.max(raise, (measurer.wordAscentOf?.(font) ?? 0) - wordAbove);
	above += raise;
	const scaledRaise = !hasText ? raise : 0;
	const natural = above + below;
	const rule = paragraph.lineSpacingRule ?? 'auto';
	const spacingTwips = paragraph.lineSpacingTwips;
	const multiple = (spacingTwips ?? 240) / 240;
	const lineGrid = paragraph.lineGridPitchPx;
	if (lineGrid && rule !== 'exact') {
		const naturalOnGrid = Math.max(1, Math.ceil(natural / lineGrid - 1e-9)) * lineGrid;
		const minimum =
			rule === 'atLeast'
				? spacingTwips === undefined
					? 0
					: twipsToPx(spacingTwips)
				: lineGrid * multiple;
		const heightPx = Math.max(naturalOnGrid, minimum);
		const baselinePx =
			rule === 'atLeast'
				? heightPx - below - (naturalOnGrid - natural) / 2
				: above + (heightPx - natural) / 2;
		return {
			heightPx: heightPx + lift,
			baselinePx: baselinePx + lift,
			extraBelowPx: 0,
			uncountedPx: lift,
		};
	}
	const gridPitch = paragraph.gridLinePitchPx;
	// Inline pictures enlarge the single-spaced box. Word bases the space added below it on
	// the surrounding font, even when a picture occupies the entire line.
	// A Symbol bullet or label taller than the text is spaced the same way: the multiple adds room
	// from the text's line, and the label only its overflow above (M-111: Arial 10 pt at 1.2 lines
	// with a Symbol bullet, Word 14.5 pt, not 14.6; M-104: Calibri 11 pt at 1.15, 16.03, not 16.1).
	const spacingHeight = raisedByMarker
		? Math.max(pictureFontHeight, unraisedHeight)
		: Math.max(pictureFontHeight, textAscent + textDescent);
	// The part of the line the spacing multiplies: all of it, but for a marker's raise beside text.
	const spaced = natural - raise + scaledRaise;
	const autoHeight =
		Math.max(
			objectAscent + below,
			(pictureFontHeight || raisedByMarker) && multiple > 1 && spacingHeight < spaced
				? spaced + (multiple - 1) * spacingHeight
				: spaced * multiple,
		) +
		(raise - scaledRaise);
	if (gridPitch && rule !== 'exact') {
		const requested =
			rule === 'atLeast'
				? Math.max(natural, spacingTwips != null ? twipsToPx(spacingTwips) : 0)
				: autoHeight;
		const heightPx = Math.max(1, Math.ceil(requested / gridPitch)) * gridPitch;
		return {
			heightPx: heightPx + lift,
			baselinePx: above + (heightPx - natural) / 2 + lift,
			extraBelowPx: 0,
			uncountedPx: lift,
		};
	}
	if (rule !== 'exact' && rule !== 'atLeast') {
		const heightPx = autoHeight;
		const extraBelowPx = Math.max(0, heightPx - natural);
		// Tightened text lines scale the descent along with the height of the line.
		const descent = heightPx < natural && !objectAscent ? (below * heightPx) / natural : below;
		return {
			heightPx: heightPx + lift,
			baselinePx: heightPx - descent - extraBelowPx + lift,
			extraBelowPx,
			uncountedPx: lift,
		};
	}
	if (rule === 'exact' && spacingTwips != null) {
		// Word puts the baseline of an exact line at 80 % of its height, whatever the font (#419).
		const heightPx = twipsToPx(spacingTwips);
		return {
			heightPx,
			baselinePx: heightPx * EXACT_BASELINE_RATIO,
			extraBelowPx: 0,
			uncountedPx: 0,
		};
	}
	const heightPx =
		rule === 'exact'
			? natural
			: Math.max(natural, spacingTwips != null ? twipsToPx(spacingTwips) : 0);
	return {
		heightPx: heightPx + lift,
		baselinePx: heightPx - below + lift,
		extraBelowPx: 0,
		uncountedPx: lift,
	};
}
