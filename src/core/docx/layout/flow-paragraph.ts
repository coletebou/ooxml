import type { PageCursor } from './page-cursor';
import { adjustForWidowOrphan, widowControlEnabled } from './keep-rules';
import { floatExceedsBottomLimit, hasCrowdedFloatAnchor } from './floats';
import { anchorFloatsPassBottomMargin } from './float-bottom-margin';
import type { ParagraphLayoutResult } from './paragraph-layout';
import type { LayoutParagraph, LayoutSection } from './input';
import type { LayoutColumnBox, LayoutFootnoteBox, LayoutLine, LayoutParagraphBox } from './result';
import { inFlow, offsetParagraphFrame } from './result';
import { tokenPosition, type TokenPosition } from './text-breaks';
import { expectDefined } from '../expect-defined';
import { PAGE_BOTTOM_TOLERANCE_PX } from './units';

export interface ParagraphPlacement {
	/** Measured Word compatibility modes do not reserve a text line for an empty column-break marker. */
	trimLeadingColumnBreak?: boolean;
	paragraph: LayoutParagraph;
	layout: ParagraphLayoutResult;
	/** Spacing-before in px, with `w:contextualSpacing` suppression already resolved by the caller. */
	spacingBeforePx: number;
	/** Compatibility modes before 15 keep the space before of a paragraph that starts a page by `pageBreakBefore`. */
	keepSpaceBeforePageBreak?: boolean;
	/** The last block of the document: a page break after its last line starts no page (#438). */
	endsDocument?: true;
	/** Keep notes that fit at their reference line whole as later body lines are considered. */
	keepWholeFootnotes?: true;
	suppressTrackBottomHyphenation?: LayoutSection['suppressTrackBottomHyphenation'];
	keepWrappingFloatsAboveBottomMargin?: true;
	/** Mode 15: the last line's space after must fit above the notes separator (R-apres-sur-notes). */
	spacingAfterAboveNotes?: true;
	spacingAfterBesideWrapAtBottom?: true;
	/** Spacing-after in px when it differs from the paragraph's own (contextual spacing). */
	spacingAfterPx?: number;
	/**
	 * Minimum height (including this paragraph and any `keepNext` chain after
	 * it, as resolved by the caller) that must fit before this paragraph may
	 * start; 0 when neither `keepNext` nor `keepLines` apply.
	 */
	requiredTogetherPx: number;
	/**
	 * When true, `requiredTogetherPx` may move the paragraph to the next
	 * page/column even if the chain is taller than one page/column (#578).
	 */
	moveOversizedKeepChain?: boolean;
	/**
	 * Height needed after this paragraph's last line for a `keepNext` paragraph
	 * without `keepLines` that is allowed to split across pages (#579).
	 */
	keepNextAfterPx?: number;
	/** Lays unconsumed tokens out at the cursor's new column and page position. */
	reflow?: (
		startToken: TokenPosition,
		spacingBeforePx: number,
		suppressHyphenOnLines?: ReadonlySet<number>,
	) => ParagraphLayoutResult;
	hasExclusions?: (pageIndex: number) => boolean;
	/** Notes referenced by these lines, laid out at the cursor's current column width. */
	footnotes?: (lines: readonly LayoutLine[], includeUnanchored: boolean) => LayoutFootnoteBox[];
}

function precedingInFlowBlockIndex(blocks: LayoutColumnBox['blocks'], before: number): number {
	for (let index = before - 1; index >= 0; index--) {
		const block = blocks[index];
		if (block && inFlow(block)) return index;
	}
	return -1;
}

/**
 * Places one paragraph's lines into `cursor`, splitting across page/column
 * boundaries as needed. Honors `pageBreakBefore`, the keep-together height
 * computed by the caller (chained `keepNext`/whole-paragraph `keepLines`),
 * default 2-line widow/orphan control, and any explicit page/column break
 * tokens carried on the paragraph's runs.
 */
export function placeParagraph(
	cursor: PageCursor,
	placement: ParagraphPlacement,
	note: (message: string) => void,
): void {
	const { paragraph, requiredTogetherPx, reflow } = placement;
	const spacingAfterPx = placement.spacingAfterPx ?? placement.layout.spacingAfterPx;
	const absorbsFinalPageBreak =
		placement.endsDocument || paragraph.terminalSectionPageBreak === 'absorb';
	// Compatibility modes before 15 keep the space before of a `pageBreakBefore` paragraph.
	const dropsSpaceBefore = () =>
		cursor.atContinuationTop && !(paragraph.pageBreakBefore && placement.keepSpaceBeforePageBreak);
	// Word gives a paragraph whose first content is a page break no space before, in mid page and at the page
	// foot, so one holding only the break stays on a nearly full page instead of moving on and leaving a blank
	// page. A space or text before the break keeps the space before. The space before that modes before 15 apply
	// again after the break is still the placement's.
	const firstLine = placement.layout.lines[0];
	const startsWithPageBreak =
		firstLine !== undefined &&
		placement.layout.pageBreakAfterLine.has(0) &&
		// A space before the break is trimmed from the line's fragments but still spans source text.
		firstLine.sourceEnd <= firstLine.sourceStart;
	let spacingBeforePx = dropsSpaceBefore() || startsWithPageBreak ? 0 : placement.spacingBeforePx;
	// Retain the empty paragraph line after a terminal column break in the measured modes,
	// and after a page break carrying the mark across a legacy section boundary.
	const trailingBreakLine = (result: ParagraphLayoutResult): ParagraphLayoutResult => {
		const end = result.lines.length - 1;
		const last = result.lines[end];
		const followsColumnBreak =
			placement.trimLeadingColumnBreak && result.columnBreakAfterLine.has(end);
		const followsPageBreak =
			paragraph.terminalSectionPageBreak === 'splitMark' && result.pageBreakAfterLine.has(end);
		if (!last || (!followsColumnBreak && !followsPageBreak)) return result;
		return {
			...result,
			contentHeightPx: result.contentHeightPx + last.heightPx,
			lines: [
				...result.lines,
				{
					...last,
					yPx: last.yPx + last.heightPx,
					fragments: [],
					sourceStart: last.sourceEnd,
					sourceEnd: last.sourceEnd,
				},
			],
		};
	};
	let layout = trailingBreakLine(placement.layout);
	let column: LayoutColumnBox = cursor.column;
	let pageIndex = cursor.page.index;
	if (paragraph.pageBreakBefore && cursor.hasPageContent) cursor.newPage();
	const lastPageBreak = paragraph.allowWrappingPictureContinuation
		? [...layout.pageBreakAfterLine].at(-1)
		: undefined;
	const continuation = lastPageBreak === undefined ? [] : layout.lines.slice(lastPageBreak + 1);
	// A drawing-only continuation is already opening its own page.
	const continuationStart = continuation.every(({ fragments }) =>
		fragments.every(({ text, object }) => !text && !object),
	)
		? continuation[0]?.sourceStart
		: undefined;
	const floats = paragraph.floats;
	const crowdedAnchor =
		placement.keepWrappingFloatsAboveBottomMargin &&
		floats &&
		hasCrowdedFloatAnchor(
			floats,
			cursor.page.widthPx - cursor.page.marginLeftPx - cursor.page.marginRightPx,
		);
	if (
		(cursor.hasPageContent &&
			floats?.some(
				(float) =>
					(continuationStart === undefined ||
						float.sourceOffset === undefined ||
						float.sourceOffset < continuationStart) &&
					floatExceedsBottomLimit(
						cursor.page,
						cursor.column,
						{
							topPx: cursor.page.marginTopPx + cursor.y + spacingBeforePx,
							heightPx: layout.contentHeightPx,
							spaceBeforePx: spacingBeforePx,
						},
						layout.lines,
						float,
						placement.keepWrappingFloatsAboveBottomMargin,
						crowdedAnchor,
					),
			)) ||
		(cursor.hasPageContent &&
			placement.keepWrappingFloatsAboveBottomMargin &&
			floats &&
			anchorFloatsPassBottomMargin(
				cursor.page,
				cursor.column,
				{
					topPx: cursor.page.marginTopPx + cursor.y + spacingBeforePx,
					heightPx: layout.contentHeightPx,
					spaceBeforePx: spacingBeforePx,
				},
				layout.lines,
				floats.filter(
					(float) =>
						continuationStart === undefined ||
						float.sourceOffset === undefined ||
						float.sourceOffset < continuationStart,
				),
			))
	) {
		cursor.newPage();
		if (dropsSpaceBefore()) spacingBeforePx = 0;
	}
	if (requiredTogetherPx > 0 && placement.footnotes) {
		cursor.holdFootnotes(
			paragraph.id,
			placement.footnotes(layout.lines, true),
			requiredTogetherPx,
			layout.lines[0]?.heightPx ?? 0,
		);
	}
	if (
		requiredTogetherPx > 0 &&
		(placement.moveOversizedKeepChain || requiredTogetherPx <= cursor.columnHeightPx) &&
		requiredTogetherPx > cursor.remainingHeightPx() + 1e-6 &&
		!cursor.atColumnTop
	) {
		cursor.newColumn();
	}
	if (dropsSpaceBefore()) spacingBeforePx = 0;

	const widow = widowControlEnabled(paragraph.widowControl);
	let lineCursor = 0;
	let nextToken: TokenPosition = 0;
	let firstSegment = true;
	const suppressedHyphenLines = new Set<number>();
	/** Space above the segment being placed: the paragraph's own for the first, else a carried one. */
	let carriedPx = 0;
	const leadPx = () => (firstSegment ? spacingBeforePx : carriedPx);
	let collapsedPageBreak: LayoutLine | undefined;
	// Borders and shading start with the text after a leading page break: Word draws none at the
	// foot of the page it leaves, consumed or not (R-saut-bordure).
	let afterCollapsedBreak = false;
	const opensFrame = () => firstSegment || afterCollapsedBreak;
	// A first line that only the space below a wrapping object pushes past an empty column's
	// bottom moves on once, as Word moves it: the next column has its own objects (or none).
	let deferredPastWrapGap = false;
	const lineHeight = (line: LayoutLine, index: number) =>
		line === collapsedPageBreak ||
		(placement.trimLeadingColumnBreak &&
			layout.columnBreakAfterLine.has(index) &&
			line.fragments.every((fragment) => !fragment.text && !fragment.object))
			? 0
			: line.heightPx;
	const placedNotes = new Set<string>();
	const notesFor = (lines: readonly LayoutLine[]): LayoutFootnoteBox[] =>
		(placement.footnotes?.(lines, firstSegment) ?? []).filter((item) => !placedNotes.has(item.id));
	const hold = (lines: readonly LayoutLine[], bodyMinimum: number): LayoutFootnoteBox[] => {
		const notes = notesFor(lines);
		if (placement.footnotes) {
			const last = lines.at(-1);
			const referenceHeights =
				notes.length && placement.keepWholeFootnotes ? new Map<string, number>() : undefined;
			if (last && referenceHeights)
				for (const line of lines)
					for (const fragment of line.fragments) {
						const id = paragraph.runs[fragment.runIndex]?.footnoteReferenceId;
						if (id && !referenceHeights.has(id))
							referenceHeights.set(
								id,
								bodyMinimum - (last.yPx + last.heightPx - line.yPx - line.heightPx),
							);
					}
			// Mode 14 keeps a reference line and defers its whole note only when moving the line
			// would carry this paragraph's whole part on the page, widow and orphan control
			// included; otherwise the paragraph breaks before the line (Word 16).
			const at = lines.findIndex((line) =>
				line.fragments.some((fragment) => {
					const id = paragraph.runs[fragment.runIndex]?.footnoteReferenceId;
					return notes.some((note) => note.id === id);
				}),
			);
			let staying = at;
			if (widow && lineCursor + at === layout.lines.length - 1) staying--;
			if (widow && firstSegment && staying === 1) staying = 0;
			cursor.holdFootnotes(
				paragraph.id,
				notes,
				bodyMinimum,
				Math.max(0, ...lines.map((line) => line.heightPx)),
				'paragraph',
				referenceHeights,
				staying <= 0,
			);
		}
		return notes;
	};
	const reflowIfNeeded = () => {
		if (!reflow || column === cursor.column) return;
		if (firstSegment && dropsSpaceBefore()) spacingBeforePx = 0;
		if (
			column.widthPx !== cursor.columnWidthPx ||
			suppressedHyphenLines.size ||
			placement.hasExclusions?.(pageIndex) ||
			placement.hasExclusions?.(cursor.page.index)
		) {
			suppressedHyphenLines.clear();
			layout = trailingBreakLine(reflow(nextToken, firstSegment ? spacingBeforePx : 0));
			lineCursor = 0;
		}
		column = cursor.column;
		pageIndex = cursor.page.index;
	};
	reflowIfNeeded();
	if (!layout.lines.length) {
		// An empty paragraph still occupies its spacing/blank-line height.
		cursor.place(
			{ kind: 'paragraph', blockId: paragraph.id, yPx: 0, heightPx: 0, lines: [] },
			spacingBeforePx + spacingAfterPx,
			spacingBeforePx,
		);
		return;
	}
	while (lineCursor < layout.lines.length) {
		reflowIfNeeded();
		hold(
			layout.lines.slice(lineCursor, lineCursor + 1),
			layout.lines[lineCursor] ? lineHeight(layout.lines[lineCursor]!, lineCursor) : 0,
		);
		// A continuation can fill an otherwise empty physical page. Advance before applying the
		// oversized-body-line fallback; the notes have made progress even though the body has not.
		cursor.advancePastFootnotes(
			layout.lines[lineCursor] ? lineHeight(layout.lines[lineCursor]!, lineCursor) : 0,
		);
		reflowIfNeeded();
		let cumulative = 0;
		let end = lineCursor;
		let forced: 'page' | 'column' | undefined;
		let movesPastWrapGap = false;
		let breaksAtOwnBottomClampedWrap = false;
		// A fresh layout computed its first line against this column's floats.
		// Only a line reused from the previous column can carry a stale gap.
		const keepLeadingGap = firstSegment || lineCursor === 0;
		for (let i = lineCursor; i < layout.lines.length; i++) {
			const line = expectDefined(layout.lines[i], 'paragraph line index');
			if (line.needsOwnPage && (i !== lineCursor || !cursor.atColumnTop)) {
				forced = 'page';
				break;
			}
			const gap = i === lineCursor && !keepLeadingGap ? 0 : (line.gapBeforePx ?? 0);
			const height = lineHeight(line, i) + gap;
			// Notes start below the paragraph's space after: it cannot run past the bottom margin into them.
			const finalSpaceAfter = i === layout.lines.length - 1 ? spacingAfterPx : 0;
			const held = hold(
				layout.lines.slice(lineCursor, i + 1),
				cumulative + height + leadPx() + finalSpaceAfter,
			);
			const spaceAboveNotes = held.length ? finalSpaceAfter : 0;
			const budget = cursor.remainingHeightPx() - leadPx();
			// A line that does not fit waits for the next column, unless the column is empty. Multiple
			// spacing's extra space below the text may run past the bottom margin (#360).
			// The borders around the paragraph, with their `w:space`, must fit above the bottom
			// margin too: unlike the space after, they cannot run past it (#389).
			const insetTop = opensFrame() ? layout.insetTopPx : 0;
			const insetBottom = i === layout.lines.length - 1 ? layout.insetBottomPx : 0;
			// Overhang at a trial limit can admit a line that makes the balancing trial fail.
			const overhang =
				line.extraBelowPx && !insetBottom && lineHeight(line, i) && cursor.allowsLineSpacingOverhang
					? line.extraBelowPx
					: 0;
			// In mode 15 the final space after must fit above a note area too; only the bottom margin
			// takes it. Earlier modes let it run into the separator (#1095).
			const afterAboveNotes =
				i === layout.lines.length - 1 &&
				spacingAfterPx > 0 &&
				placement.spacingAfterAboveNotes &&
				cursor.notesBelowBody
					? spacingAfterPx
					: 0;
			// A final line may need its spacing after for either constraint; count it once.
			const fitSpaceAfter =
				spaceAboveNotes ||
				afterAboveNotes ||
				(line.clearsLegacyFloatingTable ||
				(placement.spacingAfterBesideWrapAtBottom && line.besideWrap)
					? finalSpaceAfter
					: 0);
			const pastBottom =
				cumulative + height + insetTop + insetBottom + fitSpaceAfter - overhang >
				budget + PAGE_BOTTOM_TOLERANCE_PX;
			const onlyWrapGapPastBottom =
				pastBottom &&
				i === lineCursor &&
				gap > 0 &&
				!deferredPastWrapGap &&
				!paragraph.floats?.length &&
				height - gap + insetTop + insetBottom - overhang <= budget + 1e-6;
			if (
				pastBottom &&
				(end > lineCursor ||
					!cursor.atColumnTop ||
					cursor.hasPrecedingBand ||
					onlyWrapGapPastBottom)
			) {
				breaksAtOwnBottomClampedWrap =
					line.ownBottomClampedWrap === true &&
					gap > 0 &&
					cumulative + height - gap + insetTop + insetBottom - overhang <= budget + 1e-6;
				if (onlyWrapGapPastBottom && end === lineCursor) {
					deferredPastWrapGap = true;
					movesPastWrapGap = true;
				}
				// Word can consume a leading page break at the bottom of the current page even when
				// its empty marker cannot fit. A break in its own paragraph still takes a line.
				if (
					firstSegment &&
					i === lineCursor &&
					i + 1 < layout.lines.length &&
					layout.pageBreakAfterLine.has(i) &&
					line.sourceStart === line.sourceEnd &&
					line.fragments.every((fragment) => !fragment.text && !fragment.object) &&
					!paragraph.floats?.length &&
					!paragraph.footnotes?.length
				) {
					collapsedPageBreak = line;
					spacingBeforePx = 0;
					end = i + 1;
					forced = 'page';
				}
				break;
			}
			cumulative += height;
			end = i + 1;
			if (line.needsOwnPage || layout.pageBreakAfterLine.has(i)) {
				forced = 'page';
				break;
			}
			if (layout.columnBreakAfterLine.has(i)) {
				forced = 'column';
				break;
			}
		}
		let placedCount = end - lineCursor;
		const remainingLines = layout.lines.length - lineCursor;
		// Without keepLines, a keepNext paragraph whose last line fits on the page
		// while the following kept block does not must split so its tail moves with
		// the next paragraph (#579).
		const keepNextForcesSplit =
			!forced &&
			end === layout.lines.length &&
			(placement.keepNextAfterPx ?? 0) > 0 &&
			cumulative +
				(opensFrame() ? layout.insetTopPx : 0) +
				layout.insetBottomPx +
				(placement.keepNextAfterPx ?? 0) >
				cursor.remainingHeightPx() - leadPx() + 1e-6 &&
			(!cursor.atColumnTop || cursor.hasPrecedingBand);
		if (keepNextForcesSplit) {
			placedCount = adjustForWidowOrphan(remainingLines, Math.max(0, remainingLines - 1), widow);
		}
		const splitsParagraph = !forced && (end < layout.lines.length || keepNextForcesSplit);
		// A line forced out by its own picture against the paper edge goes alone in Word.
		const ownPictureForcesLastLine =
			placedCount >= 2 && remainingLines - placedCount === 1 && breaksAtOwnBottomClampedWrap;
		if (splitsParagraph && !keepNextForcesSplit && !ownPictureForcesLastLine)
			placedCount = adjustForWidowOrphan(remainingLines, placedCount, widow);
		// If widow/orphan control cannot fit on an empty track, try moving just the word
		// instead of placing a hyphenated line through the oversized-line fallback.
		if (splitsParagraph && placement.suppressTrackBottomHyphenation && cursor.atColumnTop)
			placedCount ||= end - lineCursor;
		if (splitsParagraph && placement.suppressTrackBottomHyphenation === 'moveLine') {
			// Word 2013 moves the whole line, preserving normal hyphenation on the next track.
			// Leave at least one line on an empty track so a short column can make progress.
			while (placedCount > 0 && layout.lines[lineCursor + placedCount - 1]?.autoHyphenated) {
				const shortened = adjustForWidowOrphan(remainingLines, placedCount - 1, widow);
				if (shortened === 0 && cursor.atColumnTop) break;
				placedCount = shortened;
			}
		}
		const lastOnTrack = placedCount - 1;
		if (
			placement.suppressTrackBottomHyphenation &&
			reflow &&
			splitsParagraph &&
			lastOnTrack >= 0 &&
			layout.lines[lineCursor + lastOnTrack]?.autoHyphenated &&
			!suppressedHyphenLines.has(lastOnTrack)
		) {
			suppressedHyphenLines.add(lastOnTrack);
			layout = trailingBreakLine(reflow(nextToken, leadPx(), suppressedHyphenLines));
			lineCursor = 0;
			continue;
		}
		if (placedCount === 0) {
			if (!cursor.atColumnTop || cursor.hasPrecedingBand || movesPastWrapGap) {
				// A stand-alone break owns a line. Keep the existing boundary if an empty paragraph
				// separates it from a table: that paragraph already occupies the separator line.
				if (
					layout.lines.length === 1 &&
					layout.pageBreakAfterLine.has(0) &&
					!paragraph.floats?.length &&
					!paragraph.footnotes?.length &&
					layout.lines[0]?.fragments.every((fragment) => !fragment.text && !fragment.object)
				) {
					if (absorbsFinalPageBreak) return;
					const blocks = cursor.column.blocks;
					const previousIndex = precedingInFlowBlockIndex(blocks, blocks.length);
					const previous = blocks[previousIndex];
					if (
						previous?.kind === 'paragraph' &&
						!previous.frame &&
						previous.lines.length === 1 &&
						previous.lines[0]?.fragments.every((fragment) => !fragment.text && !fragment.object) &&
						blocks[precedingInFlowBlockIndex(blocks, previousIndex)]?.kind === 'table'
					) {
						cursor.newPage();
						return;
					}
				}
				if (forced === 'page' || (cursor.atColumnTop && cursor.hasPrecedingBand)) {
					cursor.newPage();
					if (firstSegment && dropsSpaceBefore()) spacingBeforePx = 0;
					continue;
				}
				cursor.newColumn();
				if (firstSegment && dropsSpaceBefore()) spacingBeforePx = 0;
				continue;
			}
			note(
				'A paragraph line was taller than an empty page/column and was placed without splitting.',
			);
			placedCount = Math.max(1, end - lineCursor);
		}
		const first = expectDefined(layout.lines[lineCursor], 'first line of paragraph segment');
		const leadingGapPx =
			keepLeadingGap && first !== collapsedPageBreak ? (first.gapBeforePx ?? 0) : 0;
		const origin = first.yPx - leadingGapPx - (opensFrame() ? layout.insetTopPx : 0);
		const placedLines = layout.lines.slice(lineCursor, lineCursor + placedCount);
		const last = expectDefined(placedLines.at(-1), 'last line of paragraph segment');
		const committedNotes = hold(
			placedLines,
			last.yPx -
				first.yPx +
				leadingGapPx +
				lineHeight(last, lineCursor + placedCount - 1) +
				leadPx(),
		);
		const segmentLines = placedLines.map((line, index) => ({
			...line,
			yPx: line.yPx - origin,
			heightPx: lineHeight(line, lineCursor + index),
		}));
		const isFinal = lineCursor + placedCount >= layout.lines.length;
		const lastLine = segmentLines.at(-1);
		if (isFinal && spacingAfterPx > 0 && lastLine) lastLine.spaceAfterPx = spacingAfterPx;
		const isLastSegment = lineCursor + placedCount >= layout.lines.length;

		const segmentHeight =
			(lastLine ? lastLine.yPx + lastLine.heightPx : 0) +
			(isLastSegment ? layout.insetBottomPx : 0);
		const leadingBreak =
			first === collapsedPageBreak ||
			(firstSegment &&
				forced === 'page' &&
				placedCount === 1 &&
				first.sourceStart === first.sourceEnd &&
				first.fragments.every((fragment) => !fragment.text && !fragment.object));
		const frame = leadingBreak ? undefined : offsetParagraphFrame(layout.frame, leadingGapPx);
		const box: LayoutParagraphBox = {
			kind: 'paragraph',
			blockId: paragraph.id,
			yPx: 0,
			heightPx: segmentHeight,
			lines: segmentLines,
			...(leadPx() ? { spaceBeforePx: leadPx() } : {}),
			...(frame ? { frame } : {}),
		};
		const advance = leadPx() + segmentHeight + (isFinal ? spacingAfterPx : 0);
		cursor.place(box, advance, leadPx());
		for (const item of committedNotes) placedNotes.add(item.id);
		const lastPlaced = layout.lines[lineCursor + placedCount - 1];
		if (lastPlaced?.nextToken !== undefined)
			nextToken = tokenPosition(lastPlaced.nextToken, lastPlaced.nextTokenOffset);
		lineCursor += placedCount;
		suppressedHyphenLines.clear();
		// Compatibility modes before 15 (measured in 11, 12 and 14) apply the space before again at the
		// top of the page that a break opening the paragraph starts, not after other content (#431).
		const breakOnly = first.fragments.every((fragment) => !fragment.text && !fragment.object);
		carriedPx =
			forced === 'page' && firstSegment && breakOnly && placement.keepSpaceBeforePageBreak
				? placement.spacingBeforePx
				: 0;
		afterCollapsedBreak = leadingBreak && !isFinal;
		firstSegment = false;
		// Keep the paragraph mark on this page when the break ends the document or the section.
		if (forced === 'page') {
			if (!isFinal || !absorbsFinalPageBreak) cursor.newPage();
		} else if (forced === 'column') cursor.newColumn();
		else if (lineCursor < layout.lines.length) cursor.newColumn();
	}
}
