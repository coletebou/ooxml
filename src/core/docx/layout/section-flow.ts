import { createReferenceFootnotes, type ReferenceFootnotes } from './reference-footnotes';
import type { FloatingTablePin } from './flow-floating-table';
import { layoutFootnoteStory, remainingNoteBlocks } from './footnote-story';
import { cellParagraphs } from './table-cell-layout';
import { NO_TWIPS } from './units';
import { PageCursor } from './page-cursor';
import { endingParagraphSpacing, splitsCellFloatRow, type ColumnBalance } from './balance-columns';
import type { FootnotePageArea } from './footnote-flow';
import { placeParagraph } from './flow-paragraph';
import { placeTable, tableKeepStartHeight } from './flow-table';
import { placeTextFrame } from './flow-text-frame';
import { sameTextFrame } from './same-text-frame';
import { layoutParagraph, type LineBoxFn, type ParagraphLayoutResult } from './paragraph-layout';
import { cachedWrappedLayout } from './paragraph-cache';
import { stackParagraphs } from './table-layout';
import { sameList, suppressesSpacing, widowControlEnabled } from './keep-rules';
import type { TextMeasurer } from './measure';
import type {
	LayoutBlock,
	LayoutSection,
	LayoutTable,
	LayoutNote,
	LayoutParagraph,
	OversizedCantSplitRow,
	StoryMargins,
} from './input';
import type { LayoutColumnBox, LayoutFootnoteBox, LayoutLine, LayoutPageBox } from './result';
import { floatExclusion, lineBoxesFor, type Exclusion } from './wrap';
import { pageFrames, paragraphStartWraps, placeInFrames } from './floats';
import { expectDefined } from '../expect-defined';
import { tokenPosition, type TokenPosition } from './text-breaks';

/**
 * Word 16 drops an item's automatic space before, or its automatic space after, next to another
 * item of the same list, whatever spacing that item has. Spacing set in points stays.
 */
function dropsAutoAfter(previous: LayoutParagraph, next: LayoutParagraph): boolean {
	return Boolean(previous.autoSpacing?.after && sameList(previous, next));
}

/** Resumes a section part-way and observes each placed block (incremental layout). */
export interface SectionFlowResume {
	/** First block to place; earlier blocks are already on the pages handed to the flow. */
	startIndex: number;
	/** `pageInSection` of the first new page. */
	pageInSection: number;
	/** Called after each block is placed; returning true stops the flow. */
	afterBlock(index: number, cursor: PageCursor): boolean;
}

export class SectionFlow {
	readonly cursor: PageCursor;
	balanceValid = true;
	balanced = false;
	private readonly blocks: LayoutBlock[];
	private blockIndexes?: Map<string, number>;
	private readonly measurer: TextMeasurer;
	private readonly note: (message: string) => void;
	private readonly paragraphCache = new Map<string, ParagraphLayoutResult>();
	private readonly referenceFootnotes: ReferenceFootnotes;
	private readonly tableStartHeightCache = new Map<string, number>();
	private overflowingKeepChainColumn: LayoutColumnBox | undefined;

	constructor(
		private readonly section: LayoutSection,
		pages: LayoutPageBox[],
		measurer: TextMeasurer,
		note: (m: string) => void,
		sectionIndex = 0,
		private readonly exclusions?: (pageIndex: number) => readonly Exclusion[] | undefined,
		continueAt?: number,
		private readonly balance?: ColumnBalance,
		private readonly resume?: SectionFlowResume,
		storyMargins?: StoryMargins,
		private readonly oversizedCantSplitRow: OversizedCantSplitRow = 'split',
		footnoteArea?: FootnotePageArea,
		private readonly pinnedFloatingTables?: Map<string, FloatingTablePin>,
	) {
		const noteColumns =
			section.footnoteColumns ??
			(section.modernFootnoteSeparator ? (section.columns ?? { count: 1, gapPx: 0 }) : undefined);
		if (
			!noteColumns &&
			!section.legacyFootnoteColumns &&
			(section.columns?.count ?? 1) > 1 &&
			section.blocks.some((block) =>
				block.kind === 'paragraph'
					? !!block.footnotes?.length
					: block.rows.some((row) =>
							row.cells.some((cell) =>
								cellParagraphs(cell).some((paragraph) => !!paragraph.footnotes?.length),
							),
						),
			)
		)
			note(
				'Multi-column footnotes use a page-wide area; native per-column footnote balancing is not yet modeled.',
			);
		const sources = new Map<string, LayoutNote>();
		for (const block of section.blocks) {
			const paragraphs =
				block.kind === 'paragraph'
					? [block]
					: block.rows.flatMap((row) => row.cells.flatMap(cellParagraphs));
			for (const paragraph of paragraphs)
				for (const source of paragraph.footnotes ?? []) sources.set(source.id, source);
		}
		const reflowCache = new Map<string, LayoutFootnoteBox>();
		const reflow = (box: LayoutFootnoteBox, width: number): LayoutFootnoteBox => {
			const source = sources.get(box.id);
			if (!source) return box;
			const ids = new Set(box.paragraphs.map((paragraph) => paragraph.blockId));
			const key = JSON.stringify([
				box.id,
				width,
				[...ids],
				box.sourceTokenStarts,
				box.sourceTokenOffsets,
				box.sourceRowStarts,
				box.blocks?.map((block) => block.blockId),
			]);
			const cached = reflowCache.get(key);
			if (cached) return { ...cached, continued: !!box.continued };
			const paragraphs = source.paragraphs
				.filter((paragraph) => ids.has(paragraph.id))
				.map((paragraph) =>
					box.sourceTokenStarts?.[paragraph.id] || box.sourceTokenOffsets?.[paragraph.id]
						? { ...paragraph, spacingBeforeTwips: NO_TWIPS }
						: paragraph,
				);
			const blocks =
				source.blocks &&
				remainingNoteBlocks(
					source.blocks,
					box,
					new Map(paragraphs.map((paragraph) => [paragraph.id, paragraph])),
				);
			const stacked = layoutFootnoteStory(
				{ id: source.id, paragraphs, ...(blocks ? { blocks } : {}) },
				width,
				measurer,
				note,
				new Map(
					Object.entries(box.sourceTokenStarts ?? {}).map(([id, index]) => [
						id,
						tokenPosition(index, box.sourceTokenOffsets?.[id]),
					]),
				),
			);
			const result = { ...box, ...stacked };
			reflowCache.set(key, result);
			return result;
		};
		this.blocks = section.blocks.map((block, index) =>
			block.kind === 'paragraph' &&
			block.floats?.length &&
			(!section.endsDocument || index < section.blocks.length - 1) &&
			block.runs.some((run) => run.breakAfter === 'page')
				? { ...block, allowWrappingPictureContinuation: true }
				: block,
		);
		this.measurer = measurer;
		this.note = note;
		const separatorCache = new Map<string, NonNullable<LayoutPageBox['footnoteSeparator']>>();
		this.cursor = new PageCursor(
			pages,
			section.page,
			section.columns ?? { count: 1, gapPx: 0 },
			sectionIndex,
			continueAt,
			balance,
			note,
			(page, continued) => {
				const paragraphs =
					section.footnoteSeparators?.[
						continued && !section.modernFootnoteSeparator ? 'continuationSeparator' : 'separator'
					];
				if (!paragraphs) return undefined;
				const width = page.widthPx - page.marginLeftPx - page.marginRightPx;
				const key = `${width}:${continued}`;
				const cached = separatorCache.get(key);
				if (cached) return cached;
				const adapted = paragraphs.map((paragraph) => {
					const probe = section.legacyFootnoteColumns
						? layoutParagraph(
								{
									...paragraph,
									runs: paragraph.runs.map((run) =>
										run.object?.noteSeparator
											? { ...run, object: { ...run.object, widthPx: 0 } }
											: run,
									),
								},
								width,
								measurer,
								note,
							)
						: undefined;
					return {
						...paragraph,
						runs: paragraph.runs.map((run, index) =>
							run.object?.noteSeparator
								? {
										...run,
										object: {
											...run.object,
											widthPx: section.legacyFootnoteColumns
												? Math.min(
														run.object.noteSeparator === 'continuationSeparator' ? width : 192,
														Math.max(
															0,
															width -
																(probe?.lines
																	.flatMap((line) => line.fragments)
																	.find(
																		(fragment) =>
																			fragment.runIndex === index && fragment.object?.noteSeparator,
																	)?.xPx ?? 0),
														),
													)
												: run.object.noteSeparator === 'continuationSeparator'
													? width
													: Math.min(192, width),
										},
									}
								: run,
						),
					};
				});
				const stacked = stackParagraphs(adapted, width, measurer, note);
				// Before mode 15 Word keeps the continuation notice's height under the notes of every
				// page that has some, even when no note continues (R-note-pied2: an empty notice of
				// Calibri 11 raises the notes by 13.43 pt; without a notice, or in mode 15, it does not).
				const notice = section.modernFootnoteSeparator
					? undefined
					: section.footnoteSeparators?.continuationNotice;
				const trailingPx = notice?.length
					? stackParagraphs(notice, width, measurer, note).heightPx
					: 0;
				const result = {
					heightPx: stacked.heightPx,
					paragraphs: stacked.boxes,
					...(trailingPx > 0 ? { trailingPx } : {}),
				};
				separatorCache.set(key, result);
				return result;
			},
			noteColumns,
			reflow,
			section.legacyFootnoteColumns,
			resume?.pageInSection ?? 0,
			storyMargins,
			footnoteArea,
			section.modernFootnoteSeparator
				? 'oneLine'
				: section.legacyLaterFootnoteReference
					? 'canDefer'
					: undefined,
		);
		this.referenceFootnotes = createReferenceFootnotes(
			() => this.cursor.footnoteWidthPx,
			measurer,
			note,
		);
	}

	private paragraphLayout(index: number): ParagraphLayoutResult {
		const key = `${index}:${this.cursor.columnWidthPx}`;
		let cached = this.paragraphCache.get(key);
		if (!cached) {
			cached = layoutParagraph(
				this.blocks[index] as Extract<LayoutBlock, { kind: 'paragraph' }>,
				this.cursor.columnWidthPx,
				this.measurer,
				this.note,
			);
			this.paragraphCache.set(key, cached);
		}
		return cached;
	}

	private tableStartHeight(index: number, table: LayoutTable): number {
		const key = `${index}:${this.cursor.columnWidthPx}`;
		let cached = this.tableStartHeightCache.get(key);
		if (cached === undefined) {
			cached = tableKeepStartHeight(table, this.cursor.columnWidthPx, this.measurer, this.note);
			this.tableStartHeightCache.set(key, cached);
		}
		return cached;
	}

	private spacingBeforeFor(index: number): number {
		const block = this.blocks[index];
		if (block?.kind !== 'paragraph') return 0;
		if (
			index === 0 &&
			this.cursor.page.index === 0 &&
			!this.cursor.hasPrecedingBand &&
			block.autoSpacing?.before
		)
			return 0;
		const layout = this.paragraphLayout(index);
		const previous = index > 0 ? this.blocks[index - 1] : undefined;
		if (index === 0 && !this.section.addParagraphSpacing)
			return Math.max(0, layout.spacingBeforePx - (this.section.leadingSpacingAfterPx ?? 0));
		// Contextual spacing compares a paragraph after a table with the last paragraph of its
		// last cell (Word 16, R-espacement-contextuel-tableau.docx).
		if (previous?.kind === 'table' && !previous.floating)
			return suppressesSpacing(block, lastTableParagraph(previous)) ? 0 : layout.spacingBeforePx;
		if (previous?.kind !== 'paragraph' || previous.textFrame) return layout.spacingBeforePx;
		if (suppressesSpacing(block, previous)) return 0;
		const before =
			block.autoSpacing?.before && sameList(previous, block) ? 0 : layout.spacingBeforePx;
		// Unless the document sets doNotUseHTMLParagraphAutoSpacing, Word leaves the larger of the space
		// after the first paragraph and the space before the second (measured, spacing-probe.json), not
		// their sum: the first already took its own. It subtracts that space after even when contextual
		// spacing drops it from the first paragraph (#359). Tables and sections are handled by callers.
		if (this.section.addParagraphSpacing) return before;
		const after = dropsAutoAfter(previous, block)
			? 0
			: this.paragraphLayout(index - 1).spacingAfterPx;
		return Math.max(0, before - after);
	}

	/** Contextual spacing: no space after a flagged paragraph followed by one of its own style. */
	private spacingAfterSuppressed(index: number): boolean {
		const block = this.blocks[index];
		const next = this.blocks[index + 1];
		if (block?.kind !== 'paragraph' || block.textFrame) return false;
		// Before a table, inline or floating, Word 16 compares the first paragraph of its first cell.
		if (next?.kind === 'table') {
			const cell = next.rows[0]?.cells[0];
			const first = cell?.blocks ? cell.blocks[0] : cell?.paragraphs[0];
			return first?.kind === 'paragraph' && suppressesSpacing(block, first);
		}
		return (
			next?.kind === 'paragraph' &&
			!next.textFrame &&
			(suppressesSpacing(block, next) || dropsAutoAfter(block, next))
		);
	}

	/** Whether `block` can legally split across a page/column break under widow/orphan rules. */
	private canSplitParagraph(
		block: Extract<LayoutBlock, { kind: 'paragraph' }>,
		layout: ParagraphLayoutResult,
	): boolean {
		if (block.keepLines || (block.keepNext && this.section.keepNextParagraphsWhole)) return false;
		const widow = widowControlEnabled(block.widowControl);
		return layout.lines.length >= (widow ? 4 : 2);
	}

	/** Height of the first `count` lines of `layout`, including its top border inset. */
	private leadingLinesHeight(layout: ParagraphLayoutResult, count: number): number {
		let height = layout.insetTopPx;
		const limit = Math.min(count, layout.lines.length);
		for (let i = 0; i < limit; i++) height += layout.lines[i]?.heightPx ?? 0;
		return height;
	}

	/** Whether block `index` starts a page: `pageBreakBefore`, or a page break before any text. */
	private startsPage(index: number): boolean {
		const block = expectDefined(this.blocks[index], 'page start block index');
		if (block.kind === 'table') {
			const firstCell = block.rows[0]?.cells[0];
			const first = firstCell?.blocks?.[0] ?? firstCell?.paragraphs[0];
			return first?.kind === 'paragraph' && Boolean(first.pageBreakBefore);
		}
		if (block.pageBreakBefore) return true;
		const layout = this.paragraphLayout(index);
		const firstLine = layout.lines[0];
		return Boolean(
			firstLine &&
			layout.pageBreakAfterLine.has(0) &&
			firstLine.fragments.every((fragment) => !fragment.text && !fragment.object),
		);
	}

	/**
	 * Minimum height that must fit before `index` may start, walking a `keepNext` chain. `kept` receives each
	 * paragraph the walk reaches with the lines of it the chain keeps on the page.
	 */
	private requiredKeepHeight(
		startIndex: number,
		kept?: (index: number, lines: readonly LayoutLine[]) => void,
	): number {
		let total = 0;
		// Whether a note sits below the chain, the chain's own included.
		let chainNoted = false;
		for (let i = startIndex; i < this.blocks.length; i++) {
			const block = expectDefined(this.blocks[i], 'keep-chain block index');
			// A follower that starts the next page anyway ends the chain: Word leaves the paragraph
			// kept with it at the foot of its page instead of moving it to a page of its own.
			if (i > startIndex && this.startsPage(i)) break;
			// Floating tables and text frames take no room from the flow.
			if (block.kind === 'table') {
				total += block.floating ? 0 : this.tableStartHeight(i, block);
				break;
			}
			if (block.textFrame) break;
			// An empty new-page section mark never leaves its page: it takes no room in the chain
			// (R-chaine-m130-2, T2: a table kept with the mark ends 11 pt above the margin).
			if (block.beforePageSectionBreak) break;
			const layout = this.paragraphLayout(i);
			const before = this.spacingBeforeFor(i);
			chainNoted ||= Boolean(block.footnotes?.length);
			// A paragraph kept with the next one brings its space after into the chain whether or not
			// its lines are kept together (#390).
			const spacingAfterPx = this.spacingAfterSuppressed(i) ? 0 : layout.spacingAfterPx;
			// The chain's last line may end the page, so the extra of its multiple line spacing may hang below
			// the body as it does when the line is placed, unless a note sits below it, the chain's own
			// included, or the paragraph's bottom border or padding follows it: a keep-with-next heading stays
			// with its 1.15 body once the body's single height fits.
			const hangPx = (count: number): number => {
				const last = layout.lines[count - 1];
				if (
					!last ||
					chainNoted ||
					this.cursor.notesBelowBody ||
					!this.cursor.allowsLineSpacingOverhang ||
					(count === layout.lines.length && layout.insetBottomPx > 0)
				)
					return 0;
				return Math.min(last.extraBelowPx ?? 0, last.heightPx);
			};
			// A forced page or column break ends the page there, so only the lines up to it must fit, without
			// the space after, and nothing after it is kept with them. So does the end of the section or of the
			// document, or a next paragraph that starts its own page: the chain's last paragraph may end with
			// its space after below the body, as any paragraph at a page end does.
			const breakLine = layout.lines.findIndex(
				(_, line) => layout.pageBreakAfterLine.has(line) || layout.columnBreakAfterLine.has(line),
			);
			// A break that opens the chain's own first paragraph (its first line is empty) starts the page its
			// chain goes on over, so it ends nothing here.
			const forced = breakLine >= 0 && !(i === startIndex && this.startsPage(i));
			const chainEnds = forced || i + 1 >= this.blocks.length || this.startsPage(i + 1);
			if (!block.keepNext) {
				// Keep enough of the follower for widow/orphan control to leave it on this track.
				const widowLines = widowControlEnabled(block.widowControl) ? 2 : 1;
				const leadingLines = forced ? Math.min(widowLines, breakLine + 1) : widowLines;
				const split = !block.keepLines && this.canSplitParagraph(block, layout);
				const headLines = split ? leadingLines : forced ? breakLine + 1 : layout.lines.length;
				kept?.(i, layout.lines.slice(0, headLines));
				// The chain's last paragraph, keep lines or not, may end with its space after below the body, as
				// any paragraph at a page end does.
				total +=
					before +
					(split || forced
						? this.leadingLinesHeight(layout, headLines) - hangPx(headLines)
						: // In mode 15 a whole follower above the notes brings its space after
							// (R-apres-sur-notes); earlier modes let it run into the separator (#1095).
							layout.contentHeightPx +
							(this.section.spacingAfterAboveNotes && this.cursor.notesBelowBody
								? spacingAfterPx
								: 0) -
							hangPx(layout.lines.length));
				break;
			}
			// Without keepLines, a splittable multi-line keepNext paragraph breaks the unbroken
			// keep-together requirement once its minimum leading lines fit (#579).
			if (this.canSplitParagraph(block, layout)) {
				const widowLines = widowControlEnabled(block.widowControl) ? 2 : 1;
				const minHeadLines = forced ? Math.min(widowLines, breakLine + 1) : widowLines;
				kept?.(i, layout.lines.slice(0, minHeadLines));
				total += before + this.leadingLinesHeight(layout, minHeadLines) - hangPx(minHeadLines);
				break;
			}
			if (forced) {
				kept?.(i, layout.lines.slice(0, breakLine + 1));
				total += before + this.leadingLinesHeight(layout, breakLine + 1) - hangPx(breakLine + 1);
				break;
			}
			kept?.(i, layout.lines);
			if (chainEnds) {
				total += before + layout.contentHeightPx - hangPx(layout.lines.length);
				break;
			}
			total += before + layout.contentHeightPx + spacingAfterPx;
		}
		return total;
	}

	/** Where this pass placed each paragraph's frame top (first fragment), for its pictures. */
	private readonly anchorOrigins = new Map<string, { pageIndex: number; originPx: number }>();
	private readonly anchoredWraps = new Map<number, Exclusion[]>();

	/**
	 * The previous pass's wraps for this page, with the pictures that sit at or below the top of
	 * their anchor paragraph moved to where this pass placed that anchor: such a picture cannot reach
	 * text laid out before its anchor, and follows its anchor from page to page (2139: a ruled answer
	 * box under item 1.7 pushed the item's second line 57 pt down; 2465: chart anchors flipping
	 * between pages from one pass to the next).
	 */
	private reanchoredExclusions(index: number): readonly Exclusion[] | undefined {
		const page = this.cursor.page;
		const exclusions = this.exclusions?.(page.index);
		// Across columns a later anchor can sit higher on the page than this text.
		if (!this.exclusions || (this.section.columns?.count ?? 1) > 1) return exclusions;
		let anchored = this.anchoredWraps.get(page.index);
		if (!anchored) {
			const seen = new Set<Exclusion>();
			anchored = [];
			for (let at = Math.max(0, page.index - 2); at <= page.index + 2; at++)
				for (const item of this.exclusions(at) ?? [])
					if (item.anchorBlockId !== undefined && !seen.has(item)) {
						seen.add(item);
						anchored.push(item);
					}
			this.anchoredWraps.set(page.index, anchored);
		}
		const own = exclusions?.filter((item) => item.anchorBlockId === undefined) ?? [];
		if (!anchored.length) return exclusions;
		this.blockIndexes ??= new Map(this.blocks.map((block, at) => [block.id, at]));
		const onThisPage = new Set(exclusions ?? []);
		for (const item of anchored) {
			const anchor = this.blockIndexes.get(item.anchorBlockId!);
			if (anchor !== undefined && anchor > index) continue;
			const placed =
				anchor === index
					? { pageIndex: page.index, originPx: page.marginTopPx + this.cursor.y }
					: this.anchorOrigins.get(item.anchorBlockId!);
			if (anchor === undefined || !placed || item.anchorOriginPx === undefined) {
				if (onThisPage.has(item)) own.push(item);
				continue;
			}
			if (placed.pageIndex !== page.index) continue;
			const shift = placed.originPx - item.anchorOriginPx;
			own.push(
				Math.abs(shift) < 1e-6
					? item
					: {
							...item,
							yPx: item.yPx + shift,
							...(item.contour && {
								contour: {
									...item.contour,
									vertices: item.contour.vertices.map(({ x, y }) => ({ x, y: y + shift })),
								},
							}),
						},
			);
		}
		return own.length ? own : undefined;
	}

	/** Records where the paragraph just placed starts, for the pictures anchored to it. */
	private recordAnchor(block: LayoutBlock, firstPageIndex: number): void {
		if (block.kind !== 'paragraph' || !block.floats?.length) return;
		for (let at = firstPageIndex; at < this.cursor.pages.length; at++) {
			const sheet = this.cursor.pages[at]!;
			for (const column of sheet.columns)
				for (const box of column.blocks)
					if (box.blockId === block.id && box.kind === 'paragraph') {
						this.anchorOrigins.set(block.id, {
							pageIndex: sheet.index,
							originPx: sheet.marginTopPx + box.yPx - (box.spaceBeforePx ?? 0),
						});
						return;
					}
		}
	}

	/**
	 * Whether the paragraph at `index` is the empty mark of a continuous break that ends, right after
	 * a table, a section set in several columns. Word lays that mark under floating tables instead
	 * of wrapping it around them (R-sect-flottant-2, Word 16: in two columns the shaded mark stays at
	 * the top of its column beneath a table centred, left or right, wide or narrow, at any vertical
	 * offset; in one column, or with text in the mark, the line goes below the table): 10 starts its
	 * second section at the bottom of the table, not one line lower.
	 */
	private isColumnSectionMark(index: number): boolean {
		const block = this.blocks[index];
		return (
			(this.section.columns?.count ?? 1) > 1 &&
			block?.kind === 'paragraph' &&
			Boolean(block.afterTableSectionBreak)
		);
	}

	/**
	 * Lay the remaining paragraph around the wrapped objects on the current page.
	 */
	private layoutAtCursor(
		index: number,
		spacingBeforePx: number,
		start: TokenPosition = 0,
		suppressHyphenOnLines?: ReadonlySet<number>,
	): ParagraphLayoutResult {
		const page = this.cursor.page;
		const block = this.blocks[index] as Extract<LayoutBlock, { kind: 'paragraph' }>;
		let exclusions = this.reanchoredExclusions(index);
		if (exclusions && this.isColumnSectionMark(index))
			exclusions = exclusions.filter((item) => !item.fromTable);
		const width = this.cursor.columnWidthPx;
		const plain =
			start || suppressHyphenOnLines
				? layoutParagraph(
						block,
						width,
						this.measurer,
						this.note,
						undefined,
						start,
						suppressHyphenOnLines,
					)
				: this.paragraphLayout(index);
		const topPx = page.marginTopPx + this.cursor.y + spacingBeforePx;
		const ownWraps = start
			? undefined
			: paragraphStartWraps(
					block,
					this.section.columns,
					this.section.story ? undefined : this.section.page,
				);
		if (ownWraps) {
			// Compute from this pass's cursor, not from the preceding pass's anchored positions (#646).
			// For wrapping, start at the spaced text top so the space before falls below the float (#642).
			const frames = pageFrames(page, this.cursor.column, { topPx, heightPx: 0 });
			const own = ownWraps.map((float) =>
				floatExclusion({ ...float, ...placeInFrames(float, frames) }, block.id),
			);
			exclusions = exclusions ? [...exclusions, ...own] : own;
		}
		if (!exclusions) return plain;
		if (exclusions.some((item) => item.bottomClamped)) {
			const order = (this.blockIndexes ??= new Map(this.blocks.map((item, i) => [item.id, i])));
			// An upward-shifted drawing from a later anchor must not push preceding text
			// onto the next page based on the old page assignment.
			exclusions = exclusions.filter(
				(item) =>
					!item.bottomClamped ||
					item.anchorParagraphId === undefined ||
					(order.get(item.anchorParagraphId) ?? -1) <= index,
			);
		}
		const emptyMark =
			!start && block.runs.every((run) => !run.text && !run.object && !run.breakAfter);
		const markHeightPx = emptyMark ? plain.lines[0]?.heightPx : undefined;
		if (markHeightPx && exclusions.some((item) => item.textBox)) {
			const order = (this.blockIndexes ??= new Map(this.blocks.map((item, i) => [item.id, i])));
			// Empty paragraph marks flow around text boxes already anchored in the story,
			// not boxes belonging to later paragraphs at their previous-pass positions.
			exclusions = exclusions.flatMap((item) => {
				if (!item.textBox) return [item];
				const from = item.anchorParagraphId;
				if (from !== undefined && (order.get(from) ?? -1) > index) return [];
				const padding = item.textBoxWrapPadding;
				return padding
					? [
							{
								...item,
								yPx: item.yPx - padding.top,
								heightPx: item.heightPx + padding.top + padding.bottom,
							},
						]
					: [item];
			});
		}
		const bottomPx = topPx + plain.contentHeightPx;
		// Before mode 15, the last line (including an empty mark) must clear floating tables
		// and top-and-bottom drawings with its spacing after.
		const afterPx = this.spacingAfterSuppressed(index) ? 0 : plain.spacingAfterPx;
		const order = (this.blockIndexes ??= new Map(this.blocks.map((item, i) => [item.id, i])));
		const preceding = this.blocks[index - 1];
		const afterFloatingTable = preceding?.kind === 'table' && !!preceding.floating?.spaceAfterAbove;
		// A table later in the story sits at its previous-pass place. Word 16 was measured clearing
		// one with the spacing after from a line right after another legacy floating table (the
		// adjacent-float-spacing fixtures); other paragraphs before it are laid out before it is
		// placed, or a Persian report of the Word corpus gains a page Word does not have.
		const laterTable = (item: Exclusion) =>
			item.tableId !== undefined && (order.get(item.tableId) ?? -1) > index;
		const clearsWithSpacing = (item: Exclusion) =>
			(item.spaceAfterAbove && (afterFloatingTable || !laterTable(item))) ||
			(!!this.section.spacingAfterAboveTopAndBottom &&
				item.topAndBottom &&
				!item.fromTable &&
				!item.fromTextFrame);
		if (
			!exclusions.some(
				(item) =>
					item.yPx < bottomPx + (clearsWithSpacing(item) ? afterPx : 0) &&
					item.yPx + item.heightPx > topPx,
			)
		)
			return plain;
		const columnLeftPx = page.marginLeftPx + this.cursor.column.xPx;
		const track = {
			topPx: page.marginTopPx,
			bottomPx: page.heightPx - page.marginBottomPx,
			...(markHeightPx && { emptyMarkHeightPx: markHeightPx }),
		};
		const around = exclusions;
		const paragraphSpacing = { id: block.id, beforePx: start ? 0 : spacingBeforePx };
		const boxes = lineBoxesFor(around, topPx, columnLeftPx, width, track, paragraphSpacing);
		const tables = around.filter(clearsWithSpacing);
		const tableBoxes = lineBoxesFor(tables, topPx, columnLeftPx, width, track, paragraphSpacing);
		// The last line, with the spacing after, moves below the floating tables (and legacy
		// top-and-bottom drawings) it would reach.
		const lastLineClears =
			(lastLineY: number, heightPx: number, useSide: boolean, clearedGap?: number): LineBoxFn =>
			(yPx, guessPx, firstLine, stepPx, markOnly) => {
				const box = boxes(yPx, guessPx, firstLine, stepPx, markOnly);
				if (Math.abs(yPx - lastLineY) > 1e-6) return box;
				if (clearedGap !== undefined)
					return { ...box, gapBeforePx: clearedGap, clearsLegacyFloatingTable: true };
				if (box.gapBeforePx) return box;
				const tableBox = tableBoxes(yPx, heightPx, firstLine);
				if (tableBox.gapBeforePx > 0)
					return {
						...box,
						gapBeforePx: tableBox.gapBeforePx,
						...(tableBox.clearsLegacyFloatingTable ? { clearsLegacyFloatingTable: true } : {}),
					};
				return useSide && !box.leftInsetPx && !box.rightInsetPx && !box.hole
					? { ...box, leftInsetPx: tableBox.leftInsetPx, rightInsetPx: tableBox.rightInsetPx }
					: box;
			};
		const wrapped = (lastLine?: {
			yPx: number;
			heightPx: number;
			useSide: boolean;
			clearedGap?: number;
		}) =>
			cachedWrappedLayout(
				this.measurer,
				block,
				() =>
					JSON.stringify([
						width,
						start,
						suppressHyphenOnLines ? [...suppressHyphenOnLines] : 0,
						topPx,
						spacingBeforePx,
						columnLeftPx,
						track,
						// Lines start at `topPx`: objects ending above it do not change them.
						around.filter((item) => item.yPx + item.heightPx > topPx),
						lastLine ?? null,
					]),
				this.note,
				(note) =>
					layoutParagraph(
						block,
						width,
						this.measurer,
						note,
						lastLine
							? lastLineClears(
									lastLine.yPx,
									lastLine.heightPx,
									lastLine.useSide,
									lastLine.clearedGap,
								)
							: boxes,
						start,
						suppressHyphenOnLines,
					),
			);
		const result = wrapped();
		const last = result.lines.at(-1);
		if (!tables.length || !(afterPx > 0) || !last) return result;
		if (last.gapBeforePx) {
			if (!last.clearsLegacyFloatingTable) return result;
			// A line between two legacy text-anchored tables keeps its spacing after below
			// its first wrap. Check the next table at that displaced position.
			const previous = this.blocks[index - 1];
			const following = this.blocks[index + 1];
			if (
				result.lines.length !== 1 ||
				previous?.kind !== 'table' ||
				previous.floating?.relativeFromV !== 'paragraph' ||
				!previous.floating.spaceAfterAbove ||
				previous.floating.offsetYPx <= 0 ||
				following?.kind !== 'table' ||
				following.floating?.relativeFromV !== 'paragraph' ||
				!following.floating.spaceAfterAbove ||
				following.floating.offsetYPx >= 0 ||
				!tables.some((item) => item.tableId === previous.id) ||
				!tables.some((item) => item.tableId === following.id)
			)
				return result;
			const heightPx = last.heightPx + afterPx;
			const extraGap = tableBoxes(last.gapBeforePx, heightPx, true).gapBeforePx;
			return extraGap > 0
				? wrapped({ yPx: 0, heightPx, useSide: false, clearedGap: last.gapBeforePx + extraGap })
				: result;
		}
		const lastLine = {
			yPx: result.lines
				.slice(0, -1)
				.reduce((sum, line) => sum + (line.gapBeforePx ?? 0) + line.heightPx, 0),
			heightPx: last.heightPx + afterPx,
		};
		const extended = tableBoxes(lastLine.yPx, lastLine.heightPx);
		if (extended.gapBeforePx > 0) return wrapped({ ...lastLine, useSide: false });
		// Word centers a single line in the side lane when its text fits above the table but
		// its spacing after reaches the table. Leave lines that already wrap to their actual lane.
		const alignment = last.horizontalAlignment;
		const inset = extended.leftInsetPx + extended.rightInsetPx;
		if (result.lines.length !== 1 || alignment?.kind !== 'center' || inset <= 0) return result;
		const actual = boxes(lastLine.yPx, last.heightPx, true);
		if (actual.leftInsetPx || actual.rightInsetPx || actual.hole) return result;
		const laneWidth = alignment.rightPx - alignment.leftPx - inset;
		return alignment.textWidthPx <= laneWidth ? wrapped({ ...lastLine, useSide: true }) : result;
	}

	run(): void {
		let keepChainStart: { column: PageCursor['column']; y: number } | undefined;
		for (let index = this.resume?.startIndex ?? 0; index < this.blocks.length; index++) {
			const block = expectDefined(this.blocks[index], 'flow block index');
			if (block.kind === 'table') {
				// Word's legacy mode releases row links when the preceding keep chain is oversized.
				const releaseRowLinks =
					!block.floating &&
					this.section.keepNextParagraphsWhole === true &&
					this.overflowingKeepChainColumn === this.cursor.column;
				const continuesOversizedChain = placeTable(
					this.cursor,
					block,
					this.measurer,
					this.note,
					block.rows.some((row) =>
						row.cells.some((cell) =>
							cellParagraphs(cell).some((paragraph) => paragraph.footnotes?.length),
						),
					)
						? this.referenceFootnotes
						: undefined,
					this.oversizedCantSplitRow,
					{
						followingHeight: () => this.requiredKeepHeight(index + 1),
						...(block.floating
							? previousInFlowTable(this.blocks, index)
							: nextFloatingTable(this.blocks, index)),
						precedingHeightPx:
							keepChainStart?.column === this.cursor.column ? this.cursor.y - keepChainStart.y : 0,
						releaseRowLinks,
					},
					this.pinnedFloatingTables,
					this.exclusions,
				);
				keepChainStart = undefined;
				const next = this.blocks[index + 1];
				this.overflowingKeepChainColumn =
					continuesOversizedChain && next?.kind === 'paragraph' && next.keepNext
						? this.cursor.column
						: undefined;
				if (
					this.balance?.pageIndex === this.cursor.page.index &&
					(!this.cursor.columnContentFits || splitsCellFloatRow(block, this.cursor.page))
				)
					this.balanceValid = false;
				if (this.resume?.afterBlock(index, this.cursor)) return;
				continue;
			}
			if (block.afterTableSectionBreak) this.cursor.endBalance();
			if (block.textFrame) {
				keepChainStart = undefined;
				const group = [block];
				while (index + 1 < this.blocks.length) {
					const next = this.blocks[index + 1];
					if (next?.kind !== 'paragraph' || !sameTextFrame(block.textFrame, next.textFrame)) break;
					group.push(next);
					index++;
				}
				placeTextFrame(this.cursor, group, block.textFrame, this.measurer, this.note);
				if (this.resume?.afterBlock(index, this.cursor)) return;
				continue;
			}
			const spacingBeforePx = this.spacingBeforeFor(index);
			const layout = this.layoutAtCursor(
				index,
				this.cursor.atContinuationTop ? 0 : spacingBeforePx,
			);
			// An empty new-page section marker cannot spill onto a page of its own.
			if (
				block.beforePageSectionBreak &&
				layout.contentHeightPx + spacingBeforePx > this.cursor.remainingHeightPx() &&
				!this.cursor.atColumnTop
			)
				continue;
			const footnotes = (lines: readonly LayoutLine[], includeUnanchored: boolean) =>
				this.referenceFootnotes(block, lines, includeUnanchored);
			if (!block.keepNext) {
				this.overflowingKeepChainColumn = undefined;
				keepChainStart = undefined;
			}
			const firstLine = layout.lines[0];
			const leadingPageBreak = Boolean(
				firstLine &&
				layout.pageBreakAfterLine.has(0) &&
				firstLine.fragments.every((fragment) => !fragment.text && !fragment.object),
			);
			const inOverflowingKeepChain = Boolean(
				block.keepNext && this.overflowingKeepChainColumn === this.cursor.column,
			);
			const splittableKeepNext = Boolean(
				block.keepNext && !leadingPageBreak && this.canSplitParagraph(block, layout),
			);
			// The plain keep-chain measurement excludes the leading gap introduced by a
			// float in this column. Count that gap before deciding whether to move the chain.
			const leadingWrapGapPx = Math.max(
				0,
				(firstLine?.yPx ?? layout.insetTopPx) - layout.insetTopPx,
			);
			// The footnotes of the lines a keep-with-next chain keeps on the page must fit with it, or Word moves
			// the chain's head on with the paragraph that carries them.
			const chainFootnotes: LayoutFootnoteBox[] = [];
			const collectChainNotes = (at: number, lines: readonly LayoutLine[]) => {
				const kept = this.blocks[at];
				if (at > index && kept?.kind === 'paragraph' && kept.footnotes?.length)
					chainFootnotes.push(...this.referenceFootnotes(kept, lines, true));
			};
			const keepNextChainPx =
				block.keepNext && !inOverflowingKeepChain && !splittableKeepNext
					? this.requiredKeepHeight(index, collectChainNotes) + leadingWrapGapPx
					: 0;
			const keepNextAfterPx =
				splittableKeepNext && !inOverflowingKeepChain
					? (this.spacingAfterSuppressed(index) ? 0 : layout.spacingAfterPx) +
						this.requiredKeepHeight(index + 1, collectChainNotes)
					: 0;
			const requiredTogetherPx =
				keepNextChainPx > 0
					? leadingPageBreak
						? 0
						: keepNextChainPx
					: block.keepLines && !leadingPageBreak
						? // Its lines must fit together; its space after may end below the body.
							spacingBeforePx + layout.contentHeightPx
						: 0;
			const moveOversizedKeepChain = keepNextChainPx > 0 && !leadingPageBreak;
			const wrapsAtAnchor = Boolean(
				paragraphStartWraps(
					block,
					this.section.columns,
					this.section.story ? undefined : this.section.page,
				),
			);
			// Every column of a balancing trial has the same capacity, so a group taller than it fits
			// none of them: the trial fails and the band grows until one column holds the group whole
			// (Word 16, K1: [2][6 kept together] splits 2 / 6).
			if (
				requiredTogetherPx > this.cursor.columnHeightPx &&
				requiredTogetherPx <= this.cursor.physicalColumnHeightPx
			)
				this.balanceValid = false;
			const pageBefore = this.cursor.page.index;
			const columnBefore = this.cursor.column;
			const yBefore = this.cursor.y;
			placeParagraph(
				this.cursor,
				{
					paragraph: block,
					layout,
					footnotes,
					spacingBeforePx,
					...(this.section.keepSpaceBeforePageBreak ? { keepSpaceBeforePageBreak: true } : {}),
					...(this.section.endsDocument && index === this.blocks.length - 1
						? { endsDocument: true as const }
						: {}),
					...(this.section.keepWrappingFloatsAboveBottomMargin
						? { keepWrappingFloatsAboveBottomMargin: true }
						: {}),
					...(this.section.spacingAfterAboveNotes ? { spacingAfterAboveNotes: true } : {}),
					...(this.section.spacingAfterBesideWrapAtBottom
						? { spacingAfterBesideWrapAtBottom: true }
						: {}),
					...(this.spacingAfterSuppressed(index) ? { spacingAfterPx: 0 } : {}),
					...(this.section.modernFootnoteSeparator || this.section.legacyFootnoteColumns
						? { trimLeadingColumnBreak: true }
						: {}),
					// Mode 14 also moves a later reference line whose note cannot follow an earlier one.
					...(this.section.modernFootnoteSeparator || this.section.legacyLaterFootnoteReference
						? { keepWholeFootnotes: true }
						: {}),
					...(this.section.suppressTrackBottomHyphenation
						? { suppressTrackBottomHyphenation: this.section.suppressTrackBottomHyphenation }
						: {}),
					requiredTogetherPx,
					...(chainFootnotes.length ? { chainFootnotes } : {}),
					...(moveOversizedKeepChain ? { moveOversizedKeepChain: true } : {}),
					...(keepNextAfterPx > 0 ? { keepNextAfterPx } : {}),
					reflow: (token, before, suppress) => this.layoutAtCursor(index, before, token, suppress),
					...(wrapsAtAnchor || this.exclusions
						? {
								hasExclusions: (pageIndex) =>
									wrapsAtAnchor || Boolean(this.exclusions?.(pageIndex)?.length),
							}
						: {}),
				},
				this.note,
			);
			this.recordAnchor(block, pageBefore);
			if (block.keepNext) {
				if (keepChainStart?.column !== this.cursor.column)
					keepChainStart = {
						column: this.cursor.column,
						y: this.cursor.column === columnBefore ? yBefore : 0,
					};
				if (keepNextChainPx > this.cursor.columnHeightPx + 1e-6) {
					this.overflowingKeepChainColumn = this.cursor.column;
				} else if (inOverflowingKeepChain && this.cursor.column !== columnBefore) {
					this.overflowingKeepChainColumn =
						this.requiredKeepHeight(index) > this.cursor.columnHeightPx + 1e-6
							? this.cursor.column
							: undefined;
				}
			}
			if (this.balance?.pageIndex === this.cursor.page.index) {
				// A balanced column can end with paragraph spacing outside its trial capacity.
				const trailing = this.balance.paragraphSpacing
					? endingParagraphSpacing(this.cursor.column.blocks.at(-1))
					: 0;
				if (this.cursor.usedColumnHeightPx - trailing > this.cursor.columnHeightPx + 1e-6)
					this.balanceValid = false;
			}
			if (this.resume?.afterBlock(index, this.cursor)) return;
		}
		this.cursor.finishFootnotes();
	}
}

/** The last paragraph of a table's last cell, if that cell ends with one. */
function lastTableParagraph(
	table: Extract<LayoutBlock, { kind: 'table' }>,
): LayoutParagraph | undefined {
	const cell = table.rows.at(-1)?.cells.at(-1);
	const block = (cell?.blocks ?? cell?.paragraphs ?? []).at(-1);
	return block?.kind === 'paragraph' ? block : undefined;
}

/** The first floating table after `index`, unless an in-flow table comes first. */
function nextFloatingTable(
	blocks: readonly LayoutBlock[],
	index: number,
): { nextFloatingTableId?: string } {
	for (let at = index + 1; at < blocks.length; at++) {
		const block = blocks[at]!;
		if (block.kind !== 'table') continue;
		return block.floating ? { nextFloatingTableId: block.id } : {};
	}
	return {};
}

/** The last in-flow table before `index`, past paragraphs and floating tables. */
function previousInFlowTable(
	blocks: readonly LayoutBlock[],
	index: number,
): { previousTableId?: string } {
	for (let at = index - 1; at >= 0; at--) {
		const block = blocks[at]!;
		if (block.kind === 'table' && !block.floating) return { previousTableId: block.id };
	}
	return {};
}
