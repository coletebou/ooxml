import { SectionFlow } from './section-flow';
import type { FloatingTablePin } from './flow-floating-table';
import { FOOTNOTE_SEPARATOR_PX } from './page-cursor';
import { balanceColumns, balanceStepPx, balanceTrial, canBalanceBlock } from './balance-columns';
import type { TextMeasurer } from './measure';
import { withParagraphCache } from './paragraph-cache';
import type {
	LayoutDocumentInput,
	LayoutParagraph,
	LayoutSection,
	StoryExclusions,
	StoryMargins,
} from './input';
import type { LayoutPageBox, LayoutResult } from './result';
import { footnoteTrailingPx, inFlow } from './result';
import { floatingTableExclusion, type Exclusion } from './wrap';

/**
 * Word starts an even-page (odd-page) section on the next even (odd) page, leaving a blank page
 * when needed. The blank increments the preceding section's page count but uses the next sheet size.
 * `blankBefore` decides from page numbers when the document supplies them.
 */
function insertParityBlank(
	pages: LayoutPageBox[],
	section: LayoutSection,
	original: LayoutSection | undefined,
	storyMargins?: StoryMargins,
	blankBefore?: boolean,
): void {
	const previous = pages.at(-1);
	if (!previous) return;
	if (blankBefore === undefined) {
		if (section.break !== 'evenPage' && section.break !== 'oddPage') return;
		const wanted = section.break === 'evenPage' ? 0 : 1;
		if ((pages.length + 1) % 2 === wanted) return;
	} else if (!blankBefore) return;
	const marginLeftPx = previous.marginLeftPx;
	const marginRightPx = previous.marginRightPx;
	const { widthPx, heightPx } = section.page;
	pages.push({
		index: pages.length,
		sectionIndex: previous.sectionIndex,
		pageInSection: previous.pageInSection + 1,
		blank: true,
		widthPx,
		heightPx,
		marginTopPx: original?.page.marginTopPx ?? previous.marginTopPx,
		marginRightPx,
		marginBottomPx: original?.page.marginBottomPx ?? previous.marginBottomPx,
		marginLeftPx,
		columns: [{ xPx: 0, widthPx: Math.max(1, widthPx - marginLeftPx - marginRightPx), blocks: [] }],
	});
	if (storyMargins) Object.assign(pages.at(-1)!, storyMargins(pages));
}

/** Extends left/right borders and shading of grouped paragraphs across spacing between them (#583). */
function joinGroupedParagraphBorders(pages: LayoutPageBox[], section: LayoutSection): void {
	const joins = new Set(
		section.blocks.flatMap((block) =>
			block.kind === 'paragraph' && block.borderJoinNext ? [block.id] : [],
		),
	);
	if (!joins.size) return;
	for (const page of pages) {
		for (const column of page.columns) {
			const boxes = column.blocks;
			for (let index = 0; index < boxes.length; index++) {
				const box = boxes[index]!;
				if (box.kind !== 'paragraph' || !box.frame || !joins.has(box.blockId)) continue;
				const next = boxes[index + 1];
				if (
					next?.kind === 'paragraph' &&
					next.frame &&
					box.frame.leftPx === next.frame.leftPx &&
					box.frame.widthPx === next.frame.widthPx
				) {
					const nextTop = next.yPx + (next.frame.topPx ?? 0);
					const boxTop = box.yPx + (box.frame.topPx ?? 0);
					box.frame = {
						...box.frame,
						heightPx: Math.max(box.heightPx - (box.frame.topPx ?? 0), nextTop - boxTop),
					};
				}
			}
		}
	}
}

/**
 * The bottom, from the top of the text area, of the pictures anchored in this page's paragraphs
 * at a set offset from the page or its top margin. Word counts them in the content it centres
 * (`w:vAlign="center"`): a probe with a background picture behind the title page centres the
 * text in the space left below the picture, and not at all when the picture reaches the bottom
 * margin (3316). Only the page holding a paragraph's first fragment counts its pictures. Bottom
 * alignment has no probe and keeps ignoring them.
 */
function pageFloatBottom(
	page: LayoutPageBox,
	paragraphs: ReadonlyMap<string, LayoutParagraph>,
	firstPages: ReadonlyMap<string, number>,
) {
	let bottom = 0;
	for (const column of page.columns)
		for (const block of column.blocks) {
			if (block.kind !== 'paragraph' || firstPages.get(block.blockId) !== page.index) continue;
			for (const float of paragraphs.get(block.blockId)?.floats ?? []) {
				if (float.alignV || float.offsetYPercent !== undefined) continue;
				const from = float.relativeFromV;
				const start =
					from === 'page' || from === 'topMargin'
						? 0
						: from === 'margin'
							? page.marginTopPx
							: undefined;
				if (start === undefined) continue;
				bottom = Math.max(
					bottom,
					start + (float.offsetYPx ?? 0) + float.heightPx - page.marginTopPx,
				);
			}
		}
	return bottom;
}

/** Shifts each page's content down for centered or bottom-aligned sections (`w:vAlign`). */
function alignVertically(
	pages: LayoutPageBox[],
	section: LayoutSection,
	note: (m: string) => void,
) {
	const align = section.verticalAlign;
	if (!align || align === 'top') return;
	if (align === 'both') {
		note('Vertically justified sections are laid out top-aligned.');
		return;
	}
	const paragraphs = new Map<string, LayoutParagraph>();
	if (align === 'center')
		for (const block of section.blocks)
			if (block.kind === 'paragraph' && block.floats?.length) paragraphs.set(block.id, block);
	// The page each paragraph with pictures starts on: a continued fragment does not carry them.
	const firstPages = new Map<string, number>();
	if (paragraphs.size)
		for (const page of pages)
			for (const column of page.columns)
				for (const block of column.blocks)
					if (paragraphs.has(block.blockId) && !firstPages.has(block.blockId))
						firstPages.set(block.blockId, page.index);
	for (const page of pages) {
		const footnoteHeight = page.footnoteColumnAreas?.length
			? Math.max(
					...page.footnoteColumnAreas.map(
						(area) => area.heightPx + (area.separator?.heightPx ?? FOOTNOTE_SEPARATOR_PX),
					),
				) + footnoteTrailingPx(page)
			: page.footnotes?.length
				? (page.footnoteSeparator?.heightPx ?? FOOTNOTE_SEPARATOR_PX) +
					footnoteTrailingPx(page) +
					(page.footnoteHeightPx ??
						page.footnotes.reduce((sum, footnote) => sum + footnote.heightPx, 0))
				: 0;
		const available = page.heightPx - page.marginTopPx - page.marginBottomPx - footnoteHeight;
		const used = Math.max(
			0,
			...page.columns.flatMap((column) =>
				column.blocks.filter(inFlow).map((block) => block.yPx + block.heightPx),
			),
			paragraphs.size ? pageFloatBottom(page, paragraphs, firstPages) : 0,
		);
		const shift = (available - used) / (align === 'center' ? 2 : 1);
		if (shift <= 0) continue;
		for (const column of page.columns) for (const block of column.blocks) block.yPx += shift;
	}
}

/**
 * Word wraps the text that follows a floating table around the place the table takes in that same
 * layout, so a table pushed down by an earlier one carries the text after it along. The exclusions
 * of the previous pass still hold the last place of each table; once a table is placed again, the
 * text after it wraps around its new place and no longer around the old one.
 */
export class PlacedFloatingTables {
	private readonly pages = new WeakMap<LayoutPageBox, { blocks: number; tables: Exclusion[] }>();

	private tablesOn(page: LayoutPageBox): Exclusion[] {
		const blocks = page.columns.reduce((sum, column) => sum + column.blocks.length, 0);
		const known = this.pages.get(page);
		if (known?.blocks === blocks) return known.tables;
		const tables: Exclusion[] = [];
		for (const column of page.columns)
			for (const block of column.blocks) {
				const table = floatingTableExclusion(page, column, block);
				if (table) tables.push(table);
			}
		this.pages.set(page, { blocks, tables });
		return tables;
	}

	exclusions(
		previous: readonly Exclusion[] | undefined,
		pagination: readonly LayoutPageBox[],
		index: number,
	): readonly Exclusion[] | undefined {
		const page = pagination[index];
		const placed = page ? this.tablesOn(page) : [];
		if (!previous?.some((item) => item.tableId !== undefined))
			return placed.length ? [...(previous ?? []), ...placed] : previous;
		const ids = new Set<string>();
		for (const laidOut of pagination)
			for (const table of this.tablesOn(laidOut)) if (table.tableId) ids.add(table.tableId);
		const kept = previous.filter((item) => item.tableId === undefined || !ids.has(item.tableId));
		const combined = [...kept, ...placed];
		return combined.length ? combined : undefined;
	}
}

/** Prefix pages from a prior pass that precede the earliest changed exclusion. */
export interface SectionPrefixReuse {
	/** Pages produced by the prior pass. */
	pages: readonly LayoutPageBox[];
	/** Exclusive end page index of each section in `pages`. */
	sectionEndPages: readonly number[];
	/** Approximations emitted by each section in the prior pass. */
	sectionNotes: readonly (readonly string[])[];
	/** Earliest page index whose exclusions changed; sections ending at or before this can be reused. */
	beforePage: number;
}

/** Paginates an already-adapted engine input. See `layout.ts` for the DocumentModel-facing entry point. */
export function layoutSections(
	input: LayoutDocumentInput,
	measurer: TextMeasurer,
	exclusions?: ReadonlyMap<number, Exclusion[]>,
	storyExclusions?: StoryExclusions,
	prefixReuse?: SectionPrefixReuse,
	outSectionEndPages?: number[],
	outSectionNotes?: string[][],
	pinnedFloatingTables?: Map<string, FloatingTablePin>,
): LayoutResult {
	const approximations = new Set<string>();
	const pages: LayoutPageBox[] = [];
	const floatingTables = input.sections.some((section) =>
		section.blocks.some((block) => block.kind === 'table' && block.floating),
	);
	const placedTables = new PlacedFloatingTables();
	const exclusionsFor = (pagination: LayoutPageBox[]) =>
		exclusions || storyExclusions || floatingTables
			? (index: number) => {
					const previous = exclusions?.get(index);
					const body = floatingTables
						? placedTables.exclusions(previous, pagination, index)
						: previous;
					const page = pagination[index];
					const story = page && storyExclusions?.(pagination, page);
					return story?.length ? (body?.length ? [...body, ...story] : story) : body;
				}
			: undefined;
	let previousFlow: SectionFlow | undefined;
	// Balancing lays a section out up to 17 times at one column width: measure each paragraph once.
	let balanceMeasurer: TextMeasurer | undefined;
	let canReusePrefix = Boolean(prefixReuse && prefixReuse.beforePage > 0);
	input.sections.forEach((section, index) => {
		const sectionNoteList: string[] = [];
		const note = (message: string) => {
			approximations.add(message);
			if (outSectionNotes && !sectionNoteList.includes(message)) sectionNoteList.push(message);
		};
		const next = input.sections[index + 1];
		if (canReusePrefix && prefixReuse) {
			const endPage = prefixReuse.sectionEndPages[index];
			if (
				endPage !== undefined &&
				endPage <= prefixReuse.beforePage &&
				next?.break !== 'continuous'
			) {
				for (let p = pages.length; p < endPage; p++) {
					const reused = prefixReuse.pages[p]!;
					// Strip prior floats array copy so positionFloats can recompute cleanly on the pass.
					if (reused.floats) {
						const { floats: _floats, ...withoutFloats } = reused;
						pages.push(withoutFloats);
					} else {
						pages.push(reused);
					}
				}
				for (const message of prefixReuse.sectionNotes[index] ?? []) note(message);
				if (outSectionEndPages) outSectionEndPages[index] = pages.length;
				if (outSectionNotes) outSectionNotes[index] = sectionNoteList;
				previousFlow = undefined;
				return;
			}
			canReusePrefix = false;
		}
		const previous = input.sections[index - 1];
		insertParityBlank(
			pages,
			section,
			previous,
			input.storyMargins,
			input.blankPageBefore?.(pages, index),
		);
		const first = pages.length;
		const page = pages.at(-1);
		let continueAt: number | undefined;
		const footnoteArea =
			section.break === 'continuous' &&
			page?.footnotes?.length &&
			previous?.modernFootnoteSeparator &&
			section.modernFootnoteSeparator &&
			page.marginBottomPx === section.page.marginBottomPx
				? previousFlow?.cursor.continuedFootnotes
				: undefined;
		if (
			section.break === 'continuous' &&
			previousFlow &&
			previous &&
			page &&
			page.widthPx === section.page.widthPx &&
			page.heightPx === section.page.heightPx
		) {
			if (page.footnotes?.length && !footnoteArea)
				note('Continuous sections sharing a page with footnotes start a new page.');
			else if (
				(previous.verticalAlign && previous.verticalAlign !== 'top') ||
				(section.verticalAlign && section.verticalAlign !== 'top')
			)
				note('Continuous sections with vertical alignment changes start a new page.');
			else if (
				(previous.columns?.count ?? 1) > 1 &&
				!previousFlow.balanced &&
				!previous.endsWithIgnoredColumnBreak
			)
				note(
					'Continuous breaks after multi-column sections requiring unsupported balancing start a new page; balancing those layouts (floats, legacy footnotes or explicit breaks) is not yet modeled.',
				);
			else continueAt = previousFlow.cursor.finishBand();
		}
		// A column break that ends the section keeps the text before it in its column: Word does
		// not balance that band, and the next section still continues on the same page.
		const wantsBalance =
			(section.columns?.count ?? 1) > 1 &&
			!section.endsWithIgnoredColumnBreak &&
			next?.break === 'continuous' &&
			next.page.widthPx === section.page.widthPx &&
			next.page.heightPx === section.page.heightPx &&
			(!section.verticalAlign || section.verticalAlign === 'top');
		const sectionMeasurer = wantsBalance
			? (balanceMeasurer ??= withParagraphCache(measurer))
			: measurer;
		const basePages = wantsBalance ? pages.slice() : [];
		const baseTail =
			wantsBalance && continueAt !== undefined ? structuredClone(pages.at(-1)) : undefined;
		let flow = new SectionFlow(
			section,
			pages,
			sectionMeasurer,
			note,
			index,
			exclusionsFor(pages),
			continueAt,
			undefined,
			undefined,
			input.storyMargins,
			input.oversizedCantSplitRow,
			continueAt === undefined ? undefined : footnoteArea,
			pinnedFloatingTables,
		);
		flow.run();
		const last = pages.at(-1)!;
		// The trial only changes capacity on the final page. Earlier floats and breaks
		// have already been resolved at full column height.
		const tailBlocks = wantsBalance
			? new Set(last.columns.flatMap((column) => column.blocks.map((block) => block.blockId)))
			: undefined;
		if (
			tailBlocks &&
			(!last.footnotes?.length || section.modernFootnoteSeparator) &&
			section.blocks.every((block) => !tailBlocks.has(block.id) || canBalanceBlock(block))
		) {
			// Manual column breaks, tables and notes keep the full band extent.
			const paragraphSpacing = section.blocks.every(
				(block) =>
					block.kind === 'paragraph' &&
					!block.footnotes?.length &&
					!block.runs.some((run) => run.breakAfter === 'column'),
			);
			// A two-column text band grows by whole steps of its shortest line, as in Word; its second
			// column may end lower.
			const stepPx =
				paragraphSpacing && section.columns?.count === 2 ? balanceStepPx(last, index) : undefined;
			const balancedNotes = new WeakMap<SectionFlow, string[]>();
			const runTrial =
				(trialSection: LayoutSection) => (trialPages: LayoutPageBox[], heightPx: number) => {
					const trialNotes: string[] = [];
					const trial = new SectionFlow(
						trialSection,
						trialPages,
						sectionMeasurer,
						(message) => trialNotes.push(message),
						index,
						exclusionsFor(trialPages),
						continueAt,
						{
							pageIndex: last.index,
							heightPx,
							...(paragraphSpacing && { paragraphSpacing: true }),
						},
						undefined,
						input.storyMargins,
						input.oversizedCantSplitRow,
						continueAt === undefined ? undefined : footnoteArea,
						pinnedFloatingTables && new Map(pinnedFloatingTables),
					);
					trial.run();
					balancedNotes.set(trial, trialNotes);
					return trial;
				};
			const fits = (trial: { pages: LayoutPageBox[]; flow: SectionFlow }) =>
				trial.pages.length <= last.index + 1 && trial.flow.balanceValid;
			let balanced: { pages: LayoutPageBox[]; flow: SectionFlow } | undefined;
			if (stepPx) {
				// Word finds the height for the split its lines would take without widow control and
				// keeps, then lays the band out at that height: a moved line or paragraph lengthens the
				// second column (no-column-break: the orphaned first line takes its paragraph across;
				// balanced-keep: a keepNext line follows the next paragraph).
				const ideal = balanceColumns(
					basePages,
					last.index,
					flow.cursor.physicalColumnHeightPx,
					runTrial({
						...section,
						blocks: section.blocks.map((block) =>
							block.kind === 'paragraph'
								? { ...block, widowControl: false, keepNext: false, keepLines: false }
								: block,
						),
					}),
					baseTail,
					stepPx,
				);
				if (fits(ideal)) {
					const trial = balanceTrial(basePages, ideal.heightPx, runTrial(section), baseTail);
					// A keep-together group taller than that height, or lines that keeps move past the
					// second column, grow the band by whole steps with the keeps applied: Word keeps the
					// group whole in one column and never lets the second column run longer (K1 to K3).
					const kept = fits(trial)
						? trial
						: balanceColumns(
								basePages,
								last.index,
								flow.cursor.physicalColumnHeightPx,
								runTrial(section),
								baseTail,
								stepPx,
							);
					if (fits(kept)) balanced = kept;
				}
			}
			balanced ??= balanceColumns(
				basePages,
				last.index,
				flow.cursor.physicalColumnHeightPx,
				runTrial(section),
				baseTail,
			);
			if (balanced.flow.balanceValid) {
				pages.splice(0, pages.length, ...balanced.pages);
				flow = balanced.flow;
				for (const message of balancedNotes.get(flow) ?? []) note(message);
				flow.balanced = true;
			}
		}
		previousFlow = flow;
		joinGroupedParagraphBorders(pages.slice(first), section);
		alignVertically(pages.slice(first), section, note);
		if (outSectionEndPages) outSectionEndPages[index] = pages.length;
		if (outSectionNotes) outSectionNotes[index] = sectionNoteList;
	});
	return { pages, approximations: [...approximations] };
}
