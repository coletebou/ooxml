import { layoutDocument } from './layout';
import { hasFramedTableRows } from './adapt-table-floating';
import { PlacedFloatingTables } from './page-flow';
import { SectionFlow } from './section-flow';
import { positionFloats } from './position-floats';
import { settleAroundPinnedWraps, WrapPlaces } from './float-pins';
import {
	FloatAnchorMigrations,
	fixedPictureReservation,
	boundedAnchorPages,
	applyAnchorReservation,
	anchorReservationPasses,
	isPlainWrapTable,
} from './float-anchor-reservation';
import { pinRaisedFloats, type RaisedFloatPins } from './raised-float-pins';
import { FLOAT_WRAP_NOTE } from './floats';
import {
	firstChangedExclusionPage,
	countFloatExclusionsMovedPage,
	FLOAT_PAGE_RECONCILIATION_PASSES,
	sameExclusions,
	unionExclusions,
	verifyResolvedFloatCycle,
	wrapExclusions,
	type Exclusion,
} from './wrap';
import { getStoryMarginsInfo, type SectionStoryMarginInfo } from './story-margins';
import type { FloatingTablePin } from './flow-floating-table';
import type { PageCursor } from './page-cursor';
import type { LayoutBlock, LayoutDocumentInput, LayoutFloat, LayoutSection } from './input';
import type { TextMeasurer } from './measure';
import type { LayoutBlockBox, LayoutFloatBox, LayoutPageBox, LayoutResult } from './result';
import { deepEqual } from '../deep-equal';

/**
 * Maximum backward reach of a `keepNext` chain (`SectionFlow.requiredKeepHeight`),
 * used as an upper bound when rewinding past preceding `keepNext` blocks.
 */
const LOOKAHEAD_BLOCKS = 66;
const EMPTY_EXCLUSIONS = new Map<number, Exclusion[]>();

interface BlockState {
	/** The page the block's last piece sits on (section-local pageInSection), and the fill position after it. */
	page: number;
	y: number;
}

interface IncrementalSectionData {
	state: BlockState[];
	/** Per section-local page: the block its first box belongs to, and whether that box starts the block. */
	firstBlock: (number | undefined)[];
	startsBlock: boolean[];
}

interface SectionSnapshot {
	context: string;
	marginInfo: SectionStoryMarginInfo | undefined;
	eligible: boolean;
	hasParitySensitiveFloat: boolean;
	blocks: readonly LayoutBlock[];
	pages: LayoutPageBox[];
	approximations: string[];
	incremental?: IncrementalSectionData;
}

interface Snapshot {
	sections: SectionSnapshot[];
	result: LayoutResult;
}

/** What the last pass did, for tests and diagnostics. */
export interface IncrementalStats {
	mode: 'full' | 'incremental' | 'unchanged';
	/** Blocks that went through pagination in that pass. */
	placed: number;
	/** The first page that was laid out again. */
	fromPage: number;
}

export interface IncrementalMemory {
	last?: Snapshot | undefined;
	stats?: IncrementalStats;
}

function pageFlowBoxes(page: LayoutPageBox): LayoutBlockBox[] {
	return page.columns[0]?.blocks ?? [];
}

function sameBlock(a: LayoutBlock | undefined, b: LayoutBlock | undefined): boolean {
	return a === b || deepEqual(a, b);
}

/**
 * Whether a single section can take the block-level incremental path: single column, top-aligned,
 * unique block IDs, and no floats, text frames, footnotes, or continuous-table break markers.
 * Compatibility flags (`modernFootnoteSeparator`, `legacyFootnoteColumns`, `footnoteSeparators`)
 * do not disqualify a section that contains zero footnotes.
 */
function eligibleSection(section: LayoutSection): boolean {
	if (
		(section.columns?.count ?? 1) > 1 ||
		(section.verticalAlign && section.verticalAlign !== 'top')
	)
		return false;
	const ids = new Set<string>();
	for (let i = 0; i < section.blocks.length; i++) {
		const block = section.blocks[i]!;
		if (ids.has(block.id)) return false;
		ids.add(block.id);
		if (block.kind === 'paragraph') {
			if (
				block.floats?.length ||
				block.textFrame ||
				block.footnotes?.length ||
				block.afterTableSectionBreak
			)
				return false;
		} else if (block.kind === 'table') {
			if (block.floating || hasFramedTableRows(block)) return false;
			for (let r = 0; r < block.rows.length; r++) {
				const row = block.rows[r]!;
				for (let c = 0; c < row.cells.length; c++) {
					const cell = row.cells[c]!;
					if (cell.blocks?.length) return false;
					for (let p = 0; p < cell.paragraphs.length; p++) {
						const para = cell.paragraphs[p]!;
						if (para.floats?.length || para.footnotes?.length) return false;
					}
				}
			}
		} else {
			return false;
		}
	}
	return true;
}

function usesFacingPageSides({ alignH, relativeFromH }: LayoutFloat): boolean {
	return (
		alignH === 'inside' ||
		alignH === 'outside' ||
		relativeFromH === 'insideMargin' ||
		relativeFromH === 'outsideMargin'
	);
}

function sectionHasParitySensitiveFloat(section: LayoutSection): boolean {
	for (let i = 0; i < section.blocks.length; i++) {
		const block = section.blocks[i]!;
		if (block.kind === 'paragraph') {
			if (block.floats) {
				for (let f = 0; f < block.floats.length; f++) {
					if (usesFacingPageSides(block.floats[f]!)) return true;
				}
			}
			if (block.textFrame) {
				const align = block.textFrame.alignH;
				if (align === 'inside' || align === 'outside') return true;
			}
		} else if (block.kind === 'table') {
			if (
				block.floating &&
				(block.floating.alignH === 'inside' || block.floating.alignH === 'outside')
			)
				return true;
			const framedRows = hasFramedTableRows(block);
			for (let r = 0; r < block.rows.length; r++) {
				const row = block.rows[r]!;
				for (let c = 0; c < row.cells.length; c++) {
					const cell = row.cells[c]!;
					for (let p = 0; p < cell.paragraphs.length; p++) {
						const paragraph = cell.paragraphs[p]!;
						const align = paragraph.textFrame?.alignH;
						if (framedRows && (align === 'inside' || align === 'outside')) return true;
						const floats = paragraph.floats;
						if (!floats) continue;
						for (let f = 0; f < floats.length; f++) {
							if (usesFacingPageSides(floats[f]!)) return true;
						}
					}
				}
			}
		}
	}
	return false;
}

function sectionHasFloatsOrFrames(section: LayoutSection): boolean {
	for (let i = 0; i < section.blocks.length; i++) {
		const block = section.blocks[i]!;
		if (block.kind === 'paragraph') {
			if (block.floats?.length || block.textFrame) return true;
		} else if (block.kind === 'table') {
			if (block.floating || hasFramedTableRows(block)) return true;
			for (let r = 0; r < block.rows.length; r++) {
				const row = block.rows[r]!;
				for (let c = 0; c < row.cells.length; c++) {
					const cell = row.cells[c]!;
					for (let p = 0; p < cell.paragraphs.length; p++) {
						if (cell.paragraphs[p]!.floats?.length) return true;
					}
				}
			}
		}
	}
	return false;
}

function describePages(
	pages: readonly LayoutPageBox[],
	indexOf: ReadonlyMap<string, number>,
): Pick<IncrementalSectionData, 'firstBlock' | 'startsBlock'> {
	const firstBlock: (number | undefined)[] = [];
	const startsBlock: boolean[] = [];
	const seenTables = new Set<string>();
	for (const page of pages) {
		const boxes = pageFlowBoxes(page);
		const first = boxes[0];
		firstBlock.push(first ? indexOf.get(first.blockId) : undefined);
		if (first?.kind === 'paragraph') {
			const line = first.lines[0];
			startsBlock.push(line !== undefined && line.sourceStart === 0);
		} else if (first?.kind === 'table') {
			startsBlock.push(!seenTables.has(first.blockId));
		} else {
			startsBlock.push(false);
		}
		for (let i = 0; i < boxes.length; i++) {
			const box = boxes[i]!;
			if (box.kind === 'table') seenTables.add(box.blockId);
		}
	}
	return { firstBlock, startsBlock };
}

function buildIncrementalData(
	blocks: readonly LayoutBlock[],
	state: BlockState[],
	sectionPages: readonly LayoutPageBox[],
): IncrementalSectionData {
	const indexOf = new Map<string, number>();
	for (let i = 0; i < blocks.length; i++) indexOf.set(blocks[i]!.id, i);
	return { state, ...describePages(sectionPages, indexOf) };
}

function sectionContextKey(
	section: LayoutSection,
	input: LayoutDocumentInput,
	marginInfo: SectionStoryMarginInfo | undefined,
): string {
	return JSON.stringify({
		...section,
		blocks: undefined,
		oversizedCantSplitRow: input.oversizedCantSplitRow,
		storyMarginKey: marginInfo?.key,
	});
}

function sameBoxes(a: readonly LayoutBlockBox[], b: readonly LayoutBlockBox[]): boolean {
	if (a.length > b.length) return false;
	for (let i = 0; i < a.length; i++) {
		if (!deepEqual(a[i], b[i])) return false;
	}
	return true;
}

function blockHasKeepNext(block: LayoutBlock | undefined): boolean {
	if (!block) return false;
	if (block.kind === 'paragraph') return Boolean(block.keepNext);
	return block.rows.some((row) =>
		row.cells.some((cell) => cell.paragraphs.some((para) => Boolean(para.keepNext))),
	);
}

/** Lays out one eligible section from scratch, recording block end positions. */
function layoutEligibleSectionFull(
	section: LayoutSection,
	sectionIndex: number,
	pages: LayoutPageBox[],
	input: LayoutDocumentInput,
	measurer: TextMeasurer,
	context: string,
	marginInfo: SectionStoryMarginInfo | undefined,
): SectionSnapshot {
	const startPage = pages.length;
	const notes = new Set<string>();
	const state: BlockState[] = [];
	new SectionFlow(
		section,
		pages,
		measurer,
		(message) => notes.add(message),
		sectionIndex,
		undefined,
		undefined,
		undefined,
		{
			startIndex: 0,
			pageInSection: 0,
			afterBlock(index, cursor) {
				state[index] = { page: cursor.page.pageInSection, y: cursor.y };
				return false;
			},
		},
		input.storyMargins,
		input.oversizedCantSplitRow,
	).run();
	const sectionPages = pages.slice(startPage);
	const approximations = [...notes];
	return {
		context,
		marginInfo,
		eligible: true,
		hasParitySensitiveFloat: false,
		blocks: section.blocks,
		pages: sectionPages,
		approximations,
		...(approximations.length === 0
			? { incremental: buildIncrementalData(section.blocks, state, sectionPages) }
			: {}),
	};
}

/**
 * Lays out one ineligible section (with footnotes, floats, columns, or frames) within a
 * multi-section document separated by `nextPage` breaks. Appends its pages to `pages`.
 */
function layoutGeneralSection(
	section: LayoutSection,
	sectionIndex: number,
	pages: LayoutPageBox[],
	input: LayoutDocumentInput,
	measurer: TextMeasurer,
	context: string,
	marginInfo: SectionStoryMarginInfo | undefined,
): SectionSnapshot {
	const startPage = pages.length;
	const prefixPages = pages.slice();
	// As `layoutDocument` does: the pins of negative-offset floating tables last across the float passes, and the
	// text after a floating table wraps around where that table was placed in the same pass (`layoutSections` does
	// both), so a section laid out here matches the full pass.
	const pinnedFloatingTables = new Map<string, FloatingTablePin>();
	const floatingTables = section.blocks.some((block) => block.kind === 'table' && block.floating);
	const runOnePass = (exclusions?: ReadonlyMap<number, Exclusion[]>, plannedSection = section) => {
		const passPages = prefixPages.slice();
		const notes = new Set<string>();
		const placedTables = new PlacedFloatingTables();
		const flow = new SectionFlow(
			plannedSection,
			passPages,
			measurer,
			(message) => notes.add(message),
			sectionIndex,
			exclusions || floatingTables
				? (pageIdx) => {
						const previous = exclusions?.get(pageIdx);
						return floatingTables
							? placedTables.exclusions(previous, passPages, pageIdx)
							: previous;
					}
				: undefined,
			undefined,
			undefined,
			undefined,
			input.storyMargins,
			input.oversizedCantSplitRow,
			undefined,
			pinnedFloatingTables,
		);
		flow.run();
		const sectionPages = passPages.slice(startPage);
		return { sectionPages, notes };
	};

	const hasFloats = sectionHasFloatsOrFrames(section);
	let { sectionPages, notes } = runOnePass();
	if (hasFloats) {
		const singleInput: LayoutDocumentInput = { sections: [section] };
		const flowedWraps = new WeakSet<LayoutFloatBox>();
		const pictures = positionFloats(singleInput, sectionPages, undefined, flowedWraps);
		const pins: RaisedFloatPins = new Map();
		pinRaisedFloats(sectionPages, pins);
		const places = new WrapPlaces();
		places.observe(sectionPages, flowedWraps);
		let body = wrapExclusions(sectionPages, flowedWraps);
		let prev = EMPTY_EXCLUSIONS;
		let passes = 3;
		let settled = false;
		let verifyingLastMigration = false;
		let verifyFloatCycle: ReturnType<typeof verifyResolvedFloatCycle>;
		let beforeReconciliation: ReturnType<typeof runOnePass> | undefined;
		let migrations: FloatAnchorMigrations | undefined;
		for (let pass = 0; body.size && pass < passes; pass++) {
			const changed = firstChangedExclusionPage(prev, body);
			if (changed === Infinity) break;
			places.next(settled);
			const nextPass = runOnePass(body);
			sectionPages = nextPass.sectionPages;
			notes = nextPass.notes;
			positionFloats(singleInput, sectionPages, undefined, flowedWraps);
			pinRaisedFloats(sectionPages, pins);
			places.observe(sectionPages, flowedWraps);
			const nextBody = wrapExclusions(sectionPages, flowedWraps);
			migrations?.observe(body, nextBody);
			if (verifyFloatCycle) {
				if (verifyFloatCycle(nextBody)) beforeReconciliation = undefined;
				break;
			}
			if (settled || sameExclusions(nextBody, body)) {
				beforeReconciliation = undefined;
				break;
			}
			if (verifyingLastMigration) break;
			const alternating = sameExclusions(nextBody, prev);
			prev = body;
			if (alternating) {
				if (beforeReconciliation) {
					verifyFloatCycle = verifyResolvedFloatCycle(body, nextBody);
					if (!verifyFloatCycle) break;
				}
				// Alternating between two layouts: lay out once more around both (#699).
				body = unionExclusions(body, nextBody);
				passes = pass + 2;
				settled = true;
			} else {
				const moved = pass + 1 === passes ? countFloatExclusionsMovedPage(body, nextBody) : 0;
				if (moved && !beforeReconciliation) {
					beforeReconciliation = nextPass;
					passes += FLOAT_PAGE_RECONCILIATION_PASSES;
					if (
						!input.storyWrap &&
						!section.blocks.some((block) =>
							block.kind === 'table' ? !isPlainWrapTable(block) : Boolean(block.textFrame),
						)
					) {
						migrations = new FloatAnchorMigrations();
						migrations.observe(body, nextBody);
					}
				} else if (moved === 1 && verifyResolvedFloatCycle(body, nextBody)) {
					verifyingLastMigration = true;
					passes++;
				}
				body = nextBody;
			}
		}
		if (beforeReconciliation) {
			const plan = migrations?.plan([section]);
			let reserved = false;
			if (plan) {
				const planned = applyAnchorReservation(section, plan.paragraph);
				const input = { sections: [planned] };
				let replay = runOnePass(undefined, planned);
				positionFloats(input, replay.sectionPages, undefined, flowedWraps);
				let body = wrapExclusions(replay.sectionPages, flowedWraps);
				const maxPasses = anchorReservationPasses(planned);
				for (let pass = 0; body.size && pass < maxPasses; pass++) {
					replay = runOnePass(body, planned);
					positionFloats(input, replay.sectionPages, undefined, flowedWraps);
					const actual = wrapExclusions(replay.sectionPages, flowedWraps);
					if (fixedPictureReservation(body, actual)) {
						if (
							boundedAnchorPages(
								beforeReconciliation.sectionPages,
								replay.sectionPages,
								plan.firstPage,
							)
						) {
							beforeReconciliation = replay;
							reserved = true;
						}
						break;
					}
					body = actual;
				}
			}
			const pinned =
				!reserved &&
				settleAroundPinnedWraps(
					{ pages: sectionPages, notes },
					places,
					flowedWraps,
					(exclusions) => {
						const next = runOnePass(exclusions);
						positionFloats(singleInput, next.sectionPages, undefined, flowedWraps);
						pinRaisedFloats(next.sectionPages, pins);
						return { pages: next.sectionPages, notes: next.notes };
					},
				);
			if (pinned) beforeReconciliation = { sectionPages: pinned.pages, notes: pinned.notes };
			({ sectionPages, notes } = beforeReconciliation);
		}
		if (pictures) notes.add(FLOAT_WRAP_NOTE);
	}
	for (let i = 0; i < sectionPages.length; i++) pages.push(sectionPages[i]!);
	return {
		context,
		marginInfo,
		eligible: false,
		hasParitySensitiveFloat: sectionHasParitySensitiveFloat(section),
		blocks: section.blocks,
		pages: sectionPages,
		approximations: [...notes],
	};
}

function canReuseShiftedTail(
	marginInfo: SectionStoryMarginInfo | undefined,
	shift: number,
	oldPageInSection: number,
	hasParitySensitiveFloat = false,
): boolean {
	if (shift === 0) return true;
	if (hasParitySensitiveFloat && shift % 2 !== 0) return false;
	if (!marginInfo) return true;
	// Moved pages show other page numbers, which can change their header or footer height.
	if (marginInfo.numberDependent) return false;
	if (marginInfo.firstDiffers && oldPageInSection === 0) return false;
	if (marginInfo.parityDiffers && (shift % 2 !== 0 || marginInfo.usesNumberRestarts)) return false;
	return true;
}

/** Incrementally paginates one eligible section against its previous snapshot. */
function layoutEligibleSectionIncremental(
	section: LayoutSection,
	sectionIndex: number,
	pages: LayoutPageBox[],
	input: LayoutDocumentInput,
	measurer: TextMeasurer,
	context: string,
	marginInfo: SectionStoryMarginInfo | undefined,
	previous: SectionSnapshot,
): {
	snapshot: SectionSnapshot;
	placed: number;
	fromPage: number;
	mode: 'unchanged' | 'incremental' | 'full';
} {
	const startPage = pages.length;
	const prevInc = previous.incremental;
	const oldStartPage = previous.pages[0]?.index ?? startPage;
	const startShift = startPage - oldStartPage;
	if (!prevInc || previous.context !== context || !canReuseShiftedTail(marginInfo, startShift, 1)) {
		const snap = layoutEligibleSectionFull(
			section,
			sectionIndex,
			pages,
			input,
			measurer,
			context,
			marginInfo,
		);
		return { snapshot: snap, placed: section.blocks.length, fromPage: startPage, mode: 'full' };
	}

	const blocks = section.blocks;
	const oldBlocks = previous.blocks;
	const oldCount = oldBlocks.length;
	let prefix = 0;
	while (
		prefix < blocks.length &&
		prefix < oldCount &&
		sameBlock(blocks[prefix], oldBlocks[prefix])
	)
		prefix++;
	if (prefix === blocks.length && prefix === oldCount) {
		for (let i = 0; i < previous.pages.length; i++) {
			const kept = previous.pages[i]!;
			pages.push(startShift === 0 ? kept : { ...kept, index: kept.index + startShift });
		}
		const reusedPages = startShift === 0 ? previous.pages : pages.slice(startPage);
		return {
			snapshot: startShift === 0 ? previous : { ...previous, pages: reusedPages },
			placed: 0,
			fromPage: pages.length,
			mode: 'unchanged',
		};
	}

	let suffix = 0;
	while (
		suffix < blocks.length - prefix &&
		suffix < oldCount - prefix &&
		sameBlock(blocks[blocks.length - 1 - suffix], oldBlocks[oldCount - 1 - suffix])
	)
		suffix++;
	const delta = oldCount - blocks.length;

	let earliestAffected = prefix;
	const minReach = Math.max(0, prefix - LOOKAHEAD_BLOCKS);
	while (earliestAffected > minReach && blockHasKeepNext(blocks[earliestAffected - 1])) {
		earliestAffected--;
	}
	if (earliestAffected > 0) earliestAffected--;

	let localPage = 0;
	for (let index = prevInc.firstBlock.length - 1; index > 0; index--) {
		const first = prevInc.firstBlock[index];
		if (first !== undefined && prevInc.startsBlock[index] && first <= earliestAffected) {
			localPage = index;
			break;
		}
	}
	const start = localPage === 0 ? 0 : prevInc.firstBlock[localPage]!;
	const old = previous.pages;
	for (let i = 0; i < localPage; i++) {
		const kept = old[i]!;
		pages.push(startShift === 0 ? kept : { ...kept, index: kept.index + startShift });
	}
	const state = prevInc.state.slice(0, start);
	const notes = new Set<string>();
	let placed = 0;
	let stop: { oldLocalPage: number; at: number } | undefined;
	new SectionFlow(
		section,
		pages,
		measurer,
		(message) => notes.add(message),
		sectionIndex,
		undefined,
		undefined,
		undefined,
		{
			startIndex: start,
			pageInSection: localPage,
			afterBlock(index, cursor: PageCursor) {
				placed++;
				state[index] = { page: cursor.page.pageInSection, y: cursor.y };
				const oldIndex = index + delta;
				if (index < blocks.length - suffix || oldIndex < 0 || oldIndex >= oldCount) return false;
				const before = prevInc.state[oldIndex];
				if (before?.y !== cursor.y) return false;
				const oldPage = old[before.page];
				if (!oldPage) return false;
				if (
					cursor.page.marginTopPx !== oldPage.marginTopPx ||
					cursor.page.marginBottomPx !== oldPage.marginBottomPx
				)
					return false;
				const pageShift = cursor.page.index - oldPage.index;
				if (!canReuseShiftedTail(marginInfo, pageShift, oldPage.pageInSection)) return false;
				if (!sameBoxes(pageFlowBoxes(cursor.page), pageFlowBoxes(oldPage))) return false;
				stop = { oldLocalPage: before.page, at: index };
				return true;
			},
		},
		input.storyMargins,
		input.oversizedCantSplitRow,
	).run();

	if (notes.size) {
		pages.length = startPage;
		const snap = layoutEligibleSectionFull(
			section,
			sectionIndex,
			pages,
			input,
			measurer,
			context,
			marginInfo,
		);
		return { snapshot: snap, placed: section.blocks.length, fromPage: startPage, mode: 'full' };
	}

	if (stop) {
		const currentPage = pages.pop()!;
		const oldFirst = old[stop.oldLocalPage]!;
		const globalShift = currentPage.index - oldFirst.index;
		const localShift = currentPage.pageInSection - oldFirst.pageInSection;
		for (let i = stop.oldLocalPage; i < old.length; i++) {
			const kept = old[i]!;
			pages.push(
				globalShift === 0 && localShift === 0
					? kept
					: {
							...kept,
							index: kept.index + globalShift,
							pageInSection: kept.pageInSection + localShift,
						},
			);
		}
		for (let index = stop.at + 1; index < blocks.length; index++) {
			const before = prevInc.state[index + delta]!;
			state[index] = { page: before.page + localShift, y: before.y };
		}
	}
	const sectionPages = pages.slice(startPage);
	return {
		snapshot: {
			context,
			marginInfo,
			eligible: true,
			hasParitySensitiveFloat: false,
			blocks,
			pages: sectionPages,
			approximations: [],
			incremental: buildIncrementalData(blocks, state, sectionPages),
		},
		placed,
		fromPage: startPage + localPage,
		mode: 'incremental',
	};
}

function sameBlockList(a: readonly LayoutBlock[], b: readonly LayoutBlock[]): boolean {
	if (a.length !== b.length) return false;
	for (let i = 0; i < a.length; i++) {
		if (!sameBlock(a[i], b[i])) return false;
	}
	return true;
}

/**
 * Paginates like `layoutDocument`, reusing untouched sections wholesale and resuming within
 * eligible sections at the page start before the first changed block until layout converges.
 * Results are identical to a full pass; anything outside that shape runs the full pass.
 */
export function layoutDocumentIncremental(
	input: LayoutDocumentInput,
	measurer: TextMeasurer,
	memory: IncrementalMemory,
): LayoutResult {
	const sections = input.sections;
	if (!sections.length || input.storyWrap) {
		memory.last = undefined;
		memory.stats = { mode: 'full', placed: 0, fromPage: 0 };
		return layoutDocument(input, measurer);
	}
	// Multi-section incremental requires page-breaking sections (no continuous/parity breaks) and
	// no vertical alignment on ineligible sections (aligned by full layoutDocument).
	for (let i = 0; i < sections.length; i++) {
		const section = sections[i]!;
		if (i > 0 && section.break && section.break !== 'nextPage') {
			memory.last = undefined;
			memory.stats = { mode: 'full', placed: 0, fromPage: 0 };
			return layoutDocument(input, measurer);
		}
	}

	const marginInfos: (SectionStoryMarginInfo | undefined)[] = new Array(sections.length);
	for (let i = 0; i < sections.length; i++) {
		if (input.storyMargins) {
			const info = getStoryMarginsInfo(input.storyMargins, i, sections[i]!.page);
			if (!info) {
				// Custom storyMargins without metadata: stay conservative and take the full pass.
				memory.last = undefined;
				memory.stats = { mode: 'full', placed: 0, fromPage: 0 };
				return layoutDocument(input, measurer);
			}
			marginInfos[i] = info;
		}
	}

	const eligibles = sections.map(eligibleSection);
	if (sections.length === 1 && !eligibles[0]) {
		memory.last = undefined;
		memory.stats = { mode: 'full', placed: 0, fromPage: 0 };
		return layoutDocument(input, measurer);
	}
	// For multi-section documents, any ineligible section with verticalAlign !== top or columns > 1
	// falls back to full layoutDocument to keep balancing and alignment exact.
	if (
		sections.length > 1 &&
		sections.some(
			(s, idx) =>
				!eligibles[idx] &&
				((s.columns?.count ?? 1) > 1 || (s.verticalAlign && s.verticalAlign !== 'top')),
		)
	) {
		memory.last = undefined;
		memory.stats = { mode: 'full', placed: 0, fromPage: 0 };
		return layoutDocument(input, measurer);
	}

	const contexts = sections.map((section, i) => sectionContextKey(section, input, marginInfos[i]));
	const previous = memory.last;
	const canCompare = Boolean(previous && previous.sections.length === sections.length);

	const pages: LayoutPageBox[] = [];
	const nextSnapshots: SectionSnapshot[] = new Array(sections.length);
	const allNotes = new Set<string>();
	let totalPlaced = 0;
	let earliestFromPage = Infinity;
	let anyReused = false;
	let anyLaidOut = false;

	for (let i = 0; i < sections.length; i++) {
		const section = sections[i]!;
		const context = contexts[i]!;
		const marginInfo = marginInfos[i];
		const prevSnap = canCompare ? previous!.sections[i] : undefined;

		if (eligibles[i]) {
			if (prevSnap && prevSnap.eligible) {
				const step = layoutEligibleSectionIncremental(
					section,
					i,
					pages,
					input,
					measurer,
					context,
					marginInfo,
					prevSnap,
				);
				nextSnapshots[i] = step.snapshot;
				totalPlaced += step.placed;
				if (step.mode === 'unchanged') {
					anyReused = true;
				} else if (step.mode === 'incremental') {
					anyReused = true;
					anyLaidOut = true;
					if (step.fromPage < earliestFromPage) earliestFromPage = step.fromPage;
				} else {
					anyLaidOut = true;
					if (step.fromPage < earliestFromPage) earliestFromPage = step.fromPage;
				}
			} else {
				const startPage = pages.length;
				nextSnapshots[i] = layoutEligibleSectionFull(
					section,
					i,
					pages,
					input,
					measurer,
					context,
					marginInfo,
				);
				totalPlaced += section.blocks.length;
				anyLaidOut = true;
				if (startPage < earliestFromPage) earliestFromPage = startPage;
			}
		} else {
			const startPage = pages.length;
			const oldStartPage = prevSnap?.pages[0]?.index ?? startPage;
			const shift = startPage - oldStartPage;
			if (
				prevSnap &&
				prevSnap.context === context &&
				sameBlockList(section.blocks, prevSnap.blocks) &&
				canReuseShiftedTail(marginInfo, shift, 1, prevSnap.hasParitySensitiveFloat)
			) {
				for (let p = 0; p < prevSnap.pages.length; p++) {
					const kept = prevSnap.pages[p]!;
					pages.push(shift === 0 ? kept : { ...kept, index: kept.index + shift });
				}
				nextSnapshots[i] = shift === 0 ? prevSnap : { ...prevSnap, pages: pages.slice(startPage) };
				anyReused = true;
			} else {
				nextSnapshots[i] = layoutGeneralSection(
					section,
					i,
					pages,
					input,
					measurer,
					context,
					marginInfo,
				);
				totalPlaced += section.blocks.length;
				anyLaidOut = true;
				if (startPage < earliestFromPage) earliestFromPage = startPage;
			}
		}
		for (const message of nextSnapshots[i]!.approximations) allNotes.add(message);
	}

	const result: LayoutResult = { pages, approximations: [...allNotes] };
	const mode: IncrementalStats['mode'] = !anyLaidOut
		? 'unchanged'
		: anyReused
			? 'incremental'
			: 'full';
	const fromPage =
		mode === 'unchanged' ? pages.length : earliestFromPage === Infinity ? 0 : earliestFromPage;

	// For a single-section document with notes, do not keep a resumable snapshot (matching prior contract).
	if (sections.length === 1 && allNotes.size > 0) {
		memory.last = undefined;
	} else {
		memory.last = { sections: nextSnapshots, result };
	}
	memory.stats = { mode, placed: totalPlaced, fromPage };
	return result;
}
