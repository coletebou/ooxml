import type { Block, DocumentModel, HeaderFooterContent } from '../model';
import { withComputedFieldRuns } from './computed-field-runs';
import { adaptDocumentModel } from './adapter';
import type {
	LayoutBlock,
	LayoutDocumentInput,
	LayoutTableFloating,
	LayoutTextFrame,
} from './input';
import type { TextMeasurer } from './measure';
import {
	headerFooterForPage,
	pageNumberValues,
	fieldDisplayText,
	mergeFieldPlaceholders,
	sectionPageCounts,
	type PageFieldContext,
} from './page-fields';
import { formatNoteNumber } from '../notes';
import { pageStyleRefs } from './page-style-refs';
import { layoutSections } from './page-flow';
import { isParagraphAnchoredV, pageFrames, placeInFrames } from './floats';
import { drawingSizeKey, drawingSizePage, type DrawingSizePage } from './float-relative-size';
import { positionFloats } from './position-floats';
import { pinRaisedFloats, type RaisedFloatPins, shiftPinnedFloats } from './raised-float-pins';
import { sameExclusions, wrapExclusions } from './wrap';
import { inFlow, type LayoutBlockBox, type LayoutFloatBox, type LayoutPageBox } from './result';
import type { LayoutReviewOptions } from './review-display';
import { createTextBoxLayouts, type TextBoxLayouts } from './text-box-layout';
import { mapStoryFields, refreshComputedFields } from '../field-updates';
import { continuesFieldResult, fieldName } from '../field-runs';
import { fieldResultSpans } from '../field-result-spans';
import { fieldResultLanguage } from '../run-language';
import { NO_TWIPS, twipsToPx } from './units';
import { textBoxGrids } from './text-box-grid';
import { applyDocumentGrid } from './document-grid';
import { footerWrapExclusions } from './footer-wrap';
import { footerFloatingTables } from './footer-floating-tables';
import { compatibilityProfile } from '../compatibility';
import { pageReferenceLabels, pageReferenceTargets } from './page-references';

const DEFAULT_DISTANCE_PX = 48;

function storyHeight(
	boxes: readonly LayoutBlockBox[],
	blocks: readonly LayoutBlock[],
	footer = false,
	page?: DrawingSizePage,
): number {
	let heightPx = 0;
	let lastBox: LayoutBlockBox | undefined;
	for (const box of boxes) {
		if (!inFlow(box)) continue;
		const bottom = box.yPx + box.heightPx;
		if (bottom >= heightPx) lastBox = box;
		heightPx = Math.max(heightPx, bottom);
	}
	// Word keeps the last paragraph's space after inside the header or footer.
	if (lastBox?.kind === 'paragraph') {
		const block = blocks.find((candidate) => candidate.id === lastBox.blockId);
		if (block?.kind === 'paragraph' && block.spacingAfterTwips)
			heightPx += twipsToPx(block.spacingAfterTwips);
	}
	if (!footer) return heightPx;
	// The footer's own flow first, its floating tables after (`footer-floating-tables.ts`).
	const tables = footerFloatingTables(boxes, blocks, page);
	return Math.max(heightPx + tables.shiftPx, tables.reservePx);
}

/** Uses the body layout for story paragraphs, tables and text boxes at the page's text width. */
export function flowStory(
	model: DocumentModel,
	blocks: Block[],
	widthPx: number,
	measurer: TextMeasurer,
	options: LayoutReviewOptions,
	note: (message: string) => void,
	physicalPage?: DrawingSizePage,
	footerDistancePx?: number,
	headerFrame?: { topPx: number; pageNumber: number },
) {
	const {
		sections: _sections,
		footnoteSeparators: _separators,
		footnotes: _footnotes,
		endnotes: _endnotes,
		...base
	} = model;
	const doc = { ...base, blocks };
	const [story] = adaptDocumentModel(
		doc,
		note,
		options,
		storyTextBoxLayouts(doc, blocks, measurer, options, note),
		undefined,
		measurer,
	).sections;
	let storyBlocks = (story?.blocks ?? []).map(breakingAtPageFields);
	const first = storyBlocks[0];
	// Automatic spacing does not offset the first paragraph from the header or footer distance.
	if (first?.kind === 'paragraph' && first.spacingBeforeAuto)
		storyBlocks = [{ ...first, spacingBeforeTwips: NO_TWIPS }, ...storyBlocks.slice(1)];
	const input: LayoutDocumentInput = {
		sections: [
			{
				blocks: storyBlocks,
				page: {
					widthPx,
					heightPx: 1_000_000,
					marginTopPx: 0,
					marginRightPx: 0,
					marginBottomPx: 0,
					marginLeftPx: 0,
					...(physicalPage ? { drawingSizePage: physicalPage } : {}),
				},
				...(story?.addParagraphSpacing ? { addParagraphSpacing: true } : {}),
				story: true,
			},
		],
	};
	const computedInput = withComputedFieldRuns(
		input,
		doc,
		undefined,
		options.now,
		undefined,
		undefined,
		options.clockDefaults,
		true,
	);
	let result = layoutSections(computedInput, measurer);
	const flowedWraps = new WeakSet<LayoutFloatBox>();
	// Word leaves story text over a behind-text picture with tight wrap. Its body wrapping is
	// handled separately in story-floats.ts.
	const storyPageBeforeWrap = result.pages[0];
	const footerExclusions =
		physicalPage && footerDistancePx !== undefined && storyPageBeforeWrap
			? footerWrapExclusions(
					computedInput,
					storyPageBeforeWrap,
					physicalPage,
					footerDistancePx,
					storyHeight(
						storyPageBeforeWrap.columns[0]?.blocks ?? [],
						storyBlocks,
						true,
						physicalPage,
					),
				)
			: [];
	// Paragraph and line anchors wrap within their stories, as do intersecting bottom-margin
	// anchors in footers. Other page-anchored drawings can wrap the body without reflowing the story.
	// Before compatibility mode 15 no drawing wraps the text of its own header or footer: the
	// drawings only wrap the body.
	const wrapsStoryText = compatibilityProfile(model).generation === 'modern';
	// A fixed-margin header drawing and a paragraph-relative one can appear to
	// collide on the synthetic measuring page, although their real positions do not.
	const physicalHeader =
		physicalPage &&
		headerFrame &&
		wrapsStoryText &&
		storyBlocks.some(
			(block) =>
				block.kind === 'paragraph' && block.floats?.some((float) => float.allowOverlap === false),
		)
			? { ...headerFrame, page: physicalPage }
			: undefined;
	const placeStoryFloats = () => {
		if (!physicalHeader) return positionFloats(computedInput, result.pages, 0, flowedWraps);
		const { page: geometry, topPx, pageNumber } = physicalHeader;
		const frames = result.pages.map((page) => ({ ...page, ...geometry }));
		const placed = positionFloats(computedInput, frames, topPx, flowedWraps, pageNumber);
		for (const [index, frame] of frames.entries()) {
			if (!frame.floats) continue;
			// Keep the float objects: flowedWraps tracks them by identity.
			for (const box of frame.floats) {
				box.xPx -= geometry.marginLeftPx;
				box.yPx -= topPx;
			}
			result.pages[index]!.floats = frame.floats;
		}
		return placed;
	};
	const storyFloatExclusions = () => {
		const paragraphFloatKeys = new Set(
			(computedInput.sections[0]?.blocks ?? []).flatMap((block) =>
				block.kind === 'paragraph' && wrapsStoryText
					? (block.floats ?? []).flatMap((float, index) =>
							isParagraphAnchoredV(float) && !(float.behindText && float.wrap === 'tight')
								? [`${block.id}:${float.index ?? index}`]
								: [],
						)
					: [],
			),
		);
		const filtered = result.pages.map((page) => ({
			...page,
			floats: (page.floats ?? []).filter((float) =>
				paragraphFloatKeys.has(`${float.blockId}:${float.index}`),
			),
		}));
		const exclusions = wrapExclusions(filtered, flowedWraps);
		if (footerExclusions.length)
			exclusions.set(0, [...(exclusions.get(0) ?? []), ...footerExclusions]);
		return exclusions;
	};
	let raisedShifts: Map<string, number> | undefined;
	if (placeStoryFloats()) {
		const pins: RaisedFloatPins = new Map();
		raisedShifts = pinRaisedFloats(result.pages, pins);
		let exclusions = storyFloatExclusions();
		for (let pass = 0; exclusions.size && pass < 3; pass++) {
			result = layoutSections(computedInput, measurer, exclusions);
			placeStoryFloats();
			raisedShifts = pinRaisedFloats(result.pages, pins);
			const next = storyFloatExclusions();
			if (sameExclusions(next, exclusions)) break;
			exclusions = next;
		}
	}
	for (const warning of result.approximations) note(warning);
	const storyPage = result.pages[0];
	const column = storyPage?.columns[0];
	const boxes = column?.blocks ?? [];
	const textFrames = new Map<string, LayoutTextFrame>();
	for (const block of story?.blocks ?? [])
		if (block.kind === 'paragraph' && block.textFrame) textFrames.set(block.id, block.textFrame);
	const joins = new Set(
		story?.blocks.flatMap((block) =>
			block.kind === 'paragraph' && block.borderJoinNext ? [block.id] : [],
		) ?? [],
	);
	for (const [index, box] of boxes.entries()) {
		if (!joins.has(box.blockId) || box.kind !== 'paragraph' || !box.frame) continue;
		const next = boxes[index + 1];
		if (
			next?.kind === 'paragraph' &&
			next.frame &&
			box.frame.leftPx === next.frame.leftPx &&
			box.frame.widthPx === next.frame.widthPx
		)
			box.frame = {
				...box.frame,
				heightPx: Math.max(box.heightPx, next.yPx - box.yPx) - (box.frame.topPx ?? 0),
			};
	}
	const heightPx = storyHeight(boxes, storyBlocks, footerDistancePx !== undefined, physicalPage);
	return {
		input,
		storyPage,
		column,
		heightPx,
		textFrames,
		wrappedFooter: footerExclusions.length > 0,
		raisedShifts,
	};
}

/** Move out-of-flow text frames from the measuring page to the physical page's anchors. */
function storyColumn(flow: ReturnType<typeof flowStory>, page: LayoutPageBox, storyTopPx: number) {
	const { column, storyPage, textFrames } = flow;
	// A floating table placed against the page or the margins is laid out on the story's measuring
	// page; it goes to the same place on the physical page (2462: a footer table aligned to the
	// page's bottom was drawn a million pixels down, off the page).
	const tables = new Map<string, LayoutTableFloating>();
	for (const block of flow.input.sections[0]?.blocks ?? [])
		if (block.kind === 'table' && block.floating && block.floating.relativeFromV !== 'paragraph')
			tables.set(block.id, block.floating);
	if (!column || !storyPage || (!textFrames.size && !tables.size)) return column;
	const before = pageFrames(storyPage, column, { topPx: 0, heightPx: 0 });
	const after = pageFrames(page, column, { topPx: storyTopPx, heightPx: 0 });
	const blocks = column.blocks.map((box) => {
		if (box.kind === 'table' && box.floating) {
			const floating = tables.get(box.blockId);
			if (!floating) return box;
			const point = { ...floating, widthPx: 0, heightPx: 0 };
			const local = placeInFrames(point, before);
			const physical = placeInFrames(point, after);
			return {
				...box,
				xPx: (box.xPx ?? 0) + physical.xPx - local.xPx - page.marginLeftPx,
				yPx: box.yPx + physical.yPx - local.yPx - storyTopPx,
			};
		}
		if (box.kind !== 'paragraph' || !box.floating) return box;
		const anchor = textFrames.get(box.blockId);
		if (!anchor) return box;
		// The frame's own size cancels when taking the difference between aligned positions.
		const point = { ...anchor, widthPx: 0, heightPx: 0 };
		const local = placeInFrames(point, before);
		const physical = placeInFrames(point, after);
		return {
			...box,
			xPx: (box.xPx ?? 0) + physical.xPx - local.xPx - page.marginLeftPx,
			yPx: box.yPx + physical.yPx - local.yPx - storyTopPx,
		};
	});
	return { ...column, blocks };
}

export interface PlacedStory {
	kind: 'header' | 'footer';
	x: number;
	y: number;
	heightPx: number;
	widthPx: number;
	blocks: LayoutBlockBox[];
	source: Block[];
	content: HeaderFooterContent;
	floats: LayoutFloatBox[];
	distancePx: number;
}

/** `blocks` with their page, date and header merge fields showing `values`, or `blocks` unchanged. */
export function fillFields(
	blocks: Block[],
	values: PageFieldContext,
	model: DocumentModel,
): Block[] {
	return mapStoryFields(blocks, (p) => {
		const paragraphValues: PageFieldContext = {
			...values,
			languageOf: (run) =>
				fieldResultLanguage(run, {
					runCatalog: model.characterStyles,
					paragraphCatalog: model.paragraphStyles,
					paragraphStyleId: p.style,
				}),
		};
		let changed = false;
		const source = model.mailMerge ? p.runs : mergeFieldPlaceholders(p.runs);
		if (source !== p.runs) changed = true;
		const runs = source.map((run, index) => {
			if (!run.field) return run;
			// Word often saves a field's last result over several runs (split at a proofing mark or
			// a format change). The recalculated value replaces the whole result once, in its first
			// run, as Word draws it: the rest of that result shows nothing ("Page 1", never "Page 11").
			const continued = continuesFieldResult(source[index - 1], run);
			const text = fieldDisplayText(run, paragraphValues);
			// DATE/TIME are evaluated for the page's time, instead of again during adaptation.
			const name = fieldName(run.field.instr);
			if (name === 'DATE' || name === 'TIME') {
				changed = true;
				const { field: _field, ...plain } = run;
				return { ...plain, text: continued ? '' : text };
			}
			if (text === run.text) return run;
			changed = true;
			return { ...run, text: continued ? '' : text };
		});
		if (p.runs.some((run) => run.fieldChar === 'begin')) {
			for (const span of fieldResultSpans(p.runs, { resultless: true })) {
				if (
					span.locked ||
					span.removed ||
					(!span.resultless && (span.code === undefined || span.runs.length))
				)
					continue;
				const run = runs[span.to];
				if (!run) continue;
				const text = fieldDisplayText({ ...run, field: { instr: span.instr } }, paragraphValues);
				if (!text) continue;
				runs[span.to] = { ...run, text };
				changed = true;
			}
		}
		return changed ? { ...p, runs } : p;
	});
}

/** Resolves stories on demand. Repeat stories without changing field results reuse their layout. */
export function createPageStories(
	document: DocumentModel,
	pages: LayoutPageBox[],
	measurer: TextMeasurer,
	options: LayoutReviewOptions = {},
	note: (message: string) => void = () => {},
	now = options.now ?? new Date(),
) {
	const model = refreshComputedFields(document);
	const numbers = pageNumberValues(model, pages);
	const counts = sectionPageCounts(pages);
	const styleRefs = pageStyleRefs(model, pages);
	const cache = new WeakMap<Block[], Map<string, ReturnType<typeof flowStory>>>();
	const targets = options.refreshPageReferences ? pageReferenceTargets(model, true) : undefined;
	const fillStory = targets?.size
		? pageReferenceLabels(
				model,
				targets,
				{ pages, approximations: [] },
				options.pageReferenceLanguage,
				true,
			).fillStory
		: undefined;
	return (
		index: number,
		page = pages[index],
		pageNumber = numbers[index] ?? index + 1,
	): PlacedStory[] => {
		if (!page) return [];
		const section = model.sections?.[page.sectionIndex];
		const widthPx = Math.max(1, page.widthPx - page.marginLeftPx - page.marginRightPx);
		const sizePage = drawingSizePage(page, pageNumber);
		const values = {
			page: formatNoteNumber(pageNumber, section?.pageNumbering?.format ?? 'decimal'),
			pageNumber,
			numPages: String(pages.length),
			sectionPages: String(counts.get(page.sectionIndex) ?? 1),
			now,
			...(options.clockDefaults && { clockDefaults: options.clockDefaults }),
		};
		const placed: PlacedStory[] = [];
		for (const kind of ['header', 'footer'] as const) {
			const content = headerFooterForPage(model, page, pageNumber, `${kind}s`);
			if (!content) continue;
			const blocks = styleRefs.content(content, index).blocks;
			const referenced = fillStory?.(blocks, section?.pageNumbering?.format) ?? blocks;
			const source = fillFields(referenced, values, model);
			const distance =
				kind === 'header' ? section?.headerDistanceTwips : section?.footerDistanceTwips;
			const distancePx = distance === undefined ? DEFAULT_DISTANCE_PX : distance / 15;
			const footerDistancePx = kind === 'footer' ? distancePx : undefined;
			const sizeKey = `${drawingSizeKey(sizePage)}:${kind}:${distancePx}`;
			let widths = cache.get(source);
			if (!widths) cache.set(source, (widths = new Map()));
			let flow = widths.get(sizeKey);
			if (!flow) {
				flow = flowStory(
					model,
					source,
					widthPx,
					measurer,
					{ ...options, now },
					note,
					sizePage,
					footerDistancePx,
					kind === 'header' ? { topPx: distancePx, pageNumber } : undefined,
				);
				widths.set(sizeKey, flow);
			}
			const y = kind === 'header' ? distancePx : page.heightPx - distancePx - flow.heightPx;
			const column = storyColumn(flow, page, y);
			const { floats: _bodyFloats, ...pageFrame } = page;
			const frame: LayoutPageBox = { ...pageFrame, columns: column ? [column] : [] };
			if (flow.wrappedFooter)
				frame.marginBottomPx = Math.max(sizePage.marginBottomPx, distancePx + flow.heightPx);
			positionFloats(flow.input, [frame], y, undefined, pageNumber);
			shiftPinnedFloats(frame.floats, flow.raisedShifts);
			placed.push({
				kind,
				x: page.marginLeftPx,
				y,
				widthPx,
				heightPx: flow.heightPx,
				blocks: column?.blocks ?? [],
				source,
				content,
				floats: frame.floats ?? [],
				distancePx,
			});
		}
		return placed;
	};
}

/**
 * The text boxes of one of `model`'s stories (its body, or a header or footer's blocks) laid out by
 * the page engine with the document's styles, linked chains included.
 */
export function storyTextBoxLayouts(
	model: DocumentModel,
	story: readonly Block[],
	measurer: TextMeasurer,
	options: LayoutReviewOptions = {},
	note: (message: string) => void = () => {},
): TextBoxLayouts {
	// The box's blocks adapt as a document of their own: the styles, theme and numbering are the
	// document's; its sections, notes and separators are not the box's.
	const {
		sections: _sections,
		footnoteSeparators: _separators,
		footnotes: _footnotes,
		endnotes: _endnotes,
		...base
	} = model;
	const grids = textBoxGrids(model, story);
	return createTextBoxLayouts(
		story,
		(content) => {
			const textBox = { ...base, blocks: content.blocks };
			const input = adaptDocumentModel(textBox, note, options, undefined, undefined, measurer);
			const computed = withComputedFieldRuns(
				input,
				textBox,
				undefined,
				options.now,
				undefined,
				undefined,
				options.clockDefaults,
				true,
			);
			const blocks = computed.sections[0]?.blocks ?? [];
			const grid = grids.get(content);
			return grid ? blocks.map((block) => applyDocumentGrid(block, grid)) : blocks;
		},
		measurer,
		note,
		model.theme,
	);
}

/** A header or footer block whose paragraphs may break at page number fields, in its cells too. */
function breakingAtPageFields(block: LayoutBlock): LayoutBlock {
	if (block.kind === 'paragraph')
		return block.runs.some((run) => run.pageField) ? { ...block, breaksAtPageFields: true } : block;
	if (block.kind !== 'table') return block;
	return {
		...block,
		rows: block.rows.map((row) => ({
			...row,
			cells: row.cells.map((cell) => ({
				...cell,
				...(cell.paragraphs && {
					paragraphs: cell.paragraphs.map((p) => breakingAtPageFields(p) as typeof p),
				}),
				...(cell.blocks && { blocks: cell.blocks.map((b) => breakingAtPageFields(b) as typeof b) }),
			})),
		})),
	};
}
