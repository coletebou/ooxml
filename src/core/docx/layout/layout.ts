import type { DocumentModel } from '../index';
import type { FloatingTablePin } from './flow-floating-table';
import { adaptDocumentModel, type AdaptBlockCache } from './adapter';
import { hasFramedTableRows } from './adapt-table-floating';
import { withComputedFieldRuns } from './computed-field-runs';
import { withFieldCodeRuns } from './field-code-runs';
import { layoutSections } from './page-flow';
import { FLOAT_WRAP_NOTE } from './floats';
import { positionFloats } from './position-floats';
import { settleAroundPinnedWraps, WrapPlaces } from './float-pins';
import { pinRaisedFloats, type RaisedFloatPins } from './raised-float-pins';
import {
	FloatAnchorMigrations,
	fixedPictureReservation,
	boundedAnchorPages,
	applyAnchorReservation,
	anchorReservationPasses,
	isPlainWrapTable,
} from './float-anchor-reservation';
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
import type { LayoutDocumentInput, StoryExclusions } from './input';
import type { LayoutFloatBox, LayoutPageBox, LayoutResult } from './result';
import type { TextMeasurer } from './measure';
import { officeFontLeadingEm } from '../../text/font-metrics/vertical-metrics';
import type { LayoutReviewOptions } from './review-display';
import { reviewDocumentFormatting, reviewFormattingWarnings } from '../review-document-formatting';
import { storyTextBoxLayouts } from './story-flow';
import { createStoryMargins, savedStoryPageCount } from './story-margins';
import { createStoryWrap } from './story-floats';
import { withParagraphCache } from './paragraph-cache';
import { isMemoizedMeasurer, memoizedMeasurer } from './measure-memo';
import {
	fieldPageLookup,
	hasBodyPageFields,
	pageFieldTexts,
	pageReferenceLabels,
	pageReferenceTargets,
} from './page-references';
import type { FieldPageLookup } from '../computed-fields';
export { storyTextBoxLayouts } from './story-flow';

const EMPTY_EXCLUSIONS = new Map<number, Exclusion[]>();

/** The measurer remembering its widths for this call, unless a session already does. */
function callMeasurer(measurer: TextMeasurer): TextMeasurer {
	if (isMemoizedMeasurer(measurer)) return measurer;
	return memoizedMeasurer(
		measurer,
		measurer.handlesGlyphFallback ? { handlesGlyphFallback: true } : {},
	);
}

/**
 * `w:compat/w:noLeading` ("Don't add leading between rows of text"), which Word honours in the
 * compatibility modes before 15: each line is its font's Windows ascent and descent, without the
 * leading Word otherwise adds above them (Times New Roman 12 pt: 13.29 pt rather than 13.80;
 * M-128, mode 11).
 */
function withoutFontLeading(measurer: TextMeasurer): TextMeasurer {
	const lead = (font: Parameters<TextMeasurer['lineHeightOf']>[0]) =>
		officeFontLeadingEm(font.family) * font.sizePx;
	const ascentOf = measurer.ascentOf;
	return {
		get handlesGlyphFallback() {
			return measurer.handlesGlyphFallback === true;
		},
		widthOf: (text, font) => measurer.widthOf(text, font),
		lineHeightOf: (font) => measurer.lineHeightOf(font) - lead(font),
		...(ascentOf ? { ascentOf: (font) => ascentOf.call(measurer, font) - lead(font) } : {}),
		// The ascent Word counts for a list marker's raise loses the leading the same way.
		...(measurer.wordAscentOf
			? { wordAscentOf: (font) => measurer.wordAscentOf!(font) - lead(font) }
			: {}),
		...(measurer.averageCharWidthOf
			? { averageCharWidthOf: (font) => measurer.averageCharWidthOf!(font) }
			: {}),
	};
}

/** Paginates an engine-native `LayoutDocumentInput` (bypasses the DocumentModel adapter). */
export function layoutDocument(input: LayoutDocumentInput, measurer: TextMeasurer): LayoutResult {
	return layoutDocumentWithAnchors(input, measurer);
}

function layoutDocumentWithAnchors(
	input: LayoutDocumentInput,
	measurer: TextMeasurer,
	acceptFixedReservation?: () => void,
	onExact?: () => void,
): LayoutResult {
	const tables = input.sections.some((section) =>
		section.blocks.some(
			(block) => block.kind === 'table' && (block.floating || hasFramedTableRows(block)),
		),
	);
	const hasFloatsOrFrames =
		tables ||
		Boolean(input.storyWrap) ||
		input.sections.some((section) =>
			section.blocks.some(
				(block) =>
					block.kind === 'paragraph' && (Boolean(block.textFrame) || Boolean(block.floats?.length)),
			),
		);
	// Share a per-call WeakMap paragraph cache across float-convergence passes so unaffected
	// paragraphs (and table cells/footnotes) are measured once instead of up to 4 times.
	const activeMeasurer = hasFloatsOrFrames ? withParagraphCache(measurer) : callMeasurer(measurer);
	const pinnedFloatingTables = new Map<string, FloatingTablePin>();
	let sectionEndPages: number[] = [];
	let sectionNotes: string[][] = [];
	let result = layoutSections(
		input,
		activeMeasurer,
		undefined,
		undefined,
		undefined,
		hasFloatsOrFrames ? sectionEndPages : undefined,
		hasFloatsOrFrames ? sectionNotes : undefined,
		pinnedFloatingTables,
	);
	const flowedWraps = new WeakSet<LayoutFloatBox>();
	const pictures = positionFloats(input, result.pages, undefined, flowedWraps);
	const pins: RaisedFloatPins = new Map();
	pinRaisedFloats(result.pages, pins);
	const frames = input.sections.some((section) =>
		section.blocks.some((block) => block.kind === 'paragraph' && block.textFrame),
	);
	if (!pictures && !tables && !frames && !input.storyWrap) {
		onExact?.();
		return result;
	}
	// Wrapped pictures and floating tables take room from the text, which can move their anchors:
	// lay out again around them until their positions settle (usually one extra pass).
	let body = wrapExclusions(result.pages, flowedWraps);
	let story = input.storyWrap?.(result.pages);
	let exclusions = combinedExclusions(result.pages, body, story);
	let exact = !exclusions.size;
	let prevExclusions = EMPTY_EXCLUSIONS;
	let passes =
		acceptFixedReservation && input.sections.length === 1
			? anchorReservationPasses(input.sections[0])
			: 3;
	let settled = false;
	let verifyingLastMigration = false;
	let verifyFloatCycle: ReturnType<typeof verifyResolvedFloatCycle>;
	let beforeReconciliation:
		| { result: LayoutResult; story: StoryExclusions | undefined; firstStalePage: number }
		| undefined;
	let migrations: FloatAnchorMigrations | undefined;
	const places = new WrapPlaces();
	places.observe(result.pages, flowedWraps);
	for (let pass = 0; exclusions.size && pass < passes; pass++) {
		const beforePage = firstChangedExclusionPage(prevExclusions, exclusions);
		places.next(settled);
		const nextEndPages: number[] = [];
		const nextNotes: string[][] = [];
		result = layoutSections(
			input,
			activeMeasurer,
			body,
			story,
			beforePage > 0
				? {
						pages: result.pages,
						sectionEndPages,
						sectionNotes,
						beforePage,
					}
				: undefined,
			nextEndPages,
			nextNotes,
			pinnedFloatingTables,
		);
		sectionEndPages = nextEndPages;
		sectionNotes = nextNotes;
		positionFloats(input, result.pages, undefined, flowedWraps);
		pinRaisedFloats(result.pages, pins);
		places.observe(result.pages, flowedWraps);
		const laidOutBody = body;
		body = wrapExclusions(result.pages, flowedWraps);
		story = input.storyWrap?.(result.pages);
		const next = combinedExclusions(result.pages, body, story);
		migrations?.observe(laidOutBody, body);
		if (acceptFixedReservation) {
			if (fixedPictureReservation(exclusions, next)) {
				acceptFixedReservation();
				break;
			}
			prevExclusions = exclusions;
			exclusions = next;
			continue;
		}
		if (verifyFloatCycle) {
			if (verifyFloatCycle(next)) beforeReconciliation = undefined;
			break;
		}
		if (settled || sameExclusions(next, exclusions)) {
			exact = !!onExact && fixedPictureReservation(exclusions, next);
			beforeReconciliation = undefined;
			break;
		}
		if (verifyingLastMigration) break;
		if (sameExclusions(next, prevExclusions)) {
			if (beforeReconciliation) {
				verifyFloatCycle = verifyResolvedFloatCycle(exclusions, next);
				if (!verifyFloatCycle) break;
			}
			// Alternating between two layouts: lay out once more around both (#699).
			body = unionExclusions(laidOutBody, body);
			passes = pass + 2;
			settled = true;
			prevExclusions = exclusions;
			exclusions = combinedExclusions(result.pages, body, story);
			continue;
		}
		const moved = pass + 1 === passes ? countFloatExclusionsMovedPage(laidOutBody, body) : 0;
		if (moved && !beforeReconciliation) {
			// Retry with the pictures' latest pages, not a union that keeps their old areas.
			// A failed retry must not replace the pre-existing bounded approximation.
			// A reused prefix page can be assigned floats during replay; preserve its page fields.
			beforeReconciliation = {
				result: { ...result, pages: result.pages.map((page) => ({ ...page })) },
				story,
				firstStalePage: firstChangedExclusionPage(exclusions, next),
			};
			passes += FLOAT_PAGE_RECONCILIATION_PASSES;
			if (!acceptFixedReservation && !input.storyWrap && !frames && !tables) {
				migrations = new FloatAnchorMigrations();
				migrations.observe(laidOutBody, body);
			}
		} else if (moved === 1 && verifyResolvedFloatCycle(exclusions, next)) {
			// All but one picture stayed on its page. Spend one last pass only to
			// prove an exact wrap-map match; otherwise restore the original layout.
			verifyingLastMigration = true;
			passes++;
		}
		prevExclusions = exclusions;
		exclusions = next;
	}
	if (beforeReconciliation) {
		const plan = migrations?.plan(input.sections);
		if (plan) {
			const sections = input.sections.map((section, index) =>
				index === plan.section ? applyAnchorReservation(section, plan.paragraph) : section,
			);
			let verified = false;
			const retry = layoutDocumentWithAnchors({ ...input, sections }, activeMeasurer, () => {
				verified = true;
			});
			if (
				verified &&
				boundedAnchorPages(beforeReconciliation.result.pages, retry.pages, plan.firstPage)
			) {
				onExact?.();
				return retry;
			}
		}
		const independent =
			!acceptFixedReservation &&
			!onExact &&
			!tables &&
			!frames &&
			independentSectionRetry(
				input,
				activeMeasurer,
				beforeReconciliation.result,
				beforeReconciliation.firstStalePage,
			);
		if (independent) return independent;
		const pinned = settleAroundPinnedWraps(result, places, flowedWraps, (body, previous) => {
			const next = layoutSections(
				input,
				activeMeasurer,
				body,
				input.storyWrap?.(previous.pages),
				undefined,
				undefined,
				undefined,
				pinnedFloatingTables,
			);
			positionFloats(input, next.pages, undefined, flowedWraps);
			pinRaisedFloats(next.pages, pins);
			return next;
		});
		if (pinned) {
			result = pinned;
			story = input.storyWrap?.(result.pages);
		} else ({ result, story } = beforeReconciliation);
	}
	if (exact) onExact?.();
	const notes =
		pictures || result.pages.some((page) => story?.(result.pages, page).length)
			? [...result.approximations, FLOAT_WRAP_NOTE]
			: result.approximations;
	return { ...result, approximations: [...new Set(notes)] };
}

/** Exhausted global page-array retries can couple otherwise independent page-breaking sections. */
function independentSectionRetry(
	input: LayoutDocumentInput,
	measurer: TextMeasurer,
	baseline: LayoutResult,
	firstStalePage: number,
): LayoutResult | undefined {
	if (
		input.sections.length < 2 ||
		input.storyMargins ||
		input.storyWrap ||
		input.pageNumberValues ||
		input.sections.some(
			(section, index) =>
				(index > 0 && section.break !== 'nextPage') ||
				(section.columns?.count ?? 1) !== 1 ||
				(section.verticalAlign && section.verticalAlign !== 'top') ||
				section.blocks.some((block) =>
					block.kind === 'table'
						? !isPlainWrapTable(block)
						: Boolean(block.footnotes?.length) ||
							block.floats?.some(
								(float) => float.wrap !== 'topAndBottom' || float.relativeFromV !== 'margin',
							),
				),
		)
	)
		return undefined;
	const pages: LayoutPageBox[] = [];
	const notes = new Set<string>();
	let tableSections = 0;
	for (const [sectionIndex, section] of input.sections.entries()) {
		if (section.blocks.some(isPlainWrapTable)) tableSections++;
		let exact = false;
		const part = layoutDocumentWithAnchors(
			{
				sections: [section],
				...(input.oversizedCantSplitRow && { oversizedCantSplitRow: input.oversizedCantSplitRow }),
			},
			measurer,
			undefined,
			() => {
				exact = true;
			},
		);
		if (!exact) return undefined;
		if (input.blankPageBefore?.(pages, sectionIndex)) return undefined;
		for (const page of part.pages)
			pages.push({
				...page,
				index: pages.length,
				sectionIndex,
				...(page.sectionIndices && { sectionIndices: [sectionIndex] }),
				columns: page.columns.map((column) =>
					column.sectionIndex === undefined ? column : { ...column, sectionIndex },
				),
			});
		for (const note of part.approximations) notes.add(note);
	}
	const expected = wrapExclusions(pages);
	const flow = new WeakSet<LayoutFloatBox>();
	positionFloats(input, pages, undefined, flow);
	if (!fixedPictureReservation(expected, wrapExclusions(pages, flow))) return undefined;
	// Independent local convergence adds at most one reservation per section. The old
	// global approximation can underflow by a further page at each boundary. A section
	// with an ordinary table may also lose the page where the table pushes its follower.
	if (
		!boundedAnchorPages(
			baseline.pages,
			pages,
			firstStalePage,
			input.sections.length * 2 + tableSections,
		)
	)
		return undefined;
	return { pages, approximations: [...notes] };
}

function combinedExclusions(
	pages: LayoutPageBox[],
	body: Map<number, Exclusion[]>,
	story: StoryExclusions | undefined,
): Map<number, Exclusion[]> {
	if (!story) return body;
	const combined = new Map<number, Exclusion[]>();
	for (const page of pages) {
		const list = [...(body.get(page.index) ?? []), ...story(pages, page)];
		if (list.length) combined.set(page.index, list);
	}
	return combined;
}

/** Paginates a `docx-core` `DocumentModel` directly: `adaptDocumentModel` + `layoutDocument`. */
export function layoutDocumentModel(
	model: DocumentModel,
	measurer: TextMeasurer,
	options: LayoutReviewOptions = {},
	layout: (input: LayoutDocumentInput, measurer: TextMeasurer) => LayoutResult = layoutDocument,
	adaptCache?: AdaptBlockCache,
): LayoutResult {
	if (model.noLeading && !((model.compatibilityMode ?? 0) >= 15))
		measurer = withoutFontLeading(measurer);
	measurer = callMeasurer(measurer);
	const projected = options.reviewProjected
		? { model, diagnostics: [] }
		: reviewDocumentFormatting(model, options.reviewDisplayMode ?? 'all');
	const now = options.now ?? new Date();
	options = { ...options, now, ...(measurer.ascentOf ? { chartMeasurer: measurer } : {}) };
	const approximations = reviewFormattingWarnings(projected.diagnostics);
	// Computed fields (DOCPROPERTY, AUTONUM, LISTNUM, SYMBOL...) show what the document gives them.
	const note = (message: string) => approximations.push(message);
	const textBoxes = storyTextBoxLayouts(
		projected.model,
		projected.model.blocks,
		measurer,
		options,
		note,
	);
	const document = projected.model;
	const input = adaptDocumentModel(document, note, options, textBoxes, adaptCache, measurer);
	// NUMPAGES in a header or footer starts from the count Word saved, then from pagination's.
	let storyPageCount = savedStoryPageCount(projected.model);
	let references: ReturnType<typeof pageReferenceLabels> | undefined;
	const storyMargins = createStoryMargins(
		projected.model,
		measurer,
		options,
		note,
		() => storyPageCount,
		() => references?.fillStory,
	);
	if (storyMargins) input.storyMargins = storyMargins;
	const storyWrap = createStoryWrap(projected.model, measurer, options, note);
	if (storyWrap) input.storyWrap = storyWrap;
	if (options.oversizedCantSplitRow) input.oversizedCantSplitRow = options.oversizedCantSplitRow;
	let pages: FieldPageLookup | undefined;
	const paginate = () =>
		layout(
			withFieldCodeRuns(
				withComputedFieldRuns(
					input,
					document,
					document.blocks,
					now,
					references?.labels,
					pages,
					options.clockDefaults,
				),
				document,
				options.fieldCodes,
			),
			measurer,
		);
	let result = paginate();
	// A footer measured with another page count than pagination gives can move text.
	for (let pass = 0; storyMargins && pass < 2; pass++) {
		if (storyPageCount === undefined || storyPageCount === result.pages.length) break;
		storyPageCount = result.pages.length;
		result = paginate();
	}
	// PAGE, NUMPAGES and SECTIONPAGES in the body show where pagination put them, as Word's
	// repagination updates them. The first layout drew the saved results; lay out again only when
	// a result differs, since a different result can move text.
	if (hasBodyPageFields(document))
		for (let pass = 0; pass < 2; pass++) {
			const before = pageFieldTexts(document, pages);
			pages = fieldPageLookup(document, result);
			if (before === pageFieldTexts(document, pages)) break;
			result = paginate();
		}
	if (options.refreshPageReferences) {
		const targets = pageReferenceTargets(document);
		let previous: ReadonlyMap<string, string> = new Map();
		// A longer page label can move its target. Repeat only when a target's displayed page changes.
		for (let pass = 0; targets.size && pass < 3; pass++) {
			const next = pageReferenceLabels(document, targets, result, options.pageReferenceLanguage);
			if (
				next.labels.size === previous.size &&
				[...next.labels].every(([name, n]) => previous.get(name) === n)
			)
				break;
			references = next;
			result = paginate();
			previous = next.labels;
		}
	}
	return {
		pages: result.pages,
		approximations: [...new Set([...approximations, ...result.approximations])],
	};
}
