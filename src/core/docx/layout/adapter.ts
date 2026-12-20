import { hasHyphenationPatterns } from '../hyphenation-languages';
import { overridesTableStyleFontSizeAndJustification } from '../compatibility';
import { withAutoTextColor } from './auto-text-color';
import { resolveThemeFontReference } from '../default-theme';
import { applyLineGrid } from './line-grid';
import { applyDocumentGrid } from './document-grid';
import { wrapsText } from './wrap';
import { implicitNormalParagraphStyles, implicitNormalRunStyles } from '../default-styles';
import { scriptLayoutRuns } from './script-fonts';
import type {
	Block,
	ContentControl,
	DocumentModel,
	Paragraph,
	RunFormatting,
	SectionProperties,
	Table,
	TextRun,
	Twips,
} from '../index';
import {
	computeListLabels,
	dateFieldResult,
	displayListLabel,
	type ParagraphListLabel,
	fieldName,
	isFieldLocked,
	resolveParagraphFormatting,
	resolveRunFormatting,
	resolveThemeColorReference,
	twips,
	twipsToPixels,
} from '../index';
import { floatsOf } from './adapt-floats';
import { blankPageBeforeSection, pageNumberValues } from './page-fields';
import { equationObject } from './equation-object';
import { legacyEqFields, overstrikeObject } from './legacy-eq';
import { rubyObject } from './ruby-object';
import type { TextMeasurer } from './measure';
import { standaloneMathAlignment } from '../equation';
import { resolveStyleListIndents } from '../paragraph-styles';
import { listTabClears } from '../list-tab-clears';
import { shapePaint } from './shape-paint';
import type { TextBoxLayouts } from './text-box-layout';
import { DEFAULT_FONT_SIZE_PT, NO_TWIPS, ptToPx } from './units';
import { chartPaint } from './chart-paint-overlay';
import { inkPaint } from './ink-paint';
import { smartArtPaint } from './smartart-paint';
import { drawingPictureShadow } from '../shape-svg';
import { pictureLookPaint } from '../picture-frame-svg';
import { inlinePictureFrame } from '../drawing-transform';
import { pictureBulletSizePt } from '../numbering-picture';
import { listNumberDecoration } from '../numbering-marker-run';
import { layoutTextEffects } from './text-effects';
import { definedProps } from '../defined-props';
import { deepEqual } from '../deep-equal';
import { balancedSpaceWidth } from '../balanced-space-width';
import { contextualStyleId } from '../contextual-spacing';
import { effectiveTextScalePercent } from '../simple-types';
import { kinsokuLanguage } from '../../text/kinsoku';
import { fieldResultLanguage, resolveEastAsiaLanguage } from '../run-language';
import {
	NON_BREAKING_HYPHEN,
	SOFT_HYPHEN,
	symbolOnly,
	symbolSegments,
} from '../special-characters';
import { isLiteralSoftHyphen } from '../literal-soft-hyphens';
import { allCapsText, smallCapsText } from '../caps-display';
import { formFieldDisplayText } from '../form-fields';
import { checkboxRunsWithCodeFormatting, formCheckboxObject } from './form-checkbox';
import {
	embeddedCoverage,
	runsWithEmbeddedFallback,
	runsWithGlyphFallback,
	runInWordFace,
	runsWithWordSymbolFallback,
} from './glyph-fallback';
import { automaticTextColor } from '../../color/contrast';
import { wordHighlightColors } from '../highlight';
import { paragraphMarkRun } from '../paragraph-mark';
import { parseRunProperties } from '../run-properties';
import { first, parseXml } from '../xml';
import { isEmptyParagraph } from '../paragraph-content';
import { isLineHeightSpacing } from './line-metrics';
import { fontOf } from './paragraph-tokens';
import { fitTextRuns } from './fit-text';
import { eastAsianRuns } from './east-asian';
import { adaptTable, border, suppressTableStartSpacing } from './adapt-table';
import { withoutHiddenRows } from './hidden-rows';
import {
	adaptBlockContentControlTags,
	adaptContentControlTags,
} from './adapt-content-control-tags';
import { blockContentControlTags } from './block-content-control-tags';
import type { TableStyleConditionalFormatting } from '../table-model';
import {
	addsParagraphSpacing,
	attachesFootnotesToBodyColumns,
	compatibilityProfile,
	forgetsLastTabAlignment,
	enablesOpenTypeFeatures,
	fitsSpaceAfterAboveNotes,
	honoursLayoutInCell,
	keepsSpaceBeforePageBreak,
	keepsKeepNextParagraphsWhole,
	keepsTabsPastTheMargin,
	keepsWrappingFloatsAboveBottomMargin,
	usesModernFootnoteLayout,
	squeezesJustifiedSpaces,
	squeezesSpacesToHalfAverageWidth,
} from '../compatibility';
import { foldDropCaps } from './adapt-drop-cap';
import { adaptTextFrame, isTextFrame } from './flow-text-frame';
import { groupParagraphBorders, paragraphBox } from './adapt-paragraph-box';
import {
	endnoteGroups,
	endnoteSections,
	endnotesAtSectionEnds,
	noteLabels,
	notesInReferenceOrder,
	paragraphFootnotes,
} from './adapt-notes';
import { inlineRevisionStyle } from '../review-colors';
import { isRunHiddenForReview } from '../review-formatting-display';
import {
	visibleReviewModel,
	visibleReviewParagraph,
	reviewSourceLength,
	type LayoutReviewOptions,
} from './review-display';
import type {
	LayoutBlock,
	LayoutDocumentInput,
	LayoutFloat,
	LayoutParagraph,
	LayoutParagraphBorders,
	LayoutRun,
	LayoutSection,
} from './input';

/** Word's grey behind form fields while "Form field shading" is on. */
const FORM_FIELD_SHADING = '#d9d9d9';
const TABLE_ROW_NOTE =
	'Table rows with an exact height clip content that does not fit; text in them is not shrunk.';
const VERTICAL_MERGE_NOTE =
	'Vertically merged table cells are drawn as one cell, but their text stays in the first row of the merge.';
const DROP_CAP_NOTE =
	'Drop caps are laid out as an enlarged first letter (a raised cap), not as a dropped cap.';
const TEXT_BOX_NOTE =
	'Text boxes whose shape cannot be drawn are shown on the editing surface but not in Print Layout.';
const VML_SHAPE_NOTE = 'A floating VML shape with unsupported geometry was left out.';
const EQUATION_NOTE =
	'Equations that cannot be drawn show a marker in Print Layout instead of the typeset equation.';
const NEXT_COLUMN_NOTE = 'A "next column" section break is laid out as a continuous section break.';

const twipsToPx = twipsToPixels;
/** The room a horizontal line takes above and below its rule: 2.5 pt each side (measured in Word 16). */
const HORIZONTAL_RULE_ROOM_PX = 5 * (4 / 3);
/** Word gives `beforeAutospacing` and `afterAutospacing` 14 pt (measured in spacing-probe.json). */
const HTML_AUTO_SPACING_TWIPS = twips(280);

/** Collects runs inside a w:hyperlink that are also inside a TOC field result (#601). */
function collectTocHyperlinkRuns(blocks: readonly Block[]): WeakSet<TextRun> {
	const result = new WeakSet<TextRun>();
	const stack: { instr: string; inResult: boolean }[] = [];
	const visitBlocks = (list: readonly Block[]) => {
		for (const block of list) {
			if (block.type === 'table') {
				for (const row of block.rows)
					for (const cell of row) visitBlocks(cell.sourceBlocks ?? cell.paragraphs);
				continue;
			}
			for (const run of block.runs) {
				if (run.fieldChar === 'begin') {
					stack.push({ instr: '', inResult: false });
				} else if (run.fieldCode !== undefined) {
					const top = stack.at(-1);
					if (top) top.instr += run.fieldCode;
				} else if (run.fieldChar === 'separate') {
					const top = stack.at(-1);
					if (top) top.inResult = true;
				} else if (run.fieldChar === 'end') {
					stack.pop();
				} else if (run.link) {
					const inToc =
						(run.field !== undefined && fieldName(run.field.instr) === 'TOC') ||
						stack.some((frame) => frame.inResult && fieldName(frame.instr) === 'TOC');
					if (inToc) result.add(run);
				}
			}
		}
	};
	visitBlocks(blocks);
	return result;
}

/** Whether `styleId` names Word's built-in Hyperlink or FollowedHyperlink character style (#601). */
function isBuiltInHyperlinkStyle(
	styleId: string | undefined,
	runCatalog: DocumentModel['characterStyles'] | undefined,
): boolean {
	if (!styleId) return false;
	const def = runCatalog?.styles[styleId];
	if (def?.customStyle) return false;
	const name = (def?.name ?? styleId).toLowerCase();
	return name === 'hyperlink' || name === 'followedhyperlink';
}

/**
 * Joins paragraphs whose paragraph mark is hidden (`w:pPr/w:rPr/w:vanish`) with the following
 * paragraph, and drops empty paragraphs with a hidden mark (#588). A joined paragraph keeps its
 * place in the list numbering but its label is not drawn.
 */
function joinHiddenMarkParagraphs(
	sourceBlocks: readonly Block[],
	layoutBlocks: LayoutBlock[],
): Set<LayoutBlock> {
	const dropped = new Set<LayoutBlock>();
	let head: LayoutParagraph | undefined;
	for (let i = 0; i < sourceBlocks.length; i++) {
		const source = sourceBlocks[i];
		const layout = layoutBlocks[i];
		if (!source || source.type !== 'paragraph' || !layout || layout.kind !== 'paragraph') {
			head = undefined;
			continue;
		}
		const markHidden = Boolean(paragraphMarkRun(source).vanish);
		const hasVisible =
			layout.runs.some((run) => !run.hidden && (run.text || run.object || run.breakAfter)) ||
			Boolean(layout.floats?.length);
		if (head) {
			// Word draws no list label for a paragraph joined to the one before (Word 16).
			head.runs = [...head.runs, ...layout.runs.filter((run) => !run.marker)];
			if (layout.footnotes?.length)
				head.footnotes = [...(head.footnotes ?? []), ...layout.footnotes];
			if (layout.floats?.length) head.floats = [...(head.floats ?? []), ...layout.floats];
			dropped.add(layout);
			if (!markHidden) {
				if (layout.spacingAfterTwips !== undefined)
					head.spacingAfterTwips = layout.spacingAfterTwips;
				else delete head.spacingAfterTwips;
				head = undefined;
			}
			continue;
		}
		if (markHidden) {
			if (!hasVisible) {
				// Word retains the hidden mark's borders on the following shaded paragraph.
				const next = layoutBlocks[i + 1];
				if (layout.borders && next?.kind === 'paragraph' && next.shading) {
					next.borders = { ...next.borders, ...layout.borders };
				}
				dropped.add(layout);
			} else {
				head = { ...layout, runs: [...layout.runs] };
				layoutBlocks[i] = head;
			}
		}
	}
	return dropped;
}

function sectionBreak(
	type: SectionProperties['type'],
	note: (message: string) => void,
): NonNullable<LayoutSection['break']> | undefined {
	if (type === 'nextColumn') {
		note(NEXT_COLUMN_NOTE);
		return 'continuous';
	}
	return type;
}

const HEX_COLOR_RE = /^#[0-9a-f]{6}$/i;

interface AdaptContextFingerprint {
	catalog: DocumentModel['paragraphStyles'];
	runCatalog: DocumentModel['characterStyles'];
	tableStyles: DocumentModel['tableStyles'];
	theme: DocumentModel['theme'];
	fontFallbacks: DocumentModel['fontFallbacks'];
	embeddedFonts: DocumentModel['embeddedFonts'];
	compatibilityKey: string;
	defaultTabStopTwips: DocumentModel['defaultTabStopTwips'];
	formFieldShading: DocumentModel['formFieldShading'];
	overrideTableStyleFontSizeAndJustification: DocumentModel['overrideTableStyleFontSizeAndJustification'];
	autoHyphenation: DocumentModel['autoHyphenation'];
	hyphenationZoneTwips: DocumentModel['hyphenationZoneTwips'];
	consecutiveHyphenLimit: DocumentModel['consecutiveHyphenLimit'];
	doNotHyphenateCaps: DocumentModel['doNotHyphenateCaps'];
	kinsoku: DocumentModel['kinsoku'];
	reviewMode: NonNullable<LayoutReviewOptions['reviewDisplayMode']>;
	fontForGrapheme: LayoutReviewOptions['fontForGrapheme'];
	chartMeasurer: LayoutReviewOptions['chartMeasurer'];
	englishHyphenation: LayoutReviewOptions['englishHyphenation'];
	textMeasurer: TextMeasurer | undefined;
	shortDateFormat: LayoutReviewOptions['shortDateFormat'];
	hasTextBoxes: boolean;
}

interface CachedAdaptedBlock {
	version: number;
	layout: LayoutBlock;
	label: ParagraphListLabel | undefined;
	edges: ReturnType<ReturnType<typeof blockContentControlTags>['get']>;
	betweenBorder: LayoutParagraphBorders['top'] | undefined;
	notes: string[];
}

/** Session-scoped cache preserving `LayoutBlock` identity across edits to untouched `Block`s. */
export interface AdaptBlockCache {
	version: number;
	fingerprint?: AdaptContextFingerprint;
	blocks: WeakMap<Block, CachedAdaptedBlock>;
}

export function createAdaptBlockCache(): AdaptBlockCache {
	return { version: 0, blocks: new WeakMap() };
}

function sameAdaptFingerprint(a: AdaptContextFingerprint, b: AdaptContextFingerprint): boolean {
	return (
		a.catalog === b.catalog &&
		a.runCatalog === b.runCatalog &&
		a.tableStyles === b.tableStyles &&
		a.theme === b.theme &&
		a.fontFallbacks === b.fontFallbacks &&
		a.embeddedFonts === b.embeddedFonts &&
		a.compatibilityKey === b.compatibilityKey &&
		a.defaultTabStopTwips === b.defaultTabStopTwips &&
		a.formFieldShading === b.formFieldShading &&
		a.overrideTableStyleFontSizeAndJustification === b.overrideTableStyleFontSizeAndJustification &&
		a.autoHyphenation === b.autoHyphenation &&
		a.hyphenationZoneTwips === b.hyphenationZoneTwips &&
		a.consecutiveHyphenLimit === b.consecutiveHyphenLimit &&
		a.doNotHyphenateCaps === b.doNotHyphenateCaps &&
		a.kinsoku === b.kinsoku &&
		a.reviewMode === b.reviewMode &&
		a.fontForGrapheme === b.fontForGrapheme &&
		a.chartMeasurer === b.chartMeasurer &&
		a.englishHyphenation === b.englishHyphenation &&
		a.textMeasurer === b.textMeasurer &&
		a.shortDateFormat === b.shortDateFormat &&
		a.hasTextBoxes === b.hasTextBoxes
	);
}

function paragraphIsCacheable(paragraph: Paragraph, hasTextBoxes: boolean): boolean {
	const runs = paragraph.runs;
	for (let i = 0; i < runs.length; i++) {
		const run = runs[i]!;
		if (run.noteReference || run.noteMark) return false;
		if (run.field) {
			const name = fieldName(run.field.instr);
			if (name === 'DATE' || name === 'TIME') return false;
		}
		if (hasTextBoxes && run.image?.shape) return false;
	}
	return true;
}

function tableIsCacheable(
	table: Extract<Block, { type: 'table' }>,
	labels: ReadonlyMap<string, ParagraphListLabel>,
	blockTags: ReadonlyMap<Block, unknown>,
	hasTextBoxes: boolean,
): boolean {
	for (let r = 0; r < table.rows.length; r++) {
		const row = table.rows[r]!;
		for (let c = 0; c < row.length; c++) {
			const cell = row[c]!;
			for (let p = 0; p < cell.paragraphs.length; p++) {
				const para = cell.paragraphs[p]!;
				if (labels.has(para.id) || blockTags.has(para)) return false;
				if (!paragraphIsCacheable(para, hasTextBoxes)) return false;
			}
			if (cell.nestedTables?.length) return false;
		}
	}
	return true;
}

/**
 * Converts a `docx-core` `DocumentModel` into this engine's own input contract. With `textBoxes`,
 * the body's text boxes are laid out by the engine too (`text-box-layout.ts`).
 */
export function adaptDocumentModel(
	model: DocumentModel,
	note: (message: string) => void = () => {},
	options: LayoutReviewOptions = {},
	textBoxes?: TextBoxLayouts,
	sessionCache?: AdaptBlockCache,
	textMeasurer?: TextMeasurer,
): LayoutDocumentInput {
	const reviewMode = options.reviewDisplayMode ?? 'all';
	const visibleModel = visibleReviewModel(model, reviewMode);
	const blockTags = blockContentControlTags([
		model.blocks,
		...(visibleModel.footnotes ?? []).map((note) => note.blocks),
		...(visibleModel.endnotes ?? []).map((note) => note.blocks),
		...Object.values(model.footnoteSeparators ?? {}).map((note) => note.blocks),
	]);
	const catalog =
		model.paragraphStyles ??
		(model.usesImplicitNormalStyle ? implicitNormalParagraphStyles : undefined);
	const runCatalog =
		model.characterStyles ?? (model.usesImplicitNormalStyle ? implicitNormalRunStyles : undefined);
	const compatibility = compatibilityProfile(model);
	const openType = enablesOpenTypeFeatures(model);
	const balancedSpaces = balancedSpaceWidth(
		model.balanceSingleByteDoubleByteWidth,
		model.characterStyles?.usesImplicitRunDefaults ? undefined : model.characterStyles?.docDefaults,
	);
	const addParagraphSpacing = addsParagraphSpacing(compatibility);
	const squeeze = squeezesJustifiedSpaces(compatibility);
	const halfAverageSqueeze = squeezesSpacesToHalfAverageWidth(
		compatibility,
		model.characterSpacingControl,
		runCatalog?.docDefaults,
	);
	const forgetLastTab = forgetsLastTabAlignment(compatibility);
	const tabsPastMargin = keepsTabsPastTheMargin(compatibility);
	const keepSpaceBeforePageBreak = keepsSpaceBeforePageBreak(compatibility);
	const keepNextParagraphsWhole = keepsKeepNextParagraphsWhole(compatibility);
	const keepWrappingFloatsAboveBottomMargin = keepsWrappingFloatsAboveBottomMargin(compatibility);
	const spacingAfterAboveNotes = fitsSpaceAfterAboveNotes(compatibility);
	// MS-DOCX treats an omitted useWord2013TrackBottomHyphenation as true.
	const suppressTrackBottomHyphenation =
		!model.autoHyphenation || model.allowHyphenationAtTrackBottom
			? undefined
			: model.useWord2013TrackBottomHyphenation === false
				? true
				: ('moveLine' as const);
	/** HTML auto spacing is 14 pt when the compatibility option is off; otherwise the twips are used. */
	const autoSpaced = (auto: boolean | undefined, twipsValue: Twips | undefined) =>
		auto && !addParagraphSpacing ? HTML_AUTO_SPACING_TWIPS : twipsValue;
	const noted = new Set<string>();
	let blockNotes: string[] | undefined;
	const reportOnce = (message: string) => {
		if (blockNotes && !blockNotes.includes(message)) blockNotes.push(message);
		if (!noted.has(message)) {
			noted.add(message);
			note(message);
		}
	};
	const hasTextBoxes = Boolean(textBoxes);
	let cacheVersion = -1;
	if (sessionCache) {
		const fingerprint: AdaptContextFingerprint = {
			catalog,
			runCatalog,
			tableStyles: model.tableStyles,
			theme: model.theme,
			fontFallbacks: model.fontFallbacks,
			embeddedFonts: model.embeddedFonts,
			compatibilityKey: `${addParagraphSpacing ? 1 : 0}${squeeze ? 1 : 0}${halfAverageSqueeze ? 1 : 0}${keepSpaceBeforePageBreak ? 1 : 0}${keepWrappingFloatsAboveBottomMargin ? 1 : 0}${compatibility.doNotExpandShiftReturn ? 1 : 0}${forgetLastTab ? 1 : 0}${honoursLayoutInCell(compatibility) ? 1 : 0}${model.doNotBreakWrappedTables ? 1 : 0}${openType ? 1 : 0}${model.usesImplicitNormalStyle ? 1 : 0}${model.compatibilityMode ?? ''}${balancedSpaces ?? ''}`,
			defaultTabStopTwips: model.defaultTabStopTwips,
			formFieldShading: model.formFieldShading,
			overrideTableStyleFontSizeAndJustification: model.overrideTableStyleFontSizeAndJustification,
			autoHyphenation: model.autoHyphenation,
			hyphenationZoneTwips: model.hyphenationZoneTwips,
			consecutiveHyphenLimit: model.consecutiveHyphenLimit,
			doNotHyphenateCaps: model.doNotHyphenateCaps,
			kinsoku: model.kinsoku,
			reviewMode,
			fontForGrapheme: options.fontForGrapheme,
			chartMeasurer: options.chartMeasurer,
			englishHyphenation: options.englishHyphenation,
			textMeasurer,
			shortDateFormat: options.shortDateFormat,
			hasTextBoxes,
		};
		if (!sessionCache.fingerprint || !sameAdaptFingerprint(sessionCache.fingerprint, fingerprint)) {
			sessionCache.version++;
			sessionCache.fingerprint = fingerprint;
		}
		cacheVersion = sessionCache.version;
	}

	const now = options.now ?? new Date();
	const theme = model.theme;
	const tocHyperlinkRuns = collectTocHyperlinkRuns(visibleModel.blocks);
	/** Effective run formatting: document defaults, paragraph and character styles, theme fonts. */
	function effective(
		run: TextRun,
		paragraphStyleId: string | undefined,
		tableStyleRun?: RunFormatting,
		dropHyperlinkStyle = false,
	) {
		const resolvedRun =
			dropHyperlinkStyle && isBuiltInHyperlinkStyle(run.style, runCatalog)
				? (({ style: _dropped, ...rest }) => rest)(run)
				: run;
		const formatting = resolveRunFormatting(resolvedRun, {
			runCatalog,
			paragraphCatalog: catalog,
			paragraphStyleId,
			...(tableStyleRun && { tableStyleRun }),
			overrideTableStyleFontSizeAndJustification:
				overridesTableStyleFontSizeAndJustification(model),
		});
		if (!openType && formatting.ligatures !== undefined) formatting.ligatures = 'none';
		else if (openType && model.usesImplicitNormalStyle && formatting.ligatures === undefined)
			formatting.ligatures = 'standardContextual';
		// Word draws a symbol (`w:sym`) in its own font, whatever the run's font is.
		const latin =
			resolveThemeFontReference(
				theme,
				formatting.fontTheme?.ascii ?? formatting.fontTheme?.hAnsi,
				'ascii',
			) ?? formatting.fontFamily;
		const family =
			(symbolOnly(run) && run.symbol?.font) ||
			(formatting.forceComplexScript
				? resolveThemeFontReference(theme, formatting.fontTheme?.cs, 'cs') ||
					formatting.fontFamilyComplexScript ||
					latin
				: latin);
		const color =
			(formatting.colorTheme && theme
				? resolveThemeColorReference(formatting.colorTheme, theme)
				: undefined) ?? (formatting.color === 'auto' ? undefined : formatting.color);
		return { formatting, family, color };
	}
	const noteLabel = noteLabels(visibleModel);
	function adaptRunWithFormatting(
		run: TextRun,
		paragraphStyleId: string | undefined,
		markLabel?: string,
		tableStyleRun?: RunFormatting,
		dropHyperlinkStyle = false,
	): { adapted: LayoutRun; formatting: RunFormatting | undefined } {
		const name = run.field ? fieldName(run.field.instr) : '';
		// SET assigns a bookmark; even a saved result occupies no space in Word's layout. Nor does
		// the saved result of a field without a code, which Word does not print.
		if (
			name === 'SET' ||
			(run.field !== undefined && !run.field.simple && !name) ||
			isRunHiddenForReview(run, reviewMode)
		)
			return {
				adapted: { text: run.text, hidden: true, sourceLength: reviewSourceLength(run) },
				formatting: undefined,
			};
		const { formatting, family, color } = effective(
			run,
			paragraphStyleId,
			tableStyleRun,
			dropHyperlinkStyle,
		);
		const reviewStyle = reviewMode === 'all' ? inlineRevisionStyle(run.revision) : undefined;
		const complex = formatting.forceComplexScript;
		const size = complex
			? (formatting.fontSizeComplexScript ?? formatting.fontSize)
			: formatting.fontSize;
		const shading =
			(formatting.shadingThemeFill && theme
				? resolveThemeColorReference(formatting.shadingThemeFill, theme)
				: undefined) ?? formatting.shadingFill;
		const ink = color ?? (shading && automaticTextColor(shading));
		const textBorder = border(formatting.textBorder, theme, true);
		const scale = effectiveTextScalePercent(formatting.textScalePercent);
		const equation = run.equation
			? equationObject(
					run.equation.omml,
					ptToPx(size ?? DEFAULT_FONT_SIZE_PT),
					Boolean(run.equation.display),
					ink,
				)
			: undefined;
		if (run.equation && !equation) reportOnce(EQUATION_NOTE);
		// Note references and a note's own number mark show the note's number, raised.
		const noteText = run.noteReference
			? (run.noteReference.customMark ?? noteLabel(run.noteReference.kind, run.noteReference.id))
			: run.noteMark
				? (markLabel ?? '')
				: undefined;
		// A legacy check box or drop-down draws its value on its begin marker; Word shades form fields.
		const formText = formFieldDisplayText(run);
		const checkbox = !formatting.vanish
			? formCheckboxObject(
					run,
					size ?? DEFAULT_FONT_SIZE_PT,
					// Measured in Word's mode 15 with Latin runs. Keep legacy/complex script layout.
					compatibility.generation === 'modern' && !complex,
				)
			: undefined;
		const shaded =
			model.formFieldShading !== false && (formText !== undefined || name === 'FORMTEXT');
		const highlight = formatting.highlight;
		const background =
			highlight && highlight !== 'none'
				? wordHighlightColors[highlight]
				: shaded
					? FORM_FIELD_SHADING
					: shading;
		let softHyphen = 0;
		// DATE and TIME update when Word paginates for display or printing.
		const text =
			noteText ??
			formText ??
			(run.field && !isFieldLocked(run) && (name === 'DATE' || name === 'TIME')
				? dateFieldResult(
						name,
						run.field.instr,
						now,
						fieldResultLanguage(
							run,
							{ runCatalog, paragraphCatalog: catalog, paragraphStyleId },
							formatting,
						),
						options.clockDefaults,
					)
				: run.equation
					? equation
						? ''
						: '[Equation]'
					: run.literalSoftHyphens
						? run.text.replaceAll(SOFT_HYPHEN, (hyphen) =>
								isLiteralSoftHyphen(run, softHyphen++) ? NON_BREAKING_HYPHEN : hyphen,
							)
						: run.text);
		const script =
			formatting.verticalAlign === 'superscript' ||
			(noteText !== undefined &&
				run.noteReference?.customMark === undefined &&
				formatting.verticalAlign === undefined)
				? 'super'
				: formatting.verticalAlign === 'subscript'
					? 'sub'
					: undefined;
		const image = run.image;
		// A text box is drawn through its frame; one whose geometry cannot be drawn is not.
		if (image?.unsupported === 'Text box' && !image.shape) reportOnce(TEXT_BOX_NOTE);
		if (image?.vmlFloat && image.unsupported === 'Legacy VML drawing') reportOnce(VML_SHAPE_NOTE);
		const rule = image?.horizontalRule;
		const pictureFrame = image && !image.anchored ? inlinePictureFrame(image) : undefined;
		const object =
			equation ??
			checkbox ??
			(rule
				? {
						partName: '',
						contentType: '',
						widthPx: 0,
						heightPx: rule.heightPx + HORIZONTAL_RULE_ROOM_PX,
						rule: {
							heightPx: rule.heightPx,
							color: rule.color,
							fraction: rule.fraction,
							shaded: rule.shaded,
						},
					}
				: undefined) ??
			(run.noteSeparator
				? {
						partName: '',
						contentType: '',
						widthPx: 192,
						heightPx: 1,
						noteSeparator: run.noteSeparator,
					}
				: // A picture watermark floats behind the page text and takes no room in the header.
					image && !image.anchored && !image.watermark && !image.pictureWatermark
					? {
							partName: image.partName,
							...(image.pictureFill ? { pictureFill: image.pictureFill } : {}),
							...(image.altText ? { altText: image.altText } : {}),
							...(image.transform ? { transform: image.transform } : {}),
							...(pictureFrame ? { inlinePictureFrame: pictureFrame } : {}),
							...(() => {
								const shadow = drawingPictureShadow(image, theme);
								return shadow ? { shadow } : {};
							})(),
							...pictureLookPaint(image, theme),
							contentType: image.contentType,
							widthPx: image.widthPx,
							heightPx: image.heightPx,
							...(image.inlineEffectExtentPx
								? { inlineEffectExtentPx: image.inlineEffectExtentPx }
								: {}),
							...chartPaint(
								image,
								theme,
								textBoxes,
								options.shortDateFormat,
								options.chartMeasurer,
							),
							...(image.shape
								? shapePaint(
										image,
										theme,
										textBoxes,
										undefined,
										options.shortDateFormat,
										options.chartMeasurer,
									)
								: {}),
							...smartArtPaint(
								image,
								theme,
								textBoxes,
								options.shortDateFormat,
								options.chartMeasurer,
							),
							...inkPaint(image),
						}
					: undefined);
		const adapted: LayoutRun = {
			sourceLength: reviewSourceLength(run),
			...(run.revisionSessionId ? { revisionSessionId: run.revisionSessionId } : {}),
			...(run.formattingSessionId ? { formattingSessionId: run.formattingSessionId } : {}),
			// Hidden text (`w:vanish`) takes no space when printed, as in Word by default.
			text:
				image || checkbox || formatting.vanish
					? ''
					: formatting.caps
						? allCapsText(text, formatting.language)
						: formatting.smallCaps
							? smallCapsText(text, formatting.language)
							: text,
		};
		if (model.autoHyphenation && !hasHyphenationPatterns(formatting.language)) {
			adapted.suppressAutoHyphens = true;
		}
		if (name === 'MERGEFIELD' || name === 'ADDRESSBLOCK' || name === 'GREETINGLINE')
			adapted.mergeField = true;
		if (name === 'PAGE' || name === 'NUMPAGES' || name === 'SECTIONPAGES') adapted.pageField = true;
		if (run.noteReference?.kind === 'footnote') adapted.footnoteReferenceId = run.noteReference.id;
		// A picture in hidden text is not drawn and takes no room either.
		if (object && !(image && formatting.vanish)) adapted.object = object;
		const bold = complex ? (formatting.boldComplexScript ?? false) : formatting.bold;
		if (bold !== undefined) adapted.bold = bold;
		const italic = complex ? (formatting.italicComplexScript ?? false) : formatting.italic;
		if (italic !== undefined) adapted.italic = italic;
		if (family !== undefined) adapted.fontFamily = family;
		if (size !== undefined) adapted.fontSizePt = size;
		if (
			options.includeLineEndMarks &&
			formatting.fontSizeComplexScript !== undefined &&
			adapted.text.includes('\n')
		)
			adapted.lineBreakFontSizeComplexScriptPt = formatting.fontSizeComplexScript;
		if (scale !== 100) adapted.textScalePercent = scale;
		if (formatting.fitText) adapted.fitText = { ...formatting.fitText };
		if (formatting.emphasis) adapted.emphasis = formatting.emphasis;
		if (formatting.eastAsianLayout) adapted.eastAsianLayout = { ...formatting.eastAsianLayout };
		if (formatting.ligatures !== undefined) adapted.ligatures = formatting.ligatures;
		if (openType && formatting.numSpacing !== undefined) adapted.numSpacing = formatting.numSpacing;
		if (openType && formatting.numForm !== undefined) adapted.numForm = formatting.numForm;
		if (formatting.textShadow !== undefined) adapted.textShadow = formatting.textShadow;
		if (formatting.textGlow !== undefined) adapted.textGlow = formatting.textGlow;
		if (formatting.textReflection !== undefined) adapted.textReflection = formatting.textReflection;
		if (formatting.textScene3d !== undefined) adapted.textScene3d = formatting.textScene3d;
		const effects = layoutTextEffects(formatting);
		if (effects) adapted.textEffects = effects;
		if (formatting.caps) adapted.capsLanguage = formatting.language ?? '';
		if (model.autoHyphenation && formatting.language) adapted.language = formatting.language;
		const { revisionSessionId, formattingSessionId } = run;
		const revision = run.revision?.kind;
		const textRevision =
			revision === 'insert' ||
			revision === 'delete' ||
			revision === 'moveFrom' ||
			revision === 'moveTo'
				? revision
				: undefined;
		if (
			revisionSessionId ||
			formattingSessionId ||
			formatting.language ||
			formatting.noProof ||
			textRevision ||
			highlight ||
			shading
		) {
			adapted.textRunProperties = [
				revisionSessionId,
				formattingSessionId,
				formatting.language,
				formatting.noProof ? '1' : '',
				textRevision,
				highlight,
				shading,
			].join('\0');
		}
		if (!formatting.caps && formatting.smallCaps !== undefined)
			adapted.smallCaps = formatting.smallCaps;
		if (background !== undefined) adapted.background = background;
		if (formatting.characterSpacingTwips !== undefined)
			adapted.characterSpacingPx = formatting.characterSpacingTwips / 15;
		if (formatting.snapToGrid === false) adapted.snapToGrid = false;
		adapted.kerningThresholdPt = (formatting.kerningHalfPoints ?? 0) / 2;
		if (formatting.positionHalfPoints !== undefined)
			adapted.positionPx = (formatting.positionHalfPoints * 2) / 3;
		if (ink && HEX_COLOR_RE.test(ink)) adapted.color = ink;
		if (textBorder) {
			adapted.textBorder = {
				...textBorder,
				spacePx: ptToPx(formatting.textBorder?.spacePoints ?? 0),
			};
		}
		if (reviewStyle) adapted.reviewStyle = reviewStyle;
		if (run.positionalTab) adapted.positionalTab = run.positionalTab;
		if (formatting.underline) {
			adapted.underline = true;
			const underlineColor =
				(formatting.underlineColorTheme && model.theme
					? resolveThemeColorReference(formatting.underlineColorTheme, model.theme)
					: undefined) ?? formatting.underlineColor;
			if (underlineColor && HEX_COLOR_RE.test(underlineColor))
				adapted.underlineColor = underlineColor;
		}
		if (formatting.strike || formatting.doubleStrike) adapted.strike = true;
		if (formatting.doubleStrike && !formatting.strike) adapted.doubleStrike = true;
		if (run.break) adapted.breakAfter = run.break;
		if (script) adapted.script = script;
		if (run.bidiControls?.length) adapted.bidiControls = run.bidiControls;
		if (run.rtl) adapted.rtl = true;
		const eastAsiaLang = resolveEastAsiaLanguage(run, {
			runCatalog,
			paragraphCatalog: catalog,
			paragraphStyleId,
		});
		if (eastAsiaLang) {
			const kl = kinsokuLanguage(eastAsiaLang);
			if (kl !== undefined) adapted.kinsokuLanguage = kl;
		}
		return { adapted, formatting };
	}
	const labels = computeListLabels(model);
	// The footnotes are one story and the endnotes another: their lists count on from note to note
	// in reference order, apart from the body's.
	for (const kind of ['footnote', 'endnote'] as const) {
		const blocks = notesInReferenceOrder(visibleModel, kind).flatMap((note) => note.blocks);
		if (blocks.length)
			for (const [id, label] of computeListLabels({ ...model, blocks })) labels.set(id, label);
	}
	/** The list level's formatting overrides the paragraph's text or mark. */
	function labelRun(
		label: ParagraphListLabel,
		base: LayoutRun,
		mark: RunFormatting | undefined,
	): LayoutRun {
		const marker = label.markerFormat;
		const decoration = listNumberDecoration(mark ?? {}, marker);
		const suffix = label.suffix === 'tab' ? '\t' : label.suffix === 'space' ? ' ' : '';
		const markerFont = marker?.fontFamily ?? base.fontFamily;
		const keepSymbolCode = Boolean(
			markerFont && options.hasSymbolFont?.(markerFont) && /^[\uF000-\uF0FF]+$/.test(label.text),
		);
		const displayed = keepSymbolCode ? label.text : displayListLabel(label.text, markerFont);
		const shown = decoration.caps ? allCapsText(displayed, mark?.language) : displayed;
		const picture = label.picture
			? pictureBulletSizePt(
					label.picture,
					marker?.fontSizeHalfPoints
						? marker.fontSizeHalfPoints / 2
						: (base.fontSizePt ?? DEFAULT_FONT_SIZE_PT),
				)
			: undefined;
		const pictureWidthPx = picture ? (picture.widthPt * 4) / 3 : undefined;
		return {
			text: `${shown}${suffix}`,
			synthetic: true,
			marker: {
				length: shown.length,
				...(label.bullet ? { bullet: true } : {}),
				alignment: label.alignment ?? 'left',
				...(picture && label.picture
					? {
							widthPx: pictureWidthPx!,
							picture: {
								partName: label.picture.partName,
								contentType: label.picture.contentType,
								widthPx: pictureWidthPx!,
								heightPx: (picture.heightPt * 4) / 3,
							},
						}
					: {}),
				...(label.legacy && label.suffix === 'tab'
					? {
							legacy: {
								indentPx: twipsToPx(label.legacy.indentTwips ?? NO_TWIPS),
								spacePx: twipsToPx(label.legacy.spaceTwips ?? NO_TWIPS),
							},
						}
					: {}),
			},
			...definedProps({
				bold: marker?.bold ?? base.bold,
				italic: marker?.italic ?? base.italic,
				fontFamily: markerFont,
				fontSizePt: marker?.fontSizeHalfPoints ? marker.fontSizeHalfPoints / 2 : base.fontSizePt,
				textScene3d: marker?.textScene3d ?? base.textScene3d,
				// The number's figures follow the level's w14:numSpacing and w14:numForm, else the mark's.
				numSpacing: (openType && marker?.numSpacing) || base.numSpacing,
				numForm: (openType && marker?.numForm) || base.numForm,
			}),
			...(marker?.color || base.color ? { color: marker?.color ?? base.color! } : {}),
			...(decoration.underline ? { underline: true } : {}),
			...(decoration.strike || decoration.doubleStrike ? { strike: true } : {}),
			...(decoration.doubleStrike && !decoration.strike ? { doubleStrike: true as const } : {}),
			...(decoration.highlight ? { background: wordHighlightColors[decoration.highlight] } : {}),
			...(base.textEffects ? { textEffects: base.textEffects } : {}),
		};
	}
	const endFormatting = new Map<string, RunFormatting>();
	function changesControlEnd(control: ContentControl, inherited: RunFormatting): boolean {
		const xml = control.endSourceXml;
		if (!xml) return false;
		let formatting = endFormatting.get(xml);
		if (!formatting) {
			try {
				formatting = parseRunProperties(first(parseXml(xml).documentElement, 'rPr'));
			} catch {
				formatting = {};
			}
			endFormatting.set(xml, formatting);
		}
		return (Object.keys(formatting) as (keyof RunFormatting)[]).some((key) => {
			const value = formatting[key];
			const prior = inherited[key] ?? (typeof value === 'boolean' ? false : undefined);
			return JSON.stringify(value) !== JSON.stringify(prior);
		});
	}
	const betweenBorders = new Map<LayoutParagraph, LayoutParagraphBorders['top']>();
	const withoutScript = ({ script: _script, ...run }: LayoutRun): LayoutRun => run;
	function withFontFallback(run: LayoutRun): LayoutRun {
		const fallback = run.fontFamily && model.fontFallbacks?.get(run.fontFamily.toLowerCase());
		return fallback ? { ...run, fontFallback: fallback } : run;
	}
	const embedded = embeddedCoverage(model.embeddedFonts);
	const embeddedFamilies = new Set(
		(model.embeddedFonts ?? []).map((font) => font.family.trim().toLowerCase()),
	);
	/** `run` split by the face that draws each of its characters. */
	function glyphRuns(run: LayoutRun): LayoutRun[] {
		const face = runInWordFace(withFontFallback(run), embeddedFamilies);
		return runsWithEmbeddedFallback(face, embedded)
			.flatMap((item) => runsWithWordSymbolFallback(item, embedded))
			.flatMap((item) => runsWithGlyphFallback(item, options.fontForGrapheme));
	}
	function adaptParagraph(
		paragraph: Paragraph,
		markLabel?: string,
		tableStyle?: TableStyleConditionalFormatting,
		suppressAutoBefore = false,
	): LayoutParagraph {
		const resolved =
			catalog || tableStyle?.paragraph
				? resolveParagraphFormatting(
						paragraph,
						catalog,
						tableStyle?.paragraph,
						overridesTableStyleFontSizeAndJustification(model),
					)
				: paragraph;
		const tableStyleRun = tableStyle?.run;
		const label = labels.get(paragraph.id);
		// Numbering level indents apply unless the paragraph or its style sets its own. A paragraph
		// numbered directly (`w:numPr`) takes the level's indents over its style's (Word draws the
		// text of a List Paragraph at the level's indent, not the style's 720 twips): only the
		// paragraph's own indents beat the level.
		const levelWins = Boolean(label && paragraph.numbering);
		const styleListIndents =
			label && !levelWins && catalog ? resolveStyleListIndents(paragraph, catalog) : undefined;
		const indents = levelWins ? paragraph : (styleListIndents ?? resolved);
		const labelTabTwips =
			label?.tabStopTwips !== undefined &&
			!listTabClears(paragraph, catalog, levelWins).has(label.tabStopTwips)
				? label.tabStopTwips
				: undefined;
		const ownFirstLine = indents.firstLineTwips !== undefined || indents.hangingTwips !== undefined;
		const mathAlignment = standaloneMathAlignment(paragraph.runs, model.mathDisplayAlignment);
		const eqFields = paragraph.runs.some((run) => run.fieldChar === 'begin')
			? legacyEqFields(paragraph.runs, reviewMode)
			: undefined;
		const checkboxRuns = paragraph.runs.some((run) => run.formField?.kind === 'checkbox')
			? checkboxRunsWithCodeFormatting(paragraph.runs)
			: undefined;
		function adaptOperand(run: TextRun): LayoutRun[] {
			const { adapted, formatting } = adaptRunWithFormatting(
				run,
				paragraph.style,
				markLabel,
				tableStyleRun,
			);
			return (formatting ? scriptLayoutRuns(adapted, formatting, theme) : [adapted]).flatMap(
				glyphRuns,
			);
		}
		// A symbol that shares its run with text is drawn in its own font, the text in the run's.
		const runs = adaptContentControlTags(
			paragraph.runs,
			(run) => {
				const field = eqFields?.get(run);
				if (field && !isRunHiddenForReview(run, reviewMode)) {
					if ('math' in field)
						return [
							adaptRunWithFormatting(field.math, paragraph.style, markLabel, tableStyleRun).adapted,
						];
					const object = textMeasurer && overstrikeObject(field, adaptOperand, textMeasurer);
					if (object) return [{ text: '', sourceLength: 1, object }];
				}
				const dropHyperlinkStyle = tocHyperlinkRuns.has(run);
				return symbolSegments(checkboxRuns?.get(run) ?? run).flatMap((segment) => {
					const math = segment.equation;
					const { adapted, formatting } = adaptRunWithFormatting(
						math && mathAlignment && !math.display
							? { ...segment, equation: { ...math, display: true } }
							: segment,
						paragraph.style,
						markLabel,
						tableStyleRun,
						dropHyperlinkStyle,
					);
					if (segment.ruby && formatting && !formatting.vanish) {
						const object =
							textMeasurer &&
							rubyObject(
								segment.ruby,
								formatting.fontSize ?? DEFAULT_FONT_SIZE_PT,
								adaptOperand,
								textMeasurer,
							);
						if (object) adapted.object = object;
						else adapted.text = segment.ruby.base;
						return [adapted];
					}
					// Fields, note markers and symbol codes have their own display/source rules.
					if (
						!formatting ||
						segment.field ||
						segment.noteReference ||
						segment.noteMark ||
						symbolOnly(segment)
					)
						return [adapted];
					return scriptLayoutRuns(adapted, formatting, theme);
				});
			},
			(control) =>
				changesControlEnd(
					control,
					effective({ text: '' }, paragraph.style, tableStyleRun).formatting,
				),
		);
		const visible = visibleReviewParagraph(paragraph, reviewMode);
		const footnotes =
			markLabel === undefined
				? paragraphFootnotes(visible, visibleModel, noteLabel, adaptFootnoteBlock)
				: [];
		const { betweenBorder, ...box } = paragraphBox(resolved, model.theme);
		const edges = blockTags.get(paragraph);
		const taggedRuns = edges ? adaptBlockContentControlTags(runs, edges) : runs;
		let markFormatting: ReturnType<typeof adaptRunWithFormatting> | undefined;
		const markStyle = () =>
			(markFormatting ??= adaptRunWithFormatting(
				paragraphMarkRun(paragraph),
				paragraph.style,
				undefined,
				tableStyleRun,
			));
		const markRun = () => markStyle().adapted;
		const hasText = runs.some(
			(run) => !run.hidden && (run.object || !isLineHeightSpacing(run.text)),
		);
		const hasLineBreak =
			hasText && runs.some((run) => !run.hidden && (run.breakAfter || run.text.includes('\n')));
		const mark = !hasText || hasLineBreak ? markRun() : undefined;
		// Spaces or tabs that wrap past the text leave a last line as tall as the paragraph mark,
		// whatever their own size (Word 16).
		const lastVisibleRun = !mark
			? runs.filter((run) => !run.hidden && (run.object || run.text)).at(-1)
			: undefined;
		const trailingCharacter = !lastVisibleRun?.object && lastVisibleRun?.text.at(-1);
		const blankEnd = trailingCharacter && isLineHeightSpacing(trailingCharacter);
		// Before mode 15, a picture alone on its line takes the paragraph mark's font for leading.
		const legacyPictureLeading =
			compatibility.generation !== 'modern' &&
			runs.some((run) => run.object?.contentType.startsWith('image/') && !run.object.chart);
		// Word formats the number with the paragraph mark (`w:pPr/w:rPr`, the style, the defaults),
		// never with the first run of the text.
		// Word draws no number for a list paragraph that holds only a page break, at the foot of
		// the page it leaves or on the next (R-saut-numerote: cases A to D; M-97's « 1. »).
		// Every run counts in the anchors' source offsets, as in the lines; hidden ones float nothing.
		const anchored = floatsOf(
			paragraph,
			model.theme,
			textBoxes,
			honoursLayoutInCell(compatibility),
			(run) =>
				isRunHiddenForReview(run, reviewMode) ||
				effective(run, paragraph.style).formatting.vanish === true,
			options.chartMeasurer,
			options.shortDateFormat,
			reviewMode === 'all' ? (run) => inlineRevisionStyle(run.revision) : undefined,
		);
		const breakOnly = isPageBreakOnly(runs) && !anchored.floats?.length;
		const marker =
			label && !breakOnly ? labelRun(label, mark ?? markRun(), markStyle().formatting) : undefined;
		const paragraphMarkFont = options.includeLineEndMarks
			? fontOf(withFontFallback(markRun()))
			: undefined;
		if (paragraphMarkFont && resolved.direction === 'rtl') {
			const size = markStyle().formatting?.fontSizeComplexScript;
			if (size !== undefined) paragraphMarkFont.sizePx = ptToPx(size);
		}
		const adapted: LayoutParagraph = {
			kind: 'paragraph',
			id: paragraph.id,
			...(!squeeze ? { squeezeJustifiedSpaces: false as const } : {}),
			...(halfAverageSqueeze ? { squeezeSpacesToHalfAverage: true as const } : {}),
			...(compatibility.generation === 'modern' ? { usePictureRunFontForLeading: true } : {}),
			...(resolved.snapToGrid === false ? { snapToGrid: false as const } : {}),
			...(forgetLastTab ? { forgetLastTabAlignment: true } : {}),
			...(balancedSpaces !== undefined ? { balancedSpaces } : {}),
			...(tabsPastMargin ? { tabsPastMarginStayOnLine: true as const } : {}),
			// Measured in Word 16: distributed paragraphs still expand lines ending in a soft break.
			...(compatibility.doNotExpandShiftReturn && resolved.justification !== 'distribute'
				? { doNotExpandShiftReturn: true }
				: {}),
			runs: eastAsianRuns(
				fitTextRuns(
					(marker ? [marker, ...taggedRuns] : taggedRuns).flatMap(glyphRuns),
					textMeasurer,
				),
				textMeasurer,
				resolved.direction === 'rtl',
			),
			...(footnotes.length ? { footnotes } : {}),
			...box,
			...(resolved.tabStops?.length || labelTabTwips !== undefined
				? {
						tabStops: [
							...(resolved.tabStops ?? []).map((stop) => ({
								posPx: twipsToPx(stop.posTwips),
								align: stop.align,
								...(stop.leader ? { leader: stop.leader } : {}),
							})),
							...(labelTabTwips !== undefined
								? [{ posPx: twipsToPx(labelTabTwips), align: 'left' as const }]
								: []),
						].sort((a, b) => a.posPx - b.posPx),
					}
				: {}),
			...anchored,
			...definedProps({
				defaultTabStopPx:
					model.defaultTabStopTwips !== undefined
						? twipsToPx(model.defaultTabStopTwips)
						: undefined,
				// A superscript or subscript mark makes its line as tall as its unscaled size, as a
				// script run does (M-123: an empty superscript paragraph in Arial 12 is 13.8 pt).
				emptyLineFont:
					mark || legacyPictureLeading
						? fontOf(withFontFallback(withoutScript(mark ?? markRun())))
						: undefined,
				emptyLineShadow: mark?.textShadow,
				paragraphMarkFont,
				blankLastLineFont: blankEnd ? fontOf(withFontFallback(markRun())) : undefined,
				align:
					paragraph.runs.find((run) => run.image?.horizontalRule)?.image?.horizontalRule?.align ??
					mathAlignment ??
					resolved.align,
				direction: resolved.direction,
				spacingBeforeTwips:
					suppressAutoBefore && resolved.spacingBeforeAuto && !addParagraphSpacing
						? twips(0)
						: autoSpaced(resolved.spacingBeforeAuto, resolved.spacingBeforeTwips),
				spacingAfterTwips: autoSpaced(resolved.spacingAfterAuto, resolved.spacingAfterTwips),
				lineSpacingTwips: resolved.lineSpacingTwips,
				lineSpacingRule: resolved.lineSpacingRule,
				indentLeftTwips:
					indents.indentLeftTwips ?? label?.indentLeftTwips ?? resolved.indentLeftTwips,
				indentRightTwips: resolved.indentRightTwips,
				indentStartTwips:
					styleListIndents && label?.indentLeftTwips !== undefined
						? styleListIndents.indentStartTwips
						: resolved.indentStartTwips,
				indentEndTwips: resolved.indentEndTwips,
				firstLineTwips: ownFirstLine ? indents.firstLineTwips : label?.firstLineTwips,
				hangingTwips: ownFirstLine ? indents.hangingTwips : label?.hangingTwips,
				styleId: contextualStyleId(paragraph, catalog),
			}),
			...(!addParagraphSpacing && resolved.spacingBeforeAuto ? { spacingBeforeAuto: true } : {}),
			...(!addParagraphSpacing && resolved.spacingAfterAuto ? { spacingAfterAuto: true } : {}),
			...(resolved.pageBreakBefore ? { pageBreakBefore: true } : {}),
			...(resolved.keepNext ? { keepNext: true } : {}),
			...(resolved.keepLines ? { keepLines: true } : {}),
			...(resolved.widowControl === false ? { widowControl: false } : {}),
			...(resolved.contextualSpacing ? { contextualSpacing: true } : {}),
			// A list item carries its list even without automatic spacing: Word drops the automatic
			// spacing of a neighbouring item of the same list.
			...(!addParagraphSpacing &&
			(resolved.spacingBeforeAuto || resolved.spacingAfterAuto || label?.numId)
				? {
						autoSpacing: definedProps({
							before: resolved.spacingBeforeAuto,
							after: resolved.spacingAfterAuto,
							numId: label?.numId,
						}),
					}
				: {}),
			...(resolved.kinsoku === false ? { kinsoku: false as const } : {}),
			...(resolved.autoSpaceDE === false ? { autoSpaceDE: false as const } : {}),
			...(resolved.autoSpaceDN === false ? { autoSpaceDN: false as const } : {}),
			...(resolved.overflowPunct === false ? { overflowPunct: false as const } : {}),
			...(resolved.snapToGrid === false ? { snapToGrid: false as const } : {}),
			...(model.kinsoku ? { kinsokuSettings: model.kinsoku } : {}),
			...(model.autoHyphenation && !resolved.suppressAutoHyphens
				? {
						hyphenation: {
							...(options.englishHyphenation && { englishDictionary: options.englishHyphenation }),
							...(model.hyphenationZoneTwips !== undefined
								? { zoneTwips: model.hyphenationZoneTwips }
								: {}),
							...(model.consecutiveHyphenLimit !== undefined
								? { consecutiveLimit: model.consecutiveHyphenLimit }
								: {}),
							...(model.doNotHyphenateCaps ? { doNotHyphenateCaps: true } : {}),
						},
					}
				: {}),
			...(!paragraph.dropCap && resolved.frame && isTextFrame(resolved.frame)
				? { textFrame: adaptTextFrame(resolved.frame, compatibility) }
				: {}),
		};
		const coloured = withAutoTextColor(adapted, adapted.shading);
		if (betweenBorder) betweenBorders.set(coloured, betweenBorder);
		return coloured;
	}
	/** A paragraph of hidden text, its mark included: a row of them marked hidden takes no room. */
	const hiddenParagraph = (paragraph: Paragraph) =>
		effective(paragraphMarkRun(paragraph), paragraph.style).formatting.vanish === true &&
		paragraph.runs.every(
			(run) =>
				isRunHiddenForReview(run, reviewMode) ||
				effective(run, paragraph.style).formatting.vanish === true,
		);
	const visibleTable = (table: Table) => withoutHiddenRows(table, hiddenParagraph);
	function adaptBlock(block: Block): LayoutBlock {
		if (sessionCache) {
			const label = block.type === 'paragraph' ? labels.get(block.id) : undefined;
			const edges = block.type === 'paragraph' ? blockTags.get(block) : undefined;
			const cached = sessionCache.blocks.get(block);
			if (
				cached &&
				cached.version === cacheVersion &&
				(cached.label === label ||
					(cached.label !== undefined && label !== undefined && deepEqual(cached.label, label))) &&
				(cached.edges === edges ||
					(cached.edges !== undefined && edges !== undefined && deepEqual(cached.edges, edges)))
			) {
				for (let i = 0; i < cached.notes.length; i++) reportOnce(cached.notes[i]!);
				if (cached.betweenBorder && cached.layout.kind === 'paragraph') {
					betweenBorders.set(cached.layout, cached.betweenBorder);
				}
				return cached.layout;
			}
			const cacheable =
				block.type === 'paragraph'
					? paragraphIsCacheable(block, hasTextBoxes)
					: tableIsCacheable(block, labels, blockTags, hasTextBoxes);
			if (cacheable) {
				const prevNotes = blockNotes;
				const collected: string[] = [];
				blockNotes = collected;
				let layout: LayoutBlock;
				try {
					layout = adaptBlockUncached(block);
				} finally {
					blockNotes = prevNotes;
				}
				const betweenBorder = layout.kind === 'paragraph' ? betweenBorders.get(layout) : undefined;
				sessionCache.blocks.set(block, {
					version: cacheVersion,
					layout,
					label,
					edges,
					betweenBorder,
					notes: collected,
				});
				return layout;
			}
		}
		return adaptBlockUncached(block);
	}
	function adaptBlockUncached(block: Block): LayoutBlock {
		if (block.type === 'paragraph') return adaptParagraph(block);
		reportOnce(TABLE_ROW_NOTE);
		reportOnce(VERTICAL_MERGE_NOTE);
		if (block.rows.some((row) => row.some((cell) => cell.nestedTables?.length)))
			reportOnce(
				'Nested tables are projected as read-only cell paragraphs in Print Layout; vertical merge and repeated header geometry are not rendered.',
			);
		return adaptTable(
			visibleTable(block) ?? block,
			model,
			adaptParagraph,
			undefined,
			betweenBorders,
		);
	}

	function adaptNoteBlock(block: Block, markLabel: string): LayoutBlock {
		return block.type === 'paragraph'
			? adaptParagraph(block, markLabel)
			: adaptTable(
					block,
					model,
					(paragraph, _, style, suppressAutoBefore) =>
						adaptParagraph(paragraph, markLabel, style, suppressAutoBefore),
					undefined,
					betweenBorders,
				);
	}

	// A footnote cannot break the page: Word ends the line at a page or column break as at a
	// text-wrapping break (M-93: a note paragraph holding only a page break takes two lines).
	function adaptFootnoteBlock(block: Block, markLabel: string): LayoutBlock {
		const adapted = adaptNoteBlock(block, markLabel);
		if (adapted.kind === 'paragraph' && adapted.runs.some((run) => run.breakAfter))
			adapted.breaksEndLines = true;
		return adapted;
	}

	const endnotes = endnoteGroups(visibleModel, noteLabel, adaptNoteBlock);
	// Word sets the endnote separator story (a short rule, in its own paragraph) above the
	// endnotes wherever they start (M-93: the separator does not fit under the last table of the
	// section, so the endnotes start the next page).
	let endnoteSeparatorUses = 0;
	const endnoteSeparatorBlocks = (): LayoutBlock[] => {
		const story = model.endnoteSeparators?.separator;
		if (!story) return [];
		const use = endnoteSeparatorUses++;
		return story.blocks
			.filter((block): block is Paragraph => block.type === 'paragraph')
			.map((paragraph) => {
				const adapted = adaptParagraph(paragraph);
				if (use) adapted.id = `${adapted.id}-${use}`;
				// The rule goes with the first endnote, never alone at a page bottom.
				adapted.keepNext = true;
				return adapted;
			});
	};
	const blocks = [
		...suppressTableStartSpacing(model.blocks.map(adaptBlock)),
		...(endnotes.length ? endnoteSeparatorBlocks() : []),
		...endnotes.flatMap((group) => group.blocks),
	];
	const hiddenDropped = joinHiddenMarkParagraphs(model.blocks, blocks);
	// A table whose rows are all left out as hidden takes no room.
	model.blocks.forEach((source, index) => {
		if (source.type === 'table' && !visibleTable(source)) hiddenDropped.add(blocks[index]!);
	});
	groupParagraphBorders(blocks, betweenBorders, hiddenDropped);
	const folded = foldDropCaps(model.blocks, blocks);
	if (folded.size) reportOnce(DROP_CAP_NOTE);
	for (const block of hiddenDropped) folded.add(block);
	if (
		Object.values(model.footnoteSeparators ?? {}).some((note) =>
			note.blocks.some((block) => block.type === 'table'),
		)
	)
		reportOnce(
			'Tables in custom footnote separators are preserved but are not rendered in Print Layout.',
		);
	const footnoteSeparators = model.footnoteSeparators
		? Object.fromEntries(
				Object.entries(model.footnoteSeparators).map(([kind, note]) => [
					kind,
					note.blocks
						.filter((block): block is Paragraph => block.type === 'paragraph')
						.map((paragraph) => adaptParagraph(paragraph)),
				]),
			)
		: undefined;
	const sections = model.sections;
	const modernFootnoteSeparator = usesModernFootnoteLayout(compatibility);
	const legacyFootnoteColumns = attachesFootnotesToBodyColumns(compatibility);
	if (
		!modernFootnoteSeparator &&
		!legacyFootnoteColumns &&
		model.sections?.some((section) => section.footnoteColumns !== undefined)
	)
		reportOnce(
			'Footnote column settings are preserved, but this compatibility mode has not been verified against native Word; Print Layout uses the existing page-wide fallback.',
		);
	if (!sections || !sections.length) {
		return {
			sections: [
				{
					page: {
						widthPx: model.page.width,
						heightPx: model.page.height,
						marginTopPx: model.page.marginTop,
						marginRightPx: model.page.marginRight,
						marginBottomPx: model.page.marginBottom,
						marginLeftPx: model.page.marginLeft,
					},
					...(footnoteSeparators ? { footnoteSeparators } : {}),
					...(addParagraphSpacing ? { addParagraphSpacing: true } : {}),
					...(keepSpaceBeforePageBreak ? { keepSpaceBeforePageBreak: true } : {}),
					...(keepNextParagraphsWhole ? { keepNextParagraphsWhole: true as const } : {}),
					endsDocument: true as const,
					...(suppressTrackBottomHyphenation ? { suppressTrackBottomHyphenation } : {}),
					...(keepWrappingFloatsAboveBottomMargin
						? { keepWrappingFloatsAboveBottomMargin: true }
						: {}),
					...(spacingAfterAboveNotes ? { spacingAfterAboveNotes: true as const } : {}),
					...(compatibility.generation === 'legacy'
						? {
								nonWrappingFloatsFollowText: true,
								spacingAfterAboveTopAndBottom: true,
								spacingAfterBesideWrapAtBottom: true,
							}
						: {}),
					...(modernFootnoteSeparator ? { modernFootnoteSeparator: true } : {}),
					...(legacyFootnoteColumns ? { legacyFootnoteColumns: true } : {}),
					...(compatibility.mode === 14 ? { legacyLaterFootnoteReference: true } : {}),
					blocks: withPageEdgeRoom(
						model.page.marginRight,
						blocks.filter((block) => !folded.has(block)),
					),
				},
			],
		};
	}
	const indexById = new Map(model.blocks.map((block, index) => [block.id, index]));
	// `w:endnotePr/w:pos` sectEnd: each section's endnotes follow its last paragraph, under its
	// headers (M-100: the endnotes of the second of three sections fill pages 4 and 5, then the third
	// section starts page 6). A section with `w:noEndnote` passes its endnotes on to the next.
	const endnotesBySection =
		model.endnotePosition === 'sectEnd' && sections.length > 1
			? endnotesAtSectionEnds(sections, endnotes, endnoteSections(visibleModel))
			: new Map<number, LayoutBlock[]>();
	for (const [index, carried] of endnotesBySection)
		if (carried.length) endnotesBySection.set(index, [...endnoteSeparatorBlocks(), ...carried]);
	const sectionEndnotes = endnotesBySection.size > 0;
	let start = 0;
	// The empty mark that ends a section before a new page is not laid out, but its space after is
	// still the last one the next section's first paragraph collapses with (M-76, 3270, M-135).
	const droppedMarks = new Map<number, LayoutParagraph>();
	const result: LayoutSection[] = sections.map((section, index) => {
		const nextSection = sections[index + 1];
		const endIndex = nextSection
			? (indexById.get(section.endsAtBlockId) ?? start - 1) + 1
			: sectionEndnotes
				? model.blocks.length
				: blocks.length;
		const end = Math.max(start, endIndex);
		const slice = blocks.slice(start, end);
		start = end;
		const lastBlock = model.blocks[end - 1];
		const markerId =
			nextSection &&
			lastBlock?.id === section.endsAtBlockId &&
			lastBlock.type === 'paragraph' &&
			isEmptyParagraph(lastBlock)
				? lastBlock.id
				: undefined;
		// Before mode 15, the section's last paragraph that holds nothing but floating objects that
		// do not wrap takes no line above the section's endnotes: the objects keep the place where
		// the endnotes start (R-note-fin3-11 F, M-82 p. 10). Mode 15 lays the paragraph out.
		const ownEndnotes = endnotesBySection.get(index) ?? [];
		const floatOnlyMarkId =
			compatibility.generation === 'legacy' &&
			nextSection &&
			!markerId &&
			ownEndnotes[0]?.kind === 'paragraph' &&
			lastBlock?.id === section.endsAtBlockId &&
			lastBlock.type === 'paragraph' &&
			lastBlock.runs.some((run) => run.image?.anchored) &&
			isEmptyParagraph({ ...lastBlock, runs: lastBlock.runs.filter((run) => !run.image?.anchored) })
				? lastBlock.id
				: undefined;
		let floatOnlyMarkFloats: LayoutFloat[] | undefined;
		if (legacyFootnoteColumns && section.footnoteColumns)
			reportOnce(
				'Independent footnote column counts are preserved but ignored in measured compatibility modes 12 and 14; Print Layout attaches notes to body columns.',
			);
		const gutter = twipsToPx(section.gutterTwips ?? NO_TWIPS);
		const sideGutter = model.gutterAtTop ? 0 : gutter;
		const marginLeft = twipsToPx(section.marginLeftTwips) + (section.rtlGutter ? 0 : sideGutter);
		const marginRight = twipsToPx(section.marginRightTwips) + (section.rtlGutter ? sideGutter : 0);
		const footnoteWidth = twipsToPx(section.pageWidthTwips) - marginLeft - marginRight;
		if (
			modernFootnoteSeparator &&
			section.footnoteColumns &&
			(section.footnoteColumns > 45 || footnoteWidth <= 48 * (section.footnoteColumns - 1))
		)
			reportOnce(
				'Footnote columns exceeding the available page width or 45 rendered columns use one column in Print Layout; the saved count is preserved.',
			);
		const sectionStart = index === 0 ? undefined : sectionBreak(section.type, reportOnce);
		const nextSectionStart = nextSection && sectionBreak(nextSection.type, reportOnce);
		const changesPaper =
			!!nextSection &&
			(nextSection.pageWidthTwips !== section.pageWidthTwips ||
				nextSection.pageHeightTwips !== section.pageHeightTwips);
		const terminalParagraph = slice.at(markerId ? -2 : -1);
		const splitTerminalPageMark =
			compatibility.generation === 'legacy' && model.splitPageBreakAndParagraphMark;
		// A section that starts on a new page takes over a terminal manual page break.
		const ignoredBreak =
			nextSectionStart === 'continuous'
				? 'column'
				: nextSectionStart && !splitTerminalPageMark
					? 'page'
					: undefined;
		let ignoredBreakRun = -1;
		if (ignoredBreak && terminalParagraph?.kind === 'paragraph') {
			for (let runIndex = terminalParagraph.runs.length - 1; runIndex >= 0; runIndex--) {
				const run = terminalParagraph.runs[runIndex];
				if (run?.breakAfter === ignoredBreak) ignoredBreakRun = runIndex;
				if (run?.breakAfter || run?.object || run?.text) break;
			}
		}
		return {
			...(footnoteSeparators ? { footnoteSeparators } : {}),
			...(modernFootnoteSeparator ? { modernFootnoteSeparator: true } : {}),
			...(legacyFootnoteColumns ? { legacyFootnoteColumns: true } : {}),
			...(compatibility.mode === 14 ? { legacyLaterFootnoteReference: true } : {}),
			...(section.footnoteColumns !== undefined && modernFootnoteSeparator
				? {
						footnoteColumns: {
							count:
								section.footnoteColumns &&
								(section.footnoteColumns > 45 ||
									footnoteWidth <= 48 * (section.footnoteColumns - 1))
									? 1
									: Math.max(1, section.footnoteColumns || section.columns.count),
							gapPx: section.footnoteColumns
								? 48
								: twipsToPx(section.columns.spacingTwips ?? twips(720)),
							...(!section.footnoteColumns &&
							!section.columns.equalWidth &&
							section.columns.widths?.length
								? {
										widths: section.columns.widths.map((column) => ({
											widthPx: twipsToPx(column.widthTwips),
											gapPx: twipsToPx(
												column.spacingTwips ?? section.columns.spacingTwips ?? twips(720),
											),
										})),
									}
								: {}),
						},
					}
				: {}),
			page: {
				widthPx: twipsToPx(section.pageWidthTwips),
				heightPx: twipsToPx(section.pageHeightTwips),
				marginTopPx: twipsToPx(section.marginTopTwips) + (model.gutterAtTop ? gutter : 0),
				marginRightPx: marginRight,
				marginBottomPx: twipsToPx(section.marginBottomTwips),
				marginLeftPx: marginLeft,
			},
			...(section.columns.count > 1
				? {
						columns: {
							count: section.columns.count,
							gapPx: twipsToPx(section.columns.spacingTwips ?? twips(720)),
							...(section.columns.separator ? { separator: true } : {}),
							...(!section.columns.equalWidth && section.columns.widths?.length
								? {
										widths: section.columns.widths.map((column) => ({
											widthPx: twipsToPx(column.widthTwips),
											gapPx: twipsToPx(
												column.spacingTwips ?? section.columns.spacingTwips ?? twips(720),
											),
										})),
									}
								: {}),
						},
					}
				: {}),
			...(addParagraphSpacing ? { addParagraphSpacing: true } : {}),
			...(keepSpaceBeforePageBreak ? { keepSpaceBeforePageBreak: true } : {}),
			...(keepNextParagraphsWhole ? { keepNextParagraphsWhole: true as const } : {}),
			...(!nextSection ? { endsDocument: true as const } : {}),
			...(ignoredBreakRun !== -1 && ignoredBreak === 'column'
				? { endsWithIgnoredColumnBreak: true as const }
				: {}),
			...(suppressTrackBottomHyphenation ? { suppressTrackBottomHyphenation } : {}),
			...(keepWrappingFloatsAboveBottomMargin ? { keepWrappingFloatsAboveBottomMargin: true } : {}),
			...(spacingAfterAboveNotes ? { spacingAfterAboveNotes: true as const } : {}),
			...(compatibility.generation === 'legacy'
				? {
						nonWrappingFloatsFollowText: true,
						spacingAfterAboveTopAndBottom: true,
						spacingAfterBesideWrapAtBottom: true,
					}
				: {}),
			...(sectionStart && { break: sectionStart }),
			...(section.verticalAlign ? { verticalAlign: section.verticalAlign } : {}),
			// Empty text break markers share the preceding line. The mandatory
			// paragraph after a table has its own line, after balancing the table.
			// Only a single column ends at the text area's right edge; a tab past a narrower column's
			// end moves to the next line, as in mode 15.
			blocks: withPageEdgeRoom(
				section.columns.count > 1 ? undefined : marginRight,
				slice
					.flatMap<LayoutBlock>((sourceBlock, offset) => {
						if (folded.has(sourceBlock)) return [];
						let block = applyDocumentGrid(sourceBlock, section.documentGrid);
						if (
							block.kind === 'paragraph' &&
							block.align === 'justify' &&
							nextSection &&
							block.id === section.endsAtBlockId &&
							compatibility.generation === 'legacy' &&
							!compatibility.doNotExpandShiftReturn
						)
							block = { ...block, justifySectionEnd: true };
						if (
							block.kind === 'paragraph' &&
							sourceBlock === terminalParagraph &&
							ignoredBreakRun !== -1
						) {
							const runs = [...block.runs];
							const { breakAfter: _break, ...rest } = runs[ignoredBreakRun]!;
							runs[ignoredBreakRun] = rest;
							const emptyPageMarker =
								ignoredBreak === 'page' &&
								!markerId &&
								!block.floats?.length &&
								!block.footnotes?.length &&
								!runs.some((run) => run.text || run.object || run.breakAfter);
							return [
								{ ...block, runs, ...(emptyPageMarker ? { beforePageSectionBreak: true } : {}) },
							];
						}
						if (block.kind !== 'paragraph') return [block];
						if (
							block.id === floatOnlyMarkId &&
							block.floats?.length &&
							!block.floats.some(wrapsText)
						) {
							floatOnlyMarkFloats = block.floats;
							return [];
						}
						if (block.id !== markerId) {
							const legacy = compatibility.generation === 'legacy';
							if (!nextSectionStart || block.id !== section.endsAtBlockId) return [block];
							if (splitTerminalPageMark)
								return [{ ...block, terminalSectionPageBreak: 'splitMark' }];
							// Legacy Word also consumes a trailing page break at a continuous boundary.
							return nextSectionStart !== 'continuous' || legacy
								? [{ ...block, terminalSectionPageBreak: 'absorb' }]
								: [block];
						}
						// A section can consist of a single formatted mark, at the top of a new page or
						// between two continuous breaks. Its line stays above the following continuous
						// section on the same page.
						if (slice.length === 1 && nextSectionStart === 'continuous') return [block];
						if (slice[offset - 1]?.kind !== 'table') {
							if (nextSectionStart !== 'continuous') droppedMarks.set(index, block);
							return [];
						}
						// A continuous break to another paper size still starts a new page: its mark
						// stays on the table's page like a new-page mark (M-74 p. 16).
						if (nextSectionStart === 'continuous' && !changesPaper)
							return [{ ...block, afterTableSectionBreak: true }];
						if (nextSectionStart === 'continuous')
							return [{ ...block, beforePageSectionBreak: true }];
						return nextSectionStart === 'nextPage'
							? [{ ...block, beforePageSectionBreak: true }]
							: [block];
					})
					.concat(
						ownEndnotes
							.filter((block) => !folded.has(block))
							.map((block, at) => {
								const gridded = applyDocumentGrid(block, section.documentGrid);
								return at === 0 && floatOnlyMarkFloats && gridded.kind === 'paragraph'
									? {
											...gridded,
											floats: [...floatOnlyMarkFloats, ...(gridded.floats ?? [])],
										}
									: gridded;
							}),
					),
			),
		};
	});
	// Word collapses the first paragraph's space before with the previous section's last space after.
	return {
		blankPageBefore: blankPageBeforeSection(model),
		...(model.sections?.some((section) => section.pageNumbering?.start !== undefined)
			? { pageNumberValues: (pages) => pageNumberValues(model, pages) }
			: {}),
		sections: result.map((section, index) => {
			const gridPitch = sections[index]?.documentLineGrid?.pitchTwips;
			const withGrid = gridPitch
				? {
						...section,
						blocks: applyLineGrid(
							section.blocks,
							twipsToPx(gridPitch),
							model.adjustLineHeightInTable === true,
						),
					}
				: section;
			const last = droppedMarks.get(index - 1) ?? result[index - 1]?.blocks.at(-1);
			const after = last?.kind === 'paragraph' ? last.spacingAfterTwips : undefined;
			return !addParagraphSpacing && after
				? { ...withGrid, leadingSpacingAfterPx: twipsToPx(after) }
				: withGrid;
		}),
	};
}

/**
 * Gives the paragraphs whose tabs may run past the margin the room from the text's right margin
 * (with a right-hand gutter) to the page's right edge, which decides whether the text after such a
 * tab stays on its line. Without a room (several columns) such a tab moves to the next line.
 */
function withPageEdgeRoom(roomPx: number | undefined, blocks: LayoutBlock[]): LayoutBlock[] {
	if (roomPx === undefined) return blocks;
	return blocks.map((block) =>
		block.kind === 'paragraph' && block.tabsPastMarginStayOnLine
			? { ...block, pageEdgeRoomPx: roomPx }
			: block,
	);
}

/**
 * A paragraph whose only visible content is one or more page breaks: no text (not even spaces),
 * no inline object and no column or line break. Anchored objects are checked by the caller.
 */
function isPageBreakOnly(runs: readonly LayoutRun[]): boolean {
	const visible = runs.filter((run) => !run.hidden);
	return (
		visible.some((run) => run.breakAfter === 'page') &&
		visible.every((run) => !run.object && run.text === '' && run.breakAfter !== 'column')
	);
}
