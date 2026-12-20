import { usesSyntheticItalic } from './print-font-style';
import { effectiveTextScalePercent, type DocumentModel, type PageBorders } from 'ooxml-core/docx';
import {
	cssFontStack,
	ligatureCss,
	paragraphBorderBands,
	paragraphFrameBounds,
	paragraphShadowRects,
	fontMetrics,
	footnoteTrailingPx,
	DEFAULT_FONT_FAMILY,
	DEFAULT_FONT_SIZE_PT,
	runFontSizePt,
	type LayoutBlockBox,
	type LayoutLine,
	type LayoutPageBox,
	type LayoutParagraphFrame,
	type LayoutResult,
	type TextMeasurer,
} from 'ooxml-core/docx/layout';
import { emphasisStyle, leaderCharacter, tabLeaderRun, textEffectStyle } from 'ooxml-core/docx/ui';
import { renderTable } from './print-table';
import { appendSmallCaps } from './small-caps-dom';
import { PrintPageWindow } from './print-page-window';
import {
	lineNumberLabel,
	pageLineNumberMarks,
	type PrintLineNumbering,
} from './print-line-numbers';
import { paintPrintContentControlTag } from './print-content-control-tag';
import { pageBorderBox } from './print-page-borders';
import { resolveFragmentClick, type PrintFragmentHit } from './print-fragment-hit';
import { pictureElement, type PictureUrl } from './print-picture';
import { textBoxLayer } from './print-text-box';
import {
	holdsRevisedAnchor,
	markRevisedDrawing,
	markRevisedText,
	revisedFloatAnchors,
	type RevisedAnchors,
} from './print-revision-marks';
export type { PictureUrl } from './print-picture';
export type { PrintLineNumbering } from './print-line-numbers';

/** One clickable line, recorded for best-effort click-to-cursor mapping. */
interface LineHitBox {
	element: HTMLElement;
	blockId: string;
	sourceStart: number;
	sourceEnd: number;
	fragments: PrintFragmentHit[];
}

export interface PrintLayoutHandle {
	/** The scrollable element holding one sheet per page; mount this in the DOM. */
	element: HTMLElement;
	pageCount: number;
	update(result: LayoutResult, options: PrintLayoutOptions): void;
	dispose(): void;
	showPages(center: number, pinned?: number | readonly (number | undefined)[]): void;
	renderAll(): void;
	pageSnapshot(index: number): HTMLElement | undefined;
	/**
	 * Best-effort click-to-cursor mapping: given the line element under a
	 * click and its horizontal offset, measures the displayed text fragments
	 * and maps to a source boundary. Falls back to proportional mapping for
	 * older layout results. The editing bridge uses these source boundaries to
	 * move the existing ProseMirror selection.
	 */
	resolveClick(target: Element, clientX: number): { blockId: string; offset: number } | null;
}

/**
 * A tab's leader: repeated characters (dots, hyphens) placed where Word puts them, on its page grid
 * (`tabLeaderRun`, shared with the PDF export), or a rule (heavy) across its width.
 * `originXPx` is where the paragraph's left edge is on the page.
 */
function leaderElement(
	fragment: LayoutLine['fragments'][number],
	media: PrintMedia,
	originXPx: number,
): HTMLElement {
	const el = document.createElement('span');
	styleFragment(el, { ...fragment, text: '' }, media);
	el.classList.add('dve-print-leader');
	const scale = effectiveTextScalePercent(fragment.textScalePercent) / 100;
	el.style.width = `${fragment.widthPx / scale}px`;
	el.style.overflow = 'hidden';
	if (leaderCharacter(fragment.leader)) {
		const sizePt = runFontSizePt(fragment.fontSizePt, !!fragment.script);
		const font = {
			family: fragment.fontFamily ?? DEFAULT_FONT_FAMILY,
			sizePx: (sizePt * 96) / 72,
			...(fragment.fontFallback ? { fallback: fragment.fontFallback } : {}),
			...(fragment.bold ? { bold: true } : {}),
			...(fragment.italic ? { italic: true } : {}),
		};
		const run =
			media.measurer &&
			tabLeaderRun(
				media.measurer,
				fragment.leader!,
				fragment.widthPx,
				font,
				originXPx,
				fragment.xPx,
				fragment.leaderPreviousStopPx,
				scale * 100,
				fragment.characterSpacingPx,
			);
		if (run) {
			el.style.left = `${run.xPx}px`;
			el.style.width = `${run.widthPx / scale}px`;
			el.textContent = run.text;
			// Each dot sits on its own cell of the grid, so the spacing is the grid's, not the font's.
			// The advance already holds the scale; the span is then drawn scaleX(scale).
			el.style.letterSpacing = `${run.advancePx / scale - media.measurer!.widthOf(leaderCharacter(fragment.leader)!, font)}px`;
			return el;
		}
		// No measurer to place them with: enough characters to fill the tab, clipped on the left.
		el.style.textAlign = 'right';
		el.textContent = leaderCharacter(fragment.leader)!.repeat(
			Math.ceil(fragment.widthPx / (scale * font.sizePx * 0.25)) + 1,
		);
		el.style.direction = 'rtl';
	} else {
		el.classList.remove('dve-print-text');
		el.style.height = '1em';
		el.style.borderBottom = '2px solid currentColor';
	}
	return el;
}

/**
 * Word's underline style and color, and a double strike, as CSS text decoration. In Word a thick or
 * heavy line is about 0.09 em and a single one about 0.075 em (the font's own). CSS has no dot-dash
 * line, so those draw dashed, and no double wave, so it draws one wave. Word draws a strikethrough
 * in the text color, so a struck run keeps it.
 */
function styleDecoration(
	el: HTMLSpanElement,
	fragment: LayoutLine['fragments'][number],
	underline: boolean,
) {
	const style = underline ? fragment.underlineStyle : undefined;
	// A double strike next to an underline leaves the underline single.
	const line =
		(fragment.doubleStrike && !underline) || style === 'double'
			? 'double'
			: style?.startsWith('dotted')
				? 'dotted'
				: style?.startsWith('dash') || style?.startsWith('dot')
					? 'dashed'
					: style?.startsWith('wav')
						? 'wavy'
						: undefined;
	if (line) el.style.setProperty('text-decoration-style', line);
	if (style === 'thick' || style?.endsWith('Heavy'))
		el.style.setProperty('text-decoration-thickness', '0.09em');
	if (underline && fragment.underlineColor && !fragment.strike && !fragment.reviewStyle)
		el.style.setProperty('text-decoration-color', fragment.underlineColor);
}

function styleFragment(
	el: HTMLSpanElement,
	fragment: LayoutLine['fragments'][number],
	media: PrintMedia,
) {
	el.style.position = 'absolute';
	el.style.left = `${fragment.xPx}px`;
	el.style.whiteSpace = 'pre';
	if (fragment.bold) el.style.fontWeight = '700';
	const syntheticItalic = usesSyntheticItalic(fragment.fontFamily, fragment.bold, fragment.italic);
	if (fragment.italic && !syntheticItalic) el.style.fontStyle = 'italic';
	// The same metric-compatible stack the measurer used, so rendered text matches its line breaks.
	el.style.fontFamily = cssFontStack(fragment.fontFamily, fragment.fontFallback);
	if (fragment.emphasis) el.style.cssText += `;${emphasisStyle(fragment.emphasis)}`;
	el.style.fontSize = `${runFontSizePt(fragment.fontSizePt, !!fragment.script)}pt`;
	const scale = effectiveTextScalePercent(fragment.textScalePercent) / 100;
	if (!fragment.text) el.style.width = `${fragment.widthPx / scale}px`;
	if (scale !== 1 || syntheticItalic) {
		el.style.transform = [
			scale !== 1 ? `scaleX(${scale})` : '',
			syntheticItalic ? 'skewX(-18.435deg)' : '',
		]
			.filter(Boolean)
			.join(' ');
		el.style.transformOrigin = syntheticItalic
			? 'left var(--dve-print-baseline, center)'
			: 'left center';
	}
	if (fragment.characterSpacingPx !== undefined)
		el.style.letterSpacing = `${fragment.characterSpacingPx / scale}px`;
	if (fragment.kerningThresholdPt !== undefined)
		el.style.fontKerning =
			fragment.kerningThresholdPt > 0 &&
			(fragment.fontSizePt ?? DEFAULT_FONT_SIZE_PT) >= fragment.kerningThresholdPt
				? 'normal'
				: 'none';
	// The layout places each fragment's box so its baseline sits on the line's baseline.
	if (fragment.topPx !== undefined) el.style.top = `${fragment.topPx}px`;
	if (fragment.boxHeightPx !== undefined) {
		const baseline = fragment.contentControlTag ? undefined : textBaseline(fragment, media);
		if (baseline === undefined) el.style.lineHeight = `${fragment.boxHeightPx}px`;
		else {
			// A strut (print.css) puts the text's baseline exactly this far below the box's top.
			// Centring it with `line-height` lands up to 1.2 px off: the browser rounds the font's
			// ascent and descent to whole pixels inside the box, by an amount that changes with
			// the font and the size (#443).
			el.classList.add('dve-print-text');
			el.style.height = `${fragment.boxHeightPx}px`;
			el.style.setProperty('--dve-print-baseline', `${baseline}px`);
		}
	}
	if (fragment.reviewStyle) markRevisedText(el, fragment.reviewStyle);
	else if (fragment.color) el.style.color = fragment.color;
	if (fragment.background) el.style.backgroundColor = fragment.background;
	if (fragment.textEffects) el.style.cssText += `;${textEffectStyle(fragment.textEffects)}`;
	if (fragment.mergeField) el.dataset.mergeField = '';
	// Drawn with the ligatures it was measured with: none unless the run asks (#444).
	el.style.fontVariantLigatures = ligatureCss(fragment.ligatures ?? 'none');
	// A words-only underline leaves out the spaces between words (and tabs).
	const underline =
		fragment.underline && !(fragment.underlineStyle === 'words' && !/\S/.test(fragment.text));
	const lines = [
		(underline || (fragment.reviewStyle && 'underline' in fragment.reviewStyle)) && 'underline',
		(fragment.strike || (fragment.reviewStyle && 'strike' in fragment.reviewStyle)) &&
			'line-through',
	].filter(Boolean);
	if (lines.length) el.style.textDecorationLine = lines.join(' ');
	// The underline's own style, thickness and color, and a double strike.
	if (underline || fragment.strike) styleDecoration(el, fragment, Boolean(underline));
	if (fragment.bidiDirection) el.dir = fragment.bidiDirection;
	if (fragment.bidiOverride) el.style.unicodeBidi = 'bidi-override';
	if (fragment.smallCaps && fragment.text)
		appendSmallCaps(el, fragment.text, runFontSizePt(fragment.fontSizePt, !!fragment.script));
	else el.textContent = fragment.text;
	// An underlined or struck-through tab holds no text to draw the line under, so fill it with spaces
	// clipped to its width. They sit in a child element, so the caret and click mapping (glyphRect,
	// textOffset) keep using the tab's own box; they are not selectable, so a copy does not pick them
	// up. A leader draws its own line.
	if (!fragment.text && !fragment.leader && fragment.widthPx > 0 && lines.length) {
		el.style.overflow = 'hidden';
		const fill = el.ownerDocument.createElement('i');
		fill.style.fontStyle = 'inherit';
		fill.style.userSelect = 'none';
		fill.setAttribute('aria-hidden', 'true');
		const sizePx = ((fragment.fontSizePt ?? DEFAULT_FONT_SIZE_PT) * 96) / 72;
		// A space is at least a fifth of the font size; condensed spacing narrows each one.
		const spacePx = Math.max(
			0.05 * sizePx,
			0.2 * sizePx + (fragment.characterSpacingPx ?? 0) / (scale || 1),
		);
		fill.textContent = ' '.repeat(Math.ceil(fragment.widthPx / ((scale || 1) * spacePx)) + 1);
		el.append(fill);
	}
}

/**
 * How far below the top of its box `fragment`'s baseline is, from the metrics the layout measured
 * its font with at the drawn size: where the PDF export draws it too (`pdf-text`).
 */
function textBaseline(
	fragment: LayoutLine['fragments'][number],
	media: PrintMedia,
): number | undefined {
	if (!media.measurer || fragment.boxHeightPx === undefined) return undefined;
	const sizePt = runFontSizePt(fragment.fontSizePt, !!fragment.script);
	const { ascent, descent } = fontMetrics(media.measurer, {
		family: fragment.fontFamily ?? DEFAULT_FONT_FAMILY,
		sizePx: (sizePt * 96) / 72,
		...(fragment.fontFallback ? { fallback: fragment.fontFallback } : {}),
		...(fragment.bold ? { bold: true } : {}),
		...(fragment.italic ? { italic: true } : {}),
	});
	return (fragment.boxHeightPx - ascent - descent) / 2 + ascent;
}

function renderLine(
	line: LayoutLine,
	blockId: string,
	hitboxes: LineHitBox[],
	media: PrintMedia,
	originXPx: number,
): HTMLElement {
	const lineEl = document.createElement('div');
	lineEl.className = 'dve-print-line';
	if (
		line.fragments.some((fragment) => fragment.reviewStyle) ||
		holdsRevisedAnchor(line, blockId, media.revisedAnchors)
	) {
		lineEl.classList.add('dve-print-line-revised');
		lineEl.style.setProperty(
			'--dve-change-bar-left',
			String(Math.max(2, originXPx - 24) - originXPx) + 'px',
		);
	}
	lineEl.dataset.blockId = blockId;
	lineEl.dataset.sourceStart = String(line.sourceStart);
	lineEl.dataset.sourceEnd = String(line.sourceEnd);
	lineEl.style.top = `${line.yPx}px`;
	lineEl.style.height = `${line.heightPx}px`;
	if (line.baselinePx !== undefined) lineEl.dataset.baseline = String(line.baselinePx);
	const fragments: PrintFragmentHit[] = [];
	for (const fragment of line.fragments) {
		if (fragment.object) {
			const { object } = fragment;
			const frame = object.inlinePictureFrame;
			const shift = frame?.sideways ? (object.widthPx - object.heightPx) / 2 : 0;
			const left = fragment.xPx + (frame?.left ?? 0) - shift;
			const picture = printPicture(object, media, originXPx + left);
			if (fragment.color) picture.style.color = fragment.color;
			if (fragment.reviewStyle) markRevisedDrawing(picture, fragment.reviewStyle);
			if (fragment.object.formCheckbox && fragment.background)
				picture.style.backgroundColor = fragment.background;
			picture.style.left = `${left}px`;
			picture.style.top = `${(fragment.topPx ?? 0) + shift}px`;
			picture.dataset.sourceStart = String(fragment.sourceStart ?? 0);
			picture.dataset.sourceEnd = String(fragment.sourceEnd ?? 0);
			lineEl.append(picture);
			fragments.push({ element: picture, fragment });
			continue;
		}
		if (fragment.leader) {
			const leader = leaderElement(fragment, media, originXPx);
			leader.dataset.sourceStart = String(fragment.sourceStart ?? 0);
			leader.dataset.sourceEnd = String(fragment.sourceEnd ?? 0);
			lineEl.append(leader);
			fragments.push({ element: leader, fragment });
			continue;
		}
		if (!fragment.text && fragment.widthPx === 0) continue;
		const span = document.createElement('span');
		styleFragment(span, fragment, media);
		if (fragment.contentControlTag) {
			span.className = 'dve-print-content-control-tag';
			span.dataset.tagEdge = fragment.contentControlTag;
			span.setAttribute('aria-hidden', 'true');
			span.style.width = `${fragment.widthPx}px`;
			if (fragment.boxHeightPx !== undefined) span.style.height = `${fragment.boxHeightPx}px`;
			paintPrintContentControlTag(span, fragment);
		}
		span.dataset.sourceStart = String(fragment.sourceStart ?? 0);
		span.dataset.sourceEnd = String(fragment.sourceEnd ?? 0);
		lineEl.append(span);
		fragments.push({ element: span, fragment });
	}
	hitboxes.push({
		element: lineEl,
		blockId,
		sourceStart: line.sourceStart,
		sourceEnd: line.sourceEnd,
		fragments,
	});
	return lineEl;
}

/** Width of a frame side drawn as an ordinary CSS border (compound sides use bands). */
const cssEdge = (frame: LayoutParagraphFrame, side: 'top' | 'left') => {
	const line = frame.borders?.[side];
	return line && !line.compound ? line.widthPx : 0;
};

/** A paragraph's borders and shading, drawn behind its text across the box's height. */
function paragraphFrame(frame: LayoutParagraphFrame, boxHeightPx: number): HTMLElement {
	const el = document.createElement('div');
	el.className = 'dve-print-paragraph-frame';
	const { topPx, heightPx } = paragraphFrameBounds(frame, boxHeightPx);
	Object.assign(el.style, {
		left: `${frame.leftPx}px`,
		...(topPx ? { top: `${topPx}px` } : {}),
		width: `${frame.widthPx}px`,
		height: `${heightPx}px`,
	});
	if (frame.shading) el.style.background = frame.shading;
	for (const rect of paragraphShadowRects(frame, heightPx)) {
		const shadow = document.createElement('div');
		shadow.className = 'dve-print-paragraph-shadow';
		Object.assign(shadow.style, {
			// Absolute children use the padding box, inside the frame's own CSS borders.
			left: `${rect.xPx - cssEdge(frame, 'left')}px`,
			top: `${rect.yPx - cssEdge(frame, 'top')}px`,
			width: `${rect.widthPx}px`,
			height: `${rect.heightPx}px`,
			backgroundColor: rect.color,
		});
		el.append(shadow);
	}
	for (const side of ['top', 'right', 'bottom', 'left'] as const) {
		const line = frame.borders?.[side];
		if (!line) continue;
		if (!line.compound) {
			el.style.setProperty(`border-${side}`, `${line.widthPx}px ${line.style} ${line.color}`);
			continue;
		}
		const horizontal = side === 'top' || side === 'bottom';
		for (const band of paragraphBorderBands(line)) {
			// Absolute children use the padding box; compensate for ordinary cross-side borders.
			const stroke = document.createElement('div');
			stroke.className = 'dve-print-paragraph-border-band';
			stroke.style.position = 'absolute';
			stroke.style.backgroundColor = line.color;
			// Word draws the same band order on every side, so the far sides count from their own edge.
			const far = side === 'bottom' || side === 'right';
			stroke.style[side] = `${far ? line.widthPx - band.offsetPx - band.widthPx : band.offsetPx}px`;
			stroke.style[horizontal ? 'height' : 'width'] = `${band.widthPx}px`;
			for (const edge of horizontal ? (['left', 'right'] as const) : (['top', 'bottom'] as const)) {
				const adjacent = frame.borders?.[edge];
				stroke.style[edge] = `${adjacent && !adjacent.compound ? -adjacent.widthPx : 0}px`;
			}
			el.append(stroke);
		}
	}
	return el;
}

/** Renders a header/footer using the same line, paragraph and table painter as the body. */
export function renderStoryBlocks(
	blocks: readonly LayoutBlockBox[],
	media: PrintMedia,
	widthPx: number,
	originXPx = 0,
): HTMLElement[] {
	return blocks.map((box) => renderBlock(box, [], media, widthPx, originXPx));
}

function renderBlock(
	box: LayoutBlockBox,
	hitboxes: LineHitBox[],
	media: PrintMedia,
	columnWidthPx: number,
	/** Where the left edge of the space `box` is placed in is on the page. */
	originXPx = 0,
): HTMLElement {
	if (box.kind === 'paragraph') {
		const el = document.createElement('div');
		el.className = 'dve-print-block';
		el.style.top = `${box.yPx}px`;
		el.style.height = `${box.heightPx}px`;
		if (box.xPx !== undefined) el.style.left = `${box.xPx}px`;
		if (box.widthPx !== undefined) el.style.width = `${box.widthPx}px`;
		if (box.nested) el.dataset.nested = 'true';
		const readOnly = box.readOnly || media.readOnlyParagraphs?.has(box.blockId);
		if (readOnly) {
			el.dataset.readOnly = 'true';
			el.title = 'Read-only content';
		}
		if (box.frame) el.append(paragraphFrame(box.frame, box.heightPx));
		const paragraphX = originXPx + (box.xPx ?? 0);
		for (const line of box.lines)
			el.append(renderLine(line, box.blockId, readOnly ? [] : hitboxes, media, paragraphX));
		return el;
	}
	return renderTable(
		box,
		columnWidthPx,
		(paragraph, contentXPx) => renderBlock(paragraph, hitboxes, media, columnWidthPx, contentXPx),
		originXPx,
	);
}

/** The page's footnotes above its bottom margin, under Word's short separator rule. */
function footnoteArea(
	page: LayoutResult['pages'][number],
	hitboxes: LineHitBox[],
	media: PrintMedia,
): HTMLElement {
	const notes = page.footnotes ?? [];
	const heightPx = page.footnoteHeightPx ?? notes.reduce((sum, note) => sum + note.heightPx, 0);
	const widthPx = page.widthPx - page.marginLeftPx - page.marginRightPx;
	const area = document.createElement('div');
	area.className = 'dve-print-footnotes';
	area.setAttribute('aria-label', 'Footnotes');
	Object.assign(area.style, {
		left: `${page.marginLeftPx}px`,
		width: `${widthPx}px`,
		top: `${page.heightPx - page.marginBottomPx - footnoteTrailingPx(page) - heightPx}px`,
		height: `${heightPx}px`,
	});

	const appendSeparator = (
		story: typeof page.footnoteSeparator,
		x: number,
		y: number,
		width: number,
		continued: boolean,
	) => {
		const separator = document.createElement('div');
		if (story) {
			separator.className = 'dve-print-custom-footnote-separator';
			Object.assign(separator.style, {
				position: 'absolute',
				left: `${x}px`,
				top: `${y - story.heightPx}px`,
				width: `${width}px`,
				height: `${story.heightPx}px`,
			});
			for (const paragraph of story.paragraphs)
				separator.append(renderBlock(paragraph, [], media, width, x + page.marginLeftPx));
		} else {
			separator.className = 'dve-print-footnote-separator';
			if (continued) separator.classList.add('dve-print-footnote-continuation-separator');
			Object.assign(separator.style, {
				left: `${x}px`,
				top: `${y - 7}px`,
				width: `${continued ? width : Math.min(192, width)}px`,
			});
		}
		area.append(separator);
	};
	if (page.footnoteColumnAreas) {
		for (const column of page.footnoteColumnAreas)
			appendSeparator(column.separator, column.xPx, column.yPx, column.widthPx, column.continued);
	} else
		appendSeparator(
			page.footnoteSeparator,
			0,
			0,
			widthPx,
			notes.some((note) => note.continued),
		);

	for (const note of notes) {
		const noteEl = document.createElement('div');
		noteEl.className = 'dve-print-footnote';
		noteEl.dataset.noteId = note.id;
		if (note.continued) noteEl.dataset.continued = 'true';
		Object.assign(noteEl.style, {
			left: `${note.xPx ?? 0}px`,
			width: `${note.widthPx ?? widthPx}px`,
			top: `${note.yPx}px`,
			height: `${note.heightPx}px`,
		});
		for (const block of note.blocks ?? note.paragraphs)
			noteEl.append(
				renderBlock(
					block,
					hitboxes,
					media,
					note.widthPx ?? widthPx,
					page.marginLeftPx + (note.xPx ?? 0),
				),
			);
		area.append(noteEl);
	}
	return area;
}

export interface PrintLayoutOptions {
	virtual?: boolean;
	onPageRender?: (sheet: HTMLElement, index: number) => void;
	/** Line numbering by section index; sections without an entry print no numbers. */
	lineNumbers?: ReadonlyArray<PrintLineNumbering | undefined>;
	/** Page borders by section index; drawn on each page they apply to. */
	pageBorders?: ReadonlyArray<PageBorders | undefined>;
	/** Paragraphs with effective `w:suppressLineNumbers`; omitted from the counter. */
	suppressedLineNumberParagraphs?: ReadonlySet<string>;
	/** The laid-out document, whose styles the paragraphs of shapes' text boxes are drawn with. */
	model?: DocumentModel;
	/** The measurer the layout used, so each fragment is drawn on the baseline it measured. */
	measurer?: TextMeasurer;
	/** Joined paragraphs whose displayed offsets are different from the source document. */
	readOnlyParagraphs?: ReadonlySet<string>;
	/** Skip initial `show(0)` when the caller immediately positions the visible page window. */
	deferInitialShow?: boolean;
	/** Page decorations are unchanged when an undecorated page box is reused. */
	reusePlainPages?: boolean;
}

/** What pictures and text on a page are drawn with. */
export interface PrintMedia {
	pictureUrl: PictureUrl | undefined;
	model: DocumentModel | undefined;
	measurer?: TextMeasurer | undefined;
	readOnlyParagraphs?: ReadonlySet<string> | undefined;
	/** The anchors of the page's revised floating drawings, whose lines get a change bar. */
	revisedAnchors?: RevisedAnchors | undefined;
}

/** A picture, chart or shape on a page, a text box's lines drawn as the engine laid them out. */
export function printPicture(
	object: Parameters<typeof pictureElement>[0],
	media: PrintMedia,
	/** Where the picture's left edge is on the page. */
	originXPx = 0,
	/** Where the picture's top edge is on the page. */
	originYPx = 0,
): HTMLElement {
	return pictureElement(object, media.pictureUrl, media.model, (layout, color) =>
		textBoxLayer(
			layout,
			color,
			(block, widthPx, boxXPx) => renderBlock(block, [], media, widthPx, boxXPx),
			originXPx,
			originYPx,
		),
	);
}

/** Pure, framework-neutral renderer: turns a `LayoutResult` into a DOM tree of page sheets. */
export function renderPrintLayout(
	result: LayoutResult,
	pictureUrl?: PictureUrl,
	options: PrintLayoutOptions = {},
): PrintLayoutHandle {
	const container = document.createElement('div');
	container.className = 'dve-print-pages';
	const hits = new Map<Element, LineHitBox>();
	const window = new PrintPageWindow(container, options.virtual ?? false);
	let previousPages: readonly LayoutPageBox[] = [];
	const plainPages = new WeakMap<LayoutPageBox, boolean>();
	function canReusePlainPage(page: LayoutPageBox): boolean {
		let plain = plainPages.get(page);
		if (plain === undefined) {
			plain =
				!page.floats?.length &&
				!page.footnotes?.length &&
				page.columns.every((column) =>
					column.blocks.every(
						(block) =>
							block.kind === 'paragraph' &&
							block.lines.every((line) => line.fragments.every((fragment) => !fragment.object)),
					),
				);
			plainPages.set(page, plain);
		}
		return plain;
	}
	const update = (result: LayoutResult, options: PrintLayoutOptions) => {
		const media: PrintMedia = {
			pictureUrl,
			model: options.model,
			measurer: options.measurer,
			readOnlyParagraphs: options.readOnlyParagraphs,
		};
		const counter = { next: 1, section: -1 };
		result.pages.forEach((page, pageIndex) => {
			const existing = window.sheet(pageIndex);
			if (
				existing &&
				options.reusePlainPages &&
				page === previousPages[pageIndex] &&
				canReusePlainPage(page)
			)
				return;
			const sheet = existing ?? document.createElement('div');
			sheet.className = 'dve-print-page';
			sheet.dataset.pageIndex = String(pageIndex);
			sheet.style.width = `${page.widthPx}px`;
			sheet.style.height = `${page.heightPx}px`;
			const labels = options.lineNumbers
				? pageLineNumberMarks(
						page,
						options.lineNumbers,
						counter,
						options.suppressedLineNumberParagraphs,
					).map(lineNumberLabel)
				: [];
			const draw = () => {
				const hitboxes: LineHitBox[] = [];
				const revisedAnchors = revisedFloatAnchors(page.floats);
				const pageMedia = revisedAnchors ? { ...media, revisedAnchors } : media;
				const borders = options.pageBorders?.[page.sectionIndex];
				const borderBox = borders ? pageBorderBox(page, borders) : null;
				if (borderBox) sheet.append(borderBox);
				for (const column of page.columns) {
					const previous = page.columns[page.columns.indexOf(column) - 1];
					if (
						(column.separator ?? page.columnSeparator) &&
						previous &&
						(previous.sectionIndex ?? page.sectionIndex) ===
							(column.sectionIndex ?? page.sectionIndex)
					) {
						const rule = document.createElement('div');
						rule.className = 'dve-print-column-rule';
						Object.assign(rule.style, {
							position: 'absolute',
							left: `${page.marginLeftPx + (previous.xPx + previous.widthPx + column.xPx) / 2}px`,
							top: `${page.marginTopPx + (column.startYPx ?? 0)}px`,
							height: `${(column.endYPx ?? page.heightPx - page.marginTopPx - page.marginBottomPx) - (column.startYPx ?? 0)}px`,
							borderLeft: '1px solid currentColor',
						});
						sheet.append(rule);
					}
					const columnEl = document.createElement('div');
					columnEl.className = 'dve-print-column';
					columnEl.style.top = `${page.marginTopPx}px`;
					columnEl.style.left = `${page.marginLeftPx + column.xPx}px`;
					columnEl.style.width = `${column.widthPx}px`;
					columnEl.style.height = `${page.heightPx - page.marginTopPx - page.marginBottomPx}px`;
					for (const block of column.blocks)
						columnEl.append(
							renderBlock(
								block,
								hitboxes,
								pageMedia,
								column.widthPx,
								page.marginLeftPx + column.xPx,
							),
						);
					sheet.append(columnEl);
				}
				if (page.footnotes?.length) sheet.append(footnoteArea(page, hitboxes, media));
				for (const float of page.floats ?? []) {
					const picture = printPicture(float, media, float.xPx, float.yPx);
					picture.classList.add('dve-print-float');
					picture.dataset.blockId = float.blockId;
					picture.dataset.floatIndex = String(float.index);
					picture.dataset.originX = String(float.originXPx);
					picture.dataset.originY = String(float.originYPx);
					if (float.behindText) picture.classList.add('dve-print-float-behind');
					if (float.revision) markRevisedDrawing(picture, float.revision.style);
					picture.style.left = `${float.xPx}px`;
					picture.style.top = `${float.yPx}px`;
					sheet.append(picture);
				}
				sheet.append(...labels);
				options.onPageRender?.(sheet, pageIndex);
				for (const hit of hitboxes) hits.set(hit.element, hit);
				return () => {
					for (const hit of hitboxes) hits.delete(hit.element);
				};
			};
			if (existing) window.update(pageIndex, draw);
			else window.add(sheet, draw);
		});
		window.resize(result.pages.length, options.virtual ?? false);
		previousPages = result.pages;
		if (!options.deferInitialShow) window.show(0);
	};
	update(result, options);
	return {
		element: container,
		get pageCount() {
			return previousPages.length;
		},
		update,
		dispose() {
			window.resize(0, false);
			container.remove();
		},
		showPages: (center, pinned) => window.show(center, pinned),
		renderAll: () => window.all(),
		pageSnapshot: (index) => window.snapshot(index),
		resolveClick(target, clientX) {
			const line = target.closest('.dve-print-line');
			const hit = line ? hits.get(line) : undefined;
			if (!hit) return null;
			const precise = resolveFragmentClick(hit.fragments, clientX);
			if (precise !== undefined) return { blockId: hit.blockId, offset: precise };
			const rect = hit.element.getBoundingClientRect();
			const ratio =
				rect.width > 0 ? Math.min(1, Math.max(0, (clientX - rect.left) / rect.width)) : 0;
			const span = Math.max(0, hit.sourceEnd - hit.sourceStart);
			const offset = hit.sourceStart + Math.round(span * ratio);
			return { blockId: hit.blockId, offset };
		},
	};
}
