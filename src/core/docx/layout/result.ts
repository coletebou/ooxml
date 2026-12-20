import type { NumberTypography } from '../number-typography';

/** One laid-out fragment of text within a line, styled by a single run. */
export interface LayoutFragment extends NumberTypography {
	/** A widened space which justification neither stretches nor shrinks. */
	fixedWidth?: true;
	text: string;
	xPx: number;
	widthPx: number;
	runIndex: number;
	revisionSessionId?: string;
	formattingSessionId?: string;
	textRunProperties?: string;
	/** The source contains a nonbreaking hyphen represented by the ordinary hyphen glyph. */
	nonBreakingHyphen?: true;
	/** Paragraph source range represented by this fragment; generated list labels have an empty range. */
	sourceStart?: number;
	sourceEnd?: number;
	bold?: boolean;
	italic?: boolean;
	fontFamily?: string;
	authoredFontFamily?: string;
	fontFallback?: import('../font-table').FontFallback;
	fontSizePt?: number;
	contentControlTag?: 'start' | 'end';
	/** A paragraph, row or cell tag rather than an inline control's. */
	blockContentControlTag?: true;
	textScalePercent?: number;
	emphasis?: import('../model').TextRun['emphasis'];
	ligatures?: import('../ligatures').Ligatures;
	textScene3d?: import('../model').TextRun['textScene3d'];
	textEffects?: import('./input').LayoutTextEffects;
	smallCaps?: boolean;
	characterSpacingPx?: number;
	kerningThresholdPt?: number;
	/** Part of `widthPx`: the kerning pair with the first glyph of the next fragment (a space or a word). */
	kernAfterPx?: number;
	/** An inline picture drawn in this fragment's box, bottom-aligned on the line. */
	object?: import('./input').LayoutObject;
	color?: string;
	background?: string;
	textBorder?: import('./input').LayoutParagraphBorder;
	reviewStyle?: NonNullable<import('./input').LayoutRun['reviewStyle']>;
	mergeField?: true;
	underline?: boolean;
	/** Word's underline style when not single (`w:u/@w:val`), display only. */
	underlineStyle?: import('../theme-model').WordUnderlineStyle;
	/** `#rrggbb` underline colour (`w:u/@w:color`), display only. */
	underlineColor?: string;
	strike?: boolean;
	doubleStrike?: true;
	script?: 'super' | 'sub';
	/** Top of the fragment's text box within the line, placing its baseline on the line's. */
	topPx?: number;
	/** Height of the fragment's font box (ascent + descent), used as its CSS line height. */
	boxHeightPx?: number;
	/** This fragment advances to a tab stop. */
	tab?: true;
	/** Width of the text aligned at an absolute centre or right tab stop, before device rounding. */
	positionalTab?: { alignment: 'center' | 'right'; followingPx: number };
	/** A tab's leader fill (dots, hyphens, a lineâ€¦) drawn across its width. */
	leader?: 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot';
	/** The tab separating an automatic list label from its paragraph. */
	listTab?: true;
	/** Any automatic list label's tab, `listTab` or not: Word's PDF writes it as an Arial space. */
	labelTab?: true;
	/** The preceding plain tab stop, measured from the start of the line, for leader placement. */
	leaderPreviousStopPx?: number;
	/** Whole 1/600 inch rows cut per glyph on an overfull tag line (`tag-line-compress.ts`, #415). */
	tagCut?: { level: number; tail: number };
	/** Resolved UAX #9 visual direction when bidi reordering applies to the line. */
	bidiDirection?: 'ltr' | 'rtl';
	/** True when the fragment sits inside an explicit `w:bdo` bidirectional override. */
	bidiOverride?: true;
}

/** One visual line of a paragraph, positioned within its block's box. */
export interface LayoutLine {
	yPx: number;
	heightPx: number;
	fragments: LayoutFragment[];
	/** The alignment bounds of an uninterrupted text line, before shifting its text. */
	horizontalAlignment?: {
		kind: 'center' | 'right';
		leftPx: number;
		rightPx: number;
		textWidthPx: number;
		/** Word rounds the available width from its cell margin before aligning this text. */
		roundCellWidth?: true;
	};
	/** The paragraph base direction, independent of each fragment's visual direction. */
	rightToLeft?: true;
	/** The space Word writes for an otherwise empty paragraph in PDF. */
	emptyMark?: LayoutFragment;
	/** The space representing a manual line break or paragraph end in Word PDF. */
	endMark?: LayoutFragment & { rtlMarkAdvancePx?: number };
	/** Paragraph indent used for this line, when it sets the start instead of a wrap exclusion. */
	textIndentPx?: number;
	/** The line belongs to a justified paragraph. */
	justifyAlign?: true;
	/** Right alignment edge in the paragraph's local coordinates. */
	rightAlignEdgePx?: number;
	/** Bounds used to center the line in the paragraph's local coordinates. */
	centerAlignEdgesPx?: { left: number; right: number; wrappedTail?: true };
	/** Distance from the line's top to its baseline. */
	baselinePx?: number;
	/** Space skipped above this line to clear a picture wrapped top-and-bottom; `yPx` is below it. */
	gapBeforePx?: number;
	/** The gap clears a bottom-clamped picture belonging to this paragraph. */
	ownBottomClampedWrap?: true;
	/** The line moved down to clear a legacy floating table. */
	clearsLegacyFloatingTable?: true;
	/** The line runs beside a wrapped picture: a float narrows it. */
	besideWrap?: true;
	/**
	 * Multiple line spacing's extra space below the text, included in `heightPx`. Word lets it run
	 * past the bottom margin on the last line of a page or column.
	 */
	extraBelowPx?: number;
	/** Space after the paragraph on its final line, for Word's baseline grid (#382). */
	spaceAfterPx?: number;
	/** The paragraph mark on the empty line following a terminal text-wrapping break. */
	trailingBreakMark?: { xPx: number; font: import('./measure').LayoutFontSpec };
	/** Character range within the paragraph's concatenated run text, for hit-testing. */
	sourceStart: number;
	sourceEnd: number;
	/** First unconsumed paragraph token, for reflow into a column of a different width. */
	nextToken?: number;
	/** Offset in the token when the line break falls inside an oversized word. */
	nextTokenOffset?: number;
	/** The line ends with a discretionary hyphen inserted while wrapping a word. */
	autoHyphenated?: true;
	/** An inline object cannot fit beside a wrap exclusion that spans the page. */
	needsOwnPage?: true;
	/**
	 * The line runs on past the margin after a tab (`tabsPastMarginStayOnLine`): Word draws only the
	 * characters that start before the page's right edge.
	 */
	pastMargin?: true;
	/** First token on this line, for reflowing a split table-cell paragraph. */
	firstToken?: number;
	firstTokenOffset?: number;
}

/** Wrap metadata for a framed paragraph (`w:framePr`) placed out of the text flow. */
export interface LayoutParagraphFloating {
	/** The frame uses an explicit horizontal offset from the page edge. */
	pageOffsetX?: true;
	hSpacePx: number;
	vSpacePx: number;
	wrapSideWidthPx?: number;
	wrap: 'around' | 'notBeside' | 'none';
	/** Total height of the frame (set on the first paragraph of a frame group for wrap exclusion). */
	frameHeightPx?: number;
}

export interface LayoutParagraphBox {
	kind: 'paragraph';
	blockId: string;
	yPx: number;
	heightPx: number;
	lines: LayoutLine[];
	/** Space preceding the first line, outside the paragraph's content box. */
	spaceBeforePx?: number;
	/** Local bounds for paragraphs projected from a nested table cell or placed in a text frame. */
	xPx?: number;
	widthPx?: number;
	/** The paragraph cannot take the caret on the page (no editing surface backs it). */
	readOnly?: boolean;
	/** The paragraph sits in a table nested inside a cell. */
	nested?: boolean;
	/** Paragraph borders and shading within the box. */
	frame?: LayoutParagraphFrame;
	/** Nested frame edges required again at physical continuation cuts. */
	tableFrameInsets?: { top: number; bottom: number };
	/** Measured physical bottom edge width, distinct from an interior shared row edge. */
	tableFragmentBottomPx?: number;
	/** Floating objects laid out in this paragraph's table cell (`cell-floats.ts`). */
	floats?: LayoutCellFloat[];
	/** A framed paragraph (`w:framePr`) placed out of the text flow; `xPx` and `widthPx` are set. */
	floating?: LayoutParagraphFloating;
	/** A note paragraph under widow and orphan control: a page break leaves two lines on each side. */
	widowControl?: true;
}

/**
 * A floating object laid out in its table cell: its top-left and the origin of its offsets,
 * relative to its anchor paragraph's box (the cell's content edge for a paragraph of the cell).
 */
export interface LayoutCellFloat {
	/** Which of the paragraph's floating objects this is, in run order. */
	index: number;
	xPx: number;
	yPx: number;
	originXPx: number;
	originYPx: number;
	widthPx: number;
	heightPx: number;
	paint?: import('./input').LayoutFloatPaint;
}

export interface LayoutParagraphFrame {
	leftPx: number;
	/** Top edge relative to the paragraph box, below a leading wrap gap. */
	topPx?: number;
	/** Paint height from the frame's top, including a gap to the next joined paragraph if needed. */
	heightPx?: number;
	/** Room above the box that its shadow takes (the box is drawn that far down). */
	shadowTopPx?: number;
	/** Room below the box for its shadow, which paragraph borders draw outside the frame. */
	shadowBottomPx?: number;
	widthPx: number;
	borders?: import('./input').LayoutParagraphBorders;
	shading?: string;
}

/** Attach a leading wrap gap without changing the frame shared by cached paragraph layouts. */
export function offsetParagraphFrame(
	frame: LayoutParagraphFrame | undefined,
	topPx = 0,
): LayoutParagraphFrame | undefined {
	return frame && topPx > 0 ? { ...frame, topPx } : frame;
}

/** Vertical paint bounds of paragraph borders and shading, in paragraph coordinates. */
export function paragraphFrameBounds(frame: LayoutParagraphFrame, boxHeightPx: number) {
	const leadPx = frame.topPx ?? 0;
	const shadowTopPx = frame.shadowTopPx ?? 0;
	const heightPx = frame.heightPx ?? Math.max(0, boxHeightPx - leadPx);
	return {
		topPx: leadPx + shadowTopPx,
		heightPx: Math.max(0, heightPx - shadowTopPx - (frame.shadowBottomPx ?? 0)),
	};
}

/** Where a cell sits in its row and how it is drawn (borders, shading, padding). */
export interface LayoutCellGeometry {
	xPx: number;
	widthPx: number;
	paddingLeftPx: number;
	paddingRightPx: number;
	borders?: import('./input').LayoutCellBorders;
	/** Edges hidden inside a vertical merge, drawn where a page break cuts it. */
	mergeEdges?: import('./input').LayoutCellBorders;
	/** A cell a vertical merge covers below its first row, holding none of the merge's text. */
	mergeContinuation?: true;
	/** First source paragraph of the logical cell, shared across rows and page fragments. */
	mergeOriginId?: string;
	shading?: string;
	verticalAlign?: 'top' | 'center' | 'bottom';
	/** Height of the cell's content (with its top and bottom padding), for vertical alignment. */
	contentHeightPx: number;
	/** Nested frame side borders are already included in source-coordinate content insets. */
	borderInsetsReserved?: boolean;
	/** Paint patterned vertical strokes at the gridline, independent of text inset geometry. */
	patternLeftOffsetPx?: number;
	patternRightOffsetPx?: number;
	/** Distance between the upper border and the content edge, before its border is added. */
	borderTopMarginPx?: number;
	alignmentHeightPx?: number;
	/** Rows covered by a vertical merge that starts in this cell; its alignment spans them all. */
	mergeRows?: number;
	/** Rotated text origin relative to the cell's outer edge in this page fragment. */
	textRotation?: {
		degrees: 90 | 270;
		xPx: number;
		yPx: number;
		lengthPx: number;
		cellHeightPx: number;
	};
	/** Rotated text uses this physical frame in cell coordinates. */
	textFrame?: LayoutCellTextFrame;
}

export interface LayoutCellTextFrame {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
	rotation: 90 | 270;
}

/** Map horizontal flow coordinates into the cell's physical axes. */
export function cellTextFrameTransform(
	frame: LayoutCellTextFrame,
): [number, number, number, number, number, number] {
	const { xPx, yPx, widthPx, heightPx, rotation } = frame;
	return rotation === 90 ? [0, 1, -1, 0, xPx + widthPx, yPx] : [0, -1, 1, 0, xPx, yPx + heightPx];
}

export interface LayoutTableRowBox {
	yPx: number;
	heightPx: number;
	/** True when this row is a repeated header copy rather than the row's first placement. */
	repeated: boolean;
	cells: LayoutParagraphBox[][];
	/** Per-cell position and appearance, parallel to `cells`. */
	geometry?: LayoutCellGeometry[];
	/** Decorative nested frames, relative to each cell content origin. Text remains in cells. */
	cellTables?: LayoutTableBox[][];
}

export interface LayoutTableBox {
	kind: 'table';
	blockId: string;
	/** Offset from the column's left edge (table indent or alignment). */
	xPx?: number;
	widthPx?: number;
	yPx: number;
	heightPx: number;
	rows: LayoutTableRowBox[];
	/**
	 * A floating table (`w:tblpPr`), placed out of the text flow: text on its page wraps around it,
	 * keeping these distances. `xPx`, `yPx` and `widthPx` are always set for one.
	 */
	floating?: {
		topPx: number;
		rightPx: number;
		bottomPx: number;
		leftPx: number;
		/** The horizontal position uses a numeric offset from its anchor. */
		positionedByOffset?: true;
		allowOverlap?: boolean;
		alignH?: import('./input').LayoutTableFloating['alignH'];
		paragraphFrameIndentPx?: number;
		autoParagraphFrameX?: true;
		spaceAfterAbove?: true;
	};
	/** Source outer edges repainted at each measured nested physical fragment. */
	fragmentEdges?: {
		top: (import('./input').LayoutBorder | undefined)[];
		bottom: (import('./input').LayoutBorder | undefined)[];
	};
}

export type LayoutBlockBox = LayoutParagraphBox | LayoutTableBox;

/** Whether a box takes room in its column's flow (floating tables and text frames do not). */
export function inFlow(block: LayoutBlockBox): boolean {
	return !block.floating;
}

export interface LayoutColumnBox {
	xPx: number;
	widthPx: number;
	blocks: LayoutBlockBox[];
	/** Section-owned column band on a page shared by continuous sections. */
	sectionIndex?: number;
	startYPx?: number;
	endYPx?: number;
	separator?: boolean;
}

export interface LayoutPageBox {
	drawingSizePage?: import('./float-relative-size').DrawingSizePage;
	index: number;
	/** Index into the input sections this page belongs to. */
	sectionIndex: number;
	/** All sections contributing to this physical page, in flow order. */
	sectionIndices?: number[];
	/** Zero-based position of this page within its section (for first-page headers and numbering). */
	pageInSection: number;
	/** A page left blank to put the next section on its side; Word draws no header or footer on it. */
	blank?: true;
	widthPx: number;
	heightPx: number;
	marginTopPx: number;
	marginRightPx: number;
	marginBottomPx: number;
	marginLeftPx: number;
	/** Minimum bottom inset to clear this physical page's footer, including the footer distance. */
	footerInsetPx?: number;
	columns: LayoutColumnBox[];
	columnSeparator?: boolean;
	/** Floating pictures on this page, in page coordinates (CSS pixels from the sheet's top-left). */
	floats?: LayoutFloatBox[];
	/** Footnotes at the bottom of the page, in reference order; `yPx` values are within the area. */
	footnotes?: LayoutFootnoteBox[];
	/** Maximum column height of an independently balanced native footnote area. */
	footnoteHeightPx?: number;
	/** Selected custom story; absent means the default rule, empty means no separator. */
	footnoteSeparator?: FootnoteSeparatorBox;
	/** Legacy Word attaches independently bottom-aligned note areas to individual body columns. */
	footnoteColumnAreas?: {
		columnIndex: number;
		xPx: number;
		widthPx: number;
		yPx: number;
		heightPx: number;
		continued: boolean;
		separator?: FootnoteSeparatorBox;
	}[];
}

/** A custom footnote separator story as laid out above a page's notes. */
export interface FootnoteSeparatorBox {
	heightPx: number;
	paragraphs: LayoutParagraphBox[];
	/**
	 * Room kept under the notes. Before compatibility mode 15 Word keeps the height of the
	 * continuation notice below the notes of every page that has some, continued or not.
	 */
	trailingPx?: number;
}

/** Room a page keeps under its footnotes (the legacy continuation notice). */
export function footnoteTrailingPx(page: LayoutPageBox): number {
	return Math.max(
		page.footnoteSeparator?.trailingPx ?? 0,
		...(page.footnoteColumnAreas ?? []).map((area) => area.separator?.trailingPx ?? 0),
	);
}

export interface LayoutFootnoteBox {
	xPx?: number;
	widthPx?: number;
	columnIndex?: number;
	/** Internal token cursors for reflowing the remaining source across unequal note columns. */
	sourceTokenStarts?: Record<string, number>;
	/** Offsets within the start tokens of paragraphs continued inside an oversized word. */
	sourceTokenOffsets?: Record<string, number>;
	/** First unplaced source row of each continued table. */
	sourceRowStarts?: Record<string, number>;
	id: string;
	/** This fragment continues the same note from an earlier page or a legacy body column. */
	continued?: boolean;
	/** Top of this note within the footnote area (below the separator). */
	yPx: number;
	heightPx: number;
	paragraphs: LayoutParagraphBox[];
	/** Ordered story boxes when the note includes tables. */
	blocks?: LayoutBlockBox[];
}

/** Keep the direct paragraphs available to callers of the paragraph-only layout API. */
export function noteBoxes(blocks: LayoutBlockBox[]): {
	blocks: LayoutBlockBox[];
	paragraphs: LayoutParagraphBox[];
} {
	return { blocks, paragraphs: blocks.filter((block) => block.kind === 'paragraph') };
}

export interface LayoutFloatBox {
	/** The page bottom limited the authored vertical offset of this body picture. */
	bottomClamped?: true;
	/** `allowOverlap="0"`: Word keeps later drawings on the page clear of this one. */
	allowOverlap?: false;
	relativeHeight?: number;
	altText?: string;
	transform?: import('../drawing-arrange').DrawingTransform;
	blockId: string;
	/** Which of the anchor paragraph's floating pictures this is, in run order. */
	index: number;
	/** Top-left of the frame the picture's offsets are measured from (`wp:positionH/V` origin). */
	originXPx: number;
	originYPx: number;
	relativeFromV?: string;
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
	pictureFill?: Extract<import('../../drawingml/types').DrawingFill, { kind: 'picture' }>;
	shadow?: import('../../drawingml/drawing-shadow').DrawingSvgShadow;
	partName: string;
	contentType: string;
	/** A drawing shape painted as SVG (it has no media part); the print view draws it like a chart. */
	chart?: NonNullable<import('./input').LayoutObject['chart']>;
	/** The shape's text box content, drawn over its shape. */
	textBox?: import('../inline-model').TextBoxContent;
	textBoxLayout?: import('./text-box-layout').TextBoxLayout;
	groupTextBoxes?: import('./shape-paint').GroupTextBoxPaint[];
	behindText: boolean;
	/** `wp:wrapSquare`, `wrapTopAndBottom`â€¦ (`none` floats over or behind the text). */
	wrap?: string;
	/** `wrapText`: which sides of the picture text may use (bothSides, left, right, largest). */
	wrapText?: string;
	/** Clear space left and right of the object for wrapping text, from `distL`/`distR` and `effectExtent`. */
	wrapSidesPx?: { left: number; right: number };
	/** Clear space above and below the object for wrapping text, from `distT`/`distB` and `effectExtent`. */
	wrapVerticalPx?: { top: number; bottom: number };
	wrapPolygon?: NonNullable<import('../inline-model').PicturePlacement['wrapPolygon']>;
	/** Laid out in its table cell: the cell's text wraps around it, the page's other text does not. */
	inCell?: true;
	/**
	 * In All Markup, a drawing inside a tracked insertion, deletion or move: how it is marked, and
	 * where its anchor sits in its paragraph's source text (for the change bar beside that line).
	 */
	revision?: { style: import('../review-colors').InlineRevisionStyle; anchorOffset: number };
}

export interface LayoutResult {
	pages: LayoutPageBox[];
	/** Honest, human-readable notes on approximations relative to Word (see docs/parity-roadmap.md Â§3). */
	approximations: string[];
}

/** Shared row alignment for projected text and recursive decorative cell contents. */
export function cellVerticalOffset(geometry: LayoutCellGeometry, rowHeightPx: number): number {
	const free = Math.max(0, (geometry.alignmentHeightPx ?? rowHeightPx) - geometry.contentHeightPx);
	return geometry.verticalAlign === 'center'
		? free / 2
		: geometry.verticalAlign === 'bottom'
			? free
			: 0;
}
