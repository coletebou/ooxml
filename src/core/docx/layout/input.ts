/**
 * Engine-side input contracts. These are intentionally a separate type family
 * from `@christophervr/docx-core`'s `DocumentModel`: several fields here
 * (keepNext, cantSplit, tblHeader, explicit page/column breaks, sections,
 * columns) are not yet represented in the shared model. `adapter.ts` maps
 * what the current model exposes and leaves the rest at their (Word-default)
 * fallback, so the pipeline keeps compiling as other agents add model
 * fields, and nothing here ever reads `(x as any)`.
 */
import type { SignedTwips, TextRun, Twips } from '../index';
import type { NumberTypography } from '../number-typography';

export interface LayoutRun extends NumberTypography {
	text: string;
	revisionSessionId?: string;
	formattingSessionId?: string;
	/** Footnote referenced by this run; its note starts on the page containing this marker. */
	footnoteReferenceId?: string;
	/** Omit from layout while retaining its text length in source ranges for following runs. */
	hidden?: boolean;
	/** Source length when displayed text is absent or generated; otherwise defaults to text.length. */
	sourceLength?: number;
	/** The layout engine has no automatic hyphenation rules for this run's proofing language. */
	suppressAutoHyphens?: true;
	bold?: boolean;
	italic?: boolean;
	fontFamily?: string;
	/** The document's font family before choosing a substitute for a glyph. */
	authoredFontFamily?: string;
	fontFallback?: import('../font-table').FontFallback;
	/** Points, matching `TextRun.fontSize` in docx-core. */
	fontSizePt?: number;
	/** Draw the text at its size without letting it determine the line's height. */
	keepLineSpacing?: true;
	/** Complex-script point size of a manual line break written to PDF. */
	lineBreakFontSizeComplexScriptPt?: number;
	textScalePercent?: number;
	fitText?: NonNullable<TextRun['fitText']>;
	emphasis?: NonNullable<TextRun['emphasis']>;
	eastAsianLayout?: NonNullable<TextRun['eastAsianLayout']>;
	ligatures?: import('../ligatures').Ligatures;
	smallCaps?: boolean;
	/** Effective language when the run uses All caps, including for generated field text. */
	capsLanguage?: string;
	characterSpacingPx?: number;
	snapToGrid?: false;
	kerningThresholdPt?: number;
	/** Positive raises the baseline, negative lowers it. */
	positionPx?: number;
	/** A hard page/column break placed immediately after this run's text. */
	breakAfter?: 'page' | 'column';
	/** An inline picture: occupies its size on the line (`text` is empty). */
	object?: LayoutObject;
	/** Generated text (a list label) that is not part of the paragraph's own characters. */
	synthetic?: boolean;
	/** A visible `w15:appearance="tags"` boundary, measured without consuming source text. */
	contentControlTag?: 'start' | 'end';
	/**
	 * A tag that directly follows the end of an untagged inline content control: Word leaves it
	 * out of the width it checks when it breaks the line, then draws the line compressed (#415).
	 */
	contentControlTagUncounted?: true;
	/** A paragraph, row or cell tag. Its closing edge has the same label slot as its opening edge. */
	blockContentControlTag?: true;
	/** Generated list marker; the remaining characters in this run are its separator. */
	marker?: {
		length: number;
		bullet?: true;
		alignment: 'left' | 'center' | 'right';
		/** Picture bullet: the marker occupies this width instead of its fallback glyph's. */
		widthPx?: number;
		/** Picture bullet: the picture drawn in place of the glyph, its bottom on the baseline. */
		picture?: LayoutObject;
		/** Enabled `w:legacy`: the separator ends `indentPx` after the number's start, and `spacePx` at least after its end. */
		legacy?: { indentPx: number; spacePx: number };
	};
	/** Superscript or subscript: drawn smaller and raised or lowered (note marks are superscript). */
	script?: 'super' | 'sub';
	/** `w14:shadow`: the room its blur and offset take above and below the line (EMU, 60000ths of a degree). */
	textShadow?: TextRun['textShadow'];
	/** `w14:glow`: the room its radius takes above and below the line (EMU). */
	textGlow?: TextRun['textGlow'];
	/** `w14:reflection`: the room its visible part takes below the line. */
	textReflection?: TextRun['textReflection'];
	textScene3d?: TextRun['textScene3d'];
	textEffects?: LayoutTextEffects;
	/** `#rrggbb`, display only. */
	color?: string;
	/** `#rrggbb` shading behind the run's text, display only (Word's form field shading). */
	background?: string;
	textBorder?: LayoutParagraphBorder;
	reviewStyle?: import('../review-colors').InlineRevisionStyle;
	mergeField?: true;
	/** The result of a PAGE, NUMPAGES or SECTIONPAGES field, which a header or footer fills per page. */
	pageField?: true;
	/** `w:ptab`: the run's tabs go to a fixed point of the line, whatever the tab stops. */
	positionalTab?: TextRun['positionalTab'];
	underline?: boolean;
	/** `w:u/@w:color` (or its theme colour), when the underline is not drawn in the text colour. */
	underlineColor?: string;
	strike?: boolean;
	/** `w:dstrike`, with `strike` set: two lines in place of one. */
	doubleStrike?: true;
	/**
	 * The East Asian language whose kinsoku set governs this run's characters (from the resolved
	 * `w:lang/@w:eastAsia`); absent, the run's characters are never kept off a line start or end.
	 */
	kinsokuLanguage?: import('../../text/kinsoku').KinsokuLanguage;
	/** Proofing language inherited from the Word run, for automatic hyphenation. */
	language?: string;
	/** Source run properties that distinguish PDF text runs with the same font metrics. */
	textRunProperties?: string;
	/** Bidirectional embedding (`w:dir`) and override (`w:bdo`) wrappers around this run, outermost first. */
	bidiControls?: readonly import('../../text/bidi').BidiControl[];
	/** Run-level RTL flag (`w:rtl`). */
	rtl?: boolean;
}

/** Word's legacy text effects (`w:outline`, `w:shadow`, `w:emboss`, `w:imprint`). */
export interface LayoutTextEffects {
	outline?: true;
	shadow?: true;
	emboss?: true;
	imprint?: true;
}

/** A picture's package part and size in CSS pixels; the engine never loads its bytes. */
export interface LayoutObject {
	altText?: string;
	transform?: import('../drawing-arrange').DrawingTransform;
	inlinePictureFrame?: NonNullable<
		ReturnType<typeof import('../drawing-transform').inlinePictureFrame>
	>;
	pictureFill?: Extract<import('../../drawingml/types').DrawingFill, { kind: 'picture' }>;
	shadow?: import('../../drawingml/drawing-shadow').DrawingSvgShadow;
	/** A picture's border, outline shape, glow, soft edge, reflection and baked colour effects. */
	look?: import('../picture-look').PictureLook;
	/**
	 * The frame Print Layout draws the picture in (`picture-frame-svg.ts`): its outline shape,
	 * border and effects, with the picture as the paint `url(#docx-picture-frame-picture)`.
	 */
	frameSvg?: string;
	/** A picture's bevel and 3-D camera, which Print Layout draws over its frame. */
	picture3d?: import('../inline-model').InlineImage['picture3d'];
	partName: string;
	contentType: string;
	widthPx: number;
	heightPx: number;
	/** How far the object extends below the baseline (an equation's descent); 0 sits on it. */
	descentPx?: number;
	/** The inline shape's effect bounds extend its line box beyond the drawing. */
	inlineEffectExtentPx?: Partial<
		NonNullable<import('../inline-model').InlineImage['inlineEffectExtentPx']>
	>;
	/**
	 * A chart drawn at this size: the painted SVG markup, or only its frame label.
	 * `shape` marks a drawing shape painted the same way, whose outline may reach
	 * past its box and which has no chart background; `textColor` is the colour of its text box
	 * paragraphs where their runs set none; `rotation` is the shape's own rotation in degrees (clockwise),
	 * which turns that text with it; `ink` marks ink, which the Draw tab's tools work on.
	 */
	chart?: {
		svg?: string;
		label: string;
		shape?: true;
		/** A WordprocessingML shape group; supported closed paths can use Word's page coordinates. */
		groupShape?: true;
		lockedCanvas?: true;
		textColor?: string;
		rotation?: number | undefined;
		/** Paint for an unrotated rectangle or level line that can use Word's page coordinates. */
		pageShape?: { kind: 'line' | 'rect'; legacyVml?: true } & Pick<
			import('../shape-svg').ShapeAppearance,
			'fill' | 'stroke' | 'strokeWidthPx' | 'lineCap' | 'strokeJoin'
		>;
		ink?: true;
		equation?: true;
	};
	/** A shape's text box content, drawn over its shape by the views that have no `textBoxLayout`. */
	textBox?: import('../inline-model').TextBoxContent;
	/** That content laid out by this engine inside the shape (`text-box-layout.ts`), for Print Layout. */
	textBoxLayout?: import('./text-box-layout').TextBoxLayout;
	/** Independently formatted lines in an equation field or phonetic guide. */
	inlineText?: import('./text-box-layout').TextBoxLayout;
	/** Child text boxes of a `wpg:wgp` group, laid out inside their respective child shapes. */
	groupTextBoxes?: import('./shape-paint').GroupTextBoxPaint[];
	/** Native note separator rule, drawn without loading a media part. */
	noteSeparator?: 'separator' | 'continuationSeparator';
	/** A legacy checkbox drawn at its authored size. Shading is for the screen view only. */
	formCheckbox?: true;
	/** An explicitly sized legacy checkbox contributes line metrics at its authored size. */
	fixedFormCheckboxSize?: true;
	/** An auto-sized legacy checkbox uses its run font metrics in measured modern cases. */
	autoFormCheckboxUsesBoxFontMetrics?: true;
	/**
	 * A horizontal line (`v:rect` with `o:hr`): `heightPx` of this object is the line's room, the
	 * rule is `rule.heightPx` thick, `fraction` of the column wide (the layout sets `widthPx`).
	 */
	rule?: {
		heightPx: number;
		color: string;
		fraction: number;
		shaded: boolean;
	};
}

/** Paint and any extent set by fitting the shape to its text. */
export type LayoutFloatPaint = Pick<
	LayoutObject,
	'chart' | 'textBox' | 'textBoxLayout' | 'groupTextBoxes'
> &
	Partial<Pick<LayoutObject, 'widthPx' | 'heightPx'>>;

/** A floating picture anchored to a paragraph (`wp:anchor`), positioned on the page. */
export interface LayoutFloat extends LayoutObject {
	effectExtentPx?: import('../inline-model').PicturePlacement['effectExtentPx'];
	/** Rebuilds a relative-sized drawing at its physical extent, including text and effects. */
	alignToTwips?: true;
	/** In mixed alignment and offset positioning, Word measures the offset from the effect box. */
	offsetFromEffectBounds?: true;
	relativeHeight?: number;
	relativeSize?: import('../inline-model').DrawingRelativeSize;
	/** Repaint drawings whose geometry or text must fit their resolved size. */
	paintAtSize?: (widthPx: number, heightPx: number) => LayoutFloatPaint;
	/** Which of the paragraph's floating pictures this is, in run order. */
	index?: number;
	/** `wp:positionH/@relativeFrom`: page, margin, column, leftMargin, rightMargin, characterâ€¦ */
	relativeFromH?: string;
	alignH?: 'left' | 'center' | 'right' | 'inside' | 'outside';
	offsetXPx?: number;
	/** `wp:positionV/@relativeFrom`: page, margin, paragraph, line, topMargin, bottomMarginâ€¦ */
	relativeFromV?: string;
	alignV?: 'top' | 'center' | 'bottom' | 'inside' | 'outside';
	offsetYPx?: number;
	/** `wp14:pctPosHOffset` / `pctPosVOffset`: the offset as a percentage of its frame. */
	offsetXPercent?: number;
	offsetYPercent?: number;
	/** Clear space left and right of a wrapping object (`distL`/`distR` plus `effectExtent`). */
	wrapSidesPx?: { left: number; right: number };
	wrapVerticalPx?: { top: number; bottom: number };
	wrapPolygon?: NonNullable<import('../inline-model').PicturePlacement['wrapPolygon']>;
	behindText?: boolean;
	wrap?: string;
	/** `wrapText` of a square, tight or through wrap (bothSides, left, right, largest). */
	wrapText?: string;
	/** Where the anchor sits in the paragraph's source text, for `line` and `character` frames. */
	sourceOffset?: number;
	/**
	 * Anchored in a table cell but positioned on the page (`layoutInCell="0"`, honoured before
	 * compatibility mode 15). Otherwise a float in a cell is laid out in it (`cell-floats.ts`).
	 */
	/** `allowOverlap="0"` (float-overlap.ts). */
	allowOverlap?: false;
	layoutInCell?: false;
	/** In All Markup, how the tracked insertion, deletion or move holding the anchor is drawn. */
	reviewStyle?: import('../review-colors').InlineRevisionStyle;
}

/** A paragraph tab stop, positioned from the paragraph's text margin (not its indent). */
export interface LayoutTabStop {
	posPx: number;
	align: 'left' | 'center' | 'right' | 'decimal' | 'bar' | 'clear' | 'start' | 'end' | 'num';
	leader?: 'none' | 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot';
}

/** A paragraph border side: the line and its `w:space` gap to the text. */
export interface LayoutParagraphBorder extends LayoutBorder {
	spacePx: number;
}
export interface LayoutParagraphBorders {
	top?: LayoutParagraphBorder;
	bottom?: LayoutParagraphBorder;
	left?: LayoutParagraphBorder;
	right?: LayoutParagraphBorder;
}

/** A footnote's content, laid out in the page's footnote area. */
export interface LayoutNote {
	id: string;
	paragraphs: LayoutParagraph[];
	/** Ordered story content when the note includes tables. */
	blocks?: LayoutBlock[];
}

export type ParagraphAlign = 'left' | 'center' | 'right' | 'justify';
export type LineSpacingRule = 'auto' | 'exact' | 'atLeast';

/** Document automatic-hyphenation settings copied onto paragraphs where hyphenation is active. */
export interface LayoutHyphenation {
	/** `w:hyphenationZone` in twips; defaults to Word's 360 twips (0.25 in) when omitted. */
	zoneTwips?: Twips;
	/** `w:consecutiveHyphenLimit`: max consecutive auto-hyphenated lines (0 or omitted = unlimited). */
	consecutiveLimit?: number;
	/** `w:doNotHyphenateCaps`: skip ALL-CAPS words during automatic hyphenation. */
	doNotHyphenateCaps?: boolean;
	/** Word's hyphenation patterns: US English, and French for runs in French (by language). */
	englishDictionary?: import('../../text/hyphenation').HyphenationDictionary;
}

/** A text frame (`w:framePr`) placing one or more consecutive paragraphs out of the text flow. */
export interface LayoutTextFrame {
	/** Explicit width in px; a single paragraph can auto-size within the column. */
	widthPx?: number;
	/** Explicit frame height in px, governed by `heightRule`. */
	heightPx?: number;
	heightRule?: 'auto' | 'exact' | 'atLeast';
	relativeFromH: 'page' | 'margin' | 'column';
	alignH?: 'left' | 'center' | 'right' | 'inside' | 'outside';
	offsetXPx: number;
	/** `paragraph` is the current vertical flow cursor (`vAnchor="text"` or `yAlign="inline"`). */
	relativeFromV: 'page' | 'margin' | 'paragraph';
	alignV?: 'top' | 'center' | 'bottom' | 'inside' | 'outside';
	offsetYPx: number;
	/** Horizontal distance kept between the frame and wrapped text (`w:hSpace`). */
	hSpacePx: number;
	/** Vertical distance kept between the frame and wrapped text (`w:vSpace`). */
	vSpacePx: number;
	/** Minimum available space (px) Word needs to wrap lines beside this frame. */
	wrapSideWidthPx?: number;
	/** `around` wraps beside, `notBeside` clears both sides, `none` leaves text unwrapped. */
	wrap: 'around' | 'notBeside' | 'none';
}

export interface LayoutParagraph {
	/**
	 * A header or footer paragraph: Word may break its lines at the edges of a page number field
	 * (R-champs-dynamiques-17: « 10/ » | « 12 » in a footer, never in the body).
	 */
	breaksAtPageFields?: true;
	/** Paragraph text inside a table cell. */
	inTableCell?: true;
	/** Word 2013+ measures extra leading for a line containing only a picture from its run font. */
	usePictureRunFontForLeading?: true;
	/** The containing section's document grid, when applied to this paragraph. */
	lineGridPitchPx?: number;
	/** This paragraph opted out of the containing section's document grid. */
	snapToGrid?: false;
	/** Older Word compatibility modes wrap before tightening justified spaces. */
	squeezeJustifiedSpaces?: false;
	/**
	 * Before mode 15, with punctuation compression and a theme East Asian default font: a line of
	 * any alignment keeps its last word when its spaces, each shrunk down to half its font's average
	 * character width, absorb the overflow (#751).
	 */
	squeezeSpacesToHalfAverage?: true;
	/**
	 * Compatibility modes before 15: a tab that reaches past the line's right limit stays on the
	 * line, and the text after it goes on on that line, past the margin, up to the next line break.
	 */
	tabsPastMarginStayOnLine?: true;
	/**
	 * Room from the text's right margin to the page's right edge, for `tabsPastMarginStayOnLine`:
	 * the tab stays on its line only when the first word after it ends before the page edge.
	 */
	pageEdgeRoomPx?: number;
	/** Soft line breaks leave justified lines at their natural width. */
	doNotExpandShiftReturn?: true;
	/** Omit the width of the final aligned tab when centring or right-aligning a line. */
	forgetLastTabAlignment?: true;
	/** Legacy Word expands a justified last line before a section break. */
	justifySectionEnd?: true;
	/**
	 * What each space of a run of two or more spaces measures: the average character width of its
	 * font (`'average'`) or that many ems (`w:balanceSingleByteDoubleByteWidth`).
	 */
	balancedSpaces?: 'average' | number;
	/** An overstrike operand uses ideographic spaces as fixed-width padding. */
	ideographicSpaceIsPadding?: true;
	/** Mandatory paragraph after a table, outside the preceding table's column balance. */
	afterTableSectionBreak?: boolean;
	kind: 'paragraph';
	id: string;
	runs: LayoutRun[];
	/** The paragraph mark font when it supplies line metrics. */
	emptyLineFont?: import('./measure').LayoutFontSpec;
	/** The paragraph mark font for a last line that holds only the spaces or tabs after the text. */
	blankLastLineFont?: import('./measure').LayoutFontSpec;
	/** The paragraph mark's `w14:shadow`, which makes a line it supplies taller (2159). */
	emptyLineShadow?: LayoutRun['textShadow'];
	/** Font of the trailing space Word writes for the paragraph mark in PDF. */
	paragraphMarkFont?: import('./measure').LayoutFontSpec;
	/** The final line carries only a table cell mark, which can be excluded from row height. */
	hideCellEndMark?: true;
	/**
	 * A footnote paragraph: a page or column break ends its line as a text-wrapping break does,
	 * the paragraph mark taking one more line after a break that ends the paragraph.
	 */
	breaksEndLines?: true;
	align?: ParagraphAlign;
	direction?: 'ltr' | 'rtl';
	spacingBeforeTwips?: Twips;
	spacingAfterTwips?: Twips;
	/**
	 * HTML automatic paragraph spacing, which depends on adjacent body paragraphs. `numId` is set
	 * for a list item, with or without automatic spacing.
	 */
	autoSpacing?: { before?: boolean; after?: boolean; numId?: string };
	/** Computed HTML automatic spacing can be suppressed at turned cell edges. */
	spacingBeforeAuto?: true;
	spacingAfterAuto?: true;
	lineSpacingTwips?: SignedTwips;
	lineSpacingRule?: LineSpacingRule;
	/** Body paragraph line pitch from the section's document grid. */
	gridLinePitchPx?: number;
	indentLeftTwips?: SignedTwips;
	indentRightTwips?: SignedTwips;
	indentStartTwips?: SignedTwips;
	indentEndTwips?: SignedTwips;
	firstLineTwips?: Twips;
	hangingTwips?: Twips;
	/** `w:contextualSpacing`: suppress spacing between paragraphs sharing `styleId`. */
	contextualSpacing?: boolean;
	styleId?: string;
	/** `w:pageBreakBefore`. */
	pageBreakBefore?: boolean;
	/** An empty page section marker that must never spill onto a page of its own. */
	beforePageSectionBreak?: true;
	/** A manual page break at this section boundary either ends here or carries the mark over. */
	terminalSectionPageBreak?: 'absorb' | 'splitMark';
	/** `w:keepNext`: keep this paragraph on the same page as the block after it. */
	keepNext?: boolean;
	/** `w:keepLines`: never split this paragraph's own lines across pages. */
	keepLines?: boolean;
	/** `w:widowControl`; Word's document default is on. Undefined means on. */
	widowControl?: boolean;
	/** Floating pictures anchored in this paragraph. */
	floats?: LayoutFloat[];
	/** Page flow can open a continuation for a wrapping picture after this paragraph's last break. */
	allowWrappingPictureContinuation?: true;
	/** Custom tab stops (`w:tabs`). */
	tabStops?: LayoutTabStop[];
	defaultTabStopPx?: number;
	/** Footnotes referenced here. Runs identify their marker; unanchored notes use the first line. */
	footnotes?: LayoutNote[];
	/** Border lines around the paragraph, with each side's gap to the text. */
	borders?: LayoutParagraphBorders;
	borderJoinNext?: boolean;
	/** The `w:space` of a `between` border kept under a paragraph that joins the next one. */
	borderGapBelowPx?: number;
	/** `#rrggbb` shading behind the paragraph. */
	shading?: string;
	/** `w:kinsoku w:val="0"`: no line-start or line-end prohibition (on when absent). */
	kinsoku?: false;
	/** `w:autoSpaceDE w:val="0"` / `w:autoSpaceDN w:val="0"`: no space between East Asian text and Western letters / digits. */
	autoSpaceDE?: false;
	autoSpaceDN?: false;
	/** `w:overflowPunct w:val="0"`: no line-end punctuation hangs past the margin. */
	overflowPunct?: false;
	/** The document's kinsoku settings (settings.xml), copied onto each paragraph that uses them. */
	kinsokuSettings?: import('../../text/kinsoku').KinsokuSettings;
	/** Active automatic hyphenation settings (present when `w:autoHyphenation` is on and not suppressed). */
	hyphenation?: LayoutHyphenation;
	/** `w:framePr` (non-drop-cap): positioned text frame; consecutive matching frames group together. */
	textFrame?: LayoutTextFrame;
}

/** A resolved cell border, ready to draw. */
export interface LayoutBorder {
	/** The drawn width: the bands and gaps a compound rule paints, and the weight edges compare by. */
	widthPx: number;
	/**
	 * The room a row reserves for this border as a cell's top or bottom edge, where it differs from
	 * the drawn width (a double rule's nominal 3 x sz / 8 pt). Read through `reservedBorderPx`.
	 */
	reservePx?: number;
	/** The border casts a shadow (`w:shadow`) to the right and below, as wide as the line. */
	shadow?: true;
	style: 'solid' | 'double' | 'dotted' | 'dashed';
	color: string;
	/** The authored WordprocessingML dashSmallGap variant. */
	shortDash?: true;
	/** Alternating stroke and gap widths, ordered from the outside of the frame in. */
	compound?: readonly number[];
}
export interface LayoutCellBorders {
	top?: LayoutBorder;
	right?: LayoutBorder;
	bottom?: LayoutBorder;
	left?: LayoutBorder;
}
export interface LayoutCellPadding {
	top: number;
	right: number;
	bottom: number;
	left: number;
}

export interface LayoutTableCell {
	paragraphs: LayoutParagraph[];
	/** Quarter turn of this table cell's text in page coordinates. */
	textRotation?: 90 | 270;
	/** Source merge provenance, retained for bounded paragraph-keeping admission. */
	gridSpan?: number;
	/** Top and bottom edges hidden inside a vertical merge, drawn where a page break cuts it. */
	mergeEdges?: LayoutCellBorders;
	/** The stronger of the two edges a merge hides between this row and the one above: its room. */
	mergeRoomTop?: LayoutBorder;
	verticalMerge?: 'restart' | 'continue';
	/** First source paragraph of the cell owning this vertical merge. */
	mergeOriginId?: string;
	/** Continuation carries just an unformatted source paragraph mark. */
	bareMergeMark?: true;
	/**
	 * A continuation cell that the table grid merges with a cell above. Word sizes the row without its
	 * paragraphs, whatever they hold. `false` is a continuation in a nested table, which has no
	 * merged-row growth, so its lines still make room for the merged text.
	 */
	mergedContinuation?: boolean;
	/** Rows a vertical merge starting at this cell covers (2 or more), for vertical alignment. */
	rowSpan?: number;
	/** Source child order including read-only nested table stories. */
	blocks?: LayoutBlock[];
	/** Column width in CSS pixels; undefined cells share the row's remaining width evenly. */
	widthPx?: number;
	/** Left edge from the table's left, from the table grid (merged cells span grid columns). */
	xPx?: number;
	/** AutoFit input: the preferred width (`w:tcW`) in pixels, or as a fraction of the table width. */
	preferredWidthPx?: number;
	preferredFraction?: number;
	/** AutoFit input: `w:noWrap` protects a fixed preferred width or unwrapped content. */
	noWrap?: true;
	/** `w:doNotUseHTMLParagraphAutoSpacing`: add paragraph after+before spacing inside the cell (#604). */
	addParagraphSpacing?: true;
	/** Cell margins (`w:tcMar`, else the table default); content is inset by them. */
	padding?: LayoutCellPadding;
	borders?: LayoutCellBorders;
	/** `#rrggbb` shading fill. */
	shading?: string;
	verticalAlign?: 'top' | 'center' | 'bottom';
}

export interface LayoutTableRow {
	/** A fixed row within an otherwise AutoFit table keeps the original grid. */
	fixedGrid?: true;
	cells: LayoutTableCell[];
	/** Source height provenance, including zero heights not retained by the existing box adapter. */
	heightSpecified?: boolean;
	/** `w:trPr/w:cantSplit`: this row must stay on one page. */
	cantSplit?: boolean;
	/** `w:trHeight`: a minimum (`atLeast`) or fixed (`exact`) row height. */
	heightPx?: number;
	heightRule?: 'atLeast' | 'exact';
	/** Box height needed by a vertical merge, including padding and the top edge. */
	mergedMinimumHeightPx?: number;
	/** Minimum row space when every cell is vertically merged and a cell mark is hidden. */
	mergedRowMark?: { paragraph: LayoutParagraph; topBorderPx: number };
	/** `w:trPr/w:tblHeader`: repeat this row at the top of every page the table continues onto. */
	isHeader?: boolean;
	/** `w:gridBefore` / `w:gridAfter`: grid columns left empty before the first and after the last cell. */
	gridBefore?: number;
	gridAfter?: number;
	/** `w:wBefore` / `w:wAfter`: preferred widths of those empty columns, for AutoFit. */
	widthBeforePx?: number;
	widthAfterPx?: number;
}

export interface LayoutTable {
	kind: 'table';
	id: string;
	rows: LayoutTableRow[];
	/** Total grid width, for aligning the table in its column. */
	widthPx?: number;
	/**
	 * A fixed table with a percentage `w:tblW`: its columns scale to this fraction of the column it
	 * is laid out in.
	 */
	fixedWidthFraction?: number;
	/**
	 * Before compatibility mode 15: the first cell's left and last cell's right margin, added to
	 * the column before taking `fixedWidthFraction` of it.
	 */
	fixedLegacyMarginsPx?: number;
	/** `w:tblInd`: offset from the column's left edge. */
	indentPx?: number;
	/** Legacy left-justified tables align the first cell's text with the authored indent. */
	alignFirstCellText?: true;
	/**
	 * Before compatibility mode 15, Word splits a row where its cells run out of room: widow and
	 * orphan control and keep-with-next chains between the paragraphs of a cell do not move the cut.
	 */
	rowSplitIgnoresParagraphKeeps?: true;
	/**
	 * Before compatibility mode 15, Word starts a table whose rows are all header rows where it
	 * stands and splits it like any other table, instead of moving it to the next page.
	 */
	allHeaderTableStaysInPlace?: true;
	/** `w:jc` on the table. */
	alignment?: 'left' | 'center' | 'right';
	/**
	 * Set for an AutoFit table (`w:tblLayout` not `fixed`): its columns are sized from their
	 * content when it is placed (table-autofit.ts), replacing the grid widths above.
	 */
	autofit?: LayoutTableAutofit;
	/** `w:tblpPr`: the table is placed out of the text flow and text wraps around it. */
	floating?: LayoutTableFloating;
}

/** A floating table's frame, in the terms floating pictures use (floats.ts). */
export interface LayoutTableFloating {
	allowOverlap?: boolean;
	keepWhole?: true;
	/** For a paragraph-framed table, the left edge's offset from its authored frame origin. */
	paragraphFrameIndentPx?: number;
	/** A zero page-relative paragraph frame position can align beside the text column. */
	autoParagraphFrameX?: true;
	relativeFromH: 'page' | 'margin' | 'column';
	alignH?: 'left' | 'center' | 'right' | 'inside' | 'outside';
	offsetXPx: number;
	/** Outer cell margins overhanging the horizontal anchor in compatibility modes before 15. */
	outerCellMarginsPx?: { left: number; right: number };
	/** `paragraph` is the paragraph that follows the table, where the table sits in the flow. */
	relativeFromV: 'page' | 'margin' | 'paragraph';
	alignV?: 'top' | 'center' | 'bottom' | 'inside' | 'outside';
	offsetYPx: number;
	/** Distance kept between the table and the text wrapped around it. */
	distance: { topPx: number; rightPx: number; bottomPx: number; leftPx: number };
	/** Before mode 15, a paragraph's last line fits above the table only with its spacing after. */
	spaceAfterAbove?: true;
}

export interface LayoutTableAutofit {
	/** Grid columns. */
	columns: number;
	/** Preferred table width (`w:tblW`): pixels, or a fraction of the text column. */
	widthPx?: number;
	widthFraction?: number;
	/** Resolve an AutoFit nested table inside the painted width of its enclosing AutoFit cell. */
	fitParentCell?: true;
	/** Compatibility modes before 15 let the cells' outer margins overhang the text column. */
	legacyMargins?: boolean;
	/**
	 * A centred legacy table that a table style or indent applies to: Word does not move it, but
	 * AutoFit content with no preferred width still takes its left cell margin too.
	 */
	leftMarginRoom?: true;
}

export type LayoutBlock = LayoutParagraph | LayoutTable;

export interface LayoutPageGeometry {
	widthPx: number;
	heightPx: number;
	marginTopPx: number;
	marginRightPx: number;
	marginBottomPx: number;
	marginLeftPx: number;
	/** Physical paper and margins when this geometry is a story's measuring surface. */
	drawingSizePage?: import('./float-relative-size').DrawingSizePage;
}

export interface LayoutColumns {
	count: number;
	gapPx: number;
	separator?: boolean;
	/**
	 * Explicit column widths and the gap after each column (`w:col`). A column may be shorter than
	 * the page (`heightPx`): a linked text box's box in its chain.
	 */
	widths?: { widthPx: number; gapPx: number; heightPx?: number }[];
}

export interface LayoutSection {
	/** Native mode15 column area, independent of the reference body column. */
	footnoteColumns?: LayoutColumns;
	/** Native Word mode15 repeats the normal story on continued pages. */
	modernFootnoteSeparator?: boolean;
	/** `doNotUseHTMLParagraphAutoSpacing`: add the space after and before instead of the larger. */
	addParagraphSpacing?: boolean;
	/** Compatibility mode before 15: `pageBreakBefore` keeps the space before at the page top. */
	keepSpaceBeforePageBreak?: boolean;
	/** Move a whole keepNext paragraph with its follower instead of moving its last lines. */
	keepNextParagraphsWhole?: true;
	/** The last section of the document: a page break ending its last paragraph starts no page (#438). */
	endsDocument?: true;
	/** A terminal column break was superseded by the following continuous section boundary. */
	endsWithIgnoredColumnBreak?: true;
	/** Move the automatically hyphenated word (`true`) or its entire line to the next track. */
	suppressTrackBottomHyphenation?: true | 'moveLine';
	/** Mode 15 limits paragraph-relative wrapping floats to the body text area. */
	keepWrappingFloatsAboveBottomMargin?: true;
	/** Mode 15 fits a body paragraph's last space after above the notes separator; earlier modes let it run in. */
	spacingAfterAboveNotes?: true;
	/** Legacy Word moves a non-wrapping sibling with text displaced sideways by wrapping floats. */
	nonWrappingFloatsFollowText?: true;
	/** Before mode 15 a paragraph's last line, even an empty mark, fits above a top-and-bottom drawing only with its spacing after. */
	spacingAfterAboveTopAndBottom?: true;
	/** Before mode 15 a paragraph's last line beside a wrapped picture fits above the bottom margin only with its spacing after. */
	spacingAfterBesideWrapAtBottom?: true;
	/** Space after (px) of the previous section's last paragraph, which collapses with this one's first. */
	leadingSpacingAfterPx?: number;
	/** Measured Word compatibility modes 12 and 14 attach notes to body columns. */
	legacyFootnoteColumns?: boolean;
	/** Measured mode 14 can defer a later note while keeping its reference line. */
	legacyLaterFootnoteReference?: boolean;
	footnoteSeparators?: {
		separator?: LayoutParagraph[];
		continuationSeparator?: LayoutParagraph[];
		continuationNotice?: LayoutParagraph[];
	};
	page: LayoutPageGeometry;
	columns?: LayoutColumns;
	blocks: LayoutBlock[];
	/** How this section begins relative to the previous one; the first section is always a fresh page. */
	break?: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage';
	/** `w:vAlign`: where content sits vertically on each page of the section. */
	verticalAlign?: 'top' | 'center' | 'both' | 'bottom';
	/**
	 * A header, footer or note laid out as a section: its drawings wrap its text only through
	 * `story-flow.ts`, which follows the story rules (behind-text tight pictures do not wrap it).
	 */
	story?: true;
}

/**
 * How a `w:cantSplit` ("keep row together") table row taller than an empty page/column is handled:
 * - `'split'` (default, LibreOffice behaviour): ignore `cantSplit` for the oversized row and split
 *   it across pages so content is not clipped or lost.
 * - `'clip'` (Microsoft Word behaviour): move the row whole to a fresh page and clip the overflow
 *   at the bottom of that page.
 */
export type OversizedCantSplitRow = 'split' | 'clip';

export interface LayoutDocumentInput {
	sections: LayoutSection[];
	/** Whether a blank page precedes a section, from page numbers (physical parity by default). */
	blankPageBefore?: (pages: import('./result').LayoutPageBox[], sectionIndex: number) => boolean;
	/** Resolves numbering restarts for placements that use the page's displayed parity. */
	pageNumberValues?: (pages: import('./result').LayoutPageBox[]) => readonly number[];
	/** Expands the vertical body margins to clear the page's in-flow header and footer. */
	storyMargins?: StoryMargins;
	/** Resolves header and footer wrap geometry during pagination, using the previous pass for fields. */
	storyWrap?: (previousPages: import('./result').LayoutPageBox[]) => StoryExclusions;
	/** How to paginate a `w:cantSplit` row taller than an empty page/column (`'split'` by default). */
	oversizedCantSplitRow?: OversizedCantSplitRow;
}

export type StoryMargins = (
	pages: import('./result').LayoutPageBox[],
) => Pick<LayoutPageGeometry, 'marginTopPx' | 'marginBottomPx'> & { footerInsetPx?: number };

export type StoryExclusions = (
	pages: import('./result').LayoutPageBox[],
	page: import('./result').LayoutPageBox,
) => readonly import('./wrap').Exclusion[];
