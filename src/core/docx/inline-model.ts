// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Inline pictures and hyperlink targets carried by text runs.
import type { DocxChart } from './chart';
import type { DocxDiagram } from './diagram';
import type { StRelFromH, StRelFromV } from './generated/wml-simple-types';
import type { DrawingTransform } from './drawing-arrange';
import type { ShapeSpec } from './shape-model';
import type { DrawingBodyProperties } from '../drawingml/text-model';
import type { Block } from './model';

/** Native payload kept alongside the preview without exposing model or application bytes as a picture. */
export type InlineDrawingPayload =
	| { kind: 'model3d'; partName: string }
	| { kind: 'officePackage'; partName: string; progId: string };

/**
 * A text box's `w:txbxContent`, read by the same block parser as the document body, with the
 * layout settings of its `wps:bodyPr`: anchor, insets, `vert` (other than `horz`), `wrap="none"`,
 * the autofit kind and the text warp. Display only: the box XML is preserved on save.
 */
export interface TextBoxContent extends Pick<
	DrawingBodyProperties,
	| 'anchor'
	| 'insetLeftEmu'
	| 'insetTopEmu'
	| 'insetRightEmu'
	| 'insetBottomEmu'
	| 'vertical'
	/** `a:prstTxWarp` other than `textNoShape`: Word bends the laid-out lines between its paths. */
	| 'textWarp'
> {
	blocks: Block[];
	wordArt?: import('../drawingml/word-art').WordArtStyle;
	/** `wrap="none"`: lines do not wrap, and Word sizes the shape's width to the longest line. */
	wrap?: 'none';
	/** `a:spAutoFit` (`shape`): the shape's height follows its text. Word draws `normAutofit` as none. */
	autofit?: 'shape' | 'normal' | 'none';
	/**
	 * A linked text box chain (`wps:txbx/@id` on the first box, `wps:linkedTxbx` on the others): the
	 * chain id and this box's place in it (0 for the box holding the text). A later box has no
	 * blocks of its own; text that overflows one box continues in the next.
	 */
	link?: { id: number; seq: number };
}

/** A Word horizontal line: a filled rule of `heightPx` across `fraction` of the text column. */
export interface HorizontalRule {
	heightPx: number;
	/** `#rrggbb`, or any CSS colour the file named. */
	color: string;
	/** Share of the column the line covers (`o:hrpct` in tenths of a percent; 1 by default). */
	fraction: number;
	align: 'left' | 'center' | 'right';
	/** Without `o:hrnoshade`, Word bevels the rule's edges. */
	shaded: boolean;
}

/** An inline drawing (`w:drawing` or legacy `w:pict`) modeled at run granularity. */
export interface InlineImage {
	/** Relationship id in `word/_rels/document.xml.rels` pointing at the media part. */
	relId: string;
	/** Package part name holding the image bytes, e.g. `word/media/image1.png`. */
	partName: string;
	contentType: string;
	/**
	 * The part this picture was read with, when its image was changed since (Change Picture,
	 * Compress Pictures): with `relId` it names the drawing the save writes the new image into.
	 */
	sourcePartName?: string;
	/** Shared source-backed crop, placement and ordered picture effects. */
	pictureFill?: Extract<import('../drawingml/types').DrawingFill, { kind: 'picture' }>;
	/** DrawingML effect list (`pic:spPr/a:effectLst`), e.g. picture drop shadows. */
	effects?: import('../drawingml/effect-model').DrawingEffectList;
	/** The mat behind the picture in pic:spPr, separate from the image in pic:blipFill. */
	frameFill?: import('../drawingml/types').DrawingFill;
	/** `pic:spPr/a:ln` with a fill: the picture's border, which Word draws outside its edges. */
	outline?: import('../drawingml/types').DrawingLine;
	/** `pic:spPr/a:prstGeom` other than `rect` (Crop to Shape, picture styles): the picture's shape. */
	geometry?: { preset: string; adjustments?: Record<string, number> };
	/**
	 * `pic:spPr/a:scene3d` and `a:sp3d` when they turn the picture in 3-D or bevel it: the camera
	 * and light rig, and the bevel, depth and material.
	 */
	picture3d?: {
		scene?: import('../drawingml/text-3d-model').DrawingScene3D;
		shape?: import('../drawingml/text-3d-model').DrawingText3DValues;
	};
	/** An SVG original (`asvg:svgBlip`) shown instead of the raster `partName`, which is its PNG fallback. */
	svgPartName?: string;
	/** Display size in CSS pixels (96 dpi), derived from the drawing extent in EMU (may be fractional). */
	widthPx: number;
	heightPx: number;
	/** Picture rotation and flips, from its DrawingML transform. */
	transform?: DrawingTransform;
	/** The space reserved around an inline picture or canvas by `wp:effectExtent`. */
	inlineEffectExtentPx?: NonNullable<PicturePlacement['effectExtentPx']>;
	/** From `wp:docPr/@descr`. */
	altText?: string;
	/** A preferred `wp:docPr/@id` when promoting a group child to its own drawing. */
	drawingId?: string;
	/** From `wp:docPr/@name`. */
	drawingName?: string;
	/** From `wp:docPr/@title`. */
	title?: string;
	/** Whether the drawing has a `wp:anchor` and participates in page float layout. */
	anchored?: boolean;
	/** An absolute legacy VML picture with source-backed placement. */
	vmlFloat?: true;
	/** A picture backed by a direct VML image relationship (inline or floating). */
	vmlPicture?: true;
	/** Floating wrapping, position and stacking order. */
	placement?: PicturePlacement;
	/** A Word horizontal line (`v:rect` with `o:hr="t"`): drawn as a rule across the text column. */
	horizontalRule?: HorizontalRule;
	/** Set for non-picture drawings (chart, SmartArt, shape, unresolved legacy VML): rendered as a labeled placeholder with no editable bytes. */
	unsupported?: string;
	/** For a text box (`wps:txbx`): its paragraphs' text, shown read-only; the box XML is preserved on save. */
	textBoxText?: string[];
	/** The text box is the simple form this editor writes, so its text, size and outline can change. */
	watermark?: WatermarkSpec;
	/** A Word picture watermark (`WordPictureWatermark`); `partName` and `contentType` name its picture. */
	pictureWatermark?: PictureWatermarkSpec;
	textBoxEditable?: boolean;
	/** For an editable text box: whether it draws an outline (default true). */
	textBoxBorder?: boolean;
	/** For a drawing shape (`unsupported: "Shape"`): its preset geometry, fill, outline and text. */
	shape?: ShapeSpec;
	/** For a shape or text box with a `wps:txbx`: its content as paragraphs and tables. */
	textBoxContent?: TextBoxContent;
	/** For SmartArt (`unsupported: "SmartArt"`): its parts, extent and cached drawing; the markup and parts are preserved on save. */
	diagram?: DocxDiagram;
	/** For a chart (`unsupported: "Chart"`): its part and the parsed `c:chartSpace`; the markup and parts are preserved on save. */
	chart?: DocxChart;
	/** A Word signature line (`o:signatureline` in a VML picture): its setup, drawn as the picture. */
	signatureLine?: import('./signature-line').SignatureLineSpec;
	/** An online video (`wp15:webVideoPr`): the embed it plays, drawn as its poster picture. */
	webVideo?: import('./web-video').WebVideoSpec;
	/** A native 3D model or OLE package. The picture fields name its poster or icon. */
	payload?: InlineDrawingPayload;
	/**
	 * Read from a `w:object` (an embedded OLE object, drawn from its preview picture), whatever the
	 * object's part is: an OOXML package (`payload`) or a legacy `.bin` one, which has no payload. Its
	 * run is saved as read, so the editor and its host keep picture edits off it.
	 */
	embeddedObject?: true;
	/** Ink (`unsupported: "Ink"`): its strokes and InkML part; drawn and edited on the Draw tab. */
	ink?: import('./ink').DocxInk;
	/**
	 * Legacy VML ink (`unsupported: "Legacy ink"`, an `o:ink` shape): drawn read only from the
	 * shape's path; the Draw tab leaves it alone and the VML is saved as read (moved or resized
	 * when floating, through its style).
	 */
	legacyInk?: import('./vml-ink').LegacyVmlInk;
	/**
	 * A drawing a comparison carried over from the other document: its run XML as written there,
	 * written in place of a new drawing. Not kept on load.
	 */
	sourceXml?: string;
	/**
	 * The relationships {@link sourceXml} names, by its relationship id: the type and the part
	 * the package holds (pictures, charts, diagrams, embedded objects) or the external target.
	 */
	sourceRelationships?: Record<string, { type: string; partName?: string; target?: string }>;
}
/** A Word text watermark (`PowerPlusWaterMarkObject`), carried by an inline object run in a header. */
export interface WatermarkSpec {
	text: string;
	fontFamily?: string;
	/** VML text-path face weight. Omitted uses the regular face. */
	bold?: boolean;
	/** VML text-path fit setting. Word's standard watermark shape fits by default. */
	fitShape?: boolean;
	/** `#rrggbb`. */
	color: string;
	/** Drawn at half opacity. */
	semitransparent: boolean;
	layout: 'diagonal' | 'horizontal';
	/** Shape width in points (from VML `style`), when read from a document. */
	widthPt?: number;
	/** Shape height in points (from VML `style`), when read from a document. */
	heightPt?: number;
}
/**
 * A Word picture watermark: a VML picture centred on the margins behind the text of every page,
 * carried by an inline object run in a header.
 */
export interface PictureWatermarkSpec {
	kind: 'picture';
	partName: string;
	contentType: string;
	/** Drawn size in points. */
	widthPt: number;
	heightPt: number;
	/** The Scale chosen in the dialog: `auto` fits the text area, a number is a percentage of the
	 *  picture's own size. Undefined when read from a file, which does not record it. */
	scale?: 'auto' | number;
	/** Word's Washout: the picture drawn light (`v:imagedata` gain and blacklevel). */
	washout: boolean;
	/** `v:imagedata/@o:title`, the picture's file name without extension. */
	title?: string;
}
/** The height and width of a floating drawing, relative to independently chosen areas. */
export interface DrawingRelativeSize {
	width?: { from: Exclude<StRelFromH, 'column' | 'character'>; fraction: number };
	height?: { from: Exclude<StRelFromV, 'paragraph' | 'line'>; fraction: number };
}

/** How a floating picture sits relative to text. */
export interface PicturePlacement {
	/** Unsigned relative stacking order within the same text layer. */
	relativeHeight?: number;
	/** Size relative to the paper or its margins (`wp14:sizeRelH` and `sizeRelV`). */
	relativeSize?: DrawingRelativeSize;
	wrap: 'square' | 'tight' | 'through' | 'topAndBottom' | 'none';
	/** `behindDoc`: with `wrap: 'none'`, the picture is behind rather than in front of text. */
	behindText?: boolean;
	/** `wrapText` of a square, tight or through wrap: which sides of the picture text may use. */
	wrapText?: 'bothSides' | 'left' | 'right' | 'largest';
	/** `wp:positionH/wp:align`, when the picture is aligned rather than offset. */
	align?: 'left' | 'center' | 'right' | 'inside' | 'outside';
	/** `wp:positionH/wp:posOffset` in CSS pixels, relative to `relativeFrom`. */
	offsetXPx?: number;
	relativeFrom?: StRelFromH;
	/** `wp:positionV/wp:align`, when the picture is aligned vertically rather than offset. */
	alignV?: 'top' | 'center' | 'bottom' | 'inside' | 'outside';
	/** `wp:positionV/wp:posOffset` in CSS pixels, relative to `relativeFromV`. */
	offsetYPx?: number;
	/** `wp:positionV/@relativeFrom`, e.g. `paragraph`, `page` or `margin`. */
	relativeFromV?: StRelFromV;
	/** `wp14:pctPosHOffset`: the horizontal offset as a percentage of the `relativeFrom` area. */
	offsetXPercent?: number;
	/** `wp14:pctPosVOffset`: the vertical offset as a percentage of the `relativeFromV` area. */
	offsetYPercent?: number;
	/** Word truncates authored DrawingML offsets to whole twips during placement. */
	truncateOffsetsToTwips?: true;
	/** Extra bounds for alignment, from `wp:effectExtent` or a VML polygon's painted outline. */
	effectExtentPx?: { left: number; top: number; right: number; bottom: number };
	/** Round aligned VML freeform positions to whole twips. */
	alignToTwips?: true;
	/**
	 * Clear space in CSS pixels between a wrapping object and text at its left and right: `distL` and
	 * `distR` (1/8 in when absent) plus the `wp:effectExtent` margin on that side.
	 */
	wrapSidesPx?: { left: number; right: number };
	/** Clear space above and below a wrapping drawing, from `distT`/`distB` and `effectExtent`. */
	wrapVerticalPx?: { top: number; bottom: number };
	/** Authored wrap vertices as fractions of the extent, with distances from the contour. */
	wrapPolygon?: {
		vertices: readonly import('../geometry/element-transform').Point[];
		leftPx: number;
		rightPx: number;
	};
	/**
	 * `layoutInCell="0"`: an object anchored in a table cell is positioned on the page instead of in
	 * the cell. Word honours it only before compatibility mode 15; absent means the default, `1`.
	 */
	layoutInCell?: false;
	/**
	 * `allowOverlap="0"`: Word moves this drawing, or a later one it would overlap, clear of the
	 * other (right, or down when the column has no room).
	 */
	allowOverlap?: false;
}
/** A `w:hyperlink` target, resolved from its relationship (external) or `w:anchor` (internal). */
export interface HyperlinkInfo {
	href?: string;
	anchor?: string;
	tooltip?: string;
	/**
	 * The `r:id` of a hyperlink whose relationship is missing or not an external target: written
	 * back as read, so the hyperlink is not lost on save.
	 */
	relationshipId?: string;
}
