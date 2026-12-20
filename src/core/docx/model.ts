import type { ReproducibleSaveOptions } from '../opc/reproducible';
import type { LatentStyles } from './latent-styles';
import type { DocumentProperties } from './core-properties';
import type { SignatureSummary } from '../opc/signature/state';
import type { VbaEditNotice } from '../opc/vba-edit-plan';
import type { VbaDescriptor } from '../opc/vba-part';
import type { DocumentPropertySet } from '../opc/properties/types';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { defaultStyleCatalogs } from './default-styles';
import type { StJcTable, StNumberFormat } from './generated/wml-simple-types';
import type { ParagraphStyleCatalog } from './model-paragraph';
import type { NumberingCatalog } from './numbering-model';
import type { DocxLoadLimits } from './package-limits';
import type { ThemeColorReference } from './theme-model';
import type { PageFill } from './page-fill';
import type { SignedTwips, Twips } from './units';
export type { Revision, TextRun } from './model-run';
export type {
	Paragraph,
	ParagraphFormatting,
	ParagraphFrame,
	ParagraphStyleCatalog,
	ParagraphStyleDefinition,
	TabStop,
} from './model-paragraph';
import type { Paragraph } from './model-paragraph';
export type * from './content-control-model';
export type * from './form-field-model';
export type {
	DrawingRelativeSize,
	HyperlinkInfo,
	InlineImage,
	PicturePlacement,
	PictureWatermarkSpec,
	TextBoxContent,
	WatermarkSpec,
} from './inline-model';
import type { Note, SectionProperties } from './section-model';
export type {
	HeaderFooterContent,
	HeaderFooterSlots,
	LineNumberSettings,
	Note,
	PageBorders,
	PageBorderSide,
	SectionColumn,
	SectionColumns,
	SectionPageNumbering,
	SectionProperties,
} from './section-model';
/** A comment thread entry parsed from comments.xml / commentsExtended.xml. */
export interface Comment {
	id: string;
	author: string;
	initials?: string;
	date?: string;
	text: string;
	/** The source contains objects or structures a plain text replacement could discard. */
	textReadOnly?: true;
	/** Direct formatting for display. The source paragraphs own the complete run properties. */
	displayRuns?: CommentDisplayRun[];
	/** Same-document paste. Copy the loaded comment body with fresh identities. */
	copiedFromId?: string;
	/** commentsExtended.xml `w15:done`. */
	resolved?: boolean;
	/** commentsExtended.xml parent linkage for threaded replies. */
	parentId?: string;
	/**
	 * A comment new to the package written from another package's `w:comment` (the original of
	 * a comparison): its paragraphs are copied as they are instead of being written from `text`.
	 * Not read back on load.
	 */
	contentXml?: string;
	/**
	 * The relationships {@link contentXml} names (links, pictures), by its relationship id: the
	 * part the package holds or the external target. Not read back on load.
	 */
	contentRelationships?: Record<string, { type: string; partName?: string; target?: string }>;
}

export interface CommentDisplayRun {
	text: string;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	underlineStyle?: 'double' | 'dotted' | 'dashed' | 'wavy';
	strike?: boolean;
	verticalAlign?: 'subscript' | 'superscript';
}
export type {
	ThemeColorSlot,
	ThemeColorToken,
	ThemeFontSet,
	ThemeCatalog,
	ThemeColorReference,
	ThemeFontScript,
	ThemeFontRole,
	ThemeFontReference,
	WordUnderlineStyle,
} from './theme-model';
export type { RunFormatting, CharacterStyleDefinition, RunStyleCatalog } from './run-style-model';
import type { RunStyleCatalog } from './run-style-model';
export type {
	TableBorderSide,
	TableBorders,
	TableCellMargins,
	NestedTablePreview,
	TableLook,
	TableConditionalRegion,
	TableStyleConditionalFormatting,
	TableStyleDefinition,
	TableStyleCatalog,
} from './table-model';
import type { TableCell as TableCellShape, TableStyleCatalog } from './table-model';

export type TableCell = TableCellShape;
export interface Table {
	type: 'table';
	/** The block-level content control (`w:sdt` around the table) this table belongs to. */
	contentControl?: import('./content-control-model').ContentControl;
	/** The block-level controls around `contentControl`, outermost first. */
	outerContentControls?: import('./content-control-model').ContentControl[];
	id: string;
	/** Whether row, cell and paragraph structure can be edited without losing unsupported table XML. */
	structureEditable?: boolean;
	/**
	 * The merge-aware structure editor can rebuild this table. An edited table can keep this
	 * capability after its cells become rectangular again.
	 */
	restructurable?: boolean;
	rows: TableCell[][];
	/** `w:tblGrid/w:gridCol` widths in twips, one per grid column. */
	grid?: Twips[];
	widthTwips?: Twips;
	/** A percentage `w:tblW` (`type="pct"`) as a fraction of the text column; read-only layout input. */
	widthPercent?: number;
	/**
	 * `w:tblLayout`: `fixed` keeps the grid, `autofit` (the default when the element is absent)
	 * sizes the columns from their content. Writable for newly created tables.
	 */
	layout?: 'fixed' | 'autofit';
	/** `w:tblpPr`: the table floats at this position and text wraps around it (read-only). */
	floating?: import('./table-model').TableFloatingPosition;
	alignment?: 'left' | 'center' | 'right';
	/** The exact `w:tblPr/w:jc` value (`ST_JcTable`, including `start`/`end`); `alignment` is derived from it. */
	justification?: StJcTable;
	/**
	 * `w:bidiVisual`, a right-to-left table, so a table style's `start` and `end` alignment read as
	 * right and left. Read only: the file's own `w:bidiVisual` is kept on save.
	 */
	bidiVisual?: true;
	indentTwips?: SignedTwips;
	borders?: import('./table-model').TableBorders;
	/** `w:tblStyle/@w:val`; conditional formatting resolves through `tableStyles` without flattening. */
	style?: string;
	look?: import('./table-model').TableLook;
	/** Default cell margins (`w:tblCellMar`); cells' own `w:tcMar` override them. */
	cellMargins?: import('./table-model').TableCellMargins;
	/**
	 * `w:tblPr` children kept as written: shading (`w:shd`), cell spacing (`w:tblCellSpacing`),
	 * caption and description (`w:tblCaption`, `w:tblDescription`).
	 */
	writtenProperties?: import('./table-written-properties').WrittenProperties;
	/** Per-row properties, parallel to `rows` (read from `w:trPr`; preserved on save). */
	rowProperties?: import('./table-model').TableRowProperties[];
	/** `w:tblPr/w:tblPrChange`: a tracked table-property formatting change. */
	formatRevision?: import('./model-run').Revision;
	/** `w:tblGrid/w:tblGridChange`: a tracked change of the grid widths (no author in the file). */
	gridRevision?: import('./model-run').Revision;
}
export type Block = Paragraph | Table;
export interface DocumentModel {
	blocks: Block[];
	/** CSS pixels at 96 DPI. Page height is currently a surface minimum, not pagination. */
	page: {
		width: number;
		height: number;
		marginTop: number;
		marginRight: number;
		marginBottom: number;
		marginLeft: number;
	};
	warnings: string[];
	/**
	 * The verified state of the digital signatures, set when the package is signed. Saving edits
	 * removes them (changes invalidate signatures); saving an unchanged document keeps the file.
	 */
	signatures?: SignatureSummary;
	/** Paragraph defaults and style definitions, including custom styles. */
	paragraphStyles?: ParagraphStyleCatalog;
	/** Defaults and named exceptions for built-in styles absent from the explicit catalog. */
	latentStyles?: LatentStyles;
	/** A DOCX package with no document defaults inherits Word's Normal template for display. */
	usesImplicitNormalStyle?: true;
	/** Display fallback metadata from the source font table, keyed by lowercase family name. */
	fontFallbacks?: ReadonlyMap<string, import('./font-table').FontFallback>;
	/** Faces the package embeds (`w:embed*` in the font table); their bytes stay in the package. */
	embeddedFonts?: readonly import('./font-table').EmbeddedFontRef[];
	/** Parsed `word/numbering.xml`. Existing entries are read-only; new list definitions may be added. */
	numberingCatalog?: NumberingCatalog;
	/**
	 * Every parsed section in document order (paragraph-level section breaks, then the final
	 * body section). `page` above mirrors the last section's page geometry for backward compat.
	 */
	sections?: SectionProperties[];
	/** Package properties from `docProps/core.xml` (title, author, tags...). */
	properties?: DocumentProperties;
	/**
	 * Every core, extended and custom property the package was loaded with, read-only: what
	 * DOCPROPERTY fields show (the editable core fields in `properties` take their place).
	 */
	packageProperties?: DocumentPropertySet;
	/** The document's building blocks (`word/glossary/document.xml`); entries added here are written on save. */
	/** The resolved glossary part name, when the document has one (its entries may be none). */
	glossaryPart?: string;
	glossary?: import('./glossary-document').GlossaryEntry[];
	/**
	 * Package metadata Inspect Document reports and removes: extended and custom properties,
	 * custom XML data, the attached template, the reviewer list and the privacy settings.
	 */
	packageInformation?: import('./package-information').PackageInformation;
	/** Existing bookmarks crossing paragraphs, as `[name, closingParagraphId]` pairs. */
	sourceBookmarkEnds?: [string, string][];
	/**
	 * Bookmarks whose `w:bookmarkStart` sits between blocks of the body (a child of `w:body`,
	 * `w:tc` or `w:sdtContent`), as `[name, paragraphId]` pairs naming the paragraph each opens, as
	 * Word reads them. Read only: paragraph `bookmarks` do not list them and their markers stay
	 * where they are on save. Cross-references (REF, PAGEREF) and PDF links find them.
	 */
	blockBookmarks?: [string, string][];
	/** Mail merge template settings and source relationship targets. */
	mailMerge?: import('./mail-merge/settings').MailMergeSettings;
	/** Whether `settings.xml` requests separate even-page headers/footers (`w:evenAndOddHeaders`). */
	evenAndOddHeaders?: boolean;
	/**
	 * `w:compat/w:balanceSingleByteDoubleByteWidth` in `settings.xml`: runs of spaces take the width of an
	 * average character (see `balancedSpaceWidth`).
	 */
	balanceSingleByteDoubleByteWidth?: true;
	/** Place the section gutter above the text (`w:gutterAtTop`). */
	gutterAtTop?: boolean;
	/** `w:autoHyphenation` in settings.xml: Word hyphenates words at line ends. */
	autoHyphenation?: boolean;
	/** Document variables (`w:docVars` in settings.xml) by name, as DOCVARIABLE shows them; read-only. */
	documentVariables?: Readonly<Record<string, string>>;
	/** Document default interval for tab stops. */
	defaultTabStopTwips?: Twips;
	/** `w:hyphenationZone` in settings.xml (twips; Word defaults to 360 twips / 0.25 in); read-only. */
	hyphenationZoneTwips?: Twips;
	/** `w:consecutiveHyphenLimit` in settings.xml (0 or absent means unlimited); read-only. */
	consecutiveHyphenLimit?: number;
	/** `w:doNotHyphenateCaps` in settings.xml: skip ALL-CAPS words during auto-hyphenation; read-only. */
	doNotHyphenateCaps?: boolean;
	/** Page colour (`w:document/w:background`), six uppercase hex digits without `#`; unset for none. */
	pageColor?: string;
	/**
	 * The theme colour of the page colour (`w:background/@w:themeColor`, tint, shade): it follows a
	 * theme change, and `pageColor` is its cached value. Saved only while it resolves to `pageColor`.
	 */
	pageColorTheme?: ThemeColorReference;
	/**
	 * The gradient, texture or picture page fill (`w:background/v:background/v:fill`), painted over
	 * `pageColor`; read-only. Saving a changed page colour replaces `w:background`, so a caller that
	 * changes the colour clears this too.
	 */
	pageFill?: PageFill;
	footnotes?: Note[];
	/** Saved Word layout compatibility mode; native mode15 footnotes use independent columns. */
	compatibilityMode?: number;
	/** Word's compatibility switch for optional OpenType features, including ligatures. */
	enableOpenTypeFeatures?: boolean;
	/** Use the ISO paragraph justification precedence inside tables (MS-DOCX 2.3.1). */
	overrideTableStyleFontSizeAndJustification?: boolean;
	/**
	 * `w:compat/w:doNotUseHTMLParagraphAutoSpacing`. Absent, Word leaves the larger of the space after
	 * a paragraph and the space before the next (and gives `w:beforeAutospacing` 14 pt); set, it adds
	 * them and reads the twips. Measured the same in compatibility modes 12, 14 and 15 except pageBreakBefore.
	 */
	doNotUseHtmlParagraphAutoSpacing?: boolean;
	/** Preserve natural spacing on justified lines ending in a soft break. Read from settings.xml. */
	doNotExpandShiftReturn?: boolean;
	/** `w:compat/w:noLeading`, read from settings.xml (see `withoutFontLeading`). */
	noLeading?: boolean;
	/** Omit the final aligned tab from legacy line alignment, read from settings.xml. */
	forgetLastTabAlignment?: boolean;
	/** `w:compat/w:splitPgBreakAndParaMark`. */
	splitPageBreakAndParagraphMark?: boolean;
	/** Prevents floating table continuations. Read from settings.xml. */
	doNotBreakWrappedTables?: boolean;
	/** `w:compatSetting` track-bottom hyphenation rules. */
	useWord2013TrackBottomHyphenation?: boolean;
	/** Read-only compatibility flag. The source settings keep its original representation. */
	adjustLineHeightInTable?: boolean;
	allowHyphenationAtTrackBottom?: boolean;
	/**
	 * Document-wide kinsoku settings from settings.xml (`w:strictFirstAndLastChars`,
	 * `w:noLineBreaksBefore`, `w:noLineBreaksAfter`); read only, settings.xml is saved as loaded.
	 */
	kinsoku?: import('../text/kinsoku').KinsokuSettings;
	/**
	 * `w:characterSpacingControl` in settings.xml when it compresses punctuation (absent for
	 * `doNotCompress`, the default); read only, settings.xml is saved as loaded.
	 */
	characterSpacingControl?: import('./compatibility').PunctuationCompression;
	/** Standalone equation alignment from math settings. False uses paragraph formatting. */
	mathDisplayAlignment?: import('./equation').MathDisplayAlignment | false;
	/** Custom separator stories, including explicitly empty separators. */
	footnoteSeparators?: {
		separator?: Note;
		continuationSeparator?: Note;
		continuationNotice?: Note;
	};
	endnotes?: Note[];
	/**
	 * The endnote separator stories, read for layout only (saving keeps `word/endnotes.xml`'s
	 * separators as loaded).
	 */
	endnoteSeparators?: { separator?: Note; continuationSeparator?: Note; continuationNotice?: Note };
	/** Raw `w:footnotePr/w:numFmt` token from settings.xml; defaults to `decimal`. */
	footnoteNumFmt?: StNumberFormat;
	/** Raw `w:endnotePr/w:numFmt` token from settings.xml; defaults to `lowerRoman`. */
	endnoteNumFmt?: StNumberFormat;
	/** `w:endnotePr/w:pos` from settings.xml: `sectEnd` puts each section's endnotes at its end. */
	endnotePosition?: 'sectEnd' | 'docEnd';
	/** Comment threads parsed from comments.xml / commentsExtended.xml. */
	comments?: Comment[];
	/** settings.xml `w:trackRevisions`; toggling this changes how the editor records new edits. */
	trackChanges?: boolean;
	/** Formatting revisions are enabled by default; false writes `w:doNotTrackFormatting`. */
	trackFormatting?: boolean;
	/** Move revisions are enabled by default; false writes `w:doNotTrackMoves`. */
	trackMoves?: boolean;
	/** Source run-level defaults/character styles; editing the catalog itself is not supported. */
	characterStyles?: RunStyleCatalog;
	/** Source table style catalog; editing the catalog itself is not supported. */
	tableStyles?: TableStyleCatalog;
	/** Parsed word/theme/theme1.xml and settings.xml color scheme mapping. */
	theme?: import('./theme-model').ThemeCatalog;
	/** settings.xml `w:documentProtection`; read only, saving keeps the source element. */
	protection?: import('./form-field-model').DocumentProtection;
	/** False when settings.xml has `w:doNotShadeFormData`: form fields are drawn without shading. */
	formFieldShading?: false;
}
/** Bytes for a media part staged for save but not yet part of the loaded package (e.g. a newly inserted picture). */
export interface PendingMediaPart {
	bytes: Uint8Array;
	contentType: string;
}
/** Options of a load. */
export interface DocxLoadOptions {
	/** Size limits on the package and its parts (see {@link DocxLoadLimits}). */
	limits?: DocxLoadLimits;
}
/** Options of a save. */
/**
 * `now`, `ids` and `zipDate` (`ReproducibleSaveOptions`, opc) make a save reproducible: the time
 * it stamps, the source of the ids Word draws at random (content controls, data store items,
 * SmartArt model ids) and the date of every ZIP entry (1980-01-01 by default, as Word writes).
 */
export interface SaveOptions extends ReproducibleSaveOptions {
	/** Explicit Save As. Absent preserves the source kind. VBA retention is independent. */
	packageKind?: 'document' | 'template';
	/**
	 * Stamps `dcterms:modified` (and `cp:lastModifiedBy` when `author` is given) in
	 * `docProps/core.xml` of a package whose content changed. Off unless given (a save keeps every
	 * other part byte for byte); `at` fixes the time (by default the save's `now`). The editor
	 * element saves with it on.
	 */
	modified?: { at?: Date; author?: string };
	/**
	 * Replaces (bytes), adds (bytes, to a document without a project) or removes (`null`) the VBA
	 * project. Bytes make the file macro-enabled (`.docm`, `.dotm`), with the supplemental data part
	 * Word requires, and drop the project's signatures, which no longer match; `null` makes it
	 * macro-free. Absent keeps the package's project as it is, byte for byte and never run. The
	 * extension the saved file needs is `officePackageExtension(bytes)` (`ooxml-core/opc/vba`).
	 */
	vbaProject?: Uint8Array | null;
	/**
	 * With `vbaProject` bytes: the VBA Supplemental Data part (`vbaData.xml`, the project's event
	 * bindings) to write with it. Without it the part is reset to an empty root, since it described
	 * the old project; pass the original part to keep it.
	 */
	wordVbaData?: Uint8Array | string;
	/**
	 * Called, for a save with `vbaProject`, with what the change did that the user should be told:
	 * `signatures-removed` above all (see `VbaEditNotice` in `ooxml-core/opc/vba`).
	 */
	onVbaNotices?: (notices: readonly VbaEditNotice[]) => void;
}
export interface LoadedDocument {
	model: DocumentModel;
	/** A binary Word source whose save() patches the original compound file. */
	binarySource?: 'doc';
	/** A separate .doc copy, available only for eligible legacy projects. */
	saveBinaryWithVba?(
		model: DocumentModel,
		project: import('../vba/project').VbaProjectModel,
	): Promise<Uint8Array>;
	/** The editor must protect copies after applying any VBA changes. */
	encryptedSource?: true;
	/** WordprocessingML package type derived from the main part, independent of the file name. */
	packageExtension?: 'docx' | 'docm' | 'dotx' | 'dotm';
	/** Saving as WordprocessingML changes the input format or removes encryption. */
	requiresConversionCopy?: boolean;
	/** The package's VBA project, read-only; present when the package has macros. Never run. */
	vba?: VbaDescriptor;
	/** The bytes of the VBA project as loaded, if there is one (never parsed or run). */
	vbaProject?(): Promise<Uint8Array | undefined>;
	/** Local ODT/OTT package for explicit, read-only Basic module selection.
	 * Never embedded in the converted DOCX or its serializable document model. */
	basicSource?(): Uint8Array;
	/** Original OOXML projection for imports whose default save format is binary. */
	convertedVbaPackage?(): Uint8Array;
	/** A conversion cannot carry every macro binding or signature. Keep the source. */
	requiresMacroCopy?: boolean;
	/** Original image/media bytes keyed by package part name, kept off the JSON model so diffs stay small.
	 *  Absent (equivalent to empty) for loaders that never model inline media, such as legacy DOC. */
	media?: ReadonlyMap<string, Uint8Array>;
	/** Returns bytes in the session's save format (DOCX for import-only formats such as RTF and ODT).
	 *  `pendingMedia` supplies bytes for any `InlineImage.partName` newly referenced by `model` (e.g. inserted pictures). */
	save(
		model?: DocumentModel,
		pendingMedia?: ReadonlyMap<string, PendingMediaPart>,
		options?: SaveOptions,
	): Promise<Uint8Array>;
	/** Explicitly saves the converted model as DOCX. A legacy DOC session also has a binary `save`. */
	saveDocx?(
		model?: DocumentModel,
		pendingMedia?: ReadonlyMap<string, PendingMediaPart>,
		options?: SaveOptions,
	): Promise<Uint8Array>;
}
export function createDocument(): DocumentModel {
	return {
		blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text: '' }] }],
		page: {
			width: 816,
			height: 1056,
			marginTop: 96,
			marginRight: 96,
			marginBottom: 96,
			marginLeft: 96,
		},
		warnings: [],
		...defaultStyleCatalogs(),
	};
}
