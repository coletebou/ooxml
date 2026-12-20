import { parseCoreProperties } from './core-properties';
import { readPackageInformation } from './package-information';
import { readMailMergeSettings } from './mail-merge/settings';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { declaredEntrySize, openZip } from '../opc/zip-limits';
import { inspectPackageSignatures } from '../opc/signature/package';
import { hasUntrustedVbaProject, readShownVba } from '../opc/vba-sign';
import type { VbaDescriptor } from '../opc/vba-part';
import { resolveDocxLimits } from './package-limits';
import { PasswordRequiredError } from '../crypto/errors';
import { twips, twipsToPixels } from './units';
import type { ZipArchiveIndex } from '../opc/zip-archive';
import type { ZipLimits } from '../opc/zip-limits';
import type { Block, DocumentModel, DocxLoadOptions, LoadedDocument } from './model';
import { parseTwips } from './simple-types';
import { parseEmbeddedFonts, parseFontTable } from './font-table';
import {
	PROPERTY_PART_NAMES,
	oversizedAppPropertiesEntry,
	oversizedPropertyPartWarning,
	relationshipsPartFor,
	resolvePartPath,
} from '../opc/index';
import { buildXml, children, first, getW, parseReadOnly, parseXml, type XmlDocument } from './xml';
import { remember } from './save-context';
import { clonePlain } from './deep-clone';
import { sourceBookmarkEnds } from './bookmarks';
import { blockBookmarkTargets } from './block-bookmarks';
import { resolveBookmarkAnchors, storyBookmarkWarnings } from './bookmark-anchors';
import { parseParagraphStyleCatalog } from './paragraph-styles';
import { implicitNormalParagraphStyles, implicitNormalRunStyles } from './default-styles';
import { parseBlocksFromContainer } from './block-parser';
import { parseDocumentParts } from './document-parts';
import { parseSectionPaper } from './sections';
import { parseNumberingCatalog } from './numbering-parse';
import { resolvePictureBulletIntrinsicHeights } from './numbering-picture';
import { linkNumberingStyles, numberingStyleLists } from './numbering-style-links';
import { prepareListNumberFormats } from './numbering-list-format';
import { parseComments } from './comments';
import { readCommentParts } from './comment-parts';
import {
	parseFormSettingsFromRoot,
	parseReviewPreferencesFromRoot,
	parseTrackChangesFromRoot,
} from './settings';
import { parsePageBackground, parsePageBackgroundTheme } from './page-background';
import { pagePatternPartName, parsePageFill } from './page-fill';
import { parseRunStyleCatalog } from './character-styles';
import { readLatentStyles } from './latent-styles';
import { parseTableStyleCatalog } from './table-styles';
import { parseTheme, parseColorSchemeMappingFromRoot, themeFontScriptsFromSettings } from './theme';
import { readWordThemeMedia } from './theme-media';
const STRICT_WORD_NS = 'http://purl.oclc.org/ooxml/wordprocessingml/main';

import { type DrawingContext } from './drawing';
import {
	bindMainDocumentPart,
	documentPartPath,
	documentRelationshipsPart,
	locateMainDocumentPart,
	contentTypeForPart,
	parseContentTypes,
	parseRelationships,
	storyRelationships,
} from './package-parts';
import { addUniqueWarning, withParseWarnings } from './parse-diagnostics';
import { readDocumentVariables } from './document-variables';
import { picturePartNames } from './picture-part-names';
import { imageWarnings, indexWordElements, warningsFor } from './parse-warnings';
import { diagramsIn, diagramWarnings } from './diagram-document';
import { chartsIn, documentDrawingBlocks, prepareDocxChartLayout } from './chart-model';
import { resolveDocumentInk } from './ink';
import { readPlaceholderTexts } from './glossary';
import { readGlossaryEntries } from './glossary-document';
import { readPackageProperties } from './package-properties';
import { LiteDocument, parseReadOnlyXml } from '../xml/lite';
import { officeFileExtension } from '../opc/vba-content-types';

export interface PackageContext {
	original: Uint8Array;
	mainPart: string;
	packageExtension?: LoadedDocument['packageExtension'];
	strict?: true;
	/** The limits the package was opened under, which its saves reopen it with. */
	zipLimits: ZipLimits;
	/** Lazily cached ZIP central-directory index of `original` for incremental saves. */
	archiveIndex?: ZipArchiveIndex | null;
	sourceXml: string;
	/** The first changed save can take the loaded DOM and its serializer. */
	sourceDocument?: { ref: WeakRef<XmlDocument>; serialize: typeof buildXml };
	/** Package drawing ids are the same for every save made against these source bytes. */
	sourceDrawingIds?: Promise<ReadonlySet<number>>;
	sourceRelationshipIds?: ReadonlySet<string>;
	sourceMaxWordId?: number;
	/** Macros the package holds that a save must not keep (see `VbaDescriptor.trusted`). */
	untrustedVba?: true;
	base: DocumentModel;
}

/** The load warning for an enforced editing restriction (`w:documentProtection`), if any. */
function protectionWarning(edit: string): string | undefined {
	if (edit === 'forms')
		return 'The document is protected for filling in forms: the editor lets only form fields, content controls and sections left unprotected change. The protection password is checked only when you stop the protection.';
	if (edit === 'readOnly')
		return 'The document is protected against changes: the editor lets only its editable regions change. Stop protection (Review > Restrict Editing) to edit the rest.';
	if (edit === 'comments')
		return 'The document is protected for comments: the editor lets you add comments and change its editable regions. Stop protection (Review > Restrict Editing) to edit the rest.';
	if (edit === 'trackedChanges')
		return 'The document is protected for tracked changes: every change is recorded and cannot be accepted or rejected until the protection is stopped (Review > Restrict Editing).';
	return undefined;
}

const sizeText = (bytes: number): string =>
	bytes % (1024 * 1024) === 0 ? `${bytes / (1024 * 1024)} MiB` : `${bytes} bytes`;

async function readSignatures(zip: Parameters<typeof inspectPackageSignatures>[0]) {
	if (!(await inspectPackageSignatures(zip)).hasSignatures) return undefined;
	// The verifier loads only for a signed package.
	const [{ verifySignedPackage }, { withSignatureLineSignings }] = await Promise.all([
		import('../opc/signature/verify/inspect'),
		import('../opc/signature/sign/office-info'),
	]);
	return withSignatureLineSignings(zip, await verifySignedPackage(zip));
}

export async function readPackage(
	input: Uint8Array | ArrayBuffer,
	options: DocxLoadOptions = {},
): Promise<{
	model: DocumentModel;
	context: PackageContext;
	media: ReadonlyMap<string, Uint8Array>;
	vba?: VbaDescriptor;
}> {
	const limits = resolveDocxLimits(options.limits);
	const original =
		input instanceof Uint8Array ? new Uint8Array(input) : new Uint8Array(input.slice(0));
	const zip = await openZip(original, limits.zip).catch(async (error: unknown) => {
		if (original.byteLength <= limits.zip.maxInputBytes && original[0] === 0xd0) {
			const { isCompoundFile, isEncryptedOoxmlPackage } = await import('../crypto/detect');
			if (isEncryptedOoxmlPackage(original)) throw new PasswordRequiredError();
			if (isCompoundFile(original))
				throw new Error('This compound file is not an Open XML Word document.');
		}
		throw error;
	});
	const mainPart = await locateMainDocumentPart(zip);
	bindMainDocumentPart(zip, mainPart);
	const file = zip.file(mainPart);
	if (!file) throw new Error(`DOCX package has no ${mainPart} part`);
	const tooLarge = `${mainPart} exceeds the ${sizeText(limits.maxDocumentPartBytes)} limit (limits.maxDocumentPartBytes)`;
	if (declaredEntrySize(file) > limits.maxDocumentPartBytes) throw new Error(tooLarge);
	let sourceXml = await file.async('string');
	if (sourceXml.length > limits.maxDocumentPartBytes) throw new Error(tooLarge);
	let document = parseReadOnlyXml(sourceXml, { label: 'DOCX' });
	const strict = document.documentElement?.namespaceURI === STRICT_WORD_NS;
	// Verify the original OPC bytes before remapping any Strict XML.
	const signatures = await readSignatures(zip);
	if (strict) {
		const { mapStrictPackageParts } = await import('../opc/strict-markup');
		await mapStrictPackageParts(zip, mainPart, 'read');
		sourceXml = await zip.file(mainPart)!.async('string');
		document = parseXml(sourceXml);
	}
	const scanned = indexWordElements(document);
	const body = scanned.get('body')?.[0];
	if (!body) throw new Error('DOCX document.xml has no w:body');
	const relsFile = zip.file(documentRelationshipsPart(zip));
	const contentTypesFile = zip.file('[Content_Types].xml');
	const mediaParts = new Set(Object.keys(zip.files).filter((name) => !zip.files[name]!.dir));
	const [relsXml, contentTypesXml] = await Promise.all([
		relsFile ? relsFile.async('string') : Promise.resolve(undefined),
		contentTypesFile ? contentTypesFile.async('string') : Promise.resolve(undefined),
	]);
	const drawings: DrawingContext = {
		rels: storyRelationships(relsXml, mainPart),
		contentTypes: parseContentTypes(contentTypesXml),
		mediaParts,
	};
	// The macros are read (and `opc/vba` loaded) only when there is a sign of them, so a plain
	// document parses and downloads nothing more.
	const vba = await readShownVba(
		{
			mainPart,
			mainType: contentTypeForPart(drawings.contentTypes, mainPart),
			declaredTypes: [
				...drawings.contentTypes.defaults.values(),
				...drawings.contentTypes.overrides.values(),
			],
			relationships: drawings.rels.values(),
			root: parseRelationships(await zip.file('_rels/.rels')?.async('string')).values(),
			names: mediaParts,
		},
		(opc) => opc.zipPackageReader(zip),
		'document',
	);
	const schemaWarnings: string[] = [];
	const blocks: Block[] = withParseWarnings(schemaWarnings, () =>
		parseBlocksFromContainer(body, '', drawings, sourceXml.includes('fldChar')),
	);
	const section = children(body, 'sectPr').at(-1);
	const paper = parseSectionPaper(section);
	const model: DocumentModel = {
		blocks,
		page: {
			width: twipsToPixels(paper.pageWidthTwips),
			height: twipsToPixels(paper.pageHeightTwips),
			marginTop: twipsToPixels(paper.marginTopTwips),
			marginRight: twipsToPixels(paper.marginRightTwips),
			marginBottom: twipsToPixels(paper.marginBottomTwips),
			marginLeft: twipsToPixels(paper.marginLeftTwips),
		},
		warnings: warningsFor(scanned),
	};
	if (scanned.has('bookmarkEnd')) {
		const ends = sourceBookmarkEnds(blocks);
		if (ends.length) model.sourceBookmarkEnds = ends;
		const starts = blockBookmarkTargets(blocks);
		if (starts.length) model.blockBookmarks = starts;
	}
	if (scanned.has('bookmarkStart') || scanned.has('bookmarkEnd'))
		resolveBookmarkAnchors(blocks, scanned.get('bookmarkStart') ?? [], model.blockBookmarks);
	if (signatures) model.signatures = signatures;
	const stylesFile = zip.file(documentPartPath(drawings.rels, 'styles', 'word/styles.xml'));
	const fontTablePart = documentPartPath(drawings.rels, 'fontTable', 'word/fontTable.xml');
	const fontTable = zip.file(fontTablePart);
	const themeFile = zip.file(documentPartPath(drawings.rels, 'theme', 'word/theme/theme1.xml'));
	const settingsFile = zip.file(documentPartPath(drawings.rels, 'settings', 'word/settings.xml'));
	const numberingPart = documentPartPath(drawings.rels, 'numbering', 'word/numbering.xml');
	const numberingFile = zip.file(numberingPart);
	const numberingRels = numberingFile ? zip.file(relationshipsPartFor(numberingPart)) : null;
	const coreFile = zip.file('docProps/core.xml');

	const [stylesXml, fontTableXml, themeXml, settingsXml, numberingXml, numberingRelsXml, coreXml] =
		await Promise.all([
			stylesFile ? stylesFile.async('string') : Promise.resolve(undefined),
			fontTable ? fontTable.async('string') : Promise.resolve(undefined),
			themeFile ? themeFile.async('string') : Promise.resolve(undefined),
			settingsFile ? settingsFile.async('string') : Promise.resolve(undefined),
			numberingFile ? numberingFile.async('string') : Promise.resolve(undefined),
			numberingRels ? numberingRels.async('string') : Promise.resolve(undefined),
			coreFile ? coreFile.async('string') : Promise.resolve(undefined),
		]);

	let numberingStyles: ReadonlyMap<string, string> = new Map();
	if (stylesXml !== undefined) {
		const stylesRoot = parseReadOnly(stylesXml).documentElement;
		numberingStyles = numberingStyleLists(stylesRoot);
		const catalogs = withParseWarnings(schemaWarnings, () => ({
			paragraph: parseParagraphStyleCatalog(stylesRoot),
			character: parseRunStyleCatalog(stylesRoot),
			table: parseTableStyleCatalog(stylesRoot),
		}));
		if (contentTypesFile && zip.file('_rels/.rels') && !first(stylesRoot, 'docDefaults')) {
			model.usesImplicitNormalStyle = true;
			catalogs.paragraph.docDefaults = { ...implicitNormalParagraphStyles.docDefaults };
			catalogs.character.docDefaults = {
				...implicitNormalRunStyles.docDefaults,
				fontTheme: { ascii: 'minor', hAnsi: 'minor' },
			};
		}
		model.paragraphStyles = catalogs.paragraph;
		model.characterStyles = catalogs.character;
		model.tableStyles = catalogs.table;
		const latent = readLatentStyles(stylesRoot);
		if (latent) model.latentStyles = latent;
		model.warnings.push(
			'Paragraph and character styles resolve supported formatting through basedOn chains, document defaults and toggle rules as Word does. The style lists also offer captured Word built-in styles when latent settings allow them, including body text, headers and footers, notes and hyperlink styles.',
			...model.paragraphStyles.warnings,
			...model.characterStyles.warnings,
			...model.tableStyles.warnings,
		);
	} else if (contentTypesFile && zip.file('_rels/.rels')) {
		model.usesImplicitNormalStyle = true;
		model.tableStyles = { styles: {}, warnings: [] };
	}
	if (fontTableXml !== undefined) {
		const fallbacks = parseFontTable(fontTableXml);
		if (fallbacks.size) model.fontFallbacks = fallbacks;
		if (fontTableXml.includes('fontKey')) {
			const relsXml = await zip.file(relationshipsPartFor(fontTablePart))?.async('string');
			const fontRels = parseRelationships(relsXml);
			const embedded = parseEmbeddedFonts(fontTableXml, (id) => {
				const rel = fontRels.get(id);
				return rel?.mode === 'Internal' ? resolvePartPath(fontTablePart, rel.target) : undefined;
			}).filter((ref) => zip.file(ref.partName));
			if (embedded.length) {
				// Which characters each face draws, for the text Word sets in a fallback face.
				const { embeddedFaceCoverage } = await import('./embedded-coverage');
				for (const ref of embedded) {
					const bytes = await zip
						.file(ref.partName)
						?.async('uint8array')
						.catch(() => undefined);
					const coverage = bytes && embeddedFaceCoverage(bytes, ref.fontKey);
					if (coverage) ref.coverage = coverage;
				}
				model.embeddedFonts = embedded;
			}
		}
	}
	const settingsRoot = settingsXml ? parseReadOnly(settingsXml).documentElement : null;
	if (themeFile && themeXml !== undefined) {
		model.theme = await readWordThemeMedia(zip, themeFile.name, parseTheme(themeXml));
		if (settingsRoot) {
			model.theme.colorMapping = withParseWarnings(schemaWarnings, () =>
				parseColorSchemeMappingFromRoot(settingsRoot),
			);
			const fontScripts = themeFontScriptsFromSettings(settingsRoot);
			if (fontScripts.cs || fontScripts.eastAsia) model.theme.fontScripts = fontScripts;
		}
	}
	if (numberingXml !== undefined) {
		const numberingRelationships = storyRelationships(numberingRelsXml, numberingPart);
		model.numberingCatalog = withParseWarnings(schemaWarnings, () =>
			parseNumberingCatalog(numberingXml, numberingRelationships),
		);
		model.numberingCatalog.warnings.push(
			...linkNumberingStyles(model.numberingCatalog, numberingStyles),
		);
		model.warnings.push(
			'Numbering is resolved for decimal, Roman numeral, letter and every other format Word draws, custom formats and style-linked lists. Resized picture bullets in formats other than VML with PNG can differ from Word.',
			...model.numberingCatalog.warnings,
		);
	} else if (scanned.has('numPr')) {
		model.warnings.push(
			'Paragraphs reference list numbering, but the package has no word/numbering.xml part; numbering is preserved as paragraph XML but not rendered.',
		);
	}
	const parts = await parseDocumentParts(zip, body, blocks, drawings, {
		...(relsXml !== undefined ? { relsXml } : {}),
		...(settingsXml !== undefined ? { settingsXml } : {}),
		settingsRoot,
	});
	model.sections = parts.sections;
	if (parts.compatibilityMode !== undefined) model.compatibilityMode = parts.compatibilityMode;
	if (parts.enableOpenTypeFeatures !== undefined)
		model.enableOpenTypeFeatures = parts.enableOpenTypeFeatures;
	if (parts.overrideTableStyleFontSizeAndJustification !== undefined)
		model.overrideTableStyleFontSizeAndJustification =
			parts.overrideTableStyleFontSizeAndJustification;
	if (parts.doNotUseHtmlParagraphAutoSpacing) model.doNotUseHtmlParagraphAutoSpacing = true;
	if (parts.doNotExpandShiftReturn) model.doNotExpandShiftReturn = true;
	if (parts.noLeading) model.noLeading = true;
	if (parts.adjustLineHeightInTable) model.adjustLineHeightInTable = true;
	if (parts.forgetLastTabAlignment) model.forgetLastTabAlignment = true;
	if (parts.splitPageBreakAndParagraphMark) model.splitPageBreakAndParagraphMark = true;
	if (parts.doNotBreakWrappedTables) model.doNotBreakWrappedTables = true;
	if (parts.useWord2013TrackBottomHyphenation !== undefined)
		model.useWord2013TrackBottomHyphenation = parts.useWord2013TrackBottomHyphenation;
	if (parts.allowHyphenationAtTrackBottom !== undefined)
		model.allowHyphenationAtTrackBottom = parts.allowHyphenationAtTrackBottom;
	if (parts.kinsoku) model.kinsoku = parts.kinsoku;
	if (parts.characterSpacingControl) model.characterSpacingControl = parts.characterSpacingControl;
	if (parts.mathDisplayAlignment !== undefined)
		model.mathDisplayAlignment = parts.mathDisplayAlignment;
	if (parts.footnotes) model.footnotes = parts.footnotes;
	if (parts.footnoteSeparators) model.footnoteSeparators = parts.footnoteSeparators;
	if (parts.endnotes) model.endnotes = parts.endnotes;
	if (parts.endnoteSeparators) model.endnoteSeparators = parts.endnoteSeparators;
	if (parts.footnoteNumFmt) model.footnoteNumFmt = parts.footnoteNumFmt;
	if (parts.endnoteNumFmt) model.endnoteNumFmt = parts.endnoteNumFmt;
	if (parts.endnotePosition) model.endnotePosition = parts.endnotePosition;
	if (parts.evenAndOddHeaders) model.evenAndOddHeaders = true;
	if (parts.balanceSingleByteDoubleByteWidth) model.balanceSingleByteDoubleByteWidth = true;
	if (parts.gutterAtTop) model.gutterAtTop = true;
	if (parts.autoHyphenation) model.autoHyphenation = true;
	if (parts.hyphenationZoneTwips !== undefined)
		model.hyphenationZoneTwips = parts.hyphenationZoneTwips;
	if (parts.consecutiveHyphenLimit !== undefined)
		model.consecutiveHyphenLimit = parts.consecutiveHyphenLimit;
	if (parts.doNotHyphenateCaps) model.doNotHyphenateCaps = true;
	if (coreXml !== undefined) {
		const properties = parseCoreProperties(coreXml);
		if (properties) model.properties = properties;
	}
	const [packageProperties, packageInformation, mailMerge, commentParts] = await Promise.all([
		readPackageProperties(zip),
		readPackageInformation(zip),
		readMailMergeSettings(zip, drawings.rels, settingsXml),
		readCommentParts(zip),
	]);
	if (oversizedAppPropertiesEntry(zip))
		model.warnings.push(oversizedPropertyPartWarning(PROPERTY_PART_NAMES.app));
	if (packageProperties) model.packageProperties = packageProperties;
	if (packageInformation) model.packageInformation = packageInformation;
	if (mailMerge) model.mailMerge = mailMerge;
	await Promise.all([
		readPlaceholderTexts(zip, drawings.rels, model),
		readGlossaryEntries(zip, drawings.rels, model),
	]);
	const pageColor = parsePageBackground(document.documentElement, model.theme);
	if (pageColor) model.pageColor = pageColor;
	const pageColorTheme = pageColor && parsePageBackgroundTheme(document.documentElement);
	if (pageColorTheme && model.theme) model.pageColorTheme = pageColorTheme;
	const patternPart = pagePatternPartName(document.documentElement, drawings);
	const patternBytes = patternPart ? await zip.file(patternPart)?.async('uint8array') : undefined;
	const pageFill = parsePageFill(document.documentElement, { ...drawings, patternBytes });
	if (pageFill) model.pageFill = pageFill;
	model.warnings.push(...parts.warnings);
	if (
		blocks.some(
			(block) => block.type === 'table' && !block.structureEditable && !block.restructurable,
		)
	)
		model.warnings.push(
			'Tables with tracked cell merges (cellMerge), rows wider than their grid or unrecognised elements around rows or cells can be read, but their row and column structure cannot be edited yet.',
		);
	if (commentParts.comments.xml) {
		model.comments = parseComments(
			commentParts.comments.xml,
			commentParts.extended.xml,
			commentParts.ids.xml,
			commentParts.extensible.xml,
		);
	}
	if (settingsRoot) {
		model.trackChanges = parseTrackChangesFromRoot(settingsRoot);
		const variables = readDocumentVariables(settingsRoot);
		if (variables) model.documentVariables = variables;
		const tabStop = parseTwips(getW(first(settingsRoot, 'defaultTabStop'), 'val'));
		if (tabStop !== undefined) model.defaultTabStopTwips = tabStop >= 65536 ? twips(0) : tabStop;
		Object.assign(
			model,
			parseReviewPreferencesFromRoot(settingsRoot),
			parseFormSettingsFromRoot(settingsRoot),
		);
		const warning = model.protection?.enforced && protectionWarning(model.protection.edit);
		if (warning) model.warnings.push(warning);
	}
	if (
		blocks.some(
			(block) =>
				block.type === 'table' &&
				block.rows.some((row) => row.some((cell) => cell.nestedTables?.length)),
		)
	)
		model.warnings.push(
			'Text and structure (rows, columns, merged and split cells) of nested tables are editable; their borders, shading and other formatting are preserved but cannot be changed.',
		);
	// Every block that can hold a drawing: body, headers, footers, footnotes and endnotes.
	const pictureBlocks = documentDrawingBlocks({ ...model, blocks });
	// The SmartArt loader and layout engine load only for a document with a diagram.
	if (diagramsIn(pictureBlocks).length) {
		const { resolveDocumentDiagrams } = await import('./diagram-resolve');
		await resolveDocumentDiagrams(pictureBlocks, async (partName) =>
			zip.file(partName)?.async('string'),
		);
	}
	// The chart engine loads only for a document with a chart, and before its first layout.
	if (chartsIn(pictureBlocks).length) {
		const [{ resolveDocumentCharts }] = await Promise.all([
			import('./chart'),
			prepareDocxChartLayout(),
		]);
		await resolveDocumentCharts(
			pictureBlocks,
			async (partName) => zip.file(partName)?.async('string'),
			async (partName) => zip.file(partName)?.async('uint8array'),
		);
	}
	await resolveDocumentInk(pictureBlocks, async (partName) => zip.file(partName)?.async('string'));
	model.warnings.push(
		...imageWarnings(blocks),
		...storyBookmarkWarnings(model),
		...diagramWarnings(pictureBlocks),
	);
	for (const warning of schemaWarnings) addUniqueWarning(model.warnings, warning);
	// Pictures anywhere in the document: body, headers, footers, footnotes and endnotes.
	const imagePartNames = picturePartNames(pictureBlocks);
	const pictureBullets = Object.values(model.numberingCatalog?.pictureBullets ?? {});
	for (const bullet of pictureBullets) imagePartNames.add(bullet.partName);
	if (model.pageFill?.kind === 'picture') imagePartNames.add(model.pageFill.partName);
	const media = new Map<string, Uint8Array>();
	if (imagePartNames.size > 0) {
		const entries = await Promise.all(
			[...imagePartNames].map(async (partName) => {
				const part = zip.file(partName);
				return part ? ([partName, await part.async('uint8array')] as const) : undefined;
			}),
		);
		for (const entry of entries) {
			if (entry) media.set(entry[0], entry[1]);
		}
	}
	resolvePictureBulletIntrinsicHeights(pictureBullets, media);
	if (vba.warning) model.warnings.push(vba.warning);
	const extension = officeFileExtension(contentTypeForPart(drawings.contentTypes, mainPart));
	const context: PackageContext = {
		original,
		mainPart,
		packageExtension:
			extension === 'dotx' || extension === 'dotm' || extension === 'docm' ? extension : 'docx',
		...(strict ? { strict: true } : {}),
		zipLimits: limits.zip,
		sourceXml,
		// A related (or unresolved) project the package does not trust is removed by every save.
		...(hasUntrustedVbaProject(vba.vba) ? { untrustedVba: true as const } : {}),
		...(document instanceof LiteDocument
			? {}
			: { sourceDocument: { ref: new WeakRef(document), serialize: buildXml } }),
		base: clonePlain(model),
	};
	remember(model, context);
	return { model, context, media, ...(vba.vba ? { vba: vba.vba } : {}) };
}

export async function loadDocx(
	input: Uint8Array | ArrayBuffer,
	options: DocxLoadOptions = {},
): Promise<LoadedDocument> {
	const { model, context, media, vba } = await readPackage(input, options);
	await prepareListNumberFormats(model.numberingCatalog);
	return {
		model,
		media,
		packageExtension: context.packageExtension ?? 'docx',
		...(vba ? { vba } : {}),
		vbaProject: async () =>
			vba?.hasProject
				? (await import('../opc/vba')).vbaProjectBytes(context.original, context.zipLimits)
				: undefined,
		save: async (next = model, pendingMedia, options) => {
			if (next !== model) remember(next, context);
			// The writer is downloaded on the first save, not with the loader.
			return (await import('./save')).saveDocx(next, pendingMedia, options);
		},
	};
}
