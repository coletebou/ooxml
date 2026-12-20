import {
	generateZipIncremental,
	keepCompressedMedia,
	snapshotZipForIncrementalSave,
	tryIndexZipArchive,
	type ZipSaveSnapshot,
} from '../opc/zip-save';
import { captureVbaOptions, editVbaLazily } from '../opc/vba-sign';
import { setWordPackageKind } from './package-kind';
import { bindSaveEnvironment, dateZipEntries, saveEnvironment } from '../opc/reproducible';
import { applyStyleCatalogs } from './style-catalog-save';
import { hasDocxCharts } from './chart-model';
import { applyWordTheme } from './theme-save';
import { refreshThemeColorCaches } from './theme-cache-refresh';
import { defaultWordTheme } from './default-theme';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import JSZip from 'jszip';
import { openZip } from '../opc/zip-limits';
import { dropAddedFolders, entryNames } from '../opc/zip-folders';
import { stripPackageSignatures } from '../opc/signature/package';
import type { DocumentModel, PendingMediaPart, SaveOptions } from './model';
import { blockCopiesOf } from './block-copies';
import { withMergeMedia } from './merge-media';
import { deepEqual } from './deep-equal';
import { stampModified } from './save-modified';
import { applyDataBindings } from './data-binding';
import { writeGlossaryEntries } from './glossary-document';
import { writeBibliographyPart } from './bibliography-part';
import { buildXml, parseXml, type XmlDocument } from './xml';
import type { PackageContext } from './parse';
import { applyModel } from './write';
import { DocPrIdAllocator, readPackageDocPrIds } from './docpr-ids';
import { assertValidDocumentModel, assertValidDocxSaveModel } from './validate-model';
import { applyCoreProperties } from './core-properties';
import { applyPackageInformation } from './package-information-save';
import { writeMailMergeSettings } from './mail-merge/settings';
import { scrubPersonalParts } from './personal-information';
import { applyNumberingCatalog } from './numbering-package';
import { applyHeaderFooterEdits, createHeaderFooterParts } from './write-header-footer';
import { applyNoteEdits } from './write-notes';
import { writeNewRelationships } from './part-relationships';
import { pruneReleasedMedia } from './prune-media';
import {
	applyCompatibilityMode,
	applyCompatSetting,
	applyDocumentProtection,
	applySettingsFlag,
	applyTrackChangesSetting,
} from './settings';
import { writeNewSettings } from './settings-new';
import { applyPageBackground, pageColorChanged, savedPageColorTheme } from './page-background';
import { applyComments } from './write-comments';
import { numberCommentIds } from './comment-spans';
import { refreshStyleRefFields } from './style-ref-fields';
import { refreshComputedFields } from './field-updates';
import { diagramsIn } from './diagram-document';
import { applyInkPartEdits } from './ink-save';

import { maxWordId, numberRevisionIds } from './revision-ids';
import { numberMoveNames } from './move-names';
import {
	bindMainDocumentPart,
	documentRelationshipsPart,
	mainDocumentPart,
	parseRelationships,
} from './package-parts';
import { packageContextOf } from './save-context';
import { scanUsedRelationshipIds } from './relationship-allocator';
import { ReplayableIds, spliceIndex, trySplice } from './save-splice';
import {
	hasPlainTextChanges,
	rememberSavedTextBody,
	takeSavedTextBody,
	textBodyForSave,
} from './save-text-body';

function newDocument(): XmlDocument {
	return parseXml(
		'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>',
	);
}

function takeSourceDocument(binding: PackageContext | undefined) {
	const source = binding?.sourceDocument;
	if (binding) delete binding.sourceDocument;
	const loaded = source?.ref.deref();
	// The loading entry point's serializer remembers the source's XML declaration line ending.
	if (source && loaded) return { document: loaded, serialize: source.serialize };
	return { document: binding ? parseXml(binding.sourceXml) : newDocument(), serialize: buildXml };
}

/**
 * `model` with its header and footer STYLEREF and computed field results (DOCPROPERTY...)
 * brought up to date, or undefined when none changes. Word updates those fields as it draws each
 * page, so a saved header should not keep a stale result; a part the writer cannot rebuild with
 * the new results keeps the ones it has, and a model the update cannot read is saved as it is:
 * the update never makes a save fail.
 */
/** `model` with its body's computed field results up to date, or undefined when none changes. */
function bodyResults(model: DocumentModel): DocumentModel | undefined {
	try {
		const refreshed = refreshComputedFields(model, { body: true });
		if (refreshed.blocks === model.blocks) return undefined;
		const body = { ...model, blocks: refreshed.blocks };
		assertValidDocumentModel(body);
		return body;
	} catch {
		return undefined;
	}
}

function headerFooterResults(model: DocumentModel): DocumentModel | undefined {
	try {
		const refreshed = refreshStyleRefFields(refreshComputedFields(model));
		if (refreshed === model) return undefined;
		assertValidDocumentModel(refreshed);
		return refreshed;
	} catch {
		return undefined;
	}
}

export async function saveDocx(
	model: DocumentModel,
	pendingMedia?: ReadonlyMap<string, PendingMediaPart>,
	options?: SaveOptions,
): Promise<Uint8Array> {
	if (options) options = captureVbaOptions(options);
	const ids = new Set<string>();
	for (const block of model.blocks) {
		if (ids.has(block.id)) throw new Error(`Duplicate document block id: ${block.id}`);
		ids.add(block.id);
		if (block.type === 'table')
			for (const row of block.rows)
				for (const cell of row)
					for (const paragraph of cell.paragraphs) {
						if (ids.has(paragraph.id))
							throw new Error(`Duplicate document node id: ${paragraph.id}`);
						ids.add(paragraph.id);
					}
	}
	const binding = packageContextOf(model);
	const copies = blockCopiesOf(model);
	pendingMedia = withMergeMedia(model, pendingMedia);
	// Macros the package does not trust are removed by every save (one decision, taken at load).
	const vbaProject =
		options?.vbaProject === undefined && binding?.untrustedVba ? null : options?.vbaProject;
	const sourceKind = binding?.packageExtension?.startsWith('dot') ? 'template' : 'document';
	if (
		binding &&
		vbaProject === undefined &&
		(!options?.packageKind || options.packageKind === sourceKind) &&
		deepEqual(model, binding.base)
	)
		return new Uint8Array(binding.original);
	assertValidDocxSaveModel(model, binding?.base);
	const textBody = binding && textBodyForSave(model, binding);
	const previousTextBody = textBody && binding ? takeSavedTextBody(binding, textBody) : undefined;
	const maxSourceId = binding ? (binding.sourceMaxWordId ??= maxWordId(binding.sourceXml)) : -1;
	model = numberMoveNames(
		numberRevisionIds(numberCommentIds(model, binding?.base.comments), maxSourceId),
	);
	// The source DOM is parsed only when the body cannot be spliced (save-body-splice.ts).
	let source: { document: XmlDocument; serialize: (document: XmlDocument) => string } | undefined =
		previousTextBody;
	let originalBlocks = previousTextBody?.blocks ?? binding?.base.blocks ?? [];
	const index = spliceIndex(binding, Boolean(copies?.size), Boolean(previousTextBody));
	const zip = binding ? await openZip(binding.original, binding.zipLimits) : new JSZip();
	let zipSnapshot: ZipSaveSnapshot | null | undefined;
	if (binding) {
		if (binding.archiveIndex === undefined) {
			binding.archiveIndex = tryIndexZipArchive(binding.original, binding.zipLimits);
		}
		zipSnapshot = snapshotZipForIncrementalSave(zip, binding.archiveIndex);
	}
	if (binding?.mainPart) bindMainDocumentPart(zip, binding.mainPart);
	const mainPart = mainDocumentPart(zip);
	const mapStrictPackageParts = binding?.strict
		? (await import('../opc/strict-markup')).mapStrictPackageParts
		: undefined;
	await mapStrictPackageParts?.(zip, mainPart, 'read');
	// The clock and id source every writer of this save reads (`saveEnvironmentOf(zip)`).
	const minorFont = model.theme?.fonts.minor.latin;
	const env = { ...saveEnvironment(options), ...(minorFont && { minorFont }) };
	// An abandoned splice gives its ids back to the writers after it.
	const replayable = index ? new ReplayableIds(env.ids) : undefined;
	if (replayable) env.ids = replayable;
	bindSaveEnvironment(zip, env);
	const sourceEntries = entryNames(zip);
	const docPrIds = new DocPrIdAllocator();
	if (binding) {
		const ids = (binding.sourceDrawingIds ??= readPackageDocPrIds(zip));
		try {
			for (const id of await ids) docPrIds.reserve(id);
		} catch (cause) {
			if (binding.sourceDrawingIds === ids) delete binding.sourceDrawingIds;
			throw cause;
		}
	}
	if (!binding) {
		zip.file(
			'[Content_Types].xml',
			'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
		);
		zip.file(
			'_rels/.rels',
			'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
		);
	}
	// Header/footer parts the model added exist (with their relationships) before the body is written.
	const headerFooterIds = await createHeaderFooterParts(zip, model, binding?.base, docPrIds);
	const existingRelationships = parseRelationships(
		await zip.file(documentRelationshipsPart(zip))?.async('string'),
	);
	// The body's computed field results (DOCPROPERTY...) are saved up to date; a body the writer
	// cannot rebuild with them is written as the model holds it.
	const preferred = bodyResults(model);
	const spliced =
		binding && index && replayable
			? trySplice(
					binding,
					index,
					preferred ? [preferred, model] : [model],
					docPrIds,
					replayable,
					(target, next, original, scope) =>
						applyModel(
							bindSaveEnvironment(target, env),
							next,
							original,
							[
								...(binding.sourceRelationshipIds ??= index.relationshipIds),
								...existingRelationships.keys(),
							],
							binding.base.sections ?? [],
							docPrIds,
							headerFooterIds,
							copies,
							scope,
							existingRelationships,
						),
				)
			: undefined;
	let document: XmlDocument | undefined;
	let keepTextBody: boolean | undefined;
	let newRelationships: ReturnType<typeof applyModel>['newRelationships'];
	if (spliced) {
		zip.file(mainPart, spliced.xml);
		newRelationships = spliced.result.newRelationships;
	} else {
		source ??= takeSourceDocument(binding);
		keepTextBody = Boolean(
			textBody && (previousTextBody || hasPlainTextChanges(source.document, textBody)),
		);
		const sourceIds = binding
			? (binding.sourceRelationshipIds ??= scanUsedRelationshipIds(source.document))
			: [];
		const reservedRelationships = [...sourceIds, ...existingRelationships.keys()];
		const write = (target: XmlDocument, next: DocumentModel) =>
			applyModel(
				target,
				next,
				originalBlocks,
				reservedRelationships,
				binding?.base.sections ?? [],
				docPrIds,
				headerFooterIds,
				copies,
				undefined,
				existingRelationships,
			);
		document = bindSaveEnvironment(source.document, env);
		let written: ReturnType<typeof write> | undefined;
		if (preferred)
			try {
				written = write(document, preferred);
			} catch {
				source = takeSourceDocument(binding);
				document = bindSaveEnvironment(source.document, env);
				originalBlocks = binding?.base.blocks ?? [];
			}
		({ newRelationships } = written ?? write(document, model));
		if (pageColorChanged(model, binding?.base))
			applyPageBackground(document, model.pageColor, savedPageColorTheme(model, binding?.base));
		zip.file(mainPart, source.serialize(document));
	}
	await writeNewRelationships(zip, mainPart, newRelationships, pendingMedia);
	// The SmartArt writers load only when the document or its loaded base has a diagram.
	if (diagramsIn(model.blocks).length || (binding && diagramsIn(binding.base.blocks).length)) {
		const [{ applyDiagramEdits }, { applyGeneratedDiagramCaches }] = await Promise.all([
			import('./diagram-save'),
			import('./diagram-cache'),
		]);
		const kept = binding
			? await applyDiagramEdits(zip, model.blocks, binding.base.blocks, pendingMedia)
			: undefined;
		await applyGeneratedDiagramCaches(
			zip,
			model.blocks,
			binding?.base.blocks ?? [],
			model.theme,
			kept,
		);
	}
	await applyHeaderFooterEdits(
		zip,
		model,
		binding?.base ?? { ...model, sections: [] },
		pendingMedia,
		docPrIds,
		headerFooterResults(model),
		copies,
	);
	// A new document starts without notes, so every note is created along with its part.
	await applyNoteEdits(
		zip,
		model,
		binding?.base ?? { ...model, footnotes: [], endnotes: [] },
		pendingMedia,
		docPrIds,
		copies,
	);
	// Edited charts are written back with their workbooks; unedited chart parts are not touched.
	if (hasDocxCharts(model) || (binding && hasDocxCharts(binding.base))) {
		const { applyChartPartEdits } = await import('./chart-save');
		await applyChartPartEdits(zip, model, binding?.base);
	}
	await applyInkPartEdits(zip, model, binding?.base, docPrIds.keptInk);
	// A new document gets a whole settings part, which the single-setting writers below then patch.
	if (!binding) await writeNewSettings(zip, model);
	await applyNumberingCatalog(zip, model, binding, pendingMedia);
	await applyCoreProperties(zip, model.properties, binding?.base.properties);
	await applyStyleCatalogs(zip, model, binding?.base);
	// A new document is saved with a theme, as Word saves one: its styles refer to the theme fonts.
	await applyWordTheme(
		zip,
		model.theme ?? (binding ? undefined : defaultWordTheme()),
		binding?.base.theme,
	);
	if (model.compatibilityMode !== binding?.base.compatibilityMode)
		await applyCompatibilityMode(zip, model.compatibilityMode);
	const override = model.overrideTableStyleFontSizeAndJustification;
	if (override !== binding?.base.overrideTableStyleFontSizeAndJustification)
		await applyCompatSetting(
			zip,
			'overrideTableStyleFontSizeAndJustification',
			override === undefined ? undefined : String(override),
		);
	for (const name of [
		'enableOpenTypeFeatures',
		'useWord2013TrackBottomHyphenation',
		'allowHyphenationAtTrackBottom',
	] as const) {
		const value = model[name];
		if (value !== binding?.base[name])
			await applyCompatSetting(zip, name, value === undefined ? undefined : value ? '1' : '0');
	}
	if (Boolean(model.evenAndOddHeaders) !== Boolean(binding?.base.evenAndOddHeaders))
		await applySettingsFlag(zip, 'evenAndOddHeaders', Boolean(model.evenAndOddHeaders));
	if (Boolean(model.gutterAtTop) !== Boolean(binding?.base.gutterAtTop))
		await applySettingsFlag(zip, 'gutterAtTop', Boolean(model.gutterAtTop));
	// Word shows a page colour only when settings.xml asks for background shapes.
	if (model.pageColor !== binding?.base.pageColor)
		await applySettingsFlag(zip, 'displayBackgroundShape', Boolean(model.pageColor));
	if (Boolean(model.autoHyphenation) !== Boolean(binding?.base.autoHyphenation))
		await applySettingsFlag(zip, 'autoHyphenation', Boolean(model.autoHyphenation));
	if (model.trackChanges !== binding?.base.trackChanges)
		await applyTrackChangesSetting(zip, model.trackChanges === true);
	if (!deepEqual(model.protection, binding?.base.protection))
		await applyDocumentProtection(zip, model.protection);
	for (const [key, flag] of [
		['trackFormatting', 'doNotTrackFormatting'],
		['trackMoves', 'doNotTrackMoves'],
	] as const)
		if ((model[key] !== false) !== (binding?.base[key] !== false))
			await applySettingsFlag(zip, flag, model[key] === false);
	if (!deepEqual(model.comments ?? [], binding?.base.comments ?? []))
		await applyComments(zip, model.comments ?? [], docPrIds);
	await applyPackageInformation(zip, model.packageInformation, binding?.base.packageInformation);
	// Bound edits go last, so the package information writer cannot overwrite them; bindings are read
	// from the document as written, so a control inserted in this session counts.
	await applyDataBindings(zip, model, binding?.base ?? { ...model, blocks: [] }, () =>
		zip.file(mainPart)!.async('string'),
	);
	await writeGlossaryEntries(zip, model, binding?.base);
	await writeBibliographyPart(
		zip,
		model.packageInformation?.bibliography,
		binding?.base.packageInformation?.bibliography,
	);
	await writeMailMergeSettings(zip, model.mailMerge, binding?.base.mailMerge);
	// Word recomputes the colour it caches for each theme reference when the theme's colours change
	// (or a document gets its first theme). Every part is written by now, comments included.
	const baseTheme = binding?.base.theme;
	if (
		model.theme &&
		JSON.stringify([model.theme.colors, model.theme.colorMapping]) !==
			JSON.stringify(baseTheme && [baseTheme.colors, baseTheme.colorMapping])
	)
		await refreshThemeColorCaches(zip, model.theme);
	const privacy = model.packageInformation;
	if (privacy?.removePersonalInformation)
		await scrubPersonalParts(zip, privacy.removeDateAndTime === true);
	if (binding)
		await stampModified(
			zip,
			options?.modified,
			privacy?.removePersonalInformation === true,
			env.now,
		);
	if (binding) await stripPackageSignatures(zip);
	if (vbaProject !== undefined) await editVbaLazily(zip, vbaProject, { ...options, mainPart });
	if (options?.packageKind) await setWordPackageKind(zip, mainPart, options.packageKind);
	await mapStrictPackageParts?.(zip, mainPart, 'write');
	if (env.releasedMedia) await pruneReleasedMedia(zip, env.releasedMedia);
	dropAddedFolders(zip, sourceEntries);
	keepCompressedMedia(zip);
	dateZipEntries(zip, env.zipDate);
	const bytes = await generateZipIncremental(zip, zipSnapshot, { date: env.zipDate, level: 3 });
	if (binding && textBody && keepTextBody && !preferred && document && source)
		rememberSavedTextBody(binding, textBody, document, source.serialize);
	return bytes;
}
