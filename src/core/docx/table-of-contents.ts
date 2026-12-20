// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Table of contents fields (`TOC \o "1-3"`): builds entries from heading paragraphs and finds or
// refreshes an existing TOC field that spans body paragraphs.
import { expectDefined } from './expect-defined';
import { blockBookmarksByParagraph } from './block-bookmarks';
import { fieldName } from './field-runs';
import { resolveParagraphFormatting } from './paragraph-styles';
import { tocSwitches, type TocSwitches } from './toc-switches';
import { captionParagraphs, tocCaptionLabel } from './table-of-figures';
import { signedTwips, twips, type Twips } from './units';
import { cachedResolver, chainResolver } from './style-inheritance';
import type { Block, DocumentModel, Paragraph, ParagraphStyleCatalog, TextRun } from './model';

export const DEFAULT_TOC_INSTRUCTION = ' TOC \\o "1-3" \\h \\z \\u ';
/** Word's result text when a TOC has no entries. */
export const EMPTY_TOC_TEXT = 'No table of contents entries found.';
/** Word's result text when a table of figures has no entries. */
export const EMPTY_FIGURES_TEXT = 'No table of figures entries found.';

/** The heading level (1–9) of a paragraph, from its style id or Word's built-in `heading N` name. */
export function headingLevel(
	paragraph: Paragraph,
	catalog?: ParagraphStyleCatalog,
): number | undefined {
	const styleId = paragraph.style;
	if (!styleId) return undefined;
	if (!catalog || !Object.hasOwn(catalog.styles, styleId)) return namedLevel(styleId);
	const styles = catalog.styles;
	// A style's own name, then a `basedOn` id the catalog does not define (read as a name).
	return cachedResolver(headingResolvers, styles, () =>
		chainResolver<ParagraphStyleCatalog['styles'][string], { level?: number }>(
			styles,
			(style, id) => {
				const parent = style.basedOn;
				const level =
					namedLevel(style.name ?? id) ??
					(parent && !Object.hasOwn(styles, parent) ? namedLevel(parent) : undefined);
				return level === undefined ? undefined : { level };
			},
			(_resolved, nearer) => nearer,
			{},
		),
	)(styleId)?.level;
}

const headingResolvers = new WeakMap<
	object,
	(id: string | undefined) => { level?: number } | undefined
>();

const namedLevel = (name: string): number | undefined => {
	const match = /^heading\s*([1-9])$/i.exec(name);
	return match ? Number(match[1]) : undefined;
};

/** The outline levels a TOC instruction collects (`\o "1-3"`); Word's default is 1–9. */
export function tocLevels(instruction: string): { from: number; to: number } {
	const match = /\\o\s*"?(\d)\s*-\s*(\d)"?/.exec(instruction);
	return match ? { from: Number(match[1]), to: Number(match[2]) } : { from: 1, to: 9 };
}

const plainText = (paragraph: Paragraph) =>
	paragraph.runs
		.filter((run) => !run.fieldCode && !run.fieldChar && !run.noteReference && !run.image)
		.filter((run) => run.revision?.kind !== 'delete' && run.revision?.kind !== 'moveFrom')
		.map((run) => run.text.replace(/[\t\n]/g, ' '))
		.join('')
		.trim();

export interface TocEntry {
	level: number;
	text: string;
	blockId: string;
}

/** Heading paragraphs in body order that a TOC with `instruction` lists. */
export function tocEntries(
	model: DocumentModel,
	instruction = DEFAULT_TOC_INSTRUCTION,
): TocEntry[] {
	const label = tocCaptionLabel(instruction);
	if (label)
		return captionParagraphs(model, label)
			.map((paragraph) => ({ level: 1, text: plainText(paragraph), blockId: paragraph.id }))
			.filter((entry) => entry.text);
	const switches = tocSwitches(instruction);
	const entries: TocEntry[] = [];
	for (const block of model.blocks) {
		if (block.type !== 'paragraph') continue;
		const level = entryLevel(block, model.paragraphStyles, switches);
		const text = plainText(block);
		if (level !== undefined && text) entries.push({ level, text, blockId: block.id });
	}
	return entries;
}

/** The level a paragraph gets in a TOC, or undefined when the field does not collect it. */
function entryLevel(
	paragraph: Paragraph,
	catalog: ParagraphStyleCatalog | undefined,
	switches: TocSwitches,
): number | undefined {
	const inRange = (level: number | undefined) =>
		level !== undefined && level >= switches.from && level <= switches.to ? level : undefined;
	if (switches.styles.size > 0 && paragraph.style) {
		const name = catalog?.styles[paragraph.style]?.name;
		const mapped =
			switches.styles.get(paragraph.style.toLowerCase()) ??
			(name ? switches.styles.get(name.toLowerCase()) : undefined);
		if (mapped !== undefined) return mapped;
	}
	if (switches.headings) {
		const heading = inRange(headingLevel(paragraph, catalog));
		if (heading !== undefined) return heading;
	}
	if (switches.outline) {
		const outline = catalog
			? resolveParagraphFormatting(paragraph, catalog).outlineLevel
			: paragraph.outlineLevel;
		return inRange(outline || undefined);
	}
	return undefined;
}

export interface TocOptions {
	instruction?: string;
	/** Page number text per heading block id, from pagination; entries without one show no number. */
	pageNumbers?: ReadonlyMap<string, string>;
	/** Text width in twips, for the right-aligned page-number tab stop. */
	contentWidthTwips?: Twips;
	/** Creates unique paragraph ids. */
	newId: () => string;
	/**
	 * `_Toc` bookmark per heading block id. With it, entries link to their heading and number
	 * their page with a `PAGEREF` field, as Word writes a TOC with the `\h` switch.
	 */
	bookmarks?: ReadonlyMap<string, string>;
}

/** An entry as Word writes it: a hyperlink to the heading's bookmark holding text, tab and PAGEREF. */
function linkedEntry(text: string, bookmark: string, page: string | undefined): TextRun[] {
	const link = { anchor: bookmark };
	const runs: TextRun[] = [{ text: page === undefined ? text : `${text}\t`, link }];
	if (page === undefined) return runs;
	const instr = `PAGEREF ${bookmark} \\h`;
	return [
		...runs,
		{ text: '', fieldChar: 'begin', link },
		{ text: '', fieldCode: ` ${instr} `, link },
		{ text: '', fieldChar: 'separate', link },
		{ text: page, field: { instr }, link },
		{ text: '', fieldChar: 'end', link },
	];
}

/**
 * The `_Toc` bookmark each entry links to: the heading's existing one, or a new unique name.
 * Returns only headings that need a new bookmark added in `added`.
 */
export function tocBookmarks(
	model: DocumentModel,
	entries: TocEntry[],
): { bookmarks: Map<string, string>; added: Map<string, string> } {
	const used = new Set<string>();
	const paragraphs = new Map<string, Paragraph>();
	for (const block of model.blocks)
		for (const paragraph of block.type === 'paragraph'
			? [block]
			: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs))) {
			paragraphs.set(paragraph.id, paragraph);
			for (const name of paragraph.bookmarks ?? []) used.add(name);
		}
	for (const [name] of model.blockBookmarks ?? []) used.add(name);
	// A heading's `_Toc` bookmark may start just before it, between blocks.
	const between = blockBookmarksByParagraph(model);
	const bookmarks = new Map<string, string>();
	const added = new Map<string, string>();
	let seed = 100000000;
	for (const entry of entries) {
		const existing = [
			...(between.get(entry.blockId) ?? []),
			...(paragraphs.get(entry.blockId)?.bookmarks ?? []),
		].find((name) => name.startsWith('_Toc'));
		if (existing) {
			bookmarks.set(entry.blockId, existing);
			continue;
		}
		while (used.has(`_Toc${seed}`)) seed++;
		const name = `_Toc${seed++}`;
		used.add(name);
		bookmarks.set(entry.blockId, name);
		added.set(entry.blockId, name);
	}
	return { bookmarks, added };
}

/** Whether a TOC instruction asks for hyperlinked entries (`\h`). */
export const tocHyperlinks = (instruction: string): boolean => /\\h\b/.test(instruction);

/** `model` with new `_Toc` bookmarks added to the heading paragraphs named in `added`. */
export function withTocBookmarks(
	model: DocumentModel,
	added: ReadonlyMap<string, string>,
): DocumentModel {
	if (!added.size) return model;
	const mark = (paragraph: Paragraph): Paragraph => {
		const name = added.get(paragraph.id);
		return name ? { ...paragraph, bookmarks: [...(paragraph.bookmarks ?? []), name] } : paragraph;
	};
	return {
		...model,
		blocks: model.blocks.map((block) =>
			block.type === 'paragraph'
				? mark(block)
				: {
						...block,
						rows: block.rows.map((row) =>
							row.map((cell) => ({ ...cell, paragraphs: cell.paragraphs.map(mark) })),
						),
					},
		),
	};
}

/**
 * The TOC as body paragraphs: one per entry, wrapped in a complex field whose begin, code and
 * separator open the first paragraph and whose end closes the last. Entries use Word's `TOCn`
 * styles when the document defines them and matching direct indents otherwise.
 */
export function buildTableOfContents(model: DocumentModel, options: TocOptions): Paragraph[] {
	const instruction = options.instruction ?? DEFAULT_TOC_INSTRUCTION;
	const field = { instr: instruction.trim() };
	const width = options.contentWidthTwips ?? twips(9360);
	const styles = model.paragraphStyles?.styles ?? {};
	const entries = tocEntries(model, instruction);
	const figures = tocCaptionLabel(instruction) !== undefined;
	const paragraphs: Paragraph[] = (entries.length ? entries : [undefined]).map((entry) => {
		const level = entry?.level ?? 1;
		const style = figures ? 'TableofFigures' : `TOC${level}`;
		const page = entry ? options.pageNumbers?.get(entry.blockId) : undefined;
		const bookmark = entry ? options.bookmarks?.get(entry.blockId) : undefined;
		const runs: TextRun[] = !entry
			? [{ text: figures ? EMPTY_FIGURES_TEXT : EMPTY_TOC_TEXT, bold: true, field }]
			: bookmark
				? linkedEntry(entry.text, bookmark, page)
				: [{ text: page ? `${entry.text}\t${page}` : entry.text, field }];
		return {
			type: 'paragraph',
			id: options.newId(),
			runs,
			...(styles[style]
				? { style }
				: {
						...(level > 1 ? { indentLeftTwips: signedTwips((level - 1) * 220) } : {}),
						spacingAfterTwips: twips(100),
					}),
			tabStops: [{ posTwips: width, align: 'right', leader: 'dot' }],
		};
	});
	expectDefined(paragraphs[0], 'first table of contents paragraph').runs.unshift(
		{ text: '', fieldChar: 'begin' },
		{ text: '', fieldCode: instruction },
		{ text: '', fieldChar: 'separate' },
	);
	paragraphs.at(-1)!.runs.push({ text: '', fieldChar: 'end' });
	return paragraphs;
}

export interface TocLocation {
	/** Body block indexes of the paragraphs holding the field's begin and end markers. */
	start: number;
	end: number;
	instruction: string;
	/** Runs before the begin marker and after the end marker, kept when the TOC is rebuilt. */
	before: TextRun[];
	after: TextRun[];
}

/** The first heading TOC field in the body (or the first TOC `accepts`), following nested fields with a marker stack. */
export function findTableOfContents(
	blocks: Block[],
	accepts: (instruction: string) => boolean = (instruction) =>
		tocCaptionLabel(instruction) === undefined,
): TocLocation | undefined {
	// A field a tracked deletion or move removes is not the document's TOC.
	const removed = (run: TextRun) =>
		run.revision?.kind === 'delete' || run.revision?.kind === 'moveFrom';
	const stack: { code: string; block: number; run: number; removed: boolean }[] = [];
	for (let index = 0; index < blocks.length; index++) {
		const block = blocks[index];
		if (block?.type !== 'paragraph') continue;
		for (const [runIndex, run] of block.runs.entries()) {
			if (run.fieldChar === 'begin')
				stack.push({ code: '', block: index, run: runIndex, removed: removed(run) });
			else if (run.fieldCode !== undefined && stack.at(-1)) {
				const frame = expectDefined(stack.at(-1), 'open field frame');
				frame.code += run.fieldCode;
				if (removed(run)) frame.removed = true;
			} else if (run.fieldChar === 'end') {
				const frame = stack.pop();
				if (!frame || frame.removed || fieldName(frame.code) !== 'TOC' || !accepts(frame.code))
					continue;
				const first = blocks[frame.block] as Paragraph;
				return {
					start: frame.block,
					end: index,
					instruction: frame.code,
					before: first.runs.slice(0, frame.run),
					after: block.runs.slice(runIndex + 1),
				};
			}
		}
	}
	return undefined;
}

/** Replaces the document's TOC field with freshly built entries; returns undefined when there is none. */
export function updateTableOfContents(
	model: DocumentModel,
	options: Omit<TocOptions, 'instruction'>,
): DocumentModel | undefined {
	const found = findTableOfContents(model.blocks);
	if (!found) return undefined;
	const linked = tocHyperlinks(found.instruction)
		? tocBookmarks(model, tocEntries(model, found.instruction))
		: undefined;
	const rebuilt = buildTableOfContents(model, {
		...options,
		instruction: found.instruction,
		...(linked ? { bookmarks: linked.bookmarks } : {}),
	});
	expectDefined(rebuilt[0], 'first rebuilt table of contents paragraph').runs.unshift(
		...found.before,
	);
	rebuilt.at(-1)!.runs.push(...found.after);
	const blocks = [...withTocBookmarks(model, linked?.added ?? new Map()).blocks];
	blocks.splice(found.start, found.end - found.start + 1, ...rebuilt);
	return { ...model, blocks };
}
