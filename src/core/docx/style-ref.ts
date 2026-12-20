// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// STYLEREF (ECMA-376 Part 1, 17.16.5; Word's reading in MS-OE376 2.1.530): the text of the
// nearest paragraph in a paragraph style, or the nearest text in a character style.
import {
	applyFieldTextCase,
	fieldTokens,
	isFieldTextCase,
	type FieldTextCase,
} from './field-instruction';
import { documentParagraphs } from './cell-blocks';
import type { DocumentModel, Paragraph, TextRun } from './model';
import { computeListLabels } from './numbering-format';
import { resolveNumberingLevel } from './numbering-parse';
import { resolveRunFormatting } from './run-formatting';

/** The paragraphs a STYLEREF searches; see `cell-blocks.ts`. */
export { documentParagraphs };

/** A STYLEREF instruction this code evaluates. */
export interface StyleReference {
	/** The style argument: a style name, a style id, or `1` to `9` for the heading styles. */
	style: string;
	/** `\l`: in a header or footer, the last matching text on the page instead of the first. */
	last: boolean;
	/**
	 * `\n`: the paragraph number of the matching paragraph instead of its text; `0` when that
	 * paragraph is not numbered, as Word shows.
	 */
	number: boolean;
	/**
	 * `\t` with `\n`: the number without the text around it (`1.01` for `Section 1.01`). Word writes
	 * `\s` for the chapter number of a caption, which reads as `\n \t`.
	 */
	numberOnly: boolean;
	/** `\* Upper`, `Lower`, `FirstCap` or `Caps`. */
	textCase?: FieldTextCase;
	/**
	 * `\* CHARFORMAT`: the result takes the formatting of the first letter of the field name in
	 * the field code. Without it the result keeps the formatting of the previous result (Word's
	 * `\* MERGEFORMAT`).
	 */
	charFormat?: true;
}

/**
 * Reads a STYLEREF instruction. The style may come before or after the switches: Word's Edit
 * Field dialog writes `STYLEREF \s "Heading 1"`. Undefined for another field, a STYLEREF without
 * a style or with more than one argument, and one with a switch that is not evaluated here
 * (`\p`, `\r`, `\w`, number or date pictures, number formats): such fields keep the result they
 * were saved with.
 */
export function parseStyleReference(instr: string): StyleReference | undefined {
	const tokens = fieldTokens(instr);
	if (tokens[0]?.kind !== 'text' || tokens[0].value.toUpperCase() !== 'STYLEREF') return undefined;
	let style: string | undefined;
	const reference: StyleReference = {
		style: '',
		last: false,
		number: false,
		numberOnly: false,
	};
	for (let index = 1; index < tokens.length; index++) {
		const token = tokens[index]!;
		if (token.kind === 'text') {
			if (style !== undefined) return undefined;
			style = token.value;
		} else if (token.value === 'l') reference.last = true;
		else if (token.value === 'n') reference.number = true;
		else if (token.value === 't') reference.numberOnly = true;
		else if (token.value === 's') {
			reference.number = true;
			reference.numberOnly = true;
		} else if (token.value === '*') {
			const format = tokens[++index];
			if (format?.kind !== 'text') return undefined;
			const name = format.value.toLowerCase();
			if (isFieldTextCase(name)) reference.textCase = name;
			else if (name === 'charformat') reference.charFormat = true;
			else if (name !== 'mergeformat') return undefined;
		} else return undefined;
	}
	if (!style) return undefined;
	reference.style = style;
	return reference;
}

/** The style a STYLEREF argument names, and whether it styles paragraphs or runs. */
export interface StyleTarget {
	kind: 'paragraph' | 'character';
	id: string;
	/** The document's default paragraph style: paragraphs without a style are in it. */
	isDefault?: boolean;
}

/**
 * Resolves a style argument as Word does: by style name in any case (`1` to `9` stand for the
 * built-in `heading 1` to `heading 9`), then, for files written by other tools, by style id.
 */
export function styleTarget(model: DocumentModel, style: string): StyleTarget | undefined {
	const name = /^[1-9]$/.test(style) ? `heading ${style}` : style;
	const key = name.toLowerCase();
	const paragraphs = Object.values(model.paragraphStyles?.styles ?? {});
	const characters = Object.values(model.characterStyles?.styles ?? {}).filter(
		(definition) => definition.type === 'character',
	);
	const paragraph = (
		definition: (typeof paragraphs)[number] | undefined,
	): StyleTarget | undefined =>
		definition && {
			kind: 'paragraph',
			id: definition.id,
			...(definition.isDefault ? { isDefault: true } : {}),
		};
	const character = (
		definition: (typeof characters)[number] | undefined,
	): StyleTarget | undefined => definition && { kind: 'character', id: definition.id };
	const named = <T extends { name?: string }>(list: T[]) =>
		list.find((definition) => definition.name?.toLowerCase() === key);
	const withId = <T extends { id: string }>(list: T[]) =>
		list.find((definition) => definition.id === name) ??
		list.find((definition) => definition.id.toLowerCase() === key);
	return (
		paragraph(named(paragraphs)) ??
		character(named(characters)) ??
		paragraph(withId(paragraphs)) ??
		character(withId(characters))
	);
}

/**
 * The text a run shows, as STYLEREF and form labels read it: none for hidden text, or for text a
 * revision deletes or moves away.
 */
export const shownText = (run: TextRun): string =>
	run.vanish || run.revision?.kind === 'delete' || run.revision?.kind === 'moveFrom'
		? ''
		: run.text;

/** Runs of a paragraph, `from` to `to` (both included). */
export interface RunSpan {
	from: number;
	to: number;
}

/** Text a STYLEREF can take, and the runs of its paragraph it comes from. */
export interface StyleRefPortion extends RunSpan {
	/** Undefined for a match this code cannot evaluate: the field keeps its saved result. */
	text: string | undefined;
}

/** Whether a run of a paragraph is hidden text (`w:vanish`), set on it or through its styles. */
type HiddenText = (run: TextRun, paragraph: Paragraph) => boolean;

/**
 * Each stretch of runs in the character style; runs without text, and text a revision removes,
 * do not break one, the runs of `skip` (a field's own) do and are not read. Hidden text is text
 * there: in the style it is found and shows nothing, and out of it it ends a stretch, as in Word.
 */
function characterPortions(
	paragraph: Paragraph,
	id: string,
	hidden: HiddenText,
	skip?: RunSpan,
): StyleRefPortion[] {
	const portions: StyleRefPortion[] = [];
	let open: StyleRefPortion | undefined;
	paragraph.runs.forEach((run, index) => {
		if (skip && index >= skip.from && index <= skip.to) {
			open = undefined;
			return;
		}
		if (!run.text || run.revision?.kind === 'delete' || run.revision?.kind === 'moveFrom') return;
		if (run.style !== id) {
			open = undefined;
			return;
		}
		const text = hidden(run, paragraph) ? '' : run.text;
		if (open) {
			open.text += text;
			open.to = index;
		} else portions.push((open = { text, from: index, to: index }));
	});
	return portions;
}

/** Word's result of a text form field that holds no text: en spaces (U+2002) only. */
const isBlankFormTextResult = (text: string) => text.length > 0 && /^\u2002+$/.test(text);
const FORMTEXT_INSTR = /^\s*FORMTEXT(?:\s|$)/i;

/**
 * The runs of `paragraph` holding the result of a blank text form field (a FORMTEXT result of en
 * spaces only, as Word writes one nobody filled in). A STYLEREF leaves them out, as Word does: a
 * header's "Label: <STYLEREF> end" over a blank field prints "Label: end". A field holding text, and
 * en spaces outside a form field, are kept.
 */
function blankFormTextRuns(paragraph: Paragraph): Set<number> | undefined {
	let blank: Set<number> | undefined;
	let group: number[] = [];
	let text = '';
	let instance: string | undefined;
	const close = () => {
		if (group.length && isBlankFormTextResult(text)) {
			blank ??= new Set();
			for (const index of group) blank.add(index);
		}
		group = [];
		text = '';
	};
	paragraph.runs.forEach((run, index) => {
		if (run.field && !run.fieldChar && FORMTEXT_INSTR.test(run.field.instr)) {
			// Two simple fields side by side have no marker run between them, only different instance ids.
			if (group.length && run.fieldInstanceId !== instance) close();
			instance = run.fieldInstanceId;
			group.push(index);
			text += shownText(run);
		} else close();
	});
	close();
	return blank;
}

const inParagraphStyle = (paragraph: Paragraph, target: StyleTarget) =>
	paragraph.style === target.id || (paragraph.style === undefined && target.isDefault === true);

/**
 * Whether a tracked change deletes a paragraph whole, its mark and all its text: it is not in the
 * document then, and no match, as deleted text is not.
 */
const deletedWhole = (paragraph: Paragraph) =>
	(paragraph.markRevision?.kind === 'delete' || paragraph.markRevision?.kind === 'moveFrom') &&
	paragraph.runs.every(
		(run) => !run.text || run.revision?.kind === 'delete' || run.revision?.kind === 'moveFrom',
	);

/** Evaluates STYLEREF fields of one document against its paragraphs. */
export interface StyleRefSource {
	readonly paragraphs: readonly Paragraph[];
	/** Where a paragraph sits in `paragraphs`. */
	readonly index: ReadonlyMap<string, number>;
	/** The style an argument names, or undefined when the document has no such style. */
	target(style: string): StyleTarget | undefined;
	/**
	 * Every result the field could take from `paragraphs[index]`, first to last, with the runs it
	 * comes from; empty when that paragraph has no text in the style. A paragraph-style match has
	 * one result; a character style has one per stretch of runs in it, leaving out the runs of
	 * `skip`.
	 */
	portions(
		index: number,
		reference: StyleReference,
		target: StyleTarget,
		skip?: RunSpan,
	): StyleRefPortion[];
	/** The texts of `portions` (undefined where the field keeps its saved result). */
	results(index: number, reference: StyleReference, target: StyleTarget): (string | undefined)[];
}

/** Reads one document for STYLEREF fields. The model must not change while this is used. */
export function styleRefSource(model: DocumentModel): StyleRefSource {
	const paragraphs = documentParagraphs(model.blocks);
	const hidden: HiddenText = (run, paragraph) =>
		resolveRunFormatting(run, {
			runCatalog: model.characterStyles,
			paragraphCatalog: model.paragraphStyles,
			paragraphStyleId: paragraph.style,
		}).vanish === true;
	const index = new Map(paragraphs.map((paragraph, at) => [paragraph.id, at]));
	const targets = new Map<string, StyleTarget | undefined>();
	let labels: ReturnType<typeof computeListLabels> | undefined;
	/**
	 * The paragraph's number, `0` without one: an unnumbered paragraph in the style is still the
	 * match, and Word shows 0 for its number (a heading whose numbering was taken off gives a
	 * caption the chapter number 0). Null when it cannot be evaluated here: a bullet, whose result
	 * Word does not document, or `\t` with words between the levels.
	 */
	const number = (paragraph: Paragraph, numberOnly: boolean): string | null => {
		labels ??= computeListLabels(model);
		const label = labels.get(paragraph.id);
		if (!label || !model.numberingCatalog) return '0';
		const level = resolveNumberingLevel(model.numberingCatalog, label.numId, label.level);
		if (!level || level.numFmt === 'bullet') return null;
		let text = label.text;
		if (numberOnly) {
			const first = level.lvlText.indexOf('%');
			const end = level.lvlText.search(/%[1-9](?!.*%[1-9])/);
			const prefix = first < 0 ? '' : level.lvlText.slice(0, first);
			const suffix = end < 0 ? '' : level.lvlText.slice(end + 2);
			// Words between the levels (`Part %1, Section %2`): what Word drops of them is unknown.
			const inner = first < 0 || end < 0 ? '' : level.lvlText.slice(first, end + 2);
			if (/\p{L}/u.test(inner.replace(/%[1-9]/g, ''))) return null;
			if (prefix && text.startsWith(prefix)) text = text.slice(prefix.length);
			if (suffix && text.endsWith(suffix)) text = text.slice(0, -suffix.length);
		}
		// Word keeps an ideographic space that ends the number (`附录\u00a0%1\u3000`, 3095).
		return text.replace(/^[^\S\u3000]+|[^\S\u3000]+$/gu, '').replace(/\.+$/, '');
	};
	const portions = (
		at: number,
		reference: StyleReference,
		target: StyleTarget,
		skip?: RunSpan,
	): StyleRefPortion[] => {
		const paragraph = paragraphs[at];
		if (!paragraph) return [];
		let found: StyleRefPortion[];
		if (target.kind === 'character') found = characterPortions(paragraph, target.id, hidden, skip);
		else {
			// An empty paragraph in the style is a match too, which shows nothing, as in Word.
			const blank = inParagraphStyle(paragraph, target) ? blankFormTextRuns(paragraph) : undefined;
			found =
				inParagraphStyle(paragraph, target) && !deletedWhole(paragraph)
					? [
							{
								text: paragraph.runs
									.map((run, index) =>
										hidden(run, paragraph) || blank?.has(index) ? '' : shownText(run),
									)
									.join(''),
								from: 0,
								to: paragraph.runs.length - 1,
							},
						]
					: [];
		}
		if (reference.number && found.length) {
			const label = number(paragraph, reference.numberOnly);
			found = found.map((portion) => ({ ...portion, text: label ?? undefined }));
		}
		return reference.textCase
			? found.map((portion) => ({
					...portion,
					text:
						portion.text === undefined
							? undefined
							: applyFieldTextCase(portion.text, reference.textCase!),
				}))
			: found;
	};
	return {
		paragraphs,
		index,
		target(style) {
			if (!targets.has(style)) targets.set(style, styleTarget(model, style));
			return targets.get(style);
		},
		portions,
		results: (at, reference, target) =>
			portions(at, reference, target).map((portion) => portion.text),
	};
}
