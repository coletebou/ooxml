// Word's formatting balloons ("Formatted: Font: Bold") for the editor's All Markup view.
import type { Node } from 'prosemirror-model';
import {
	CELL_REVISION_TEXT,
	isCellRevisionKind,
	describeParagraphFormatChange,
	describeRunFormatChange,
	formatChangeText,
	NUMBERING_CHANGE_TEXT,
	type DocumentModel,
	type TextRun,
} from 'ooxml-core/docx';
import {
	cellMarkOf,
	inlineNodeRun,
	mayCarryRevision,
	paragraphFormattingRevision,
	paragraphFromAttrs,
	tablePropertyRevisionOf,
} from 'ooxml-core/docx/ui';

/** Word's Show Markup choices: formatting changes, and the reviewers whose changes are shown. */
export interface ReviewMarkup {
	formatting: boolean;
	hiddenAuthors: readonly string[];
}
export const DEFAULT_REVIEW_MARKUP: ReviewMarkup = { formatting: true, hiddenAuthors: [] };

/** The "Formatted: ..." lines of a paragraph: its own change, then its runs' changes. */
export function paragraphBalloons(
	paragraph: Node,
	model: DocumentModel | undefined,
	markup: ReviewMarkup,
): string[] {
	if (!markup.formatting) return [];
	const shown = (author: string | undefined) => !markup.hiddenAuthors.includes(author ?? '');
	const lines: string[] = [];
	const own = paragraphFormattingRevision(paragraph);
	if (own && shown(own.author)) {
		const items = describeParagraphFormatChange(
			paragraphFromAttrs(paragraph.attrs, String(paragraph.attrs.id ?? ''), []),
			model ?? {},
		);
		if (items?.length) lines.push(formatChangeText(items));
	}
	const numbering = paragraph.attrs.numberingRevision as { author?: string } | null;
	if (numbering && shown(numbering.author)) lines.push(NUMBERING_CHANGE_TEXT);
	paragraph.forEach((child) => {
		// Plain text has no formatting revision, so its run is not built.
		const run: TextRun | undefined =
			child.isInline && mayCarryRevision(child) ? inlineNodeRun(child) : undefined;
		const revision =
			run?.formatRevision ?? (run?.revision?.kind === 'formatChange' ? run.revision : undefined);
		if (!run || !revision || !shown(revision.author)) return;
		const items = describeRunFormatChange(run, model ?? {});
		const text = items?.length ? formatChangeText(items) : undefined;
		if (text && lines.at(-1) !== text) lines.push(text);
	});
	return lines;
}

/** The balloon of a table's "Formatted Table" change, shown in its first paragraph. */
export function tableBalloon(table: Node, markup: ReviewMarkup): string | undefined {
	const revision = tablePropertyRevisionOf(table);
	return revision && markup.formatting && !markup.hiddenAuthors.includes(revision.author)
		? 'Formatted Table'
		: undefined;
}

/** The balloon of a cell's tracked insertion, deletion or merge ("Inserted Cells"). */
export function cellBalloon(cell: Node, markup: ReviewMarkup): string | undefined {
	const revision = cellMarkOf(cell);
	return revision &&
		isCellRevisionKind(revision.kind) &&
		!markup.hiddenAuthors.includes(revision.author)
		? CELL_REVISION_TEXT[revision.kind]
		: undefined;
}

/** The balloon element a widget decoration places at the start of a paragraph. */
export function balloonElement(lines: readonly string[]): HTMLElement {
	const balloon = document.createElement('span');
	balloon.className = 'dve-format-balloon';
	balloon.contentEditable = 'false';
	balloon.setAttribute('aria-hidden', 'true');
	balloon.textContent = lines.join('\n');
	balloon.title = lines.join('\n');
	return balloon;
}
