import { Plugin } from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';
import {
	formattingRevision,
	inlineNodeRun,
	mayCarryRevision,
	paragraphFormattingRevision,
	paragraphMarkRevision,
	rowRevisionOf,
} from 'ooxml-core/docx/ui';
import { isParagraphMarkMergedForReview, isRunHiddenForReview } from 'ooxml-core/docx';
import { decorationsWithin } from './decoration-ranges';
import { addRevisionClasses } from './revision-classes';
import { blockRangeEdit, incrementalBlockLimit, textblockEdit } from './textblock-edit';
import { createDecorationSet, removeDecorations } from './decoration-tree';
import {
	balloonElement,
	DEFAULT_REVIEW_MARKUP,
	cellBalloon,
	paragraphBalloons,
	tableBalloon,
	type ReviewMarkup,
} from './review-balloons';

/**
 * All Markup shows insertions/deletions as authored (default CSS from schema.ts's marks).
 * No Markup (final) hides deleted text and shows insertions unmarked, matching the resulting document.
 * Original hides inserted text and shows deletions unmarked. Style plugins project prior run and
 * paragraph formatting; structural revision display still needs implementation.
 * Simple Markup is approximated as No Markup with a change indicator; per-line change bars are not
 * implemented, so it is visually identical to No Markup today (see docs/parity-roadmap.md).
 */
export type { ReviewDisplayMode } from 'ooxml-core/docx';
import type { DocumentModel, ReviewDisplayMode } from 'ooxml-core/docx';

type Node = import('prosemirror-model').Node;

/** A review decoration as plain data, so a block's can be kept and placed again. */
interface ReviewMark {
	from: number;
	to: number;
	node: boolean;
	className: string;
	/** A formatting balloon's lines, placed as a widget at `from`. */
	balloon?: string[];
	/** A changed paragraph mark's pilcrow, placed as a widget at `from` (All Markup). */
	pilcrow?: string;
}

/** What the marks of a mode depend on besides the document. */
interface MarkContext {
	mode: ReviewDisplayMode;
	markup: ReviewMarkup;
	model: DocumentModel | undefined;
}

/** An inline node's insertion or deletion mark. */
const changeMark = (node: Node) =>
	node.marks.find((mark) => mark.type.name === 'insertion' || mark.type.name === 'deletion');

/**
 * The run of an inline node that can hold a tracked change. Plain text has none, and building its
 * run for every node of a document was the largest part of drawing the marks while it opens.
 */
const revisionRun = (node: Node) => (mayCarryRevision(node) ? inlineNodeRun(node) : undefined);

/** The review marks of one node at `pos`: format markup and runs the mode hides. */
function markNode(node: Node, pos: number, context: MarkContext, marks: ReviewMark[]): void {
	const { mode, markup } = context;
	const end = pos + node.nodeSize;
	const formatting = mode === 'all' && markup.formatting;
	const shown = (author: string | undefined) => !markup.hiddenAuthors.includes(author ?? '');
	const paragraphRevision = paragraphFormattingRevision(node);
	if (formatting && paragraphRevision && shown(paragraphRevision.author))
		marks.push({ from: pos, to: end, node: true, className: 'dve-revision-format-markup' });
	// A tracked row shows as its text does: a deleted row goes in No Markup, an inserted one in Original.
	const rowRevision = rowRevisionOf(node);
	if (rowRevision && isRunHiddenForReview({ text: '', revision: rowRevision }, mode))
		marks.push({ from: pos, to: end, node: true, className: 'dve-revision-hidden' });
	const markRevision = node.type.name === 'paragraph' ? paragraphMarkRevision(node) : undefined;
	// Word joins the paragraph to the next once its mark's change shows accepted (or rejected).
	if (markRevision && isParagraphMarkMergedForReview(markRevision, mode))
		marks.push({ from: pos, to: end, node: true, className: 'dve-mark-merged' });
	if (mode === 'all' && markRevision && shown(markRevision.author))
		marks.push({
			from: end - 1,
			to: end - 1,
			node: false,
			className: '',
			pilcrow: markRevision.kind,
		});
	if (mode === 'all' && node.type.name === 'paragraph') {
		const balloon = paragraphBalloons(node, context.model, markup);
		if (balloon.length)
			marks.push({ from: pos + 1, to: pos + 1, node: false, className: '', balloon });
	}
	// A table's balloon goes just before the table, so it reaches the page margin; a cell's sits in
	// the cell's first paragraph.
	const tableText =
		mode === 'all' && node.type.name === 'table' ? tableBalloon(node, markup) : undefined;
	if (tableText)
		marks.push({ from: pos, to: pos, node: false, className: '', balloon: [tableText] });
	const cellText =
		mode === 'all' && node.type.name === 'tableCell' ? cellBalloon(node, markup) : undefined;
	if (cellText && node.firstChild?.isTextblock)
		marks.push({ from: pos + 2, to: pos + 2, node: false, className: '', balloon: [cellText] });
	if (!node.isInline) return;
	const run = revisionRun(node);
	const formatRevision =
		formattingRevision(node) ??
		(run?.formatRevision?.kind === 'formatChange' ? run.formatRevision : undefined) ??
		(run?.revision?.kind === 'formatChange' ? run.revision : undefined);
	if (formatting && formatRevision && shown((formatRevision as { author?: string }).author))
		marks.push({ from: pos, to: end, node: false, className: 'dve-revision-format-markup' });
	// Show Markup > Specific People: a hidden reviewer's changes show as they would once accepted.
	const change = mode === 'all' ? changeMark(node) : undefined;
	if (change && !shown(String(change.attrs.author ?? '')))
		marks.push({
			from: pos,
			to: end,
			node: false,
			className: change.type.name === 'deletion' ? 'dve-revision-hidden' : 'dve-revision-unshown',
		});
	if (run && isRunHiddenForReview(run, mode))
		marks.push({ from: pos, to: end, node: false, className: 'dve-revision-hidden' });
}

/** The marks inside `parent`, whose content starts at `start`. */
function markContent(parent: Node, start: number, context: MarkContext): ReviewMark[] {
	const marks: ReviewMark[] = [];
	parent.descendants((node, offset) => markNode(node, start + offset, context, marks));
	return marks;
}

// Each top-level block's marks per mode, from the block's start: a paragraph split or join
// rebuilds the set but reads only the blocks it created.
const blockMarks = new Map<string, WeakMap<Node, ReviewMark[]>>();
const contextKey = ({ mode, markup }: MarkContext) =>
	`${mode}|${markup.formatting}|${markup.hiddenAuthors.join('\u0000')}`;

function marksOfBlock(block: Node, context: MarkContext): ReviewMark[] {
	const key = contextKey(context);
	let blocks = blockMarks.get(key);
	if (!blocks) blockMarks.set(key, (blocks = new WeakMap()));
	let marks = blocks.get(block);
	if (!marks) {
		marks = [];
		markNode(block, 0, context, marks);
		marks.push(...markContent(block, 1, context));
		blocks.set(block, marks);
	}
	return marks;
}

/** The coloured pilcrow Word shows for an inserted or deleted paragraph mark. */
function pilcrowElement(kind: string): HTMLElement {
	const mark = document.createElement('span');
	mark.className = 'dve-revision-pilcrow';
	addRevisionClasses(mark, kind);
	mark.contentEditable = 'false';
	mark.setAttribute('aria-hidden', 'true');
	mark.textContent = '¶';
	return mark;
}

function place(marks: readonly ReviewMark[], offset: number, decorations: Decoration[]): void {
	for (const { from, to, node, className, balloon, pilcrow } of marks)
		decorations.push(
			pilcrow
				? Decoration.widget(from + offset, () => pilcrowElement(pilcrow), {
						side: 1,
						ignoreSelection: true,
						key: `pilcrow:${pilcrow}`,
					})
				: balloon
					? Decoration.widget(from + offset, () => balloonElement(balloon), {
							side: -1,
							ignoreSelection: true,
							key: `balloon:${balloon.join('|')}`,
						})
					: (node ? Decoration.node : Decoration.inline)(from + offset, to + offset, {
							class: className,
						}),
		);
}

/** Hides insertion or deletion runs via decorations rather than mutating the document. */
export function reviewDisplayPlugin(
	getMode: () => ReviewDisplayMode,
	getMarkup: () => ReviewMarkup = () => DEFAULT_REVIEW_MARKUP,
	getModel: () => DocumentModel | undefined = () => undefined,
): Plugin {
	let cachedDoc: Node | undefined;
	let cachedMode: string | undefined;
	let cachedDecorations: DecorationSet | null | undefined;
	return new Plugin({
		props: {
			attributes: (): Record<string, string> => ({
				'data-review-display': getMode(),
				...(getMarkup().formatting ? {} : { 'data-review-formatting': 'hidden' }),
			}),
			decorations(state) {
				const context: MarkContext = { mode: getMode(), markup: getMarkup(), model: getModel() };
				const mode = contextKey(context);
				if (state.doc === cachedDoc && mode === cachedMode) return cachedDecorations;
				const decorations: Decoration[] = [];
				// An edit inside one paragraph redecorates only that paragraph's content; the paragraph's
				// own markup depends on its attributes, which such an edit keeps.
				const edit = cachedDoc && mode === cachedMode ? textblockEdit(cachedDoc, state.doc) : null;
				const range =
					!edit && cachedDoc && mode === cachedMode
						? blockRangeEdit(cachedDoc, state.doc, incrementalBlockLimit(state.doc))
						: null;
				if (edit) {
					const start = edit.pos + 1;
					place(markContent(edit.after, start, context), 0, decorations);
					const previous = cachedDecorations ?? DecorationSet.empty;
					const stale = decorationsWithin(previous, start, edit.pos + edit.before.nodeSize - 1);
					cachedDecorations = previous
						.remove(stale)
						.map(edit.map, state.doc)
						.add(state.doc, decorations);
				} else if (range) {
					// A split, join or paste reads only the blocks it replaced.
					let offset = range.from;
					for (let index = range.fromIndex; index < range.toIndexAfter; index++) {
						const block = state.doc.child(index);
						place(marksOfBlock(block, context), offset, decorations);
						offset += block.nodeSize;
					}
					const previous = cachedDecorations ?? DecorationSet.empty;
					const stale = decorationsWithin(previous, range.from, range.toBefore);
					const next = removeDecorations(previous, stale)
						.map(range.map, state.doc)
						.add(state.doc, decorations);
					cachedDecorations = next === DecorationSet.empty ? null : next;
				} else {
					state.doc.forEach((block, offset) =>
						place(marksOfBlock(block, context), offset, decorations),
					);
					cachedDecorations = decorations.length
						? createDecorationSet(state.doc, decorations)
						: null;
				}
				cachedDoc = state.doc;
				cachedMode = mode;
				return cachedDecorations;
			},
		},
	});
}
