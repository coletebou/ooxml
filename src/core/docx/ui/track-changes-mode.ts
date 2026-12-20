import { expectDefined } from './defined';
import { Plugin, PluginKey, type Transaction } from 'prosemirror-state';
import { DocAttrStep, Mapping, ReplaceStep, Transform, type Step } from 'prosemirror-transform';
import { Fragment, Slice, type Mark, type Node as ProseMirrorNode } from 'prosemirror-model';
import { createClientId } from '../../collab/identity';
import { createCollaborationIdGenerator } from './collaboration-identity';
import { isHistoryTransaction } from 'prosemirror-history';
import { trackRunFormatting } from './track-run-formatting';
import { trackParagraphFormatting } from './track-paragraph-formatting';
import { trackSectionFormatting } from './track-section-formatting';
import { trackTableFormatting } from './table-property-revision';
import { trackTableStructure } from './track-table-rows';
import {
	canonicalHardBreak,
	canonicalizeHardBreaks,
	isRevisedInline,
} from './hard-break-revisions';
import { inlineTextRevision } from './review-inline-revisions';
import { trackSimpleFieldDeletion } from './track-simple-field-deletion';
import { trackParagraphBoundary } from './track-paragraph-boundaries';
import {
	paragraphMarksWithin,
	trackDeletedParagraphMarks,
	trackInsertedParagraphMarks,
} from './track-paragraph-marks';
import { FIELD_RESULT_REPAIR_META } from './field-guard';

/** Text removed by the latest tracked cut, so pasting it back records a move. */
interface TrackState {
	lastCut?: { text: string; deletionIds: string[] };
}
interface TrackMeta {
	tracked: true;
	/**
	 * Not the user's own formatting, so formatting protection does not judge it: an accepted edit
	 * redone as a revision, a revision resolved, or a document model the host applies.
	 */
	replay?: true;
	cut?: TrackState['lastCut'];
	pasted?: boolean;
}
export const trackChangesPluginKey = new PluginKey<TrackState>('dve-track-changes');
/** Transactions carrying this meta (remote collaboration steps) are never re-tracked. */
export const REMOTE_TRANSACTION_META = 'dve-remote';
/**
 * Transactions carrying this meta only recompute derived state (note reference numbers); their
 * plugin computes it again after a tracked replay, so they are never tracked.
 */
export const DERIVED_TRANSACTION_META = 'dve-derived';

const isNotePartsStep = (step: Step) => step instanceof DocAttrStep && step.attr === 'noteParts';

function withMark(fragment: Fragment, mark: Mark): Fragment {
	const children: ProseMirrorNode[] = [];
	fragment.forEach((node) => {
		if (isRevisedInline(node))
			children.push(canonicalHardBreak(node.mark(mark.addToSet(node.marks))));
		else children.push(node.copy(withMark(node.content, mark)));
	});
	return Fragment.fromArray(children);
}

interface Segment {
	from: number;
	to: number;
	ownInsertion: boolean;
	/** Content already deleted with tracking, which a deletion over it leaves as it is. */
	deleted?: boolean;
}
function segmentsOf(doc: ProseMirrorNode, from: number, to: number, author: string): Segment[] {
	const segments: Segment[] = [];
	doc.nodesBetween(from, to, (node, pos) => {
		if (!isRevisedInline(node)) return true;
		const start = Math.max(pos, from);
		const end = Math.min(pos + node.nodeSize, to);
		if (end <= start) return true;
		const revision = inlineTextRevision(node);
		const ownInsertion = Boolean(
			revision && ['insert', 'moveTo'].includes(revision.kind) && revision.author === author,
		);
		// Text a reviewer already deleted keeps that deletion (its author and date), as in Word.
		const deleted = Boolean(revision && ['delete', 'moveFrom'].includes(revision.kind));
		const last = segments.at(-1);
		if (
			last &&
			last.ownInsertion === ownInsertion &&
			Boolean(last.deleted) === deleted &&
			last.to === start
		)
			last.to = end;
		else segments.push({ from: start, to: end, ownInsertion, ...(deleted && { deleted }) });
		return true;
	});
	return segments;
}

/**
 * Replays one `ReplaceStep` so that removed content the current author didn't just insert stays in
 * the document with a `deletion` mark instead of being removed, and newly inserted content gets an
 * `insertion` mark. Deleting one's own still-pending insertion removes it outright (Word's behavior).
 */
interface TrackedChange {
	deletionIds: string[];
	/** The edit removed content already deleted with tracking, which stays as it was. */
	keptDeleted?: boolean;
	deletedText: string;
	insertionId?: string;
	insertedText: string;
}

function applyTrackedReplace(
	transform: Transform,
	{ from, to, slice }: Pick<ReplaceStep, 'from' | 'to' | 'slice'>,
	author: string,
	date: string,
	nextId: (kind: string) => string,
): TrackedChange {
	const nextRevisionId = () => nextId('revision');
	const fieldDeletion = trackSimpleFieldDeletion(
		transform,
		from,
		to,
		slice,
		author,
		date,
		nextRevisionId,
	);
	if (fieldDeletion) return fieldDeletion;
	const schema = transform.doc.type.schema;
	const change: TrackedChange = { deletionIds: [], deletedText: '', insertedText: '' };
	const segments = segmentsOf(transform.doc, from, to, author);
	const start = transform.steps.length;
	const paragraphMarks = paragraphMarksWithin(transform.doc, from, to);
	for (const segment of segments)
		if (!segment.ownInsertion && !segment.deleted)
			change.deletedText += transform.doc.textBetween(segment.from, segment.to, '\n');
	for (const segment of [...segments].reverse()) {
		if (segment.deleted) {
			change.keptDeleted = true;
			continue;
		}
		if (segment.ownInsertion) transform.delete(segment.from, segment.to);
		else {
			const id = nextRevisionId();
			change.deletionIds.push(id);
			transform.addMark(
				segment.from,
				segment.to,
				expectDefined(schema.marks.deletion, 'deletion mark').create({ author, date, id }),
			);
			canonicalizeHardBreaks(transform, segment.from, segment.to);
		}
	}
	const who = { author, date, nextId };
	const removed = transform.mapping.slice(start);
	trackDeletedParagraphMarks(
		transform,
		paragraphMarks.map((pos) => removed.map(pos, 1)),
		who,
	);
	// The insertion follows the content kept as deleted.
	const insertAt = transform.mapping.slice(start).map(to, -1);
	if (slice.size) {
		const id = nextRevisionId();
		change.insertionId = id;
		change.insertedText = slice.content.textBetween(0, slice.content.size, '\n');
		const mark = expectDefined(schema.marks.insertion, 'insertion mark').create({
			author,
			date,
			id,
		});
		const original = transform.doc.resolve(insertAt).parent;
		const before = transform.steps.length;
		transform.replace(
			insertAt,
			insertAt,
			new Slice(withMark(slice.content, mark), slice.openStart, slice.openEnd),
		);
		const added = transform.mapping.slice(before);
		trackInsertedParagraphMarks(
			transform,
			added.map(insertAt, -1),
			added.map(insertAt, 1),
			original,
			who,
		);
	}
	return change;
}

/** Names link both move sides; shared client identity avoids per-second counter collisions. */
const nextMoveName = () => `move${createClientId().replaceAll('-', '')}`;

/** Marks every insertion/deletion carrying one of `ids` as a side of the move `name`. */
function markMove(tr: Transaction, ids: ReadonlySet<string>, name: string): void {
	const move = JSON.stringify({ name });
	tr.doc.descendants((node, pos) => {
		if (!isRevisedInline(node)) return true;
		if (!node.isText && node.type.spec.attrs?.format) {
			const revision = inlineTextRevision(node);
			if (revision && ids.has(revision.id)) {
				const format = JSON.parse(node.attrs.format);
				format.revision = {
					...revision,
					kind: ['insert', 'moveTo'].includes(revision.kind) ? 'moveTo' : 'moveFrom',
					move: { name },
				};
				tr.setNodeAttribute(pos, 'format', JSON.stringify(format));
			}
			return true;
		}
		for (const mark of node.marks) {
			if (
				(mark.type.name !== 'insertion' && mark.type.name !== 'deletion') ||
				!ids.has(String(mark.attrs.id))
			)
				continue;
			tr.removeMark(pos, pos + node.nodeSize, mark.type);
			tr.addMark(pos, pos + node.nodeSize, mark.type.create({ ...mark.attrs, move }));
		}
		return true;
	});
}

/**
 * A step that edits content an earlier step of the same batch inserted (inserting a caption adds the
 * paragraph, renumbers the captions after it, then renumbers its own SEQ field) has no place in the
 * document before the batch: its range maps to the edge of the earlier insertion, so the edit landed
 * after that insertion (a stray paragraph) and never replaced anything. Fold it into the closed slice
 * the earlier step inserted, so the tracker sees the one insertion the batch amounts to. Steps between
 * the two that lie wholly after the insertion only move by the size it changed by. The folded steps
 * must rebuild the same document as the batch, or the batch is tracked as it was.
 */
function foldEditsInsideInsertions(steps: ReplaceStep[], startDoc: ProseMirrorNode): ReplaceStep[] {
	if (steps.length < 2) return steps;
	const folded: ReplaceStep[] = [];
	let doc = startDoc;
	for (const step of steps) {
		const next = step.apply(doc).doc;
		if (!next) return steps;
		const at = insertionHolding(folded, step);
		if (at >= 0) {
			const into = expectDefined(folded[at], 'folded step');
			const delta = step.slice.size - (step.to - step.from);
			folded[at] = new ReplaceStep(
				into.from,
				into.to,
				next.slice(into.from, into.from + into.slice.size + delta),
			);
			for (let k = at + 1; k < folded.length; k++) {
				const later = expectDefined(folded[k], 'folded step');
				folded[k] = new ReplaceStep(
					later.from + delta,
					later.to + delta,
					later.slice,
					// `structure` is not in prosemirror-transform's typings; the step's JSON carries it.
					later.toJSON().structure === true,
				);
			}
		} else folded.push(step);
		doc = next;
	}
	if (folded.length === steps.length) return steps;
	let rebuilt = startDoc;
	for (const step of folded) {
		const result = step.apply(rebuilt);
		if (!result.doc) return steps;
		rebuilt = result.doc;
	}
	return rebuilt.eq(doc) ? folded : steps;
}

/**
 * The latest earlier step whose closed insertion holds `step`'s whole range, with every step after it
 * wholly past that insertion (so the insertion still sits where it was inserted); -1 when there is none.
 */
function insertionHolding(folded: readonly ReplaceStep[], step: ReplaceStep): number {
	let after = Infinity;
	for (let j = folded.length - 1; j >= 0; j--) {
		const into = expectDefined(folded[j], 'folded step');
		const end = into.from + into.slice.size;
		if (
			into.slice.size > 0 &&
			into.slice.openStart === 0 &&
			into.slice.openEnd === 0 &&
			after >= end &&
			step.from >= into.from &&
			step.to <= end
		)
			return j;
		after = Math.min(after, into.from);
	}
	return -1;
}

/**
 * When enabled, rewrites local editing transactions so insertions/deletions become tracked-change
 * marks (see applyTrackedReplace) instead of directly changing the visible text. Handles the common
 * cases of pure text replacement (typing, IME, backspace/delete, cut, paste) and supported
 * run-formatting mark changes and paragraph formatting. Structural table edits and remote
 * collaboration steps pass through untouched.
 */
export function trackChangesPlugin(
	getAuthor: () => string,
	isEnabled: () => boolean,
	idGenerator = createCollaborationIdGenerator(createClientId()),
	/** True while the host forces formatting tracking, whatever the document's own setting says. */
	forcesFormatting: () => boolean = () => false,
): Plugin {
	// Browsers may perform a cut, paste or drop natively (ProseMirror then only sees the DOM change,
	// without its `uiEvent` tag), so the input type of the latest `beforeinput` is kept as well.
	let lastInput: { event: string; at: number } | undefined;
	const INPUT_EVENTS: Record<string, string> = {
		deleteByCut: 'cut',
		insertFromPaste: 'paste',
		insertFromDrop: 'drop',
		deleteByDrag: 'drop',
	};
	return new Plugin<TrackState>({
		props: {
			handleDOMEvents: {
				beforeinput(_view, event) {
					const kind = INPUT_EVENTS[(event as InputEvent).inputType];
					lastInput = kind ? { event: kind, at: Date.now() } : undefined;
					return false;
				},
			},
		},
		key: trackChangesPluginKey,
		state: {
			init: () => ({}),
			apply(tr, state) {
				const meta = tr.getMeta(trackChangesPluginKey) as TrackMeta | undefined;
				if (meta?.cut) return { lastCut: meta.cut };
				if (meta?.pasted) return {};
				return state;
			},
		},
		appendTransaction(transactions, oldState, newState) {
			if (!isEnabled()) return null;
			if (
				transactions.some(
					(tr) =>
						isHistoryTransaction(tr) ||
						tr.getMeta(trackChangesPluginKey) ||
						tr.getMeta(REMOTE_TRANSACTION_META),
				)
			)
				return null;
			const relevant = transactions.filter(
				(tr) =>
					tr.docChanged &&
					!tr.getMeta(FIELD_RESULT_REPAIR_META) &&
					!tr.getMeta(DERIVED_TRANSACTION_META),
			);
			if (!relevant.length) return null;
			// The note parts an inserted note reference brings are kept as they are, after the
			// tracked replay of the edit.
			const noteParts = relevant.flatMap((tr) => tr.steps.filter(isNotePartsStep));
			const steps = relevant.flatMap((tr) => tr.steps.filter((step) => !isNotePartsStep(step)));
			if (!steps.length) return null;
			const author = getAuthor() || 'Author';
			const date = new Date(Date.now()).toISOString();
			// A table edit (inserted or deleted rows, an inserted column) is tracked as Word does.
			const table = trackTableStructure(steps, oldState, newState, author, date, () =>
				idGenerator('revision'),
			);
			if (table === 'untracked') return null;
			if (table) return table.setMeta(trackChangesPluginKey, { tracked: true, replay: true });
			const boundary = trackParagraphBoundary(steps, oldState, newState, author, date, idGenerator);
			if (boundary) return boundary.setMeta(trackChangesPluginKey, { tracked: true, replay: true });
			if (!steps.length || !steps.every((step) => step instanceof ReplaceStep)) {
				if (newState.doc.attrs.trackFormatting === false && !forcesFormatting()) return null;
				const formatting =
					trackRunFormatting(steps, oldState, newState, author, date, () =>
						idGenerator('revision'),
					) ??
					trackParagraphFormatting(steps, oldState, newState, author, date, () =>
						idGenerator('revision'),
					) ??
					trackSectionFormatting(steps, oldState, newState, author, date, () =>
						idGenerator('revision'),
					) ??
					trackTableFormatting(steps, oldState, newState, author, date, () =>
						idGenerator('revision'),
					);
				return formatting?.setMeta(trackChangesPluginKey, { tracked: true, replay: true }) ?? null;
			}
			const transform = new Transform(oldState.doc);
			// Each step's positions refer to the document after the earlier untracked steps; map them
			// back to the original document, then forward through the tracked edits (which keep
			// deleted text in place).
			const untracked = new Mapping();
			// An edit inside an insertion of the same batch joins that insertion.
			const replaces = steps.filter((step): step is ReplaceStep => step instanceof ReplaceStep);
			const changes = foldEditsInsideInsertions(replaces, oldState.doc).map((replace) => {
				const back = untracked.invert();
				const from = transform.mapping.map(back.map(replace.from, 1), 1);
				const to = Math.max(from, transform.mapping.map(back.map(replace.to, -1), -1));
				untracked.appendMap(replace.getMap());
				return applyTrackedReplace(
					transform,
					{ from, to, slice: replace.slice },
					author,
					date,
					idGenerator,
				);
			});
			// An edit that only removed content already deleted is undone and leaves nothing.
			if (!transform.docChanged && !changes.some((change) => change.keptDeleted)) return null;
			// newState already contains the untracked edit: undo it first so the tracked steps,
			// computed against oldState.doc, apply to the document they were derived from. Undo
			// derived field repairs too; fieldGuardPlugin projects them again after tracked replay.
			const result = newState.tr;
			const applied = transactions
				.filter((tr) => tr.docChanged)
				.flatMap((tr) =>
					tr.steps.map((step, index) => ({
						step,
						doc: expectDefined(tr.docs[index], 'document before step'),
					})),
				);
			for (const { step, doc } of [...applied].reverse()) result.step(step.invert(doc));
			for (const step of transform.steps) result.step(step);
			for (const step of noteParts) result.step(step);
			const meta: TrackMeta = { tracked: true, replay: true };
			const events = new Set(relevant.map((tr) => tr.getMeta('uiEvent')));
			if (lastInput && Date.now() - lastInput.at < 1000) events.add(lastInput.event);
			lastInput = undefined;
			const deletedText = changes.map((change) => change.deletedText).join('');
			const insertedText = changes.map((change) => change.insertedText).join('');
			const deletionIds = changes.flatMap((change) => change.deletionIds);
			const insertionIds = changes.flatMap((change) =>
				change.insertionId ? [change.insertionId] : [],
			);
			const lastCut = trackChangesPluginKey.getState(oldState)?.lastCut;
			const trackMoves = newState.doc.attrs.trackMoves !== false;
			if (trackMoves && events.has('drop') && deletedText && deletedText === insertedText)
				// Dragging selected text records a move, as Word does.
				markMove(result, new Set([...deletionIds, ...insertionIds]), nextMoveName());
			else if (trackMoves && events.has('paste') && lastCut && insertedText === lastCut.text) {
				// Pasting the text of the latest cut completes a move.
				markMove(result, new Set([...lastCut.deletionIds, ...insertionIds]), nextMoveName());
				meta.pasted = true;
			} else if (events.has('cut') && deletedText) meta.cut = { text: deletedText, deletionIds };
			result.setMeta(trackChangesPluginKey, meta);
			return result;
		},
	});
}
