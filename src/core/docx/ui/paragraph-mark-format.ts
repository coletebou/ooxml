// Word formats a paragraph's mark when the selection being formatted covers the paragraph's whole text or
// runs past its end, so the list number (drawn with the mark's formatting) and text typed later at the end
// follow, and the saved file records it. The editor's formatting commands change text only; this plugin
// carries what they changed onto the marks inside the selection.
import { isHistoryTransaction } from 'prosemirror-history';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState, type Transaction } from 'prosemirror-state';
import { AddMarkStep, AttrStep, RemoveMarkStep, type Step } from 'prosemirror-transform';
import type { TextRun } from '../model';
import { DIRECT_RUN_PROPERTY_KEYS } from '../run-formatting';
import {
	withParagraphMarkFormatting,
	type ParagraphMarkFormattingPatch,
} from '../write-paragraph-mark-run';
import { RUN_FORMAT_MARKS } from './inline-formatting';
import { inlineNodeRun } from './run-adapter';
import { REMOTE_TRANSACTION_META, trackChangesPluginKey } from './track-changes-mode';
import { isWordYjsRemoteTransaction } from './yjs-collaboration';

export const paragraphMarkFormatPluginKey = new PluginKey('dve-paragraph-mark-format');

const isFormattingStep = (step: Step): step is AddMarkStep | RemoveMarkStep =>
	(step instanceof AddMarkStep || step instanceof RemoveMarkStep) &&
	RUN_FORMAT_MARKS.has(step.mark.type.name);

/** Each direct run property's values over the text in [from, to). */
function propertyValues(
	doc: ProseMirrorNode,
	from: number,
	to: number,
): Map<keyof TextRun, string[]> {
	const values = new Map<keyof TextRun, string[]>();
	doc.nodesBetween(from, to, (node) => {
		if (!node.isText) return;
		const run = inlineNodeRun(node);
		if (!run) return;
		for (const key of DIRECT_RUN_PROPERTY_KEYS) {
			let list = values.get(key);
			if (!list) values.set(key, (list = []));
			list.push(JSON.stringify(run[key]) ?? 'undefined');
		}
	});
	return values;
}

/**
 * The direct run properties a formatting edit changed in [from, to), with the one value they now have throughout
 * that range; a property left with different values in different runs is not included. Old and new runs are
 * compared as sets, since the edit may merge runs that now match (a bold first word in a paragraph bolded whole).
 */
function formattingPatch(
	oldDoc: ProseMirrorNode,
	newDoc: ProseMirrorNode,
	from: number,
	to: number,
): ParagraphMarkFormattingPatch {
	const before = propertyValues(oldDoc, from, to);
	const after = propertyValues(newDoc, from, to);
	const patch: Record<string, unknown> = {};
	for (const [key, values] of after) {
		const value = values[0];
		if (value === undefined || values.some((other) => other !== value)) continue;
		if ((before.get(key) ?? []).every((old) => old === value)) continue;
		patch[key] = value === 'undefined' ? undefined : JSON.parse(value);
	}
	return patch as ParagraphMarkFormattingPatch;
}

/** Whether a formatting edit over [from, to) reaches the mark of the paragraph whose text spans [start, end]. */
const reachesMark = (from: number, to: number, start: number, end: number): boolean =>
	(from <= end && to > end) || (from <= start && to >= end && end > start);

function formatMarks(
	transactions: readonly Transaction[],
	oldState: EditorState,
	newState: EditorState,
): Transaction | null {
	if (!transactions.some((tr) => tr.docChanged)) return null;
	if (
		transactions.some(
			(tr) =>
				isHistoryTransaction(tr) ||
				isWordYjsRemoteTransaction(tr) ||
				tr.getMeta(REMOTE_TRANSACTION_META) ||
				// Tracked formatting is recorded on the runs alone; the mark keeps its own.
				tr.getMeta(trackChangesPluginKey) ||
				tr.getMeta(paragraphMarkFormatPluginKey),
		)
	)
		return null;
	const steps = transactions.flatMap((tr) => tr.steps);
	// Only an edit that changes formatting and nothing else; positions are then the same in both documents.
	if (
		!steps.some(isFormattingStep) ||
		!steps.every(
			(step) =>
				step instanceof AddMarkStep || step instanceof RemoveMarkStep || step instanceof AttrStep,
		)
	)
		return null;
	const { from, to, empty } = newState.selection;
	if (empty) return null;
	const patch = formattingPatch(oldState.doc, newState.doc, from, to);
	if (!Object.keys(patch).length) return null;
	const tr = newState.tr;
	// Paragraphs of a list mostly share one snapshot: patch each distinct one once.
	const patched = new Map<string | undefined, string | undefined>();
	newState.doc.nodesBetween(from, to, (node, pos) => {
		if (node.type.name !== 'paragraph') return true;
		if (node.attrs.restoredParagraphPropertiesXml) return false;
		if (!reachesMark(from, to, pos + 1, pos + node.nodeSize - 1)) return false;
		const xml = (node.attrs.sourceParagraphPropertiesXml as string | null) ?? undefined;
		let next = patched.get(xml);
		if (!patched.has(xml)) {
			try {
				next = withParagraphMarkFormatting(xml, patch);
			} catch {
				// A snapshot the parser rejects keeps its mark as it is; the text is formatted all the same.
				next = xml;
			}
			patched.set(xml, next);
		}
		if (next !== xml) tr.setNodeAttribute(pos, 'sourceParagraphPropertiesXml', next ?? null);
		return false;
	});
	return tr.docChanged ? tr.setMeta(paragraphMarkFormatPluginKey, true) : null;
}

/**
 * Formats the marks of the paragraphs a formatting edit covers. Register it after the track-changes plugin, so it
 * sees when that plugin recorded the edit as a tracked change and leaves the marks alone then.
 */
export function paragraphMarkFormatPlugin(): Plugin {
	return new Plugin({ key: paragraphMarkFormatPluginKey, appendTransaction: formatMarks });
}
