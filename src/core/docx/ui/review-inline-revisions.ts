import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import type { Revision, TextRun } from '../model';
import { inlineNodeRun, mayCarryRevision } from './run-adapter';

export function inlineTextRevision(node: Node): Revision | undefined {
	if (!mayCarryRevision(node)) return undefined;
	const revision = inlineNodeRun(node)?.revision;
	return revision && ['insert', 'delete', 'moveTo', 'moveFrom'].includes(revision.kind)
		? revision
		: undefined;
}

/**
 * Text between `from` and `to` that was inserted and then deleted with tracking keeps the
 * insertion in its run properties (`TextRun.insertion`); once its deletion is rejected the text is
 * that insertion again, as Word leaves it. Called after the deletion marks are cleared.
 */
export function restoreRunInsertions(tr: Transaction, from: number, to: number): void {
	const schema = tr.doc.type.schema;
	const runProperties = schema.marks.runProperties;
	const insertion = schema.marks.insertion;
	if (!runProperties || !insertion) return;
	const found: { from: number; to: number; props: Record<string, unknown>; revision: Revision }[] =
		[];
	tr.doc.nodesBetween(from, to, (node, pos) => {
		if (!node.isText) return;
		const mark = runProperties.isInSet(node.marks);
		const props = mark?.attrs.props as (Partial<TextRun> & Record<string, unknown>) | null;
		if (!props?.insertion) return;
		found.push({
			from: Math.max(pos, from),
			to: Math.min(pos + node.nodeSize, to),
			props,
			revision: props.insertion,
		});
	});
	for (const { from: start, to: end, props, revision } of found) {
		const { insertion: _restored, ...rest } = props;
		tr.removeMark(start, end, runProperties);
		if (Object.keys(rest).length) tr.addMark(start, end, runProperties.create({ props: rest }));
		tr.addMark(
			start,
			end,
			insertion.create({
				author: revision.author,
				date: revision.date ?? null,
				dateUtc: revision.dateUtc ?? null,
				id: revision.id,
				move: null,
			}),
		);
	}
}

/**
 * Retained atoms carry history in their own properties instead of inheritable text marks. With
 * `author`, only that author's revisions are cleared.
 */
export function clearInlineTextRevisions(
	tr: Transaction,
	from: number,
	to: number,
	author?: string,
): void {
	const atoms: { pos: number; format: Partial<TextRun> }[] = [];
	tr.doc.nodesBetween(from, to, (node, pos) => {
		if (!node.isInline || node.isText || typeof node.attrs.format !== 'string') return;
		const format = { ...JSON.parse(node.attrs.format) } as Partial<TextRun>;
		if (
			!format.revision ||
			!['insert', 'delete', 'moveTo', 'moveFrom'].includes(format.revision.kind) ||
			(author !== undefined && format.revision.author !== author)
		)
			return;
		// An atom inserted and then deleted is left as its insertion when the deletion is rejected.
		if (format.revision.kind === 'delete' && format.insertion) format.revision = format.insertion;
		else delete format.revision;
		delete format.insertion;
		atoms.push({ pos, format });
	});
	for (const { pos, format } of atoms)
		tr.setNodeAttribute(pos, 'format', Object.keys(format).length ? JSON.stringify(format) : null);
}
