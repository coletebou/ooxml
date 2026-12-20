// Comment anchors around plain-text content controls. A combo box, drop-down list, plain text, date,
// checkbox or picture control holds runs only: Word refuses to open a file with a
// w:commentRangeStart, w:commentRangeEnd or comment reference run in such a control's
// w:sdtContent. The comment edges that fall inside one are written just outside it instead, which
// widens a comment on part of the control's text to the whole control.
import type { ContentControlKind } from './content-control-model';
import { rangeEndNodes, rangeStartNodes, type RangeEdge } from './write-ranges';
import type { XmlDocument, XmlElement } from './xml';

const RUN_ONLY_CONTROLS: ReadonlySet<ContentControlKind> = new Set([
	'text',
	'comboBox',
	'dropDownList',
	'date',
	'checkbox',
	'picture',
]);

/**
 * Takes the comment edges of runs `start` to `end - 1` (one content control) out of `opens` and
 * `closes` when the control holds runs only, and returns the markers to write before and after it.
 */
export function takeControlCommentEdges(
	doc: XmlDocument,
	kind: ContentControlKind,
	start: number,
	end: number,
	opens: Map<number, RangeEdge[]>,
	closes: Map<number, RangeEdge[]>,
): { before: XmlElement[]; after: XmlElement[] } {
	if (!RUN_ONLY_CONTROLS.has(kind)) return { before: [], after: [] };
	const isComment = (edge: RangeEdge) => edge.kind === 'comment';
	const take = (map: Map<number, RangeEdge[]>, index: number) => {
		const edges = map.get(index);
		if (!edges) return [];
		map.set(
			index,
			edges.filter((edge) => !isComment(edge)),
		);
		return edges.filter(isComment);
	};
	const before: XmlElement[] = [];
	const after: XmlElement[] = [];
	// In run order, closing each run's ranges innermost first, as runNodes does, so ranges nest.
	for (let index = start; index < end; index++) {
		for (const edge of take(opens, index)) before.push(...rangeStartNodes(doc, edge));
		for (const edge of take(closes, index).reverse()) after.push(...rangeEndNodes(doc, edge));
	}
	return { before, after };
}
