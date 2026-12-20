// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { isCachedPageBreak, splitBreakRun, wrapInRun } from './breaks';
import { commentEdgeRun, isCommentEdgeRun } from './comment-points';
import { expectDefined } from './expect-defined';
import type { Revision, TextRun } from './model';
import {
	buildXml,
	first,
	getW,
	isElement,
	named,
	type XmlElement,
	WORD_NS,
	WORD_DATE_UTC_NS,
} from './xml';

const REVISION_WRAPPERS: Record<string, Revision['kind']> = {
	ins: 'insert',
	del: 'delete',
	moveFrom: 'moveFrom',
	moveTo: 'moveTo',
};

/** Element local names this module owns inside a paragraph body; used by write.ts's safety checks. */
export const REVISION_WRAPPER_NAMES = Object.keys(REVISION_WRAPPERS);
export const COMMENT_ANCHOR_NAMES = ['commentRangeStart', 'commentRangeEnd', 'commentReference'];

/** Move ranges open at the current parse position (they may span paragraphs), innermost last. */
export interface OpenMoves {
	moveFrom: { name: string; id: string }[];
	moveTo: { name: string; id: string }[];
}
const MOVE_RANGES: Record<string, { kind: keyof OpenMoves; start: boolean }> = {
	moveFromRangeStart: { kind: 'moveFrom', start: true },
	moveFromRangeEnd: { kind: 'moveFrom', start: false },
	moveToRangeStart: { kind: 'moveTo', start: true },
	moveToRangeEnd: { kind: 'moveTo', start: false },
};

function trackMoveRange(item: XmlElement, moves: OpenMoves): boolean {
	if (item.namespaceURI && item.namespaceURI !== WORD_NS) return false;
	// The element name is file text; only an own entry is a move range.
	const range = Object.hasOwn(MOVE_RANGES, item.localName ?? '')
		? MOVE_RANGES[item.localName ?? '']
		: undefined;
	if (!range) return false;
	const id = getW(item, 'id') ?? '';
	const open = moves[range.kind];
	if (range.start) open.push({ name: getW(item, 'name') ?? id, id });
	else {
		const index = open.findIndex((entry) => entry.id === id);
		if (index >= 0) open.splice(index, 1);
	}
	return true;
}

/**
 * A `w:r` whose only content is a `w:commentReference`: a comment anchor, not document text. A
 * comment's own mark (`w:annotationRef`) that came into the body with the comment's pasted text
 * shows nothing there in Word, so it is carried the same way.
 */
export function isCommentReferenceRun(run: XmlElement): boolean {
	// Word's pagination cache (`w:lastRenderedPageBreak`) may sit in the reference run too.
	const content = Array.from(run.childNodes).filter(
		(child): child is XmlElement =>
			isElement(child) && !named(child, 'rPr') && !isCachedPageBreak(child),
	);
	return (
		content.length > 0 &&
		content.every((child) => named(child, 'commentReference') || named(child, 'annotationRef'))
	);
}

function revisionFrom(node: XmlElement, kind: Revision['kind']): Revision {
	const revision: Revision = {
		kind,
		author: getW(node, 'author') || 'Unknown',
		id: getW(node, 'id') ?? '0',
	};
	const date = getW(node, 'date');
	if (date) revision.date = date;
	const dateUtc = node.getAttributeNS(WORD_DATE_UTC_NS, 'dateUtc');
	if (dateUtc) revision.dateUtc = dateUtc;
	return revision;
}

/**
 * Paragraph mark insertion/deletion or move, recorded as `w:pPr/w:rPr/w:ins|w:del|w:moveFrom|
 * w:moveTo`. A moved mark takes its move name from the paragraph's moved runs or, failing those,
 * from the move range still open at the end of the paragraph.
 */
export function paragraphMarkRevision(
	pPr: XmlElement | undefined,
	runs: readonly TextRun[] = [],
	moves?: OpenMoves,
): Revision | undefined {
	const rPr = first(pPr, 'rPr');
	const del = first(rPr, 'del');
	// A mark inserted and then deleted holds both; Word treats it as deleted (it is gone in the
	// final view), so the deletion wins over the insertion.
	if (del) return revisionFrom(del, 'delete');
	const ins = first(rPr, 'ins');
	if (ins) return revisionFrom(ins, 'insert');
	for (const kind of ['moveFrom', 'moveTo'] as const) {
		const element = first(rPr, kind);
		if (!element) continue;
		const revision = revisionFrom(element, kind);
		const moved = [...runs]
			.reverse()
			.find((run) => run.revision?.kind === kind && run.revision.move);
		const range = moves?.[kind].at(-1);
		const move = moved?.revision?.move ?? (range && { name: range.name, rangeId: range.id });
		if (move) revision.move = { ...move };
		return revision;
	}
	return undefined;
}

/** The insertion of a paragraph mark that also holds a deletion (inserted, then deleted). */
export function paragraphMarkInsertion(pPr: XmlElement | undefined): Revision | undefined {
	const rPr = first(pPr, 'rPr');
	const ins = first(rPr, 'ins');
	return ins && first(rPr, 'del') ? revisionFrom(ins, 'insert') : undefined;
}

/** Whole-row insertion/deletion, recorded as `w:trPr/w:ins|w:del`. */
export function rowRevision(trPr: XmlElement | undefined): Revision | undefined {
	const ins = first(trPr, 'ins');
	if (ins) return revisionFrom(ins, 'insert');
	const del = first(trPr, 'del');
	if (del) return revisionFrom(del, 'delete');
	return undefined;
}

/**
 * The prior run or paragraph properties a tracked formatting change records. A change written as an
 * empty element, with no prior-properties child, records empty prior properties (Word writes an
 * empty `w:rPr` or `w:pPr` there for a change from no direct formatting); without a snapshot the run
 * or paragraph could not be written back after an edit. Table, row, cell and section changes keep no
 * snapshot then: their writer keeps the source change element, and rejecting them to empty
 * properties would drop the page size or the cell widths.
 */
function priorPropertiesXml(change: XmlElement, local: 'rPr' | 'pPr'): string {
	const previous = first(change, local);
	// An empty element, written out as it is: the lite parser's elements have no owner document.
	return previous ? buildXml(previous) : `<w:${local} xmlns:w="${WORD_NS}"/>`;
}

/** Preserve prior paragraph properties alongside their revision identity. */
export function paragraphFormatRevision(pPr: XmlElement | undefined): Revision | undefined {
	const change = first(pPr, 'pPrChange');
	if (!change) return undefined;
	const revision = revisionFrom(change, 'paragraphChange');
	revision.previousParagraphPropertiesXml = priorPropertiesXml(change, 'pPr');
	return revision;
}

/** A legacy list-number change: `w:numPr/w:numberingChange` or `w:numPr/w:ins`. */
export function paragraphNumberingRevision(pPr: XmlElement | undefined): Revision | undefined {
	const numPr = first(pPr, 'numPr');
	const change = first(numPr, 'numberingChange');
	if (change) {
		const revision = revisionFrom(change, 'numberingChange');
		const original = getW(change, 'original');
		if (original !== undefined) revision.numberingOriginal = original;
		return revision;
	}
	const ins = first(numPr, 'ins');
	return ins ? revisionFrom(ins, 'numberingChange') : undefined;
}

/** Preserve the prior run-properties subtree alongside its revision identity. */
export function runFormatRevision(rPr: XmlElement | undefined): Revision | undefined {
	const change = first(rPr, 'rPrChange');
	if (!change) return undefined;
	const revision = revisionFrom(change, 'formatChange');
	revision.previousRunPropertiesXml = priorPropertiesXml(change, 'rPr');
	return revision;
}

/**
 * Walks a paragraph's direct children in document order, expanding `w:ins`/`w:del`/`w:moveFrom`/
 * `w:moveTo` wrappers into their contained runs (tagged with the wrapper's revision) and tracking
 * `w:commentRangeStart`/`w:commentRangeEnd` so runs inside an open range carry the comment's id.
 * Pass the same `active` array for consecutive paragraphs so a range spanning paragraphs tags
 * every run inside it.
 */
export function collectParagraphRuns(
	node: XmlElement,
	parseRun: (run: XmlElement, revision?: Revision) => TextRun,
	parseOther?: (item: XmlElement) => TextRun[] | undefined,
	resolveLink?: (hyperlink: XmlElement) => TextRun['link'],
	active: string[] = [],
	moves: OpenMoves = { moveFrom: [], moveTo: [] },
): { runs: TextRun[]; hasMove: boolean } {
	const runs: TextRun[] = [];
	let hasMove = false;
	const push = (run: TextRun) => {
		if (active.length) run.commentIds = [...new Set([...active, ...(run.commentIds ?? [])])];
		runs.push(run);
	};
	// A range's start and end each leave an anchor run inside the range (comment-points.ts).
	const anchor = (item: XmlElement): boolean => {
		const start = named(item, 'commentRangeStart');
		if (!start && !named(item, 'commentRangeEnd')) return false;
		const id = getW(item, 'id');
		const index = id === undefined ? -1 : active.indexOf(id);
		if (id !== undefined && start) active.push(id);
		if (id !== undefined && (start || index >= 0)) push(commentEdgeRun(id));
		if (!start && index >= 0) active.splice(index, 1);
		return true;
	};
	for (const item of Array.from(node.childNodes).filter(isElement)) {
		if (named(item, 'r')) {
			if (!isCommentReferenceRun(item))
				for (const piece of splitBreakRun(item)) push(parseRun(piece));
		} else if (named(item, 'hyperlink')) {
			// Its runs, tracked changes inside it included (w:hyperlink/w:ins, as a comparison writes).
			const link = resolveLink?.(item);
			const inner = collectParagraphRuns(item, parseRun, parseOther, resolveLink, active, moves);
			hasMove ||= inner.hasMove;
			for (const parsed of inner.runs) {
				if (link && !isCommentEdgeRun(parsed)) parsed.link = link;
				runs.push(parsed);
			}
		} else if (
			(!item.namespaceURI || item.namespaceURI === WORD_NS) &&
			Object.hasOwn(REVISION_WRAPPERS, item.localName)
		) {
			const kind = expectDefined(
				REVISION_WRAPPERS[item.localName],
				`revision wrapper ${item.localName}`,
			);
			if (kind === 'moveFrom' || kind === 'moveTo') hasMove = true;
			const revision = revisionFrom(item, kind);
			const range = kind === 'moveFrom' || kind === 'moveTo' ? moves[kind].at(-1) : undefined;
			if (range) revision.move = { name: range.name, rangeId: range.id };
			const descendants = collectParagraphRuns(
				item,
				(run, inner) => parseRun(run, inner ?? revision),
				parseOther,
				resolveLink,
				active,
				moves,
			);
			hasMove ||= descendants.hasMove;
			for (const parsed of descendants.runs) {
				if (isCommentEdgeRun(parsed)) {
					runs.push(parsed);
					continue;
				}
				if (!parsed.revision || parsed.revision.kind === 'formatChange') {
					if (parsed.revision) parsed.formatRevision = parsed.revision;
					parsed.revision = revision;
				} else if (
					!parsed.insertion &&
					((parsed.revision.kind === 'insert' && kind === 'delete') ||
						(parsed.revision.kind === 'delete' && kind === 'insert'))
				) {
					// Inserted, then deleted (Word nests w:del in w:ins; some files the other way).
					const inner = parsed.revision;
					parsed.revision = kind === 'delete' ? revision : inner;
					parsed.insertion = kind === 'delete' ? inner : revision;
				}
				runs.push(parsed);
			}
		} else if (named(item, 'br')) {
			push(parseRun(wrapInRun(item)));
		} else if (trackMoveRange(item, moves)) {
			continue;
		} else if (anchor(item)) {
			continue;
		} else {
			for (const run of parseOther?.(item) ?? []) push(run);
		}
	}
	return { runs, hasMove };
}
