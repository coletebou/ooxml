// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Rebuilds a paragraph's inline content (runs, pictures, hyperlinks, tracked-change wrappers and
// comment/move range markers) from the model's flat run list: hyperlink and field grouping plus
// the revision wrappers from write-revisions.ts and range markers from write-ranges.ts.
import { expectDefined } from './expect-defined';
import type { HyperlinkInfo, ParagraphStyleCatalog, TextRun } from './model';
import type { RelationshipAllocator } from './relationship-allocator';
import {
	rangeEdges,
	rangeEndNodes,
	rangeStartNodes,
	type ParagraphRanges,
	type RangeEdge,
} from './write-ranges';

import { createRun } from './write-run';
import { createContentControl, resetContentControl } from './write-content-control';
import { changedPictureSources } from './changed-picture-sources';
import { inlineSourceLookup } from './inline-source';
import { takeSimpleFieldCommentEdges } from './simple-field-comments';
import { takeControlCommentEdges } from './control-comments';
import { writeFieldFlags } from './field-flags';
import { isEquationElement, writeEquation } from './equation';
import { chainOf } from './content-controls/chains';
import {
	containerGroup,
	containerSources,
	sameGroup,
	wrapperGroup,
	type ContainerGroup,
} from './inline-containers';
import type { PlacedRun } from './inline-markers';
import type { InlineSlot } from './inline-slots';
import { convertToDeleteText, revisionWrapper } from './write-revisions';
import { getW, makeW, REL_NS, WORD_NS, type XmlDocument, type XmlElement } from './xml';

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';

function setW(element: XmlElement, local: string, value: string): void {
	element.setAttributeNS(WORD_NS, `w:${local}`, value);
}

function newHyperlink(
	doc: XmlDocument,
	link: HyperlinkInfo,
	allocator?: RelationshipAllocator,
): XmlElement {
	const container = makeW(doc, 'hyperlink');
	if (link.href) {
		if (!allocator)
			throw new Error('A relationship allocator is required to write new hyperlinks.');
		container.setAttributeNS(REL_NS, 'r:id', allocator.addExternalHyperlink(link.href));
	} else if (link.relationshipId) container.setAttributeNS(REL_NS, 'r:id', link.relationshipId);
	if (link.anchor) setW(container, 'anchor', link.anchor);
	if (link.tooltip) setW(container, 'tooltip', link.tooltip);
	if (!getW(container, 'history')) setW(container, 'history', '1');
	return container;
}

/** A new hyperlink or simple field (`w:fldSimple`) element for `group`. */
function newWrapper(
	doc: XmlDocument,
	group: Exclude<ContainerGroup, { kind: 'control' }>,
	allocator?: RelationshipAllocator,
): XmlElement {
	if (group.kind === 'link') return newHyperlink(doc, group.link, allocator);
	const field = makeW(doc, 'fldSimple');
	setW(field, 'instr', ` ${group.instr} `);
	return field;
}

/** Builds one run's nodes: its range starts, the (revision-wrapped) run, and range ends. */
function runNodes(
	doc: XmlDocument,
	run: TextRun,
	base: TextRun | undefined,
	old: XmlElement | undefined,
	opens: RangeEdge[],
	closes: RangeEdge[],
	allocator?: RelationshipAllocator,
	styles?: ParagraphStyleCatalog,
): { nodes: XmlElement[]; placed: PlacedRun } {
	// Comments open outside moves and close outside them, so ranges nest.
	const nodes = opens.flatMap((edge) => rangeStartNodes(doc, edge));
	const node = run.equation
		? writeEquation(doc, run, base, old)
		: createRun(doc, run, base, old, allocator, styles);
	const revision = run.revision;
	const wrapped = revision && ['insert', 'delete', 'moveFrom', 'moveTo'].includes(revision.kind);
	let wrapper: XmlElement | undefined;
	if (wrapped) {
		if (revision.kind === 'delete') convertToDeleteText(doc, node);
		wrapper = revisionWrapper(doc, revision, node);
		// Inserted, then deleted: the deletion inside the insertion, as Word writes it.
		nodes.push(
			revision.kind === 'delete' && run.insertion
				? revisionWrapper(doc, run.insertion, wrapper)
				: wrapper,
		);
	} else nodes.push(node);
	for (const edge of [...closes].reverse()) nodes.push(...rangeEndNodes(doc, edge));
	const text =
		!run.equation &&
		!run.ruby &&
		!run.image &&
		!run.fieldChar &&
		run.fieldCode === undefined &&
		!run.noteReference &&
		!run.noteMark &&
		!run.noteSeparator &&
		!run.break;
	return {
		nodes,
		placed: {
			...(nodes[0] && { first: nodes[0], last: nodes.at(-1)! }),
			...(text && { splittable: node }),
			...(wrapper && { wrapper }),
		},
	};
}

/**
 * The source element of each control read inside another one (`InlineSlot.nested`), by its id;
 * an id read on two elements has none.
 */
function nestedControlElements(
	base: readonly TextRun[] | undefined,
	slots: readonly InlineSlot[],
): Map<string, XmlElement> {
	const found = new Map<string, XmlElement | undefined>();
	for (const [at, slot] of slots.entries()) {
		const chain = chainOf(base?.[at]);
		for (const [depth, element] of (slot.nested ?? []).entries()) {
			const id = chain[depth + 1]?.id;
			if (id === undefined) continue;
			found.set(id, found.has(id) && found.get(id) !== element ? undefined : element);
		}
	}
	return new Map([...found].flatMap(([id, element]) => (element ? [[id, element] as const] : [])));
}

/**
 * Builds the paragraph's ordered top-level inline nodes from the model's flat run list, where
 * each run was written (inside its hyperlink or content control when it has one), and what was
 * written in place of each source hyperlink, simple field or content control (`containers`: the
 * elements its runs went into, the control's content for a control). The runs in `anew` are
 * written on a new run element, not over the source run at their place (run-segmentation.ts).
 */
export function buildInlineContent(
	doc: XmlDocument,
	runs: TextRun[],
	base: TextRun[] | undefined,
	slots: InlineSlot[],
	allocator?: RelationshipAllocator,
	ranges?: ParagraphRanges,
	sources = containerSources(runs, base, slots),
	anew: ReadonlySet<number> = new Set(),
	styles?: ParagraphStyleCatalog,
): { nodes: XmlElement[]; placed: PlacedRun[]; containers: Map<XmlElement, Set<XmlElement>> } {
	// Ranges continuing from an earlier paragraph or into a later one open or close there instead.
	const { opens, closes } = rangeEdges(runs, ranges);
	const runAt = (at: number) => expectDefined(runs[at], `run ${at}`);
	const changed = changedPictureSources(runs, base);
	const sourceFor = inlineSourceLookup(runs, base, changed);
	// A changed picture beside the one it came from is written over a copy of that one's drawing,
	// taken before any run is written.
	const drawingCopies = new Map(
		[...(changed?.copies ?? [])].flatMap(([index, at]) => {
			const copy = slots[at]?.element?.cloneNode(true) as XmlElement | undefined;
			if (!copy || !allocator) return [];
			for (const properties of Array.from(copy.getElementsByTagNameNS(WP_NS, 'docPr')))
				properties.setAttribute('id', allocator.docPrIds.next());
			return [[index, { copy, source: base?.[at] }] as const];
		}),
	);
	const placed: PlacedRun[] = [];
	const containers = new Map<XmlElement, Set<XmlElement>>();
	const sourceIndexes: (number | undefined)[] = [];
	const nodesFor = (index: number) => {
		// The source run is looked up once: picture lookups take their match.
		const sourceIndex = sourceFor(index);
		sourceIndexes[index] = sourceIndex;
		const written = runNodesAt(index, sourceIndex);
		// A run still in a tracked change of the kind it was read in continues that change.
		const revision = sourceIndex === undefined ? undefined : slots[sourceIndex]?.revision;
		const wrapper = written.placed.wrapper;
		placed[index] =
			revision && wrapper?.localName === revision.localName
				? { ...written.placed, revision }
				: written.placed;
		return written.nodes;
	};
	const runNodesAt = (index: number, sourceIndex: number | undefined) => {
		const run = runAt(index);
		const drawing = drawingCopies.get(index);
		if (drawing)
			return runNodes(
				doc,
				run,
				drawing.source,
				drawing.copy,
				opens.get(index) ?? [],
				closes.get(index) ?? [],
				allocator,
				styles,
			);
		const at = anew.has(index) ? undefined : sourceIndex;
		const source = at === undefined ? undefined : base?.[at];
		const old = at === undefined ? undefined : slots[at]?.element;
		return runNodes(
			doc,
			run,
			(!run.equation && source?.equation) || (!run.image && source?.image) ? undefined : source,
			(!run.equation && old && isEquationElement(old)) || (!run.image && source?.image)
				? undefined
				: old,
			opens.get(index) ?? [],
			closes.get(index) ?? [],
			allocator,
			styles,
		);
	};
	const usedWrappers = new Set<XmlElement>();
	/**
	 * Writes runs `from` to `to` into a control's content, each inside its hyperlink or simple
	 * field: the source element one of them was read in when there is one (a copy once it is taken).
	 */
	const fillWrappers = (parent: XmlElement, from: number, to: number) => {
		let item = from;
		while (item < to) {
			const start = item++;
			const group = wrapperGroup(runAt(start));
			if (group) while (item < to && sameGroup(wrapperGroup(runAt(item)), group)) item++;
			const edges =
				group?.kind === 'simpleField'
					? takeSimpleFieldCommentEdges(doc, runs, start, item, opens, closes)
					: { before: [], after: [] };
			const nodes: XmlElement[] = [];
			for (let at = start; at < item; at++) {
				nodes.push(...nodesFor(at));
				placed[at] = { ...placed[at], parent };
			}
			let wrapper: XmlElement | undefined;
			if (group) {
				const kind = group.kind === 'link' ? 'hyperlink' : 'fldSimple';
				const old = sourceIndexes.slice(start, item).flatMap((at) => {
					const source = at === undefined ? undefined : base?.[at];
					const element = at === undefined ? undefined : slots[at]?.wrapper;
					return element?.localName === kind && source && sameGroup(wrapperGroup(source), group)
						? [element]
						: [];
				})[0];
				if (old && usedWrappers.has(old)) wrapper = old.cloneNode(false) as XmlElement;
				else if (old) {
					wrapper = old;
					usedWrappers.add(old);
					for (const child of Array.from(old.childNodes)) old.removeChild(child);
				} else wrapper = newWrapper(doc, group, allocator);
				if (group.kind === 'simpleField') writeFieldFlags(wrapper, runAt(start).fieldFlags);
				for (const node of nodes) wrapper.appendChild(node);
			}
			for (const node of [...edges.before, ...(wrapper ? [wrapper] : nodes), ...edges.after])
				parent.appendChild(node);
		}
	};
	const nested = nestedControlElements(base, slots);
	/**
	 * Writes runs `from` to `to` into `parent`, each inside the controls it is in below `depth` of
	 * its chain: a control is written over its source element, the first time it is written.
	 */
	const fill = (parent: XmlElement, from: number, to: number, depth: number) => {
		let item = from;
		while (item < to) {
			const control = chainOf(runAt(item))[depth];
			const start = item;
			if (!control) {
				while (item < to && !chainOf(runAt(item))[depth]) item++;
				fillWrappers(parent, start, item);
				continue;
			}
			while (item < to && chainOf(runAt(item))[depth]?.id === control.id) item++;
			const old = nested.get(control.id);
			nested.delete(control.id);
			const written = old
				? { sdt: old, content: resetContentControl(doc, old, control) }
				: createContentControl(doc, control);
			if (old) containers.set(old, new Set([written.content]));
			parent.appendChild(written.sdt);
			fill(written.content, start, item, depth + 1);
		}
	};
	const output: XmlElement[] = [];
	let index = 0;
	while (index < runs.length) {
		const group = containerGroup(runAt(index));
		if (!group) {
			output.push(...nodesFor(index));
			index++;
			continue;
		}
		const start = index;
		while (index < runs.length && sameGroup(containerGroup(runAt(index)), group)) index++;
		// The source container this group continues (see inline-containers.ts).
		const source = sources.get(start);
		const oldContainers = source?.containers ?? new Set<XmlElement | undefined>();
		const [onlyContainer] = oldContainers;
		const reusable =
			source?.same === true &&
			oldContainers.size === 1 &&
			onlyContainer !== undefined &&
			onlyContainer.localName ===
				(group.kind === 'link' ? 'hyperlink' : group.kind === 'control' ? 'sdt' : 'fldSimple');
		let container: XmlElement;
		let target: XmlElement | undefined;
		if (reusable && source.clone) container = onlyContainer.cloneNode(false) as XmlElement;
		else if (reusable && group.kind === 'control') {
			container = onlyContainer;
			target = resetContentControl(doc, container, group.control);
		} else if (reusable) {
			container = onlyContainer;
			for (const child of Array.from(container.childNodes)) container.removeChild(child);
		} else if (group.kind === 'control') {
			const created = createContentControl(doc, group.control);
			container = created.sdt;
			target = created.content;
		} else container = newWrapper(doc, group, allocator);
		if (group.kind === 'simpleField') writeFieldFlags(container, runAt(start).fieldFlags);
		// A plain-text control holds runs only, so its comment edges go outside.
		const edges =
			group.kind === 'simpleField'
				? takeSimpleFieldCommentEdges(doc, runs, start, index, opens, closes)
				: group.kind === 'control'
					? takeControlCommentEdges(doc, group.control.kind, start, index, opens, closes)
					: { before: [], after: [] };
		const parent = target ?? container;
		if (oldContainers.size === 1 && onlyContainer)
			containers.set(onlyContainer, (containers.get(onlyContainer) ?? new Set()).add(parent));
		if (group.kind === 'control') fill(parent, start, index, 1);
		else
			for (let item = start; item < index; item++) {
				for (const node of nodesFor(item)) parent.appendChild(node);
				placed[item] = { ...placed[item], parent };
			}
		output.push(...edges.before, container, ...edges.after);
	}
	return { nodes: output, placed, containers };
}
