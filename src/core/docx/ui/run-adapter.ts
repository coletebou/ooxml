import type { TextRun } from '../model';
import type { DocxInk } from '../ink';
import type { Node as ProseMirrorNode, Schema } from 'prosemirror-model';

import { extraRunProperties } from './run-extra-mark';
import { applyMarkFormatting, linkFromMarks } from './run-mark-properties';
import { marksForRun } from './run-marks';
import { inlineRunProperties } from './inline-run-properties';
import { commentIdsFromNode } from './comment-anchors';

import { SOFT_HYPHEN } from '../special-characters';

/** A note reference's number in document order and its label in the document's number format. */
export type NoteNumberLookup = (
	kind: 'footnote' | 'endnote',
	id: string,
) => { number: number; label: string };

export function runToInlineNodes(
	run: TextRun,
	schema: Schema,
	noteNumber?: NoteNumberLookup,
): ProseMirrorNode[] {
	if (run.ruby) {
		const { text: _text, ruby, ...format } = run;
		return [
			schema.node('ruby', {
				guide: ruby,
				format: Object.keys(format).length ? JSON.stringify(format) : null,
			}),
		];
	}
	if (run.equation) {
		const { text: _text, equation, ...format } = run;
		return [
			schema.node('equation', {
				omml: equation.omml,
				display: equation.display,
				format: Object.keys(format).length ? JSON.stringify(format) : null,
			}),
		];
	}
	if (run.break) {
		const { text: _text, break: kind, ...format } = run;
		return [
			schema.node('pageBreak', {
				kind,
				format: Object.keys(format).length ? JSON.stringify(format) : null,
			}),
		];
	}
	if (run.fieldChar || run.fieldCode !== undefined) {
		const { text: _text, fieldChar, fieldCode, ...format } = run;
		return [
			schema.node('fieldMarker', {
				kind: fieldChar ?? 'code',
				code: fieldCode ?? null,
				format: Object.keys(format).length ? JSON.stringify(format) : null,
			}),
		];
	}
	if (run.noteReference) {
		const { kind, id, customMark } = run.noteReference;
		const { text: _text, noteReference: _reference, ...format } = run;
		return [
			schema.node('noteReference', {
				kind,
				id,
				number: noteNumber?.(kind, id).number ?? 1,
				label: customMark ?? noteNumber?.(kind, id).label ?? null,
				customMark: customMark ?? null,
				format: Object.keys(format).length ? JSON.stringify(format) : null,
			}),
		];
	}
	if (run.image) {
		const { text: _text, image: _image, ...format } = run;
		const marks =
			run.link && !schema.nodes.image?.spec.attrs?.runFormat_bold
				? [
						schema.mark('link', {
							href: run.link.href ?? null,
							anchor: run.link.anchor ?? null,
							tooltip: run.link.tooltip ?? null,
							relationshipId: run.link.relationshipId ?? null,
						}),
					]
				: [];
		return [
			schema.node(
				'image',
				{
					format: Object.keys(format).length ? JSON.stringify(format) : null,
					relId: run.image.relId,
					partName: run.image.partName,
					contentType: run.image.contentType,
					sourcePartName: run.image.sourcePartName ?? null,
					widthPx: run.image.widthPx,
					heightPx: run.image.heightPx,
					altText: run.image.altText ?? null,
					title: run.image.title ?? null,
					drawingId: run.image.drawingId ?? null,
					drawingName: run.image.drawingName ?? null,
					anchored: Boolean(run.image.anchored),
					placement: run.image.placement ? JSON.stringify(run.image.placement) : null,
					inlineEffectExtentPx: run.image.inlineEffectExtentPx
						? JSON.stringify(run.image.inlineEffectExtentPx)
						: null,
					svgPartName: run.image.svgPartName ?? null,
					transform: run.image.transform ? JSON.stringify(run.image.transform) : null,
					pictureFill: run.image.pictureFill ? JSON.stringify(run.image.pictureFill) : null,
					effects: run.image.effects ? JSON.stringify(run.image.effects) : null,
					frameFill: run.image.frameFill ? JSON.stringify(run.image.frameFill) : null,
					outline: run.image.outline ? JSON.stringify(run.image.outline) : null,
					geometry: run.image.geometry ? JSON.stringify(run.image.geometry) : null,
					picture3d: run.image.picture3d ? JSON.stringify(run.image.picture3d) : null,
					vmlFloat: run.image.vmlFloat === true,
					vmlPicture: run.image.vmlPicture === true,
					unsupported: run.image.unsupported ?? null,
					textBoxText: run.image.textBoxText ? JSON.stringify(run.image.textBoxText) : null,
					textBoxEditable: run.image.textBoxEditable ?? null,
					textBoxBorder: run.image.textBoxBorder ?? null,
					textBoxContent: run.image.textBoxContent
						? JSON.stringify(run.image.textBoxContent)
						: null,
					diagram: run.image.diagram ? JSON.stringify(run.image.diagram) : null,
					chart: run.image.chart ? JSON.stringify(run.image.chart) : null,
					payload: run.image.payload ? JSON.stringify(run.image.payload) : null,
					shape: run.image.shape ? JSON.stringify(run.image.shape) : null,
					ink: run.image.ink ? JSON.stringify(run.image.ink) : null,
					legacyInk: run.image.legacyInk ? JSON.stringify(run.image.legacyInk) : null,
					watermark: run.image.watermark ? JSON.stringify(run.image.watermark) : null,
					pictureWatermark: run.image.pictureWatermark
						? JSON.stringify(run.image.pictureWatermark)
						: null,
					signatureLine: run.image.signatureLine ? JSON.stringify(run.image.signatureLine) : null,
					webVideo: run.image.webVideo ? JSON.stringify(run.image.webVideo) : null,
				},
				undefined,
				marks,
			),
		];
	}
	if (!run.text) {
		const point = schema.nodes.commentPoint;
		return point ? (run.commentIds ?? []).map((id) => point.create({ id })) : [];
	}
	// A mark can survive text splits and joins. Keep each literal character in a marked
	// piece so a mixed run's ordinals never become stale as the user edits the text.
	if (run.literalSoftHyphens && run.literalSoftHyphens !== true) {
		const { literalSoftHyphens, ...plain } = run;
		const nodes: ProseMirrorNode[] = [];
		const append = (part: TextRun) => nodes.push(...runToInlineNodes(part, schema));
		const literals = new Set(literalSoftHyphens);
		let start = 0;
		let ordinal = 0;
		for (
			let at = run.text.indexOf(SOFT_HYPHEN);
			at !== -1;
			at = run.text.indexOf(SOFT_HYPHEN, at + 1)
		) {
			if (!literals.has(ordinal++)) continue;
			if (at > start) append({ ...plain, text: run.text.slice(start, at) });
			append({ ...plain, text: SOFT_HYPHEN, literalSoftHyphens: true });
			start = at + 1;
		}
		if (start < run.text.length) append({ ...plain, text: run.text.slice(start) });
		return nodes;
	}
	const marks = marksForRun(run, schema);
	const { text: _text, ...format } = run;
	const hardBreak = schema.nodes.hardBreak;
	const breakNode = () =>
		hardBreak?.spec.attrs?.format
			? schema.node('hardBreak', {
					format: Object.keys(format).length ? JSON.stringify(format) : null,
				})
			: schema.node('hardBreak', null, undefined, marks);
	return run.text
		.split(/(\n)/)
		.flatMap((piece) =>
			piece === '\n' ? [breakNode()] : piece ? [schema.text(piece, marks)] : [],
		);
}

function applyInlineFormat(run: TextRun, child: ProseMirrorNode): void {
	Object.assign(run, inlineRunProperties(child));
	// Imported atom attributes are the base; newly applied marks may explicitly turn them off.
	// Keep text revision context when an old formatting revision rides in the extra-properties mark.
	const marks: TextRun = { text: '', ...(run.revision ? { revision: run.revision } : {}) };
	applyMarkFormatting(marks, child);
	const { text: _text, ...properties } = marks;
	Object.assign(run, properties);
	const ids = commentIdsFromNode(child);
	if (ids.length) run.commentIds = ids;
	else delete run.commentIds;
}

/** A single source run, including inline atoms with their own properties and revisions. */
export function inlineNodeRun(child: ProseMirrorNode): TextRun | undefined {
	const runs: TextRun[] = [];
	appendInlineNode(runs, child);
	return runs[0];
}

export function appendInlineNode(runs: TextRun[], child: ProseMirrorNode): void {
	if (child.type.name === 'commentPoint') {
		const commentIds = commentIdsFromNode(child);
		if (commentIds.length) runs.push({ text: '', commentIds });
		return;
	}
	if (child.type.name === 'ruby') {
		const run: TextRun = { text: '', ruby: child.attrs.guide };
		applyInlineFormat(run, child);
		runs.push(run);
		return;
	}
	if (child.type.name === 'equation') {
		const run: TextRun = {
			text: '',
			equation: { omml: String(child.attrs.omml), display: Boolean(child.attrs.display) },
		};
		applyInlineFormat(run, child);
		runs.push(run);
		return;
	}
	if (child.type.name === 'pageBreak') {
		const run: TextRun = { text: '', break: child.attrs.kind === 'column' ? 'column' : 'page' };
		applyInlineFormat(run, child);
		runs.push(run);
		return;
	}
	if (child.type.name === 'fieldMarker') {
		const marker: TextRun =
			child.attrs.kind === 'code'
				? { text: '', fieldCode: String(child.attrs.code ?? '') }
				: { text: '', fieldChar: child.attrs.kind };
		applyInlineFormat(marker, child);
		runs.push(marker);
		return;
	}
	if (child.type.name === 'noteReference') {
		const reference: TextRun = {
			text: '',
			noteReference: {
				kind: child.attrs.kind === 'endnote' ? 'endnote' : 'footnote',
				id: String(child.attrs.id || ''),
				...(typeof child.attrs.customMark === 'string'
					? { customMark: child.attrs.customMark }
					: {}),
			},
		};
		applyInlineFormat(reference, child);
		runs.push(reference);
		return;
	}
	if (child.type.name === 'image') {
		const imageLink = linkFromMarks(child);
		runs.push({
			text: '',
			image: {
				relId: child.attrs.relId,
				partName: child.attrs.partName,
				contentType: child.attrs.contentType,
				...(child.attrs.sourcePartName ? { sourcePartName: child.attrs.sourcePartName } : {}),
				widthPx: child.attrs.widthPx,
				heightPx: child.attrs.heightPx,
				...(child.attrs.altText ? { altText: child.attrs.altText } : {}),
				...(child.attrs.title ? { title: child.attrs.title } : {}),
				...(child.attrs.drawingId ? { drawingId: child.attrs.drawingId } : {}),
				...(child.attrs.drawingName ? { drawingName: child.attrs.drawingName } : {}),
				...(child.attrs.anchored ? { anchored: true } : {}),
				...(child.attrs.vmlFloat === true ? { vmlFloat: true } : {}),
				...(child.attrs.vmlPicture === true ? { vmlPicture: true } : {}),
				...(child.attrs.svgPartName ? { svgPartName: child.attrs.svgPartName } : {}),
				...(typeof child.attrs.transform === 'string'
					? { transform: JSON.parse(child.attrs.transform) }
					: {}),
				...(typeof child.attrs.inlineEffectExtentPx === 'string'
					? { inlineEffectExtentPx: JSON.parse(child.attrs.inlineEffectExtentPx) }
					: {}),
				...(typeof child.attrs.pictureFill === 'string'
					? { pictureFill: JSON.parse(child.attrs.pictureFill) }
					: {}),
				...(typeof child.attrs.effects === 'string'
					? { effects: JSON.parse(child.attrs.effects) }
					: {}),
				...(typeof child.attrs.frameFill === 'string'
					? { frameFill: JSON.parse(child.attrs.frameFill) }
					: {}),
				...(typeof child.attrs.outline === 'string'
					? { outline: JSON.parse(child.attrs.outline) }
					: {}),
				...(typeof child.attrs.geometry === 'string'
					? { geometry: JSON.parse(child.attrs.geometry) }
					: {}),
				...(typeof child.attrs.picture3d === 'string'
					? { picture3d: JSON.parse(child.attrs.picture3d) }
					: {}),
				// Same key order as the parser's run: the writer compares an unchanged placeholder run by JSON.
				...(child.attrs.unsupported ? { unsupported: child.attrs.unsupported } : {}),
				...(typeof child.attrs.diagram === 'string'
					? { diagram: JSON.parse(child.attrs.diagram) }
					: {}),
				...(typeof child.attrs.chart === 'string' ? { chart: JSON.parse(child.attrs.chart) } : {}),
				...(typeof child.attrs.payload === 'string'
					? { payload: JSON.parse(child.attrs.payload) }
					: {}),
				...(typeof child.attrs.shape === 'string' ? { shape: JSON.parse(child.attrs.shape) } : {}),
				...(typeof child.attrs.ink === 'string' ? { ink: inkAttr(child.attrs.ink) } : {}),
				...(typeof child.attrs.legacyInk === 'string'
					? { legacyInk: JSON.parse(child.attrs.legacyInk) }
					: {}),
				...(typeof child.attrs.watermark === 'string'
					? { watermark: JSON.parse(child.attrs.watermark) }
					: {}),
				...(typeof child.attrs.pictureWatermark === 'string'
					? { pictureWatermark: JSON.parse(child.attrs.pictureWatermark) }
					: {}),
				...(typeof child.attrs.signatureLine === 'string'
					? { signatureLine: JSON.parse(child.attrs.signatureLine) }
					: {}),
				...(typeof child.attrs.webVideo === 'string'
					? { webVideo: JSON.parse(child.attrs.webVideo) }
					: {}),
				...(typeof child.attrs.placement === 'string'
					? { placement: JSON.parse(child.attrs.placement) }
					: {}),
				...(typeof child.attrs.inlineEffectExtentPx === 'string'
					? { inlineEffectExtentPx: JSON.parse(child.attrs.inlineEffectExtentPx) }
					: {}),
				...(typeof child.attrs.textBoxText === 'string'
					? { textBoxText: JSON.parse(child.attrs.textBoxText) }
					: {}),
				...(child.attrs.textBoxEditable ? { textBoxEditable: true } : {}),
				...(child.attrs.textBoxEditable && child.attrs.textBoxBorder !== null
					? { textBoxBorder: Boolean(child.attrs.textBoxBorder) }
					: {}),
				...(typeof child.attrs.textBoxContent === 'string'
					? { textBoxContent: JSON.parse(child.attrs.textBoxContent) }
					: {}),
			},
			...(imageLink && { link: imageLink }),
		});
		applyInlineFormat(runs.at(-1)!, child);
		return;
	}
	if (!child.isText && child.type.name !== 'hardBreak') return;
	const run: TextRun = { text: child.isText ? child.text || '' : '\n' };
	const link = linkFromMarks(child);
	if (link) run.link = link;
	if (!child.isText && child.type.spec.attrs?.format) applyInlineFormat(run, child);
	else applyMarkFormatting(run, child);
	const previous = runs.at(-1);
	const fields: (keyof TextRun)[] = [
		'bold',
		'italic',
		'underline',
		'strike',
		'highlight',
		'verticalAlign',
		'language',
		'eastAsiaLanguage',
		'bidiLanguage',
		'rtl',
		'fontFamily',
		'fontSize',
		'color',
		'style',
	];
	const sameRevision = JSON.stringify(previous?.revision) === JSON.stringify(run.revision);
	const sameComments = JSON.stringify(previous?.commentIds) === JSON.stringify(run.commentIds);
	const sameLink = JSON.stringify(previous?.link ?? null) === JSON.stringify(run.link ?? null);
	const sameExtra =
		JSON.stringify(previous && extraRunProperties(previous)) ===
		JSON.stringify(extraRunProperties(run));
	if (
		previous?.text &&
		!previous.break &&
		// A line break that clears floating objects keeps its own run (`TextRun.breakClear`).
		!previous.breakClear &&
		!run.breakClear &&
		!previous.image &&
		!previous.equation &&
		!previous.noteReference &&
		!previous.fieldChar &&
		previous.fieldCode === undefined &&
		JSON.stringify(previous.field) === JSON.stringify(run.field) &&
		JSON.stringify(previous.contentControl) === JSON.stringify(run.contentControl) &&
		JSON.stringify(previous.outerContentControls) === JSON.stringify(run.outerContentControls) &&
		sameRevision &&
		sameComments &&
		sameExtra &&
		sameLink &&
		fields.every((field) => previous[field] === run[field])
	)
		previous.text += run.text;
	else runs.push(run);
}

/**
 * Parsed ink attributes by text: the same object for unchanged ink, so the painters' caches keyed
 * by it hold across the edits of a session (a stroke drawn elsewhere re-reads every drawing).
 */
const inks = new Map<string, DocxInk>();
function inkAttr(text: string): DocxInk {
	const cached = inks.get(text);
	if (cached) return cached;
	if (inks.size >= 64) inks.delete(inks.keys().next().value as string);
	const ink = JSON.parse(text) as DocxInk;
	inks.set(text, ink);
	return ink;
}

/** The marks that put a tracked change on a run: insertion, deletion, or kept run properties. */
const REVISION_MARKS: ReadonlySet<string> = new Set(['insertion', 'deletion', 'runProperties']);

/**
 * Whether `node` can hold a tracked change in its run. A run gets its `revision` or `formatRevision`
 * from an insertion or deletion mark, or from a `revision` or `formatRevision` key of the kept run
 * properties (the `runProperties` mark, or an atom's `format` attribute), and from nothing else. A
 * pass that reads only revisions (the review display, the change list) can skip the node when none of
 * those is there. Most kept run properties (caps, spacing, hidden text) are not revisions.
 */
export function mayCarryRevision(node: ProseMirrorNode): boolean {
	for (const mark of node.marks) {
		if (!REVISION_MARKS.has(mark.type.name)) continue;
		if (mark.type.name !== 'runProperties') return true;
		const props = mark.attrs.props as object | null;
		if (props && ('revision' in props || 'formatRevision' in props)) return true;
	}
	if (node.isText) return false;
	const format = node.attrs.format;
	return typeof format === 'string' && format.includes('evision');
}
