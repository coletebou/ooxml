// Writes a paragraph mark's direct run formatting (`w:pPr/w:rPr`) into a paragraph's properties
// snapshot, so formatting applied across a paragraph's end reaches its mark as in Word.
import type { TextRun } from './model';
import { parsePropertiesSnapshot } from './revision-properties';
import { parseDirectRunProperties } from './run-properties';
import { orderParagraphProperties } from './tab-stops';
import { setRunProperties } from './write-run';
import { buildXml, children, first, makeW, parseXml, WORD_NS, type XmlElement } from './xml';

/** Run formatting to set on a paragraph mark; a key given as `undefined` is removed from it. */
export type ParagraphMarkFormattingPatch = { [K in keyof TextRun]?: TextRun[K] | undefined };

/** The direct run formatting of a paragraph mark, without the tracked-change markers it may hold. */
function markFormatting(pPr: XmlElement): Partial<TextRun> {
	const formatting: Partial<TextRun> = { ...parseDirectRunProperties(first(pPr, 'rPr')) };
	for (const key of Object.keys(formatting) as (keyof TextRun)[])
		if (formatting[key] === undefined) delete formatting[key];
	return formatting;
}

const sameValue = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

/**
 * `pPrXml` (a paragraph's `w:pPr` snapshot, or none) with `patch` applied to its paragraph mark's run
 * properties. The mark's revision markers and a tracked format change on it are kept. Returns `pPrXml`
 * itself when the patch changes nothing.
 */
export function withParagraphMarkFormatting(
	pPrXml: string | undefined,
	patch: ParagraphMarkFormattingPatch,
): string | undefined {
	const pPr = pPrXml
		? parsePropertiesSnapshot(pPrXml, 'pPr')
		: parseXml(`<w:pPr xmlns:w="${WORD_NS}"/>`).documentElement;
	const doc = pPr.ownerDocument;
	const base: TextRun = { text: '', ...markFormatting(pPr) };
	const next: TextRun = { ...base };
	const fields = next as unknown as Record<string, unknown>;
	for (const [key, value] of Object.entries(patch)) {
		if (key === 'text') continue;
		if (value === undefined) delete fields[key];
		else fields[key] = value;
	}
	const changed = Object.keys({ ...base, ...next }).some(
		(key) =>
			!sameValue(
				(base as unknown as Record<string, unknown>)[key],
				(next as unknown as Record<string, unknown>)[key],
			),
	);
	if (!changed) return pPrXml;
	// The run writer rewrites a run's own tracked format change; the mark's stays as it was.
	const run = makeW(doc, 'r');
	const props = first(pPr, 'rPr');
	const change = props ? first(props, 'rPrChange') : undefined;
	if (props) {
		pPr.removeChild(props);
		if (change) props.removeChild(change);
		run.appendChild(props);
	}
	setRunProperties(doc, run, next, base);
	let written = first(run, 'rPr');
	// A mark's revision markers come first in its w:rPr (CT_ParaRPr), before the formatting the writer orders.
	if (written)
		for (const local of ['moveTo', 'moveFrom', 'del', 'ins'])
			for (const marker of children(written, local))
				written.insertBefore(marker, written.firstChild);
	if (change) {
		written ??= makeW(doc, 'rPr');
		written.appendChild(change);
	}
	if (written) {
		pPr.appendChild(written);
		orderParagraphProperties(pPr);
	}
	return buildXml(pPr);
}
