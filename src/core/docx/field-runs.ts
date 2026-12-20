// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Tags field result runs with their field code so renderers can recalculate display-only fields
// such as PAGE and NUMPAGES. The markers and field code are modeled as their own runs.
import type { TextRun } from './model';
import { getW, isElement, named, textContent, type XmlElement } from './xml';
import { parseFieldFlags } from './field-flags';
import { hasSpecialBreak, isCachedPageBreak } from './breaks';

const isInstruction = (element: XmlElement) =>
	named(element, 'instrText') || named(element, 'delInstrText');
const isLineBreak = (element: XmlElement) => named(element, 'br') && !hasSpecialBreak(element);
const isCarriageReturn = (element: XmlElement) =>
	named(element, 'cr') && !element.attributes.length;
/**
 * Run content the editor holds as text: in a result it is result text like a `w:t` (the
 * non-breaking hyphen of a caption number « 3‑7 »), as the editor marks it once its paragraph is
 * edited; left out, that edit rewrites the paragraph.
 */
const isResultCharacter = (element: XmlElement) =>
	named(element, 'noBreakHyphen') || named(element, 'softHyphen') || named(element, 'sym');

/** Word can pair carriage returns and text-wrapping breaks with instructions in one run. */
export function runFieldInstruction(content: readonly XmlElement[]): string | undefined {
	if (!content.some(isInstruction)) return undefined;
	let instruction = '';
	for (const child of content) {
		if (isInstruction(child)) instruction += textContent(child);
		else if (isCarriageReturn(child)) instruction += '\r';
		else if (isLineBreak(child)) instruction += '\n';
		else if (!named(child, 'rPr') && !isCachedPageBreak(child)) return undefined;
	}
	return instruction;
}

/** The field code's name (first word, upper case), e.g. `PAGE` for ` PAGE \* MERGEFORMAT `. */
export function fieldName(instr: string): string {
	return instr.trim().split(/\s+/)[0]?.toUpperCase() ?? '';
}

interface FieldResultInfo {
	field: NonNullable<TextRun['field']>;
	fieldFlags?: TextRun['fieldFlags'];
	insideCode: boolean;
}

export function applyFieldResult(run: TextRun, result: FieldResultInfo | undefined): TextRun {
	if (!result) return run;
	// A nested field can cache text in the enclosing instruction. The cache is not body text.
	if (result.insideCode && run.fieldCode === undefined && !run.fieldChar && !run.image) {
		run.fieldCode = run.text;
		run.text = '';
	} else {
		run.field = { ...result.field };
		if (result.fieldFlags) run.fieldFlags = { ...result.fieldFlags };
	}
	return run;
}

/**
 * Follows `w:fldChar` begin/separate/end markers across runs. Runs between `separate` and
 * `end` receive the innermost field's cached-result metadata. Share a tracker within one story.
 * `owners` receives, for each run of a complex field (markers, instruction, result), the `begin`
 * run of the innermost field it belongs to.
 */
export function createFieldTracker(owners?: FieldOwners) {
	const stack: {
		instr: string;
		inResult: boolean;
		insideCode: boolean;
		locked?: boolean;
		begin: XmlElement;
	}[] = [];
	return (element: XmlElement): FieldResultInfo | undefined => {
		const children = Array.from(element.childNodes).filter(isElement);
		const open = stack.at(-1);
		if (open && !open.inResult) {
			const instruction = runFieldInstruction(children);
			if (instruction !== undefined) {
				open.instr += instruction;
				owners?.set(element, open.begin);
				return undefined;
			}
		}
		let result: FieldResultInfo | undefined;
		let owner: XmlElement | undefined;
		for (const child of children) {
			if (named(child, 'fldChar')) {
				const type = getW(child, 'fldCharType');
				if (type === 'begin') {
					const locked = parseFieldFlags(child)?.locked;
					const parent = stack.at(-1);
					stack.push({
						instr: '',
						inResult: false,
						insideCode: Boolean(parent && (parent.insideCode || !parent.inResult)),
						...(locked !== undefined && { locked }),
						begin: element,
					});
					owner ??= element;
				} else if (type === 'separate') {
					const top = stack.at(-1);
					if (top) top.inResult = true;
				} else if (type === 'end') owner ??= stack.pop()?.begin;
			} else {
				const top = stack.at(-1);
				if (isInstruction(child) && top && !top.inResult) top.instr += textContent(child);
				else if (
					top?.inResult &&
					(named(child, 't') ||
						named(child, 'delText') ||
						isResultCharacter(child) ||
						isLineBreak(child) ||
						isCarriageReturn(child))
				) {
					const instr = top.instr.trim();
					// A field without a code still marks its cached text, which Word does not show.
					result =
						instr || !top.insideCode
							? {
									field: { instr },
									insideCode: top.insideCode,
									// The cache mirrors the marker's lock state for recalculation.
									...(top.locked !== undefined && { fieldFlags: { locked: top.locked } }),
								}
							: undefined;
				}
			}
		}
		owner ??= open?.begin;
		if (owner) owners?.set(element, owner);
		return result;
	};
}

/** The `begin` run of the complex field each run belongs to (`createFieldTracker`). */
export type FieldOwners = WeakMap<XmlElement, XmlElement>;

/** One story's complex fields: the result metadata and the owning field of each run. */
export interface FieldResultMetadata {
	results: WeakMap<XmlElement, FieldResultInfo>;
	owners: FieldOwners;
	/** The model id given to each field, by its `begin` run, as the parser numbers them. */
	ids: WeakMap<XmlElement, string>;
}

/**
 * Scan one story in XML order, including read-only nested table content that the model omits.
 * Runs are terminal so drawing/textbox stories cannot affect this story's stack. Simple fields
 * own their cached content and cannot modify an enclosing complex field's tracking state.
 */
export function storyFieldResults(container: XmlElement): FieldResultMetadata {
	const metadata: FieldResultMetadata = {
		results: new WeakMap(),
		owners: new WeakMap(),
		ids: new WeakMap(),
	};
	const trackField = createFieldTracker(metadata.owners);
	const visit = (element: XmlElement) => {
		// A text box's own story is scanned when it is parsed as the container.
		if (named(element, 'fldSimple') || (element !== container && named(element, 'txbxContent')))
			return;
		if (named(element, 'r')) {
			const result = trackField(element);
			if (result) metadata.results.set(element, result);
			return;
		}
		for (const child of Array.from(element.childNodes)) if (isElement(child)) visit(child);
	};
	visit(container);
	return metadata;
}

/**
 * Whether `run` carries on the result of the same field as `previous`, the run before it, so a
 * recalculated value shows once, in the result's first run. A complex field's result runs sit
 * together between its `separate` and `end` marker runs, so another field's result never follows
 * one without a marker run in between; a simple field's result runs share their `fieldInstanceId`.
 * A run of another tracked-change kind (a deleted run before an inserted one) is not a
 * continuation: the review mode shows one of them, and that one must keep the value.
 */
export function continuesFieldResult(previous: TextRun | undefined, run: TextRun): boolean {
	if (!previous?.field || !run.field || previous.field.instr !== run.field.instr) return false;
	if ((previous.revision?.kind ?? null) !== (run.revision?.kind ?? null)) return false;
	// Every result run of one field carries that field's flags (a locked field's lock).
	if (
		previous.fieldFlags?.locked !== run.fieldFlags?.locked ||
		previous.fieldFlags?.dirty !== run.fieldFlags?.dirty
	)
		return false;
	if (run.field.simple || previous.field.simple)
		return run.fieldInstanceId !== undefined && run.fieldInstanceId === previous.fieldInstanceId;
	return true;
}
