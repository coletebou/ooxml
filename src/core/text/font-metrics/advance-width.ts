import {
	DESIGN_ASCENTS,
	DESIGN_LINE_HEIGHTS,
	NARROW_DESIGN_ADVANCES,
} from './design-advances-narrow';
import { DESIGN_ADVANCES } from './design-advances.generated';
import { POWERPOINT_DESIGN_ADVANCES } from './design-advances-powerpoint.generated';

const FIRST = 32;
const decoded = new Map<string, readonly number[]>();

function advances(family: string, bold: boolean): readonly number[] | undefined {
	const name = family.trim().toLowerCase();
	const key = `${name}|${bold ? 'b' : 'r'}`;
	const known = decoded.get(key);
	if (known) return known;
	// Visio's measurements first, then Arial Narrow's (kept apart from the generated table), then
	// the fonts measured through PowerPoint (cloud fonts, and the fonts PowerPoint draws with a
	// look-alike).
	const table = Object.hasOwn(DESIGN_ADVANCES, name)
		? DESIGN_ADVANCES[name]
		: Object.hasOwn(NARROW_DESIGN_ADVANCES, name)
			? NARROW_DESIGN_ADVANCES[name]
			: Object.hasOwn(POWERPOINT_DESIGN_ADVANCES, name)
				? POWERPOINT_DESIGN_ADVANCES[name]
				: undefined;
	if (!table) return undefined;
	const values = (bold ? table.bold : table.regular).split(' ').map(Number);
	decoded.set(key, values);
	return values;
}

/** Whether `family` has measured design advances (regular and bold upright faces). */
export const hasDesignAdvances = (family: string): boolean => !!advances(family, false);

/**
 * The unhinted, unkerned width of `text` in em (multiply by the font size) from the font's own
 * advance widths. `undefined` when the family was not measured or a character is outside
 * printable ASCII: a caller that needs a width it can rely on must not get a guess.
 */
export function designTextWidthEm(text: string, family: string, bold = false): number | undefined {
	const table = advances(family, bold);
	if (!table) return undefined;
	let units = 0;
	for (let index = 0; index < text.length; ++index) {
		const advance = table[text.charCodeAt(index) - FIRST];
		if (advance === undefined || Number.isNaN(advance)) return undefined;
		units += advance;
	}
	return units / 1000;
}

/**
 * A family's single line height (ascent + descent + line gap) in em, from the font's own metrics,
 * where the face a browser falls back to would measure it wrong. `undefined` for every other
 * family: the browser's measurement stands.
 */
export function designLineHeightEm(family: string): number | undefined {
	const name = family.trim().toLowerCase();
	return Object.hasOwn(DESIGN_LINE_HEIGHTS, name) ? DESIGN_LINE_HEIGHTS[name] : undefined;
}

/**
 * A family's ascent in em, from the font's own metrics, where the face a browser falls back to
 * would place it wrong; `undefined` for every other family.
 */
export function designAscentEm(family: string): number | undefined {
	const name = family.trim().toLowerCase();
	return Object.hasOwn(DESIGN_ASCENTS, name) ? DESIGN_ASCENTS[name] : undefined;
}
