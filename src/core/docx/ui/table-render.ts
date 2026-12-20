import { automaticTextColor } from '../../color/contrast';
import { groupedBorderSides, type ParagraphBorderJoin } from '../paragraph-border-groups';
import { isPercentageShading, percentageShadingColor } from '../percentage-shading';
// Visual rendering helpers for table/cell borders, shading and layout.
// Direct margins, borders and shading are edited in the shared editor;
// inherited visual formatting is kept separate from direct document formatting.
interface BorderSide {
	style?: string;
	sizeEighthPoints?: number;
	color?: string;
	shadow?: boolean;
}
interface Borders {
	top?: BorderSide;
	bottom?: BorderSide;
	left?: BorderSide;
	right?: BorderSide;
	insideH?: BorderSide;
	insideV?: BorderSide;
}

const NONE_STYLES = new Set(['none', 'nil']);

/**
 * The color of automatic text on a shading in Draft view. Word draws it white on a dark fill (as
 * `automaticTextColor` measures it); on a light one the page's text color stays, so this is
 * undefined. Accepts `#RRGGBB` or `RRGGBB`.
 */
export function shadingTextColor(fill: unknown): string | undefined {
	if (typeof fill !== 'string' || !/^#?[0-9a-f]{6}$/i.test(fill)) return undefined;
	return automaticTextColor(fill) === '#ffffff' ? '#ffffff' : undefined;
}

function cssBorderStyle(style: string | undefined): string {
	if (!style || NONE_STYLES.has(style)) return 'none';
	if (style === 'double') return 'double';
	if (style.toLowerCase().includes('dot')) return 'dotted';
	if (style.toLowerCase().includes('dash')) return 'dashed';
	return 'solid';
}
export function cssBorderSide(side: BorderSide | undefined): string | null {
	if (!side || NONE_STYLES.has(side.style ?? '')) return null;
	const widthPx = side.sizeEighthPoints
		? Math.max(1, Math.round((side.sizeEighthPoints / 8) * (4 / 3)))
		: 1;
	const color = side.color ?? '#000000';
	return `${widthPx}px ${cssBorderStyle(side.style)} ${color}`;
}

export function parseBordersJson(value: unknown): Borders | undefined {
	if (typeof value !== 'string' || !value) return undefined;
	try {
		return JSON.parse(value) as Borders;
	} catch {
		return undefined;
	}
}

const twipsPx = (value: unknown): string | null =>
	Number.isSafeInteger(value) ? `${Number(value) / 15}px` : null;

export function tableStyle(attrs: Record<string, unknown>): string {
	const borders = parseBordersJson(attrs.borders);
	// The table's own alignment and indent win; its style's apply when it sets none.
	const alignment = attrs.alignment ?? attrs.styleAlignment;
	const indent = attrs.indentTwips ?? attrs.styleIndentTwips;
	const margins = marginValues(attrs.cellMargins);
	const declarations = [
		'border-collapse:collapse',
		twipsPx(attrs.widthTwips) && `width:${twipsPx(attrs.widthTwips)}`,
		typeof attrs.widthPercent === 'number' &&
			Number.isFinite(attrs.widthPercent) &&
			`width:${attrs.widthPercent * 100}%`,
		attrs.tableLayout === 'fixed' && 'table-layout:fixed',
		attrs.tableLayout === 'autofit' && 'table-layout:auto',
		attrs.tableLayout === 'autofit' &&
			attrs.widthPercent === null &&
			attrs.widthTwips === null &&
			'width:max-content;max-width:100%',
		alignment === 'center' && 'margin-left:auto;margin-right:auto',
		alignment === 'right' && 'margin-left:auto',
		twipsPx(indent) &&
			alignment !== 'center' &&
			alignment !== 'right' &&
			`margin-left:${twipsPx(indent)}`,
		// Cells without their own resolved borders (e.g. a table inserted in the editor) draw the
		// table's inside line; tables with no border information fall back to dashed gridlines.
		borders && `--dve-cell-border:${cssBorderSide(borders.insideH ?? borders.top) ?? 'none'}`,
		// Cells without their own margins use the table's (`w:tblCellMar`).
		...(['top', 'right', 'bottom', 'left'] as const).map(
			(side) => `--dve-cell-padding-${side}:${margins[side] ?? DEFAULT_CELL_MARGINS[side] / 15}px`,
		),
	].filter(Boolean);
	return declarations.join(';');
}

/**
 * The table grid's column widths in CSS pixels (`w:tblGrid`, as JSON in `attrs.grid`), when it
 * has one positive width per column. Word sizes columns from the grid; a cell's own preferred
 * width (`w:tcW`) can be stale (some generators write the table width on every cell), so a view
 * that set columns from the cells could draw the table wider than the page.
 */
export function tableGridColumns(
	attrs: Record<string, unknown>,
	columnCount: number,
): number[] | null {
	const source = attrs.layoutGrid || attrs.grid;
	if (typeof source !== 'string' || !source) return null;
	let grid: unknown;
	try {
		grid = JSON.parse(source);
	} catch {
		return null;
	}
	if (
		!Array.isArray(grid) ||
		grid.length !== columnCount ||
		!grid.every((width) => Number.isFinite(width) && width > 0)
	)
		return null;
	return grid.map((width: number) => width / 15);
}

/** Word's default cell margins: none above/below, 0.075" (108 twips) left and right. */
const DEFAULT_CELL_MARGINS = { top: 0, bottom: 0, left: 108, right: 108 };

function marginValues(value: unknown): Partial<typeof DEFAULT_CELL_MARGINS> {
	let margins: Partial<typeof DEFAULT_CELL_MARGINS> = {};
	if (typeof value === 'string')
		try {
			margins = JSON.parse(value) as Partial<typeof DEFAULT_CELL_MARGINS>;
		} catch {
			margins = {};
		}
	return Object.fromEntries(
		Object.entries(margins).map(([key, twips]) => [key, Number(twips) / 15]),
	);
}

/** A margins JSON attribute as an object, or an empty one. */
function marginTwips(value: unknown): Record<string, unknown> {
	if (typeof value !== 'string' || !value) return {};
	try {
		const parsed: unknown = JSON.parse(value);
		return parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>) : {};
	} catch {
		return {};
	}
}

function cellPadding(value: unknown): string {
	const margins = marginValues(value);
	return `padding:${(['top', 'right', 'bottom', 'left'] as const)
		.map((side) =>
			margins[side] === undefined
				? `var(--dve-cell-padding-${side}, ${DEFAULT_CELL_MARGINS[side] / 15}px)`
				: `${margins[side]}px`,
		)
		.join(' ')}`;
}

export function tableCellStyle(attrs: Record<string, unknown>): string {
	const borders = parseBordersJson(attrs.borders);
	const shadow = borders && borderShadowCss(borders);
	// Word aligns cell content to the top unless `w:vAlign` says otherwise.
	const align = attrs.verticalAlign ?? attrs.styleVerticalAlign;
	const verticalAlign = align === 'center' ? 'middle' : align === 'bottom' ? 'bottom' : 'top';
	const declarations = [
		cellPadding(
			attrs.styleMargins
				? JSON.stringify({ ...marginTwips(attrs.styleMargins), ...marginTwips(attrs.margins) })
				: attrs.margins,
		),
		`vertical-align:${verticalAlign}`,
		shadow && `box-shadow:${shadow}`,
		twipsPx(attrs.widthTwips) && `width:${twipsPx(attrs.widthTwips)}`,
		// Draft's stylesheet keeps cells at least 44px wide (#322); a narrower preferred width wins,
		// or an auto-fit grid of narrow columns runs past the paper (#713).
		twipsPx(attrs.widthTwips) && `min-width:min(44px, ${twipsPx(attrs.widthTwips)})`,
		typeof attrs.shadingFill === 'string' && `background-color:${attrs.shadingFill}`,
		shadingTextColor(attrs.shadingFill) && `color:${shadingTextColor(attrs.shadingFill)}`,
		...(['top', 'bottom', 'left', 'right'] as const).map(
			(side) =>
				borders &&
				(cssBorderSide(borders[side])
					? `border-${side}:${cssBorderSide(borders[side])}`
					: `border-${side}-style:none`),
		),
	].filter(Boolean);
	return declarations.join(';');
}

/** Where a paragraph sits in its border group, and the spacing drawn inside the shared box. */
export interface ParagraphBoxGroup extends ParagraphBorderJoin {
	/** Paragraph spacing below the text that falls inside the group's box, in px. */
	readonly insideBelowPx?: number;
}

type ParagraphBorderLine = BorderSide & { spacePoints?: number };

const pointsPx = (points: number | undefined) => ((points ?? 0) * 4) / 3;
const linePx = (line: string) => Number.parseFloat(line);

/**
 * CSS for paragraph borders (`w:pBdr`) and shading: each side's line plus its `w:space` gap as
 * padding, so the text keeps its position and the border sits outside it as in Word. Paragraphs
 * of one border group (`group`, see `paragraphBorderJoins`) share one box: the joined edges lose
 * their line (or draw the `between` line), the spacing between them moves inside the box so the
 * sides and shading run through it, and a `w:shadow` falls along the group's right and bottom.
 */
export function paragraphBoxCss(
	borders: unknown,
	fill: unknown,
	pattern?: unknown,
	group?: ParagraphBoxGroup,
): string[] {
	const parsed = (typeof borders === 'string' ? parseBordersJson(borders) : borders) as
		| Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'between', ParagraphBorderLine>>
		| undefined;
	const between = cssBorderSide(parsed?.between) ? parsed?.between : undefined;
	const join = group ?? { joinPrevious: false, joinNext: false };
	const { top, bottom, left, right } = parsed ?? {};
	const sides = groupedBorderSides<ParagraphBorderLine>(
		{
			...(top ? { top } : {}),
			...(bottom ? { bottom } : {}),
			...(left ? { left } : {}),
			...(right ? { right } : {}),
		},
		between,
		join,
	);
	const padding = { top: 0, bottom: 0, left: 0, right: 0 };
	const css: string[] = [];
	for (const side of ['top', 'bottom', 'left', 'right'] as const) {
		const line = cssBorderSide(sides[side]);
		// The paragraph's own style may draw the side a group drops; a group overrides it.
		if (!line && group) css.push(`border-${side}:none`);
		if (!line) continue;
		css.push(`border-${side}:${line}`);
		padding[side] = pointsPx(sides[side]!.spacePoints);
	}
	// Word leaves the between line's `w:space` under the paragraph above it as well.
	if (join.joinNext && between) padding.bottom = pointsPx(between.spacePoints);
	padding.bottom += group?.insideBelowPx ?? 0;
	for (const side of ['top', 'bottom', 'left', 'right'] as const)
		if (padding[side] || group) css.push(`padding-${side}:${padding[side]}px`);
	const shadow = borderShadowCss(sides, join);
	if (shadow || group) css.push(`box-shadow:${shadow ?? 'none'}`);
	const shadingFill = percentageShadingColor(
		typeof fill === 'string' ? fill : undefined,
		isPercentageShading(pattern) ? pattern : undefined,
	);
	if (typeof shadingFill === 'string' && /^#?[0-9a-f]{6}$/i.test(shadingFill))
		css.push(`background-color:#${shadingFill.replace(/^#/, '')}`);
	const text = shadingTextColor(shadingFill);
	if (text) css.push(`color:${text}`);
	return css;
}

/**
 * `w:shadow` as box shadows: a strip as wide as the right line along the right edge of every
 * paragraph of the group, and one as high as the bottom line under the last, offset by its width.
 */
export function borderShadowCss(
	sides: Borders,
	join: ParagraphBorderJoin = { joinPrevious: false, joinNext: false },
): string | undefined {
	const strip = (side: 'right' | 'bottom') => {
		const line = sides[side]?.shadow ? cssBorderSide(sides[side]) : null;
		return line ? { width: linePx(line), color: line.split(' ').slice(2).join(' ') } : undefined;
	};
	const right = strip('right');
	const bottom = join.joinNext ? undefined : strip('bottom');
	// One offset copy of a lone box draws both strips, the right one starting below its top line.
	if (
		right &&
		bottom &&
		!join.joinPrevious &&
		right.width === bottom.width &&
		right.color === bottom.color
	)
		return `${right.width}px ${right.width}px 0 0 ${right.color}`;
	const shadows: string[] = [];
	if (right) shadows.push(`${right.width}px 0 0 0 ${right.color}`);
	if (bottom) shadows.push(`${right ? bottom.width : 0}px ${bottom.width}px 0 0 ${bottom.color}`);
	return shadows.length ? shadows.join(',') : undefined;
}
