// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Draws a shape as SVG from its preset geometry (the shared DrawingML geometry tables), fill and
// outline, with its text centred inside. The editor, Print Layout and tests all use this one drawing.
import {
	resolveThemeEffectStyle,
	resolveThemeFillStyle,
	resolveThemeLineStyle,
} from '../drawingml/format-scheme';
import {
	drawingColorCss,
	resolveDrawingColor,
	resolveDrawingOuterShadow,
	parseCustomGeometry,
	drawingPathData,
} from '../drawingml/index';
import type { DrawingColor, DrawingFill, DrawingLine, DrawingSvgShadow } from '../drawingml/index';
import { evaluatePresetShape, lookupPresetShape } from '../geometry/preset-shape-evaluator';
import { normalizeHexColor } from '../color/color-primitives';
import { automaticTextColor } from '../color/contrast';
import { appendDocxGroupedChart } from './chart-engine';
import { diagramColorTheme } from './diagram-theme';
import {
	DEFAULT_SHAPE_FILL,
	DEFAULT_SHAPE_LINE,
	DEFAULT_SHAPE_LINE_EMU,
	isLinePreset,
	type ShapeSpec,
} from './shape-model';
import { appendGroupPicture } from './group-picture-svg';
import type { ThemeCatalog } from './theme-model';
import type { InlineImage } from './inline-model';
import { capCompensatedDashArray, dashPatternUnits } from '../drawingml/dash-pattern';
import { appendSvg, createSvg, setSvgAttributes } from '../drawingml/svg-elements';
import { appendShapeEffectFilter } from '../drawingml/shape-effect-filter';
import { appendShapeReflection } from '../drawingml/shape-reflection';
import { resolveChartGradient } from '../drawingml/gradient-definition';
import { shapeGradient } from '../drawingml/svg-shape-gradient';
import { buildXml, parseXml, type XmlElement } from '../xml/index';
import { wordShapeExtentPx } from './drawing-units';
import { EMU_PER_PIXEL } from './units';
import type { TextMeasurer } from './layout/measure';

const round = (value: number) => Math.round(value * 100) / 100;

/** A colour as CSS, resolved through the document theme. */
export function shapeColorCss(color: DrawingColor, theme?: ThemeCatalog): string | undefined {
	return drawingColorCss(resolveDrawingColor(color, diagramColorTheme(theme)));
}

/** The paint of an outline: its solid colour, none, or the default style's darker accent. */
function linePaint(fill: DrawingFill | undefined, theme?: ThemeCatalog): string {
	if (fill?.kind === 'none') return 'none';
	if (fill?.kind === 'solid') return shapeColorCss(fill.color, theme) ?? DEFAULT_SHAPE_LINE;
	return DEFAULT_SHAPE_LINE;
}

/** Flat fallback for text contrast and shapes without drawable area. */
function fillPaint(fill: DrawingFill | undefined, theme?: ThemeCatalog): string {
	if (!fill) return DEFAULT_SHAPE_FILL;
	if (fill.kind === 'none') return 'none';
	if (fill.kind === 'solid') return shapeColorCss(fill.color, theme) ?? DEFAULT_SHAPE_FILL;
	if (fill.kind === 'gradient' && fill.stops[0])
		return shapeColorCss(fill.stops[0].color, theme) ?? DEFAULT_SHAPE_FILL;
	return DEFAULT_SHAPE_FILL;
}

export interface ShapeAppearance {
	fill: string;
	stroke: string;
	strokeWidthPx: number;
	strokeJoin: 'round' | 'bevel' | 'miter';
	dash?: string;
	lineCap?: 'round' | 'square';
}

// Word's defaults depend on the preset, even when the shapes share the same theme line.
const ROUND_OUTLINE_PRESETS = new Set(['rect', 'ellipse', 'rtTriangle']);

/** Resolves `spPr` fill, falling back to `wps:style/a:fillRef` through the theme format scheme (#585). */
function resolvedShapeFill(spec: ShapeSpec, theme?: ThemeCatalog): DrawingFill | undefined {
	if (spec.fill) return spec.fill;
	if (!spec.fillRef) return undefined;
	if (theme?.formatScheme) {
		const themed = resolveThemeFillStyle(
			theme.formatScheme,
			spec.fillRef.index,
			spec.fillRef.color,
		);
		if (themed) return themed;
	}
	return spec.fillRef.color ? { kind: 'solid', color: spec.fillRef.color } : undefined;
}

function resolvedShapeLine(spec: ShapeSpec, theme?: ThemeCatalog): DrawingLine | undefined {
	const ref = spec.lineRef;
	if (!ref) return spec.line;
	const themed =
		theme?.formatScheme && resolveThemeLineStyle(theme.formatScheme, ref.index, ref.color);
	const fallback = ref.color ? { fill: { kind: 'solid' as const, color: ref.color } } : undefined;
	return { ...(themed ?? fallback), ...spec.line };
}

export function shapeUsesGradient(spec: ShapeSpec, theme?: ThemeCatalog): boolean {
	return (
		resolvedShapeFill(spec, theme)?.kind === 'gradient' ||
		resolvedShapeLine(spec, theme)?.fill?.kind === 'gradient'
	);
}

/** The paint a shape ends up with, with Word's default style behind whatever the shape sets. */
export function shapeAppearance(spec: ShapeSpec, theme?: ThemeCatalog): ShapeAppearance {
	const line = resolvedShapeLine(spec, theme);
	const strokeWidthPx = (line?.widthEmu ?? DEFAULT_SHAPE_LINE_EMU) / EMU_PER_PIXEL;
	const dashUnits = dashPatternUnits(line?.dash);
	const lineCap = line?.cap === 'rnd' ? 'round' : line?.cap === 'sq' ? 'square' : undefined;
	return {
		fill: isLinePreset(spec.preset) ? 'none' : fillPaint(resolvedShapeFill(spec, theme), theme),
		stroke: linePaint(line?.fill, theme),
		strokeWidthPx,
		strokeJoin: spec.vmlPaths
			? 'round'
			: (line?.join?.kind ?? (ROUND_OUTLINE_PRESETS.has(spec.preset) ? 'round' : 'miter')),
		...(lineCap ? { lineCap } : {}),
		...(dashUnits
			? {
					dash: capCompensatedDashArray(
						dashUnits,
						strokeWidthPx,
						lineCap === 'round' ? 'rnd' : undefined,
					),
				}
			: {}),
	};
}

/** Word's automatic text colour on a shape's fill. */
export const shapeTextColor = (fill: string): string =>
	(automaticTextColor(fill) ?? '#000000').toUpperCase();

/**
 * The colour of a shape's text where its runs set none: the `wps:style` font reference colour as
 * Word draws it, or the automatic text colour where the style has no font reference.
 */
export function shapeDefaultTextColor(spec: ShapeSpec, theme?: ThemeCatalog): string {
	const font = spec.fontColor && shapeColorCss(spec.fontColor, theme);
	return font && /^#[0-9a-f]{6}$/i.test(font)
		? font
		: shapeTextColor(fillPaint(resolvedShapeFill(spec, theme), theme));
}

const FONT_PX = 14.67;

/** Breaks `lines` to fit `widthPx` with an average-width estimate (no measuring in the core). */
export function wrapShapeText(
	lines: readonly string[],
	widthPx: number,
	fontPx = FONT_PX,
): string[] {
	const perLine = Math.max(1, Math.floor(widthPx / (fontPx * 0.52)));
	return lines.flatMap((line) => {
		if (line.length <= perLine) return [line];
		const out: string[] = [];
		let current = '';
		for (const word of line.split(/\s+/)) {
			if (current && current.length + 1 + word.length > perLine) {
				out.push(current);
				current = word;
			} else current = current ? `${current} ${word}` : word;
		}
		return [...out, current];
	});
}

/** Resolves a picture shadow for Print Layout and PDF export. */
export function drawingPictureShadow(
	image: InlineImage,
	theme?: ThemeCatalog,
): DrawingSvgShadow | undefined {
	const effect = image.effects?.effects.find((effect) => effect.kind === 'outerShadow');
	if (!effect) return undefined;
	// Skewed shadows and the placement of scaled shadows on rotated or flipped pictures are separate effects.
	const { transform } = image;
	const rectangle =
		image.partName && !transform?.rotation && !transform?.flipH && !transform?.flipV
			? image
			: undefined;
	return resolveDrawingOuterShadow(effect, diagramColorTheme(theme), rectangle);
}

/** Room around a zero-extent shape for its blurred shadow or glow, in pixels. */
const EFFECT_PAD = 200;

/** The preset's geometry at its true size, or at a pixel minimum when a zero extent breaks it. */
function presetGeometry(spec: ShapeSpec, w: number, h: number) {
	if (spec.preset === 'roundRect') {
		// Word takes this outline's extent in whole twips before evaluating its corner guides.
		w = wordShapeExtentPx(w);
		h = wordShapeExtentPx(h);
	}
	const exact = evaluatePresetShape(spec.preset, w, h, spec.adjustments);
	if (!exact || (w >= 1 && h >= 1)) return exact;
	const sound = exact.paths.every((path) => !/NaN|Infinity/.test(path.d));
	return sound
		? exact
		: evaluatePresetShape(spec.preset, Math.max(1, w), Math.max(1, h), spec.adjustments);
}

function appendShapeContent(
	parent: ReturnType<typeof createSvg>,
	spec: ShapeSpec,
	w: number,
	h: number,
	theme: ThemeCatalog | undefined,
	defs: ReturnType<typeof createSvg>,
	idPrefix: string,
	shortDateFormat?: string,
	chartMeasurer?: TextMeasurer,
	grouped = false,
): boolean {
	if (spec.groupChildren?.length) {
		const extent = spec.groupExtent ?? { xPx: 0, yPx: 0, widthPx: w, heightPx: h };
		// Map coordinates into the output space before painting physical strokes and text.
		const sx = extent.widthPx > 0 ? w / extent.widthPx : 1;
		const sy = extent.heightPx > 0 ? h / extent.heightPx : 1;
		const transform = [
			spec.rotation ? `rotate(${Number(spec.rotation)} ${round(w / 2)} ${round(h / 2)})` : '',
			spec.flipH || spec.flipV
				? `translate(${spec.flipH ? w : 0} ${spec.flipV ? h : 0}) scale(${spec.flipH ? -1 : 1} ${spec.flipV ? -1 : 1})`
				: '',
		]
			.filter(Boolean)
			.join(' ');
		const group = appendSvg(parent, 'g', transform ? { transform } : {});
		spec.groupChildren.forEach((child, index) => {
			const x = (child.xPx - extent.xPx) * sx;
			const y = (child.yPx - extent.yPx) * sy;
			const childGroup = appendSvg(group, 'g', {
				transform: `translate(${round(x)} ${round(y)})`,
				...(spec.groupExtent ? { 'data-word-translation': `translate(${x} ${y})` } : {}),
			});
			const width = Math.max(0.01, child.widthPx * sx);
			const height = Math.max(0.01, child.heightPx * sy);
			const childPrefix = `${idPrefix}-${index}`;
			if (child.chart)
				appendDocxGroupedChart(
					childGroup,
					child.chart,
					width,
					height,
					theme,
					child.altText,
					childPrefix,
					shortDateFormat,
					chartMeasurer,
				);
			else if (child.picture)
				appendGroupPicture(childGroup, child.picture, width, height, defs, childPrefix, theme);
			else
				appendShapeContent(
					childGroup,
					child.shape,
					width,
					height,
					theme,
					defs,
					childPrefix,
					shortDateFormat,
					chartMeasurer,
					!!spec.groupExtent,
				);
		});
		return true;
	}
	const customPaths =
		spec.vmlPaths ??
		(spec.customGeometryXml
			? parseCustomGeometry(
					parseXml(spec.customGeometryXml).documentElement,
					w * EMU_PER_PIXEL,
					h * EMU_PER_PIXEL,
				)
			: undefined);
	const geometry = customPaths
		? {
				paths: customPaths.map((path) => ({
					d: drawingPathData(path, w, h),
					fill: path.fill,
					stroke: path.stroke,
				})),
				fillNone: false,
				textRect: undefined,
			}
		: lookupPresetShape(spec.preset)
			? presetGeometry(spec, w, h)
			: undefined;
	if (!geometry) return false;
	const transform = [
		spec.rotation ? `rotate(${Number(spec.rotation)} ${round(w / 2)} ${round(h / 2)})` : '',
		spec.flipH || spec.flipV
			? `translate(${spec.flipH ? w : 0} ${spec.flipV ? h : 0}) scale(${spec.flipH ? -1 : 1} ${spec.flipV ? -1 : 1})`
			: '',
	]
		.filter(Boolean)
		.join(' ');
	const effects =
		spec.effects ??
		(spec.effectRef &&
			theme?.formatScheme &&
			resolveThemeEffectStyle(theme.formatScheme, spec.effectRef.index, spec.effectRef.color));
	const filterId = `${idPrefix}-shadow`;
	const hasEffects =
		effects && appendShapeEffectFilter(defs, filterId, effects, diagramColorTheme(theme));
	if (hasEffects && (w < 1 || h < 1)) {
		// A level line has an empty bounding box, so its filter region is set in user space.
		const filter = [...defs.childNodes].find(
			(node) => (node as XmlElement).getAttribute?.('id') === filterId,
		) as XmlElement | undefined;
		if (filter)
			setSvgAttributes(filter, {
				filterUnits: 'userSpaceOnUse',
				x: -EFFECT_PAD,
				y: -EFFECT_PAD,
				width: round(w + 2 * EFFECT_PAD),
				height: round(h + 2 * EFFECT_PAD),
			});
	}
	// An outer shadow with `rotWithShape="0"` (SmartArt's own) keeps its direction on the page, so
	// the filter lies outside the rotation and flip, as in Word.
	const fixedShadow =
		!!hasEffects &&
		!!transform &&
		w >= 1 &&
		h >= 1 &&
		!!effects?.effects.some(
			(effect) => effect.kind === 'outerShadow' && effect.rotateWithShape === false,
		);
	const shadowHost = fixedShadow ? appendSvg(parent, 'g', { filter: `url(#${filterId})` }) : parent;
	const placement = transform ? appendSvg(shadowHost, 'g', { transform }) : shadowHost;
	const group = appendSvg(
		placement,
		'g',
		hasEffects && !fixedShadow ? { filter: `url(#${filterId})` } : {},
	);
	const look = shapeAppearance(spec, theme);
	const gradient = (fill: DrawingFill | undefined, outline: boolean) => {
		if (fill?.kind !== 'gradient') return;
		const palette = diagramColorTheme(theme);
		return shapeGradient(
			defs,
			`${idPrefix}-${outline ? 'outline' : 'fill'}`,
			resolveChartGradient(fill, (color) => resolveDrawingColor(color, palette)),
			{ width: w, height: h, ...(spec.preset === 'rect' && { shape: 'rect' as const }) },
			outline,
		);
	};
	const field = look.fill !== 'none' ? gradient(resolvedShapeFill(spec, theme), false) : undefined;
	const outline = gradient(resolvedShapeLine(spec, theme)?.fill, true);
	for (const path of geometry.paths) {
		const rectangle = spec.preset === 'rect' && !customPaths && w >= 1 && h >= 1;
		const groupedRectangle = grouped && rectangle;
		const filled = !geometry.fillNone && path.fill !== 'none';
		if (filled) field?.clip?.(group, path.d, !!spec.vmlPaths);
		appendSvg(group, groupedRectangle ? 'rect' : 'path', {
			...(groupedRectangle ? { width: w, height: h } : { d: path.d }),
			...(rectangle && !grouped && !field && !outline && { 'data-word-rectangle': `${w} ${h}` }),
			fill: filled ? (field?.paint ?? look.fill) : 'none',
			stroke: path.stroke === false ? 'none' : (outline?.paint ?? look.stroke),
			'stroke-width': look.strokeWidthPx,
			'stroke-linejoin': look.strokeJoin,
			...(spec.vmlPaths
				? { 'fill-rule': 'evenodd', 'stroke-linecap': 'round' }
				: look.lineCap
					? { 'stroke-linecap': look.lineCap }
					: {}),
			...(look.dash ? { 'stroke-dasharray': look.dash } : {}),
		});
	}
	const textRect = geometry.textRect ?? { l: 0, t: 0, r: w, b: h };
	const fontPx = spec.groupTextSizePt ? (spec.groupTextSizePt * 4) / 3 : FONT_PX;
	const lines = spec.text?.some(Boolean)
		? wrapShapeText(spec.text, textRect.r - textRect.l - 14, fontPx)
		: [];
	if (lines.length) {
		const text = appendSvg(group, 'text', {
			'font-family': 'Calibri,Arial,sans-serif',
			'font-size': fontPx,
			fill: normalizeHexColor(spec.textColor, shapeDefaultTextColor(spec, theme)),
			'text-anchor': 'middle',
			'dominant-baseline': 'central',
		});
		const lineHeight = fontPx * 1.2;
		const first = (textRect.t + textRect.b) / 2 - ((lines.length - 1) * lineHeight) / 2;
		lines.forEach((line, index) => {
			appendSvg(text, 'tspan', {
				x: round((textRect.l + textRect.r) / 2),
				y: round(first + index * lineHeight),
			}).textContent = line;
		});
	}
	const reflection = effects?.effects.find((effect) => effect.kind === 'reflection');
	if (reflection) appendShapeReflection(defs, group, `${idPrefix}-reflection`, w, h, reflection);
	return true;
}

/** Standalone `<svg>` for the shape at the given size, or undefined for an unknown preset. */
export function shapeSvg(
	spec: ShapeSpec,
	widthPx: number,
	heightPx: number,
	theme?: ThemeCatalog,
	idPrefix = 'shape',
	shortDateFormat?: string,
	chartMeasurer?: TextMeasurer,
): string | undefined {
	// The drawing keeps its true extent (a line or connector may have none across it, and stays
	// level); only the svg box is at least a pixel.
	const w = Math.max(0, widthPx);
	const h = Math.max(0, heightPx);
	const svg = createSvg();
	setSvgAttributes(svg, {
		width: round(Math.max(1, w)),
		height: round(Math.max(1, h)),
		viewBox: `0 0 ${round(Math.max(1, w))} ${round(Math.max(1, h))}`,
		style: 'overflow:visible',
		role: 'img',
		'aria-label': spec.groupChildren?.length
			? 'Group'
			: lookupPresetShape(spec.preset)
				? spec.preset
				: 'Shape',
	});
	const defs = appendSvg(svg, 'defs');
	if (!appendShapeContent(svg, spec, w, h, theme, defs, idPrefix, shortDateFormat, chartMeasurer))
		return undefined;
	if (!defs.childNodes.length) svg.removeChild(defs);
	return buildXml(svg);
}

/**
 * A drawing's shape as SVG at the drawing's size. When the drawing carries its text box content as
 * paragraphs, the shape is drawn without its own centred text: the paragraphs are laid over it.
 */
export function drawingShapeSvg(
	image: Pick<InlineImage, 'shape' | 'textBoxContent' | 'widthPx' | 'heightPx'>,
	theme?: ThemeCatalog,
	idPrefix?: string,
	shortDateFormat?: string,
	chartMeasurer?: TextMeasurer,
): string | undefined {
	if (!image.shape) return undefined;
	const { text: _text, ...geometry } = image.shape;
	return shapeSvg(
		image.textBoxContent ? geometry : image.shape,
		image.widthPx,
		image.heightPx,
		theme,
		idPrefix,
		shortDateFormat,
		chartMeasurer,
	);
}
