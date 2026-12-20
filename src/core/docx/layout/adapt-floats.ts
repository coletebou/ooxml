import type { InlineImage, Paragraph, TextRun, ThemeCatalog } from '../index';
import type { InlineRevisionStyle } from '../review-colors';
import { EMU_PER_PIXEL, EMU_PER_POINT, TWIPS_PER_POINT } from '../../units/constants';
import { chartPaint } from './chart-paint-overlay';
import { inkPaint } from './ink-paint';
import { drawingPictureShadow } from '../shape-svg';
import { pictureLookPaint } from '../picture-frame-svg';
import { shapePaint } from './shape-paint';
import { smartArtPaint } from './smartart-paint';
import type { LayoutFloat } from './input';
import { reviewSourceLength } from './review-display';
import type { TextBoxLayouts } from './text-box-layout';
import type { TextMeasurer } from './measure';

const EMU_PER_TWIP = EMU_PER_POINT / TWIPS_PER_POINT;

function anchorOffsetPx(offsetPx: number, truncate: boolean | undefined): number {
	if (!truncate) return offsetPx;
	const emu = Math.round(offsetPx * EMU_PER_PIXEL);
	return (Math.trunc(emu / EMU_PER_TWIP) * EMU_PER_TWIP) / EMU_PER_PIXEL;
}

function floatArtwork(
	image: InlineImage,
	theme: ThemeCatalog | undefined,
	textBoxes: TextBoxLayouts | undefined,
	measurer: TextMeasurer | undefined,
	shortDateFormat: string | undefined,
): ReturnType<NonNullable<LayoutFloat['paintAtSize']>> {
	const shadow = drawingPictureShadow(image, theme);
	return {
		...(shadow ? { shadow } : {}),
		...pictureLookPaint(image, theme),
		...chartPaint(image, theme, textBoxes, shortDateFormat, measurer),
		...shapePaint(image, theme, textBoxes, undefined, shortDateFormat, measurer),
		...smartArtPaint(image, theme, textBoxes, shortDateFormat, measurer),
		...inkPaint(image),
	};
}

/**
 * Floating pictures, shapes and charts anchored in a paragraph, with their `wp:positionH`/
 * `wp:positionV` placement; with `textBoxes`, text boxes laid out by the page engine.
 * `pageInCells`: `layoutInCell="0"` puts an object anchored in a table cell on the page (before
 * compatibility mode 15; later modes lay every such object out in its cell). `hidden` runs (those
 * a review display mode or hidden text hides) have no float but still count in the source offsets, as
 * the laid-out lines count them, and keep their place in the float index. `reviewStyle` marks a
 * drawing inside a tracked change (All Markup).
 */
export function paragraphFloats(
	paragraph: Paragraph,
	theme?: ThemeCatalog,
	textBoxes?: TextBoxLayouts,
	pageInCells = false,
	hidden?: (run: TextRun) => boolean,
	measurer?: TextMeasurer,
	shortDateFormat?: string,
	reviewStyle?: (run: TextRun) => InlineRevisionStyle | undefined,
): LayoutFloat[] {
	const floats: LayoutFloat[] = [];
	let sourceOffset = 0;
	let count = 0;
	for (const run of paragraph.runs) {
		const image = run.image;
		const offset = sourceOffset;
		sourceOffset += reviewSourceLength(run);
		if (
			!image?.anchored ||
			image.watermark ||
			image.pictureWatermark ||
			(!image.partName &&
				!image.shape &&
				!image.chart &&
				!image.diagram &&
				!image.ink &&
				!image.legacyInk)
		)
			continue;
		// A hidden float takes its place in the index, which counts the floats in run order the way the
		// editor finds them, so the floats after it keep their own picture.
		const index = count++;
		if (hidden?.(run)) continue;
		const placement = image.placement;
		let relativeSize = placement?.relativeSize;
		const content = image.textBoxContent;
		if (relativeSize && content?.autofit === 'shape') {
			// Word's fit-shape-to-text mode supplies the dimension across the lines.
			const { width, height } = relativeSize;
			relativeSize =
				content.vertical && content.vertical !== 'horz' ? height && { height } : width && { width };
		}
		const paintAtSize =
			relativeSize && (image.shape || image.chart || image.effects || image.ink || image.legacyInk)
				? (widthPx: number, heightPx: number) =>
						floatArtwork(
							{ ...image, widthPx, heightPx },
							theme,
							textBoxes,
							measurer,
							shortDateFormat,
						)
				: undefined;
		floats.push({
			index,
			sourceOffset: offset,
			...(placement?.relativeHeight !== undefined
				? { relativeHeight: placement.relativeHeight }
				: {}),
			partName: image.partName,
			...(image.altText ? { altText: image.altText } : {}),
			...(image.transform ? { transform: image.transform } : {}),
			...(image.pictureFill ? { pictureFill: image.pictureFill } : {}),
			contentType: image.contentType,
			widthPx: image.widthPx,
			heightPx: image.heightPx,
			...floatArtwork(image, theme, textBoxes, measurer, shortDateFormat),
			...(relativeSize ? { relativeSize } : {}),
			...(paintAtSize ? { paintAtSize } : {}),
			...(placement?.relativeFrom ? { relativeFromH: placement.relativeFrom } : {}),
			...(placement?.align ? { alignH: placement.align } : {}),
			...(placement?.offsetXPx !== undefined
				? { offsetXPx: anchorOffsetPx(placement.offsetXPx, placement.truncateOffsetsToTwips) }
				: {}),
			...(placement?.relativeFromV ? { relativeFromV: placement.relativeFromV } : {}),
			...(placement?.offsetXPercent !== undefined
				? { offsetXPercent: placement.offsetXPercent }
				: {}),
			...(placement?.offsetYPercent !== undefined
				? { offsetYPercent: placement.offsetYPercent }
				: {}),
			...(placement?.wrapSidesPx ? { wrapSidesPx: placement.wrapSidesPx } : {}),
			...(placement?.wrapVerticalPx ? { wrapVerticalPx: placement.wrapVerticalPx } : {}),
			...(placement?.effectExtentPx ? { effectExtentPx: placement.effectExtentPx } : {}),
			...(placement?.alignToTwips ? { alignToTwips: true } : {}),
			...(placement?.truncateOffsetsToTwips && (placement.align || placement.alignV || relativeSize)
				? { offsetFromEffectBounds: true }
				: {}),
			...(placement?.wrapPolygon ? { wrapPolygon: placement.wrapPolygon } : {}),
			...(placement?.alignV ? { alignV: placement.alignV } : {}),
			...(placement?.offsetYPx !== undefined
				? { offsetYPx: anchorOffsetPx(placement.offsetYPx, placement.truncateOffsetsToTwips) }
				: {}),
			...(placement?.behindText ? { behindText: true } : {}),
			...(placement?.wrap ? { wrap: placement.wrap } : {}),
			...(placement?.wrapText ? { wrapText: placement.wrapText } : {}),
			...(pageInCells && placement?.layoutInCell === false ? { layoutInCell: false } : {}),
			...(placement?.allowOverlap === false ? { allowOverlap: false } : {}),
			...(() => {
				const style = reviewStyle?.(run);
				return style ? { reviewStyle: style } : {};
			})(),
		});
	}
	return floats;
}
export function floatsOf(
	paragraph: Paragraph,
	theme?: ThemeCatalog,
	textBoxes?: TextBoxLayouts,
	pageInCells = false,
	hidden?: (run: TextRun) => boolean,
	measurer?: TextMeasurer,
	shortDateFormat?: string,
	reviewStyle?: (run: TextRun) => InlineRevisionStyle | undefined,
): { floats?: LayoutFloat[] } {
	const floats = paragraphFloats(
		paragraph,
		theme,
		textBoxes,
		pageInCells,
		hidden,
		measurer,
		shortDateFormat,
		reviewStyle,
	);
	return floats.length ? { floats } : {};
}
