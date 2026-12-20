import { pictureNeedsSvg, pictureSvg } from '../picture-view';
import type { DrawingFill, DrawingSvgShadow } from 'ooxml-core/drawingml';
import type { DocumentModel, TextBoxContent } from 'ooxml-core/docx';
import type { TextBoxLayout } from 'ooxml-core/docx/layout';
import { paintWordArtEffects, textBoxContentElement, wordArtWarpElement } from './story-render';
// Print Layout pictures: package media through `PictureUrl`, charts and shapes painted by the core
// (`LayoutObject.chart`) with a shape's text box paragraphs over it (the lines the page engine laid
// out, or the paragraphs flowed by CSS where it laid out none), and a placeholder box for anything
// that cannot be shown.

/** Draws a text box's laid-out lines over its shape, in the colour its runs take where they set none. */
export type TextBoxLayer = (layout: TextBoxLayout, color: string | undefined) => HTMLElement;

/** Resolves a package picture part to a displayable URL; undefined draws a placeholder box. */
export type PictureUrl = (partName: string, contentType: string) => string | undefined;

/**
 * Whether an SVG `href` / `xlink:href` may stay: an in-document fragment or an
 * embedded raster image. Anything else (a script URL, a remote resource) goes.
 */
function isSafeSvgHref(value: string): boolean {
	const trimmed = value.trim();
	return (
		trimmed.startsWith('#') || /^data:image\//iu.test(trimmed) || trimmed.startsWith(DOCX_PART_HREF)
	);
}

/**
 * Strips the active content from a chart SVG before it is imported into the
 * page: `<script>` and `<foreignObject>` elements, every `on*` event-handler
 * attribute, and `href` / `xlink:href` values other than fragments or
 * `data:image` URLs. Mirrors the rules of `src/core/docx/ui/chart-spec.ts`.
 */
export function sanitizeChartSvg(svg: Element): void {
	const elements = [svg, ...Array.from(svg.getElementsByTagName('*'))];
	for (const element of elements) {
		const name = element.localName.toLowerCase();
		if (name === 'script' || name === 'foreignobject') {
			element.remove();
			continue;
		}
		for (const attr of Array.from(element.attributes)) {
			const unsafeHref = attr.localName === 'href' && !isSafeSvgHref(attr.value);
			if (/^on/iu.test(attr.name) || unsafeHref) {
				element.removeAttribute(attr.name);
			}
		}
	}
}

/** A chart painted by the core (`LayoutObject.chart`), or its labelled frame. */
function chartElement(
	chart: {
		svg?: string;
		label: string;
		shape?: true;
		ink?: true;
	},
	pictureUrl?: PictureUrl,
): HTMLElement {
	const element = document.createElement('div');
	element.dataset.docxChart = chart.svg ? '1' : 'frame';
	// Ink, floating or in line with text, which the Draw tab's tools work on.
	if (chart.ink) element.dataset.ink = '';
	const svg = chart.svg
		? new DOMParser().parseFromString(chart.svg, 'image/svg+xml').documentElement
		: undefined;
	if (svg && svg.localName === 'svg') {
		sanitizeChartSvg(svg);
		// After sanitising: a grouped picture's own bytes, which the sanitiser does not know.
		resolvePictureParts(svg, pictureUrl);
		element.classList.add('dve-print-chart');
		// A shape's centred outline straddles its box, and it has no backdrop of
		// its own: the chart frame's clip halved the outline and its white fill
		// showed in the corners around a non-rectangular shape.
		if (chart.shape) element.classList.add('dve-print-shape');
		element.title = chart.label;
		element.append(document.importNode(svg, true));
	} else {
		element.classList.add('dve-print-picture-missing', 'dve-print-chart-frame');
		element.textContent = chart.label;
	}
	return element;
}

function pictureShadowCss(shadow: DrawingSvgShadow): string {
	const alpha = Math.round(Math.max(0, Math.min(1, shadow.opacity)) * 255)
		.toString(16)
		.padStart(2, '0');
	const color = shadow.color.startsWith('#') ? shadow.color : `#${shadow.color}`;
	return `drop-shadow(${shadow.dx}px ${shadow.dy}px ${shadow.blur / 2}px ${color}${alpha})`;
}

export function pictureElement(
	object: {
		altText?: string;
		transform?: import('ooxml-core/docx').DrawingTransform;
		pictureFill?: Extract<DrawingFill, { kind: 'picture' }>;
		shadow?: DrawingSvgShadow;
		/** The picture's frame (border, outline shape, effects) from the layout. */
		frameSvg?: string;
		picture3d?: import('ooxml-core/docx').InlineImage['picture3d'];
		partName: string;
		contentType: string;
		widthPx: number;
		heightPx: number;
		chart?: {
			svg?: string;
			label: string;
			shape?: true;
			textColor?: string;
			rotation?: number | undefined;
			ink?: true;
		};
		textBox?: TextBoxContent;
		textBoxLayout?: TextBoxLayout;
		inlineText?: TextBoxLayout;
		groupTextBoxes?: {
			xPx: number;
			yPx: number;
			widthPx: number;
			heightPx: number;
			textBox: TextBoxContent;
			layout: TextBoxLayout;
			textColor: string;
			rotation?: number;
		}[];
		noteSeparator?: 'separator' | 'continuationSeparator';
		rule?: { heightPx: number; color: string; fraction: number; shaded: boolean };
	},
	pictureUrl: PictureUrl | undefined,
	/** The document, whose styles a text box's paragraphs are drawn with. */
	model?: DocumentModel,
	/** Draws `textBoxLayout`; without it, or without a layout, the paragraphs are flowed by CSS. */
	textBoxLayer?: TextBoxLayer,
): HTMLElement {
	if (object.rule) {
		// A Word horizontal line: the rule sits 2.5 pt above the bottom of the room it is given.
		const box = document.createElement('div');
		box.className = 'dve-print-horizontal-rule';
		Object.assign(box.style, { position: 'absolute', width: `${object.widthPx}px` });
		box.style.height = `${object.heightPx}px`;
		const rule = document.createElement('span');
		Object.assign(rule.style, {
			position: 'absolute',
			left: '0',
			width: '100%',
			bottom: `${2.52 * (4 / 3)}px`,
			height: `${object.rule.heightPx}px`,
			background: object.rule.color,
			...(object.rule.shaded
				? { boxShadow: 'inset 0.32px 0.32px 0 #a0a0a0, inset -0.32px -0.32px 0 #e3e3e3' }
				: {}),
		});
		box.append(rule);
		return box;
	}
	if (object.noteSeparator) {
		const rule = document.createElement('span');
		rule.className = 'dve-print-note-rule';
		Object.assign(rule.style, {
			position: 'absolute',
			width: `${object.widthPx}px`,
			height: '1px',
			borderTop: '1px solid currentColor',
		});
		return rule;
	}
	if (object.inlineText && textBoxLayer) {
		const box = document.createElement('div');
		box.className = 'dve-print-picture';
		Object.assign(box.style, {
			position: 'absolute',
			width: object.widthPx + 'px',
			height: object.heightPx + 'px',
		});
		box.append(textBoxLayer(object.inlineText, undefined));
		return box;
	}
	if (object.chart) {
		const element = chartElement(object.chart, pictureUrl);
		if (object.altText) element.setAttribute('aria-label', object.altText);
		element.classList.add('dve-print-picture');
		element.style.position = 'absolute';
		element.style.width = `${object.widthPx}px`;
		element.style.height = `${object.heightPx}px`;
		if (object.chart.svg && object.chart.shape && object.textBox) {
			const warp = wordArtWarpElement(object.textBox, object.widthPx, object.heightPx);
			if (warp) {
				element.append(warp);
			} else if (object.textBoxLayout && textBoxLayer) {
				const layer = textBoxLayer(object.textBoxLayout, object.chart.textColor);
				// The shape's own rotation turns the text with the box, about the shape's centre.
				if (object.chart.rotation) {
					const { frame } = object.textBoxLayout;
					layer.style.transformOrigin = `${object.widthPx / 2 - frame.xPx}px ${object.heightPx / 2 - frame.yPx}px`;
					layer.style.transform = `rotate(${object.chart.rotation}deg)`;
				}
				paintWordArtEffects(layer, object.textBox);
				element.append(layer);
			} else {
				element.append(
					textBoxContentElement(object.textBox, model, object.chart.textColor, pictureUrl),
				);
			}
		}
		if (object.chart.svg && object.chart.shape && object.groupTextBoxes?.length && textBoxLayer) {
			for (const child of object.groupTextBoxes) {
				const layer = textBoxLayer(child.layout, child.textColor);
				layer.style.left = `${child.xPx + child.layout.frame.xPx}px`;
				layer.style.top = `${child.yPx + child.layout.frame.yPx}px`;
				if (child.rotation) {
					const { frame } = child.layout;
					layer.style.transformOrigin = `${child.widthPx / 2 - frame.xPx}px ${child.heightPx / 2 - frame.yPx}px`;
					layer.style.transform = `rotate(${child.rotation}deg)`;
				}
				element.append(layer);
			}
		}
		return element;
	}
	const url = object.partName ? pictureUrl?.(object.partName, object.contentType) : undefined;
	const framed =
		url && object.frameSvg
			? pictureFrameElement(
					document,
					object.frameSvg,
					PICTURE_FRAME_ID,
					object.pictureFill,
					url,
					object.widthPx,
					object.heightPx,
					object.picture3d,
				)
			: undefined;
	if (framed) {
		// The frame draws the picture's shadow with its other effects.
		const element = document.createElement('span');
		element.className = 'dve-print-picture';
		Object.assign(element.style, {
			position: 'absolute',
			width: `${object.widthPx}px`,
			height: `${object.heightPx}px`,
			transform: pictureTransformCss(object.transform),
		});
		if (object.altText) {
			element.setAttribute('role', 'img');
			element.setAttribute('aria-label', object.altText);
		}
		element.append(framed);
		return element;
	}
	const shadow = object.shadow;
	if (
		url &&
		(url.startsWith('blob:') || url.startsWith('data:')) &&
		shadow?.extent &&
		!shadow.blur &&
		!pictureNeedsSvg(object.pictureFill)
	) {
		const element = document.createElement('span');
		element.className = 'dve-print-picture';
		Object.assign(element.style, {
			position: 'absolute',
			width: `${object.widthPx}px`,
			height: `${object.heightPx}px`,
		});
		const mask = document.createElement('span');
		mask.setAttribute('aria-hidden', 'true');
		Object.assign(mask.style, {
			position: 'absolute',
			left: `${shadow.dx}px`,
			top: `${shadow.dy}px`,
			width: `${shadow.extent.widthPx}px`,
			height: `${shadow.extent.heightPx}px`,
			background: shadow.color.startsWith('#') ? shadow.color : `#${shadow.color}`,
			opacity: String(shadow.opacity),
			maskImage: `url(${JSON.stringify(url)})`,
			maskSize: '100% 100%',
			pointerEvents: 'none',
		});
		const picture = document.createElement('img');
		picture.src = url;
		picture.alt = object.altText ?? '';
		Object.assign(picture.style, { position: 'absolute', width: '100%', height: '100%' });
		element.append(mask, picture);
		return element;
	}
	if (url && object.pictureFill && pictureNeedsSvg(object.pictureFill)) {
		const element = document.createElement('span');
		element.className = 'dve-print-picture';
		element.style.position = 'absolute';
		// A cropped picture painted through an SVG pattern is snapped to whole pixels, as Word's raster
		// is; at fractional sizes its hairlines fall between pixels and print too light.
		const snapWidth = Math.max(1, Math.round(object.widthPx));
		const snapHeight = Math.max(1, Math.round(object.heightPx));
		element.style.width = `${snapWidth}px`;
		element.style.height = `${snapHeight}px`;
		if (object.altText) {
			element.setAttribute('role', 'img');
			element.setAttribute('aria-label', object.altText);
		}
		element.style.transform = pictureTransformCss(object.transform);
		if (shadow && !shadow.extent) element.style.filter = pictureShadowCss(shadow);
		element.append(pictureSvg(document, object.pictureFill, url, snapWidth, snapHeight));
		return element;
	}
	const element = document.createElement(url ? 'img' : 'div');
	if (url) {
		(element as HTMLImageElement).src = url;
		(element as HTMLImageElement).alt = object.altText ?? '';
	} else element.classList.add('dve-print-picture-missing');
	element.classList.add('dve-print-picture');
	element.style.position = 'absolute';
	element.style.width = `${object.widthPx}px`;
	element.style.height = `${object.heightPx}px`;
	element.style.transform = pictureTransformCss(object.transform);
	if (shadow && !shadow.extent) element.style.filter = pictureShadowCss(shadow);
	return element;
}
import { pictureTransformCss } from './picture-transform';
import { pictureFrameElement, resolvePictureParts } from './picture-frame';
import { DOCX_PART_HREF, PICTURE_FRAME_ID } from 'ooxml-core/docx';
