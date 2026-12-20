import { imageContentType, isMetafilePicture } from '../drawingml/image-content-type';
import { MODEL3D_REL, MODEL3D_URI } from '../drawingml/model3d';
import { RELATIONSHIP_TYPES } from '../opc/index';
import { NS, first as firstChild } from '../xml/index';
import { parseCssDeclarations } from '../text/html-tokens';
import type { DrawingContext } from './drawing';
import type { InlineDrawingPayload, InlineImage } from './inline-model';
import { contentTypeForPart, resolveInternalTarget } from './package-parts';
import { vmlFloat, vmlLengthPx } from './vml-placement';
import { getR, getW, type XmlElement } from './xml';

export const VML_NS = 'urn:schemas-microsoft-com:vml';
export const OFFICE_VML_NS = 'urn:schemas-microsoft-com:office:office';

function partFor(
	context: DrawingContext,
	relId: string | undefined,
	relationshipType: string,
): string | undefined {
	const rel = relId && context.rels.get(relId);
	if (!rel || rel.mode === 'External' || rel.type !== relationshipType) return undefined;
	const part = resolveInternalTarget(rel.target);
	return context.mediaParts.has(part) ? part : undefined;
}

function previewFor(
	context: DrawingContext,
	relId: string | undefined,
	kind: 'model3d' | 'ole',
): Pick<InlineImage, 'relId' | 'partName' | 'contentType'> | undefined {
	const partName = partFor(context, relId, RELATIONSHIP_TYPES.image);
	if (!partName || !relId) return undefined;
	const contentType = contentTypeForPart(context.contentTypes, partName)?.toLowerCase();
	if (kind === 'ole' && isMetafilePicture(partName, contentType))
		return { relId, partName, contentType: contentType ?? imageContentType(partName) };
	if (!contentType || !/^image\/(png|jpeg|gif|bmp|webp)$/.test(contentType)) return undefined;
	return { relId, partName, contentType };
}

/** A model's renderer-supplied raster, which is also used by Word's compatibility picture. */
export function model3dDrawing(
	graphicData: XmlElement,
	context: DrawingContext,
): Pick<InlineImage, 'relId' | 'partName' | 'contentType' | 'payload' | 'unsupported'> {
	const model = firstChild(graphicData, 'model3d', MODEL3D_URI);
	const relId = getR(model, 'embed');
	const partName = partFor(context, relId, MODEL3D_REL);
	const raster = firstChild(model, 'raster', MODEL3D_URI);
	const blip = firstChild(raster, 'blip', MODEL3D_URI);
	const preview = previewFor(context, getR(blip, 'embed'), 'model3d');
	return {
		...(preview ?? {
			relId: relId ?? '',
			partName: '',
			contentType: 'application/octet-stream',
			unsupported: '3D Model',
		}),
		...(partName ? { payload: { kind: 'model3d', partName } } : {}),
	};
}

/**
 * An object's size on one axis: its shape's style length, in whatever unit the style gives (Word
 * writes points, other writers inches or millimetres), else the size Word saved in twips. A bare
 * number is a coordinate in the shape's own space, not a length, so it is not a size.
 */
function sizePx(style: string, axis: 'width' | 'height', twips: string | undefined): number {
	const value = parseCssDeclarations(style).get(axis)?.trim().toLowerCase();
	const fromStyle = value && /[a-z]$/.test(value) ? Math.round(vmlLengthPx(value)) : 0;
	if (fromStyle > 0) return fromStyle;
	const points = Number(twips) / 20;
	return Number.isFinite(points) && points > 0 ? Math.round((points * 96) / 72) : 96;
}

/** Read an OLE icon for display and preserve its source markup, without activating any object. */
export function parseOleDrawing(node: XmlElement, context: DrawingContext): InlineImage {
	const shape = firstChild(node, 'shape', VML_NS);
	const object = firstChild(node, 'OLEObject', OFFICE_VML_NS);
	const localRelId = getR(object, 'id');
	const partName = partFor(context, localRelId, RELATIONSHIP_TYPES.package);
	const progId = object?.getAttribute('ProgID');
	const payload: InlineDrawingPayload | undefined =
		partName && progId && object?.getAttribute('Type') === 'Embed'
			? { kind: 'officePackage', partName, progId }
			: undefined;
	const imagedata = firstChild(shape, 'imagedata', VML_NS);
	const preview = previewFor(context, getR(imagedata, 'id'), 'ole');
	const style = shape?.getAttribute('style') ?? '';
	const title = shape?.getAttribute('alt') || imagedata?.getAttributeNS(OFFICE_VML_NS, 'title');
	// An object whose VML shape is absolutely positioned floats like a VML picture (3185: the
	// emblem beside a header row's text does not make the row its own height in Word).
	const float = shape ? vmlFloat(shape, imagedata ?? undefined) : undefined;
	return {
		...(float && preview ? float : {}),
		...(preview ?? {
			relId: localRelId ?? '',
			partName: '',
			contentType: 'application/octet-stream',
		}),
		widthPx: sizePx(style, 'width', getW(node, 'dxaOrig')),
		heightPx: sizePx(style, 'height', getW(node, 'dyaOrig')),
		...(title ? { altText: title, title } : {}),
		...(preview ? {} : { unsupported: 'Embedded object' }),
		...(payload ? { payload } : {}),
		// Every object is marked, a legacy .bin one too (it has no payload).
		embeddedObject: true,
	};
}

export function isOleDrawing(node: XmlElement): boolean {
	return node.namespaceURI === NS.w && node.localName === 'object';
}
