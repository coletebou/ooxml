import type { Node as ProseMirrorNode } from 'prosemirror-model';

/**
 * Whether an image node draws an object the editor keeps as read: a native 3D model or an embedded
 * OLE package (`payload`), or any embedded OLE object (`embeddedObject`, a legacy `.bin` one
 * included, which has no payload). The picture editor, picture formatting and cropping leave such a
 * node alone: the writer keeps the object's run as it was read, so a change to its picture would
 * not reach the file.
 */
export function isObjectDrawing(node: ProseMirrorNode | null | undefined): boolean {
	return Boolean(
		node && node.type.name === 'image' && (node.attrs.payload || node.attrs.embeddedObject),
	);
}
