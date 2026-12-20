/**
 * Whether a paragraph's properties name nothing but its style and the formatting of its own mark. Such a
 * mark gives a vertical merge's continuing cell no spacing of its own beyond what the style says, and Word
 * does not size a minimum-height row with it. A direct spacing or indent stays counted (#843), as does a
 * numbering, border or shading property.
 */
export function namesOnlyItsStyle(propertiesXml: string | undefined): boolean {
	if (!propertiesXml) return true;
	const inner = propertiesXml
		.replace(/^<w:pPr\b[^>]*>/, '')
		.replace(/<\/w:pPr>\s*$/, '')
		.replace(/<w:pStyle\b[^>]*\/>/g, '')
		.replace(/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/g, (mark) => (changesLineHeight(mark) ? mark : ''))
		.replace(/<w:rPr\b[^>]*\/>/g, '');
	return inner.trim() === '';
}

/** A paragraph mark's size or position changes the height of its line, so such a mark stays counted. */
function changesLineHeight(markXml: string): boolean {
	return /<w:(?:sz|szCs|position|spacing|w|kern|vertAlign)\b/.test(markXml);
}
