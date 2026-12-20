// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The text of a SmartArt shape (`dsp:txBody`, the neutral DrawingML rich text model) as the
// paragraphs of a Word text box, so Print Layout and the PDF export lay it out with the page engine
// like any other text box: real, selectable text in the shape's text rectangle. Every paragraph
// property is set explicitly, since a text box paragraph otherwise takes the document's Normal style.
import type {
	DrawingParagraph,
	DrawingParagraphProperties,
	DrawingRichTextBody,
	DrawingRunProperties,
} from '../drawingml/text-model';
import type { DrawingTextBody, DrawingTextRun, DrawingTextSpacing } from '../drawingml/types';
import { signedTwips, twips } from '../units/units';
import { resolveDiagramColor } from './diagram-theme';
import type { TextBoxContent } from './inline-model';
import type { Paragraph, TextRun } from './model';
import type { ThemeCatalog } from './theme-model';

/** DrawingML's default text size (`sz` 1800) where nothing sets one. */
const DEFAULT_SIZE_PT = 18;
const EMU_PER_TWIP = 635;

const ALIGN: Record<string, Paragraph['align']> = {
	l: 'left',
	ctr: 'center',
	r: 'right',
	just: 'justify',
	justLow: 'justify',
	dist: 'justify',
	thaiDist: 'justify',
};

/** A theme font reference (`+mn-lt`, `+mj-lt`) or a typeface, as a font family. */
function typeface(name: string | undefined, theme: ThemeCatalog | undefined): string | undefined {
	if (!name) return undefined;
	if (name.startsWith('+mj')) return theme?.fonts.major.latin || undefined;
	if (name.startsWith('+mn')) return theme?.fonts.minor.latin || undefined;
	return name;
}

/** The properties a run takes: the level's defaults, then the paragraph's, then its own. */
function runProperties(
	body: DrawingRichTextBody,
	paragraph: DrawingParagraph,
	own: DrawingRunProperties | undefined,
): DrawingRunProperties {
	const level = paragraph.properties?.level ?? 0;
	return {
		...body.listStyle?.default?.defaultRunProperties,
		...body.listStyle?.levels[level]?.defaultRunProperties,
		...paragraph.properties?.defaultRunProperties,
		...own,
	};
}

function paragraphProperties(
	body: DrawingRichTextBody,
	paragraph: DrawingParagraph,
): DrawingParagraphProperties {
	const level = paragraph.properties?.level ?? 0;
	return {
		...body.listStyle?.default,
		...body.listStyle?.levels[level],
		...paragraph.properties,
	};
}

function textRun(
	text: string,
	properties: DrawingRunProperties,
	fontScale: number,
	theme: ThemeCatalog | undefined,
): TextRun {
	const size = Math.max(1, Math.round((properties.sizePt ?? DEFAULT_SIZE_PT) * fontScale * 2) / 2);
	const family =
		typeface(properties.latin?.typeface, theme) ?? (theme?.fonts.minor.latin || undefined);
	const fill = properties.fill;
	const color = fill?.kind === 'solid' ? resolveDiagramColor(fill.color, theme)?.hex : undefined;
	const underline = properties.underline && properties.underline !== 'none';
	const strike = properties.strike && properties.strike !== 'noStrike';
	return {
		text: properties.caps === 'all' ? text.toUpperCase() : text,
		fontSize: size,
		...(family ? { fontFamily: family } : {}),
		...(properties.bold ? { bold: true } : {}),
		...(properties.italic ? { italic: true } : {}),
		...(underline ? { underline: true } : {}),
		...(strike ? { strike: true } : {}),
		...(properties.caps === 'small' ? { smallCaps: true } : {}),
		...(color ? { color } : {}),
		...(properties.baseline
			? { verticalAlign: properties.baseline > 0 ? 'superscript' : 'subscript' }
			: {}),
	};
}

/**
 * DrawingML spacing in twips: points as given, a percentage of the line (1.2 x the font size). The
 * model holds a percentage as a fraction (100% is 1), as the reader and the writer do.
 */
function spacingTwips(spacing: DrawingTextSpacing | undefined, sizePt: number) {
	if (!spacing) return twips(0);
	const points = spacing.unit === 'points' ? spacing.value : spacing.value * sizePt * 1.2;
	return twips(Math.max(0, Math.round(points * 20)));
}

function paragraphOf(
	body: DrawingRichTextBody,
	source: DrawingParagraph,
	id: string,
	fontScale: number,
	lineReduction: number,
	theme: ThemeCatalog | undefined,
): Paragraph {
	const properties = paragraphProperties(body, source);
	const runs: TextRun[] = [];
	for (const item of source.items) {
		if (item.kind === 'unknown') continue;
		const run = runProperties(body, source, item.properties);
		runs.push(textRun(item.kind === 'break' ? '\n' : item.text, run, fontScale, theme));
	}
	const firstSize = runs[0]?.fontSize ?? DEFAULT_SIZE_PT * fontScale;
	const bullet = properties.bullet;
	if (bullet?.kind === 'char' && runs.some((run) => run.text.trim())) {
		const first = source.items.find((item) => item.kind !== 'unknown');
		const marker = textRun(
			`${bullet.char}\t`,
			runProperties(body, source, first?.properties),
			fontScale,
			theme,
		);
		const font = properties.bulletFont;
		runs.unshift(
			font && font !== 'text'
				? { ...marker, fontFamily: typeface(font.typeface, theme) ?? font.typeface }
				: marker,
		);
	}
	const line = properties.lineSpacing;
	// A fraction of a line (1 is single spacing), `w:line` in 240ths of a line.
	const percent = line?.unit === 'percent' ? Math.max(0, line.value - lineReduction) : 1;
	const marginLeft = Math.round((properties.marginLeftEmu ?? 0) / EMU_PER_TWIP);
	const indent = Math.round((properties.indentEmu ?? 0) / EMU_PER_TWIP);
	return {
		type: 'paragraph',
		id,
		runs,
		align: ALIGN[properties.align ?? 'l'] ?? 'left',
		spacingBeforeTwips: spacingTwips(properties.spaceBefore, firstSize),
		spacingAfterTwips: spacingTwips(properties.spaceAfter, firstSize),
		...(line?.unit === 'points'
			? { lineSpacingRule: 'exact', lineSpacingTwips: signedTwips(Math.round(line.value * 20)) }
			: { lineSpacingRule: 'auto', lineSpacingTwips: signedTwips(Math.round(percent * 240)) }),
		indentLeftTwips: signedTwips(marginLeft),
		indentRightTwips: signedTwips(Math.round((properties.marginRightEmu ?? 0) / EMU_PER_TWIP)),
		...(indent < 0
			? { hangingTwips: twips(-indent) }
			: indent > 0
				? { firstLineTwips: twips(indent) }
				: {}),
		contextualSpacing: false,
	};
}

/**
 * The text body as text box content: its paragraphs, insets and anchoring. Undefined when it holds
 * no text. `idPrefix` makes the paragraph ids unique among the document's text boxes.
 */
export function diagramTextBoxContent(
	body: DrawingRichTextBody | undefined,
	idPrefix: string,
	theme: ThemeCatalog | undefined,
): TextBoxContent | undefined {
	if (
		!body?.paragraphs.some((paragraph) =>
			paragraph.items.some((item) => 'text' in item && item.text),
		)
	)
		return undefined;
	const bodyProperties = body.bodyProperties;
	const autofit = bodyProperties?.autofit;
	const fontScale = autofit?.kind === 'normal' ? (autofit.fontScale ?? 1) : 1;
	const lineReduction = autofit?.kind === 'normal' ? (autofit.lineSpacingReduction ?? 0) : 0;
	const anchor = bodyProperties?.anchor;
	return {
		blocks: body.paragraphs.map((paragraph, index) =>
			paragraphOf(body, paragraph, `${idPrefix}p${index}`, fontScale, lineReduction, theme),
		),
		...(anchor ? { anchor } : {}),
		...(bodyProperties?.insetLeftEmu !== undefined
			? { insetLeftEmu: bodyProperties.insetLeftEmu }
			: {}),
		...(bodyProperties?.insetTopEmu !== undefined
			? { insetTopEmu: bodyProperties.insetTopEmu }
			: {}),
		...(bodyProperties?.insetRightEmu !== undefined
			? { insetRightEmu: bodyProperties.insetRightEmu }
			: {}),
		...(bodyProperties?.insetBottomEmu !== undefined
			? { insetBottomEmu: bodyProperties.insetBottomEmu }
			: {}),
		...(bodyProperties?.vertical && bodyProperties.vertical !== 'horz'
			? { vertical: bodyProperties.vertical }
			: {}),
		...(bodyProperties?.wrap === 'none' ? { wrap: 'none' as const } : {}),
	};
}

/**
 * A text summary (`DiagramDrawingShape.text`, which the approximate layout gives its shapes) on the
 * rich text model, so both kinds of drawing lay out their labels the same way.
 */
export function richTextBodyOf(text: DrawingTextBody): DrawingRichTextBody {
	const run = (properties: Omit<DrawingTextRun, 'text'> | undefined): DrawingRunProperties => ({
		...(properties?.sizePt !== undefined ? { sizePt: properties.sizePt } : {}),
		...(properties?.bold ? { bold: true } : {}),
		...(properties?.italic ? { italic: true } : {}),
		...(properties?.underline ? { underline: 'sng' } : {}),
		...(properties?.color ? { fill: { kind: 'solid' as const, color: properties.color } } : {}),
		...(properties?.typeface ? { latin: { typeface: properties.typeface } } : {}),
	});
	const insets = text.insetsEmu;
	return {
		bodyProperties: {
			...(text.anchor ? { anchor: text.anchor } : {}),
			...(insets?.left !== undefined ? { insetLeftEmu: insets.left } : {}),
			...(insets?.top !== undefined ? { insetTopEmu: insets.top } : {}),
			...(insets?.right !== undefined ? { insetRightEmu: insets.right } : {}),
			...(insets?.bottom !== undefined ? { insetBottomEmu: insets.bottom } : {}),
		},
		paragraphs: text.paragraphs.map((paragraph) => ({
			properties: {
				...(paragraph.align ? { align: paragraph.align } : {}),
				...(paragraph.lineSpacing ? { lineSpacing: paragraph.lineSpacing } : {}),
				...(paragraph.spaceBefore ? { spaceBefore: paragraph.spaceBefore } : {}),
				...(paragraph.spaceAfter ? { spaceAfter: paragraph.spaceAfter } : {}),
				defaultRunProperties: run(paragraph.defaultProperties),
			},
			items: paragraph.runs.map(({ text: value, ...properties }) => ({
				kind: 'run' as const,
				text: value,
				properties: run(properties),
			})),
		})),
	};
}
