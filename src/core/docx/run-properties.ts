// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { isWordLanguageId } from './language';
import { readEastAsianLayout } from './east-asian-layout';
import type { RunFormatting } from './run-style-model';
import type { TextRun } from './model';
import {
	isStHighlightColor,
	isStEm,
	isStTheme,
	isStThemeColor,
	isStVerticalAlignRun,
} from './generated/wml-simple-types';
import { enumValue } from './parse-diagnostics';
import {
	onOffElement,
	parseHalfPoints,
	parseInteger,
	parseTwips,
	parseRgbColor,
	parseSignedTwips,
	parseSignedHalfPoints,
	parseTextScale,
	parseTintShade,
	parseUnsignedInteger,
} from './simple-types';
import { elements, firstWordChildren, getW, type XmlElement } from './xml';
import { first } from '../xml/index';
import { WORD_UNDERLINE_TOKENS } from './underline';
import { borderSide } from './table-borders';
import { WORD_2010_NS } from './ligatures';
import { parseOpenTypeRunProperties } from './number-typography';
import { THEME_FONT_ATTRIBUTES } from './theme-model';
import {
	readScene3DValues,
	readText3DValues,
	type ThreeDReader,
} from '../drawingml/read-3d-values';

const wordText3dReader: ThreeDReader<XmlElement> = {
	attribute: (node, name) => node?.getAttributeNS(WORD_2010_NS, name),
	child: (node, name) => first(node, name, WORD_2010_NS),
};

/** 3-D effects are authored in ordinary run properties and in list marker run properties. */
export function parseTextScene3d(props: XmlElement): TextRun['textScene3d'] {
	const scene = first(props, 'scene3d', WORD_2010_NS);
	const shape = first(props, 'props3d', WORD_2010_NS);
	return scene
		? {
				scene: readScene3DValues(scene, wordText3dReader),
				...(shape && { shape: readText3DValues(shape, wordText3dReader) }),
			}
		: undefined;
}

/** The run's `w14:shadow` text effect (absent attributes are zero), or undefined without one. */
function parseTextShadow(props: XmlElement): TextRun['textShadow'] {
	const shadow = elements(props).find(
		(element) => element.namespaceURI === WORD_2010_NS && element.localName === 'shadow',
	);
	if (!shadow) return undefined;
	const number = (name: string) => {
		const value = Number(shadow.getAttributeNS(WORD_2010_NS, name));
		return Number.isFinite(value) ? value : 0;
	};
	return { blurRad: number('blurRad'), dist: number('dist'), dir: number('dir') };
}

/** The run's `w14:glow` text effect radius, or undefined without one. */
function parseTextGlow(props: XmlElement): TextRun['textGlow'] {
	const glow = elements(props).find(
		(element) => element.namespaceURI === WORD_2010_NS && element.localName === 'glow',
	);
	if (!glow) return undefined;
	const rad = Number(glow.getAttributeNS(WORD_2010_NS, 'rad'));
	return Number.isFinite(rad) && rad > 0 ? { rad } : undefined;
}

/** The run's `w14:reflection` text effect, or undefined without one. */
function parseTextReflection(props: XmlElement): TextRun['textReflection'] {
	const reflection = elements(props).find(
		(element) => element.namespaceURI === WORD_2010_NS && element.localName === 'reflection',
	);
	if (!reflection) return undefined;
	const number = (name: string, fallback: number) => {
		const value = Number(reflection.getAttributeNS(WORD_2010_NS, name) ?? Number.NaN);
		return reflection.hasAttributeNS(WORD_2010_NS, name) && Number.isFinite(value)
			? value
			: fallback;
	};
	// DrawingML defaults: no blur or distance, visible to the end, unscaled.
	return {
		blurRad: number('blurRad', 0),
		dist: number('dist', 0),
		endPos: number('endPos', 100000),
		sy: number('sy', 100000),
	};
}

/** Parsed snapshots allocate fresh objects; compare values before rewriting opaque XML. */
export function runPropertyChanged(
	run: TextRun,
	base: TextRun | undefined,
	key: keyof TextRun,
): boolean {
	return (
		!base || (run[key] !== base[key] && JSON.stringify(run[key]) !== JSON.stringify(base[key]))
	);
}

/** Direct properties shared by ordinary runs and restored formatting snapshots. */
export function parseDirectRunProperties(
	props: XmlElement | undefined,
): RunFormatting & Pick<TextRun, 'eastAsiaLanguage' | 'bidiLanguage' | 'rtl' | 'style'> {
	if (!props) return {};
	const properties = firstWordChildren(props);
	const result: ReturnType<typeof parseDirectRunProperties> = parseIndexedRunProperties(
		props,
		properties,
	);
	const language = properties.get('lang');
	for (const [attribute, key] of [
		['eastAsia', 'eastAsiaLanguage'],
		['bidi', 'bidiLanguage'],
	] as const) {
		const value = getW(language, attribute);
		if (value !== undefined && readableLanguage(value)) result[key] = value;
	}
	const rtl = onOffElement(properties.get('rtl'));
	if (rtl !== undefined) result.rtl = rtl;
	const style = getW(properties.get('rStyle'), 'val');
	if (style) result.style = style;
	return result;
}

/**
 * A language the model can carry. Another producer's value that is none (`w:val="undefined"`,
 * 4237) stays in the run's source properties: in the model it made every save of an edit fail
 * validation.
 */
const readableLanguage = (value: string) => value === '' || isWordLanguageId(value);

/** Shared `w:rPr` -> `RunFormatting` parsing, used for direct runs, docDefaults and style catalogs. */
export function parseRunProperties(props: XmlElement | undefined): RunFormatting {
	return props ? parseIndexedRunProperties(props, firstWordChildren(props)) : {};
}

function parseIndexedRunProperties(
	props: XmlElement,
	properties: ReadonlyMap<string, XmlElement>,
): RunFormatting {
	const result: RunFormatting = {};
	const language = getW(properties.get('lang'), 'val');
	if (language !== undefined && readableLanguage(language)) result.language = language;
	const textShadow = parseTextShadow(props);
	if (textShadow) result.textShadow = textShadow;
	const textGlow = parseTextGlow(props);
	if (textGlow) result.textGlow = textGlow;
	const textReflection = parseTextReflection(props);
	if (textReflection) result.textReflection = textReflection;
	const textScene = parseTextScene3d(props);
	if (textScene) result.textScene3d = textScene;
	parseOpenTypeRunProperties(props, result);
	// Toggles are kept when explicitly off too (`w:val="0"`): that cancels a style's value.
	const toggle = (local: string) => onOffElement(properties.get(local));
	for (const [local, key] of [
		['b', 'bold'],
		['i', 'italic'],
		['bCs', 'boldComplexScript'],
		['iCs', 'italicComplexScript'],
		['cs', 'forceComplexScript'],
		['caps', 'caps'],
		['smallCaps', 'smallCaps'],
		['vanish', 'vanish'],
		['noProof', 'noProof'],
		['strike', 'strike'],
		['dstrike', 'doubleStrike'],
		['outline', 'outline'],
		['shadow', 'shadow'],
		['emboss', 'emboss'],
		['imprint', 'imprint'],
	] as const) {
		const value = toggle(local);
		if (value !== undefined) result[key] = value;
	}
	const underline = properties.get('u');
	// `w:u` carries an underline style (`ST_Underline`) in `w:val`, not an on/off value.
	const underlineValue = getW(underline, 'val')?.toLowerCase();
	if (underline && /^(none|0|false|off)$/.test(underlineValue ?? '')) result.underline = false;
	else if (underline) {
		result.underline = true;
		// The value is read case-insensitively, so the camel-case styles (dottedHeavy, dashLong,
		// wavyDouble and the rest) keep their own token instead of falling back to single.
		const style = WORD_UNDERLINE_TOKENS.find((token) => token.toLowerCase() === underlineValue);
		if (style && style !== 'single' && style !== 'none') result.underlineStyle = style;
		const color = parseRgbColor(getW(underline, 'color'));
		if (color) result.underlineColor = color;
		const theme = enumValue(isStThemeColor, getW(underline, 'themeColor'), 'w:themeColor');
		if (theme) {
			result.underlineColorTheme = { token: theme };
			const tint = parseTintShade(getW(underline, 'themeTint'));
			const shade = parseTintShade(getW(underline, 'themeShade'));
			if (tint !== undefined) result.underlineColorTheme.tint = tint;
			if (shade !== undefined) result.underlineColorTheme.shade = shade;
		}
	}
	const highlight = enumValue(
		isStHighlightColor,
		getW(properties.get('highlight'), 'val'),
		'w:highlight',
	);
	if (highlight) result.highlight = highlight;
	const verticalAlign = getW(properties.get('vertAlign'), 'val');
	if (isStVerticalAlignRun(verticalAlign)) result.verticalAlign = verticalAlign;
	const size = parseHalfPoints(getW(properties.get('sz'), 'val'));
	if (size !== undefined) result.fontSize = size / 2;
	const complexSize = parseHalfPoints(getW(properties.get('szCs'), 'val'));
	if (complexSize !== undefined) result.fontSizeComplexScript = complexSize / 2;
	const fonts = properties.get('rFonts');
	const family = getW(fonts, 'ascii') ?? getW(fonts, 'hAnsi');
	if (family) result.fontFamily = family;
	const hAnsi = getW(fonts, 'hAnsi');
	if (hAnsi && family && hAnsi !== family) result.fontFamilyHAnsi = hAnsi;
	// An ASCII font alone leaves the hAnsi font to the styles (attributes override one by one).
	else if (family && !hAnsi) result.fontHAnsiInherited = true;
	const eastAsia = getW(fonts, 'eastAsia');
	if (eastAsia) result.fontFamilyEastAsia = eastAsia;
	if (getW(fonts, 'hint') === 'eastAsia') result.fontHint = 'eastAsia';
	const complexScript = getW(fonts, 'cs');
	if (complexScript) result.fontFamilyComplexScript = complexScript;
	const fontTheme: RunFormatting['fontTheme'] = {};
	for (const script of ['ascii', 'hAnsi', 'eastAsia', 'cs'] as const) {
		const [xmlKey, suffix] = THEME_FONT_ATTRIBUTES[script];
		const value = getW(fonts, xmlKey);
		if (!isStTheme(value)) continue;
		const role = value.startsWith('major') ? 'major' : 'minor';
		const usesLatin = script === 'ascii' || script === 'hAnsi';
		fontTheme[script] =
			value === `${role}${suffix}` ||
			(usesLatin && (value.endsWith('Ascii') || value.endsWith('HAnsi')))
				? role
				: value;
	}
	if (Object.keys(fontTheme).length) result.fontTheme = fontTheme;
	const color = properties.get('color');
	const value = getW(color, 'val');
	const ink = value === 'auto' ? value : parseRgbColor(value);
	if (ink) result.color = ink;
	const themeColor = enumValue(isStThemeColor, getW(color, 'themeColor'), 'w:themeColor');
	if (themeColor) {
		result.colorTheme = { token: themeColor };
		const tint = parseTintShade(getW(color, 'themeTint'));
		const shade = parseTintShade(getW(color, 'themeShade'));
		if (tint !== undefined) result.colorTheme.tint = tint;
		if (shade !== undefined) result.colorTheme.shade = shade;
	}
	const spacing = parseSignedTwips(getW(properties.get('spacing'), 'val'));
	if (spacing !== undefined) result.characterSpacingTwips = spacing;
	const snapToGrid = onOffElement(properties.get('snapToGrid'));
	if (snapToGrid !== undefined) result.snapToGrid = snapToGrid;
	const scaleElement = properties.get('w');
	const scale = scaleElement ? parseTextScale(getW(scaleElement, 'val') ?? '100') : undefined;
	if (scale !== undefined) result.textScalePercent = scale;
	const mark = getW(properties.get('em'), 'val');
	if (isStEm(mark)) result.emphasis = mark;
	const eastAsian = properties.get('eastAsianLayout');
	const layout = eastAsian && readEastAsianLayout(eastAsian);
	if (layout) result.eastAsianLayout = layout;
	const fit = properties.get('fitText');
	if (fit) {
		const widthTwips = parseTwips(getW(fit, 'val'));
		const id = parseInteger(getW(fit, 'id'));
		if (widthTwips !== undefined)
			result.fitText = { widthTwips, ...(id !== undefined ? { id } : {}) };
	}
	const kerning = parseHalfPoints(getW(properties.get('kern'), 'val'));
	if (kerning !== undefined) result.kerningHalfPoints = kerning;
	const position = parseSignedHalfPoints(getW(properties.get('position'), 'val'));
	if (position !== undefined) result.positionHalfPoints = position;
	const border = properties.get('bdr');
	const textBorder = borderSide(border);
	if (textBorder) {
		const space = parseUnsignedInteger(getW(border, 'space'));
		if (space !== undefined) textBorder.spacePoints = space;
		result.textBorder = textBorder;
	}
	const shd = properties.get('shd');
	const fill = parseRgbColor(getW(shd, 'fill'));
	if (fill) result.shadingFill = fill;
	const shdTheme = enumValue(isStThemeColor, getW(shd, 'themeFill'), 'w:themeFill');
	if (shdTheme) {
		result.shadingThemeFill = { token: shdTheme };
		const tint = parseTintShade(getW(shd, 'themeFillTint'));
		const shade = parseTintShade(getW(shd, 'themeFillShade'));
		if (tint !== undefined) result.shadingThemeFill.tint = tint;
		if (shade !== undefined) result.shadingThemeFill.shade = shade;
	}
	return result;
}
