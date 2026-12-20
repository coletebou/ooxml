// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { ParagraphStyleCatalog, TextRun } from './model';
import type { RunFormatting, RunStyleCatalog } from './run-style-model';
import {
	appliedStyleId,
	cachedResolver,
	chainResolver,
	defaultStyleId,
	mergeDefined,
} from './style-inheritance';

/**
 * Word "toggle" run properties (ECMA-376 17.7.3): each level in the formatting
 * hierarchy that specifies the property flips its effective state, regardless
 * of the level's own boolean value, so two ancestor levels that both turn
 * bold "on" cancel back out to "off" (Word's documented double-toggle quirk).
 */
const TOGGLE_KEYS = [
	'bold',
	'italic',
	'boldComplexScript',
	'italicComplexScript',
	'caps',
	'smallCaps',
	'strike',
	'doubleStrike',
	'outline',
	'shadow',
	'emboss',
	'imprint',
	'vanish',
] as const satisfies readonly (keyof RunFormatting)[];
const FONT_SIZE_KEYS = ['fontSize', 'fontSizeComplexScript'] as const;
const OVERRIDE_KEYS = [
	'noProof',
	'language',
	'underline',
	'underlineStyle',
	'underlineColor',
	'underlineColorTheme',
	'highlight',
	'verticalAlign',
	'fontFamily',
	'fontFamilyHAnsi',
	'fontFamilyEastAsia',
	'fontFamilyComplexScript',
	'fontHint',
	'forceComplexScript',
	'fontTheme',
	'color',
	'colorTheme',
	'characterSpacingTwips',
	'snapToGrid',
	'textScalePercent',
	'fitText',
	'emphasis',
	'eastAsianLayout',
	'ligatures',
	'numSpacing',
	'numForm',
	'textShadow',
	'textGlow',
	'textReflection',
	'textScene3d',
	'kerningHalfPoints',
	'positionHalfPoints',
	'textBorder',
	'shadingFill',
	'shadingThemeFill',
] as const satisfies readonly (keyof RunFormatting)[];

/** Every modeled direct run property, including values absent from a restored snapshot. */
export const DIRECT_RUN_PROPERTY_KEYS = [
	...TOGGLE_KEYS,
	...OVERRIDE_KEYS,
	...FONT_SIZE_KEYS,
	'eastAsiaLanguage',
	'bidiLanguage',
	'rtl',
	'style',
] as const satisfies readonly (keyof TextRun)[];

function mergeRunStyle(prior: RunFormatting, next: RunFormatting): RunFormatting {
	const result = mergeDefined(prior, next);
	replaceThemeFallbacks(result, next, prior.fontTheme);
	return result;
}

function replaceThemeFallbacks(
	result: RunFormatting,
	next: RunFormatting,
	priorFontTheme: RunFormatting['fontTheme'],
): void {
	// A new direct value replaces the inherited reference and vice versa. If both
	// came from the same level, keep the literal as the theme reference's fallback.
	if (next.color !== undefined && next.colorTheme === undefined) delete result.colorTheme;
	if (next.colorTheme && next.color === undefined) delete result.color;
	if (next.underlineColor !== undefined && next.underlineColorTheme === undefined)
		delete result.underlineColorTheme;
	// The rFonts attributes cascade individually. A Complex Script theme choice does not reset
	// the Latin slots inherited from document defaults or styles.
	if (
		priorFontTheme &&
		(next.fontTheme || next.fontFamilyEastAsia || next.fontFamilyComplexScript)
	) {
		const theme = { ...priorFontTheme, ...next.fontTheme };
		if (next.fontFamilyEastAsia && !next.fontTheme?.eastAsia) delete theme.eastAsia;
		if (next.fontFamilyComplexScript && !next.fontTheme?.cs) delete theme.cs;
		if (Object.keys(theme).length) result.fontTheme = theme;
		else delete result.fontTheme;
	}
	if (next.fontTheme?.eastAsia && next.fontFamilyEastAsia === undefined)
		delete result.fontFamilyEastAsia;
	if (next.fontTheme?.cs && next.fontFamilyComplexScript === undefined)
		delete result.fontFamilyComplexScript;
	// A run that names an ASCII font alone (`fontHAnsiInherited`) keeps the hAnsi font it inherits.
	if (next.fontFamily !== undefined) {
		const role = result.fontTheme?.hAnsi ?? result.fontHAnsiTheme;
		delete result.fontHAnsiTheme;
		if (next.fontHAnsiInherited) {
			if (role) result.fontHAnsiTheme = role;
		} else if (next.fontFamilyHAnsi === undefined) delete result.fontFamilyHAnsi;
		if (!next.fontTheme?.ascii && !next.fontTheme?.hAnsi) {
			const { ascii: _ascii, hAnsi: _hAnsi, ...scripts } = result.fontTheme ?? {};
			if (Object.keys(scripts).length) result.fontTheme = scripts;
			else delete result.fontTheme;
		}
	}
	if (next.fontTheme?.ascii && next.fontFamily === undefined) delete result.fontFamily;
}

type Resolver = (id: string | undefined) => RunFormatting | undefined;
interface ParagraphStyleRun {
	formatting: RunFormatting;
	fontSizeFromDefault: Partial<Record<(typeof FONT_SIZE_KEYS)[number], boolean>>;
}
type ParagraphRunResolver = (id: string | undefined) => ParagraphStyleRun | undefined;
const paragraphRunResolvers = new WeakMap<object, WeakMap<RunStyleCatalog, ParagraphRunResolver>>();
const characterResolvers = new WeakMap<object, Resolver>();

/** The run formatting the paragraph style chain gives (each style's `w:rPr`, nearest defined). */
function paragraphStyleRun(
	styleId: string | undefined,
	paragraphCatalog: ParagraphStyleCatalog | undefined,
	runCatalog: RunStyleCatalog | undefined,
): ParagraphStyleRun | undefined {
	if (!paragraphCatalog || !runCatalog) return undefined;
	const defaultId = defaultStyleId(paragraphCatalog.styles);
	let byRunCatalog = paragraphRunResolvers.get(paragraphCatalog.styles);
	if (!byRunCatalog) {
		byRunCatalog = new WeakMap();
		paragraphRunResolvers.set(paragraphCatalog.styles, byRunCatalog);
	}
	let resolve = byRunCatalog.get(runCatalog);
	if (!resolve) {
		resolve = chainResolver(
			paragraphCatalog.styles,
			(_style, id): ParagraphStyleRun | undefined => {
				const formatting = runCatalog.styles[id]?.formatting;
				if (!formatting) return undefined;
				const fontSizeFromDefault: ParagraphStyleRun['fontSizeFromDefault'] = {};
				for (const key of FONT_SIZE_KEYS)
					if (formatting[key] !== undefined) fontSizeFromDefault[key] = id === defaultId;
				return { formatting, fontSizeFromDefault };
			},
			(prior, next) => ({
				formatting: mergeRunStyle(prior.formatting, next.formatting),
				fontSizeFromDefault: { ...prior.fontSizeFromDefault, ...next.fontSizeFromDefault },
			}),
			{ formatting: {}, fontSizeFromDefault: {} },
		);
		byRunCatalog.set(runCatalog, resolve);
	}
	return resolve(appliedStyleId(styleId, paragraphCatalog.styles));
}

/** The run formatting a character style chain gives, nearest defined. */
function characterStyleRun(
	styleId: string | undefined,
	runCatalog: RunStyleCatalog | undefined,
): RunFormatting {
	// Word ignores a `w:rStyle` that names a paragraph style (a linked one included).
	if (!styleId || !runCatalog || runCatalog.styles[styleId]?.type !== 'character') return {};
	const resolve = cachedResolver(characterResolvers, runCatalog.styles, () =>
		chainResolver(runCatalog.styles, (style) => style.formatting, mergeRunStyle, {}),
	);
	return resolve(styleId) ?? {};
}

/**
 * Word marks the entries of a table of contents it builds with links (`\h`) with the Hyperlink
 * character style, but the entries draw in their TOC paragraph styles: the Hyperlink style does not
 * show inside a TOC field's result. The built-in style is known by its name, which Word keeps in
 * English whatever the style id.
 */
const isTocResult = (run: TextRun) =>
	run.field !== undefined && /^\s*toc(?:\s|$)/i.test(run.field.instr);
function isHyperlinkStyle(styleId: string, runCatalog: RunStyleCatalog): boolean {
	const style = Object.hasOwn(runCatalog.styles, styleId) ? runCatalog.styles[styleId] : undefined;
	return (style?.name ?? styleId).toLowerCase() === 'hyperlink';
}
const shownCharacterStyle = (run: TextRun, runCatalog: RunStyleCatalog) =>
	run.style && isTocResult(run) && isHyperlinkStyle(run.style, runCatalog) ? undefined : run.style;

export interface RunFormattingContext {
	// Callers forward optional lookups directly; `undefined` means "no such style/catalog".
	paragraphStyleId?: string | undefined;
	paragraphCatalog?: ParagraphStyleCatalog | undefined;
	runCatalog?: RunStyleCatalog | undefined;
	/** Simple table style run formatting for the cell/region containing this run, if any. */
	tableStyleRun?: RunFormatting;
	/** True disables the default paragraph style's table font-size exception. */
	overrideTableStyleFontSizeAndJustification?: boolean | undefined;
}

const OVERRIDE_KEY_SET: ReadonlySet<string> = new Set(OVERRIDE_KEYS);
const NO_PARAGRAPH_CATALOG = {};

interface BaseRunState {
	docDefaults: RunFormatting;
	overrides: RunFormatting;
	toggleMask: number;
	paragraph: ParagraphStyleRun | undefined;
}

const baseRunCaches = new WeakMap<RunStyleCatalog, WeakMap<object, Map<string, BaseRunState>>>();

function applyOverrides(result: RunFormatting, level: RunFormatting): void {
	const priorFontTheme = result.fontTheme;
	for (const key in level) {
		if (key === 'fontTheme') continue;
		if (!OVERRIDE_KEY_SET.has(key)) continue;
		const value = (level as Record<string, unknown>)[key];
		if (value !== undefined) (result as Record<string, unknown>)[key] = value;
	}
	if (level.fontTheme) result.fontTheme = { ...result.fontTheme, ...level.fontTheme };
	if (
		level.color !== undefined ||
		level.colorTheme !== undefined ||
		level.fontFamily !== undefined ||
		level.fontFamilyEastAsia !== undefined ||
		level.fontFamilyComplexScript !== undefined ||
		level.fontTheme !== undefined
	) {
		replaceThemeFallbacks(result, level, priorFontTheme);
	}
}

const EMPTY_BASE: BaseRunState = {
	docDefaults: {},
	overrides: {},
	toggleMask: 0,
	paragraph: undefined,
};

function resolveBaseRun(
	paragraphStyleId: string | undefined,
	paragraphCatalog: ParagraphStyleCatalog | undefined,
	runCatalog: RunStyleCatalog | undefined,
): BaseRunState {
	if (!runCatalog) return EMPTY_BASE;
	let byParagraph = baseRunCaches.get(runCatalog);
	if (!byParagraph) {
		byParagraph = new WeakMap();
		baseRunCaches.set(runCatalog, byParagraph);
	}
	const paraKey = paragraphCatalog ? paragraphCatalog.styles : NO_PARAGRAPH_CATALOG;
	let byStyleId = byParagraph.get(paraKey);
	if (!byStyleId) {
		byStyleId = new Map();
		byParagraph.set(paraKey, byStyleId);
	}
	const idKey = paragraphStyleId ?? '';
	const cached = byStyleId.get(idKey);
	if (cached && cached.docDefaults === runCatalog.docDefaults) return cached;

	const docDefaults = runCatalog.docDefaults;
	const paragraph = paragraphStyleRun(paragraphStyleId, paragraphCatalog, runCatalog);
	const paragraphStyle = paragraph?.formatting;
	const overrides: RunFormatting = {};
	applyOverrides(overrides, docDefaults);
	if (paragraphStyle) applyOverrides(overrides, paragraphStyle);
	let toggleMask = 0;
	for (let i = 0; i < TOGGLE_KEYS.length; i++) {
		const key = TOGGLE_KEYS[i]!;
		if (Boolean(docDefaults[key]) !== Boolean(paragraphStyle?.[key])) toggleMask |= 1 << i;
	}
	const state: BaseRunState = { docDefaults, overrides, toggleMask, paragraph };
	byStyleId.set(idKey, state);
	return state;
}

/**
 * Resolves default, style-chain and direct run formatting into one effective
 * layer for display. Direct properties on `run` and the source catalogs are
 * never mutated or flattened; this is purely a rendering-time projection.
 */
export function resolveRunFormatting(
	run: TextRun,
	context: RunFormattingContext = {},
): RunFormatting {
	const base = resolveBaseRun(
		context.paragraphStyleId,
		context.paragraphCatalog,
		context.runCatalog,
	);
	const docDefaults = base.docDefaults;
	const paragraph = base.paragraph;
	const paragraphStyle = paragraph?.formatting;
	const characterStyleId = context.runCatalog
		? shownCharacterStyle(run, context.runCatalog)
		: undefined;
	const characterStyle =
		characterStyleId && context.runCatalog
			? characterStyleRun(characterStyleId, context.runCatalog)
			: undefined;
	const tableStyle = context.tableStyleRun;

	// A table style sits between the document defaults and the paragraph style (ECMA-376
	// §17.7.2): any paragraph style, the default one included, wins over it.
	let result: RunFormatting;
	if (tableStyle) {
		result = {};
		applyOverrides(result, docDefaults);
		applyOverrides(result, tableStyle);
		if (paragraphStyle) applyOverrides(result, paragraphStyle);
	} else result = { ...base.overrides };
	// Toggle properties (ECMA-376 §17.7.3): each style type (paragraph, table, character) resolves
	// its value through its own basedOn chain; the types then combine by XOR with the document
	// default. Direct formatting on the run sets the value outright, including an explicit off.
	const toggleMask = base.toggleMask;
	if (!tableStyle && !characterStyle) {
		for (let i = 0; i < TOGGLE_KEYS.length; i++) {
			const key = TOGGLE_KEYS[i]!;
			const direct = run[key];
			const state = direct !== undefined ? Boolean(direct) : (toggleMask & (1 << i)) !== 0;
			if (state) result[key] = true;
		}
	} else {
		for (let i = 0; i < TOGGLE_KEYS.length; i++) {
			const key = TOGGLE_KEYS[i]!;
			const direct = run[key];
			const state =
				direct !== undefined
					? Boolean(direct)
					: ((toggleMask & (1 << i)) !== 0) !==
						(Boolean(tableStyle?.[key]) !== Boolean(characterStyle?.[key]));
			if (state) result[key] = true;
		}
	}

	if (characterStyle) applyOverrides(result, characterStyle);
	applyOverrides(result, run);

	// MS-DOCX 2.3.1 says "specifies a font size" without distinguishing w:sz and w:szCs.
	// Apply it to each size independently when the winning paragraph declaration comes from the
	// default style, including when inherited by a child. A declaration in its base or child keeps
	// normal precedence, even if it has the same value. Word 16 gives the table style the size
	// only over a 12 pt default style: an 11 pt or 10 pt one keeps its own (`tables-layout`
	// s21, s32, s37 and the #353 report).
	for (let i = 0; i < FONT_SIZE_KEYS.length; i++) {
		const key = FONT_SIZE_KEYS[i]!;
		const paragraphSize = paragraphStyle?.[key];
		const tableSize = tableStyle?.[key];
		const useTableSize =
			tableSize !== undefined &&
			!context.overrideTableStyleFontSizeAndJustification &&
			paragraph?.fontSizeFromDefault[key] &&
			paragraphSize === 12;
		const styleSize = useTableSize ? tableSize : (paragraphSize ?? tableSize);
		const size = run[key] ?? characterStyle?.[key] ?? styleSize ?? docDefaults[key];
		if (size !== undefined) result[key] = size;
	}
	return result;
}
