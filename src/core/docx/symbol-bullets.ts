// List labels in Word's symbol fonts as Unicode text. A small table of the codes used as bullets,
// so the model and layout need not load the full glyph tables of `text/symbol-fonts.ts` (which
// these entries agree with, `symbol-bullets.test.ts`).
import { normaliseFamily } from '../text/symbol-font-names';

/**
 * Bullet codes (the byte of U+F0xx) of each symbol font, each followed by the Unicode picture it
 * draws. Word 16's PDF names Wingdings F0FC U+2713 (the shared table, for PowerPoint, has U+2714).
 * Wingdings F073 is a lozenge and F077 a small black diamond.
 */
const BULLETS: Readonly<Record<string, string>> = {
	symbol:
		'*\u2217-\u2212\u00a7\u2663\u00a8\u2666\u00a9\u2665\u00aa\u2660\u00ab\u2194\u00ac\u2190\u00ad\u2191\u00ae\u2192\u00af\u2193\u00b7\u2022',
	wingdings:
		'l\u25cfn\u25a0q\u2751s\u2b27v\u2756w\u2b25\u009f\u2022\u00a1\u25cb\u00a7\u25aa\u00a8\u25fb\u00aa\u2726\u00ab\u2605\u00d8\u27a2\u00e0\u2192\u00e8\u2794\u00f0\u21e8\u00fb\u2717\u00fc\u2713\u00fd\u2612\u00fe\u2611',
};

/** The bullets of `font` by code, or undefined for a font without a table. */
export function symbolBullets(font: string | undefined): Map<number, string> | undefined {
	const pairs = BULLETS[normaliseFamily(font)];
	if (pairs === undefined) return undefined;
	const table = new Map<number, string>();
	for (let at = 0; at < pairs.length; at += 2) table.set(pairs.charCodeAt(at), pairs[at + 1]!);
	return table;
}

/**
 * A list label as Unicode text. Bullets in Word's symbol fonts are codes that select the font's
 * pictures (U+F0xx, or a byte); without those fonts they render as missing glyphs, so each is
 * shown as its Unicode equivalent in `font`: Symbol F02D is a minus sign, F0AE an arrow,
 * Wingdings F0FC a check mark. A private-use bullet in another font is read as Word's bullet
 * library has it (Wingdings, then Symbol), else shown as `•`. A soft hyphen that is the whole text
 * of a label is a bullet that Word draws as a hyphen (#433), not an optional break point.
 */
export function displayListLabel(text: string, font?: string): string {
	const own = symbolBullets(font);
	let out = '';
	const soleSoftHyphen = text === '­';
	for (const char of text) {
		const code = char.charCodeAt(0);
		const privateUse = code >= 0xf000 && code <= 0xf0ff;
		const byte = privateUse ? code - 0xf000 : code;
		// A font with a table of its own does not borrow the other font's picture for a code it lacks
		// (Symbol's minus is not a Wingdings bullet), it shows the round bullet.
		out +=
			own?.get(byte) ??
			(privateUse
				? own
					? '\u2022'
					: (symbolBullets('Wingdings')!.get(byte) ??
						symbolBullets('Symbol')!.get(byte) ??
						'\u2022')
				: soleSoftHyphen
					? '-'
					: char);
	}
	return out;
}

/**
 * Symbol's advances, in 1/2048 em, for the bullet codes above and the space. Word lays a Symbol
 * bullet out at these widths, so a measurer that draws its Unicode picture in another face must not
 * use that face's width. Source, observable output only: the SymbolMT glyph widths in Word's PDFs
 * of the public corpus (space 0.250, F02D 0.549, F0AE 0.987, F0B7 0.460 em), with every code
 * measured through PowerPoint COM (`BoundWidth("H" + code + "H") - BoundWidth("HH")` at 100 pt).
 */
const SYMBOL_ADVANCES: ReadonlyMap<number, number> = new Map([
	[0x20, 512],
	[0x2a, 1024],
	[0x2d, 1124],
	[0xa7, 1541],
	[0xa8, 1541],
	[0xa9, 1541],
	[0xaa, 1541],
	[0xab, 2135],
	[0xac, 2020],
	[0xad, 1234],
	[0xae, 2020],
	[0xaf, 1234],
	[0xb7, 942],
]);

let symbolAdvanceByText: Map<string, number> | undefined;

/**
 * The width in em of `text` in `font` when the font is Symbol and every character is one of its
 * bullets (as its code, U+F0xx, or the Unicode picture `displayListLabel` shows) or a space;
 * otherwise undefined.
 */
export function symbolBulletWidthEm(text: string, font: string | undefined): number | undefined {
	if (!text || normaliseFamily(font) !== 'symbol') return undefined;
	if (!symbolAdvanceByText) {
		symbolAdvanceByText = new Map();
		const pictures = symbolBullets('Symbol')!;
		for (const [code, units] of SYMBOL_ADVANCES) {
			symbolAdvanceByText.set(String.fromCharCode(code), units);
			symbolAdvanceByText.set(String.fromCharCode(0xf000 + code), units);
			const picture = pictures.get(code);
			if (picture) symbolAdvanceByText.set(picture, units);
		}
	}
	let units = 0;
	for (const char of text) {
		const advance = symbolAdvanceByText.get(char);
		if (advance === undefined) return undefined;
		units += advance;
	}
	return units / 2048;
}
