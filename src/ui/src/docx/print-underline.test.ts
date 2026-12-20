// @vitest-environment jsdom
// Forms draw fill-in lines with underlined spaces or an underlined tab after a label, and Word
// underlines them. Print Layout draws each piece of a line as its own positioned element, and the
// browser skips underlining spaces at the start and end of a line by default, so a piece holding only
// spaces lost its underline; a tab holds no text.
import { describe, expect, it } from 'vitest';
import type { LayoutLine, LayoutResult } from 'ooxml-core/docx/layout';
import printCss from './styles/print.css?raw';
import { renderPrintLayout } from './print-layout';

function render(fragments: LayoutLine['fragments']) {
	const result: LayoutResult = {
		approximations: [],
		pages: [
			{
				index: 0,
				sectionIndex: 0,
				pageInSection: 0,
				widthPx: 300,
				heightPx: 200,
				marginTopPx: 10,
				marginRightPx: 10,
				marginBottomPx: 10,
				marginLeftPx: 10,
				columns: [
					{
						xPx: 0,
						widthPx: 280,
						blocks: [
							{
								kind: 'paragraph',
								blockId: 'p1',
								yPx: 0,
								heightPx: 20,
								lines: [{ yPx: 0, heightPx: 20, sourceStart: 0, sourceEnd: 20, fragments }],
							},
						],
					},
				],
			},
		],
	};
	return [
		...renderPrintLayout(result).element.querySelectorAll<HTMLElement>('.dve-print-line > *'),
	];
}

const rule = (selector: string) =>
	new RegExp(`(^|\\n)${selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*\\{([^}]*)\\}`).exec(
		printCss,
	)?.[2] ?? '';

const decoration = (el: HTMLElement | undefined) => ({
	line: el!.style.textDecorationLine,
	style: el!.style.getPropertyValue('text-decoration-style'),
	thickness: el!.style.getPropertyValue('text-decoration-thickness'),
	color: el!.style.getPropertyValue('text-decoration-color'),
});

const piece = (extra: Partial<LayoutLine['fragments'][number]>, text = '') => ({
	text,
	xPx: 40,
	widthPx: 80,
	runIndex: 0,
	sourceStart: 5,
	sourceEnd: 5 + Math.max(1, text.length),
	...extra,
});

describe('underlined spaces and tabs in Print Layout', () => {
	it('lets the browser underline the spaces of a piece that holds only spaces', () => {
		expect(rule('.dve-print-line > span')).toMatch(/text-decoration-skip-spaces:\s*none/);
		const [label, spaces] = render([
			piece({ xPx: 0, widthPx: 40, sourceStart: 0 }, 'Label'),
			piece({ widthPx: 16, underline: true }, '  '),
		]);
		expect(label!.style.textDecorationLine).toBe('');
		expect(spaces!.style.textDecorationLine).toBe('underline');
	});

	it('fills an underlined tab with spaces clipped to its width', () => {
		const [tab] = render([piece({ underline: true })]);
		expect(tab!.style.width).toBe('80px');
		expect(tab!.style.overflow).toBe('hidden');
		expect(tab!.style.textDecorationLine).toBe('underline');
		// The spaces sit in a child element, so caret and click mapping keep using the tab's own box.
		expect(tab!.firstChild?.nodeType).toBe(Node.ELEMENT_NODE);
		expect(tab!.textContent).toMatch(/^ {20,}$/);
	});

	it('fills a struck-through tab the same way', () => {
		const [tab] = render([piece({ strike: true })]);
		expect(tab!.style.textDecorationLine).toBe('line-through');
		expect(tab!.textContent).toMatch(/^ {20,}$/);
	});

	it('lets a leader draw its own line under an underlined tab', () => {
		const [tab] = render([piece({ underline: true, leader: 'heavy' })]);
		expect(tab!.style.borderBottom).toContain('solid');
		expect(tab!.childNodes).toHaveLength(0);
	});

	it('lets an underscore leader draw its own characters under an underlined tab', () => {
		// An underscore leader is characters on the leader grid (a heavy one is a rule).
		const [tab] = render([piece({ underline: true, leader: 'underscore' })]);
		expect(tab!.textContent).toMatch(/^_+$/);
		expect(tab!.childElementCount).toBe(0);
	});

	it('fills a tab with condensed spacing across its whole width, unselectable', () => {
		const [plain] = render([piece({ underline: true })]);
		const [condensed] = render([piece({ underline: true, characterSpacingPx: -1 })]);
		const fill = condensed!.firstElementChild as HTMLElement;
		// Each space is narrower, so more of them cover the same width.
		expect(fill.textContent!.length).toBeGreaterThan(plain!.firstElementChild!.textContent!.length);
		expect(fill.style.userSelect).toBe('none');
	});

	it('leaves a tab that is not underlined or struck through empty', () => {
		const [tab] = render([piece({})]);
		expect(tab!.childNodes).toHaveLength(0);
	});
});

describe('underlines through descenders in Print Layout', () => {
	// Word draws an underline as one unbroken line, through the descenders of letters such as g, p and
	// y. Browsers break an underline around descenders by default (text-decoration-skip-ink: auto), so
	// every underlined word with a descender looked broken.
	it('draws underlines without breaking around descenders', () => {
		expect(rule('.dve-print-line > span')).toMatch(/text-decoration-skip-ink:\s*none/);
	});
});

describe('underline styles in Print Layout', () => {
	// Word draws an underline in its own style and color, and a double strikethrough as two lines.
	// Print Layout drew every one as a plain single line in the text color, and underlined the spaces
	// of a words-only underline.
	it.each([
		['double', 'double', ''],
		['thick', '', '0.09em'],
		['dotted', 'dotted', ''],
		['dottedHeavy', 'dotted', '0.09em'],
		['dash', 'dashed', ''],
		['dashedHeavy', 'dashed', '0.09em'],
		['dashLong', 'dashed', ''],
		['dotDash', 'dashed', ''],
		['dotDotDash', 'dashed', ''],
		['dashDotHeavy', 'dashed', '0.09em'],
		['wave', 'wavy', ''],
		['wavyHeavy', 'wavy', '0.09em'],
		['wavyDouble', 'wavy', ''],
	] as const)('draws a %s underline as Word does', (underlineStyle, style, thickness) => {
		const [el] = render([piece({ underline: true, underlineStyle }, 'Text')]);
		expect(decoration(el)).toMatchObject({ line: 'underline', style, thickness });
	});

	it('draws a single underline as before', () => {
		const [el] = render([piece({ underline: true }, 'Text')]);
		expect(decoration(el)).toEqual({ line: 'underline', style: '', thickness: '', color: '' });
	});

	it('draws the underline in its own color', () => {
		const [el] = render([piece({ underline: true, underlineColor: '#FF0000' }, 'Text')]);
		expect(decoration(el).color.replace(/\s/g, '').toLowerCase()).toMatch(
			/^(#ff0000|rgb\(255,0,0\))$/,
		);
	});

	it('keeps a struck run in the text color', () => {
		const [el] = render([
			piece({ underline: true, strike: true, underlineColor: '#FF0000' }, 'Text'),
		]);
		expect(decoration(el)).toMatchObject({ line: 'underline line-through', color: '' });
	});

	it('draws a double strikethrough as two lines', () => {
		const [double, single] = render([
			piece({ strike: true, doubleStrike: true }, 'Text'),
			piece({ strike: true }, 'Text'),
		]);
		expect(decoration(double)).toMatchObject({ line: 'line-through', style: 'double' });
		expect(decoration(single)).toMatchObject({ line: 'line-through', style: '' });
	});

	it('leaves the spaces of a words-only underline without a line', () => {
		const [word, space, tab] = render([
			piece({ underline: true, underlineStyle: 'words' }, 'Text'),
			piece({ underline: true, underlineStyle: 'words' }, '  '),
			piece({ underline: true, underlineStyle: 'words' }, ''),
		]);
		expect(word!.style.textDecorationLine).toBe('underline');
		expect(space!.style.textDecorationLine).toBe('');
		expect(tab!.style.textDecorationLine).toBe('');
		expect(tab!.childElementCount).toBe(0);
	});
});
