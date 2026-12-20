// Word draws text without ligatures unless its run asks for them (w14:ligatures). Print Layout draws
// every fragment with its own setting, so the default matters for the page and the flow view's
// panes, which sit beside the paper and set their own font; the font shorthand resets the setting
// for each of them, so each carries it, and a run shown in Original review mode must not reset it.
import { describe, expect, it } from 'vitest';
import documentCss from './styles/document.css?raw';
import printCss from './styles/print.css?raw';
import { NEUTRAL_FORMAT } from './review-run-marks';

const rule = (css: string, selector: string) =>
	new RegExp(`(^|\\n)${selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*\\{([^}]*)\\}`).exec(
		css,
	)?.[2] ?? '';

describe('no ligatures unless the run asks for them', () => {
	it('turns the browser default off on the page and the paper, so unstyled text has none', () => {
		const off = /font-variant-ligatures:\s*none/;
		expect(rule(printCss, '.dve-print-page')).toMatch(off);
		expect(rule(documentCss, '.dve-paper')).toMatch(off);
		expect(rule(documentCss, '.dve-header,\n.dve-footer')).toMatch(off);
		expect(rule(documentCss, '.dve-notes')).toMatch(off);
	});

	it('lets a run shown in Original review mode keep the default', () => {
		// A font-variant shorthand would reset ligatures to the browser's default.
		expect(NEUTRAL_FORMAT).not.toMatch(/font-variant:/);
	});
});
