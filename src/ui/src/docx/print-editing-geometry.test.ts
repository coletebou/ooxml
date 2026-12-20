// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import { glyphRect } from './print-editing-geometry';

function tab(leader: boolean) {
	const element = document.createElement('span');
	if (leader) element.classList.add('dve-print-leader');
	element.dataset.sourceStart = '1';
	element.dataset.sourceEnd = '2';
	// A tab leader's text is its dots, not the tab's source characters.
	element.textContent = '.....';
	vi.spyOn(element, 'getBoundingClientRect').mockReturnValue(new DOMRect(40, 0, 120, 20));
	return element;
}

describe('glyphRect of a tab leader', () => {
	it('puts the caret at the ends of the tab box, not of its dots', () => {
		const createRange = vi.spyOn(document, 'createRange');
		const dots = tab(true);
		expect(glyphRect(dots, 1).left).toBe(40);
		expect(glyphRect(dots, 2).left).toBe(160);
		expect(createRange).not.toHaveBeenCalled();
		createRange.mockRestore();
	});

	it('still measures the text of an ordinary fragment through a range', () => {
		const createRange = vi.spyOn(document, 'createRange');
		glyphRect(tab(false), 2);
		expect(createRange).toHaveBeenCalled();
		createRange.mockRestore();
	});
});
