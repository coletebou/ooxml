// @vitest-environment jsdom
// The editor draws a TOC field's entries without their Hyperlink character style, as Word does,
// and a link outside the field still in it (see core run-formatting.ts).
import { createDocument } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { describe, expect, it } from 'vitest';
import { modelToDoc } from './model-adapter';
import { runStylesPlugin } from './run-styles';

describe('table of contents entries in the editor', () => {
	it('draws a TOC entry plain and a link outside the TOC in the Hyperlink style', () => {
		const model = createDocument();
		model.characterStyles = {
			docDefaults: {},
			styles: {
				Hyperlink: {
					id: 'Hyperlink',
					type: 'character',
					name: 'Hyperlink',
					formatting: { underline: true, color: '#0563C1' },
				},
			},
			warnings: [],
		};
		const toc = 'TOC \\o "1-3" \\h \\z \\u';
		model.blocks = [
			{
				type: 'paragraph',
				id: 'entry',
				runs: [
					{ text: '', fieldChar: 'begin' },
					{ text: '', fieldCode: ` ${toc} ` },
					{ text: '', fieldChar: 'separate' },
					{
						text: 'Introduction',
						style: 'Hyperlink',
						field: { instr: toc },
						link: { anchor: '_Toc1' },
					},
					{ text: '', fieldChar: 'end' },
				],
			},
			{
				type: 'paragraph',
				id: 'outside',
				runs: [{ text: 'Outside', style: 'Hyperlink', link: { anchor: '_Toc1' } }],
			},
		];
		const view = new EditorView(document.createElement('div'), {
			state: EditorState.create({
				doc: modelToDoc(model),
				plugins: [runStylesPlugin(() => model)],
			}),
		});
		// The run-style decoration is the span right around the text.
		const styled = (text: string) =>
			[...view.dom.querySelectorAll<HTMLElement>('span')].find(
				(element) => element.textContent === text && !element.querySelector('span'),
			);
		expect(styled('Introduction')?.style.textDecorationLine ?? '').toBe('');
		expect(styled('Outside')?.style.textDecorationLine).toBe('underline');
		view.destroy();
	});
});
