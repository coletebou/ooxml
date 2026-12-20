// SmartArt in the Word editor: Insert > SmartArt, the SmartArt Design commands and the shared text
// pane (`SmartArtTextPaneController`, which Excel uses too), wired to the core's editing
// operations. The layout, colour and quick-style definitions a new or re-laid-out diagram needs
// come from `ooxml-core/diagram/builtin`, loaded on first use (its 176 layouts are large), and travel
// in the diagram itself (`layoutSource`), so a shared session syncs them with the document and the
// save writes them from there. They are not staged as pending media, which a shared session
// publishes through the picture-only media channel and refuses. The controller itself loads with the
// SmartArt UI (`smartart-kit.ts`); until then the editor holds `smartart-slot.ts`.
import type { EditorView } from 'prosemirror-view';
import type { DiagramInsertPreset } from 'ooxml-core/diagram/ui';
import { changeDocxDiagramLayout, createDocxDiagram, formatDocxDiagram } from 'ooxml-core/docx';
import { SmartArtTextPaneController } from '../smartart/text-pane-controller';
import type { RibbonAction } from './ribbon-action';
import { focusView } from './focus-view';
import { translate, type EditorLocale, type LocalizationKey } from './localization';
import {
	insertDiagram,
	replaceDiagram,
	runDiagramEdit,
	setDiagramNodeText,
} from './smartart-commands';
import { selectedDiagram } from './smartart-selection';
import { createSmartArtDialog, type SmartArtDialog } from './smartart-dialog';

type SmartArtKey = Extract<RibbonAction, { type: 'smartArt' }>['key'];

export interface SmartArtHost {
	view(): EditorView | undefined;
	/** The editable content width in CSS pixels; a new diagram is fitted to it. */
	contentWidth(): number;
	reportError(error: Error): void;
	refresh(): void;
}

/** Word's default SmartArt size, 6 by 3.5 inches. */
const DEFAULT_SIZE = { width: 576, height: 336 };
let serial = 0;

export class SmartArtController {
	readonly dialog: SmartArtDialog;
	private readonly text: SmartArtTextPaneController;
	private locale: EditorLocale = 'en';
	/** Whether the last pane edit came from a ribbon command (focus returns to the document). */
	private refocus = false;

	/**
	 * `placed` holds the text pane and dialog elements the editor mounted before this module loaded
	 * (`smartart-slot.ts`); the controller adopts them instead of creating its own.
	 */
	constructor(
		private readonly host: SmartArtHost,
		placed: { pane?: HTMLElement; dialog?: HTMLElement } = {},
	) {
		this.dialog = createSmartArtDialog(() => focusView(host.view()), placed.dialog);
		this.text = new SmartArtTextPaneController(
			document,
			{
				nodes: () => {
					const view = host.view();
					return view ? selectedDiagram(view.state)?.diagram.nodes : undefined;
				},
				edit: (edit) => {
					const view = host.view();
					const nodeId = view ? runDiagramEdit(view, edit) : undefined;
					if (this.refocus) focusView(view);
					return nodeId;
				},
				setText: (id, text) => {
					const view = host.view();
					if (view) setDiagramNodeText(view, id, text);
				},
				toggled: (open) => {
					host.refresh();
					if (!open) focusView(host.view());
				},
			},
			'dve-smartart-text-pane',
			placed.pane,
		);
	}

	get pane(): HTMLElement {
		return this.text.pane;
	}

	get textPaneOpen(): boolean {
		return this.text.open;
	}

	/** Handles the SmartArt actions; returns false for everything else. */
	handle(action: RibbonAction): boolean {
		if (action.type === 'smartArtFormat') {
			const view = this.host.view();
			const selected = view && selectedDiagram(view.state);
			if (view?.editable && selected) {
				const next = formatDocxDiagram(selected.diagram, action.change);
				if (next !== selected.diagram) replaceDiagram(view, selected.pos, next);
			}
			return true;
		}
		if (action.type === 'insertSmartArt') {
			if (this.host.view()?.editable) this.dialog.open((preset) => void this.insert(preset));
			return true;
		}
		if (action.type !== 'smartArt') return false;
		this.run(action.key);
		return true;
	}

	/**
	 * Text typed while the SmartArt itself is selected goes to the end of a node (the text pane's,
	 * else the first) and the text pane opens on it with the caret after it, so the next keys type
	 * there. Without this the keystroke replaced the whole diagram.
	 */
	typeInto(text: string): void {
		const view = this.host.view();
		const selected = view && selectedDiagram(view.state);
		if (!view?.editable || !selected) return;
		const id = this.text.paneNode() ?? selected.diagram.nodes[0]?.id;
		const node = selected.diagram.nodes.find((candidate) => candidate.id === id);
		if (node) {
			setDiagramNodeText(view, node.id, node.text + text);
			this.text.select(node.id);
		}
		if (!this.text.open) this.text.setOpen(true);
		else this.text.pane.focusSelected();
		const input = this.text.pane.shadowRoot?.querySelector<HTMLInputElement>(
			`input[data-node="${CSS.escape(id ?? '')}"]`,
		);
		input?.setSelectionRange(input.value.length, input.value.length);
	}

	private run(key: SmartArtKey): void {
		const view = this.host.view();
		if (!view || !selectedDiagram(view.state)) return;
		if (key === 'textPane') {
			this.text.setOpen(!this.text.open);
			return;
		}
		if (key === 'changeLayout') {
			this.dialog.open((preset) => void this.relayout(preset), undefined);
			return;
		}
		this.refocus = true;
		try {
			this.text.runCommand(key);
		} finally {
			this.refocus = false;
		}
	}

	private async definitions() {
		return import('ooxml-core/diagram/builtin');
	}

	private async insert(preset: DiagramInsertPreset): Promise<void> {
		const view = this.host.view();
		if (!view?.editable) return;
		try {
			const builtin = await this.definitions();
			const layoutId = builtin.builtinLayoutIdForPreset(preset.layout);
			if (!layoutId)
				throw new Error(translate(this.locale, 'The SmartArt layouts could not be loaded.'));
			const width = Math.min(DEFAULT_SIZE.width, Math.max(96, this.host.contentWidth()));
			const height = Math.round((DEFAULT_SIZE.height * width) / DEFAULT_SIZE.width);
			const partSuffix = `-dve-${Date.now().toString(36)}-${++serial}`;
			const diagram = createDocxDiagram({
				layoutId,
				layoutSource: {
					layoutXml: builtin.loadBuiltinSmartArtLayoutXml(layoutId),
					colorsXml: builtin.BUILTIN_SMARTART_COLORS_XML,
					quickStyleXml: builtin.BUILTIN_SMARTART_QUICK_STYLE_XML,
				},
				family: preset.family,
				colorsId: builtin.BUILTIN_SMARTART_COLORS_ID,
				quickStyleId: builtin.BUILTIN_SMARTART_QUICK_STYLE_ID,
				// Word starts every shape empty, showing its "[Text]" placeholder.
				items: preset.defaultItems.map(() => ''),
				widthPx: width,
				heightPx: height,
				partSuffix,
			});
			insertDiagram(view, {
				relId: '',
				partName: '',
				contentType: 'application/octet-stream',
				widthPx: width,
				heightPx: height,
				unsupported: 'SmartArt',
				diagram,
			});
			this.text.select(diagram.nodes[0]?.id ?? null);
			focusView(view);
		} catch (error) {
			this.host.reportError(error instanceof Error ? error : new Error(String(error)));
		}
	}

	private async relayout(preset: DiagramInsertPreset): Promise<void> {
		const view = this.host.view();
		const selected = view && selectedDiagram(view.state);
		const layoutPart = selected?.diagram.parts.layout?.partName;
		if (!view?.editable || !selected || !layoutPart) return;
		try {
			const builtin = await this.definitions();
			const layoutId = builtin.builtinLayoutIdForPreset(preset.layout);
			if (!layoutId)
				throw new Error(translate(this.locale, 'The SmartArt layouts could not be loaded.'));
			const next = changeDocxDiagramLayout(
				selected.diagram,
				layoutId,
				preset.family,
				builtin.loadBuiltinSmartArtLayoutXml(layoutId),
			);
			if (next === selected.diagram) return;
			replaceDiagram(view, selected.pos, next);
			this.sync();
			focusView(view);
		} catch (error) {
			this.host.reportError(error instanceof Error ? error : new Error(String(error)));
		}
	}

	/** Shows the text pane for the selected diagram while it is open. */
	sync(): void {
		this.text.sync();
	}

	setLocale(locale: EditorLocale): void {
		this.locale = locale;
		this.dialog.setLocale(locale);
		this.text.setLabels((key) => translate(locale, key as LocalizationKey));
	}

	/** A new document: no current node, and the text pane closed. */
	reset(): void {
		if (this.dialog.isOpen) this.dialog.close();
		this.text.reset();
	}
}
