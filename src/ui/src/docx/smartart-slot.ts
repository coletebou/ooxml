// Insert > SmartArt, the SmartArt Design commands and the SmartArt text pane, held by the editor
// before the SmartArt UI has loaded. The editor mounts the text pane and the dialog frame at once
// (empty and hidden); the controller (`smartart-controller.ts`, which brings the SmartArt engine)
// loads with the SmartArt UI on the first SmartArt command, and adopts both elements.
import { createDialogShell } from './dialog-shell';
import type { EditorLocale } from './localization';
import type { RibbonAction } from './ribbon-action';
import type { SmartArtController, SmartArtHost } from './smartart-controller';
import { loadSmartArtKit } from './smartart-loader';
import { selectedDiagramNode } from './smartart-selection';

/** The "Choose a SmartArt Graphic" dialog frame; the picker goes in once the UI has loaded. */
export const createSmartArtDialogShell = (): HTMLElement =>
	createDialogShell('Choose a SmartArt Graphic', 'dve-smartart-dialog');

const isSmartArtAction = (action: RibbonAction): boolean =>
	action.type === 'insertSmartArt' ||
	action.type === 'smartArt' ||
	action.type === 'smartArtFormat';

export class SmartArtSlot {
	/** The text pane: an `<office-ui-smartart-text-pane>` the controller defines and adopts. */
	readonly pane: HTMLElement;
	readonly dialog: { readonly element: HTMLElement };
	private controller: SmartArtController | undefined;
	private loading: Promise<SmartArtController> | undefined;
	private locale: EditorLocale = 'en';

	constructor(private readonly host: SmartArtHost) {
		this.pane = document.createElement('office-ui-smartart-text-pane');
		this.pane.className = 'dve-smartart-text-pane';
		this.pane.hidden = true;
		this.dialog = { element: createSmartArtDialogShell() };
	}

	get textPaneOpen(): boolean {
		return this.controller?.textPaneOpen ?? false;
	}

	/** Loads the SmartArt UI and its controller once. */
	load(): Promise<SmartArtController> {
		this.loading ??= loadSmartArtKit().then(
			({ SmartArtController }) => {
				const controller = new SmartArtController(this.host, {
					pane: this.pane,
					dialog: this.dialog.element,
				});
				controller.setLocale(this.locale);
				this.controller = controller;
				return controller;
			},
			(error: unknown) => {
				this.loading = undefined;
				throw error;
			},
		);
		return this.loading;
	}

	/** Handles the SmartArt actions (loading the UI on the first one); false for everything else. */
	handle(action: RibbonAction): boolean {
		if (!isSmartArtAction(action)) return false;
		if (this.controller) return this.controller.handle(action);
		this.load().then(
			(controller) => controller.handle(action),
			(error: unknown) =>
				this.host.reportError(error instanceof Error ? error : new Error(String(error))),
		);
		return true;
	}

	/**
	 * Typing while a SmartArt is selected types into one of its nodes (loading the SmartArt UI on
	 * first use) instead of replacing the diagram; false when none is selected.
	 */
	typeInto(text: string): boolean {
		const view = this.host.view();
		if (!view?.editable || !selectedDiagramNode(view.state)) return false;
		if (this.controller) this.controller.typeInto(text);
		else
			this.load().then(
				(controller) => controller.typeInto(text),
				(error: unknown) =>
					this.host.reportError(error instanceof Error ? error : new Error(String(error))),
			);
		return true;
	}

	/** Shows the text pane for the selected diagram while it is open. */
	sync(): void {
		this.controller?.sync();
	}

	setLocale(locale: EditorLocale): void {
		this.locale = locale;
		this.controller?.setLocale(locale);
	}

	/** A new document: no current node, and the text pane closed. */
	reset(): void {
		this.controller?.reset();
	}
}
