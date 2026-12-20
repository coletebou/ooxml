import { completedNoteStoryMinimum } from './table-note-completion';
import { independentNoteStories, measuredNoteReferences } from './table-note-stories';
import { cellContentBottom } from './table-content';
import type { LayoutParagraph, LayoutTable } from './input';
import type { LayoutFootnoteBox } from './result';
import type { RowLayout } from './table-layout';
import type { PageCursor } from './page-cursor';
import type { ReferenceFootnotes } from './reference-footnotes';
import { cellParagraphs } from './table-cell-layout';
import { widowControlEnabled } from './keep-rules';
import { paragraphWidowCut } from './table-widow-cuts';
interface RowReference {
	note: LayoutFootnoteBox;
	bottom: number;
	before: number;
	blockId: string;
}
/** Preview only the bounded visible prefix, avoiding repeated copies of a long row's tail. */
function prefix(
	row: RowLayout,
	cut: number,
	cellCuts?: readonly number[],
	paragraphCuts?: ReadonlyMap<string, number>,
): RowLayout {
	const cells = row.cells.map((cell, index) => {
		const padding = row.cellPadding?.[index]?.bottom ?? 0;
		const boxes = [];
		for (const box of cell) {
			const contentCut = (paragraphCuts?.get(box.blockId) ?? cellCuts?.[index] ?? cut) - padding;
			if (box.yPx >= contentCut + 1e-6) {
				if (!paragraphCuts?.size) break;
				continue;
			}
			if (box.yPx + box.heightPx + (box.tableFrameInsets?.bottom ?? 0) <= contentCut + 1e-6) {
				boxes.push(box);
				continue;
			}
			const lines = [];
			for (const line of box.lines) {
				if (
					box.yPx + line.yPx + line.heightPx + (box.tableFrameInsets?.bottom ?? 0) >
					contentCut + 1e-6
				)
					break;
				lines.push(line);
			}
			if (lines.length)
				boxes.push({ ...box, lines, heightPx: lines.at(-1)!.yPx + lines.at(-1)!.heightPx });
			// A nested row can have another paragraph beginning at the same y in its other cell.
			continue;
		}
		return boxes;
	});
	if (
		cells.every(
			(cell, index) =>
				cell.length === row.cells[index]!.length &&
				cell.every(
					(box, boxIndex) => box.lines.length === row.cells[index]![boxIndex]!.lines.length,
				),
		)
	)
		return row;
	return {
		...row,
		cells,
		heightPx: Math.max(
			0,
			...cells.map((cell, index) => cellContentBottom(cell, row.cellPadding?.[index]?.bottom ?? 0)),
		),
	};
}
export class TableFootnotes {
	private readonly paragraphs = new Map<string, LayoutParagraph>();
	/** The cell paragraphs that keep widow and orphan control (Word's default), by id. */
	private readonly widowParagraphs = new Set<string>();
	private readonly stories = new Map<string, string>();
	private readonly placed = new Set<string>();
	private readonly fragment = new Map<string, RowReference>();
	constructor(
		private readonly cursor: PageCursor,
		private readonly table: LayoutTable,
		private readonly height: () => number,
		private readonly resolve: ReferenceFootnotes,
	) {
		for (const row of table.rows) {
			const measured = measuredNoteReferences(row.cells.flatMap(cellParagraphs));
			for (const cell of row.cells) {
				for (const paragraph of cellParagraphs(cell)) {
					if (paragraph.footnotes?.length) this.paragraphs.set(paragraph.id, paragraph);
					if (widowControlEnabled(paragraph.widowControl)) this.widowParagraphs.add(paragraph.id);
				}
				for (const [id, group] of (measured ? independentNoteStories(cell) : undefined) ?? []) {
					this.stories.set(id, group);
				}
			}
		}
	}
	private references(row: RowLayout): RowReference[] {
		const refs = new Map<string, RowReference>();
		for (const cell of row.cells)
			for (const box of cell) {
				const source = this.paragraphs.get(box.blockId);
				if (!source) continue;
				for (const note of this.resolve(
					source,
					box.lines,
					(box.lines[0]?.sourceStart ?? 0) === 0,
				)) {
					if (this.placed.has(note.id)) continue;
					const line =
						box.lines.find((line) =>
							line.fragments.some(
								(fragment) => source.runs[fragment.runIndex]?.footnoteReferenceId === note.id,
							),
						) ?? box.lines[0];
					const bottom = Math.min(
						row.heightPx,
						box.yPx +
							(line?.yPx ?? 0) +
							(line?.heightPx ?? box.heightPx) +
							(box.tableFrameInsets?.bottom ?? 0),
					);
					const prior = refs.get(note.id);
					if (!prior || bottom < prior.bottom)
						refs.set(note.id, {
							note,
							bottom,
							blockId: box.blockId,
							before: box.yPx + (line?.yPx ?? 0) + (box.tableFrameInsets?.bottom ?? 0),
						});
				}
			}
		return [...refs.values()];
	}
	/** A consumed marker no longer constrains its story. Deferred markers stop just before
	 * their own line, allowing another pending story to use a different complete prefix. */
	private storyCut(
		pending: RowReference[],
		boxes: RowLayout['cells'][number],
		padding: number,
		cut: number,
		space: number,
		included: Set<string>,
	): number {
		const ids = new Set(boxes.map((box) => box.blockId));
		const refs = pending.filter((ref) => ids.has(ref.blockId));
		let limit = refs.some((ref) => included.has(ref.note.id)) ? Math.min(cut, space) : space;
		for (const ref of refs)
			if (!included.has(ref.note.id)) limit = Math.min(limit, ref.before + padding);
		return limit;
	}
	private hold(refs: Map<string, RowReference>, minimumBody = 0): void {
		const referenceBottom = Math.max(0, ...[...refs.values()].map((ref) => ref.bottom));
		const bodyHeight = Math.max(referenceBottom, minimumBody);
		this.cursor.holdFootnotes(
			this.table.id,
			[...refs.values()].map((ref) => ref.note),
			bodyHeight,
			this.cursor.usedColumnHeightPx + referenceBottom,
			'table',
		);
	}
	private holdCandidate(row: RowLayout, completionMinimum = 0): void {
		const refs = new Map(this.fragment);
		for (const ref of this.references(row))
			if (!refs.has(ref.note.id))
				refs.set(ref.note.id, { ...ref, bottom: this.height() + ref.bottom });
		const referenceBottom = Math.max(0, ...[...refs.values()].map((ref) => ref.bottom));
		const contentBottom =
			this.height() + Math.max(0, ...row.cells.map((cell) => cellContentBottom(cell)));
		const paddingBottom = Math.max(0, ...(row.cellPadding ?? []).map((padding) => padding.bottom));
		this.hold(
			refs,
			Math.max(
				completionMinimum,
				contentBottom <= referenceBottom + 1e-6
					? this.height() + row.heightPx
					: referenceBottom + paddingBottom,
			),
		);
	}
	/**
	 * Lowers each cell's cut so that widow and orphan control holds in its paragraphs, as `widowControlCellCuts` does
	 * for a table without notes: a cell moves only the lines the rule moves, and keeps its first line on the page.
	 * Cells whose paragraphs resume independently (`stories`) are cut by their own limits.
	 */
	private keepWidows(row: RowLayout, cellCuts: readonly number[]): number[] {
		return cellCuts.map((limit, index) => {
			const cell = row.cells[index]!;
			const padding = row.cellPadding?.[index]?.bottom ?? 0;
			let lowest = limit;
			for (const box of cell) {
				if (!this.widowParagraphs.has(box.blockId) || this.stories.has(box.blockId)) continue;
				if (this.movesMarker(box, limit - padding)) continue;
				const at = paragraphWidowCut(box, limit - padding);
				if (at !== undefined) lowest = Math.min(lowest, at + padding);
			}
			const first = cell[0]?.lines[0];
			const firstBottom = cell[0] && first ? cell[0].yPx + first.yPx + first.heightPx + padding : 0;
			return lowest >= firstBottom ? lowest : limit;
		});
	}
	/**
	 * Whether a line this cut leaves for the next page carries a note marker of the paragraph. Word keeps the cut
	 * the note's room gives there and does not carry a further line for widow control: a nine-line cell paragraph
	 * with its marker on the ninth line splits 8/1 beside its notes where the rule would give 7/2.
	 */
	private movesMarker(box: RowLayout['cells'][number][number], limit: number): boolean {
		const source = this.paragraphs.get(box.blockId);
		if (!source) return false;
		const bottom = box.tableFragmentBottomPx ?? box.tableFrameInsets?.bottom ?? 0;
		return box.lines.some(
			(line) =>
				box.yPx + line.yPx + line.heightPx + bottom > limit + 1e-6 &&
				line.fragments.some((fragment) => source.runs[fragment.runIndex]?.footnoteReferenceId),
		);
	}
	/**
	 * Whether the row needs the note-aware split. A row with no marker of its own, in a fragment that holds no
	 * note yet, has nothing to keep together with a note, so the ordinary split decides (it also knows how a page
	 * cuts a vertically merged cell; this one does not, and a note-free row beside a table's later note then ended
	 * its page early).
	 */
	concerns(row: RowLayout): boolean {
		if (this.fragment.size > 0) return true;
		if (this.references(row).length > 0) return true;
		this.cursor.holdFootnotes(this.table.id, [], 0);
		return false;
	}
	/** Largest complete prefix that keeps each new marker with available note content. */
	choose(
		row: RowLayout,
		atomic: boolean,
	):
		| { layout: RowLayout; cut: number; cellCuts?: number[]; paragraphCuts?: Map<string, number> }
		| undefined {
		this.cursor.holdFootnotes(this.table.id, [], 0);
		const available = this.cursor.remainingHeightPx() - this.height();
		if (row.heightPx <= available + 1e-6) {
			this.holdCandidate(row);
			if (row.heightPx <= this.cursor.remainingHeightPx() - this.height() + 1e-6)
				return { layout: row, cut: row.heightPx };
		}
		if (!atomic) {
			const independent = row.cells.some((cell) =>
				cell.some((box) => this.stories.has(box.blockId)),
			);
			// Resolve the long remaining row only once; candidate prefixes are bounded by the page.
			const pending = independent ? this.references(row) : [];
			const completing =
				(this.cursor.footnoteColumnCount === 2 || this.cursor.footnoteColumnCount === 3) &&
				pending.length === 1 &&
				!this.stories.has(pending[0]!.blockId)
					? completedNoteStoryMinimum(
							row,
							this.stories,
							new Set(pending.map((ref) => ref.blockId)),
							available,
						)
					: 0;

			const cuts = new Set<number>();
			for (const [index, cell] of row.cells.entries())
				for (const box of cell) {
					if (box.yPx > available + 1e-6) break;
					for (const line of box.lines) {
						const bottom =
							box.yPx +
							line.yPx +
							line.heightPx +
							(box.tableFrameInsets?.bottom ?? 0) +
							(row.cellPadding?.[index]?.bottom ?? 0);
						if (bottom > available + 1e-6) break;
						if (bottom > 0) cuts.add(bottom);
					}
				}
			for (const cut of [...cuts].sort((a, b) => b - a)) {
				const candidate = prefix(row, cut);
				const included = new Set(this.references(candidate).map((ref) => ref.note.id));
				const completion =
					completing > 0 && included.has(pending[0]?.note.id ?? '')
						? this.height() + completing
						: 0;
				this.holdCandidate(candidate, completion);
				if (candidate.heightPx <= this.cursor.remainingHeightPx() - this.height() + 1e-6) {
					// A delayed marker constrains its own cell; neighboring cells without references
					// can consume the remaining row space (native padded split-row behavior).
					const space = this.cursor.remainingHeightPx() - this.height();
					const cellCuts = this.keepWidows(
						row,
						row.cells.map((cell, index) =>
							independent
								? this.storyCut(
										pending,
										cell,
										row.cellPadding?.[index]?.bottom ?? 0,
										cut,
										space,
										included,
									)
								: cell.some((box) => this.paragraphs.has(box.blockId))
									? cut
									: space,
						),
					);
					const paragraphCuts = new Map<string, number>();
					for (const [index, cell] of row.cells.entries()) {
						const groups = new Map<string, typeof cell>();
						for (const box of cell) {
							const group = this.stories.get(box.blockId);
							if (group !== undefined) {
								const boxes = groups.get(group) ?? [];
								boxes.push(box);
								groups.set(group, boxes);
							}
						}
						for (const boxes of groups.values()) {
							const limit = this.storyCut(
								pending,
								boxes,
								row.cellPadding?.[index]?.bottom ?? 0,
								cut,
								space,
								included,
							);
							for (const box of boxes) paragraphCuts.set(box.blockId, limit);
						}
					}
					const expanded = prefix(row, cut, cellCuts, paragraphCuts);
					this.holdCandidate(expanded, completion);
					if (expanded.heightPx <= this.cursor.remainingHeightPx() - this.height() + 1e-6)
						return {
							layout: expanded,
							cut,
							cellCuts,
							...(paragraphCuts.size ? { paragraphCuts } : {}),
						};
					this.holdCandidate(candidate, completion);
					return { layout: candidate, cut };
				}
			}
		}
		this.holdFragment();
		return undefined;
	}
	add(row: RowLayout, repeated: boolean): void {
		if (repeated) return;
		for (const ref of this.references(row))
			if (!this.fragment.has(ref.note.id))
				this.fragment.set(ref.note.id, { ...ref, bottom: this.height() + ref.bottom });
	}
	holdFragment(): void {
		this.hold(this.fragment);
	}
	flushed(): void {
		for (const id of this.fragment.keys()) this.placed.add(id);
		this.fragment.clear();
	}
}
