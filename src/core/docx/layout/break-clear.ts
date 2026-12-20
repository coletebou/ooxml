import type { LayoutRun } from './input';

/** What the flow knows of a line: where it starts in the paragraph and how tall it is. */
interface FlowLine {
	yPx: number;
	heightPx: number;
	gapBeforePx?: number;
}

/**
 * A paragraph that ends with a line break of `w:br w:clear="all"` restarts its text below every floating object
 * beside it: the gap, from the top of the paragraph's last line, to the lowest bottom of the objects that reach that
 * line, else `undefined`. Word draws the line (and the space after the paragraph) under a floating table this way,
 * whatever the compatibility mode. Only `all` is handled; a break inside the paragraph is not.
 */
export function clearedGapAfterBreak(
	runs: readonly LayoutRun[],
	lines: readonly FlowLine[],
	exclusions: readonly { yPx: number; heightPx: number }[],
	topPx: number,
): { lineYPx: number; heightPx: number; gapPx: number } | undefined {
	const trailing = [...runs].reverse().find((run) => run.text || run.object || run.breakAfter);
	const last = lines.at(-1);
	if (trailing?.breakClear !== 'all' || trailing.text !== '\n' || !last || lines.length < 2)
		return undefined;
	if (last.gapBeforePx) return undefined;
	const lineYPx = lines
		.slice(0, -1)
		.reduce((sum, line) => sum + (line.gapBeforePx ?? 0) + line.heightPx, 0);
	const lineTop = topPx + lineYPx;
	let bottom = lineTop;
	for (const item of exclusions) {
		const itemBottom = item.yPx + item.heightPx;
		if (item.yPx < lineTop + last.heightPx && itemBottom > lineTop)
			bottom = Math.max(bottom, itemBottom);
	}
	const gapPx = bottom - lineTop;
	return gapPx > 1e-6 ? { lineYPx, heightPx: last.heightPx, gapPx } : undefined;
}
