import { parseFormatting } from './paragraph-styles';
import { readStyleMetadata } from './style-metadata';
import { parsePercentageShading } from './percentage-shading';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type {
	TableStyleCellFormatting,
	TableConditionalRegion,
	TableStyleCatalog,
	TableStyleConditionalFormatting,
	TableStyleDefinition,
} from './table-model';
import { children, first, getW, parseXml, type XmlElement } from './xml';
import { parseRunProperties } from './run-properties';
import { inheritanceCycleEntries } from './style-inheritance';
import { parseCellMargins } from './table-margins';
import { parseShadingFill, parseShadingThemeFill, parseTableBorders } from './table-borders';
import { readTableJustification } from './table-justification';
import { onOffElement, parseSignedTwips, parseUnsignedInteger } from './simple-types';
import { isStTblStyleOverrideType, isStVerticalJc } from './generated/wml-simple-types';

/** The `w:tcPr` values a table style or one of its regions gives the cells it covers. */
function cellFormatting(tcPr: XmlElement | undefined): TableStyleCellFormatting {
	const result: TableStyleCellFormatting = {};
	const shd = first(tcPr, 'shd');
	const fill = parseShadingFill(shd);
	if (fill) result.shadingFill = fill;
	const pattern = parsePercentageShading(shd);
	if (pattern) result.percentageShading = pattern;
	const themeFill = parseShadingThemeFill(shd);
	if (themeFill) result.shadingThemeFill = themeFill;
	const vAlign = getW(first(tcPr, 'vAlign'), 'val');
	if (vAlign && isStVerticalJc(vAlign)) result.verticalAlign = vAlign;
	const margins = parseCellMargins(first(tcPr, 'tcMar'));
	if (margins) result.margins = margins;
	return result;
}

/** `w:tblStyleRowBandSize` or `w:tblStyleColBandSize`: a band size, or `undefined`. */
const bandSize = (element: XmlElement | undefined) => parseUnsignedInteger(getW(element, 'val'));

function conditionalFormatting(block: XmlElement): TableStyleConditionalFormatting {
	const tcPr = first(block, 'tcPr');
	const result: TableStyleConditionalFormatting = cellFormatting(tcPr);
	const borders = parseTableBorders(first(tcPr, 'tcBorders'));
	if (borders) result.cellBorders = borders;
	const tblPr = first(block, 'tblPr');
	const tblBorders = parseTableBorders(first(tblPr, 'tblBorders'));
	if (tblBorders) result.borders = tblBorders;
	const cellMargins = parseCellMargins(first(tblPr, 'tblCellMar'));
	if (cellMargins) result.cellMargins = cellMargins;
	const run = parseRunProperties(first(block, 'rPr'));
	if (Object.keys(run).length) result.run = run;
	const paragraph = parseFormatting(first(block, 'pPr'));
	if (Object.keys(paragraph).length) result.paragraph = paragraph;
	const header = onOffElement(first(first(block, 'trPr'), 'tblHeader'));
	if (header !== undefined) result.header = header;
	return result;
}

/** Parses `styles.xml` table styles, including `w:tblStylePr` conditional formatting regions. */
export function parseTableStyleCatalog(xml: string | XmlElement): TableStyleCatalog {
	const root = typeof xml === 'string' ? parseXml(xml).documentElement : xml;
	const styles = Object.create(null) as Record<string, TableStyleDefinition>;
	for (const element of children(root, 'style')) {
		if (getW(element, 'type') !== 'table') continue;
		const id = getW(element, 'styleId');
		if (!id) continue;
		const tblPr = first(element, 'tblPr');
		const borders = parseTableBorders(first(tblPr, 'tblBorders'));
		const pPr = first(element, 'pPr');
		const rPr = first(element, 'rPr');
		// The style's own `w:tblPr/w:shd`: only shading can be there.
		const shading = cellFormatting(tblPr);
		const cellMargins = parseCellMargins(first(tblPr, 'tblCellMar'));
		const cell = cellFormatting(first(element, 'tcPr'));
		const indentTwips = parseSignedTwips(getW(first(tblPr, 'tblInd'), 'w'));
		const rowBandSize = bandSize(first(tblPr, 'tblStyleRowBandSize'));
		const colBandSize = bandSize(first(tblPr, 'tblStyleColBandSize'));
		const conditional: Partial<Record<TableConditionalRegion, TableStyleConditionalFormatting>> =
			{};
		for (const block of children(element, 'tblStylePr')) {
			const type = getW(block, 'type');
			if (isStTblStyleOverrideType(type)) conditional[type] = conditionalFormatting(block);
		}
		styles[id] = {
			...readStyleMetadata(element, id),
			...(borders ? { borders } : {}),
			...shading,
			...(pPr && { paragraphFormatting: parseFormatting(pPr) }),
			...(rPr && { runFormatting: parseRunProperties(rPr) }),
			...(cellMargins ? { cellMargins } : {}),
			...(indentTwips !== undefined ? { indentTwips } : {}),
			...readTableJustification(tblPr, first(element, 'trPr')),
			...(rowBandSize !== undefined ? { rowBandSize } : {}),
			...(colBandSize !== undefined ? { colBandSize } : {}),
			...(Object.keys(cell).length ? { cellFormatting: cell } : {}),
			conditional,
		};
	}
	const warnings = inheritanceCycleEntries(styles).map(
		(id) => `Table style inheritance cycle detected at "${id}"; cyclic inheritance is ignored.`,
	);
	return { styles, warnings };
}
