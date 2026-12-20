import type { Table } from './model';
import { isStJcTable } from './generated/wml-simple-types';
import { enumValue } from './parse-diagnostics';
import { onOffElement } from './simple-types';
import { first, getW, type XmlElement } from './xml';

/**
 * `w:tblPr/w:jc` as the exact value and the physical alignment it gives (`w:bidiVisual` aware).
 * A table style also takes its alignment from its row properties' `w:jc` (`trPr`), which wins over
 * `w:tblPr/w:jc` when both are set.
 */
export function readTableJustification(
	tblPr: XmlElement | undefined,
	trPr?: XmlElement | undefined,
): Pick<Table, 'justification' | 'alignment'> {
	const justification =
		(trPr
			? enumValue(isStJcTable, getW(first(trPr, 'jc'), 'val'), 'table style w:trPr/w:jc')
			: undefined) ?? enumValue(isStJcTable, getW(first(tblPr, 'jc'), 'val'), 'w:tblPr/w:jc');
	if (!justification) return {};
	const rtl = onOffElement(first(tblPr, 'bidiVisual')) === true;
	const alignment =
		justification === 'start'
			? rtl
				? 'right'
				: 'left'
			: justification === 'end'
				? rtl
					? 'left'
					: 'right'
				: justification;
	return { justification, alignment };
}
