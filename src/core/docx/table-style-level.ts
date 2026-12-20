import type { Table } from './model';
import type { TableStyleCatalog, TableStyleDefinition } from './table-model';
import { cachedResolver, chainResolver, defaultStyleId, mergeDefined } from './style-inheritance';

type TableLevel = Pick<TableStyleDefinition, 'indentTwips' | 'alignment' | 'justification'>;
const tableLevelResolvers = new WeakMap<
	object,
	(id: string | undefined) => TableLevel | undefined
>();

/**
 * The indent and alignment a table takes from its style (`w:tblPr/w:tblInd` and `w:jc` of the
 * style chain, else of the default table style) where its own `w:tblPr` sets none (measured,
 * `tables-layout` s09/s22).
 */
export function resolveTableLevelProperties(
	table: Pick<Table, 'style' | 'indentTwips' | 'alignment' | 'justification' | 'bidiVisual'>,
	catalog: TableStyleCatalog | undefined,
): TableLevel {
	const own: TableLevel = {
		...(table.indentTwips !== undefined ? { indentTwips: table.indentTwips } : {}),
		...(table.alignment !== undefined ? { alignment: table.alignment } : {}),
		...(table.justification !== undefined ? { justification: table.justification } : {}),
	};
	if (!catalog || (own.indentTwips !== undefined && own.alignment !== undefined)) return own;
	const resolve = cachedResolver(tableLevelResolvers, catalog.styles, () =>
		chainResolver<TableStyleDefinition, TableLevel>(
			catalog.styles,
			({ indentTwips, alignment, justification }) => ({
				...(indentTwips !== undefined ? { indentTwips } : {}),
				...(alignment !== undefined ? { alignment } : {}),
				...(justification !== undefined ? { justification } : {}),
			}),
			mergeDefined,
			{},
		),
	);
	// A table that names no style, or one the document does not define, takes the default table
	// style's (Word centres it under a default style with `w:jc` center).
	const styleId =
		table.style && Object.hasOwn(catalog.styles, table.style)
			? table.style
			: defaultStyleId(catalog.styles);
	const styled = resolve(styleId) ?? {};
	// A right-to-left table (`w:bidiVisual`) reads its style's `start` and `end` as right and left,
	// as for the table's own `w:jc`.
	const styledAlignment =
		styled.justification === 'start'
			? table.bidiVisual
				? 'right'
				: 'left'
			: styled.justification === 'end'
				? table.bidiVisual
					? 'left'
					: 'right'
				: styled.alignment;
	const alignment = own.alignment ?? styledAlignment;
	const justification = own.alignment !== undefined ? own.justification : styled.justification;
	const indentTwips = own.indentTwips ?? styled.indentTwips;
	return {
		...(indentTwips !== undefined ? { indentTwips } : {}),
		...(alignment !== undefined ? { alignment } : {}),
		...(justification !== undefined ? { justification } : {}),
	};
}

/** Does the table take a table style: its own, or the document's default table style? */
export function hasTableStyle(
	table: Pick<Table, 'style'>,
	catalog: TableStyleCatalog | undefined,
): boolean {
	if (!catalog) return false;
	return Boolean(
		(table.style && catalog.styles[table.style]) || defaultStyleId(catalog.styles) !== undefined,
	);
}
