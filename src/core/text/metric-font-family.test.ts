import { describe, expect, it } from 'vitest';
import { metricFontFamily } from './metric-font-family';

// A table of contents number run names "Arial Bold", a full face name, whose font table entry is
// classed roman and has no alternate. Word draws it with Arial bold; the table's generic family
// (serif) must not win over the sans face its base name stands for.
describe('metricFontFamily with a full face name', () => {
	const roman = { generic: 'serif' };

	it('tries the base family and takes its generic family', () => {
		const stack = metricFontFamily('Arial Bold', roman);
		expect(stack).toContain('"Arial"');
		expect(stack).toContain('"Arimo"');
		expect(stack.endsWith('sans-serif')).toBe(true);
		expect(stack.startsWith('"Arial Bold"')).toBe(true);
	});

	it('keeps the table generic family for a name whose base is not a known face', () => {
		expect(metricFontFamily('Foo Bold', roman).endsWith('serif')).toBe(true);
		expect(metricFontFamily('Foo Bold', roman)).not.toContain('sans-serif');
	});

	it('does not change a family that is itself known', () => {
		expect(metricFontFamily('Arial Narrow', roman)).toContain('Liberation Sans Narrow');
		expect(metricFontFamily('Cambria', roman).endsWith('serif')).toBe(true);
	});

	it('puts the base family before its metric clones, so a machine that has it draws it', () => {
		expect(metricFontFamily('Arial Bold')).toBe(
			'"Arial Bold", "Arial", "Arimo", "Liberation Sans", sans-serif',
		);
		expect(metricFontFamily('Arial')).toBe('"Arial", "Arimo", "Liberation Sans", sans-serif');
		expect(metricFontFamily('Zapf Bold')).toBe('"Zapf Bold", sans-serif');
	});
});
