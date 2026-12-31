import { describe, expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

describe('WORKDAY past the last Excel date', () => {
	it('reports #NUM! after 9999-12-31', () => {
		expect(calc('WORKDAY(DATE(9999,12,31),1)')).toEqual(E.NUM);
		expect(calc('WORKDAY(DATE(9999,12,27),100)')).toEqual(E.NUM);
		expect(calc('WORKDAY.INTL(DATE(9999,12,31),1,"0000000")')).toEqual(E.NUM);
	});

	it('still reaches the last date and steps back from it', () => {
		// 9999-12-31 is a Friday.
		expect(calc('WORKDAY(DATE(9999,12,29),2)')).toBe(2958465);
		expect(calc('WORKDAY(DATE(9999,12,31),-1)')).toBe(2958464);
		expect(calc('WORKDAY(DATE(2024,1,5),1)')).toBe(45299);
	});
});

describe('FIXED and DOLLAR beyond 15 significant digits', () => {
	it('pads with zeros instead of showing binary digits', () => {
		expect(calc('FIXED(0.1,20)')).toBe('0.10000000000000000000');
		expect(calc('FIXED(-1234.567,15)')).toBe('-1,234.567000000000000');
		expect(calc('FIXED(123456789012345,2)')).toBe('123,456,789,012,345.00');
		expect(calc('DOLLAR(1.1,18)')).toBe('$1.100000000000000000');
	});

	it('keeps ordinary rounding and zero', () => {
		expect(calc('FIXED(1.005,2)')).toBe('1.01');
		expect(calc('FIXED(1234.567,-1)')).toBe('1,230');
		expect(calc('FIXED(1234.567,1,TRUE)')).toBe('1234.6');
		expect(calc('FIXED(0,3)')).toBe('0.000');
		expect(calc('FIXED(999.9999,2)')).toBe('1,000.00');
	});
});
