import { describe, expect, it } from 'vitest';
import { legacyPasswordHash, verifySheetPassword } from './protection';

/** The verifier as ECMA-376 Part 4, 14.7.1 states it: a 15-bit rotate per character, last first. */
function specHash(password: string): string {
	const rotate = (hash: number) => ((hash >> 14) & 1) | ((hash << 1) & 0x7fff);
	let hash = 0;
	for (let i = password.length - 1; i >= 0; i--) hash = rotate(hash) ^ password.charCodeAt(i);
	hash = rotate(hash) ^ password.length ^ 0xce4b;
	return hash.toString(16).toUpperCase().padStart(4, '0');
}

describe('legacy password hash length', () => {
	it('hashes short passwords to the known values', () => {
		expect(legacyPasswordHash('')).toBe('CE4B');
		expect(legacyPasswordHash('a')).toBe('CE88');
		expect(legacyPasswordHash('password')).toBe('83AF');
		expect(legacyPasswordHash('abcdefghijklmno')).toBe('C6BC');
		expect(legacyPasswordHash('abcdefghijklmnop')).toBe('C643');
	});

	it('keeps rotating within 15 bits for passwords of 24 characters and more', () => {
		expect(legacyPasswordHash('a'.repeat(24))).toBe('B213');
		expect(legacyPasswordHash('a'.repeat(25))).toBe('B611');
		expect(legacyPasswordHash('a'.repeat(32))).toBe('CF2D');
	});

	it('matches the published algorithm for every length Excel accepts', () => {
		for (let length = 0; length <= 255; length++) {
			const password = 'Correct horse battery staple~'.repeat(9).slice(0, length);
			expect(legacyPasswordHash(password)).toBe(specHash(password));
		}
	});

	it('unlocks a sheet whose long password another application hashed', () => {
		const protection = { sheet: true, passwordHash: 'B611' };
		expect(verifySheetPassword(protection, 'a'.repeat(25))).toBe(true);
		expect(verifySheetPassword(protection, 'a'.repeat(24))).toBe(false);
	});
});
