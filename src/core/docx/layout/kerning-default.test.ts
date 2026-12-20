// Word kerns text only when its run turns kerning on (w:kern) and the text is at or above that size.
// A line without w:kern is laid out unkerned, so layout asks the measurer for unkerned text instead
// of leaving the mode to the browser, whose default kerns.
import { describe, expect, it } from 'vitest';
import { fontOf } from './paragraph-tokens';

describe('kerning only where the document turns it on', () => {
	it('lays out a run without w:kern unkerned', () => {
		expect(fontOf({ text: 'AV', fontSizePt: 36 }).kerning).toBe('none');
	});

	it('kerns a run with w:kern at and above its size, and not below it', () => {
		expect(fontOf({ text: 'AV', fontSizePt: 36, kerningThresholdPt: 1 }).kerning).toBe('normal');
		expect(fontOf({ text: 'AV', fontSizePt: 12, kerningThresholdPt: 12 }).kerning).toBe('normal');
		expect(fontOf({ text: 'AV', fontSizePt: 10, kerningThresholdPt: 12 }).kerning).toBe('none');
	});

	it('does not kern a run whose threshold is off', () => {
		expect(fontOf({ text: 'AV', fontSizePt: 36, kerningThresholdPt: 0 }).kerning).toBe('none');
	});
});
