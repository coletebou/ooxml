// @vitest-environment node
// The bounds the metafile worker plays pictures back within, with the real converter. A metafile
// whose frame is larger than a page (common for a flowchart pasted from a drawing tool) must come
// out in its own proportions and small enough to encode within the deadline.
import { describe, expect, it } from 'vitest';
import { METAFILE_PLAYBACK } from './metafile-picture';
import { playMetafile } from './metafile-worker';

/** A synthetic EMF: header with the given device size, one rectangle, end of file. */
function emf(width: number, height: number): ArrayBuffer {
	const header = 108;
	const rectangle = 24;
	const eof = 20;
	const view = new DataView(new ArrayBuffer(header + rectangle + eof));
	let at = 0;
	const int = (value: number) => {
		view.setInt32(at, value, true);
		at += 4;
	};
	int(1); // EMR_HEADER
	int(header);
	[0, 0, width - 1, height - 1].forEach(int); // bounds, device pixels
	[0, 0, Math.round(width * 26.4583), Math.round(height * 26.4583)].forEach(int); // frame, 0.01 mm
	int(0x464d4520); // " EMF"
	int(0x10000);
	int(header + rectangle + eof);
	int(3); // records
	view.setUint16(at, 1, true); // handles
	at += 4;
	[0, 0, 0, 1920, 1080, 508, 286, 0, 0, 0, 0, 0].forEach(int);
	int(43); // EMR_RECTANGLE
	int(rectangle);
	[10, 10, width - 10, height - 10].forEach(int);
	int(14); // EMR_EOF
	int(eof);
	[0, 16, eof].forEach(int);
	return view.buffer;
}

function pngSize(url: string): { width: number; height: number } {
	const bytes = Buffer.from(url.slice(url.indexOf(',') + 1), 'base64');
	return { width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) };
}

describe('metafile playback bounds', () => {
	it('plays a picture larger than a page back in its own proportions, within 1600 px', async () => {
		const { url } = await playMetafile(emf(2400, 3600));
		expect(url).toMatch(/^data:image\/png;base64,/);
		const { width, height } = pngSize(url!);
		expect(height).toBeLessThanOrEqual(1600);
		expect(width).toBeLessThanOrEqual(1600);
		expect(width / height).toBeCloseTo(2400 / 3600, 2);
	});

	it('keeps a small picture at twice its size for print', async () => {
		const { url } = await playMetafile(emf(300, 200));
		expect(pngSize(url!)).toEqual({ width: 600, height: 400 });
		expect(METAFILE_PLAYBACK.timeoutMs).toBeLessThan(8_000);
	});
});
