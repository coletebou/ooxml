// @vitest-environment jsdom
// Word draws EMF and WMF pictures; a browser cannot decode them, so they are played back to a PNG
// first, in a worker under a deadline. The worker is faked here: these tests cover when playback
// runs and what bounds it.
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	createMetafileConverter,
	isMetafilePicture,
	METAFILE_PLAYBACK,
	type MetafileWorkerLike,
} from './metafile-picture';
import { playMetafile } from './metafile-worker';

const PNG = 'data:image/png;base64,iVBORw0KGgo=';
const playback = vi.hoisted(() => vi.fn());
vi.mock('emf-converter', () => ({ convertMetafileToDataUrl: playback }));

/** EMR_HEADER's record type and the " EMF" signature at byte 40, enough for a part to look like EMF. */
function emfBytes(): Uint8Array {
	const bytes = new Uint8Array(108);
	bytes.set([1, 0, 0, 0, 108, 0, 0, 0]);
	bytes.set([0x20, 0x45, 0x4d, 0x46], 40);
	return bytes;
}

const flush = () => new Promise((resolve) => setTimeout(resolve, 0));

class FakeWorker implements MetafileWorkerLike {
	onmessage: ((event: MessageEvent) => void) | null = null;
	onerror: ((event: ErrorEvent) => void) | null = null;
	readonly posted: ArrayBuffer[] = [];
	terminated = false;
	postMessage(message: ArrayBuffer): void {
		this.posted.push(message);
	}
	terminate(): void {
		this.terminated = true;
	}
	answer(url: unknown): void {
		this.onmessage?.({ data: { url } } as MessageEvent);
	}
	fail(): void {
		this.onerror?.({} as ErrorEvent);
	}
}

function workers() {
	const made: FakeWorker[] = [];
	const factory = () => {
		const worker = new FakeWorker();
		made.push(worker);
		return worker;
	};
	return { made, factory };
}

afterEach(() => {
	playback.mockReset();
	vi.useRealTimers();
});

describe('playing a metafile back in a worker', () => {
	it('posts a copy of the bytes, draws the PNG it answers, keeps the worker while pictures wait and ends it after', async () => {
		const { made, factory } = workers();
		const play = createMetafileConverter(factory, 1000, 3);
		const bytes = emfBytes();
		const first = play(bytes);
		const second = play(bytes);
		await flush();
		expect(made).toHaveLength(1);
		expect(new Uint8Array(made[0]!.posted[0]!)).toEqual(bytes);
		// The page's bytes stay: the worker gets a transferred copy.
		expect(bytes.byteLength).toBe(108);
		made[0]!.answer(PNG);
		expect(await first).toBe(PNG);
		await flush();
		expect(made[0]!.terminated).toBe(false);
		made[0]!.answer(PNG);
		expect(await second).toBe(PNG);
		expect(made).toHaveLength(1);
		// No picture left: an idle worker would live as long as the page.
		expect(made[0]!.terminated).toBe(true);
		const third = play(bytes);
		await flush();
		expect(made).toHaveLength(2);
		made[1]!.answer(PNG);
		expect(await third).toBe(PNG);
	});

	it("counts the converter's own timeout as a failure", async () => {
		const { made, factory } = workers();
		const play = createMetafileConverter(factory, 1000, 1);
		const slow = play(emfBytes());
		await flush();
		made[0]!.onmessage?.({ data: { url: null, timedOut: true } } as MessageEvent);
		expect(await slow).toBeNull();
		expect(await play(emfBytes())).toBeNull();
		expect(made).toHaveLength(1);
	});

	it('draws only a PNG data URL', async () => {
		const { made, factory } = workers();
		const play = createMetafileConverter(factory, 1000, 3);
		for (const answer of [
			'data:image/svg+xml,<svg onload=alert(1)>',
			'javascript:alert(1)',
			42,
			null,
		]) {
			const result = play(emfBytes());
			await flush();
			// An idle worker ends, so each picture runs in the latest one.
			made.at(-1)!.answer(answer);
			expect(await result).toBeNull();
		}
	});

	it('terminates a worker that runs out of time, ignores its late answer and starts a new one', async () => {
		vi.useFakeTimers();
		const { made, factory } = workers();
		const play = createMetafileConverter(factory, 1000, 3);
		const slow = play(emfBytes());
		await vi.advanceTimersByTimeAsync(999);
		expect(made[0]!.terminated).toBe(false);
		await vi.advanceTimersByTimeAsync(1);
		expect(await slow).toBeNull();
		expect(made[0]!.terminated).toBe(true);
		made[0]!.answer(PNG);
		const next = play(emfBytes());
		await vi.advanceTimersByTimeAsync(0);
		expect(made).toHaveLength(2);
		made[1]!.answer(PNG);
		expect(await next).toBe(PNG);
	});

	it('plays back no more once pictures keep running out of time or failing', async () => {
		vi.useFakeTimers();
		const { made, factory } = workers();
		const play = createMetafileConverter(factory, 1000, 2);
		const slow = play(emfBytes());
		await vi.advanceTimersByTimeAsync(1000);
		expect(await slow).toBeNull();
		const failing = play(emfBytes());
		await vi.advanceTimersByTimeAsync(0);
		made[1]!.fail();
		expect(await failing).toBeNull();
		expect(made[1]!.terminated).toBe(true);
		expect(await play(emfBytes())).toBeNull();
		expect(made).toHaveLength(2);
	});

	it('stops a picture whose signal aborts, without counting it as a failure', async () => {
		const { made, factory } = workers();
		const play = createMetafileConverter(factory, 1000, 1);
		const aborted = new AbortController();
		aborted.abort();
		expect(await play(emfBytes(), aborted.signal)).toBeNull();
		expect(made).toHaveLength(0);
		const controller = new AbortController();
		const running = play(emfBytes(), controller.signal);
		await flush();
		controller.abort();
		expect(await running).toBeNull();
		expect(made[0]!.terminated).toBe(true);
		const next = play(emfBytes());
		await flush();
		expect(made).toHaveLength(2);
		made[1]!.answer(PNG);
		expect(await next).toBe(PNG);
	});

	it('plays one picture at a time', async () => {
		const { made, factory } = workers();
		const play = createMetafileConverter(factory, 1000, 3);
		const first = play(emfBytes());
		const second = play(emfBytes());
		await flush();
		expect(made[0]!.posted).toHaveLength(1);
		made[0]!.answer(PNG);
		await first;
		await flush();
		expect(made[0]!.posted).toHaveLength(2);
		made[0]!.answer(PNG);
		expect(await second).toBe(PNG);
	});

	it('answers null without workers, or when a worker cannot start', async () => {
		expect(typeof Worker).toBe('undefined');
		expect(await createMetafileConverter()(emfBytes())).toBeNull();
		const play = createMetafileConverter(() => {
			throw new Error('blocked');
		});
		expect(await play(emfBytes())).toBeNull();
	});

	it('the worker plays back within the bounds and answers only a PNG', async () => {
		playback.mockResolvedValueOnce(PNG);
		const bytes = emfBytes().buffer;
		expect(await playMetafile(bytes)).toEqual({ url: PNG });
		expect(playback).toHaveBeenCalledWith(bytes, METAFILE_PLAYBACK);
		expect(METAFILE_PLAYBACK.timeoutMs).toBeGreaterThan(0);
		expect(METAFILE_PLAYBACK.maxRecords).toBeGreaterThan(0);
		playback.mockResolvedValueOnce('data:text/html,<b>');
		expect(await playMetafile(bytes)).toEqual({ url: null });
		playback.mockRejectedValueOnce(new Error('bad record'));
		expect(await playMetafile(bytes)).toEqual({ url: null });
		playback.mockRejectedValueOnce(new DOMException('took too long', 'TimeoutError'));
		expect(await playMetafile(bytes)).toEqual({ url: null, timedOut: true });
		expect(await playMetafile('not bytes')).toEqual({ url: null });
		expect(playback).toHaveBeenCalledTimes(4);
	});
});

describe('metafile parts', () => {
	it('recognises metafile parts by content type or extension', () => {
		expect(isMetafilePicture('word/media/image5.emf', 'image/x-emf')).toBe(true);
		expect(isMetafilePicture('word/media/image5.EMF', 'application/octet-stream')).toBe(true);
		expect(isMetafilePicture('word/media/image2.bin', 'image/x-wmf')).toBe(true);
		expect(isMetafilePicture('word/media/image1.png', 'image/png')).toBe(false);
		expect(isMetafilePicture('word/media/image3.svg', 'image/svg+xml')).toBe(false);
	});
});
