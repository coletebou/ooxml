/**
 * Word draws EMF and WMF pictures (a Windows metafile picture, such as a flowchart pasted from a
 * drawing tool or an older Office drawing); browsers cannot decode either format, so an `<img>` of
 * the part's bytes shows nothing. The picture is played back by `emf-converter` (the converter the
 * pptx and Visio areas already use) into a PNG data URL.
 *
 * A metafile is a program of drawing records, and a crafted one can keep a player busy for a very
 * long time, so playback never runs on the page's thread: it runs in a disposable worker, one
 * picture at a time, under a deadline after which the worker is terminated. A document whose
 * pictures keep running out of time (or whose worker keeps failing) stops being played back.
 * Without workers (a server or test environment) no metafile is played back and the picture stays
 * missing, as before.
 */

/**
 * Converts metafile bytes to an image data URL, or null when the bytes are not a drawable
 * metafile, the conversion ran out of time or `signal` aborted it.
 */
export type MetafileConverter = (bytes: Uint8Array, signal?: AbortSignal) => Promise<string | null>;

/** Content types and part extensions of the metafile formats the converter plays back. */
const METAFILE_TYPES = new Set(['image/x-emf', 'image/emf', 'image/x-wmf', 'image/wmf']);
const METAFILE_PART = /\.(?:emf|wmf)$/i;

/**
 * A metafile larger than this is not played back (left missing, as before). A scanned page saved
 * as a metafile can be tens of megabytes yet plays back in under a second; the deadline below
 * bounds the time.
 */
export const MAX_METAFILE_BYTES = 64 * 1024 * 1024;
/** How long one picture may play back before its worker is terminated. */
export const METAFILE_DEADLINE_MS = 8_000;
/**
 * After this many pictures run out of time or fail in the worker (a worker that cannot load
 * fails every time), a converter plays back no more.
 */
export const METAFILE_MAX_FAILURES = 3;

/**
 * The playback options the worker passes to `emf-converter`: twice the picture's own pixel size,
 * so it stays sharp at print resolution, scaled down evenly to fit 1600 px (a picture whose frame is
 * larger than a page would otherwise fill a 4096 px canvas, squeezed out of its proportions, and
 * take longer than the deadline to encode), at most 50,000 records per stream, and the converter's
 * own clock a little inside the worker's deadline.
 */
export const METAFILE_PLAYBACK = {
	dpiScale: 2,
	maxWidth: 1600,
	maxHeight: 1600,
	maxCanvasDimension: 4096,
	maxRecords: 50_000,
	timeoutMs: METAFILE_DEADLINE_MS - 500,
} as const;

export const isMetafilePicture = (partName: string, contentType: string): boolean =>
	METAFILE_TYPES.has(contentType.toLowerCase()) || METAFILE_PART.test(partName);

/** What the metafile worker answers: the PNG data URL, or null; `timedOut` when playback ran out of time. */
export interface MetafileWorkerResult {
	url: string | null;
	timedOut?: boolean;
}

/** The part of a `Worker` the converter uses (a test passes a fake). */
export interface MetafileWorkerLike {
	onmessage: ((event: MessageEvent) => void) | null;
	onerror: ((event: ErrorEvent) => void) | null;
	postMessage(message: ArrayBuffer, transfer: Transferable[]): void;
	terminate(): void;
}

const defaultWorker = (): MetafileWorkerLike =>
	new Worker(new URL('./docx-metafile-worker.js', import.meta.url), { type: 'module' });

/** Only a PNG data URL is drawn. */
export const pngDataUrl = (value: unknown): string | null =>
	typeof value === 'string' && value.startsWith('data:image/png;') ? value : null;

/**
 * A converter that plays metafiles back in a worker, one at a time, each within `deadlineMs`.
 * The worker stays while pictures wait and is terminated when none is left, and (replaced for the
 * next picture) when a picture runs out of time, fails or is aborted. Without a `factory` and
 * without `Worker`, every conversion answers null.
 */
export function createMetafileConverter(
	factory?: () => MetafileWorkerLike,
	deadlineMs = METAFILE_DEADLINE_MS,
	maxFailures = METAFILE_MAX_FAILURES,
): MetafileConverter {
	if (!factory && typeof Worker === 'undefined') return async () => null;
	const create = factory ?? defaultWorker;
	let warm: MetafileWorkerLike | undefined;
	let failures = 0;
	let queue: Promise<unknown> = Promise.resolve();
	let queued = 0;
	const discard = (worker: MetafileWorkerLike): void => {
		worker.onmessage = null;
		worker.onerror = null;
		worker.terminate();
		if (warm === worker) warm = undefined;
	};
	const play = (bytes: Uint8Array, signal?: AbortSignal): Promise<string | null> =>
		new Promise((resolve) => {
			if (signal?.aborted || failures >= maxFailures) {
				resolve(null);
				return;
			}
			let worker: MetafileWorkerLike;
			try {
				worker = warm ?? create();
			} catch {
				resolve(null);
				return;
			}
			warm = worker;
			let settled = false;
			const finish = (url: string | null, keep: boolean): void => {
				if (settled) return;
				settled = true;
				clearTimeout(timer);
				signal?.removeEventListener('abort', aborted);
				if (keep) {
					worker.onmessage = null;
					worker.onerror = null;
				} else discard(worker);
				resolve(url);
			};
			const aborted = (): void => finish(null, false);
			const failed = (): void => {
				if (!settled) failures++;
				finish(null, false);
			};
			const timer = setTimeout(failed, deadlineMs);
			signal?.addEventListener('abort', aborted, { once: true });
			worker.onmessage = (event) => {
				const result = event.data as MetafileWorkerResult | null;
				// The converter's own clock ran out: as much a failure as the deadline.
				if (result?.timedOut && !settled) failures++;
				finish(pngDataUrl(result?.url), true);
			};
			worker.onerror = failed;
			try {
				const copy = bytes.slice();
				worker.postMessage(copy.buffer, [copy.buffer]);
			} catch {
				finish(null, false);
			}
		});
	return (bytes, signal) => {
		queued++;
		const next = queue
			.then(() => play(bytes, signal))
			.then((url) => {
				// The worker stays only while pictures wait: an idle one would live as long as the page.
				if (--queued === 0 && warm) discard(warm);
				return url;
			});
		queue = next;
		return next;
	};
}
