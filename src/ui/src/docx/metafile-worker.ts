/// <reference lib="webworker" />
// Plays one EMF or WMF picture back into a PNG data URL, off the page's thread. The page
// terminates this worker when a picture runs out of time (metafile-picture.ts).
import { convertMetafileToDataUrl } from 'emf-converter';
import { METAFILE_PLAYBACK, pngDataUrl, type MetafileWorkerResult } from './metafile-picture';

/**
 * Plays one picture back; anything but a PNG, and every failure, answers null, with `timedOut`
 * when the converter's own clock ran out (the page counts that as a failure).
 */
export async function playMetafile(data: unknown): Promise<MetafileWorkerResult> {
	if (!(data instanceof ArrayBuffer)) return { url: null };
	try {
		return { url: pngDataUrl(await convertMetafileToDataUrl(data, METAFILE_PLAYBACK)) };
	} catch (error) {
		return (error as { name?: unknown } | null)?.name === 'TimeoutError'
			? { url: null, timedOut: true }
			: { url: null };
	}
}

// Only inside a worker: importing the module elsewhere (a test) wires nothing.
if (typeof WorkerGlobalScope !== 'undefined' && self instanceof WorkerGlobalScope) {
	const worker = self as unknown as DedicatedWorkerGlobalScope;
	worker.onmessage = async (event: MessageEvent<unknown>) => {
		if (event.origin && event.origin !== self.location.origin) return;
		worker.postMessage(await playMetafile(event.data));
	};
}
