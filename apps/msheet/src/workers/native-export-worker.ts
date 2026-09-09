import type {RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";

/** The replacement app's full-preset/default-limit export policy. Each save owns
 * its worker until settlement, including saves captured before workspace disposal.
 * Failed workers reject so persistence retains the error/retry state. */
export function exportNativeWorkbookInWorker(document: RuntimeWorkbookDocument,
  createWorker: () => Worker = () => new Worker(new URL("./native-export.worker.ts", import.meta.url),
    {type: "module", name: "msheet-native-export"})): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    let worker: Worker;
    try {worker = createWorker();} catch (error) {reject(error); return;}
    let settled = false;
    const finish = (bytes?: Uint8Array, error?: unknown) => {
      if (settled) return;
      settled = true;
      clearTimeout(timeout);
      worker.onmessage = null; worker.onerror = null; worker.onmessageerror = null;
      worker.terminate();
      if (bytes) resolve(bytes); else reject(error);
    };
    const timeout = setTimeout(() => finish(undefined, new Error("Native export worker timed out.")), 60_000);
    worker.onmessage = event => {
      const result = event.data;
      if (result?.status === "exported" && result.bytes instanceof Uint8Array && result.bytes.length > 0 && result.bytes.length <= 64 * 1024 * 1024)
        finish(result.bytes);
      else finish(undefined, new Error(result?.status === "rejected" && typeof result.message === "string"
        ? result.message : "Invalid native export worker response."));
    };
    worker.onerror = event => {event.preventDefault(); finish(undefined, new Error(event.message || "Native export worker failed."));};
    worker.onmessageerror = () => finish(undefined, new Error("Native export worker response could not be decoded."));
    try {worker.postMessage(document);} catch (error) {finish(undefined, error);}
  });
}
