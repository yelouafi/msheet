import {captureWorkbookDocument, isCommittedWorkbookDocument, captureWorkbookFormulaFunctionPacks} from "@msheet/workbook-runtime";
import {validateWorkbookDocument} from "@msheet/workbook-runtime/validation";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {NATIVE_WORKBOOK_MAX_FILE_BYTES} from "@msheet/msheet-format/runtime-export";

import {planNativeExportTransfer} from "./native-export-transfer";
import {createWorkbookPreparationScheduler} from "../browser-persistence/preparation-scheduler";

/** The replacement app's full-preset/default-limit serializer reuses its module
 * graph across saves. The host drains persistence before disposal, so already
 * captured commits can finish saving. */
export function createNativeWorkbookExporter(
  createWorker: () => Worker = () => new Worker(new URL("./native-export.worker.ts", import.meta.url),
    {type: "module", name: "msheet-native-export"})) {
  let worker: Worker | undefined, disposed = false, sequence = 0;
  let capturedFormulaFunctionPacks: ReturnType<typeof captureWorkbookFormulaFunctionPacks> | undefined;
  const pending = new Map<number, (bytes?: Uint8Array, error?: unknown) => void>();
  const reset = (error: unknown) => {
    if (worker) {
      worker.onmessage = null; worker.onerror = null; worker.onmessageerror = null;
      worker.terminate(); worker = undefined;
    }
    for (const finish of pending.values()) finish(undefined, error);
  };
  const start = () => {
    const current = createWorker();
    worker = current;
    current.onmessage = event => {
      if (worker !== current) return;
      const result = event.data, job = pending.get(result?.id);
      // Completed request ids can arrive late; malformed ids cannot be associated safely.
      if (!job && Number.isSafeInteger(result?.id) && result.id > 0 && result.id <= sequence) return;
      if (!job || !(result?.status === "exported" && result.bytes instanceof Uint8Array && result.bytes.length > 0 && result.bytes.length <= NATIVE_WORKBOOK_MAX_FILE_BYTES
        || result?.status === "rejected" && typeof result.message === "string")) {
        reset(new Error("Invalid native export worker response.")); return;
      }
      if (result.status === "exported") job(result.bytes); else job(undefined, new Error(result.message));
    };
    current.onerror = event => {event.preventDefault(); if (worker === current) reset(new Error(event.message || "Native export worker failed."));};
    current.onmessageerror = () => {if (worker === current) reset(new Error("Invalid native export worker response."));};
    return current;
  };
  return {
    exportDocument(document: RuntimeWorkbookDocument): Promise<Uint8Array> {
      if (disposed) return Promise.reject(new Error("Native export worker is disposed."));
      return new Promise((resolve, reject) => {
        try {
          let captured = captureWorkbookDocument(document);
          if (!isCommittedWorkbookDocument(captured)) {
            capturedFormulaFunctionPacks ??= captureWorkbookFormulaFunctionPacks(FORMULA_FUNCTION_PACKS);
            const validated = validateWorkbookDocument(captured, {capturedFormulaFunctionPacks});
            if (validated.status !== "validated") throw new Error(validated.message);
            captured = validated.document;
          }
          const current = worker ?? start(), id = ++sequence;
          const timer = setTimeout(() => reset(new Error("Native export worker timed out.")), 60_000);
          pending.set(id, (bytes, error) => {
            clearTimeout(timer); pending.delete(id);
            if (bytes) resolve(bytes); else reject(error);
          });
          const schedule = createWorkbookPreparationScheduler();
          const send = async () => {
            try {
              for (const request of planNativeExportTransfer(id, captured)) {
                if (worker !== current || disposed || !pending.has(id)) return;
                current.postMessage(request);
                if (request.kind === "append") await schedule();
              }
            } catch (error) {if (worker === current && pending.has(id)) reset(error);}
          };
          void send();
        } catch (error) {reject(error);}
      });
    },
    dispose() {if (disposed) return; disposed = true; reset(new Error("Native export worker is disposed."));},
  };
}
