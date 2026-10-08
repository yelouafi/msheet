import {createNativeExportAssembler, type NativeExportRequest} from "./native-export-transfer";
import {RUNTIME_NATIVE_WORKBOOK_VERSION, encodeNativeWorkbookEnvelope} from "@msheet/msheet-format/runtime-export";

const host = self as unknown as {
  onmessage: ((event: MessageEvent<NativeExportRequest>) => void) | null;
  postMessage(value: unknown, transfer?: Transferable[]): void;
};
const assemble = createNativeExportAssembler();
host.onmessage = async event => {
  try {
    const document = assemble(event.data);
    if (!document) return;
    // The private host exporter sends committed snapshot documents or complete
    // strict-validation results. The worker never receives arbitrary file input.
    const bytes = encodeNativeWorkbookEnvelope(document, RUNTIME_NATIVE_WORKBOOK_VERSION);
    host.postMessage({id: event.data.id, status: "exported", bytes}, [bytes.buffer as ArrayBuffer]);
  } catch (error) {
    host.postMessage({id: event.data.id, status: "rejected", message: error instanceof Error ? error.message : "Native export failed."});
  }
};
