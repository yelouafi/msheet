import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createNativeExportAssembler, type NativeExportRequest} from "./native-export-transfer";
import {exportRuntimeMsheet} from "@msheet/msheet-format/runtime-export";

const host = self as unknown as {
  onmessage: ((event: MessageEvent<NativeExportRequest>) => void) | null;
  postMessage(value: unknown, transfer?: Transferable[]): void;
};
const assemble = createNativeExportAssembler();
host.onmessage = async event => {
  try {
    const document = assemble(event.data);
    if (!document) return;
    const {bytes} = exportRuntimeMsheet(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
    host.postMessage({id: event.data.id, status: "exported", bytes}, [bytes.buffer as ArrayBuffer]);
  } catch (error) {
    host.postMessage({id: event.data.id, status: "rejected", message: error instanceof Error ? error.message : "Native export failed."});
  }
};
