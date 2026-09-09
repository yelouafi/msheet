import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";

const host = self as unknown as {
  onmessage: ((event: MessageEvent<RuntimeWorkbookDocument>) => void) | null;
  postMessage(value: unknown, transfer?: Transferable[]): void;
};
host.onmessage = async event => {
  try {
    const {bytes} = await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).export(event.data);
    host.postMessage({status: "exported", bytes}, [bytes.buffer as ArrayBuffer]);
  } catch (error) {
    host.postMessage({status: "rejected", message: error instanceof Error ? error.message : "Native export failed."});
  }
};
