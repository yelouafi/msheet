import {afterEach, expect, it, vi} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createRichEncodingWorkbook, RICH_ENCODING_OPTIONS} from "../../../../../packages/msheet-format/src/__tests__/helpers/rich-encoding-workbook";
import {planNativeExportTransfer, type NativeExportRequest} from "../native-export-transfer";

afterEach(() => {vi.unstubAllGlobals(); vi.unstubAllEnvs();});

it("exports the rich S1 document through the real worker handler as reloadable native v5 bytes", async () => {
  vi.stubEnv("TZ", "UTC");
  const runtime = await createRichEncodingWorkbook();
  try {
    const source = runtime.snapshot().document();
    const responses: {id: number; status: string; bytes: Uint8Array}[] = [];
    const host = {
      onmessage: null as ((event: MessageEvent<NativeExportRequest>) => void) | null,
      postMessage(value: typeof responses[number]) {responses.push(value);},
    };
    vi.stubGlobal("self", host);
    await import("../native-export.worker");
    expect(host.onmessage).toBeTypeOf("function");
    for (const request of planNativeExportTransfer(1, source)) {
      await host.onmessage!({data: structuredClone(request)} as MessageEvent<NativeExportRequest>);
    }
    expect(responses).toHaveLength(1);
    expect(responses[0]).toMatchObject({id: 1, status: "exported"});
    expect(Array.from(responses[0].bytes.slice(0, 3))).toEqual([0x1f, 0x8b, 0x08]);
    const adapter = new RuntimeMsheetFormatAdapter({...RICH_ENCODING_OPTIONS, resultAgreement: "strict"});
    const imported = await adapter.import(responses[0].bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(imported.document.sheets["sheet-1"].cells).toHaveLength(13);
    expect(imported.document.results.cells["sheet-1"]).toHaveLength(16);
    expect(imported.document.results.formulaEvaluations["sheet-1"]).toHaveLength(5);
    expect(Object.keys(imported.document.results.pivots)).toEqual(["pivot-1"]);
    expect(imported.document).toEqual(source);
    expect(runtime.snapshot().document()).toEqual(source);
  } finally {runtime.dispose();}
});
