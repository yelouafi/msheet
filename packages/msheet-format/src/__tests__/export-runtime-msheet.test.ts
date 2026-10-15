import {readNativeTestFile} from "./helpers/native-test-file";
import {expect, it} from "vitest";
import {validateWorkbookDocument} from "@msheet/workbook-runtime/validation";
import {encodeRuntimeMsheetFile, exportRuntimeMsheet, NATIVE_WORKBOOK_MAX_FILE_BYTES} from "@msheet/msheet-format/runtime-export";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {createRichEncodingWorkbook, RICH_ENCODING_OPTIONS} from "./helpers/rich-encoding-workbook";

it("asynchronously encodes validated rich documents as native v4 files shared with runtime export", async () => {
  const runtime = await createRichEncodingWorkbook();
  try {
    const source = runtime.snapshot().document();
    const validated = validateWorkbookDocument(source, {...RICH_ENCODING_OPTIONS, resultAgreement: "strict"});
    expect(validated.status).toBe("validated");
    if (validated.status !== "validated") throw new Error(validated.message);
    const bytes = await encodeRuntimeMsheetFile(validated.document);
    expect(bytes).toBeInstanceOf(Uint8Array);
    expect(JSON.parse(await readNativeTestFile(bytes))).toMatchObject({format: "msheet", version: 4});
    const exported = await exportRuntimeMsheet(source, RICH_ENCODING_OPTIONS);
    expect(exported.diagnostics).toEqual([]);
    expect(JSON.parse(await readNativeTestFile(exported.bytes))).toEqual(JSON.parse(await readNativeTestFile(bytes)));
    const adapter = new RuntimeMsheetFormatAdapter({...RICH_ENCODING_OPTIONS, resultAgreement: "strict"});
    const imported = await adapter.import(bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(imported.document.sheets["sheet-1"].cells).toHaveLength(13);
    expect(imported.document.results.cells["sheet-1"]).toHaveLength(16);
    expect(imported.document).toEqual(source);
    expect(runtime.snapshot().document()).toEqual(source);
  } finally {runtime.dispose();}
});

it("applies the native file cap after v4 serialization and preserves configurable export limits", async () => {
  const runtime = await createRichEncodingWorkbook();
  try {
    const source = runtime.snapshot().document();
    expect(NATIVE_WORKBOOK_MAX_FILE_BYTES).toBe(67_108_864);
    await expect(encodeRuntimeMsheetFile(source, 10)).rejects.toMatchObject({code: "too-large", message: "Native workbook exceeds the file byte limit."});
    await expect(exportRuntimeMsheet(source, {...RICH_ENCODING_OPTIONS, maxFileBytes: 10})).rejects.toMatchObject({code: "too-large", message: "Native workbook exceeds the file byte limit."});
  } finally {runtime.dispose();}
});
