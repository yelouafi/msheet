import {gzipNativeTestFile} from "./helpers/native-test-file";
import {expect, it} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";


it.each([0, 1, 2, 3, 4])("rejects unsupported native version %s before interpreting its document", async version => {
  const adapter = new RuntimeMsheetFormatAdapter({});
  for (const document of [{}, {sheets: {}, sheetOrder: []}, null]) {
    const bytes = await gzipNativeTestFile(JSON.stringify({format: "msheet", version,
      [version === 0 ? "workbook" : "document"]: document}));
    await expect(adapter.import(bytes)).rejects.toMatchObject({name: "NativeWorkbookFormatError", code: "unsupported-version"});
  }
});
