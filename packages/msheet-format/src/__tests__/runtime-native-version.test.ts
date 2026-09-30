import {expect, it, vi} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

vi.mock("@msheet/workbook", () => {throw new Error("Native import must not load the old engine.");});

it.each([0, 1])("rejects unsupported native version %s before interpreting its document", async version => {
  const adapter = new RuntimeMsheetFormatAdapter({});
  for (const document of [{}, {sheets: {}, sheetOrder: []}, null]) {
    const bytes = new TextEncoder().encode(JSON.stringify({format: "msheet", version,
      [version === 0 ? "workbook" : "document"]: document}));
    await expect(adapter.import(bytes)).rejects.toMatchObject({name: "NativeWorkbookFormatError", code: "unsupported-version"});
  }
});
