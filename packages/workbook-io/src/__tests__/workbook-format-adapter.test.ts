import { describe, expect, it } from "vitest";
import type { WorkbookFormatAdapter } from "../index";
import type { WorkbookDocument } from "@msheet/workbook";

const document: WorkbookDocument = {
  sheets: {},
  sheetOrder: [],
};

describe("WorkbookFormatAdapter", () => {
  it("keeps storage formats behind a byte-oriented document boundary", async () => {
    const adapter: WorkbookFormatAdapter = {
      format: {
        id: "test",
        extension: ".test",
        mimeType: "application/x-test",
      },
      async import() {
        return { document, diagnostics: [] };
      },
      async export() {
        return { bytes: new Uint8Array([1, 2, 3]), diagnostics: [] };
      },
    };

    expect((await adapter.import(new Uint8Array())).document).toBe(document);
    expect((await adapter.export(document)).bytes).toEqual(new Uint8Array([1, 2, 3]));
  });
});
