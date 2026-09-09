import { describe, expect, expectTypeOf, it } from "vitest";
import type { WorkbookFormatAdapter } from "../index";
// The contract accepts the adapter's document schema without importing an engine.
const document = {schema: "test", sheets: [] as string[]};

describe("WorkbookFormatAdapter", () => {
  it("keeps storage formats behind a byte-oriented document boundary", async () => {
    const adapter: WorkbookFormatAdapter<typeof document> = {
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
    expectTypeOf((await adapter.import(new Uint8Array())).document).toEqualTypeOf<typeof document>();
    expectTypeOf<Parameters<typeof adapter.export>[0]>().toEqualTypeOf<typeof document>();
    expect((await adapter.export(document)).bytes).toEqual(new Uint8Array([1, 2, 3]));
  });
});
