import {expect, it} from "vitest";
import {IDBFactory} from "fake-indexeddb";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {IndexedDbWorkbookLibrary} from "../browser-persistence/workbook-library";
import {readActiveLibraryBytes, readActiveLibraryDocument, readActiveLibraryRecord} from "../../tests/webview/workbook-library-storage";

it("keeps stored gzip bytes intact for webview adapter imports and exposes JSON only for assertions", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const evaluate = (expression: string) => new Function("indexedDB", `return (${expression});`)(factory);
  const runtime = createWorkbookRuntime({settings: {workbookName: "Budget"}}, error => {throw error;});
  try {
    const adapter = new RuntimeMsheetFormatAdapter({}), document = runtime.snapshot().document();
    const exported = await adapter.export(document);
    const stored = await repository.create(exported.bytes, "Budget");
    await repository.setActive(stored.entry.id);
    expect(await repository.list()).toHaveLength(1);
    const record = await evaluate(readActiveLibraryRecord);
    expect(record.entry.name).toBe("Budget");
    expect(record.entry.size).toBe(exported.bytes.byteLength);
    expect(record.document).toEqual(exported.bytes);
    expect((await adapter.import(record.document)).document).toEqual(document);
    const bytes = await evaluate(readActiveLibraryBytes);
    expect(bytes).toHaveLength(exported.bytes.byteLength);
    expect(bytes.slice(0, 3)).toEqual([31, 139, 8]);
    expect(new Uint8Array(bytes)).toEqual(exported.bytes);
    expect((await adapter.import(new Uint8Array(bytes))).document).toEqual(document);
    const text = await evaluate(readActiveLibraryDocument);
    expect(JSON.parse(text)).toMatchObject({format: "msheet", version: 5, document: {workbook: {settings: {workbookName: "Budget"}}}});
    expect((await repository.get(stored.entry.id)).document).toEqual(exported.bytes);
  } finally {runtime.dispose();}
});
