import {expect, it} from "vitest";
import {createWorkbookRuntime, prepareWorkbookLoad, preparedWorkbookLoadDocument, loadPreparedWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {encodeNativeDocumentV5, decodeNativeDocumentV5} from "../native-document-v5";
import {readNativeTestFile} from "./helpers/native-test-file";

const onError = (error: unknown) => {throw error;};
function thread(present: boolean) {
  return {
    persons: [
      {id: "aaaaaaaa-0000-0000-0000-000000000001", displayName: "Author", ...(present ? {userId: undefined, providerId: undefined} : {})},
      {id: "aaaaaaaa-0000-0000-0000-000000000002", displayName: "Unused"},
    ],
    comments: [{id: "aaaaaaaa-0000-0000-0000-000000000003", personId: "aaaaaaaa-0000-0000-0000-000000000001",
      createdAt: "2026-01-01T00:00:00.000Z", text: "Preserve optional property presence", ...(present ? {parentId: undefined, done: undefined, mentions: undefined} : {})}],
  };
}
function expectPresence(document: ReturnType<typeof preparedWorkbookLoadDocument>, count: number, present: boolean) {
  const cells = document.sheets["sheet-1"].cells; expect(cells).toHaveLength(count);
  for (const cell of cells) {
    const thread = cell.data.commentThread!; expect(thread.persons).toHaveLength(2); expect(thread.comments).toHaveLength(1);
    for (const key of ["userId", "providerId"]) {
      expect(Object.hasOwn(thread.persons[0], key)).toBe(present);
      expect(Object.hasOwn(thread.persons[1], key)).toBe(false);
      expect(Reflect.get(thread.persons[0], key)).toBeUndefined();
    }
    for (const key of ["parentId", "done", "mentions"]) {
      expect(Object.hasOwn(thread.comments[0], key)).toBe(present);
      expect(Reflect.get(thread.comments[0], key)).toBeUndefined();
    }
  }
}
it.each([1, 7, 8])("preserves all five optional comment/person own-undefined fields and absent counterparts across %i cells", async count => {
  for (const present of [true, false]) {
    const source = createWorkbookRuntime({rows: 16, cols: 1}, onError);
    try {
      expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: count}, (_, row) => ({row, col: 0, input: String(row + 1)}))})).status).toBe("committed");
      const base = source.snapshot().document();
      const input = {...base, sheets: {...base.sheets, "sheet-1": {...base.sheets["sheet-1"],
        cells: base.sheets["sheet-1"].cells.map(cell => ({...cell, data: {...cell.data, commentThread: thread(present)}}))}}};
      const prepared = prepareWorkbookLoad(input, {}); if (prepared.status !== "prepared") throw Error(prepared.message);
      const document = preparedWorkbookLoadDocument(prepared.prepared); expectPresence(document, count, present);
      const adapter = new RuntimeMsheetFormatAdapter({}), ordinary = await adapter.export(document), exported = await adapter.exportPrepared(prepared.prepared);
      const json = await readNativeTestFile(ordinary.bytes); expect(await readNativeTestFile(exported.bytes)).toBe(json);
      const wire = JSON.parse(json).document.sheets["sheet-1"].cells;
      expect(wire.pages).toHaveLength(1); expect(wire.pages[0]).toHaveLength(count >= 8 || present ? 8 : 5);
      const missing = wire.templates.flatMap((template: any) => template.nodes.flatMap((node: any) => node.fields
        .filter(([, shape]: any) => shape[0] === 0).map(([key]: any) => key))).sort();
      expect(missing).toEqual(present ? ["done", "mentions", "parentId", "providerId", "userId"] : []);
      const reopened = await adapter.prepareImport(exported.bytes);
      expect(await readNativeTestFile((await adapter.exportPrepared(reopened.prepared)).bytes)).toBe(json);
      expect(preparedWorkbookLoadDocument(reopened.prepared)).toStrictEqual(document);
      expectPresence(preparedWorkbookLoadDocument(reopened.prepared), count, present);
      const loaded = loadPreparedWorkbookRuntime(reopened.prepared, {}, onError); if (loaded.status !== "loaded") throw Error(loaded.message);
      try {
        const retained = loaded.runtime.snapshot(), edit = await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: count - 1, col: 0, input: "99"}]});
        if (edit.status !== "committed") throw Error("Expected edit");
        expect(retained.document()).toStrictEqual(document); expectPresence(loaded.runtime.snapshot().document(), count, present);
        expect((await loaded.runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
        expect(loaded.runtime.snapshot().document()).toStrictEqual(document);
        expect((await loaded.runtime.restore(edit.commit.history, "redo")).status).toBe("committed");
        expect(retained.document()).toStrictEqual(document);
      } finally {loaded.runtime.dispose();}
    } finally {source.dispose();}
  }
});
it.each(["cycle", "function", "symbol", "nonfinite"])("rejects unsupported authored %s values while permitting own undefined", async scenario => {
  const source = createWorkbookRuntime({}, onError);
  try {
    await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]});
    const document = JSON.parse(JSON.stringify(source.snapshot().document())), data = document.sheets["sheet-1"].cells[0].data;
    data.invalid = scenario === "cycle" ? data : scenario === "function" ? () => 1 : scenario === "symbol" ? Symbol("invalid") : Infinity;
    expect(() => encodeNativeDocumentV5(document)).toThrowError(expect.objectContaining({code: "invalid-document"}));
  } finally {source.dispose();}
});
it("keeps generic native envelope and replay JSON strict about undefined", () => {
  expect(() => decodeNativeDocumentV5({workbook: undefined, sheets: {}, results: {}})).toThrowError(expect.objectContaining({code: "invalid-document"}));
});
