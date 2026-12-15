import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, prepareWorkbookLoad, preparedWorkbookLoadReader, loadPreparedWorkbookRuntime, validateWorkbookDocumentReader,
  type WorkbookDocumentReader, type PreparedWorkbookLoad} from "../index";

import {PackedGraphCodec} from "../internal/packed-graph";

const onError = (error: unknown) => {throw error;};
function materialize({document}: WorkbookDocumentReader) {
  return {...document, sheets: Object.fromEntries(Object.entries(document.sheets).map(([id, sheet]) => [id, {...sheet, cells: [...sheet.cells]}])),
    results: {...document.results,
      cells: Object.fromEntries(Object.entries(document.results.cells).map(([id, cells]) => [id, [...cells]])),
      formulaEvaluations: Object.fromEntries(Object.entries(document.results.formulaEvaluations).map(([id, cells]) => [id, [...cells]]))}};
}

it("replays exact canonical document order and immutable data after adoption, edits and undo", async () => {
  const source = createWorkbookRuntime({rows: 300, cols: 32}, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [0, 1, 15, 16, 17, 63, 64, 255, 256].flatMap(row => [
      {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`}, {row, col: 16, input: `text${row}`},
    ])})).status).toBe("committed");
    const expected = source.snapshot().document(), prepared = prepareWorkbookLoad(expected, {});
    if (prepared.status !== "prepared") throw Error(prepared.message);
    const reader = preparedWorkbookLoadReader(prepared.prepared), rows = [...reader.document.sheets["sheet-1"].cells];
    expect(rows).toHaveLength(27);
    expect(rows.filter(cell => cell.col === 0).map(cell => cell.row)).toEqual([0, 256, 16, 64, 1, 17, 15, 63, 255]);
    expect(rows.slice(0, 3).map(cell => cell.col)).toEqual([0, 16, 1]);
    expect(Object.isFrozen(reader)).toBe(true); expect(Object.isFrozen(reader.document)).toBe(true);
    expect(Object.isFrozen(rows[0])).toBe(true); expect(Object.isFrozen(rows[0].data)).toBe(true);
    for (let index = 1; index < rows.length; index++) expect(reader.compareCoordinates(rows[index - 1], rows[index])).toBeLessThan(0);
    expect(materialize(reader)).toEqual(expected); expect(materialize(reader)).toEqual(expected);
    const pages = reader.authoredPages("sheet-1"), pinnedPages = JSON.stringify(pages);
    expect(pages.pages.length).toBeGreaterThan(0);
    (pages.pages[0][4] as any)[0].content.input = "mutated detached projection";
    expect(JSON.stringify(reader.authoredPages("sheet-1"))).toBe(pinnedPages);
    expect(() => reader.authoredPages("missing")).toThrow("Unknown document sheet.");
    const loaded = loadPreparedWorkbookRuntime(prepared.prepared, {}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(() => preparedWorkbookLoadReader(prepared.prepared)).toThrow("unused prepared workbook load");
      const edit = await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "100"}]});
      if (edit.status !== "committed") throw Error("Expected edit");
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 101});
      expect(materialize(reader)).toEqual(expected);
      expect(JSON.stringify(reader.authoredPages("sheet-1"))).toBe(pinnedPages);
      expect((await loaded.runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
      expect(loaded.runtime.snapshot().document()).toEqual(expected);
      expect((await loaded.runtime.restore(edit.commit.history, "redo")).status).toBe("committed");
      expect(materialize(reader)).toEqual(expected);
      expect(JSON.stringify(reader.authoredPages("sheet-1"))).toBe(pinnedPages);
    } finally {loaded.runtime.dispose();}
    expect(() => preparedWorkbookLoadReader({} as PreparedWorkbookLoad)).toThrow("unused prepared workbook load");
  } finally {source.dispose();}
});

it("performs complete strict validation and canonicalizes recompute data before exposing a reader", async () => {
  const source = createWorkbookRuntime({}, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]})).status).toBe("committed");
    const input = JSON.parse(JSON.stringify(source.snapshot().document()));
    input.results.cells["sheet-1"][0].data.value.value = 99;
    expect(validateWorkbookDocumentReader(input)).toMatchObject({status: "rejected", code: "invalidDocument"});
    const validated = validateWorkbookDocumentReader(input, {resultAgreement: "recompute"});
    if (validated.status !== "validated") throw Error(validated.message);
    expect([...validated.document.document.results.cells["sheet-1"]]).toEqual([{row: 0, col: 0, data: {value: {kind: "number", value: 3}}}]);
    input.sheets["sheet-1"].cells[0].data.content.formula = "=999";
    expect([...validated.document.document.sheets["sheet-1"].cells]).toEqual([{row: 0, col: 0, data: {content: {kind: "formula", formula: "=1+2"}}}]);
    expect(validateWorkbookDocumentReader({})).toMatchObject({status: "rejected", code: "invalidDocument"});
  } finally {source.dispose();}
});

it("releases expanded records and avoids observed caches while reusable and partial readers stay alive", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const source = createWorkbookRuntime({rows: 300, cols: 2}, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 256}, (_, row) => [
      {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`},
    ]).flat()})).status).toBe("committed");
    const input = source.snapshot().document(), prepared = prepareWorkbookLoad(input, {});
    if (prepared.status !== "prepared") throw Error(prepared.message);
    const reader = preparedWorkbookLoadReader(prepared.prepared), cells = reader.document.sheets["sheet-1"].cells;
    const observed: WeakRef<object>[] = [], spy = vi.spyOn(PackedGraphCodec.prototype, "read");
    const iterator = cells[Symbol.iterator]();
    try {
      for (let index = 0; index < 128; index++) {
        const next = iterator.next(); if (next.done) throw Error("Missing reader record");
        if (index < 8) observed.push(new WeakRef(next.value.data));
      }
      expect(spy.mock.calls.length).toBeGreaterThan(0);
      for (const call of spy.mock.calls) expect(call[2]).toBe(false);
      spy.mockClear();
      for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
      expect(observed).toHaveLength(8);
      for (const reference of observed) expect(reference.deref()).toBeUndefined();
      iterator.return?.();
      expect([...cells]).toHaveLength(512); expect([...cells]).toHaveLength(512);
      expect(materialize(reader)).toEqual(input);
    } finally {iterator.return?.(); spy.mockRestore();}
  } finally {source.dispose();}
});
