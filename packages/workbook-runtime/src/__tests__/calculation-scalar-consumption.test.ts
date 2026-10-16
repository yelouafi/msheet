import {afterEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {consumeStoredCellPayload, readStoredCell} from "../internal/cell-store";
import {PackedGraphCodec} from "../internal/packed-graph";
import {strictReload} from "./helpers/strict-reload";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const onError = (error: unknown) => {throw error;};
afterEach(() => {vi.restoreAllMocks();});

it("recalculates unchanged packed scalars without expanding old result records and retains exact roots", async () => {
  const runtime = new WorkbookRuntime({rows: 130, cols: 3}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 130}, (_, row) => [
        {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`}, {row, col: 2, input: `=B${row + 1}+1`},
      ]).flat(),
    })).status).toBe("committed");
    const before = runtime.read().state, cells = before.calculation.cells["sheet-1"], packs = new Set<unknown>();
    for (const row of [0, 64]) for (const col of [1, 2])
      packs.add(consumeStoredCellPayload(cells, row, col, payload => payload.packedGraph));
    expect(packs.size).toBe(4); expect(packs.has(undefined)).toBe(false);
    const original = PackedGraphCodec.prototype.read;
    let expanded = 0;
    const read = vi.spyOn(PackedGraphCodec.prototype, "read").mockImplementation(function (this: PackedGraphCodec<unknown>, pack, slot, remember) {
      if (packs.has(pack)) expanded++;
      return original.call(this, pack, slot, remember);
    });
    const recalculated = await runtime.execute({kind: "workbook.recalculate", mode: "all"});
    read.mockRestore();
    expect(recalculated.status).toBe("committed"); expect(expanded).toBe(0);
    expect(runtime.read().state.calculation.cells["sheet-1"]).toBe(cells);
    expect(runtime.read().state.calculation.dependencies["sheet-1"]).toBe(before.calculation.dependencies["sheet-1"]);
    expect(runtime.read().state.calculation.readIndex).toBe(before.calculation.readIndex);
    expect(runtime.snapshot().cell("sheet-1", {row: 129, col: 2})?.value).toEqual({kind: "number", value: 131});
    const edited = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 64, col: 1, input: "=(A65)+1"}]});
    expect(edited.status).toBe("committed"); expect(runtime.read().state.calculation.cells["sheet-1"]).toBe(cells);
    if (edited.status !== "committed") throw Error("Missing edit history");
    expect((await runtime.restore(edited.commit.history, "undo")).status).toBe("committed");
    expect(runtime.read().state.calculation.cells["sheet-1"]).toBe(cells);
    expect((await runtime.restore(edited.commit.history, "redo")).status).toBe("committed");
    expect(runtime.read().state.calculation.cells["sheet-1"]).toBe(cells);
    expect(readStoredCell(before.calculation.cells["sheet-1"], 64, 1)).toEqual({present: true, value: {value: {kind: "number", value: 65}}});
    strictReload(runtime, {});
  } finally {runtime.dispose();}
});

it("moves scalars through boundary-crossing spills and back without retaining old spill metadata or changing history", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 130, cols: 5}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 31, col: 0, input: "=7"}, {row: 63, col: 0, input: "=9"},
      {row: 0, col: 2, input: "=A33+A65"},
    ]})).status).toBe("committed");
    const scalar = runtime.snapshot();
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 31, col: 0, input: "={7;8}"}, {row: 63, col: 0, input: "={9;10}"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 18});
    const held = runtime.snapshot(), original = held.document();
    const edited = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 31, col: 0, input: "=7"}, {row: 63, col: 0, input: "=9"},
    ]});
    expect(edited.status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 0});
    for (const row of [32, 64]) expect(runtime.snapshot().cell("sheet-1", {row, col: 0})).toBeUndefined();
    for (const [row, value] of [[31, 7], [63, 9]])
      expect(readStoredCell(runtime.read().state.calculation.cells["sheet-1"], row, 0)).toEqual({present: true, value: {value: {kind: "number", value}}});
    const after = runtime.snapshot().document();
    if (edited.status !== "committed") throw Error("Missing edit history");
    expect((await runtime.restore(edited.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(edited.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
    expect(held.document()).toEqual(original);
    for (const row of [32, 64]) expect(scalar.cell("sheet-1", {row, col: 0})).toBeUndefined();
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("keeps scalar kinds, error messages and sparse cross-sheet coordinates exact through full and local calculation", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 1048576, cols: 16384}, onError);
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Data"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
      {row: 1048575, col: 16383, input: "=17"}, {row: 0, col: 0, input: "=TRUE"},
      {row: 31, col: 0, input: '=\"text\"'}, {row: 32, col: 0, input: "=1/0"},
      {row: 63, col: 0, input: "=NA()"}, {row: 64, col: 0, input: '=\"\"'},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=Data!XFD1048576"}, {row: 0, col: 1, input: "=Data!A33"},
      {row: 0, col: 2, input: "=Data!A1"}, {row: 0, col: 3, input: "=Data!A32"},
    ]})).status).toBe("committed");
    const before = runtime.read().state;
    expect((await runtime.execute({kind: "workbook.recalculate", mode: "all"})).status).toBe("committed");
    for (const sheetId of ["sheet-1", "sheet-2"]) expect(runtime.read().state.calculation.cells[sheetId]).toBe(before.calculation.cells[sheetId]);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 17});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toMatchObject({kind: "error", type: "#DIV/0!"});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toBe(true);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 3})?.value).toBe("text");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 1048575, col: 16383, input: "=23"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 23});
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});
