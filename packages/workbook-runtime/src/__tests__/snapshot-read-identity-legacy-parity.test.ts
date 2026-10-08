import {expect, expectTypeOf, it} from "vitest";
import {createWorkbookRuntime, type WorkbookSheetSnapshot} from "../index";

it("preserves retained cell and nested-field identity across repeated and interleaved reads", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), id = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "1234"}, {row: 1, col: 0, input: "={1,2}"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {bold: true}}]})).status).toBe("committed");
    const before = runtime.snapshot(), sheet = before.sheet(id), cell = before.cell(id, {row: 0, col: 0})!;
    const format = cell.format, source = cell.source, spill = before.cell(id, {row: 1, col: 1})!;
    for (let index = 0; index < 1_000; index++) {
      before.cell(id, {row: index % 8, col: Math.floor(index / 8) % 8});
      expect(before.sheet(id)).toBe(sheet);
      const repeated = before.cell(id, {row: 0, col: 0});
      expect(repeated).toBe(cell); expect(repeated?.format).toBe(format); expect(repeated?.source).toBe(source);
      expect(before.cell(id, {row: 1, col: 1})).toBe(spill);
    }
    expect(Reflect.defineProperty(format!, "bold", {value: false})).toBe(false);
    expect(Reflect.set(format!, "bold", false)).toBe(false);
    expect(format?.bold).toBe(true);
    const edit = await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "9"}, {row: 1, col: 0, input: "4"}]});
    expect(edit.status).toBe("committed"); if (edit.status !== "committed") throw Error(JSON.stringify(edit));
    expect(runtime.snapshot().cell(id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
    expect(runtime.snapshot().cell(id, {row: 1, col: 1})).toBeUndefined();
    expect(before.cell(id, {row: 0, col: 0})).toBe(cell); expect(cell.value).toEqual({kind: "number", value: 1234});
    expect(before.cell(id, {row: 1, col: 1})).toBe(spill); expect(spill.value).toEqual({kind: "number", value: 2});
    expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().cell(id, {row: 0, col: 0})).toEqual(cell);
    expect(before.sheet(id)).toBe(sheet);
    expect(() => before.cell(id, {row: -1, col: 0})).toThrow(RangeError);
    expect(() => before.cell("missing", {row: 0, col: 0})).toThrow(RangeError);
  } finally {runtime.dispose();}
});

it("keeps retained sheet and cell views deeply immutable without exposing cell storage", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), id = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
    const snapshot = runtime.snapshot(), sheet = snapshot.sheet(id), cell = snapshot.cell(id, {row: 0, col: 0})!;
    expectTypeOf(snapshot.sheets).toEqualTypeOf<readonly WorkbookSheetSnapshot[]>();
    expectTypeOf(cell.input).toEqualTypeOf<string>();
    if (false) {
      // @ts-expect-error Published cell inputs are statically read-only.
      cell.input = "mutated";
      // @ts-expect-error Published sheet collections are statically read-only.
      snapshot.sheets.push(sheet);
    }
    expect(runtime.snapshot()).toBe(snapshot); expect(snapshot.sheet(id)).toBe(sheet); expect(snapshot.cell(id, {row: 0, col: 0})).toBe(cell);
    expect(Object.isFrozen(snapshot.sheets)).toBe(true); expect(Object.isFrozen(sheet)).toBe(true);
    expect(() => { (cell as {input: string}).input = "mutated"; }).toThrow();
    expect(() => { (sheet.columnWidths as Record<string, number>)["1"] = 999; }).toThrow();
    expect(() => { delete (cell as {input?: string}).input; }).toThrow();
    expect(() => Object.defineProperty(cell, "input", {value: "mutated"})).toThrow();
    expect(() => Object.setPrototypeOf(cell, {hostile: true})).toThrow();
    expect(() => (snapshot.sheets as unknown[]).push({id: "hostile"})).toThrow();
    expect(Reflect.get(sheet, "cells")).toBeUndefined();
    // Frozen plain records intentionally allow these harmless idempotent calls.
    expect(Object.getPrototypeOf(cell)).toBeNull();
    expect(Object.setPrototypeOf(cell, null)).toBe(cell); expect(Object.preventExtensions(cell)).toBe(cell);
    expect(snapshot.cellEditorInput(id, {row: 0, col: 0})).toBe("source");
    expect(snapshot.sheet(id)).toBe(sheet); expect(snapshot.cell(id, {row: 0, col: 0})).toBe(cell);
  } finally {runtime.dispose();}
});
