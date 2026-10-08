import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {readStoredCell} from "../internal/cell-store";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

it("retains stable dependency storage while replacing changed branch reads and restoring history", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const sheetId = "sheet-1";
  const write = (col: number, input: string) => runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});
  const dependencies = () => readStoredCell(runtime.read().state.calculation.dependencies[sheetId], 0, 3);
  const value = () => runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value;
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: ["10", "TRUE", "20", "=IF(B1,A1,C1)"].map((input, col) => ({row: 0, col, input}))})).status).toBe("committed");
    const first = dependencies(); if (!first.present) throw Error("Missing dependencies");
    expect((await write(0, "11")).status).toBe("committed");
    expect(value()).toEqual({kind: "number", value: 11});
    const stable = dependencies(); if (!stable.present) throw Error("Missing dependencies");
    expect(stable.value).toBe(first.value);
    const before = runtime.snapshot().document();
    const switched = await write(1, "FALSE");
    expect(switched.status).toBe("committed");
    if (switched.status !== "committed") throw Error("Expected branch change");
    const changed = dependencies(); if (!changed.present) throw Error("Missing dependencies");
    expect(changed.value).not.toEqual(first.value);
    expect(value()).toEqual({kind: "number", value: 20});
    const after = runtime.snapshot().document();
    await runtime.restore(switched.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(switched.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
    expect((await write(0, "100")).status).toBe("committed");
    expect(value()).toEqual({kind: "number", value: 20});
    expect((await write(2, "21")).status).toBe("committed");
    expect(value()).toEqual({kind: "number", value: 21});
  } finally {runtime.dispose();}
});
