import { describe, expect, it, vi } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { inaccessibleFormulaResult } from "./helpers/inaccessible-formula-result";
import { readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";

const value = (runtime: WorkbookRuntime, sheetId: string, row = 0, col = 0) => {
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells[sheetId], row, col);
  return cell.present ? cell.value.value : null;
};

describe("atomic worksheet lifecycle", () => {
  it("creates a sheet and resolves missing-sheet dependencies in the same publication, with exact history", async () => {
    const runtime = new WorkbookRuntime({ rows: 12, cols: 7 }, () => {});
    await runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "='Data set'!A1+2" }] });
    expect(value(runtime, "sheet-1")).toMatchObject({ kind: "error", type: "#REF!" });
    const before = runtime.read();
    const listener = vi.fn(() => expect(value(runtime, "sheet-1")).toEqual({ kind: "number", value: 2 }));
    const unsubscribe = runtime.subscribe(listener);
    const result = await runtime.execute({ kind: "sheet.create", name: "Data set", index: 0 });
    unsubscribe();
    expect(listener).toHaveBeenCalledTimes(1);
    expect(runtime.read().state.document.sheetOrder).toEqual(["sheet-2", "sheet-1"]);
    expect(runtime.read().state.document.sheets["sheet-2"]).toMatchObject({ name: "Data set", gridRows: 12, gridCols: 7 });
    const after = runtime.read();
    if (result.status !== "committed") throw Error("Expected commit");
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.read().state).toBe(before.state);
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.read().state).toBe(after.state);
    await runtime.execute({ kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "8" }] });
    expect(value(runtime, "sheet-1")).toEqual({ kind: "number", value: 10 });
  });

  it.each(["", " ", "Sheet1", "sHeEt1", "bad/name", "'quoted", "quoted'", "x".repeat(32)])("rejects invalid/duplicate name %j without consuming identities", async name => {
    const runtime = new WorkbookRuntime({}, () => {});
    const before = runtime.read();
    expect((await runtime.execute({ kind: "sheet.create", name })).status).toBe("rejected");
    expect(runtime.read()).toBe(before);
    await runtime.execute({ kind: "sheet.create", name: "Data" });
    expect(runtime.read().state.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
  });

  it("treats worksheet names separately from internal sheet identities", async () => {
    const runtime = new WorkbookRuntime({}, () => {});
    await runtime.execute({ kind: "sheet.create", name: "sheet-1" });
    await runtime.execute({ kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "7" }] });
    await runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [
      { row: 0, col: 0, input: "='sheet-1'!A1+1" }, { row: 0, col: 1, input: "=A1+1" },
    ] });
    expect(value(runtime, "sheet-1")).toEqual({ kind: "number", value: 8 });
    expect(value(runtime, "sheet-1", 0, 1)).toEqual({ kind: "number", value: 9 });
  });

  it("reorders only complete permutations and preserves worksheet identity", async () => {
    const runtime = new WorkbookRuntime({}, () => {});
    await runtime.execute({ kind: "sheet.create", name: "Second" });
    const sheets = runtime.read().state.document.sheets;
    for (const sheetIds of [["sheet-1"], ["sheet-1", "sheet-1"], ["sheet-1", "unknown"]]) {
      expect((await runtime.execute({ kind: "sheet.reorder", sheetIds })).status).toBe("rejected");
    }
    expect((await runtime.execute({ kind: "sheet.reorder", sheetIds: ["sheet-1", "sheet-2"] })).status).toBe("unchanged");
    expect((await runtime.execute({ kind: "sheet.reorder", sheetIds: ["sheet-2", "sheet-1"] })).status).toBe("committed");
    expect(runtime.read().state.document.sheets).toBe(sheets);
  });
});

it("discards sheet creation and its identity allocation when calculation fails", async () => {
  let fail = false;
  const runtime = new WorkbookRuntime({ formulaFunctionPacks: [{ functions: [{
    id: "probe", canonicalName: "PROBE", category: "test",
    impl: () => fail ? inaccessibleFormulaResult() : { kind: "number", value: 1 },
  }] }] }, () => {});
  await runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=PROBE()" }] });
  const before = runtime.read();
  const listener = vi.fn();
  runtime.subscribe(listener);
  fail = true;
  await expect(runtime.execute({ kind: "sheet.create", name: "Data" })).rejects.toThrow("Host result unavailable");
  expect(runtime.read()).toBe(before);
  expect(listener).not.toHaveBeenCalled();
  fail = false;
  await runtime.execute({ kind: "sheet.create", name: "Data" });
  expect(runtime.read().state.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
});

it("detects cross-sheet cycles and recovers after editing either worksheet", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({ kind: "sheet.create", name: "Data" });
  await runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Data!A1+1" }] });
  await runtime.execute({ kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "=Sheet1!A1+1" }] });
  for (const id of ["sheet-1", "sheet-2"]) expect(value(runtime, id)).toMatchObject({ kind: "error", type: "#CYCLE!" });
  await runtime.execute({ kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "4" }] });
  expect(value(runtime, "sheet-1")).toEqual({ kind: "number", value: 5 });
});

it("renames references, preserves identity and restores exact formulas through history", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({ kind: "sheet.create", name: "Inputs" });
  await runtime.execute({ kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "4" }] });
  await runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [
    { row: 0, col: 0, input: "=inputs!A1+1" }, { row: 0, col: 1, input: '="Inputs!A1"' },
  ] });
  const before = runtime.read();
  const result = await runtime.execute({ kind: "sheet.rename", sheetId: "sheet-2", name: "O'Brien" });
  expect(value(runtime, "sheet-1")).toEqual({ kind: "number", value: 5 });
  expect(value(runtime, "sheet-1", 0, 1)).toBe("Inputs!A1");
  expect(runtime.read().state.document.sheets["sheet-2"].name).toBe("O'Brien");
  const cell = readStoredCell<AuthoredCell>(runtime.read().state.document.sheets["sheet-1"].cells, 0, 0);
  expect(cell.present && cell.value.content).toEqual({ kind: "formula", formula: "='O''Brien'!A1+1" });
  const after = runtime.read();
  if (result.status !== "committed") throw Error("Expected commit");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  await runtime.restore(result.commit.history, "redo");
  expect(runtime.read().state).toBe(after.state);
  expect((await runtime.execute({ kind: "sheet.rename", sheetId: "sheet-2", name: "Sheet1" })).status).toBe("rejected");
  expect(runtime.read().state).toBe(after.state);
});
