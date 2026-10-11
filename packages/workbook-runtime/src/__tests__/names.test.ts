import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import { strictReload } from "./helpers/strict-reload";

function create() { return new WorkbookRuntime({ formulaFunctionPacks: [aggregates], settings: { workbookName: "Book" } }, () => {}); }
function value(runtime: WorkbookRuntime, sheetId = "sheet-1", row = 0, col = 0) {
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells[sheetId], row, col);
  return cell.present ? cell.value.value : null;
}

it("defines, retargets and removes a name with calculated results and exact history", async () => {
  const runtime = create();
  await runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [
    { row: 0, col: 0, input: "=SUM(Amounts)" }, { row: 1, col: 0, input: "3" }, { row: 2, col: 0, input: "5" },
  ] });
  expect(value(runtime)).toMatchObject({ kind: "error", type: "#NAME?" });
  const before = runtime.read();
  const listener = vi.fn(() => expect(value(runtime)).toEqual({ kind: "number", value: 8 }));
  const unsubscribe = runtime.subscribe(listener);
  const result = await runtime.execute({ kind: "name.setRange", name: "Amounts", sheetId: "sheet-1", start: { row: 2, col: 0 }, end: { row: 1, col: 0 } });
  unsubscribe();
  expect(listener).toHaveBeenCalledTimes(1);
  const after = runtime.read();
  if (result.status !== "committed") throw Error("Expected commit");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  await runtime.restore(result.commit.history, "redo");
  expect(runtime.read().state).toBe(after.state);
  expect((await runtime.execute({ kind: "name.setRange", name: "Amounts", sheetId: "sheet-1", start: { row: 1, col: 0 }, end: { row: 2, col: 0 } })).status).toBe("unchanged");
  await runtime.execute({ kind: "name.setRange", name: "Amounts", sheetId: "sheet-1", start: { row: 2, col: 0 } });
  expect(value(runtime)).toEqual({ kind: "number", value: 5 });
  await runtime.execute({ kind: "name.remove", name: "amounts" });
  expect(value(runtime)).toMatchObject({ kind: "error", type: "#NAME?" });
  expect((await runtime.execute({ kind: "name.remove", name: "amounts" })).status).toBe("unchanged");
});

it("separates local, workbook and explicitly qualified names", async () => {
  const runtime = create();
  await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "sheet.create", name: "Data" },
    { kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "2" }, { row: 1, col: 0, input: "7" }] },
    { kind: "name.setRange", name: "Rate", sheetId: "sheet-2", start: { row: 0, col: 0 } },
    { kind: "name.setRange", name: "Rate", sheetId: "sheet-2", start: { row: 1, col: 0 }, scope: { kind: "worksheet", sheetId: "sheet-1" } },
    { kind: "cells.write", sheetId: "sheet-1", writes: [
      { row: 0, col: 0, input: "=rate" }, { row: 0, col: 1, input: "=Book!Rate" },
      { row: 0, col: 2, input: "=Data!Rate" }, { row: 0, col: 3, input: "=Unknown!Rate" },
    ] },
    { kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 1, input: "=Rate" }, { row: 0, col: 2, input: "=Sheet1!Rate" }] },
  ] });
  expect(value(runtime)).toEqual({ kind: "number", value: 7 });
  expect(value(runtime, "sheet-1", 0, 1)).toEqual({ kind: "number", value: 2 });
  for (const col of [2, 3]) expect(value(runtime, "sheet-1", 0, col)).toMatchObject({ kind: "error", type: "#NAME?" });
  expect(value(runtime, "sheet-2", 0, 1)).toEqual({ kind: "number", value: 2 });
  expect(value(runtime, "sheet-2", 0, 2)).toEqual({ kind: "number", value: 7 });
  await runtime.execute({ kind: "name.remove", name: "Rate", scope: { kind: "worksheet", sheetId: "sheet-1" } });
  expect(value(runtime)).toEqual({ kind: "number", value: 2 });
});

it("projects named ranges and clears obsolete spill children when retargeting", async () => {
  const runtime = create();
  await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Values" }, { row: 2, col: 0, input: "3" }, { row: 3, col: 0, input: "4" }] },
    { kind: "name.setRange", name: "Values", sheetId: "sheet-1", start: { row: 2, col: 0 }, end: { row: 3, col: 0 } },
  ] });
  expect(value(runtime)).toEqual({ kind: "number", value: 3 });
  expect(value(runtime, "sheet-1", 1, 0)).toEqual({ kind: "number", value: 4 });
  await runtime.execute({ kind: "name.setRange", name: "Values", sheetId: "sheet-1", start: { row: 3, col: 0 } });
  expect(value(runtime)).toEqual({ kind: "number", value: 4 });
  expect(value(runtime, "sheet-1", 1, 0)).toBeNull();
});

it("detects cycles through a name and recovers after its target changes", async () => {
  const runtime = create();
  await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Rate+1" }, { row: 1, col: 0, input: "4" }] },
    { kind: "name.setRange", name: "Rate", sheetId: "sheet-1", start: { row: 0, col: 0 } },
  ] });
  expect(value(runtime)).toMatchObject({ kind: "error", type: "#CYCLE!" });
  await runtime.execute({ kind: "name.setRange", name: "Rate", sheetId: "sheet-1", start: { row: 1, col: 0 } });
  expect(value(runtime)).toEqual({ kind: "number", value: 5 });
});

it.each(["A1", "R", "TRUE", "bad name", ""])("rejects invalid name %j without publication", async name => {
  const runtime = create();
  const before = runtime.read();
  expect((await runtime.execute({ kind: "name.setRange", name, sheetId: "sheet-1", start: {row: 0, col: 0} })).status).toBe("rejected");
  expect(runtime.read()).toBe(before);
});

it("defines a name whose target exceeds the array limit; the formula using it shows #CALC! and the export reloads strictly", async () => {
  const calculationLimits = { maxArrayCells: 2 };
  const runtime = new WorkbookRuntime({ calculationLimits }, () => {});
  await runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Values" }] });
  expect(value(runtime)).toMatchObject({ kind: "error", type: "#NAME?" });
  expect(await runtime.execute({ kind: "name.setRange", name: "Values", sheetId: "sheet-1", start: {row: 5, col: 0}, end: {row: 9, col: 0} }))
    .toMatchObject({ status: "committed" });
  expect(value(runtime)).toMatchObject({ kind: "error", type: "#CALC!" });
  const reloaded = strictReload(runtime, { calculationLimits }, [{sheetId: "sheet-1", row: 0, col: 0}]);
  expect(reloaded.report).toMatchObject({ resourceErrors: 1, changedCells: 0 });
  expect(reloaded.values).toEqual([{ kind: "error", type: "#CALC!" }]);
});

it("preserves local-name identity across sheet rename", async () => {
  const runtime = create();
  await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "sheet.create", name: "Data" },
    { kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "6" }] },
    { kind: "name.setRange", name: "Rate", sheetId: "sheet-2", start: { row: 0, col: 0 }, scope: {kind: "worksheet", sheetId: "sheet-2"} },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Data!Rate+1" }] },
  ] });
  await runtime.execute({ kind: "sheet.rename", sheetId: "sheet-2", name: "Renamed" });
  expect(value(runtime)).toEqual({ kind: "number", value: 7 });
  expect(runtime.read().state.document.namedRanges["worksheet:sheet-2:RATE"].scope).toEqual({ kind: "worksheet", sheetId: "sheet-2" });
});
it("charges named formula translation and parsing to the command budget without publishing a partial result", async () => {
  const runtime = new WorkbookRuntime({calculationLimits: {maxExpressionSteps: 500}}, () => {});
  const defined = await runtime.execute({kind: "name.setFormula", name: "LongText", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: `="${"x".repeat(600)}"`});
  expect(defined.status).toBe("committed");
  const before = runtime.read(), listener = vi.fn(); runtime.subscribe(listener);
  const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=LongText"}]});
  expect(result).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before); expect(listener).not.toHaveBeenCalled();
});
it("meters repeated named-expression expansion inside the one formula that uses it", async () => {
  const calculationLimits = {maxExpressionSteps: 500};
  const runtime = new WorkbookRuntime({calculationLimits}, () => {});
  expect((await runtime.execute({kind: "name.setFormula", name: "TextPiece", sheetId: "sheet-1", baseCell: {row: 0, col: 0},
    refersTo: `="${"x".repeat(100)}"`})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=TextPiece"}]})).status).toBe("committed");
  expect(value(runtime)).toBe("x".repeat(100));
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=TextPiece&TextPiece&TextPiece&TextPiece"}]})).status)
    .toBe("committed");
  expect(value(runtime)).toMatchObject({kind: "error", type: "#CALC!"});
  const reloaded = strictReload(runtime, {calculationLimits}, [{sheetId: "sheet-1", row: 0, col: 0}]);
  expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0});
  expect(reloaded.values).toEqual([{kind: "error", type: "#CALC!"}]);
});
