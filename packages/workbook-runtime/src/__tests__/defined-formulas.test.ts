import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-logical";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
const origin = { row: 0, col: 0 };
const create = () => new WorkbookRuntime({ formulaFunctionPacks: [FORMULA_FUNCTION_PACK] }, () => {});
function value(runtime: WorkbookRuntime, row = 0, col = 0) {
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, col);
  return cell.present ? cell.value.value : null;
}

it("evaluates relative and absolute defined formulas at each caller coordinate", async () => {
  const runtime = create();
  await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "name.setFormula", name: "Relative", sheetId: "sheet-1", baseCell: origin, refersTo: "=B1+$C$1" },
    { kind: "cells.write", sheetId: "sheet-1", writes: [
      { row: 0, col: 0, input: "=Relative" }, { row: 1, col: 0, input: "=Relative" },
      { row: 0, col: 1, input: "2" }, { row: 1, col: 1, input: "5" }, { row: 0, col: 2, input: "10" },
    ] },
  ] });
  expect(value(runtime)).toEqual({ kind: "number", value: 12 });
  expect(value(runtime, 1)).toEqual({ kind: "number", value: 15 });
  const before = runtime.read();
  const result = await runtime.execute({ kind: "name.setFormula", name: "Relative", sheetId: "sheet-1", baseCell: origin, refersTo: "=B1*2" });
  expect(value(runtime, 1)).toEqual({ kind: "number", value: 10 });
  if (result.status !== "committed") throw Error("Expected commit");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
});

it("resolves named functions and their nested names in the function's local scope", async () => {
  const runtime = create();
  const result = await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "sheet.create", name: "Data" },
    { kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: origin, refersTo: "=2" },
    { kind: "name.setFormula", name: "Rate", sheetId: "sheet-2", baseCell: origin, refersTo: "=7", scope: {kind: "worksheet", sheetId: "sheet-2"} },
    { kind: "name.setFormula", name: "ApplyRate", sheetId: "sheet-2", baseCell: origin, refersTo: "=LAMBDA(amount,amount*Rate)", scope: {kind: "worksheet", sheetId: "sheet-2"} },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Data!ApplyRate(3)+Rate" }] },
  ] });
  expect(result.status).toBe("committed");
  expect(value(runtime)).toEqual({ kind: "number", value: 23 });
});

it("detects circular name definitions and recovers after replacing one definition", async () => {
  const runtime = create();
  await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "name.setFormula", name: "Alpha", sheetId: "sheet-1", baseCell: origin, refersTo: "=Beta" },
    { kind: "name.setFormula", name: "Beta", sheetId: "sheet-1", baseCell: origin, refersTo: "=Alpha" },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Alpha+1" }] },
  ] });
  expect(value(runtime)).toMatchObject({ kind: "error", type: "#CYCLE!" });
  await runtime.execute({ kind: "name.setFormula", name: "Beta", sheetId: "sheet-1", baseCell: origin, refersTo: "=8" });
  expect(value(runtime)).toEqual({ kind: "number", value: 9 });
});

it("atomically rejects malformed definitions", async () => {
  const runtime = create();
  for (const refersTo of ["text", "=1+"]) {
    const before = runtime.read();
    expect((await runtime.execute({ kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: origin, refersTo })).status).toBe("rejected");
    expect(runtime.read()).toBe(before);
  }
});

it("bounds recursive named functions without publishing a caught evaluator error", async () => {
  const runtime = new WorkbookRuntime({ formulaFunctionPacks: [FORMULA_FUNCTION_PACK], calculationLimits: { maxDynamicDepth: 8 } }, () => {});
  await runtime.execute({ kind: "name.setFormula", name: "Recur", sheetId: "sheet-1", baseCell: origin, refersTo: "=LAMBDA(amount,Recur(amount))" });
  const before = runtime.read();
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=Recur(1)"}]}))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before);
});

it("permits bounded recursive named functions and repeated sibling invocations", async () => {
  const runtime = create();
  await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "name.setFormula", name: "Factorial", sheetId: "sheet-1", baseCell: origin,
      refersTo: "=LAMBDA(amount,IF(amount<=1,1,amount*Factorial(amount-1)))" },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Factorial(5)+Factorial(3)" }] },
  ] });
  expect(value(runtime)).toEqual({ kind: "number", value: 126 });
});

it("rewrites a defined formula when its referenced worksheet is renamed", async () => {
  const runtime = create();
  await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.create", name: "Data"},
    {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "5"}]},
    {kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: origin, refersTo: "=Data!$A$1*2"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=Rate"}]},
  ]});
  await runtime.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "New Data"});
  expect(value(runtime)).toEqual({kind: "number", value: 10});
  expect(runtime.read().state.document.namedRanges.RATE.refersTo).toBe("='New Data'!$A$1*2");
});

it("orders a 10,000-cell chain through a shared relative defined formula without recursive cell evaluation", async () => {
  const runtime = create();
  await runtime.execute({kind: "name.setFormula", name: "NextValue", sheetId: "sheet-1", baseCell: origin, refersTo: "=A2+1"});
  const count = 10_000;
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: count}, (_, row) => ({
    row, col: 0, input: row === count - 1 ? "1" : "=NextValue",
  }))})).status).toBe("committed");
  expect(value(runtime)).toEqual({kind: "number", value: count});
}, 20_000);
