import {expect, it} from "vitest";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {FORMULA_FUNCTION_PACK} from "@msheet/formula-pack-logical";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1", cell = {row: 0, col: 0};
const key = getNamedRangeStorageKey;
const numeric = (value: number) => ({kind: "scalar", value: {kind: "number", value}});

it("reports a named function without evaluating its unbound parameters", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  expect((await runtime.execute({kind: "name.setFormula", name: "Double", sheetId, baseCell: cell, refersTo: "=LAMBDA(amount,amount*2)"})).status).toBe("committed");
  expect(runtime.snapshot().definedNameValue(key("Double"), sheetId, cell)).toEqual({kind: "function"});
});

it("reads exact name identities despite shadowing, with caller-relative and nested scope semantics", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const scope = {kind: "worksheet" as const, sheetId};
  const commands: WorkbookCommand[] = [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "3"}, {row: 1, col: 1, input: "9"}]},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=2"},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=7", scope},
    {kind: "name.setFormula", name: "Relative", sheetId, baseCell: cell, refersTo: "=B1+Rate"},
  ];
  for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot();
  let publications = 0;
  runtime.subscribe(() => publications++);
  expect(before.definedNameValue(key("Rate"), sheetId, cell)).toEqual(numeric(2));
  expect(before.definedNameValue(key("Rate", scope), sheetId, cell)).toEqual(numeric(7));
  expect(before.definedNameValue(key("Relative"), sheetId, cell)).toEqual(numeric(10));
  expect(before.definedNameValue(key("Relative"), sheetId, {row: 1, col: 0})).toEqual(numeric(16));
  expect(publications).toBe(0);
  expect((await runtime.execute({kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=20"})).status).toBe("committed");
  expect(before.definedNameValue(key("Rate"), sheetId, cell)).toEqual(numeric(2));
  expect(runtime.snapshot().definedNameValue(key("Rate"), sheetId, cell)).toEqual(numeric(20));
  expect(Object.isFrozen(before.definedNameValue(key("Rate"), sheetId, cell))).toBe(true);
});

it("returns owned scalar errors and compact collections without exposing evaluator references", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  for (const [name, refersTo] of [["Broken", "=1/0"], ["Cycle", "=Cycle"], ["Many", "={1,2}"], ["One", "={4}"], ["Areas", "=($A$1,$B$1)"]])
    expect((await runtime.execute({kind: "name.setFormula", name, sheetId, baseCell: cell, refersTo})).status).toBe("committed");
  const snapshot = runtime.snapshot();
  expect(snapshot.definedNameValue(key("Broken"), sheetId, cell)).toMatchObject({kind: "scalar", value: {kind: "error", type: "#DIV/0!"}});
  expect(snapshot.definedNameValue(key("Cycle"), sheetId, cell)).toMatchObject({kind: "scalar", value: {kind: "error", type: "#CYCLE!"}});
  expect(snapshot.definedNameValue(key("Many"), sheetId, cell)).toEqual({kind: "collection"});
  expect(snapshot.definedNameValue(key("Areas"), sheetId, cell)).toEqual({kind: "collection"});
  expect(snapshot.definedNameValue(key("One"), sheetId, cell)).toEqual(numeric(4));
  expect(snapshot.definedNameValue("__proto__", sheetId, cell)).toBeNull();
  expect(() => snapshot.definedNameValue(key("One"), "missing", cell)).toThrow(RangeError);
  expect(() => snapshot.definedNameValue(key("One"), sheetId, {row: -1, col: 0})).toThrow(RangeError);
});

it("bounds evaluation without poisoning subsequent reads or workbook commands", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxArrayCells: 3}}, () => {});
  expect((await runtime.execute({kind: "name.setRange", name: "Large", sheetId, start: cell, end: {row: 9, col: 9}})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setFormula", name: "Small", sheetId, baseCell: cell, refersTo: "=5"})).status).toBe("committed");
  // The named range holds values: blank rows past the used ones cost nothing.
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [9].map(row => ({row, col: 9, input: "1"}))})).status).toBe("committed");
  const snapshot = runtime.snapshot();
  expect(() => snapshot.definedNameValue(key("Large"), sheetId, cell)).toThrow("Calculation limit exceeded: maxArrayCells");
  expect(snapshot.definedNameValue(key("Small"), sheetId, cell)).toEqual(numeric(5));
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "8"}]})).status).toBe("committed");
});
