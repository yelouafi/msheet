import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {numberBackend} from "@msheet/core/numeric";
import {createWorkbookRuntime, loadWorkbookRuntime, loadPreparedWorkbookRuntime, prepareWorkbookLoad, preparedWorkbookLoadDocument,
  type PreparedWorkbookLoad, type WorkbookLoadOptions, type WorkbookDocument} from "../index";

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const onError = (error: unknown) => {throw error;};
async function document(inputs: string[], options: WorkbookLoadOptions = packs): Promise<WorkbookDocument> {
  const source = createWorkbookRuntime({rows: 20, cols: 10, ...options}, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: inputs.map((input, row) => ({row, col: 0, input}))})).status).toBe("committed");
    return JSON.parse(JSON.stringify(source.snapshot().document()));
  } finally {source.dispose();}
}
function prepared(input: unknown, options: WorkbookLoadOptions = packs) {
  const result = prepareWorkbookLoad(input, options);
  if (result.status !== "prepared") throw Error(result.message);
  return result;
}
function adopt(load: PreparedWorkbookLoad) {
  const result = loadPreparedWorkbookRuntime(load, {}, onError);
  if (result.status !== "loaded") throw Error(result.message);
  return result;
}

it("reconstructs once, then exports and adopts the same result without evaluating again", async () => {
  let evaluations = 0;
  const options = {formulaFunctionPacks: [{functions: [{id: "probe", canonicalName: "PROBE", category: "test",
    impl: () => {evaluations++; return {kind: "number" as const, value: 7};}}]}]};
  const input = await document(["=PROBE()", "=A1+1"], options);
  evaluations = 0;
  const load = prepared(input, options);
  expect(evaluations).toBe(1);
  expect(Object.isFrozen(load.prepared)).toBe(true);
  expect(Object.keys(load.prepared)).toEqual([]);
  const canonical = preparedWorkbookLoadDocument(load.prepared);
  const loaded = adopt(load.prepared);
  try {
    expect(evaluations).toBe(1);
    expect(canonical).toEqual(input);
    expect(loaded.runtime.snapshot().document()).toEqual(canonical);
    expect(loaded.report).toBe(load.report);
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 8});
  } finally {loaded.runtime.dispose();}
});

it("accepts only genuine unused loads and revokes canonical export on transfer", async () => {
  const forged = Object.freeze({}) as PreparedWorkbookLoad;
  expect(() => adopt(forged)).toThrow("unused prepared workbook load");
  expect(() => preparedWorkbookLoadDocument(forged)).toThrow("unused prepared workbook load");
  const load = prepared(await document(["=1+2"])), loaded = adopt(load.prepared);
  try {
    expect(() => adopt(load.prepared)).toThrow("unused prepared workbook load");
    expect(() => preparedWorkbookLoadDocument(load.prepared)).toThrow("unused prepared workbook load");
    expect(() => adopt(JSON.parse(JSON.stringify(load.prepared)))).toThrow("unused prepared workbook load");
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  } finally {loaded.runtime.dispose();}
});

it("consumes before constructor work, including failed mechanics", async () => {
  const load = prepared(await document(["1"]));
  expect(() => loadPreparedWorkbookRuntime(load.prepared, {preparationScheduler: 1 as never}, onError)).toThrow("preparation scheduler");
  expect(() => adopt(load.prepared)).toThrow("unused prepared workbook load");
});

it("captures input, host functions, arithmetic and limits before adoption", async () => {
  const definition = {id: "custom", canonicalName: "CUSTOM", category: "test", impl: () => ({kind: "number" as const, value: 7})};
  const numericBackend = {...numberBackend, add: (a: Parameters<typeof numberBackend.add>[0], b: Parameters<typeof numberBackend.add>[1]) => numberBackend.fromNumber(a.value + b.value + 10)};
  const options = {formulaFunctionPacks: [{functions: [definition]}], numericBackend, calculationLimits: {maxCellReads: 100}};
  const input = await document(["=CUSTOM()+1"], options), load = prepared(input, options);
  (input.sheets["sheet-1"].cells[0].data.content as {formula: string}).formula = "=999";
  definition.impl = () => ({kind: "number", value: 99});
  numericBackend.add = numberBackend.add;
  options.calculationLimits.maxCellReads = 0;
  const loaded = adopt(load.prepared);
  try {
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 18});
    expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "=CUSTOM()+2"}]})).status).toBe("committed");
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 19});
  } finally {loaded.runtime.dispose();}
});

it("preserves strict rejection, recompute diagnostics and canonical results", async () => {
  const input = await document(["=1+1", "=A1*10"]);
  (input.results.cells["sheet-1"][0].data as {value: unknown}).value = {kind: "number", value: 99};
  expect(prepareWorkbookLoad(input, packs)).toMatchObject({status: "rejected", code: "invalidDocument"});
  const load = prepared(input, {...packs, resultAgreement: "recompute"});
  expect(load.report.changedCells).toBe(1);
  expect(load.report.samples).toEqual([{sheetId: "sheet-1", row: 0, col: 0, reason: "changed"}]);
  const canonical = preparedWorkbookLoadDocument(load.prepared), loaded = adopt(load.prepared);
  const strict = loadWorkbookRuntime(canonical, packs, onError);
  if (strict.status !== "loaded") throw Error(strict.message);
  try {
    expect(strict.report.changedCells).toBe(0);
    expect(loaded.runtime.snapshot().document()).toEqual(canonical);
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 20});
  } finally {strict.runtime.dispose(); loaded.runtime.dispose();}
});

it("retains volatile evaluation stamps and spills exactly", async () => {
  const input = await document(["=RAND()", "=NOW()", "=RANDARRAY(2,2)"]);
  const load = prepared(input), loaded = adopt(load.prepared);
  try {expect(loaded.runtime.snapshot().document()).toEqual(input);}
  finally {loaded.runtime.dispose();}
});

it("reports resource errors and carries their limits into the adopted runtime", async () => {
  const input = await document(["1", "2", "3", "=SUM(A1:A3)"]);
  const load = prepared(input, {...packs, calculationLimits: {maxCellReads: 1}, resultAgreement: "recompute"});
  expect(load.report.resourceErrors).toBe(1);
  const loaded = adopt(load.prepared);
  try {
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 3, col: 0})?.value).toEqual({kind: "error", type: "#CALC!"});
    expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 0, input: "=SUM(A1:A3)"}]})).status).toBe("committed");
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 4, col: 0})?.value).toEqual({kind: "error", type: "#CALC!"});
  } finally {loaded.runtime.dispose();}
});
