import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import {logicalStorageData} from "./helpers/logical-storage-data";
import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { reconstructDocumentResults } from "../reconstruct-document-results";
import { createFormulaEnvironment } from "../formula-environment";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { readStoredCell } from "../internal/cell-store";
import {loadWorkbookRuntime} from "../index";

it("rebuilds nonempty literal caches while keeping annotation-only cells sparse", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=A1*2"}]});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 2, note: {author: "A", text: "Metadata only"}}]});
  const before = runtime.snapshot().document();
  const document = {...before, results: {...before.results, cells: {...before.results.cells,
    [sheetId]: before.results.cells[sheetId].filter(cell => cell.row !== 0 || cell.col !== 0)}}};
  // A file without a literal cache is no fixed point of load and save, so it is a counted difference: strict refuses it.
  expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "recompute"}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  expect(loaded.report).toMatchObject({changedCells: 1, samples: [{sheetId, row: 0, col: 0, reason: "changed"}]});
  expect(loaded.runtime.snapshot().document()).toEqual(before);
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 6});
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=A1+B1"}]})).status).toBe("committed");
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 9});
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "4"}]})).status).toBe("committed");
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 8});
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 12});
  expect(runtime.snapshot().document()).toEqual(before);
});

const limits = resolveCalculationLimits(), registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
    {row: 4, col: 0, input: "=SUBTOTAL(109,A2:A3)"}, {row: 0, col: 2, input: "=RAND()"},
  ]});
  await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  return runtime;
}
function decode(runtime: WorkbookRuntime, input: unknown, options = {}) {
  const state = runtime.read().state;
  return reconstructDocumentResults({document: state.document, identities: state.identities}, input, registry, limits,
    createCommandBudget(resolveCalculationLimits(options)));
}

it("reconstructs exported formulas, Pivots and visibility together without publishing", async () => {
  const runtime = await fixture(), original = runtime.read().state;
  const input = JSON.parse(JSON.stringify(runtime.snapshot().document().results));
  const result = decode(runtime, input);
  if (result.status !== "prepared") throw new Error(`Unexpected ${result.status}`);
  expect(logicalStorageData(result.state.calculation.cells)).toEqual(logicalStorageData(original.calculation.cells));
  expect(logicalStorageData(result.state.calculation.generated)).toEqual(logicalStorageData(original.calculation.generated));
  expect(result.state.calculation.pivots).toEqual(original.calculation.pivots);
  expect(readSheetFilteredRows(result.state.document, "sheet-1")).toEqual({1: true});
  expect(readStoredCell(result.state.calculation.cells["sheet-1"], 4, 0)).toMatchObject({value: {value: {kind: "number", value: 9}}});
  input.pivots["pivot-1"].sourceSnapshot.records[0].amount.value = 500;
  expect(result.state.calculation.pivots["pivot-1"].sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 3});
  expect(Object.isFrozen(result.state)).toBe(true);
  expect(runtime.read().state).toBe(original);
});

it("rejects incomplete catalogs and late cross-part corruption", async () => {
  const runtime = await fixture(), original = runtime.read().state;
  for (const mutate of [
    (input: any) => {input.cells = {};},
    (input: any) => {input.formulaEvaluations.extra = [];},
    (input: any) => {input.formulaEvaluations["sheet-1"].pop();},
    (input: any) => {input.pivots = {};},
    (input: any) => {input.filteredRows = {};},
    (input: any) => {input.cells["sheet-1"].find((cell: any) => cell.row === 4).data.value.value = 99;},
  ]) {
    const input = JSON.parse(JSON.stringify(runtime.snapshot().document().results)); mutate(input);
    expect(() => decode(runtime, input)).toThrow();
  }
  const getter = vi.fn(), input = {...runtime.snapshot().document().results}; Object.defineProperty(input, "filteredRows", {get: getter});
  expect(() => decode(runtime, input)).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(runtime.read().state).toBe(original);
});

it("applies one budget to the complete reconstruction and supports empty workbooks", async () => {
  const runtime = await fixture();
  expect(() => decode(runtime, runtime.snapshot().document().results, {maxCellReads: 1})).toThrow("Calculation limit");
  expect(decode(runtime, runtime.snapshot().document().results).status).toBe("prepared");
  const empty = new WorkbookRuntime({}, () => {});
  expect(decode(empty, empty.snapshot().document().results).status).toBe("prepared");
});
