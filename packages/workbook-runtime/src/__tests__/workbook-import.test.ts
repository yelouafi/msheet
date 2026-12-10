import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../create-workbook-runtime";
import {createFormulaEnvironment} from "../formula-environment";
import {resolveCalculationLimits, createCalculationBudget} from "../model/calculation-limits";
import {prepareWorkbookImport} from "../prepare-workbook-import";
import {exportWorkbookDocument} from "../export-workbook-document";
import {ownData} from "../internal/owned-data";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS), limits = resolveCalculationLimits();

it("recalculates import formulas and produces a strictly loadable native document", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "=RAND()"}, {row: 1, col: 0, input: "=A1+1"}, {row: 2, col: 0, input: "=SEQUENCE(1,2)"},
  ]});
  const before = runtime.snapshot(), {results, ...authored} = before.document();
  const input = {authored, retainedPivots: results.pivots, evaluation: {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42}};
  const first = prepareWorkbookImport(input, registry, limits), second = prepareWorkbookImport(input, registry, limits);
  if (first.status !== "prepared" || second.status !== "prepared") throw new Error("Expected prepared import");
  const document = exportWorkbookDocument(ownData(first.state), createCalculationBudget(limits));
  expect(exportWorkbookDocument(ownData(second.state), createCalculationBudget(limits))).toEqual(document);
  const loaded = loadWorkbookRuntime(document, options, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().cell("sheet-1", {row: 2, col: 1})?.value).toEqual({kind: "number", value: 2});
  expect(runtime.snapshot()).toBe(before);
});
it("retains a manually refreshed Pivot capture after its source cells change", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12, ...options}, () => {});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "10"}]});
  const created = await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "table", tableId: "table-1", refreshPolicy: "manual"}, definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: runtime.snapshot().tables["table-1"].columns[0].id, summarizeBy: "sum"}]}});
  expect(created.status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]});
  const {results, ...authored} = runtime.snapshot().document();
  const prepared = prepareWorkbookImport({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, registry, limits);
  if (prepared.status !== "prepared") throw new Error(prepared.status === "rejected" ? prepared.message : "Unexpected import result");
  expect(prepared.state.calculation.pivots).toEqual(results.pivots);
});
it("rejects invalid owners, missing Pivot captures and accessors", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), {results, ...authored} = runtime.snapshot().document();
  const input = {authored, retainedPivots: {}, evaluation: results.evaluation};
  expect(prepareWorkbookImport({...input, cachedCells: {}}, registry, limits)).toMatchObject({status: "rejected", code: "invalidDocument"});
  expect(prepareWorkbookImport({...input, authored: {...authored, sheetOrder: []}}, registry, limits)).toMatchObject({status: "rejected", code: "invalidDocument"});
  expect(prepareWorkbookImport({...input, retainedPivots: {unknown: {}}}, registry, limits)).toMatchObject({status: "rejected", code: "invalidDocument"});
  const getter = vi.fn(); expect(prepareWorkbookImport({get authored() {return getter();}}, registry, limits)).toMatchObject({status: "rejected", code: "invalidDocument"});
  expect(getter).not.toHaveBeenCalled();
  // Import work is proportional to the file (like a load); only a formula or a Pivot calculation is metered, each alone.
  expect(prepareWorkbookImport(input, registry, resolveCalculationLimits({maxMaterializedCells: 1})).status).toBe("prepared");
});

it("settles imported filters and visibility-dependent formulas before strict verification", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"},
    {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"}, {row: 4, col: 0, input: "=SUBTOTAL(109,A2:A3)"}]});
  await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"},
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {0: {type: "greaterThan", value: 5}}});
  const {results, ...authored} = runtime.snapshot().document();
  const prepared = prepareWorkbookImport({authored, retainedPivots: {}, evaluation: results.evaluation}, registry, limits);
  if (prepared.status !== "prepared") throw new Error(prepared.status === "rejected" ? prepared.message : "Unexpected import result");
  const document = exportWorkbookDocument(ownData(prepared.state), createCalculationBudget(limits));
  expect(readSheetFilteredRows(document, "sheet-1")).toEqual({1: true});
  expect(document.results.cells["sheet-1"].find(cell => cell.row === 4)?.data.value).toEqual({kind: "number", value: 9});
});
