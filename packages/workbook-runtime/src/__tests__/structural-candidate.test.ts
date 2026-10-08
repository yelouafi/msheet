import { ownData } from "../internal/owned-data";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareStructuralCandidate } from "../prepare-structural-candidate";
import { createFormulaEnvironment } from "../formula-environment";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { readStoredCell } from "../internal/cell-store";
import { exportWorkbookDocument } from "../export-workbook-document";
import { loadWorkbookRuntime } from "../index";
const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]);
it("settles moved cross-sheet formulas into reloadable calculated data without publication", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input: "7"}, {row: 7, col: 1, input: "=A6*2"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 2, col: 1, input: "=Sheet1!A6+1"}]});
  const before = runtime.read(); let publications = 0; runtime.subscribe(() => publications++);
  const result = prepareStructuralCandidate(before.state, "sheet-1", "row", "insert", 4, 2, registry, limits, new Date(0), createCalculationBudget(limits));
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  expect(readStoredCell(result.state.calculation.cells["sheet-1"], 9, 1)).toMatchObject({value: {value: {kind: "number", value: 14}}});
  expect(readStoredCell(result.state.calculation.cells["sheet-2"], 2, 1)).toMatchObject({value: {value: {kind: "number", value: 8}}});
  expect(loadWorkbookRuntime(exportWorkbookDocument(result.state, createCalculationBudget(limits)), {}, () => {}).status).toBe("loaded");
  expect(runtime.read()).toBe(before); expect(publications).toBe(0);
});
it("returns resource rejection while retaining the original version", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input: "7"}]});
  const before = runtime.read();
  const small = resolveCalculationLimits({maxMaterializedCells: 1});
  const result = prepareStructuralCandidate(before.state, "sheet-1", "row", "insert", 4, 2, registry, small, new Date(0), createCalculationBudget(small));
  expect(result).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before);
});
it("rejects report row deletion before an adjacent authored cell can move into output", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "P", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const height = runtime.read().state.calculation.pivots["pivot-1"].layout.height;
  expect(height).toBeGreaterThan(1);
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: height, col: 0, input: "Keep me"}]})).status).toBe("committed");
  const before = runtime.read(); let publications = 0; runtime.subscribe(() => publications++);
  const rejected = prepareStructuralCandidate(before.state, "sheet-2", "row", "delete", 1, 1, registry, limits, new Date(0), createCalculationBudget(limits));
  expect(rejected).toMatchObject({status: "rejected", code: "invalidStructuralEdit", message: "Worksheet axis splice cannot edit inside Pivot output."});
  expect(runtime.read()).toBe(before); expect(publications).toBe(0);
  expect(readStoredCell(before.state.document.sheets["sheet-2"].cells, height, 0)).toMatchObject({value: {content: {input: "Keep me"}}});
});
it("projects absolute formula names and preserves their value through structural movement and reload", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: {row: 5, col: 0}, refersTo: "=Sheet1!$A$6*2"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input: "7"}, {row: 0, col: 1, input: "=Rate"}]});
  const before = runtime.read();
  const result = prepareStructuralCandidate(before.state, "sheet-1", "row", "insert", 3, 2, registry, limits, new Date(0), createCalculationBudget(limits));
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  expect(Object.values(result.state.document.namedRanges)[0]).toMatchObject({refersTo: "=Sheet1!$A$8*2", baseCell: {row: 7, col: 0}});
  expect(readStoredCell(result.state.calculation.cells["sheet-1"], 0, 1)).toMatchObject({value: {value: {kind: "number", value: 14}}});
  expect(loadWorkbookRuntime(exportWorkbookDocument(result.state, createCalculationBudget(limits)), {}, () => {}).status).toBe("loaded");
  expect(runtime.read()).toBe(before);
});
it("projects relative names through repeated structural edits and public reload", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "name.setFormula", name: "Relative", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!$B6"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 15, col: 1, input: "8"}, {row: 16, col: 1, input: "99"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 10, col: 0, input: "=Relative"}]});
  const before = runtime.read();
  const first = prepareStructuralCandidate(before.state, "sheet-2", "row", "insert", 5, 1, registry, limits, new Date(0), createCalculationBudget(limits));
  if (first.status !== "prepared") throw Error(JSON.stringify(first));
  expect(readStoredCell(first.state.calculation.cells["sheet-2"], 11, 0)).toMatchObject({value: {value: {kind: "number", value: 8}}});
  const second = prepareStructuralCandidate(ownData(first.state), "sheet-1", "row", "insert", 5, 2, registry, limits, new Date(0), createCalculationBudget(limits));
  if (second.status !== "prepared") throw Error(JSON.stringify(second));
  expect(readStoredCell(second.state.calculation.cells["sheet-2"], 11, 0)).toMatchObject({value: {value: {kind: "number", value: 8}}});
  const name = Object.values(second.state.document.namedRanges)[0];
  expect(name.refersTo).toBe("=Sheet1!$B8");
  expect(name.formulaBindings).toHaveLength(2);
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(second.state, createCalculationBudget(limits)), {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect((await loaded.runtime.execute({kind: "sheet.create", name: "New"})).status).toBe("committed");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-3", writes: [{row: 11, col: 0, input: "=Relative"}]})).status).toBe("committed");
  expect(loaded.runtime.snapshot().cell("sheet-3", {row: 11, col: 0})?.value).toEqual({kind: "number", value: 99});
  expect(runtime.read()).toBe(before);
});
it("invalidates only named callers whose referenced cells were deleted", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "name.setFormula", name: "Relative", sheetId: "sheet-1", scope: {kind: "worksheet", sheetId: "sheet-1"},
    baseCell: {row: 0, col: 0}, refersTo: "=$B6"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 14, col: 1, input: "7"}, {row: 15, col: 1, input: "8"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 9, col: 0, input: "=Sheet1!Relative"}, {row: 10, col: 0, input: "=Sheet1!Relative"},
  ]});
  const before = runtime.read();
  const result = prepareStructuralCandidate(before.state, "sheet-1", "row", "delete", 15, 1, registry, limits, new Date(0), createCalculationBudget(limits));
  if (result.status !== "prepared") throw Error(JSON.stringify(result));
  expect(readStoredCell(result.state.calculation.cells["sheet-2"], 9, 0)).toMatchObject({value: {value: {kind: "number", value: 7}}});
  expect(readStoredCell(result.state.calculation.cells["sheet-2"], 10, 0)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
  expect(loadWorkbookRuntime(exportWorkbookDocument(result.state, createCalculationBudget(limits)), {}, () => {}).status).toBe("loaded");
  expect(runtime.read()).toBe(before);
});
