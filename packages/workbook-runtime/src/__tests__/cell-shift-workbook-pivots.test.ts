import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { loadWorkbookRuntime } from "../index";
import { CellShift } from "../internal/cell-shift";
import { ownData } from "../internal/owned-data";
import { prepareCellShiftWorkbookReferences } from "../prepare-cell-shift-workbook-references";
import { prepareCellShiftCandidate } from "../prepare-cell-shift-candidate";
import { exportWorkbookDocument } from "../export-workbook-document";
import { createCandidateFormatReader } from "../create-candidate-format-reader";
import { readPivotFormulaProgram } from "../features/pivot-formula-program";
import { createFormulaEnvironment } from "../formula-environment";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([aggregates]);
const budget = (extra = {}) => createCalculationBudget(resolveCalculationLimits(extra));

async function fixture(refreshPolicy: "manual" | "onSourceChange" = "manual") {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 2, col: 1, input: '="Group"'}, {row: 2, col: 2, input: "Amount"},
    {row: 3, col: 1, input: "East"}, {row: 3, col: 2, input: "3"},
    {row: 4, col: 1, input: "West"}, {row: 4, col: 2, input: "7"},
    {row: 5, col: 1, input: "East"}, {row: 5, col: 2, input: "2"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "P", sheetId: "sheet-2", anchor: {row: 5, col: 1},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 2, col: 1}, end: {row: 5, col: 2}}, fieldIds: ["group", "amount"], refreshPolicy},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Total", summarizeBy: "sum"}]}})).status).toBe("committed");
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-2", definition: {
    ranges: [], scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
    condition: {type: "formula", formula: "=Sheet1!$C$4>0"}, format: {bold: true}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setFormula", name: "Relative", sheetId: "sheet-1",
    scope: {kind: "worksheet", sheetId: "sheet-1"}, baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!C$4"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=Sheet1!Relative"}]})).status).toBe("committed");
  expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId: "sheet-2", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 1, col: 1}, offsetX: 3, offsetY: 7, width: 200, height: 100}, chart: {type: "column",
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 2, col: 1}, end: {row: 5, col: 2}}, orientation: "columns"}}}})).status).toBe("committed");
  return runtime;
}

function prepare(runtime: WorkbookRuntime, sheetId: string, shift: CellShift) {
  const before = runtime.read().state;
  const settled = prepareCellShiftCandidate(before, sheetId, shift.axis, shift.kind, shift.index, shift.count,
    shift.orthogonalStart, shift.orthogonalEnd, registry, limits, new Date(0), budget());
  if (settled.status !== "prepared") throw new Error(JSON.stringify(settled));
  const state = ownData(settled.state), loaded = loadWorkbookRuntime(exportWorkbookDocument(state, budget()), {formulaFunctionPacks: [aggregates]}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  return {state, runtime: loaded.runtime};
}

it("captures calculated header names before deletion and refreshes the surviving records after reload", async () => {
  for (const policy of ["manual", "onSourceChange"] as const) {
    const runtime = await fixture(policy), before = runtime.read();
    const result = prepare(runtime, "sheet-1", new CellShift("delete", "row", 30, 2, 1, 1, 2));
    const source = Object.values(result.state.document.pivotSources)[0];
    expect(source).toMatchObject({kind: "region", headerRow: null,
      fields: [{id: "group", name: "Group", sourceColumn: 1}, {id: "amount", name: "Amount", sourceColumn: 2}],
      dataRange: {start: {row: 2, col: 1}, end: {row: 4, col: 2}}, refreshPolicy: policy});
    expect(result.runtime.snapshot().cell("sheet-1", {row: 2, col: 1})?.value).toBe("East");
    expect((await result.runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
    expect(runtime.read()).toBe(before);
  }
});

it("adds source fields with fresh identities while existing report fields retain their ownership", async () => {
  const runtime = await fixture(), before = runtime.read();
  const result = prepare(runtime, "sheet-1", new CellShift("insert", "col", 10, 2, 1, 2, 5));
  const source = Object.values(result.state.document.pivotSources)[0];
  expect(source).toMatchObject({kind: "range", fieldIds: ["group", `pivot-field-${before.state.identities.nextPivotField}`, "amount"],
    range: {start: {row: 2, col: 1}, end: {row: 5, col: 3}}});
  expect(result.state.document.pivotTables["pivot-1"].definition).toEqual(before.state.document.pivotTables["pivot-1"].definition);
  expect(result.state.identities.nextPivotField).toBe(before.state.identities.nextPivotField + 1);
  const refresh = await result.runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  expect(refresh).toMatchObject({status: "rejected"});
  expect(JSON.stringify(refresh)).toContain("empty header");
  expect((await result.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 2, input: "Notes"}]})).status).toBe("committed");
  expect((await result.runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
  const layout = before.state.calculation.pivots["pivot-1"].layout;
  for (let row = 0; row < layout.height; row++) for (let col = 0; col < layout.width; col++) {
    const coordinate = {row: 5 + row, col: 1 + col};
    expect(result.runtime.snapshot().cell("sheet-2", coordinate)?.value).toEqual(runtime.snapshot().cell("sheet-2", coordinate)?.value);
  }
  expect(runtime.read()).toBe(before);
});

it("moves complete manual report output without altering its retained data and rejects edits inside it", async () => {
  const runtime = await fixture(), before = runtime.read(), width = before.state.calculation.pivots["pivot-1"].layout.width;
  const shift = new CellShift("insert", "row", 30, 0, 2, 1, width);
  const result = prepare(runtime, "sheet-2", shift);
  expect(result.state.document.pivotTables["pivot-1"].anchor).toEqual({row: 7, col: 1});
  expect(result.state.calculation.pivots["pivot-1"].sourceSnapshot).toEqual(before.state.calculation.pivots["pivot-1"].sourceSnapshot);
  expect(result.runtime.snapshot().cell("sheet-2", {row: 7, col: 1})?.value).toEqual(runtime.snapshot().cell("sheet-2", {row: 5, col: 1})?.value);
  expect(() => prepareCellShiftWorkbookReferences(before.state, "sheet-2", new CellShift("delete", "row", 30, 6, 1, 1, width),
    before.state.identities.nextTableColumn, before.state.identities.nextPivotField, budget())).toThrow("inside Pivot");
  expect(() => prepareCellShiftWorkbookReferences(before.state, "sheet-2", shift,
    before.state.identities.nextTableColumn, before.state.identities.nextPivotField, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(runtime.read()).toBe(before);
});

it("composes scoped rules with source and report movement through reload and refresh", async () => {
  const runtime = await fixture(), before = runtime.read();
  const shifted = prepare(runtime, "sheet-1", new CellShift("insert", "col", 10, 2, 1, 2, 5));
  expect(shifted.runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  expect((await shifted.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 3, input: "9"}]})).status).toBe("committed");
  expect(shifted.runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
  expect(shifted.runtime.snapshot().document().sheetObjects["object-1"].chart?.source).toMatchObject({range: {start: {row: 2, col: 1}, end: {row: 5, col: 3}}});
  const rules = shifted.state.document.sheets["sheet-2"].conditionalFormats!;
  expect(rules).toHaveLength(1);
  expect(readPivotFormulaProgram(rules[0].pivotFormulas!.slots[0].program, {row: 1, col: 1}, budget()).formula).toBe("=Sheet1!$D$4>0");
  expect(createCandidateFormatReader(shifted.state, registry, new Date(0), budget()).read("sheet-2", {row: 6, col: 2}).format).toMatchObject({bold: true});
  const moved = prepare(runtime, "sheet-2", new CellShift("insert", "row", 30, 0, 2, 1, 2));
  expect(moved.runtime.snapshot().document().sheetObjects["object-1"].anchor).toMatchObject({cell: {row: 3, col: 1}, offsetX: 3, offsetY: 7});
  const movedRule = moved.state.document.sheets["sheet-2"].conditionalFormats![0];
  expect(readPivotFormulaProgram(movedRule.pivotFormulas!.slots[0].program, {row: 1, col: 1}, budget())).toEqual({cell: {row: 8, col: 2}, formula: "=Sheet1!$C$4>0"});
  expect(createCandidateFormatReader(moved.state, registry, new Date(0), budget()).read("sheet-2", {row: 8, col: 2}).format).toMatchObject({bold: true});
  expect((await moved.runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
  expect((await moved.runtime.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "Renamed"})).status).toBe("committed");
  expect(runtime.read()).toBe(before);
});

it("publishes the composed name, chart and Pivot edit through the public command with exact restoration", async () => {
  const runtime = await fixture(), before = runtime.snapshot().document();
  let publications = 0; runtime.subscribe(() => publications++);
  const outcome = await runtime.execute({kind: "range.shiftCells", sheetId: "sheet-1", axis: "column", operation: "insert",
    range: {start: {row: 2, col: 2}, end: {row: 5, col: 2}}});
  expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") throw new Error(JSON.stringify(outcome));
  const after = runtime.snapshot().document();
  expect(publications).toBe(1);
  expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  expect(after.sheetObjects["object-1"].chart?.source).toMatchObject({range: {end: {col: 3}}});
  expect(loadWorkbookRuntime(after, {formulaFunctionPacks: [aggregates]}, () => {}).status).toBe("loaded");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});
