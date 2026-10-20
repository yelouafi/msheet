import {expect, it, vi} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {planStructuralCandidateWithoutGrowth, prepareStructuralCandidate} from "../prepare-structural-candidate";
import {runPivotCalculationPlan} from "../internal/pivot-calculation-plan";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {exportWorkbookDocument} from "../export-workbook-document";

const id = "sheet-1", limits = resolveCalculationLimits(), registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
const budget = () => createCommandBudget(limits);
const range = {start: {row: 12, col: 12}, end: {row: 14, col: 14}};
async function commit(runtime: Pick<WorkbookRuntime, "execute">, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await commit(runtime, {kind: "workbook.batch", commands: [
    {kind: "sheet.create", name: "Summary"},
    {kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
      {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
      {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"},
      {row: 19, col: 19, input: "footer"},
    ]},
    {kind: "name.setFormula", name: "Rate", sheetId: id, baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!$B$2*2"},
    {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=Sheet1!B2+Rate"}, {row: 1, col: 0, input: "=Sheet1!J12"}]},
    {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range], condition: {type: "formula", formula: "=M13>0"}, format: {bold: true}}},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [range], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "warn"}},
    {kind: "cells.merge", sheetId: id, range, mode: "all", coveredContent: "discard"},
    {kind: "cells.borderPreset", sheetId: id, ranges: [range], preset: "outer", style: {color: "#111111", width: 1, lineStyle: "solid"}},
    {kind: "sheet.setDimensions", sheetId: id, axis: "row", writes: [{index: 19, size: 60}]},
    {kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 19, size: 120}]},
    {kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 19, hidden: true}]},
    {kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 19, hidden: true}]},
    {kind: "outline.create", sheetId: id, axis: "row", start: 17, end: 19, collapsed: false},
    {kind: "outline.create", sheetId: id, axis: "column", start: 17, end: 19, collapsed: false},
    {kind: "filter.set", target: {kind: "range", sheetId: id}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, hasHeaders: true, criteria: {}},
    {kind: "table.create", sheetId: id, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}},
    {kind: "pivot.create", name: "P", sheetId: id, anchor: {row: 10, col: 8},
      source: {kind: "table", tableId: "table-1", refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_2", caption: "Sum", summarizeBy: "sum"}]}},
  ]});
  // Capture historical caller bindings before the insertion under test.
  await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 18, count: 1});
  return runtime;
}

it.each(["row", "col"] as const)("composes private growth then the complete no-growth %s pipeline with all participants", async axis => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(0);
  const random = vi.spyOn(Math, "random").mockReturnValue(0.25);
  const production = await fixture(), oracle = await fixture();
  try {
    const before = production.snapshot().document();
    await commit(oracle, {kind: "sheet.ensureGrid", sheetId: id, rows: axis === "row" ? 23 : 21, cols: axis === "col" ? 22 : 20});
    const planned = runPivotCalculationPlan(planStructuralCandidateWithoutGrowth(oracle.read().state, id, axis, "insert", 1, 2, registry, limits, new Date(0), budget()));
    expect(planned.status).toBe("prepared"); if (planned.status !== "prepared") throw Error(JSON.stringify(planned));
    const inserted = await commit(production, {kind: "sheet.spliceAxis", sheetId: id, axis: axis === "col" ? "column" : "row", operation: "insert", index: 1, count: 2});
    const after = production.snapshot().document();
    expect(after).toEqual(exportWorkbookDocument(planned.state, budget()));
    const sheet = after.sheets[id];
    expect(sheet).toMatchObject({gridRows: axis === "row" ? 23 : 21, gridCols: axis === "col" ? 22 : 20,
      rowHeights: axis === "row" ? {22: 60} : {20: 60}, columnWidths: axis === "col" ? {21: 120} : {19: 120},
      hiddenRows: axis === "row" ? {22: true} : {20: true}, hiddenColumns: axis === "col" ? {21: true} : {19: true}});
    expect(sheet.cells).toHaveLength(axis === "row" ? 7 : 9);
    expect(sheet.rowGroups).toHaveLength(1); expect(sheet.columnGroups).toHaveLength(1);
    expect(sheet.rowGroups![0]).toMatchObject(axis === "row" ? {start: 19, end: 22} : {start: 17, end: 20});
    expect(sheet.columnGroups![0]).toMatchObject(axis === "col" ? {start: 19, end: 21} : {start: 17, end: 19});
    const shiftedRange = axis === "row" ? {start: {row: 14, col: 12}, end: {row: 16, col: 14}} : {start: {row: 12, col: 14}, end: {row: 14, col: 16}};
    expect(Object.values(sheet.merges)).toEqual([shiftedRange]);
    expect(Object.keys(sheet.borderEdges)).toHaveLength(12);
    expect(Object.keys(sheet.borderEdges).sort()).toEqual((axis === "row" ? [
      "h:14:12", "h:14:13", "h:14:14", "h:17:12", "h:17:13", "h:17:14",
      "v:12:14", "v:12:15", "v:12:16", "v:15:14", "v:15:15", "v:15:16",
    ] : [
      "h:12:14", "h:12:15", "h:12:16", "h:15:14", "h:15:15", "h:15:16",
      "v:14:12", "v:14:13", "v:14:14", "v:17:12", "v:17:13", "v:17:14",
    ]).sort());
    const topLeftEdge = sheet.borderEdges[axis === "row" ? "h:14:12" : "h:12:14"];
    expect(topLeftEdge).toEqual(before.sheets[id].borderEdges["h:12:12"]);
    expect(topLeftEdge).toMatchObject({end: {style: {color: "#111111", width: 1, lineStyle: "solid"}}});
    expect(sheet.borderEdges["h:12:12"]).toBeUndefined();
    expect(sheet.conditionalFormats).toHaveLength(1); expect(sheet.conditionalFormats![0].ranges).toEqual([shiftedRange]);
    expect(sheet.dataValidationRules).toHaveLength(1); expect(sheet.dataValidationRules![0].ranges).toEqual([shiftedRange]);
    expect(Object.keys(sheet.filters!)).toHaveLength(1);
    expect(Object.values(sheet.filters!)[0].range).toEqual(axis === "row"
      ? {start: {row: 0, col: 0}, end: {row: 4, col: 1}} : {start: {row: 0, col: 0}, end: {row: 2, col: 3}});
    expect(Object.values(after.namedRanges)).toHaveLength(1);
    expect(Object.values(after.namedRanges)[0].refersTo).toBe(axis === "row" ? "=Sheet1!$B$4*2" : "=Sheet1!$D$2*2");
    expect(production.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
    expect(after.pivotTables["pivot-1"].anchor).toEqual(axis === "row" ? {row: 12, col: 8} : {row: 10, col: 10});
    expect(production.snapshot().cell("sheet-2", {row: 1, col: 0})?.input).toBe(axis === "row" ? "=Sheet1!J14" : "=Sheet1!L12");
    expect(Object.keys(after.tables)).toEqual(["table-1"]);
    expect(after.tables["table-1"].range).toEqual(axis === "row" ? {start: {row: 0, col: 0}, end: {row: 4, col: 1}} : {start: {row: 0, col: 0}, end: {row: 2, col: 3}});
    await production.restore(inserted.commit.history, "undo"); expect(production.snapshot().document()).toEqual(before);
    await production.restore(inserted.commit.history, "redo"); expect(production.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(after, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      // New callers in inserted/newly grown coordinates must use retained history.
      await commit(loaded.runtime, {kind: "cells.write", sheetId: id, writes: [{row: 22, col: 19, input: "=Rate"}].map(write => axis === "row" ? write : {...write, row: 20, col: 21})});
      expect(loaded.runtime.snapshot().cell(id, axis === "row" ? {row: 22, col: 19} : {row: 20, col: 21})?.value).toEqual({kind: "number", value: 6});
    } finally {loaded.runtime.dispose();}
  } finally {production.dispose(); oracle.dispose(); random.mockRestore(); vi.useRealTimers();}
});

it("discards private growth on Pivot intersection and checks original protection first", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 11, count: 1})).toMatchObject({status: "rejected", code: "invalidStructuralEdit", message: "Worksheet axis splice cannot edit inside Pivot output."});
    expect(runtime.snapshot()).toBe(before);
    await commit(runtime, {kind: "sheet.protect", sheetId: id, definition: {permissions}});
    const protectedBefore = runtime.snapshot();
    const tiny = resolveCalculationLimits({maxMaterializedCells: 1});
    expect(prepareStructuralCandidate(runtime.read().state, id, "row", "insert", 1, 1, registry, tiny, new Date(0), createCommandBudget(tiny))).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(protectedBefore);
    await commit(runtime, {kind: "sheet.unprotect", sheetId: id});
    await commit(runtime, {kind: "sheet.protect", sheetId: id, definition: {permissions: {...permissions, insertRows: true}}});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 1, count: 1});
    expect(runtime.snapshot().sheet(id).rows).toBe(22);
  } finally {runtime.dispose();}
});

it("charges growth and structural planning to one cumulative budget and publishes no partial candidate", async () => {
  const runtime = new WorkbookRuntime({rows: 4, cols: 4, calculationLimits: {maxMaterializedCells: 4}}, () => {});
  try {
    const before = runtime.snapshot(), small = resolveCalculationLimits({maxMaterializedCells: 4});
    const spliceAlone = runPivotCalculationPlan(planStructuralCandidateWithoutGrowth(runtime.read().state, id, "row", "insert", 1, 1, registry, small, new Date(0), createCommandBudget(small)));
    expect(spliceAlone.status).toBe("prepared");
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 1, count: 1}))
      .toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
  } finally {runtime.dispose();}
});
