import {logicalStorageData} from "./helpers/logical-storage-data";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { loadWorkbookRuntime } from "../index";
import { prepareStructuralCandidate } from "../prepare-structural-candidate";
import { createFormulaEnvironment } from "../formula-environment";
import { exportWorkbookDocument } from "../export-workbook-document";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { ownData } from "../internal/owned-data";
import { preparePivotFormatScopes } from "../prepare-pivot-format-scopes";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";

async function fixture(refreshPolicy: "manual" | "onSourceChange", rows?: number) {
  const runtime = new WorkbookRuntime(rows === undefined ? {} : {rows}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-2", definition: {
    ranges: [], scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
    condition: {type: "formula", formula: "=1=1"}, format: {bgColor: "#0000ff"},
  }})).status).toBe("committed");
  return runtime;
}

it.each([
  {name: "report origin", explicit: undefined, formula: "=D5>2", projectedFormula: "=D7>2", before: {row: 4, col: 3}, after: {row: 6, col: 3}},
  {name: "explicit anchor", explicit: {row: 0, col: 0}, formula: "=A1>2", projectedFormula: "=A3>2", before: {row: 0, col: 0}, after: {row: 2, col: 0}},
])("anchors initially empty scoped formulas using $name before structural edits and first population", async basis => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  const source = {kind: "region" as const, sheetId: "sheet-1", headerRow: null, dataRange: null,
    fields: [{id: "group", name: "Group", sourceColumn: 0}, {id: "amount", name: "Amount", sourceColumn: 1}], refreshPolicy: "onSourceChange" as const};
  expect((await runtime.execute({kind: "pivot.create", name: "Empty", sheetId: "sheet-2", anchor: {row: 4, col: 3}, source,
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], grandTotalMode: "off", measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-2", definition: {ranges: [],
    scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
    ...(basis.explicit ? {formulaAnchor: basis.explicit} : {}), condition: {type: "formula", formula: basis.formula}, format: {bold: true}}})).status).toBe("committed");
  const original = runtime.read().state, rule = original.document.sheets["sheet-2"].conditionalFormats![0];
  expect(rule.ranges).toEqual([]);
  expect(rule.formulaAnchor).toEqual(basis.before);
  expect(rule.pivotFormulas?.slots).toHaveLength(1);
  const limits = resolveCalculationLimits(), budget = () => createCommandBudget(limits);
  const prepared = prepareStructuralCandidate(original, "sheet-2", "row", "insert", 0, 2, createFormulaEnvironment([]), limits, new Date(0), budget());
  if (prepared.status !== "prepared") throw Error(JSON.stringify(prepared));
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(prepared.state, budget()), {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const next = loaded.runtime;
  expect(next.snapshot().sheet("sheet-2").conditionalFormats?.[0].condition).toEqual({type: "formula", formula: basis.projectedFormula});
  expect((await next.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "East"}, {row: 0, col: 1, input: "3"}]})).status).toBe("committed");
  expect((await next.execute({kind: "pivot.setSources", updates: [{sourceId: "pivot-source-1", source: {...source,
    dataRange: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}}}]})).status).toBe("committed");
  const populated = next.snapshot().document().sheets["sheet-2"].conditionalFormats![0];
  expect(populated.formulaAnchor).toEqual(basis.after);
  expect(populated.condition).toEqual({type: "formula", formula: basis.projectedFormula});
  expect(populated.ranges[0].start).toEqual({row: 7, col: 4});
  expect(next.snapshot().format("sheet-2", {row: 7, col: 4})).toMatchObject({format: {bold: true}});
  expect(loadWorkbookRuntime(next.snapshot().document(), {}, () => {}).status).toBe("loaded");
  expect(runtime.read().state).toBe(original);
});

it("retains generated references and scoped formulas through whole-report movement and replay", async () => {
  const runtime = await fixture("manual"), rule = runtime.read().state.document.sheets["sheet-2"].conditionalFormats![0];
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-2", ruleId: rule.id,
    definition: {ranges: [], scope: rule.scope, condition: {type: "formula", formula: "=B2>2"}, format: {bold: true}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "=Report!B2"}]})).status).toBe("committed");
  const original = runtime.read().state, limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]);
  const budget = () => createCommandBudget(limits);
  let state = original;
  for (const [kind, count] of [["insert", 2], ["delete", 1]] as const) {
    const result = prepareStructuralCandidate(state, "sheet-2", "row", kind, 0, count, registry, limits, new Date(0), budget());
    if (result.status !== "prepared") throw Error(JSON.stringify(result));
    state = result.state;
    const saved = exportWorkbookDocument(state, budget()), loaded = loadWorkbookRuntime(saved, {}, () => {});
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 10, col: 0})?.value).toEqual({kind: "number", value: 3});
    expect(loaded.runtime.snapshot().format("sheet-2", {row: state.document.pivotTables["pivot-1"].anchor.row + 1, col: 1})).toMatchObject({format: {bold: true}});
    expect(saved.sheets["sheet-2"].conditionalFormats![0].pivotFormulas?.slots[0].program.transforms.at(-1))
      .toMatchObject({kind: "structural", generatedRegions: [{id: "pivot-1"}]});
  }
  expect(runtime.read().state).toBe(original);
});

it("moves a structurally displaced Pivot and its formula history without adding a copy transform", async () => {
  const runtime = await fixture("manual"), original = runtime.read().state;
  const limits = resolveCalculationLimits(), budget = () => createCommandBudget(limits);
  const result = prepareStructuralCandidate(original, "sheet-2", "row", "insert", 0, 2, createFormulaEnvironment([]), limits, new Date(0), budget());
  if (result.status !== "prepared") throw Error(JSON.stringify(result));
  const saved = exportWorkbookDocument(result.state, budget());
  const rule = saved.sheets["sheet-2"].conditionalFormats![0];
  expect(rule.formulaAnchor).toEqual({row: 3, col: 1});
  expect(rule.pivotFormulas?.slots[0].program.transforms.map(step => step.kind)).toEqual(["structural"]);
  expect(saved.pivotTables["pivot-1"].anchor).toEqual({row: 2, col: 0});
  expect(loadWorkbookRuntime(saved, {}, () => {}).status).toBe("loaded");
  expect(runtime.read().state).toBe(original);
});

it("preserves generated references in ordinary formatting, validation, and relative names", async () => {
  const runtime = await fixture("manual");
  expect((await runtime.execute({kind: "name.setFormula", name: "ReportValue", sheetId: "sheet-1",
    baseCell: {row: 10, col: 0}, refersTo: "=Report!B2"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "=ReportValue"}]})).status).toBe("committed");
  const ranges = [{start: {row: 10, col: 0}, end: {row: 10, col: 0}}];
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges, condition: {type: "formula", formula: "=Report!B2=3"}, format: {italic: true},
  }})).status).toBe("committed");
  expect((await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges, condition: {kind: "customFormula", formula: "=A11<=Report!B2", formulaAnchor: {row: 10, col: 0}},
    allowBlank: false, invalidBehavior: "reject",
  }})).status).toBe("committed");
  const original = runtime.read().state, limits = resolveCalculationLimits(), budget = () => createCommandBudget(limits);
  const result = prepareStructuralCandidate(original, "sheet-2", "row", "insert", 0, 1, createFormulaEnvironment([]), limits, new Date(0), budget());
  if (result.status !== "prepared") throw Error(JSON.stringify(result));
  const saved = exportWorkbookDocument(result.state, budget()), loaded = loadWorkbookRuntime(saved, {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().cell("sheet-1", {row: 10, col: 0})?.value).toEqual({kind: "number", value: 3});
  expect(loaded.runtime.snapshot().format("sheet-1", {row: 10, col: 0})).toMatchObject({format: {italic: true}});
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "4"}]})).status).toBe("rejected");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "2"}]})).status).toBe("committed");
  expect(runtime.read().state).toBe(original);
  const corrupt = JSON.parse(JSON.stringify(saved));
  corrupt.sheets["sheet-1"].conditionalFormats[0].formulaBindings[0].bindings[0].transforms[0].generatedRegions[0].destination.row++;
  expect(loadWorkbookRuntime(corrupt, {}, () => {}).status).toBe("rejected");
});

it("retains table templates for future rows and totals after structural Pivot edits", async () => {
  const runtime = await fixture("manual");
  expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 10, col: 3}, end: {row: 12, col: 3}, hasHeaders: true})).status).toBe("committed");
  const columnId = runtime.read().state.document.tables["table-1"].columns[0].id;
  expect((await runtime.execute({kind: "table.setColumnFormula", tableId: "table-1", columnId,
    formula: "=Report!$B$2", overridePolicy: "replace"})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId,
    total: {kind: "formula", formula: "=Report!$B$2"}})).status).toBe("committed");
  const original = runtime.read().state, limits = resolveCalculationLimits(), budget = () => createCommandBudget(limits);
  const result = prepareStructuralCandidate(original, "sheet-2", "row", "insert", 0, 1, createFormulaEnvironment([]), limits, new Date(0), budget());
  if (result.status !== "prepared") throw Error(JSON.stringify(result));
  const saved = exportWorkbookDocument(result.state, budget()), loaded = loadWorkbookRuntime(saved, {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(saved.tables["table-1"].columns[0]).toMatchObject({calculatedFormula: "=Report!$B$3", total: {customFormula: "=Report!$B$3"}});
  expect((await loaded.runtime.execute({kind: "table.resizeRows", tableId: "table-1", bodyRows: 3,
    newRowsPolicy: "replace", totalsContentPolicy: "replace"})).status).toBe("committed");
  for (const row of [11, 12, 13, 14]) expect(loaded.runtime.snapshot().cell("sheet-1", {row, col: 3})?.value).toEqual({kind: "number", value: 3});
  expect(loadWorkbookRuntime(loaded.runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
  expect(runtime.read().state).toBe(original);
});

it("persists scoped formula history through rename, movement, editing, loading and exact undo", async () => {
  const runtime = await fixture("manual");
  const rule = runtime.read().state.document.sheets["sheet-2"].conditionalFormats![0];
  expect(rule.pivotFormulas?.slots).toHaveLength(1);
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-2", ruleId: rule.id, definition: {
    ranges: [], scope: rule.scope, condition: {type: "formula", formula: "=B2>2"}, format: {bold: true},
  }})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "Renamed"})).status).toBe("committed");
  const moved = await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 5, col: 3}}]});
  if (moved.status !== "committed") throw Error(JSON.stringify(moved));
  const saved = runtime.snapshot().document(), stored = saved.sheets["sheet-2"].conditionalFormats![0];
  expect(stored.pivotFormulas?.slots[0].program.transforms.map(step => step.kind)).toEqual(["renameSheet", "moveReport"]);
  const loaded = loadWorkbookRuntime(saved, {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().format("sheet-2", {row: 6, col: 4})).toMatchObject({format: {bold: true}});
  const edited = await loaded.runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-2", ruleId: rule.id,
    definition: {ranges: [], scope: rule.scope, condition: stored.condition, format: {italic: true}}});
  if (edited.status !== "committed") throw Error(JSON.stringify(edited));
  expect(loaded.runtime.snapshot().document().sheets["sheet-2"].conditionalFormats![0].pivotFormulas).toEqual(stored.pivotFormulas);
  expect(loaded.runtime.snapshot().format("sheet-2", {row: 6, col: 4})).toMatchObject({format: {italic: true}});
  await loaded.runtime.restore(edited.commit.history, "undo");
  expect(loaded.runtime.snapshot().document()).toEqual(saved);
});

it("rejects malformed saved Pivot programs before constructing a runtime", async () => {
  const runtime = await fixture("manual"), saved = runtime.snapshot().document();
  for (const corrupt of [
    (rule: any) => {rule.pivotFormulas.slots = [];},
    (rule: any) => {rule.pivotFormulas.scope.measureId = "wrong";},
    (rule: any) => {rule.pivotFormulas.slots[0].program.basis.reportAnchor.row++;},
    (rule: any) => {delete rule.formulaAnchor;},
    (rule: any) => {rule.formulaAnchor.row++;},
  ]) {
    const input = JSON.parse(JSON.stringify(saved)); corrupt(input.sheets["sheet-2"].conditionalFormats[0]);
    expect(loadWorkbookRuntime(input, {}, () => {}).status).toBe("rejected");
  }
  expect(runtime.snapshot().document()).toEqual(saved);
});

it.each(["manual", "onSourceChange"] as const)("derives coverage from the %s Pivot result", async policy => {
  const coordinator = await fixture(policy), before = coordinator.read().state;
  const original = before.document.sheets["sheet-2"].conditionalFormats![0].ranges;
  expect(original.length).toBeGreaterThan(0);
  expect((await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "East"}]})).status).toBe("committed");
  const after = coordinator.read().state;
  if (policy === "manual") {
    expect(after.document.sheets["sheet-2"].conditionalFormats![0].ranges).toBe(original);
    expect((await coordinator.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
  }
  expect(coordinator.read().state.document.sheets["sheet-2"].conditionalFormats![0].ranges).not.toEqual(original);
  expect(before.document.sheets["sheet-2"].conditionalFormats![0].ranges).toBe(original);
});

it("moves scope ownership and deletes it atomically with exact history", async () => {
  const coordinator = await fixture("manual"), before = coordinator.read().state;
  let publications = 0; coordinator.subscribe(() => publications++);
  const moved = await coordinator.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-1", anchor: {row: 5, col: 4}}]});
  expect(moved.status).toBe("committed");
  if (moved.status !== "committed") throw new Error("Expected move");
  const state = coordinator.read().state;
  expect(state.document.sheets["sheet-2"].conditionalFormats).toEqual([]);
  expect(state.document.sheets["sheet-1"].conditionalFormats![0].ranges).toHaveLength(1);
  expect(state.document.sheets["sheet-1"].conditionalFormats![0].ranges.every(range => range.start.row >= 5 && range.start.col >= 4)).toBe(true);
  expect(publications).toBe(1);
  await coordinator.restore(moved.commit.history, "undo"); expect(coordinator.read().state).toBe(before);
  await coordinator.restore(moved.commit.history, "redo"); expect(coordinator.read().state).toBe(state);
  const removed = await coordinator.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]});
  expect(removed.status).toBe("committed");
  if (removed.status !== "committed") throw new Error("Expected removal");
  expect(coordinator.read().state.document.sheets["sheet-1"].conditionalFormats).toEqual([]);
  await coordinator.restore(removed.commit.history, "undo"); expect(coordinator.read().state).toBe(state);
});

it("retains an empty semantic scope while its measure is absent", async () => {
  const coordinator = await fixture("manual"), before = coordinator.read().state;
  const definition = before.document.pivotTables["pivot-1"].definition;
  expect((await coordinator.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1",
    definition: {...definition, measures: definition.measures.map(measure => ({...measure, id: "other"}))},
  }]})).status).toBe("committed");
  const rule = coordinator.read().state.document.sheets["sheet-2"].conditionalFormats![0];
  expect(rule.scope?.measureId).toBe("sum");
  expect(rule.ranges).toEqual([]);
  expect((await coordinator.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition}]})).status).toBe("committed");
  expect(coordinator.read().state.document.sheets["sheet-2"].conditionalFormats![0].ranges)
    .toEqual(before.document.sheets["sheet-2"].conditionalFormats![0].ranges);
});

it("validates scoped authoring owners and updates without replacing derived coverage", async () => {
  const runtime = await fixture("manual"), before = runtime.read().state;
  const definition = {ranges: [], scope: {kind: "pivotTableValues" as const, pivotTableId: "pivot-1", measureId: "sum"},
    condition: {type: "formula" as const, formula: "=1>0"}, format: {bgColor: "#00ff00"}};
  for (const command of [
    {kind: "conditionalFormat.create" as const, sheetId: "sheet-1", definition},
    {kind: "conditionalFormat.create" as const, sheetId: "sheet-2", definition: {...definition, scope: {...definition.scope, measureId: "missing"}}},
    {kind: "conditionalFormat.create" as const, sheetId: "sheet-2", definition: {...definition, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]}},
  ]) expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "invalidConditionalFormat"});
  expect(runtime.read().state).toBe(before);
  const update = {kind: "conditionalFormat.update" as const, sheetId: "sheet-2", ruleId: "rule-1", definition};
  expect((await runtime.execute(update)).status).toBe("committed");
  expect(runtime.read().state.document.sheets["sheet-2"].conditionalFormats![0].ranges)
    .toEqual(before.document.sheets["sheet-2"].conditionalFormats![0].ranges);
  expect((await runtime.execute(update)).status).toBe("unchanged");
  expect(runtime.read().state.identities.nextRule).toBe(before.identities.nextRule);
});

it("clears scopes created earlier in the same unpublished batch", async () => {
  const runtime = await fixture("manual"), before = runtime.read().state;
  const rule = before.document.sheets["sheet-2"].conditionalFormats![0];
  let publications = 0; runtime.subscribe(() => publications++);
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "conditionalFormat.create", sheetId: "sheet-2", definition: {ranges: [], scope: rule.scope!, condition: {type: "formula", formula: "=1=1"}, format: {bold: true}}},
    {kind: "conditionalFormat.clearRanges", sheetId: "sheet-2", ranges: [{start: rule.ranges[0].start, end: rule.ranges[0].start}]},
  ]})).status).toBe("committed");
  expect(runtime.read().state.document.sheets["sheet-2"].conditionalFormats).toEqual([]);
  expect(publications).toBe(1);
});

it("retains moved semantic rules when the old worksheet is deleted later in the batch", async () => {
  const runtime = await fixture("manual"), before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-1", anchor: {row: 5, col: 4}}]},
    {kind: "sheet.delete", sheetId: "sheet-2"},
  ]});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected batch");
  const after = runtime.read().state;
  expect(after.document.sheets["sheet-1"].conditionalFormats).toHaveLength(1);
  expect(after.document.sheets["sheet-1"].conditionalFormats![0].scope?.pivotTableId).toBe("pivot-1");
  expect(after.document.sheets["sheet-2"]).toBeUndefined();
  expect(publications).toBe(1);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("preserves source priority when transferred rule storage order differs from precedence", async () => {
  const runtime = await fixture("manual"), source = runtime.read().state;
  const blue = {...source.document.sheets["sheet-2"].conditionalFormats![0], priority: 0, stopIfTrue: true};
  const red = {...blue, id: "second", priority: 1, format: {bgColor: "#ff0000"}};
  // Imported/retained documents need not store their arrays in priority order.
  const candidate = ownData({...source, document: {...source.document,
    sheets: {...source.document.sheets, "sheet-2": {...source.document.sheets["sheet-2"], conditionalFormats: [red, blue]}},
    pivotTables: {...source.document.pivotTables, "pivot-1": {...source.document.pivotTables["pivot-1"], sheetId: "sheet-1", anchor: {row: 5, col: 4}}},
  }});
  const result = preparePivotFormatScopes(candidate, createCommandBudget(resolveCalculationLimits()));
  expect(result.document.sheets["sheet-1"].conditionalFormats!.map(rule => [rule.id, rule.priority])).toEqual([["rule-1", 0], ["second", 1]]);
  expect(candidate.document.sheets["sheet-2"].conditionalFormats![0].id).toBe("second");
});
it("rebuilds non-formula scope coverage from a structurally moved report", async () => {
  const {prepareStructuralWorkbookTables} = await import("../prepare-structural-workbook-tables");
  const coordinator = await fixture("manual"), before = coordinator.read().state;
  const original = before.document.sheets["sheet-2"].conditionalFormats![0];
  expect((await coordinator.execute({kind: "conditionalFormat.update", sheetId: "sheet-2", ruleId: original.id,
    definition: {ranges: [], scope: original.scope, formulaAnchor: {row: 0, col: 0}, condition: {type: "cellValue", operator: "greaterThan", value: 0},
      format: original.format}})).status).toBe("committed");
  const state = coordinator.read().state, rule = state.document.sheets["sheet-2"].conditionalFormats![0];
  const budget = () => createCommandBudget(resolveCalculationLimits());
  const moved = prepareStructuralWorkbookTables(state.document, "sheet-2", "row", "insert", 0, 3, state.identities.nextTableColumn, budget());
  expect(moved.document.sheets["sheet-2"].conditionalFormats![0]).toMatchObject({id: rule.id, ranges: [], scope: rule.scope, formulaAnchor: {row: 3, col: 0}});
  const settled = preparePivotFormatScopes(ownData({...state, document: moved.document}), budget());
  expect(settled.document.sheets["sheet-2"].conditionalFormats![0].ranges).toEqual(rule.ranges.map(range => ({
    ...range, start: {...range.start, row: range.start.row + 3}, end: {...range.end, row: range.end.row + 3}})));
  const {prepareStructuralCandidate} = await import("../prepare-structural-candidate");
  const {createFormulaEnvironment} = await import("../formula-environment");
  const {exportWorkbookDocument} = await import("../export-workbook-document");
  const {loadWorkbookRuntime} = await import("../index");
  const candidate = prepareStructuralCandidate(state, "sheet-2", "row", "insert", 0, 3,
    createFormulaEnvironment([]), resolveCalculationLimits(), new Date(0), budget());
  expect(candidate.status).toBe("prepared");
  if (candidate.status !== "prepared") throw new Error(JSON.stringify(candidate));
  expect(candidate.state.document.sheets["sheet-2"].conditionalFormats![0].ranges).toEqual(settled.document.sheets["sheet-2"].conditionalFormats![0].ranges);
  expect(logicalStorageData(candidate.state.calculation.generated["sheet-2"])).not.toEqual(logicalStorageData(state.calculation.generated["sheet-2"]));
  expect(loadWorkbookRuntime(exportWorkbookDocument(candidate.state, budget()), {}, () => {}).status).toBe("loaded");
  expect(coordinator.read().state).toBe(state);
});
it("moves a legacy source range and advances its revision while preserving a manual capture", async () => {
  const runtime = await fixture("manual"), before = runtime.read();
  // The report has formula-scoped formatting; replace it with an ordinary
  // numeric predicate while formula scope structural semantics are pending.
  const rule = before.state.document.sheets["sheet-2"].conditionalFormats![0];
  await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-2", ruleId: rule.id,
    definition: {ranges: [], scope: rule.scope, condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: rule.format}});
  const state = runtime.read().state;
  const {prepareStructuralCandidate} = await import("../prepare-structural-candidate");
  const {createFormulaEnvironment} = await import("../formula-environment");
  const limits = resolveCalculationLimits();
  const result = prepareStructuralCandidate(state, "sheet-1", "row", "insert", 0, 2,
    createFormulaEnvironment([]), limits, new Date(0), createCommandBudget(limits));
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  const id = state.document.pivotTables["pivot-1"].sourceId;
  expect(result.state.document.pivotSources[id]).toMatchObject({range: {start: {row: 2, col: 0}, end: {row: 4, col: 1}},
    fieldIds: ["group", "amount"], revision: state.document.pivotSources[id].revision + 1});
  expect(result.state.calculation.pivots["pivot-1"]).toBe(state.calculation.pivots["pivot-1"]);
  expect(runtime.read().state).toBe(state);
});
it.each(["manual", "onSourceChange"] as const)("converts a deleted header to an explicit schema for a %s source", async policy => {
  const runtime = await fixture(policy), original = runtime.read().state;
  const rule = original.document.sheets["sheet-2"].conditionalFormats![0];
  await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-2", ruleId: rule.id,
    definition: {ranges: [], scope: rule.scope, condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: rule.format}});
  const state = runtime.read().state;
  const {prepareStructuralCandidate} = await import("../prepare-structural-candidate");
  const {createFormulaEnvironment} = await import("../formula-environment");
  const {exportWorkbookDocument} = await import("../export-workbook-document");
  const {loadWorkbookRuntime} = await import("../index");
  const limits = resolveCalculationLimits(), budget = () => createCommandBudget(limits);
  const result = prepareStructuralCandidate(state, "sheet-1", "row", "delete", 0, 1, createFormulaEnvironment([]), limits, new Date(0), budget());
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  const id = state.document.pivotTables["pivot-1"].sourceId;
  expect(result.state.document.pivotSources[id]).toMatchObject({kind: "region", headerRow: null,
    fields: [{id: "group", name: "Group", sourceColumn: 0}, {id: "amount", name: "Amount", sourceColumn: 1}],
    dataRange: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}});
  expect(result.state.calculation.pivots["pivot-1"].layout).toEqual(state.calculation.pivots["pivot-1"].layout);
  expect(loadWorkbookRuntime(exportWorkbookDocument(result.state, budget()), {}, () => {}).status).toBe("loaded");
  expect(runtime.read().state).toBe(state);
});

it("captures a Pivot formula anchor once and retains it across empty scope coverage", async () => {
  const runtime = await fixture("manual");
  const initial = runtime.read().state, rule = initial.document.sheets["sheet-2"].conditionalFormats![0];
  expect(rule.formulaAnchor).toEqual(rule.ranges[0].start);
  const pivot = initial.document.pivotTables["pivot-1"];
  expect((await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: pivot.id,
    definition: {...pivot.definition, measures: pivot.definition.measures.map(measure => ({...measure, id: "other"}))},
  }]})).status).toBe("committed");
  const absent = runtime.read().state.document.sheets["sheet-2"].conditionalFormats![0];
  expect(absent.ranges).toEqual([]);
  expect(absent.formulaAnchor).toEqual(rule.formulaAnchor);
  expect((await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: pivot.id, definition: pivot.definition}]})).status).toBe("committed");
  const restored = runtime.read().state.document.sheets["sheet-2"].conditionalFormats![0];
  expect(restored.ranges.length).toBeGreaterThan(0);
  expect(restored.formulaAnchor).toEqual(rule.formulaAnchor);
});
it("keeps a relative Pivot rule reading its measure when another measure is inserted before it", async () => {
  const runtime = await fixture("manual");
  const before = runtime.read().state, rule = before.document.sheets["sheet-2"].conditionalFormats![0];
  expect(rule.formulaAnchor).toEqual({row: 1, col: 1});
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-2", ruleId: rule.id, definition: {
    ranges: [], scope: rule.scope, condition: {type: "formula", formula: "=B2>2"}, format: {bold: true},
  }})).status).toBe("committed");
  const pivot = before.document.pivotTables["pivot-1"];
  expect((await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: pivot.id, definition: {...pivot.definition,
    measures: [{id: "count", sourceFieldId: "amount", caption: "Count", summarizeBy: "count"}, ...pivot.definition.measures],
  }}]})).status).toBe("committed");
  const after = runtime.read().state.document.sheets["sheet-2"].conditionalFormats![0];
  expect(after.ranges[0].start).toEqual({row: 1, col: 2});
  expect(after.formulaAnchor).toEqual({row: 1, col: 1});
  expect(runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 1});
  expect(runtime.snapshot().cell("sheet-2", {row: 1, col: 2})?.value).toEqual({kind: "number", value: 3});
  expect(runtime.snapshot().format("sheet-2", {row: 1, col: 2})).toMatchObject({format: {bold: true}});
});

it("reloads and edits historical Pivot anchors after moving to a smaller sheet", async () => {
  const runtime = await fixture("manual", 10);
  expect((await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 9, col: 0}}]})).status).toBe("committed");
  const rule = runtime.read().state.document.sheets["sheet-2"].conditionalFormats![0];
  const definition = {ranges: [], scope: rule.scope, formulaAnchor: {row: 10, col: 1},
    condition: {type: "formula" as const, formula: "=B11>2"}, format: {bold: true}};
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-2", ruleId: rule.id, definition})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.create", name: "Small"})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-3", anchor: {row: 0, col: 0}}]})).status).toBe("committed");
  const saved = runtime.snapshot().document();
  expect(saved.sheets["sheet-3"].gridRows).toBe(10);
  expect(saved.sheets["sheet-3"].conditionalFormats![0].formulaAnchor).toEqual({row: 10, col: 1});
  const loaded = loadWorkbookRuntime(saved, {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().format("sheet-3", {row: 1, col: 1})).toMatchObject({format: {bold: true}});
  const changed = await loaded.runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-3", ruleId: rule.id,
    definition: {...definition, format: {italic: true}}});
  if (changed.status !== "committed") throw Error(JSON.stringify(changed));
  expect(loaded.runtime.snapshot().format("sheet-3", {row: 1, col: 1})).toMatchObject({format: {italic: true}});
  expect(loadWorkbookRuntime(loaded.runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
  expect((await loaded.runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-3", ruleId: rule.id,
    definition: {...definition, formulaAnchor: {row: 11, col: 1}}})).status).toBe("rejected");
  expect((await loaded.runtime.restore(changed.commit.history, "undo")).status).toBe("committed");
  expect(loaded.runtime.snapshot().document()).toEqual(saved);
});

it("preserves chart text sources into retained Pivot cells through public splices and reload", async () => {
  const runtime = await fixture("manual"), source = {sheetId: "sheet-2", cell: {row: 1, col: 1}};
  expect((await runtime.execute({kind: "chart.create", definition: {
    name: "Pivot text", sheetId: "sheet-1", zIndex: 0,
    anchor: {cell: {row: 10, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100},
    chart: {title: "Fallback", titleOptions: {source, position: "above"},
      series: [{name: "Fallback", nameSource: source}],
      axes: {primaryValue: {title: {text: "Fallback", source}}}},
  }})).status).toBe("committed");
  const before = runtime.snapshot();
  const edited = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: 0, count: 2});
  expect(edited.status).toBe("committed");
  const saved = runtime.snapshot().document();
  const chart = Object.values(saved.sheetObjects).find(object => object.kind === "chart");
  const movedSource = {...source, cell: {row: 3, col: 1}};
  expect(chart).toMatchObject({chart: {titleOptions: {source: movedSource}, series: [{nameSource: movedSource}], axes: {primaryValue: {title: {source: movedSource}}}}});
  const loaded = loadWorkbookRuntime(saved, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded" || edited.status !== "committed") throw Error("Expected loaded structural commit");
  expect(loaded.runtime.snapshot().document().sheetObjects).toEqual(saved.sheetObjects);
  await runtime.restore(edited.commit.history, "undo");
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it("persists split chart range membership through public structural edits and reload", async () => {
  const runtime = await fixture("manual");
  const source = {sheetId: "sheet-2", range: {start: {row: 1, col: 1}, end: {row: 6, col: 1}}};
  expect((await runtime.execute({kind: "chart.create", definition: {name: "Split source", sheetId: "sheet-1", zIndex: 0,
    anchor: {cell: {row: 10, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100},
    chart: {source: {...source, kind: "range", orientation: "columns"}, categorySource: source,
      series: [{valuesSource: source, xValuesSource: source, bubbleSizeSource: source}]},
  }})).status).toBe("committed");
  const before = runtime.snapshot(), layout = runtime.read().state.calculation.pivots["pivot-1"].layout;
  const result = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: layout.height, count: 2});
  expect(result.status).toBe("committed");
  const saved = runtime.snapshot().document(), chart = Object.values(saved.sheetObjects).find(object => object.kind === "chart");
  const expected = {sheetId: "sheet-2", areas: [
    {start: {row: 1, col: 1}, end: {row: layout.height - 1, col: 1}},
    {start: {row: layout.height + 2, col: 1}, end: {row: 8, col: 1}},
  ]};
  expect(chart).toMatchObject({chart: {source: {...expected, kind: "range"}, categorySource: expected,
    series: [{valuesSource: expected, xValuesSource: expected, bubbleSizeSource: expected}]}});
  const loaded = loadWorkbookRuntime(saved, {}, () => {});
  if (loaded.status !== "loaded" || result.status !== "committed") throw Error("Expected loaded structural commit");
  expect(loaded.runtime.snapshot().document().sheetObjects).toEqual(saved.sheetObjects);
  expect((await loaded.runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "delete", index: layout.height, count: 2})).status).toBe("committed");
  expect(loaded.runtime.snapshot().document().sheetObjects).toEqual(before.document().sheetObjects);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
});

it("preserves local and cross-sheet split hyperlinks through public splices, reload, and undo", async () => {
  const runtime = await fixture("manual");
  const hyperlink = {kind: "range" as const, sheetId: "sheet-2", range: {start: {row: 1, col: 1}, end: {row: 6, col: 1}}, display: "Go", tooltip: "Tip"};
  for (const sheetId of ["sheet-1", "sheet-2"]) expect((await runtime.execute({kind: "cells.annotate", sheetId,
    writes: [{row: 10, col: 4, hyperlink}]})).status).toBe("committed");
  const before = runtime.snapshot(), height = runtime.read().state.calculation.pivots["pivot-1"].layout.height;
  const edited = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: height, count: 2});
  expect(edited.status).toBe("committed");
  const expected = {kind: "range", sheetId: "sheet-2", areas: [
    {start: {row: 1, col: 1}, end: {row: height - 1, col: 1}},
    {start: {row: height + 2, col: 1}, end: {row: 8, col: 1}},
  ], display: "Go", tooltip: "Tip"};
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (loaded.status !== "loaded" || edited.status !== "committed") throw Error("Expected loaded structural commit");
  for (const [sheetId, row] of [["sheet-1", 10], ["sheet-2", 12]] as const) {
    expect(runtime.snapshot().cell(sheetId, {row, col: 4})?.hyperlink).toEqual(expected);
    expect(loaded.runtime.snapshot().cell(sheetId, {row, col: 4})?.hyperlink).toEqual(expected);
  }
  await runtime.restore(edited.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
});

it("preserves split rectangular names as absolute unions across calculation, validation, charts, and reload", async () => {
  const seeded = await fixture("manual");
  const prepared = WorkbookRuntime.fromDocument(seeded.snapshot().document(), {formulaFunctionPacks: [aggregates]}, () => {});
  if (prepared.status !== "loaded") throw Error(prepared.message);
  const runtime = prepared.runtime;
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 4, col: 1, input: "10"}, {row: 5, col: 1, input: "20"}, {row: 6, col: 1, input: "30"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setRange", name: "SplitValues", sheetId: "sheet-2",
    start: {row: 1, col: 1}, end: {row: 6, col: 1}, comment: "Keep membership"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "=SUM(SplitValues)"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 11, col: 0}, end: {row: 11, col: 0}}], allowBlank: false, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "namedRange", name: "SplitValues"}},
  }})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {name: "Named chart", sheetId: "sheet-1", zIndex: 0,
    anchor: {cell: {row: 10, col: 4}, offsetX: 0, offsetY: 0, width: 100, height: 100},
    chart: {source: {kind: "namedRange", name: "SplitValues", orientation: "columns"}},
  }})).status).toBe("committed");
  const before = runtime.snapshot(), value = before.cell("sheet-1", {row: 10, col: 0})?.value;
  expect(value).toEqual({kind: "number", value: 80});
  const edited = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: runtime.read().state.calculation.pivots["pivot-1"].layout.height, count: 2});
  expect(edited.status).toBe("committed");
  expect(Object.values(runtime.snapshot().namedRanges).find(name => name.name === "SplitValues")).toMatchObject({refersTo: "=(Report!$B$2:$B$4,Report!$B$7:$B$9)", comment: "Keep membership"});
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {formulaFunctionPacks: [aggregates]}, () => {});
  if (loaded.status !== "loaded" || edited.status !== "committed") throw Error("Expected loaded structural commit");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 4, col: 1, input: "1000"}]})).status).toBe("committed");
  expect(loaded.runtime.snapshot().cell("sheet-1", {row: 10, col: 0})?.value).toEqual(value);
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 11, col: 0, input: "30"}]})).status).toBe("committed");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 11, col: 0, input: "1000"}]})).status).toBe("rejected");
  expect(Object.values(loaded.runtime.snapshot().document().sheetObjects)).toContainEqual(expect.objectContaining({chart: {source: {kind: "namedRange", name: "SplitValues", orientation: "columns"}}}));
  await runtime.restore(edited.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
});


it("rejects partial moved references before publishing settled Pivot scope coverage", async () => {
  const {createPivotFormulaProgram, movePivotFormulaReferences} = await import("../features/pivot-formula-program");
  const runtime = await fixture("manual"), state = runtime.read().state;
  const sheet = state.document.sheets["sheet-2"], rule = sheet.conditionalFormats![0];
  const source = state.document.sheets["sheet-1"], formula = `=SUM('${source.name}'!$A$1:$A$2)`;
  const budget = () => createCommandBudget(resolveCalculationLimits());
  const program = movePivotFormulaReferences(createPivotFormulaProgram({formula,
    formulaAnchor: {row: 0, col: 0}, reportAnchor: {row: 0, col: 0}, host: {id: sheet.id, name: sheet.name}}, budget()),
    {kind: "move", relocate: false, sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 5, col: 3},
      nameScope: {sourceSheetId: source.id, sourceSheetName: source.name, targetSheetId: sheet.id, targetSheetName: sheet.name,
        sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null}}, budget());
  const candidate = ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
    [sheet.id]: {...sheet, conditionalFormats: [{...rule, condition: {type: "formula" as const, formula},
      pivotFormulas: {scope: rule.scope!, slots: [{formula, program}]}}]}}}});
  const before = JSON.stringify(candidate);
  expect(() => preparePivotFormatScopes(candidate, budget())).toThrow();
  expect(JSON.stringify(candidate)).toBe(before);
  expect(runtime.read().state).toBe(state);
  const {prepareWorkbookCandidate} = await import("../prepare-workbook-candidate");
  const prepared = prepareWorkbookCandidate(state, candidate, createFormulaEnvironment([]), resolveCalculationLimits(), new Date(0), budget());
  expect(prepared).toMatchObject({status: "rejected", code: "invalidPivotFormula"});
});

it.each(["manual", "onSourceChange"] as const)("rejects %s refresh when new membership exposes an invalid moved reference", async policy => {
  const {createPivotFormulaProgram, movePivotFormulaReferences} = await import("../features/pivot-formula-program");
  const seed = await fixture(policy);
  expect((await seed.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "East"}]})).status).toBe("committed");
  if (policy === "manual") expect((await seed.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
  const state = seed.read().state, sheet = state.document.sheets["sheet-2"], source = state.document.sheets["sheet-1"];
  const rule = sheet.conditionalFormats![0], formula = `=SUM('${source.name}'!$A1:$A2)`;
  const last = Math.max(...state.calculation.pivots["pivot-1"].layout.cells.filter(cell => cell.coordinates?.measureId === "sum").map(cell => cell.offset.row));
  const budget = () => createCommandBudget(resolveCalculationLimits());
  const program = movePivotFormulaReferences(createPivotFormulaProgram({formula, formulaAnchor: {row: 0, col: 0},
    reportAnchor: {row: 0, col: 0}, host: {id: sheet.id, name: sheet.name}}, budget()),
    {kind: "move", relocate: false, sourceRange: {start: {row: last + 2, col: 0}, end: {row: last + 3, col: 0}}, targetStart: {row: 20, col: 3},
      nameScope: {sourceSheetId: source.id, sourceSheetName: source.name, targetSheetId: sheet.id, targetSheetName: sheet.name,
        sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null}}, budget());
  const candidate = ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
    [sheet.id]: {...sheet, conditionalFormats: [{...rule, formulaAnchor: {row: 0, col: 0}, condition: {type: "formula" as const, formula},
      pivotFormulas: {scope: rule.scope!, slots: [{formula, program}]}}]}}}});
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(candidate, budget()), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime;
  const write = {kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "West"}]};
  if (policy === "manual") expect((await runtime.execute(write)).status).toBe("committed");
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  const rejected = await runtime.execute(policy === "manual" ? {kind: "pivot.refresh", pivotIds: ["pivot-1"]} : write);
  expect(rejected).toMatchObject({status: "rejected", code: "invalidPivotFormula"});
  expect(runtime.snapshot().revision).toBe(before.revision);
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect(publications).toBe(0);
});

it.each([false, true])("composes ordinary move splits with retained Pivot owners (empty result: %s)", async empty => {
  const {prepareMoveConditionalFormats} = await import("../prepare-move-conditional-formats");
  const {createMoveFormulaNameScope} = await import("../features/move-formula-name-scope");
  const runtime = await fixture("manual");
  await runtime.execute({kind: "sheet.create", name: "Destination"});
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}], condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-3", definition: {
    ranges: [{start: {row: 19, col: 5}, end: {row: 19, col: 5}}], condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {italic: true}}})).status).toBe("committed");
  const state = runtime.read().state, pivot = state.calculation.pivots["pivot-1"];
  const candidate = empty ? ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
    "sheet-2": {...state.document.sheets["sheet-2"], conditionalFormats: state.document.sheets["sheet-2"].conditionalFormats!.map(rule => ({...rule, ranges: []}))}}}, calculation: {...state.calculation, pivots: {...state.calculation.pivots,
    "pivot-1": {...pivot, layout: {...pivot.layout, cells: []}}}}}) : state;
  const budget = () => createCommandBudget(resolveCalculationLimits());
  const scope = createMoveFormulaNameScope([], Object.values(state.document.sheets), "sheet-1", "sheet-3", null, budget());
  const result = prepareMoveConditionalFormats(candidate, {bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}},
    start: {row: 5, col: 2}, nameScope: scope}, state.identities.nextRule, budget(), createFormulaEnvironment([]));
  const source = result.collections.find(item => item.sheetId === "sheet-1")!.rules;
  const target = result.collections.find(item => item.sheetId === "sheet-3")!.rules;
  const report = result.collections.find(item => item.sheetId === "sheet-2")!.rules;
  expect(source[0].ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]);
  expect(target[0].id).toBe(state.document.sheets["sheet-3"].conditionalFormats![0].id);
  expect(target[1].ranges).toEqual([{start: {row: 5, col: 2}, end: {row: 5, col: 2}}]);
  expect(target[1].id).not.toBe(source[0].id);
  expect(target.map(rule => rule.priority)).toEqual([0, 1]);
  expect(result.nextRule).toBe(state.identities.nextRule + 1);
  expect(report).toHaveLength(1);
  expect(report[0].scope).toEqual(state.document.sheets["sheet-2"].conditionalFormats![0].scope);
  expect(report[0].pivotFormulas!.slots[0].program.transforms.at(-1)?.kind).toBe("move");
  expect(runtime.read().state).toBe(state);
});
