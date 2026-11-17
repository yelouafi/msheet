import {moveNameTargets} from "../features/move-name-targets";
import {ownData} from "../internal/owned-data";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {expect, expectTypeOf, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import type {AuthoredSheet, AuthoredWorkbook} from "../model/workbook";
import {REFERENCE_MOVE_DOCUMENT_FIELD_POLICY, REFERENCE_MOVE_SHEET_FIELD_POLICY} from "../reference-move-document-contract";
const source = "sheet-1", target = "sheet-2", refs = "sheet-3";
const region = {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, disjoint = {start: {row: 0, col: 2}, end: {row: 0, col: 3}};
const destination = {start: {row: 4, col: 3}, end: {row: 5, col: 4}};
const move = {kind: "range.move" as const, sourceSheetId: source, targetSheetId: target, sourceRange: region, targetStart: destination.start};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 100, cols: 50, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"}); return result;};
  await commit({kind: "sheet.rename", sheetId: source, name: "Source"});
  await commit({kind: "sheet.create", name: "Target"}); await commit({kind: "sheet.create", name: "Refs"});
  return {runtime, commit};
}
it("classifies every authored owner and explicitly guards worksheet containers during reference moves", () => {
  expectTypeOf<keyof typeof REFERENCE_MOVE_SHEET_FIELD_POLICY>().toEqualTypeOf<keyof AuthoredSheet>();
  expectTypeOf<keyof typeof REFERENCE_MOVE_DOCUMENT_FIELD_POLICY>().toEqualTypeOf<keyof AuthoredWorkbook>();
  expect(REFERENCE_MOVE_SHEET_FIELD_POLICY).toMatchObject({cells: "rewrite", merges: "guard", filters: "guard", conditionalFormats: "rewrite", dataValidationRules: "rewrite"});
  expect(REFERENCE_MOVE_DOCUMENT_FIELD_POLICY).toMatchObject({tables: "guard-and-visit", pivotTables: "preserve", sheetObjects: "dispatch"});
});
it("rewrites payload cell, hyperlink and rule references against their original and destination hosts", async () => {
  const f = await fixture();
  await f.commit({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "1"}, {row: 0, col: 2, input: "10"}, {row: 1, col: 1, input: "=C1+A1"}]});
  await f.commit({kind: "cells.annotate", sheetId: source, writes: [{row: 1, col: 1, hyperlink: {kind: "range", sheetId: source, range: {start: region.start, end: region.start}}}]});
  await f.commit({kind: "conditionalFormat.create", sheetId: source, definition: {ranges: [{start: region.start, end: region.start}], condition: {type: "formula", formula: "=C1+A1"}, format: {bold: true}}});
  await f.commit({kind: "dataValidation.create", sheetId: source, definition: {ranges: [{start: region.start, end: region.start}], condition: {kind: "list", source: {kind: "reference", formula: "=Source!$A$1:$B$2"}, formulaAnchor: {row: 0, col: 0}}, invalidBehavior: "reject", allowBlank: true}});
  const result = await f.commit(move), after = f.runtime.snapshot();
  expect(after.cell(target, destination.end)).toMatchObject({input: "=Source!C1+D5", value: {kind: "number", value: 11}, hyperlink: {kind: "range", sheetId: target, range: {start: destination.start, end: destination.start}}});
  expect(after.sheet(target).conditionalFormats?.[0].condition).toEqual({type: "formula", formula: "=Source!C1+D5"});
  expect(after.sheet(target).dataValidationRules?.[0].condition).toMatchObject({source: {kind: "reference", formula: "=$D$5:$E$6"}});
  if (result.status !== "committed") throw Error("Expected commit");
  await f.runtime.restore(result.commit.history, "undo"); expect(f.runtime.snapshot().document()).toEqual(result.commit.before.document());
  await f.runtime.restore(result.commit.history, "redo"); expect(f.runtime.snapshot().document()).toEqual(after.document());
});
it("moves the original durable reference families while preserving disjoint references, scopes and object anchors", async () => {
  // The old raw fixture placed a Pivot-result name directly over the moved
  // cells. Its dedicated owner must win even with that overlapping geometry.
  const retainedName = ownData({pivotResult: {name: "PivotResult", sheetId: source, ...region,
    source: {kind: "pivotTableResult" as const, pivotTableId: "pivot-table"}}});
  expect(moveNameTargets(retainedName, {sourceSheetId: source, targetSheetId: target, targetSheetName: "Target",
    bounds: {topLeft: region.start, bottomRight: region.end}, start: destination.start}, createCalculationBudget(resolveCalculationLimits()))).toBe(retainedName);
  const f = await fixture();
  await f.commit({kind: "cells.write", sheetId: source, writes: [["Amount", "Other", "Cost", "Else"], ["3", "4"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await f.commit({kind: "cells.write", sheetId: refs, writes: [{row: 0, col: 0, input: "=Source!A1+Source!C1"}, {row: 1, col: 0, input: "=Source!B2"}]});
  await f.commit({kind: "cells.annotate", sheetId: refs, writes: [{row: 0, col: 0, hyperlink: {kind: "range", sheetId: source, range: region}}]});
  await f.commit({kind: "conditionalFormat.create", sheetId: refs, definition: {ranges: [{start: {row: 5, col: 5}, end: {row: 5, col: 5}}], condition: {type: "formula", formula: "=Source!A1"}, format: {bold: true}}});
  await f.commit({kind: "dataValidation.create", sheetId: refs, definition: {ranges: [{start: {row: 6, col: 5}, end: {row: 6, col: 5}}], condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=Source!B2"}}, invalidBehavior: "reject", allowBlank: true}});
  await f.commit({kind: "dataValidation.create", sheetId: refs, definition: {ranges: [{start: {row: 7, col: 5}, end: {row: 7, col: 5}}], condition: {kind: "list", source: {kind: "reference", formula: "=Source!$A$1:$B$2"}, formulaAnchor: {row: 7, col: 5}}, invalidBehavior: "reject", allowBlank: true}});
  await f.commit({kind: "name.setRange", name: "Moved", sheetId: source, ...region, scope: {kind: "worksheet", sheetId: source}});
  await f.commit({kind: "name.setRange", name: "Disjoint", sheetId: source, ...disjoint});
  await f.commit({kind: "name.setFormula", name: "FormulaName", sheetId: refs, baseCell: {row: 9, col: 9}, refersTo: "=Source!A1"});
  await f.commit({kind: "table.create", name: "Table1", sheetId: refs, start: {row: 10, col: 10}, end: {row: 12, col: 11}, hasHeaders: true});
  const table = Object.values(f.runtime.snapshot().document().tables)[0], columnId = table.columns[0].id;
  await f.commit({kind: "table.setColumnFormula", tableId: table.id, columnId, formula: "=Source!A1", overridePolicy: "replace"});
  await f.commit({kind: "table.setColumnTotal", tableId: table.id, columnId, total: {kind: "formula", formula: "=Source!B2"}});
  for (const [name, range, fieldIds, anchor] of [["Moved source", region, ["amount", "other"], {row: 30, col: 0}], ["Disjoint source", disjoint, ["cost", "else"], {row: 30, col: 5}]] as const)
    await f.commit({kind: "pivot.create", name, sheetId: refs, anchor, source: {kind: "range", sheetId: source, range, fieldIds, refreshPolicy: "manual"}, definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: []}});
  await f.commit({kind: "name.setPivotResult", name: "PivotResult", pivotId: "pivot-1"});
  const movedRange = {sheetId: source, range: region}, disjointRange = {sheetId: source, range: disjoint};
  const axis = (row: number, col: number) => ({title: {source: {sheetId: source, cell: {row, col}}}});
  await f.commit({kind: "chart.create", definition: {sheetId: refs, name: "Chart", zIndex: 1, anchor: {cell: {row: 20, col: 10}, offsetX: 1, offsetY: 2, width: 300, height: 200}, chart: {type: "bubble",
    source: {kind: "range", orientation: "columns", ...movedRange}, categorySource: movedRange,
    series: [{nameSource: {sheetId: source, cell: region.start}, valuesSource: movedRange, xValuesSource: movedRange, bubbleSizeSource: movedRange}, {valuesSource: disjointRange}],
    titleOptions: {source: {sheetId: source, cell: region.end}}, axes: {primaryCategory: axis(0, 0), primaryValue: axis(0, 1), secondaryCategory: axis(1, 0), secondaryValue: axis(1, 1)}}}});
  const before = f.runtime.snapshot(), pivotName = Object.values(before.namedRanges).find(name => name.name === "PivotResult"), anchor = before.objects(refs)[0].anchor;
  expect(await f.runtime.execute({...move, skipFormulaRanges: [{sheetId: refs, range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}}]} as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
  expect(f.runtime.snapshot()).toBe(before);
  const result = await f.commit(move), after = f.runtime.snapshot(), names = Object.values(after.namedRanges);
  expect(after.cell(refs, {row: 0, col: 0})).toMatchObject({input: "=Target!D5+Source!C1", hyperlink: {kind: "range", sheetId: target, range: destination}});
  expect(after.cell(refs, {row: 1, col: 0})?.input).toBe("=Target!E6");
  expect(names.find(name => name.name === "Moved")).toMatchObject({sheetId: target, ...destination, scope: {kind: "worksheet", sheetId: source}});
  expect(names.find(name => name.name === "Disjoint")).toMatchObject({sheetId: source, ...disjoint});
  expect(names.find(name => name.name === "FormulaName")).toMatchObject({refersTo: "=Target!D5", baseCell: {row: 9, col: 9}});
  expect(names.find(name => name.name === "PivotResult")).toEqual(pivotName);
  expect(Object.values(after.document().tables)[0].columns[0]).toMatchObject({calculatedFormula: "=Target!D5", total: {customFormula: "=Target!E6"}});
  expect(after.document().pivotSources["pivot-source-1"]).toMatchObject({revision: 2, sheetId: target, range: destination});
  expect(after.document().pivotSources["pivot-source-2"]).toMatchObject({revision: 1, sheetId: source, range: disjoint});
  const object = after.objects(refs)[0]; expect(object.anchor).toEqual(anchor); expect(object.sheetId).toBe(refs);
  if (object.kind !== "chart") throw Error("Expected chart");
  expect(object.chart).toMatchObject({source: {sheetId: target, range: destination}, categorySource: {sheetId: target, range: destination},
    series: [{nameSource: {sheetId: target, cell: destination.start}, valuesSource: {sheetId: target, range: destination}, xValuesSource: {sheetId: target, range: destination}, bubbleSizeSource: {sheetId: target, range: destination}}, {valuesSource: disjointRange}],
    titleOptions: {source: {sheetId: target, cell: destination.end}}});
  for (const [key, row, col] of [["primaryCategory", 4, 3], ["primaryValue", 4, 4], ["secondaryCategory", 5, 3], ["secondaryValue", 5, 4]] as const)
    expect(object.chart?.axes?.[key]?.title?.source).toEqual({sheetId: target, cell: {row, col}});
  expect(after.sheet(refs).conditionalFormats?.[0].condition).toEqual({type: "formula", formula: "=Target!D5"});
  expect(after.sheet(refs).dataValidationRules?.[0].condition).toMatchObject({operand: {formula: "=Target!E6"}});
  expect(after.sheet(refs).dataValidationRules?.[1].condition).toMatchObject({source: {kind: "reference", formula: "=Target!$D$5:$E$6"}});
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().document()).toEqual(after.document());
  if (result.status !== "committed") throw Error("Expected commit");
  await f.runtime.restore(result.commit.history, "undo"); expect(f.runtime.snapshot().document()).toEqual(before.document());
  await f.runtime.restore(result.commit.history, "redo"); expect(f.runtime.snapshot().document()).toEqual(after.document());
});
