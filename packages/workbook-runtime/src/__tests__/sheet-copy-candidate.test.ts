import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareSheetCopy } from "../prepare-sheet-copy";
import { exportWorkbookDocument } from "../export-workbook-document";
import { prepareWorkbookDocument } from "../prepare-workbook-document";
import { createFormulaEnvironment } from "../formula-environment";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { readStoredCell } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import { prepareWorkbookCandidate } from "../prepare-workbook-candidate";
import { prepareStructuralCandidate } from "../prepare-structural-candidate";
const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]), budget = () => createCalculationBudget(limits);

it("assembles a calculated, reloadable sheet copy with tables, names, charts and stale manual Pivot data", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 12}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"}, {row: 10, col: 0, input: "=Sheet1!A2+Sheet1!A3"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 0}})).status).toBe("committed");
  const field = runtime.read().state.document.tables["table-1"]!.columns[0]!.id;
  expect((await runtime.execute({kind: "pivot.create", name: "Summary", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "table", tableId: "table-1", refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: field, caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setPivotResult", name: "Report", pivotId: "pivot-1", scope: {kind: "worksheet", sheetId: "sheet-1"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 1,
    anchor: {cell: {row: 12, col: 2}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "table", tableId: "table-1", columnIds: [field], orientation: "columns"}}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]})).status).toBe("committed");
  const before = runtime.read().state;
  const result = prepareSheetCopy(before, "sheet-1", "sheet-1", registry, limits, new Date(0), budget());
  expect(result.status).toBe("prepared");
  if (result.status !== "prepared") throw new Error("Expected prepared copy");
  expect(result.state.document.sheetOrder).toEqual(["sheet-2", "sheet-1"]);
  expect(result.state.document.tables["table-2"]).toMatchObject({sheetId: "sheet-2", name: "Sales_2"});
  expect(readStoredCell(result.state.calculation.cells["sheet-2"]!, 10, 0)).toMatchObject({value: {value: {kind: "number", value: 108}}});
  const pivot = Object.values(result.state.document.pivotTables).find(value => value.sheetId === "sheet-2")!;
  expect(result.state.calculation.pivots[pivot.id]!.sourceSnapshot.records.map(record => Object.values(record)[0])).toEqual([{kind: "number", value: 3}, {kind: "number", value: 9}]);
  const settled = prepareWorkbookCandidate(before, ownData(result.state), registry, limits, new Date(0), budget(), result.retainedPivots);
  expect(settled.status).toBe("prepared");
  if (settled.status !== "prepared") throw new Error("Expected settled copy");
  expect(settled.state.calculation.pivots[pivot.id]!.sourceSnapshot.records.map(record => Object.values(record)[0])).toEqual([{kind: "number", value: 3}, {kind: "number", value: 9}]);
  const document = exportWorkbookDocument(settled.state, budget());
  const loaded = prepareWorkbookDocument(JSON.parse(JSON.stringify(document)), registry, limits);
  expect(loaded.status).toBe("prepared");
  if (loaded.status === "prepared") expect(exportWorkbookDocument(loaded.state, budget())).toEqual(document);
  // Intermediate structural settling uses the copied candidate as its base.
  // The outer batch must still preserve the manual capture after references move.
  const inserted = prepareStructuralCandidate(ownData(result.state), "sheet-2", "row", "insert", 0, 1,
    registry, limits, new Date(0), budget());
  expect(inserted.status).toBe("prepared");
  if (inserted.status !== "prepared") throw new Error("Expected inserted row");
  const batch = prepareWorkbookCandidate(before, ownData(inserted.state), registry, limits, new Date(0), budget(), result.retainedPivots);
  expect(batch.status).toBe("prepared");
  if (batch.status !== "prepared") throw new Error("Expected settled batch");
  expect(batch.state.calculation.pivots[pivot.id]!.sourceSnapshot.records.map(record => Object.values(record)[0])).toEqual([{kind: "number", value: 3}, {kind: "number", value: 9}]);
  expect(readStoredCell(batch.state.calculation.cells["sheet-2"]!, 11, 0)).toMatchObject({value: {value: {kind: "number", value: 108}}});
  const batchDocument = exportWorkbookDocument(batch.state, budget());
  const batchLoaded = prepareWorkbookDocument(JSON.parse(JSON.stringify(batchDocument)), registry, limits);
  expect(batchLoaded.status).toBe("prepared");
  if (batchLoaded.status === "prepared") expect(exportWorkbookDocument(batchLoaded.state, budget())).toEqual(batchDocument);
  // A stale hint cannot suppress later work that replaced the copied result.
  const replaced = ownData({...result.state, calculation: {...result.state.calculation, pivots: {...result.state.calculation.pivots,
    [pivot.id]: {...result.state.calculation.pivots[pivot.id]!, resultRevision: 99}}}});
  const refreshed = prepareWorkbookCandidate(before, replaced, registry, limits, new Date(0), budget(), result.retainedPivots);
  expect(refreshed.status).toBe("prepared");
  if (refreshed.status === "prepared") expect(Object.values(refreshed.state.calculation.pivots[pivot.id]!.sourceSnapshot.records[0]!)[0]).toEqual({kind: "number", value: 99});
  const automatic = ownData({...result.state, document: {...result.state.document, pivotSources: {...result.state.document.pivotSources,
    [pivot.sourceId]: {...result.state.document.pivotSources[pivot.sourceId]!, refreshPolicy: "onSourceChange" as const}}}});
  const auto = prepareWorkbookCandidate(before, automatic, registry, limits, new Date(0), budget(), result.retainedPivots);
  expect(auto.status).toBe("prepared");
  if (auto.status === "prepared") expect(Object.values(auto.state.calculation.pivots[pivot.id]!.sourceSnapshot.records[0]!)[0]).toEqual({kind: "number", value: 99});
  expect(runtime.read().state).toBe(before);
  expect(() => prepareSheetCopy(before, "sheet-1", "missing", registry, limits, new Date(0), budget())).toThrow("destination");
  const committed = await runtime.execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: "sheet-1"});
  expect(committed.status).toBe("committed");
  if (committed.status !== "committed") throw new Error("Expected public copy");
  // Public commands capture their own evaluation clock and random seed.
  const comparable = (value: ReturnType<typeof exportWorkbookDocument>) => ({...value,
    results: {...value.results, evaluation: undefined, formulaEvaluations: undefined}});
  expect(comparable(exportWorkbookDocument(runtime.read().state, budget()))).toEqual(comparable(document));
  expect((await runtime.restore(committed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.read().state).toBe(before);
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: "sheet-1"},
    {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: 0, count: 1},
  ]})).status).toBe("committed");
  expect(comparable(exportWorkbookDocument(runtime.read().state, budget()))).toEqual(comparable(batchDocument));
});

it.each([false, true])("preserves shared-source connections to an external slicer (selected: %s)", async selected => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 12}, () => {});
  expect((await runtime.execute({kind: "sheet.create", name: "Controls"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-2", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-2", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"]}}})).status).toBe("committed");
  if (selected) expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 1, col: 0, input: "99"}]})).status).toBe("committed");
  const before = runtime.read().state;
  const copied = prepareSheetCopy(before, "sheet-1", null, registry, limits, new Date(0), budget());
  expect(copied.status).toBe("prepared");
  if (copied.status !== "prepared") throw new Error("Expected copy");
  const settled = prepareWorkbookCandidate(before, copied.state, registry, limits, new Date(0), budget(), copied.retainedPivots);
  expect(settled.status).toBe("prepared");
  if (settled.status !== "prepared") throw new Error("Expected settled copy");
  expect(settled.state.document.sheetObjects["object-1"]).toMatchObject({slicer: {pivotTableIds: ["pivot-1", "pivot-2"]}});
  expect(settled.state.calculation.pivots["pivot-2"]!.sourceSnapshot).toBe(before.calculation.pivots["pivot-1"]!.sourceSnapshot);
  const document = exportWorkbookDocument(settled.state, budget());
  const loaded = prepareWorkbookDocument(JSON.parse(JSON.stringify(document)), registry, limits);
  expect(loaded.status).toBe("prepared");
  if (loaded.status === "prepared") expect(exportWorkbookDocument(loaded.state, budget())).toEqual(document);
  expect(runtime.read().state).toBe(before);
  expect(before.document.sheetObjects["object-1"]).toMatchObject({slicer: {pivotTableIds: ["pivot-1"]}});
  const reloaded = WorkbookRuntime.fromDocument(document, {}, () => {});
  expect(reloaded.status).toBe("loaded");
  if (reloaded.status !== "loaded") throw new Error("Expected loaded runtime");
  expect((await reloaded.runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 9}]})).status).toBe("committed");
  for (const id of ["pivot-1", "pivot-2"]) {
    expect(reloaded.runtime.read().state.document.pivotTables[id]!.definition.filters).toEqual([
      {id: "pivot-slicer-filter:object-1", kind: "slicerItems", slicerId: "object-1", fieldId: "amount", mode: "include", items: [{kind: "number", value: 9}]},
    ]);
  }
  expect((await runtime.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}})).status).toBe("committed");
  const protectedState = runtime.read().state;
  expect(prepareSheetCopy(protectedState, "sheet-1", null, registry, limits, new Date(0), budget()))
    .toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.read().state).toBe(protectedState);
});

it.each([[false, false], [true, false], [false, true], [true, true]])("copies a slicer connected to external manual reports (selected: %s, mixed: %s)", async (selected, mixed) => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 12}, () => {});
  expect((await runtime.execute({kind: "sheet.create", name: "Controls"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  if (mixed) expect((await runtime.execute({kind: "pivot.create", name: "LocalReport", sheetId: "sheet-2", anchor: {row: 0, col: 4},
    source: {kind: "existing", sourceId: "pivot-source-1"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-2", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: mixed ? ["pivot-1", "pivot-2"] : ["pivot-1"]}}})).status).toBe("committed");
  if (selected) expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]})).status).toBe("committed");
  const before = runtime.read().state;
  const copy = prepareSheetCopy(before, "sheet-2", null, registry, limits, new Date(0), budget());
  expect(copy.status).toBe("prepared");
  if (copy.status !== "prepared") throw new Error("Expected copy");
  const settled = prepareWorkbookCandidate(before, copy.state, registry, limits, new Date(0), budget(), copy.retainedPivots);
  expect(settled.status).toBe("prepared");
  if (settled.status !== "prepared") throw new Error("Expected settled copy");
  const report = settled.state.document.pivotTables["pivot-1"]!, retained = settled.state.calculation.pivots["pivot-1"]!;
  expect(report.definition.filters.map(filter => filter.id)).toEqual(selected ? ["pivot-slicer-filter:object-1", "pivot-slicer-filter:object-2"] : []);
  expect(retained.sourceSnapshot).toBe(before.calculation.pivots["pivot-1"]!.sourceSnapshot);
  expect(retained.layout).toEqual(before.calculation.pivots["pivot-1"]!.layout);
  expect(settled.state.document.sheetObjects["object-2"]).toMatchObject({sheetId: "sheet-3", slicer: {pivotTableIds: mixed ? ["pivot-1", "pivot-3"] : ["pivot-1"]}});
  if (mixed) {
    expect(settled.state.document.pivotTables["pivot-3"]!.definition.filters.map(filter => filter.id)).toEqual(selected ? ["pivot-slicer-filter:object-2"] : []);
    expect(settled.state.calculation.pivots["pivot-3"]!.sourceSnapshot).toBe(before.calculation.pivots["pivot-2"]!.sourceSnapshot);
  }
  const document = exportWorkbookDocument(settled.state, budget());
  const loaded = WorkbookRuntime.fromDocument(JSON.parse(JSON.stringify(document)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected loaded copy");
  expect(exportWorkbookDocument(loaded.runtime.read().state, budget())).toEqual(document);
  expect((await loaded.runtime.execute({kind: "slicer.setSelection", objectId: "object-2", values: [{kind: "number", value: 9}]})).status).toBe("committed");
  expect(loaded.runtime.read().state.document.pivotTables["pivot-1"]!.definition.filters).toContainEqual({
    id: "pivot-slicer-filter:object-2", kind: "slicerItems", slicerId: "object-2", fieldId: "amount", mode: "include", items: [{kind: "number", value: 9}],
  });
  expect(runtime.read().state).toBe(before);
  if (selected) {
    expect((await runtime.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}})).status).toBe("committed");
    expect(prepareSheetCopy(runtime.read().state, "sheet-2", null, registry, limits, new Date(0), budget())).toMatchObject({status: "rejected", code: "worksheetProtected"});
  }
});

it.each([false, true])("copies an external control alongside a report acquiring an independent source (selected: %s)", async selected => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 12}, () => {});
  expect((await runtime.execute({kind: "sheet.create", name: "Controls"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-2", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 25, col: 10}, offsetX: 2, offsetY: 3, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"]}}})).status).toBe("committed");
  if (selected) expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]})).status).toBe("committed");
  // Loading also exercises an external control anchored beyond the copied grid.
  const input = JSON.parse(JSON.stringify(exportWorkbookDocument(runtime.read().state, budget())));
  input.sheets["sheet-1"].gridRows = 20;
  input.sheets["sheet-1"].gridCols = 8;
  const source = WorkbookRuntime.fromDocument(input, {}, () => {});
  expect(source.status).toBe("loaded");
  if (source.status !== "loaded") throw new Error("Expected source runtime");
  const before = source.runtime.read().state;
  const copy = prepareSheetCopy(before, "sheet-1", null, registry, limits, new Date(0), budget());
  expect(copy.status).toBe("prepared");
  if (copy.status !== "prepared") throw new Error("Expected copy");
  const settled = prepareWorkbookCandidate(before, copy.state, registry, limits, new Date(0), budget(), copy.retainedPivots);
  expect(settled.status).toBe("prepared");
  if (settled.status !== "prepared") throw new Error("Expected settled copy");
  const pivot = Object.values(settled.state.document.pivotTables).find(report => report.sheetId === "sheet-3")!;
  expect(pivot.sourceId).not.toBe("pivot-source-1");
  expect(settled.state.document.sheetObjects["object-1"]).toBe(before.document.sheetObjects["object-1"]);
  expect(settled.state.document.sheetObjects["object-2"]).toMatchObject({sheetId: "sheet-3", name: "Amounts (2)",
    anchor: {cell: {row: 19, col: 7}, offsetX: 2, offsetY: 3, width: 200, height: 100},
    slicer: {sourceId: pivot.sourceId, pivotTableIds: [pivot.id]}});
  expect(pivot.definition.filters.map(filter => filter.id)).toEqual(selected ? ["pivot-slicer-filter:object-2"] : []);
  const document = exportWorkbookDocument(settled.state, budget());
  const loaded = WorkbookRuntime.fromDocument(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected loaded copy");
  expect(exportWorkbookDocument(loaded.runtime.read().state, budget())).toEqual(document);
  const original = loaded.runtime.read().state.document.pivotTables["pivot-1"];
  expect((await loaded.runtime.execute({kind: "slicer.setSelection", objectId: "object-2", values: [{kind: "number", value: 9}]})).status).toBe("committed");
  expect(loaded.runtime.read().state.document.pivotTables["pivot-1"]).toBe(original);
  expect(loaded.runtime.read().state.document.pivotTables[pivot.id]!.definition.filters).toMatchObject([{slicerId: "object-2", items: [{kind: "number", value: 9}]}]);
  expect(source.runtime.read().state).toBe(before);
});
