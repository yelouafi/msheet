import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 30, cols: 15}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}, {row: 2, col: 0, input: "20"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 5, col: 2},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const copy = {kind: "pivot.duplicate" as const, pivotId: "pivot-1", name: "Copy", sheetId: "sheet-1", anchor: {row: 10, col: 5}};
  return {runtime, copy};
}
it("duplicates the retained result without refreshing changed manual source data", async () => {
  const {runtime, copy} = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "100"}]});
  const before = runtime.read().state, original = before.calculation.pivots["pivot-1"];
  const outcome = await runtime.execute(copy); expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.pivotTables["pivot-2"]).toMatchObject({name: "Copy", sourceId: "pivot-source-1", anchor: copy.anchor});
  expect(after.calculation.pivots["pivot-2"]).toEqual({...original, resultRevision: 1});
  expect(after.calculation.pivots["pivot-1"]).toEqual(original);
  expect(Object.keys(after.document.pivotSources)).toEqual(["pivot-source-1"]);
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});
it("duplicates scoped conditional formats with fresh ownership and retained formula programs", async () => {
  const {runtime, copy} = await fixture();
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [], scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
    condition: {type: "formula", formula: "=C7>0"}, format: {bold: true}}})).status).toBe("committed");
  await runtime.execute({kind: "sheet.create", name: "Copy sheet"});
  const before = runtime.read().state, rule = before.document.sheets["sheet-1"].conditionalFormats![0];
  expect((await runtime.execute({...copy, sheetId: "sheet-2"})).status).toBe("committed");
  const after = runtime.read().state, copied = after.document.sheets["sheet-2"].conditionalFormats![0];
  expect(copied.id).not.toBe(rule.id); expect(copied.scope).toEqual({...rule.scope, pivotTableId: "pivot-2"});
  expect(copied.condition).toEqual(rule.condition); expect(copied.format).toEqual(rule.format);
  expect(copied.ranges.length).toBeGreaterThan(0); expect(copied.pivotFormulas?.scope.pivotTableId).toBe("pivot-2");
  expect(after.document.sheets["sheet-1"].conditionalFormats![0]).toEqual(rule);
});
it("rejects collisions and invalid names atomically without allocating identities", async () => {
  const {runtime, copy} = await fixture(), before = runtime.read().state;
  for (const patch of [{anchor: {row: 5, col: 2}}, {anchor: {row: 0, col: 0}}, {name: "Report"}, {name: ""}, {sheetId: "missing"}, {pivotId: "missing"}]) {
    expect((await runtime.execute({...copy, ...patch})).status).toBe("rejected"); expect(runtime.read().state).toBe(before);
  }
});
it("gives copied report filters distinct identities and keeps edits independent", async () => {
  const {runtime, copy} = await fixture();
  const original = runtime.read().state.document.pivotTables["pivot-1"];
  expect((await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: original.id, definition: {...original.definition,
    filters: [{id: "selected", kind: "items", fieldId: "amount", mode: "exclude", items: [{kind: "number", value: 10}]}]}}]})).status).toBe("committed");
  expect((await runtime.execute(copy)).status).toBe("committed");
  const state = runtime.read().state, duplicate = state.document.pivotTables["pivot-2"];
  expect(duplicate.definition.filters).toEqual([{id: "pivot-2:filter:1", kind: "items", fieldId: "amount", mode: "exclude", items: [{kind: "number", value: 10}]}]);
  expect(state.calculation.pivots["pivot-2"].definitionSnapshot.filters).toEqual(duplicate.definition.filters);
  expect((await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-2", definition: {...duplicate.definition, filters: []}}]})).status).toBe("committed");
  expect(runtime.read().state.document.pivotTables["pivot-1"].definition.filters[0].id).toBe("selected");
});
it("checks PivotTable permissions on both copy owners", async () => {
  const {runtime, copy} = await fixture(); await runtime.execute({kind: "sheet.create", name: "Target"});
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  for (const sheetId of ["sheet-2", "sheet-1"]) {
    await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
    const before = runtime.read().state;
    expect(await runtime.execute({...copy, sheetId: "sheet-2"})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.read().state).toBe(before);
    await runtime.execute({kind: "sheet.unprotect", sheetId});
  }
});
it("copies a slicer selection as an independent report filter", async () => {
  const {runtime, copy} = await fixture();
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 8}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"], presentation: "list"}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 10}]})).status).toBe("committed");
  expect((await runtime.execute(copy)).status).toBe("committed");
  const copied = runtime.read().state.document.pivotTables["pivot-2"];
  expect(copied.definition.filters).toEqual([{id: "pivot-2:filter:1", kind: "items", fieldId: "amount", mode: "include", items: [{kind: "number", value: 10}]}]);
  const {loadWorkbookRuntime} = await import("../index");
  const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") expect(loaded.runtime.snapshot().document()).toEqual(document);
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 20}]})).status).toBe("committed");
  expect(runtime.read().state.document.pivotTables["pivot-2"]).toEqual(copied);
});
