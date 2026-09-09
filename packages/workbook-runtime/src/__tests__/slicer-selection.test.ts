import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime } from "../index";
import { prepareSlicerSelection } from "../features/slicer-selection";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition, source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1", "pivot-2"]}}})).status).toBe("committed");
  return runtime;
}

it("owns selections and refreshes every connected manual report with exact history and reload", async () => {
  const runtime = await fixture(), before = runtime.snapshot().document(), values = [{kind: "number" as const, value: 3}, {kind: "number" as const, value: 3}];
  let publications = 0; runtime.subscribe(() => publications++);
  const pending = runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values}); values[0].value = 7;
  const selected = await pending; expect(selected.status).toBe("committed"); expect(publications).toBe(1);
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"]).toMatchObject({slicer: {selectedMemberKeys: ["number:3"]}});
  for (const id of ["pivot-1", "pivot-2"]) expect(after.pivotTables[id].definition.filters).toMatchObject([{kind: "slicerItems", mode: "include", items: [{kind: "number", value: 3}]}]);
  for (const row of [0, 8]) expect(runtime.snapshot().cells("sheet-2", {start: {row, col: 0}, end: {row: row + 3, col: 3}}).map(entry => entry.cell.value)).toContainEqual({kind: "number", value: 3});
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  if (selected.status !== "committed") throw new Error("Expected selection");
  await runtime.restore(selected.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(selected.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]})).status).toBe("unchanged");
});

it("distinguishes empty selection from clearing filters and rolls back later batch failure", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: []})).status).toBe("committed");
  const empty = runtime.snapshot();
  expect(empty.document().sheetObjects["object-1"]).toMatchObject({slicer: {selectedMemberKeys: []}});
  expect(empty.document().pivotTables["pivot-1"].definition.filters).toMatchObject([{items: []}]);
  expect(loadWorkbookRuntime(empty.document(), {}, () => {}).status).toBe("loaded");
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "slicer.setSelection", objectId: "object-1", values: null}, {kind: "chart.delete", objectIds: ["missing"]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(empty);
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: null})).status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"]).not.toHaveProperty("slicer.selectedMemberKeys");
  expect(runtime.snapshot().document().pivotTables["pivot-1"].definition.filters).toEqual([]);
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: null})).status).toBe("unchanged");
});

it("checks Pivot protection and rejects invalid values without publication", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  expect(await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: Infinity}]})).toMatchObject({status: "rejected", code: "invalidSlicerSelection"});
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...defaults, pivotTables: false}}});
  const protectedState = runtime.snapshot();
  expect(await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: []})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(protectedState);
});

it("deduplicates canonical values without conflating text, numbers, booleans or blanks and budgets input", () => {
  const budget = () => createCalculationBudget(resolveCalculationLimits());
  expect(prepareSlicerSelection([null, null, "3", {kind: "number", value: 3}, true, false], budget())?.items).toEqual([null, "3", {kind: "number", value: 3}, true, false]);
  expect(() => prepareSlicerSelection(["long selection"], createCalculationBudget(resolveCalculationLimits({maxCellReads: 2})))).toThrow("Calculation limit");
});

it("keeps independent slicer filters ordered and treats repeated selection as a no-op", async () => {
  const runtime = await fixture();
  const object = runtime.snapshot().document().sheetObjects["object-1"];
  if (object.kind !== "slicer") throw new Error("Expected slicer");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: object.sheetId, name: "Second", anchor: object.anchor,
    zIndex: 1, slicer: {sourceId: object.slicer.sourceId, fieldId: object.slicer.fieldId, pivotTableIds: object.slicer.pivotTableIds}}})).status).toBe("committed");
  for (const objectId of ["object-1", "object-2"]) expect((await runtime.execute({kind: "slicer.setSelection", objectId, values: [{kind: "number", value: 3}]})).status).toBe("committed");
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]})).status).toBe("unchanged");
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: null});
  expect(runtime.snapshot().document().pivotTables["pivot-1"].definition.filters).toMatchObject([{slicerId: "object-2"}]);
  expect(loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});

it("preserves slicer filters through ordinary Pivot edits and complete definition read-back", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]});
  const before = runtime.snapshot().document(), definition = before.pivotTables["pivot-1"].definition;
  const edited = {...definition, filters: [], measures: definition.measures.map(measure => ({...measure, caption: "New caption"}))};
  const outcome = await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: edited}]});
  expect(outcome.status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.pivotTables["pivot-1"].definition.filters).toEqual(definition.filters);
  expect(after.pivotTables["pivot-1"].definition.measures[0].caption).toBe("New caption");
  expect(after.sheetObjects).toEqual(before.sheetObjects);
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  expect((await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: after.pivotTables["pivot-1"].definition}]})).status).toBe("unchanged");
  if (outcome.status !== "committed") throw new Error("Expected edit");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
});

it("rejects direct slicer-filter changes and injection into new Pivot reports atomically", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]});
  const before = runtime.snapshot(), definition = before.document().pivotTables["pivot-1"].definition;
  const changed = {...definition, filters: definition.filters.map(filter => filter.kind === "slicerItems" ? {...filter, items: []} : filter)};
  expect(await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: changed}]})).toMatchObject({status: "rejected", code: "slicerFilterOwned"});
  expect(runtime.snapshot()).toBe(before);
  expect(await runtime.execute({kind: "pivot.create", name: "Injected", sheetId: "sheet-2", anchor: {row: 0, col: 8},
    source: {kind: "existing", sourceId: "pivot-source-1"}, definition})).toMatchObject({status: "rejected", code: "slicerFilterOwned"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "slicer.setSelection", objectId: "object-1", values: []},
    {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition}]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});

it("reserves slicer filter identities against ordinary-filter impersonation", async () => {
  const runtime = await fixture();
  const original = runtime.snapshot().document().pivotTables["pivot-1"].definition;
  const definition = {...original, filters: [{id: "pivot-slicer-filter:object-1", kind: "items" as const,
    fieldId: "amount", mode: "include" as const, items: [{kind: "number" as const, value: 7}]}]};
  for (const selected of [false, true]) {
    if (selected) await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition}]})).toMatchObject({status: "rejected", code: "slicerFilterOwned"});
    expect(runtime.snapshot()).toBe(before);
    expect(await runtime.execute({kind: "pivot.create", name: "Reserved", sheetId: "sheet-2", anchor: {row: 0, col: 8},
      source: {kind: "existing", sourceId: "pivot-source-1"}, definition})).toMatchObject({status: "rejected", code: "slicerFilterOwned"});
    expect(runtime.snapshot()).toBe(before);
  }
});

it("moves retained selection filters between reports atomically without recapturing retired selected values", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "9"}]});
  const definition = {...runtime.snapshot().document().pivotTables["pivot-1"].definition, filters: []};
  expect((await runtime.execute({kind: "pivot.create", name: "New report", sheetId: "sheet-2", anchor: {row: 0, col: 8}, definition,
    source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  const before = runtime.snapshot().document(), ids = ["pivot-2", "pivot-3"];
  let publications = 0; runtime.subscribe(() => publications++);
  const pending = runtime.execute({kind: "slicer.setConnections", objectId: "object-1", pivotIds: ids}); ids.length = 0;
  const outcome = await pending; expect(outcome.status).toBe("committed"); expect(publications).toBe(1);
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"]).toMatchObject({slicer: {pivotTableIds: ["pivot-2", "pivot-3"], selectedMemberKeys: ["number:3"]}});
  expect(after.pivotTables["pivot-1"].definition.filters).toEqual([]);
  expect(after.pivotTables["pivot-2"]).toEqual(before.pivotTables["pivot-2"]);
  expect(after.results.pivots["pivot-2"]).toEqual(before.results.pivots["pivot-2"]);
  expect(after.pivotTables["pivot-3"].definition.filters).toMatchObject([{slicerId: "object-1", items: [{kind: "number", value: 3}]}]);
  expect(after.results.pivots["pivot-1"].sourceSnapshot).toEqual(before.results.pivots["pivot-1"].sourceSnapshot);
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  if (outcome.status !== "committed") throw new Error("Expected reconnection");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect((await runtime.execute({kind: "slicer.setConnections", objectId: "object-1", pivotIds: ["pivot-2", "pivot-3"]})).status).toBe("unchanged");
});

it("validates connection changes, preserves unselected reports, and rolls back protected or failed edits", async () => {
  const runtime = await fixture();
  const initial = runtime.snapshot().document().results.pivots;
  expect((await runtime.execute({kind: "slicer.setConnections", objectId: "object-1", pivotIds: ["pivot-2"]})).status).toBe("committed");
  expect(runtime.snapshot().document().results.pivots).toEqual(initial);
  const before = runtime.snapshot();
  for (const pivotIds of [[], ["missing"], ["pivot-2", "pivot-2"]]) {
    expect(await runtime.execute({kind: "slicer.setConnections", objectId: "object-1", pivotIds})).toMatchObject({status: "rejected", code: "invalidSlicerConnections"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "slicer.setConnections", objectId: "object-1", pivotIds: ["pivot-1"]}, {kind: "chart.delete", objectIds: ["missing"]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: []});
  await runtime.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...defaults, pivotTables: false}}});
  const protectedState = runtime.snapshot();
  expect(await runtime.execute({kind: "slicer.setConnections", objectId: "object-1", pivotIds: ["pivot-1"]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(protectedState);
});

it("changes slicer presentation and placement while preserving selection and report captures", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "2024-01-03"}, {row: 2, col: 0, input: "2024-02-07"}]});
  await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]});
  const before = runtime.snapshot().document();
  const definition = {sheetId: "sheet-2", name: "Moved timeline", zIndex: 3, presentation: "timeline" as const, timelineLevel: "quarter" as const,
    anchor: {cell: {row: 4, col: 7}, offsetX: -2, offsetY: 5, width: 300, height: 200}};
  const pending = runtime.execute({kind: "slicer.setPresentation", objectId: "object-1", definition});
  definition.anchor.cell.row = 9;
  const result = await pending; expect(result.status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"]).toMatchObject({sheetId: "sheet-2", name: "Moved timeline", anchor: {cell: {row: 4, col: 7}},
    slicer: {presentation: "timeline", timelineLevel: "quarter", selectedMemberKeys: ["number:3"], pivotTableIds: ["pivot-1", "pivot-2"]}});
  expect(after.results.pivots).toEqual(before.results.pivots); expect(after.pivotTables).toEqual(before.pivotTables);
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  if (result.status !== "committed") throw new Error("Expected presentation edit");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const {timelineLevel: _level, ...header} = definition;
  const list = {...header, presentation: "list" as const};
  expect((await runtime.execute({kind: "slicer.setPresentation", objectId: "object-1", definition: list})).status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"]).not.toHaveProperty("slicer.timelineLevel");
  expect((await runtime.execute({kind: "slicer.setPresentation", objectId: "object-1", definition: list})).status).toBe("unchanged");
});

it("rejects presentation authority leaks, invalid geometry and protected moves atomically", async () => {
  const runtime = await fixture();
  const object = runtime.snapshot().document().sheetObjects["object-1"];
  const definition = {sheetId: "sheet-2", name: "Move", zIndex: 0, anchor: object.anchor, presentation: "list" as const};
  const before = runtime.snapshot();
  for (const invalid of [{...definition, selectedMemberKeys: []}, {...definition, pivotTableIds: []},
    {...definition, anchor: {...definition.anchor, width: 0}}, {...definition, timelineLevel: "year"}]) {
    expect(await runtime.execute({kind: "slicer.setPresentation", objectId: "object-1", definition: invalid})).toMatchObject({status: "rejected", code: "invalidSlicerPresentation"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "slicer.setPresentation", objectId: "object-1", definition}, {kind: "chart.delete", objectIds: ["missing"]},
  ]})).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  for (const sheetId of ["sheet-1", "sheet-2"]) {
    await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, editObjects: false}}});
    const snapshot = runtime.snapshot();
    expect(await runtime.execute({kind: "slicer.setPresentation", objectId: "object-1", definition})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(snapshot);
    await runtime.execute({kind: "sheet.unprotect", sheetId});
  }
});

it("rejects timeline authoring over numeric fields without changing the existing slicer", async () => {
  const runtime = await fixture(), before = runtime.snapshot(), object = before.document().sheetObjects["object-1"];
  if (object.kind !== "slicer") throw new Error("Expected slicer");
  const header = {sheetId: object.sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex};
  expect(await runtime.execute({kind: "slicer.create", definition: {...header, slicer: {...object.slicer, presentation: "timeline"}}})).toMatchObject({status: "rejected", code: "invalidSlicer"});
  expect(runtime.snapshot()).toBe(before);
  expect(await runtime.execute({kind: "slicer.setPresentation", objectId: object.id, definition: {...header, presentation: "timeline"}})).toMatchObject({status: "rejected", code: "invalidSlicerPresentation"});
  expect(runtime.snapshot()).toBe(before);
});

it("reads stable slicer members from retained reports without refreshing current source changes", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  let publications = 0; runtime.subscribe(() => publications++);
  const members = before.slicerMembers("object-1");
  expect(members).toMatchObject({pivotId: "pivot-1", fieldName: "Amount", fieldKind: "number", selectionActive: false,
    members: [{key: "number:3", value: {kind: "number", value: 3}, count: 1, selected: true},
      {key: "number:7", value: {kind: "number", value: 7}, count: 1, selected: true}]});
  expect(publications).toBe(0);
  expect(before.slicerMembers("missing")).toBeUndefined();
  expect(before.slicerMembers("__proto__")).toBeUndefined();
  if (!members) throw new Error("Expected members");
  expect(Object.isFrozen(members.members)).toBe(true);
  expect(Reflect.set(members.members[0], "count", 100)).toBe(false);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "3"}]});
  expect(runtime.snapshot().slicerMembers("object-1")).toEqual(members);
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [members.members[0].value]})).status).toBe("committed");
  expect(runtime.snapshot().slicerMembers("object-1")).toMatchObject({selectionActive: true,
    members: [{key: "number:3", count: 1, selected: true}, {key: "number:7", count: 1, selected: false}]});
  expect(before.slicerMembers("object-1")).toEqual(members);
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.runtime.snapshot().slicerMembers("object-1")).toEqual(runtime.snapshot().slicerMembers("object-1"));
  await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: []});
  expect(runtime.snapshot().slicerMembers("object-1")).toMatchObject({selectionActive: true, members: [{selected: false, count: 1}, {selected: false, count: 1}]});
});
