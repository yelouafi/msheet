import { expect, it } from "vitest";
import { readStoredCell } from "../internal/cell-store";
import type { GeneratedCell } from "../model/generated-sheet";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

const definition = {rowFieldIds: [], columnFieldIds: [], filters: [],
  measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
const command: Extract<WorkbookCommand, {kind: "pivot.create"}> = {kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
  source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"}, definition};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
  ]});
  return runtime;
}

it("creates, automatically refreshes and restores a Pivot using only runtime commands", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  const created = await runtime.execute(command);
  expect(created.status).toBe("committed");
  if (created.status !== "committed") return;
  const initial = runtime.read().state;
  expect(notifications).toBe(1);
  expect(initial.document.pivotTables["pivot-1"]).toMatchObject({name: "Sales", sourceId: "pivot-source-1"});
  expect(initial.calculation.pivots["pivot-1"]).toMatchObject({sourceRevision: 1, resultRevision: 1});
  expect(initial.calculation.generated["sheet-2"].regions).toHaveLength(1);
  expect(initial.identities.nextPivot).toBe(2);
  await runtime.restore(created.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(created.commit.history, "redo"); expect(runtime.read().state).toBe(initial);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "11"}]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.calculation.pivots["pivot-1"]).toMatchObject({sourceRevision: 2, resultRevision: 2,
    sourceSnapshot: {records: [{amount: {kind: "number", value: 11}}, {amount: {kind: "number", value: 7}}]}});
});

it("shares an existing source and rejects name conflicts without allocating IDs", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  const before = runtime.read().state;
  expect(await runtime.execute({...command, name: " sales "})).toMatchObject({status: "rejected", code: "pivotNameConflict"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({...command, name: "Second", anchor: {row: 4, col: 0}, source: {kind: "existing", sourceId: "pivot-source-1"}})).toMatchObject({status: "committed"});
  expect(Object.keys(runtime.read().state.document.pivotSources)).toEqual(["pivot-source-1"]);
  expect(runtime.read().state.document.pivotTables["pivot-2"].sourceId).toBe("pivot-source-1");
});

it("rejects invalid definitions, sources and placement without consuming source or Pivot identities", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  const invalid = [
    {...command, definition: {...definition, grandTotalMode: "invalid"}},
    {...command, definition: {...definition, rowFieldIds: ["missing"]}},
    {...command, definition: null},
    {...command, definition: {...definition, rowFieldIds: "amount"}},
    {...command, source: {...command.source, fieldIds: [123]}},
    {...command, sheetId: "sheet-1", anchor: {row: 0, col: 0}},
  ];
  for (const item of invalid) {
    expect(await runtime.execute(item as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.pivotTables["pivot-1"]).toBeDefined();
});

it("rolls back a newly created source and result when a later batch command rejects", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [command, {kind: "sheet.delete", sheetId: "sheet-1"}]}))
    .toMatchObject({status: "rejected", code: "pivotSourceInUse"});
  expect(runtime.read().state).toBe(before); expect(notifications).toBe(0);
});

it("edits definitions and restores exact authored and calculated versions", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  const average = {...definition, measures: [{...definition.measures[0], summarizeBy: "average" as const}]};
  const edited = await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: average}]});
  expect(edited.status).toBe("committed");
  if (edited.status !== "committed") return;
  const after = runtime.read().state;
  expect(notifications).toBe(1);
  expect(after.document.pivotTables["pivot-1"].definition.measures[0].summarizeBy).toBe("average");
  expect(after.calculation.pivots["pivot-1"].definition.measures[0].summarizeBy).toBe("average");
  expect(after.calculation.pivots["pivot-1"].resultRevision).toBe(2);
  expect(readStoredCell<GeneratedCell>(after.calculation.generated["sheet-2"].cells, 1, 1)).toMatchObject({value: {value: {kind: "number", value: 5}}});
  expect(after.document.pivotSources).toBe(before.document.pivotSources);
  await runtime.restore(edited.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(edited.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: average}]})).toMatchObject({status: "unchanged"});
  expect(runtime.read().state).toBe(after);
});

it("rejects malformed, duplicate and invalid definition edits without altering the result", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  const before = runtime.read().state;
  for (const updates of [null, [{pivotId: "missing", definition}],
    [{pivotId: "pivot-1", definition}, {pivotId: "pivot-1", definition}],
    [{pivotId: "pivot-1", definition: {...definition, grandTotalMode: "invalid"}}],
    [{pivotId: "pivot-1", definition: {...definition, measures: null}}]]) {
    expect(await runtime.execute({kind: "pivot.setDefinitions", updates} as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "pivot.setDefinitions", updates: []})).toMatchObject({status: "unchanged"});
});

import type { CalculatedCell } from "../model/workbook";

it("deletes a Pivot and recalculates readers atomically while retaining its reusable source", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 8, col: 0, input: "=B2+1"}]});
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  const removed = await runtime.execute({kind: "pivot.delete", pivotIds: ["pivot-1", "pivot-1"]});
  expect(removed.status).toBe("committed");
  if (removed.status !== "committed") return;
  const after = runtime.read().state;
  expect(notifications).toBe(1);
  expect(after.document.pivotTables).toEqual({}); expect(after.calculation.pivots).toEqual({});
  expect(after.calculation.generated["sheet-2"]).toBeUndefined();
  expect(after.document.pivotSources).toBe(before.document.pivotSources);
  expect(readStoredCell<CalculatedCell>(after.calculation.cells["sheet-2"], 8, 0)).toMatchObject({value: {value: {kind: "number", value: 1}}});
  await runtime.restore(removed.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(removed.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 1, col: 1, input: "42"}]})).toMatchObject({status: "committed"});
});

it("allows removing a manual Pivot whose current source header is invalid", async () => {
  const runtime = await fixture();
  await runtime.execute({...command, source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}});
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1/0"}]})).toMatchObject({status: "committed"});
  expect(await runtime.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]})).toMatchObject({status: "committed"});
});

it("rejects malformed or missing Pivot deletion and restores all state after a later batch rejection", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  for (const pivotIds of [null, [1], [""], ["pivot-1", "missing"]]) {
    expect(await runtime.execute({kind: "pivot.delete", pivotIds} as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "pivot.delete", pivotIds: []})).toMatchObject({status: "unchanged"});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "pivot.delete", pivotIds: ["pivot-1"]}, {kind: "pivot.refresh", pivotIds: ["pivot-1"]},
  ]})).toMatchObject({status: "rejected", code: "missingPivot"});
  expect(runtime.read().state).toBe(before); expect(notifications).toBe(0);
});

it("moves a cached manual report across sheets without refreshing an invalid source", async () => {
  const runtime = await fixture();
  await runtime.execute({...command, source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}});
  await runtime.execute({kind: "sheet.create", name: "Destination"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1/0"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 8, col: 0, input: "=B2+1"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-3", writes: [{row: 8, col: 0, input: "=B2+1"}]});
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  const moved = await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-3", anchor: {row: 0, col: 0}}]});
  expect(moved.status).toBe("committed");
  if (moved.status !== "committed") return;
  const after = runtime.read().state;
  expect(notifications).toBe(1);
  expect(after.calculation.pivots["pivot-1"]).toBe(before.calculation.pivots["pivot-1"]);
  expect(after.calculation.generated["sheet-2"]).toBeUndefined();
  expect(readStoredCell<CalculatedCell>(after.calculation.cells["sheet-2"], 8, 0)).toMatchObject({value: {value: {kind: "number", value: 1}}});
  expect(readStoredCell<CalculatedCell>(after.calculation.cells["sheet-3"], 8, 0)).toMatchObject({value: {value: {kind: "number", value: 11}}});
  await runtime.restore(moved.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(moved.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("swaps Pivot placements simultaneously and rejects single moves into occupied results", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  await runtime.execute({...command, name: "Second", anchor: {row: 4, col: 0}, source: {kind: "existing", sourceId: "pivot-source-1"}});
  const before = runtime.read().state;
  const first = {pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 4, col: 0}};
  const second = {pivotId: "pivot-2", sheetId: "sheet-2", anchor: {row: 0, col: 0}};
  expect(await runtime.execute({kind: "pivot.setPlacements", updates: [first]})).toMatchObject({status: "rejected", code: "pivotCollision"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({kind: "pivot.setPlacements", updates: [first, second]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.pivotTables["pivot-1"].anchor).toEqual(first.anchor);
  expect(runtime.read().state.document.pivotTables["pivot-2"].anchor).toEqual(second.anchor);
  expect(runtime.read().state.calculation.pivots).toBe(before.calculation.pivots);
});

it("rejects malformed, duplicate, out-of-grid and source-overlapping placements without publication", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  const before = runtime.read().state;
  const same = {pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 0, col: 0}};
  for (const updates of [null, [same, same], [{...same, anchor: {row: -1, col: 0}}],
    [{...same, sheetId: "missing"}], [{...same, anchor: {row: 10, col: 0}}], [{...same, sheetId: "sheet-1"}]]) {
    expect(await runtime.execute({kind: "pivot.setPlacements", updates} as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "pivot.setPlacements", updates: [same]})).toMatchObject({status: "unchanged"});
  expect(await runtime.execute({kind: "pivot.setPlacements", updates: [{...same, anchor: {row: 9, col: 9}}]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.sheets["sheet-2"]).toMatchObject({gridRows: 11, gridCols: 11});
});

import type { PivotSourceDefinition } from "../commands";

const sourceAt = (col: number): PivotSourceDefinition => ({kind: "range", sheetId: "sheet-1",
  range: {start: {row: 0, col}, end: {row: 2, col}}, fieldIds: ["amount"], refreshPolicy: "manual"});

it("updates a shared source and all manual reports in one reversible publication", async () => {
  const runtime = await fixture(); await runtime.execute({...command, source: sourceAt(0)});
  await runtime.execute({...command, name: "Second", anchor: {row: 4, col: 0}, source: {kind: "existing", sourceId: "pivot-source-1"}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 2, input: "Amount"}, {row: 1, col: 2, input: "13"}, {row: 2, col: 2, input: "17"},
  ]});
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  const edited = await runtime.execute({kind: "pivot.setSources", updates: [{sourceId: "pivot-source-1", source: sourceAt(2)}]});
  expect(edited.status).toBe("committed");
  if (edited.status !== "committed") return;
  const after = runtime.read().state;
  expect(notifications).toBe(1);
  expect(after.document.pivotSources["pivot-source-1"].revision).toBe(2);
  for (const id of ["pivot-1", "pivot-2"]) expect(after.calculation.pivots[id]).toMatchObject({resultRevision: 2, sourceRevision: 2,
    sourceSnapshot: {source: {revision: 2}, records: [{amount: {kind: "number", value: 13}}, {amount: {kind: "number", value: 17}}]}});
  expect(readStoredCell<GeneratedCell>(after.calculation.generated["sheet-2"].cells, 1, 1)).toMatchObject({value: {value: {kind: "number", value: 30}}});
  await runtime.restore(edited.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(edited.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute({kind: "pivot.setSources", updates: [{sourceId: "pivot-source-1", source: sourceAt(2)}]})).toMatchObject({status: "unchanged"});
});

it("rejects invalid source changes and incompatible consumer fields without changing either store", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  const before = runtime.read().state;
  for (const updates of [null, [{sourceId: "missing", source: sourceAt(0)}],
    [{sourceId: "pivot-source-1", source: sourceAt(0)}, {sourceId: "pivot-source-1", source: sourceAt(2)}],
    [{sourceId: "pivot-source-1", source: sourceAt(8)}],
    [{sourceId: "pivot-source-1", source: {...sourceAt(0), fieldIds: ["different"]}}]]) {
    expect(await runtime.execute({kind: "pivot.setSources", updates} as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
});

it("keeps source and result revisions on the command base across multiple source edits", async () => {
  const runtime = await fixture(); await runtime.execute({...command, source: sourceAt(0)});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 2, input: "Amount"}, {row: 1, col: 2, input: "13"}, {row: 2, col: 2, input: "17"},
    {row: 0, col: 4, input: "Amount"}, {row: 1, col: 4, input: "23"}, {row: 2, col: 4, input: "27"},
  ]});
  const before = runtime.read().state;
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "pivot.setSources", updates: [{sourceId: "pivot-source-1", source: sourceAt(2)}]},
    {kind: "pivot.setSources", updates: [{sourceId: "pivot-source-1", source: sourceAt(4)}]},
  ]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.pivotSources["pivot-source-1"].revision).toBe(before.document.pivotSources["pivot-source-1"].revision + 1);
  expect(runtime.read().state.calculation.pivots["pivot-1"].resultRevision).toBe(before.calculation.pivots["pivot-1"].resultRevision + 1);
  expect(readStoredCell<GeneratedCell>(runtime.read().state.calculation.generated["sheet-2"].cells, 1, 1)).toMatchObject({value: {value: {kind: "number", value: 50}}});
});

it("renames reports without refreshing their source or consuming result revisions", async () => {
  const runtime = await fixture(); await runtime.execute({...command, source: sourceAt(0)});
  await runtime.execute({...command, name: "Second", anchor: {row: 4, col: 0}, source: {kind: "existing", sourceId: "pivot-source-1"}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1/0"}]});
  const before = runtime.read().state;
  for (const name of ["", "  ", " second "]) {
    expect(await runtime.execute({kind: "pivot.rename", pivotId: "pivot-1", name})).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
  const renamed = await runtime.execute({kind: "pivot.rename", pivotId: "pivot-1", name: "  Summary  "});
  expect(renamed.status).toBe("committed");
  if (renamed.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.pivotTables["pivot-1"].name).toBe("Summary");
  expect(after.calculation).toBe(before.calculation);
  expect(after.identities).toBe(before.identities);
  expect(await runtime.execute({kind: "pivot.rename", pivotId: "pivot-1", name: "Summary"})).toMatchObject({status: "unchanged"});
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("deletes unused sources explicitly with their reports in one reversible batch", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  expect(await runtime.execute({kind: "pivot.deleteSources", sourceIds: ["pivot-source-1"]})).toMatchObject({status: "rejected", code: "pivotSourceInUse"});
  expect(await runtime.execute({kind: "pivot.deleteSources", sourceIds: ["missing"]})).toMatchObject({status: "rejected", code: "missingPivotSource"});
  expect(await runtime.execute({kind: "pivot.deleteSources", sourceIds: []})).toMatchObject({status: "unchanged"});
  expect(runtime.read().state).toBe(before); expect(notifications).toBe(0);
  const removed = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "pivot.delete", pivotIds: ["pivot-1"]},
    {kind: "pivot.deleteSources", sourceIds: ["pivot-source-1", "pivot-source-1"]},
  ]});
  expect(removed.status).toBe("committed");
  if (removed.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.pivotSources).toEqual({}); expect(after.document.pivotTables).toEqual({});
  expect(after.document.sheets["sheet-1"]).toBe(before.document.sheets["sheet-1"]);
  expect(notifications).toBe(1);
  await runtime.restore(removed.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(removed.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("refreshes automatic Pivot source formatting atomically and protects generated cells", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-2", writes: [{row: 1, col: 1, format: {bold: true}}]}))
    .toMatchObject({status: "rejected", code: "pivotResultCell"});
  expect(runtime.read().state).toBe(before); expect(notifications).toBe(0);
  expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 0, format: {displayFormat: "$0.00"}}]}))
    .toMatchObject({status: "committed"});
  const after = runtime.read().state;
  expect(notifications).toBe(1);
  expect(after.calculation.pivots["pivot-1"].sourceSnapshot.fields[0].displayFormat).toBe("$0.00");
  expect(after.calculation.pivots["pivot-1"].resultRevision).toBe(before.calculation.pivots["pivot-1"].resultRevision + 1);
  expect(after.calculation.pivots["pivot-1"].sourceRevision).toBe(after.document.pivotSources["pivot-source-1"].revision);
});
