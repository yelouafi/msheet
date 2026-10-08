import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it.each([null, "Book"])("preserves dormant Pivot rule name scope with workbook qualifier %s", async workbookName => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {workbookName}}, () => {});
  const definition = {rowFieldIds: ["group"], columnFieldIds: [], filters: [],
    measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  for (const command of [
    {kind: "sheet.create", name: "Report"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
      {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"}]},
    {kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=2"},
    {kind: "name.setFormula", name: "Tax", sheetId: "sheet-2", baseCell: {row: 0, col: 0}, refersTo: "=7", scope: {kind: "worksheet", sheetId: "sheet-2"}},
    {kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}},
        fieldIds: ["group", "amount"], refreshPolicy: "onSourceChange"}, definition},
    {kind: "conditionalFormat.create", sheetId: "sheet-2", definition: {ranges: [],
      scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
      condition: {type: "formula", formula: "=Rate=2"}, format: {bold: true}}},
    {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition,
      measures: [{...definition.measures[0], id: "other"}]}}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot();
  expect(before.document().sheets["sheet-2"].conditionalFormats![0].ranges).toEqual([]);
  const renamed = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"});
  expect(renamed.status, JSON.stringify(renamed)).toBe("committed");
  if (renamed.status !== "committed") throw Error(renamed.status);
  const after = runtime.snapshot().document();
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  for (const command of [
    {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: 0, count: 1},
    {kind: "range.shiftCells", sheetId: "sheet-2", axis: "row", operation: "insert",
      range: {start: {row: 0, col: 0}, end: {row: 0, col: 2}}},
  ] satisfies WorkbookCommand[]) {
    const result = await loaded.runtime.execute(command);
    expect(result.status, JSON.stringify(result)).toBe("committed");
  }
  expect(loadWorkbookRuntime(loaded.runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
  expect((await loaded.runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition}]})).status).toBe("committed");
  const ranges = loaded.runtime.snapshot().document().sheets["sheet-2"].conditionalFormats![0].ranges;
  expect(ranges.length).toBeGreaterThan(0);
  for (const range of ranges) expect(loaded.runtime.snapshot().format("sheet-2", range.start)).toMatchObject({format: {bold: true}});
});
