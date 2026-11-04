import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  return result.commit;
}

it("exposes worksheet metadata with explicit defaults and no storage capabilities", () => {
  const snapshot = new WorkbookRuntime({rows: 10, cols: 5}, () => {}).snapshot();
  expect(snapshot.sheet("sheet-1")).toEqual({
    defaultRowHeight: 24, id: "sheet-1", name: "Sheet1", rows: 10, columns: 5, visibility: "visible",
    showGridlines: true, showZeros: true, tabColor: null, frozenRows: 0, frozenColumns: 0,
    borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}, hiddenRows: {}, hiddenColumns: {},
    filteredRows: {}, rowGroups: [], columnGroups: [], filters: {}, conditionalFormats: [], dataValidationRules: [],
  });
  for (const id of ["missing", "__proto__", "constructor"]) expect(() => snapshot.sheet(id)).toThrow(RangeError);
  expect(Object.isFrozen(snapshot.sheet("sheet-1"))).toBe(true);
});

it("retains dimensions, presentation and manual visibility across edits and exact history", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 5}, () => {});
  const initial = runtime.snapshot();
  const edited = await commit(runtime, {kind: "workbook.batch", commands: [
    {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 2, size: 40}]},
    {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 1, size: 120}]},
    {kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "row", writes: [{index: 3, hidden: true}]},
    {kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "column", writes: [{index: 4, hidden: true}]},
    {kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false},
    {kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#ff0000"},
    {kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 2},
  ]});
  const captured = runtime.snapshot(), details = captured.sheet("sheet-1");
  expect(details).toMatchObject({rowHeights: {2: 40}, columnWidths: {1: 120}, hiddenRows: {3: true},
    hiddenColumns: {4: true}, showGridlines: false, tabColor: "#ff0000", frozenRows: 1, frozenColumns: 2});
  expect(() => { (details.rowHeights as Record<number, number>)[2] = 99; }).toThrow();
  expect(initial.sheet("sheet-1").rowHeights).toEqual({});
  expect((await runtime.restore(edited.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().sheet("sheet-1")).toEqual(initial.sheet("sheet-1"));
  expect(captured.sheet("sheet-1")).toEqual(details);
  expect((await runtime.restore(edited.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().sheet("sheet-1")).toEqual(details);
});

it("reads committed filter visibility separately from manual row hiding", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 5}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "8"},
  ]});
  await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "row", writes: [{index: 2, hidden: true}]});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: "sheet-1", filterId: "amounts"},
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true,
    criteria: {0: {type: "greaterThan", value: 5}}});
  const captured = runtime.snapshot();
  expect(captured.sheet("sheet-1")).toMatchObject({filteredRows: {1: true}, hiddenRows: {2: true},
    filters: {amounts: {hasHeaders: true, criteria: {0: {type: "greaterThan", value: 5}}}}});
  await commit(runtime, {kind: "filter.remove", target: {kind: "range", sheetId: "sheet-1", filterId: "amounts"}});
  expect(runtime.snapshot().sheet("sheet-1")).toMatchObject({filteredRows: {}, hiddenRows: {2: true}, filters: {}});
  expect(captured.sheet("sheet-1").filteredRows).toEqual({1: true});
});

it("captures owned settings, colors, names and table definitions independently of subsequent commands", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 5}, () => {});
  await commit(runtime, {kind: "workbook.batch", commands: [
    {kind: "workbook.setSettings", settings: {locale: "fr-FR"}},
    {kind: "workbook.rememberColor", color: "#ff0000"},
    {kind: "name.setRange", name: "Amount", sheetId: "sheet-1", start: {row: 1, col: 0}},
    {kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}},
  ]});
  const before = runtime.snapshot();
  expect(before.settings.locale).toBe("fr-FR");
  expect(before.customColors).toContain("#ff0000");
  expect(Object.values(before.namedRanges)).toHaveLength(1);
  expect(before.tables["table-1"].name).toBe("Sales");
  expect(Object.isFrozen(before.tables["table-1"].columns[0])).toBe(true);
  expect(Object.isFrozen(Object.values(before.namedRanges)[0].start)).toBe(true);
  expect(() => { (before.settings as {locale: string}).locale = "en-US"; }).toThrow();
  expect(() => { (before.tables["table-1"] as {name: string}).name = "Corrupted"; }).toThrow();
  await commit(runtime, {kind: "table.rename", tableId: "table-1", name: "Revenue"});
  expect(runtime.snapshot().tables["table-1"].name).toBe("Revenue");
  expect(before.tables["table-1"].name).toBe("Sales");
});
