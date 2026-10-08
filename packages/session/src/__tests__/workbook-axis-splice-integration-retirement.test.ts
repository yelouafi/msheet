import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
it("inserts the original whole row and expands the SUM reference and Input name with exact history", async () => {
 const s = create(); try {
  await s.pasteText("10\n20\n=SUM(A1:A2)");
  const named = await s.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Input", scope: {kind: "workbook"}, reference: "A1:A2"});
  if (!named.ok || !named.id) throw Error("Expected created name identity");
  await s.selectHeader(sheetId, {kind: "row", index: 1}); const before = s.snapshot();
  expect(await s.execute({kind: "session.spliceSelection", axis: "row", operation: "insertBefore"})).toMatchObject({status: "committed"});
  const after = s.snapshot(); expect([0,1,2,3].map(row => after.workbook.cell(sheetId, {row, col: 0})?.input)).toEqual(["10", undefined, "20", "=SUM(A1:A3)"]);
  expect(after.workbook.cell(sheetId, {row: 3, col: 0})?.value).toEqual({kind: "number", value: 30});
  expect(after.workbook.namedRanges[named.id]).toMatchObject({sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  expect(after.selection.ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 1, col: 9}}]); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 } finally {s.dispose();}
});
it("moves the original same-sheet Pivot source and report and rejects insertion through its result", async () => {
 const s = create(); try {
  await s.pasteText("Region\tSales\nNorth\t10\nSouth\t20");
  expect(await s.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 6, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "onSourceChange"}, definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
  expect(s.snapshot().workbook.cell(sheetId, {row: 6, col: 0})?.value).toBe("Region"); s.goTo("A1"); const before = s.snapshot();
  expect(await s.execute({kind: "session.spliceSelection", axis: "row", operation: "insertBefore"})).toMatchObject({status: "committed"});
  const after = s.snapshot(), document = after.workbook.document();
  expect(document.pivotTables["pivot-1"].anchor).toEqual({row: 7, col: 0});
  expect(document.pivotSources["pivot-source-1"]).toMatchObject({range: {start: {row: 1, col: 0}, end: {row: 3, col: 1}}});
  expect(after.workbook.cell(sheetId, {row: 7, col: 0})?.value).toBe("Region"); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  s.goTo("A9"); const rejected = s.snapshot();
  expect(await s.execute({kind: "session.spliceSelection", axis: "row", operation: "insertBefore"})).toMatchObject({status: "rejected"});
  expect(s.snapshot().workbook).toBe(rejected.workbook); expect(s.snapshot().history).toEqual(rejected.history); expect(s.snapshot().selection).toEqual(rejected.selection);
  expect(s.snapshot().workbook.cell(sheetId, {row: 8, col: 0})?.value).toBe("North");
 } finally {s.dispose();}
});
it("keeps the original manual and filter-hidden axes aligned through row and column splices", async () => {
 const s = create(); try {
  await s.pasteText("Status\nkeep\nkeep\nkeep\nkeep\nhide");
  await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 5, col: 0}}, hasHeaders: false, criteria: {0: {type: "notEquals", value: "hide"}}});
  await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 3, hidden: true}]});
  await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 4, hidden: true}]});
  const before = s.snapshot(); expect(before.workbook.sheet(sheetId).filteredRows).toEqual({5: true});
  await s.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1});
  await s.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 2, count: 1});
  const inserted = s.snapshot(); expect(inserted.workbook.sheet(sheetId)).toMatchObject({hiddenRows: {4: true}, filteredRows: {6: true}, hiddenColumns: {5: true}});
  await s.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 0, count: 2});
  await s.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 2});
  const deleted = s.snapshot(); expect(deleted.workbook.sheet(sheetId)).toMatchObject({hiddenRows: {2: true}, filteredRows: {4: true}, hiddenColumns: {3: true}});
  expect(deleted.history.undoDepth).toBe(before.history.undoDepth + 4);
  await s.undo(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(inserted.workbook.document());
  await s.undo(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  for (let i=0;i<4;i++) await s.redo(); expect(s.snapshot().workbook.document()).toEqual(deleted.workbook.document());
 } finally {s.dispose();}
});
