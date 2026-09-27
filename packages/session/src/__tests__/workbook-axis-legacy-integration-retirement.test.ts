import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
it("hides the original row, selects the next visible row and shows its adjacent manual row with exact history", async () => {
 const s = create(); try {
  await s.selectHeader(sheetId, {kind: "row", index: 2}); const before = s.snapshot();
  expect(await s.execute({kind: "session.setSelectedAxisVisibility", axis: "row", operation: "hide"})).toMatchObject({status: "committed"});
  const hidden = s.snapshot(); expect(hidden.workbook.sheet(sheetId).hiddenRows).toEqual({2: true});
  expect(hidden.selection.ranges).toEqual([{start: {row: 3, col: 0}, end: {row: 3, col: 9}}]);
  expect(hidden.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(hidden.workbook.document()); expect(s.snapshot().selection).toEqual(hidden.selection);
  expect(await s.execute({kind: "session.setSelectedAxisVisibility", axis: "row", operation: "show"})).toMatchObject({status: "committed"});
  const shown = s.snapshot(); expect(shown.workbook.sheet(sheetId).hiddenRows).toEqual({}); expect(shown.selection).toEqual(hidden.selection);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(hidden.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(shown.workbook.document());
 } finally {s.dispose();}
});
it("keeps the original filter-hidden rows separate from manual visibility during navigation", async () => {
 const s = create(); try {
  await s.pasteText("Status\nkeep\nhide\nkeep\nhide");
  expect(await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 4, col: 0}}, criteria: {0: {type: "equals", value: "keep"}}})).toMatchObject({status: "committed"});
  expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true, 4: true}); expect(s.snapshot().workbook.sheet(sheetId).hiddenRows).toEqual({});
  await s.selectCell(sheetId, {row: 2, col: 0}); expect(s.snapshot().selection.activeCell).toEqual({row: 2, col: 0});
  s.navigate("down"); expect(s.snapshot().selection.activeCell).toEqual({row: 3, col: 0});
  s.navigate("up"); expect(s.snapshot().selection.activeCell).toEqual({row: 1, col: 0});
  s.navigate("down"); expect(s.snapshot().selection.activeCell).toEqual({row: 3, col: 0});
  await s.selectHeader(sheetId, {kind: "row", index: 3}); const before = s.snapshot();
  expect(await s.execute({kind: "session.setSelectedAxisVisibility", axis: "row", operation: "show"})).toMatchObject({status: "unchanged"});
  expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
  expect(await s.execute({kind: "filter.remove", target: {kind: "range", sheetId}})).toMatchObject({status: "committed"});
  const after = s.snapshot(); expect(after.workbook.sheet(sheetId).filteredRows).toEqual({}); expect(after.workbook.sheet(sheetId).hiddenRows).toEqual({});
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 } finally {s.dispose();}
});
it("pastes the original explicit and default column widths without replacing cells", async () => {
 const s = create(); try {
  await s.pasteText("A\tB"); await s.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 140}]});
  s.goTo("A1:B1"); s.copySelection();
  await s.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 3, size: 80}, {index: 4, size: 160}]}); s.goTo("D5");
  const before = s.snapshot(); expect(await s.pasteSpecial({mode: "column-width", operation: "none", transpose: false, skipBlanks: false})).toMatchObject({status: "committed"});
  const after = s.snapshot(); expect(after.workbook.sheet(sheetId).columnWidths[3]).toBe(140); expect(after.workbook.sheet(sheetId).columnWidths[4]).toBeUndefined();
  expect(after.workbook.cell(sheetId, {row: 4, col: 3})).toBeUndefined(); expect(after.workbook.document().sheets[sheetId].cells).toEqual(before.workbook.document().sheets[sheetId].cells);
  expect(after.selection.ranges).toEqual([{start: {row: 4, col: 3}, end: {row: 4, col: 4}}]); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().workbook.sheet(sheetId).columnWidths).toMatchObject({3: 80, 4: 160});
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 } finally {s.dispose();}
});
