import {expect, it} from "vitest";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";
import {getWorkbookDataValidationListSuggestion} from "../workbook-data-validation-list-suggestion";
import {getWorkbookContextMenuReadModel} from "../workbook-context-menu";

const range = (startRow: number, startCol: number, endRow: number, endCol: number) =>
  ({start: {row: startRow, col: startCol}, end: {row: endRow, col: endCol}});
const select = (session: WorkbookSession, sheetId: string, value: ReturnType<typeof range>) =>
  session.select(sheetId, {activeCell: value.start, ranges: [value]});
const rules = (session: WorkbookSession, sheetId = "sheet-1") => session.snapshot().workbook.sheet(sheetId).dataValidationRules ?? [];
const insertRows = (session: WorkbookSession, index: number, count = 1) =>
  session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index, count});

it("rejects a save on a revision other than the one the draft was edited on and keeps the workbook unchanged", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  select(session, "sheet-1", range(1, 1, 4, 1));
  const editor = createWorkbookDataValidationEditor(session);
  const edited = editor.read()!.revision;
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 5, input: "x"}]})).status).toBe("committed");
  const before = session.snapshot();
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, edited)).toEqual({ok: false, code: "staleRevision"});
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  expect(editor.read()!.selectionRangeText).toBe("B2:B5");
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  expect(rules(session).map(rule => rule.ranges)).toEqual([[range(1, 1, 4, 1)]]);
  session.dispose();
});

it("follows the captured target through a row inserted while the draft is dirty and saves there after the rejection", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  select(session, "sheet-1", range(1, 1, 4, 1));
  const editor = createWorkbookDataValidationEditor(session);
  const edited = editor.read()!.revision;
  select(session, "sheet-1", range(9, 4, 9, 4));
  expect((await insertRows(session, 0, 2)).status).toBe("committed");
  expect(editor.read()).toMatchObject({selectionRangeText: "B4:B7", targetSheetId: "sheet-1"});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: {kind: "literal", values: ["a", "b"]}}, edited))
    .toEqual({ok: false, code: "staleRevision"});
  expect(rules(session)).toHaveLength(0);
  expect(await editor.dispatchCommand({kind: "applyListRule", source: {kind: "literal", values: ["a", "b"]}}, editor.read()!.revision))
    .toEqual({ok: true, changed: true});
  expect(rules(session).map(rule => rule.ranges)).toEqual([[range(3, 1, 6, 1)]]);
  // A row inserted inside the target stretches it.
  expect((await insertRows(session, 5)).status).toBe("committed");
  expect(editor.read()!.selectionRangeText).toBe("B4:B8");
  session.dispose();
});

it("restores the target through undo and redo while the draft is dirty", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  select(session, "sheet-1", range(1, 1, 4, 1));
  const editor = createWorkbookDataValidationEditor(session);
  expect((await insertRows(session, 0)).status).toBe("committed");
  const inserted = editor.read()!.revision;
  expect(editor.read()!.selectionRangeText).toBe("B3:B6");
  await session.undo();
  expect(editor.read()!.selectionRangeText).toBe("B2:B5");
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, inserted)).toEqual({ok: false, code: "staleRevision"});
  expect(rules(session)).toHaveLength(0);
  await session.redo();
  expect(editor.read()!.selectionRangeText).toBe("B3:B6");
  await session.undo();
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  expect(rules(session).map(rule => rule.ranges)).toEqual([[range(1, 1, 4, 1)]]);
  session.dispose();
});

it("loses the target with its sheet and finds it again when the deletion is undone", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.createSheet("Second");
  select(session, "sheet-2", range(1, 1, 4, 1));
  const editor = createWorkbookDataValidationEditor(session);
  expect(editor.sheetId).toBe("sheet-2");
  expect((await session.execute({kind: "sheet.delete", sheetId: "sheet-2"})).status).toBe("committed");
  expect(editor.read()).toMatchObject({targetLost: true, selectionRangeText: "#REF!", targetSheetId: "sheet-2", rules: [], clearAvailable: false});
  expect(editor.sheetId).toBe("sheet-2");
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, session.snapshot().workbook.revision)).toEqual({ok: false, code: "targetLost"});
  await session.undo();
  expect(editor.read()).toMatchObject({targetLost: false, targetSheetId: "sheet-2", targetSheetName: "Second", selectionRangeText: "B2:B5"});
  session.dispose();
});

it("saves only to the captured target, whatever the grid selection, and keeps other coverage of an existing rule", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect((await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [range(0, 1, 9, 1)],
    condition: {kind: "list", source: {kind: "literal", values: ["x"]}}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  select(session, "sheet-1", range(1, 1, 4, 1));
  const editor = createWorkbookDataValidationEditor(session);
  select(session, "sheet-1", range(0, 3, 2, 3));
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule", ranges: [range(0, 3, 2, 3)]}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  const kind = (row: number, col: number) => session.snapshot().workbook.dataValidation("sheet-1", {row, col})?.rule.condition.kind ?? null;
  expect([kind(0, 1), kind(1, 1), kind(4, 1), kind(5, 1), kind(9, 1), kind(0, 3), kind(2, 3)]).toEqual(["list", "boolean", "boolean", "list", "list", null, null]);
  // "Any value" clears the target only.
  expect(await editor.dispatchCommand({kind: "clearSelectedRules"}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  expect([kind(0, 1), kind(1, 1), kind(4, 1), kind(5, 1)]).toEqual(["list", null, null, "list"]);
  session.dispose();
});

it("re-captures the target from the current selection, on another sheet too", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  select(session, "sheet-1", range(1, 1, 4, 1));
  const editor = createWorkbookDataValidationEditor(session);
  select(session, "sheet-1", range(0, 3, 2, 3));
  expect(editor.read()!.selectionRangeText).toBe("B2:B5");
  expect(editor.recapture()).toBe(true);
  expect(editor.read()!.selectionRangeText).toBe("D1:D3");
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  expect(rules(session).map(rule => rule.ranges)).toEqual([[range(0, 3, 2, 3)]]);
  await session.createSheet("Second");
  select(session, "sheet-2", range(5, 0, 5, 2));
  expect(editor.recapture()).toBe(true);
  expect(editor.read()).toMatchObject({targetSheetId: "sheet-2", selectionRangeText: "A6:C6"});
  expect(editor.sheetId).toBe("sheet-2");
  select(session, "sheet-2", range(0, 0, 0, 0));
  session.beginEdit();
  expect(session.snapshot().editing).not.toBeNull();
  expect(editor.recapture()).toBe(false);
  expect(editor.read()!.selectionRangeText).toBe("A6:C6");
  session.dispose();
});

it("suggests the nearest column outside the target's data region, never one inside it", async () => {
  const session = createWorkbookSession({rows: 600, cols: 12}, () => {});
  const write = (cells: [number, number, string][]) => session.execute({kind: "cells.write", sheetId: "sheet-1",
    writes: cells.map(([row, col, input]) => ({row, col, input}))});
  const suggest = (target: ReturnType<typeof range>) => getWorkbookDataValidationListSuggestion(session.snapshot().workbook, "sheet-1", [target]);
  expect(suggest(range(1, 2, 4, 2))).toBeNull();
  // A table A1:C5 whose Status column C is the target; the list sits in F2:F4 past a blank column, a lone note in H1.
  await write([[0, 0, "Id"], [0, 1, "Name"], [0, 2, "Status"], ...[1, 2, 3, 4].flatMap(row => [[row, 0, String(row)], [row, 1, `n${row}`]] as [number, number, string][]),
    [1, 5, "Open"], [2, 5, "Closed"], [3, 5, "Hold"], [0, 7, "note"]]);
  expect(suggest(range(1, 2, 4, 2))).toEqual({sheetId: "sheet-1", range: range(1, 5, 3, 5)});
  // At the same distance the left column wins; a single cell (H1) is not a list, the column's next run is.
  await write([[10, 9, "solo"], [20, 7, "L1"], [21, 7, "L2"], [20, 11, "R1"], [21, 11, "R2"]]);
  expect(suggest(range(20, 9, 21, 9))).toEqual({sheetId: "sheet-1", range: range(20, 7, 21, 7)});
  session.dispose();
});

it("searches only the first 500 rows of a column for the start of its list", async () => {
  const session = createWorkbookSession({rows: 600, cols: 6}, () => {});
  const suggest = () => getWorkbookDataValidationListSuggestion(session.snapshot().workbook, "sheet-1", [range(550, 2, 551, 2)]);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 500, col: 4, input: "late1"}, {row: 501, col: 4, input: "late2"}]});
  expect(suggest()).toBeNull();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 499, col: 4, input: "edge"}]});
  expect(suggest()).toEqual({sheetId: "sheet-1", range: range(499, 4, 501, 4)});
  session.dispose();
});

it("caps a suggested list at 500 items", async () => {
  const session = createWorkbookSession({rows: 700, cols: 6}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 600}, (_, index) => ({row: 10 + index, col: 4, input: `item ${index}`}))});
  const suggestion = getWorkbookDataValidationListSuggestion(session.snapshot().workbook, "sheet-1", [range(0, 2, 3, 2)]);
  expect(suggestion).toEqual({sheetId: "sheet-1", range: range(10, 4, 509, 4)});
  session.dispose();
});

it("leaves the header row out of a suggested list", async () => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  const suggest = (target: ReturnType<typeof range>) => getWorkbookDataValidationListSuggestion(session.snapshot().workbook, "sheet-1", [target]);
  // "Status" in C1 heads the target C2:C5; "Statuses" heads the list E1:E4.
  session.select("sheet-1", {activeCell: {row: 0, col: 2}, ranges: [range(0, 2, 0, 2)]});
  await session.pasteText("Status\t\tStatuses\n\t\tOpen\n\t\tClosed\n\t\tHold");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 4})?.input).toBe("Statuses");
  expect(suggest(range(1, 2, 4, 2))).toEqual({sheetId: "sheet-1", range: range(1, 4, 3, 4)});
  // Not under the header row, the list keeps its first cell.
  expect(suggest(range(5, 2, 8, 2))).toEqual({sheetId: "sheet-1", range: range(0, 4, 3, 4)});
  session.dispose();
});

it("leaves out the top row of the target's data region when that region has headers", async () => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  // The table A1:C6 has headers; the target C3:C6 is below its first data row; the list E1:E4 starts on the header row.
  await session.pasteText("Id\tName\tStatus\t\tStatuses\n1\tAda\t\t\tOpen\n2\tLin\t\t\tClosed\n3\tBo\t\t\tHold\n4\tCy\n5\tDi");
  expect(getWorkbookDataValidationListSuggestion(session.snapshot().workbook, "sheet-1", [range(2, 2, 5, 2)]))
    .toEqual({sheetId: "sheet-1", range: range(1, 4, 3, 4)});
  session.dispose();
});

it("offers data validation in the cell context menu as a panel effect, unavailable while editing", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const item = () => getWorkbookContextMenuReadModel(session.snapshot(), "cell").sections.flatMap(section => section.items)
    .filter(entry => entry.id === "dataValidation");
  expect(item()).toEqual([{id: "dataValidation", enabled: true, command: null, effect: {kind: "openDataValidationPanel"}}]);
  session.beginEdit();
  expect(item()).toEqual([{id: "dataValidation", enabled: false, command: null, effect: {kind: "openDataValidationPanel"}}]);
  session.dispose();
});
