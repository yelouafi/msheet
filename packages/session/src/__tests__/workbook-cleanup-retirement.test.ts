import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Cleanup contracts must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Cleanup contracts must use the current session");});
import {createWorkbookSession, type WorkbookSession} from "../runtime";
import {getWorkbookTrimWhitespaceReadModel as trim} from "../workbook-trim-whitespace";
import {getWorkbookRemoveDuplicatesReadModel as duplicates} from "../workbook-remove-duplicates";
const sheetId = "sheet-1", sessions: WorkbookSession[] = [];
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
function setup(rows = 20, cols = 10) {const s = createWorkbookSession({rows, cols}, error => {throw error;}); sessions.push(s); return s;}
afterEach(() => {for (const s of sessions.splice(0)) s.dispose();});
function select(s: WorkbookSession, ranges: ReturnType<typeof range>[]) {s.select(sheetId, {activeCell: ranges[0].start, ranges});}
const cell = (s: WorkbookSession, row: number, col = 0) => s.snapshot().workbook.cell(sheetId, {row, col});
async function write(s: WorkbookSession, rows: string[][]) {expect((await s.execute({kind: "cells.write", sheetId,
  writes: rows.flatMap((values, row) => values.map((input, col) => ({row, col, input})))})).status).toBe("committed");}
async function restore(s: WorkbookSession, before: ReturnType<WorkbookSession["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  expect((await s.undo())?.status).toBe("committed"); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect((await s.redo())?.status).toBe("committed"); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it("coalesces five selected cells, trims four and preserves selection through one history entry", async () => {
  const s = setup(); await write(s, [["  North  ", " South "], ["  Tea   leaves ", "clean", " Mint "]]);
  select(s, [range(0, 0, 1, 1), range(1, 1, 1, 2)]); const before = s.snapshot(), model = trim(before);
  expect(model).toMatchObject({enabled: true, errorCode: null, selectedCellCount: 5});
  expect((await s.execute(model.command!)).status).toBe("committed");
  expect([cell(s, 0)?.input, cell(s, 0, 1)?.input, cell(s, 1)?.input, cell(s, 1, 1)?.input, cell(s, 1, 2)?.input]).toEqual(["North", "South", "Tea leaves", "clean", "Mint"]);
  expect(s.snapshot().selection).toEqual(before.selection); await restore(s, before);
  const clean = s.snapshot(); expect((await s.execute(trim(clean).command!)).status).toBe("unchanged"); expect(s.snapshot().history).toEqual(clean.history);
});
it("dispatches the captured whitespace descriptor from the current cell context menu", async () => {
  const s = setup(); await write(s, [["  Rabat   Sale  "]]);
  const menu = await s.prepareContextMenu(sheetId, {kind: "cell", row: 0, col: 0});
  if (menu.status !== "ready") throw Error("Expected context menu");
  const item = menu.readModel.sections.flatMap(section => section.items).find(item => item.id === "trimWhitespace")!;
  expect(item.enabled).toBe(true); expect(item.command).toEqual(trim(s.snapshot()).command);
  expect((await s.execute(item.command!)).status).toBe("committed"); expect(cell(s, 0)?.input).toBe("Rabat Sale");
});
it("rejects whitespace validation atomically without history or partial writes", async () => {
  const s = setup(); await write(s, [[" x ", " y "]]);
  expect((await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 1)], allowBlank: false, invalidBehavior: "reject",
    condition: {kind: "number", mode: "textLength", operator: "equal", operand: {kind: "literal", value: 3}}}})).status).toBe("committed");
  select(s, [range(0, 0, 0, 1)]); const before = s.snapshot(); expect((await s.execute(trim(before).command!)).status).toBe("rejected");
  expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
  expect([cell(s, 0)?.input, cell(s, 0, 1)?.input]).toEqual([" x ", " y "]);
});
it("compacts selected comparison columns with rewritten formulas and unchanged outside cells", async () => {
  const s = setup(); await write(s, [["Product", "Qty", "Total"], ["Tea", "2", "=B2*10"], ["Coffee", "3", "=B3*10"], ["tea", "2", "=B4*100"], ["Mint", "4", "=B5*2", "", "outside"]]);
  select(s, [range(0, 0, 4, 2)]);
  expect(duplicates(s.snapshot())).toMatchObject({enabled: true, canApply: true, errorCode: null, sourceRangeLabel: "A1:C5", hasHeadersLocked: false,
    columns: [{columnIndex: 0, columnLabel: "A", name: "Product"}, {columnIndex: 1, columnLabel: "B", name: "Qty"}, {columnIndex: 2, columnLabel: "C", name: "Total"}], input: {columnIndexes: [0, 1, 2], hasHeaders: true}});
  const before = s.snapshot(), result = await s.execute(duplicates(before, {columnIndexes: [0, 1], hasHeaders: true}).command!);
  expect(result).toMatchObject({status: "committed", duplicateRemovals: [{removedRowCount: 1, uniqueRowCount: 3}]});
  expect(s.snapshot().selection.ranges).toEqual([range(0, 0, 3, 2)]);
  expect(cell(s, 3)?.input).toBe("Mint"); expect(cell(s, 3, 2)).toMatchObject({input: "=B4*2", value: {kind: "number", value: 8}});
  expect(cell(s, 4)).toBeUndefined(); expect(cell(s, 4, 4)?.input).toBe("outside"); await restore(s, before);
});
it("supports headerless duplicate removal using only the chosen comparison column", async () => {
  const s = setup(); await write(s, [["Tea", "2"], ["Tea", "9"], ["Coffee", "3"]]); select(s, [range(0, 0, 2, 1)]);
  const model = duplicates(s.snapshot(), {hasHeaders: false, columnIndexes: [0]});
  expect(model.columns).toEqual([{columnIndex: 0, columnLabel: "A", name: null}, {columnIndex: 1, columnLabel: "B", name: null}]);
  expect(await s.execute(model.command!)).toMatchObject({status: "committed", duplicateRemovals: [{removedRowCount: 1, uniqueRowCount: 2}]});
  expect([cell(s, 0, 1)?.input, cell(s, 1)?.input, cell(s, 1, 1)?.input]).toEqual(["2", "Coffee", "3"]);
});
it("rejects a captured duplicate-removal command after its table grows beyond the source limit", async () => {
  const s = setup(501, 200); await write(s, [["duplicate"], ["duplicate"]]);
  expect(await s.createTableFromReference("A1:GR2", false)).toEqual({ok: true}); s.goTo("A1");
  const command = duplicates(s.snapshot(), {hasHeaders: false, columnIndexes: [0]}).command!;
  expect((await s.execute({kind: "table.resizeRows", tableId: "table-1", bodyRows: 501, newRowsPolicy: "preserve", totalsContentPolicy: "reject"})).status).toBe("committed");
  expect(duplicates(s.snapshot())).toMatchObject({enabled: false, errorCode: "sourceTooLarge", command: null});
  const before = s.snapshot(); expect(await s.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
  expect(s.snapshot().workbook.tables["table-1"].range.end).toEqual({row: 500, col: 199}); expect(cell(s, 1)?.input).toBe("duplicate");
  expect(await s.execute({...command, expectedRevision: before.workbook.revision})).toMatchObject({status: "rejected", code: "sourceTooLarge"});
  expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
});
it("uses bounded current-region discovery and rejects merged or fragmented duplicate sources", async () => {
  const s = setup(); await write(s, [["Name"], ["Tea"], ["Tea"]]); s.goTo("A2");
  const before = s.snapshot(), bounded = vi.fn(before.workbook.currentRegionWithinCellLimit);
  expect(duplicates({...before, workbook: {...before.workbook, currentRegionWithinCellLimit: bounded}}).sourceRangeLabel).toBe("A1:A3");
  expect(bounded).toHaveBeenCalledWith(sheetId, {row: 1, col: 0}, 100_000);
  expect((await s.execute({kind: "cells.merge", sheetId, range: range(1, 0, 1, 1), mode: "all", coveredContent: "reject"})).status).toBe("committed");
  select(s, [range(0, 0, 2, 1)]); expect(duplicates(s.snapshot())).toMatchObject({enabled: false, errorCode: "structuredRange"});
  await s.undo(); select(s, [range(0, 0, 2, 1), range(5, 5)]); expect(duplicates(s.snapshot())).toMatchObject({enabled: false, errorCode: "invalidSelection"});
});
it("bounds cleanup selections and rejects missing comparison columns or header-only data", async () => {
  const large = setup(1_001, 101); select(large, [range(0, 0, 1_000, 100)]);
  expect(trim(large.snapshot())).toMatchObject({enabled: false, errorCode: "sourceTooLarge", command: null});
  expect(duplicates(large.snapshot())).toMatchObject({enabled: false, errorCode: "sourceTooLarge", command: null});
  const s = setup(); await write(s, [["Header"], ["Tea"]]); select(s, [range(0, 0, 1, 0)]);
  expect(duplicates(s.snapshot(), {hasHeaders: true, columnIndexes: []})).toMatchObject({canApply: false, command: null, errorCode: "noColumns"});
  expect(duplicates(s.snapshot(), {hasHeaders: true, columnIndexes: [0]}).errorCode).toBeNull();
  s.beginEdit("draft"); expect(trim(s.snapshot())).toMatchObject({enabled: false, command: null, errorCode: "editing"}); s.cancelEdit();
  await s.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: ""}]}); s.goTo("A1");
  expect(duplicates(s.snapshot(), {hasHeaders: true, columnIndexes: [0]})).toMatchObject({canApply: false, command: null, errorCode: "noDataRows"});
});
