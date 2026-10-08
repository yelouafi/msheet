import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookTableFilterHeadersReadModel, getWorkbookFilterMenuReadModel, getWorkbookToolbarFilterReadModel} from "../runtime";
async function setup(sort: boolean) {
  const s = createWorkbookSession({}, error => {throw error;});
  await s.pasteText(sort ? "Status\tAmount\nPending\t30\nOpen\t10\nClosed\t20" : "Status\tAmount\nOpen\t10\nClosed\t20\nOpen\t30");
  await s.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  return s;
}
it("serves the original table header/menu models and keeps criteria scoped to the table", async () => {
  const s = await setup(false);
  try {
    const before = s.snapshot(), headers = getWorkbookTableFilterHeadersReadModel(before);
    expect(before.workbook.tables["table-1"].range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 1}});
    expect(headers.map(header => ({col: header.cell.col, label: header.label, filtered: header.filtered, sorted: !!header.sort}))).toEqual([
      {col: 0, label: "Status", filtered: false, sorted: false}, {col: 1, label: "Amount", filtered: false, sorted: false},
    ]);
    const header = headers[0]; expect(header.target).toEqual({kind: "table", tableId: "table-1", columnId: before.workbook.tables["table-1"].columns[0].id});
    expect(await s.execute({...header.clearCommand, criterion: {type: "equals", value: "Open"}})).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.tables["table-1"].filter?.criteria[0]).toEqual({type: "equals", value: "Open"});
    expect(after.workbook.sheet("sheet-1").filteredRows).toEqual({2: true});
    expect(after.workbook.sheet("sheet-1").filters).toEqual({});
    expect(getWorkbookToolbarFilterReadModel(after).canClearFilters).toBe(false);
    const menu = getWorkbookFilterMenuReadModel(after, header.target);
    expect(menu).toMatchObject({status: "available", header: {target: header.target, criterion: {type: "equals", value: "Open"}}});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    await s.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}});
    expect(getWorkbookTableFilterHeadersReadModel(s.snapshot())).toEqual([]);
    expect(getWorkbookFilterMenuReadModel(s.snapshot(), header.target)).toEqual({status: "unavailable"});
  } finally {s.dispose();}
});
it("sorts the original table filter target and restores rows and sort metadata with exact history", async () => {
  const s = await setup(true);
  try {
    const before = s.snapshot(), header = getWorkbookTableFilterHeadersReadModel(before)[0];
    expect(await s.execute(header.sortOptions[0].command)).toMatchObject({status: "committed"});
    const after = s.snapshot(), sort = {kind: "value", col: 0, order: "asc"};
    expect([1, 2, 3].map(row => after.workbook.cell("sheet-1", {row, col: 0})?.input)).toEqual(["Closed", "Open", "Pending"]);
    expect(after.workbook.tables["table-1"].filter?.sort).toEqual(sort);
    expect(getWorkbookTableFilterHeadersReadModel(after)[0]).toMatchObject({cell: {col: 0}, sort});
    expect(getWorkbookFilterMenuReadModel(after, header.target)).toMatchObject({status: "available", header: {sort}});
    expect(after.workbook.sheet("sheet-1").filters).toEqual({}); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect([1, 2, 3].map(row => s.snapshot().workbook.cell("sheet-1", {row, col: 0})?.input)).toEqual(["Pending", "Open", "Closed"]);
    expect(s.snapshot().workbook.tables["table-1"].filter?.sort).toBeUndefined();
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
