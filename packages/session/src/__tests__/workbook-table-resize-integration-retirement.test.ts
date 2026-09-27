import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookTableResizeReadModel} from "../runtime";
async function setup() {
  const s = createWorkbookSession({}, error => {throw error;});
  await s.pasteText("Product\tAmount\tRegion\nTea\t10\tWest");
  await s.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 1, col: 1}, name: "SalesData"});
  s.goTo("A1:B2"); return s;
}
const command = (s: ReturnType<typeof createWorkbookSession>) => ({...getWorkbookTableResizeReadModel(s.snapshot())!.command, end: {row: 1, col: 2}});
it("resizes the original table with column labels, selection and exact history", async () => {
  const s = await setup();
  try {
    const before = s.snapshot(), selections: unknown[] = [];
    const off = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) selections.push(snapshot.selection);});
    expect(await s.execute(command(s))).toMatchObject({status: "committed"}); off();
    const after = s.snapshot(), range = {start: {row: 0, col: 0}, end: {row: 1, col: 2}};
    expect(after.workbook.tables["table-1"].range).toEqual(range);
    expect(after.workbook.tables["table-1"].columns.map(column => column.name)).toEqual(["Product", "Amount", "Region"]);
    expect(after.selection).toEqual({activeCell: range.start, ranges: [range]});
    expect(selections).toEqual([after.selection]);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().selection).toEqual(after.selection);
  } finally {s.dispose();}
});
it("preserves navigation made while resizing is queued or published", async () => {
  const s = await setup();
  try {
    const pending = s.execute(command(s)); s.goTo("F6");
    expect(await pending).toMatchObject({status: "committed"}); expect(s.snapshot().selection.activeCell).toEqual({row: 5, col: 5});
    await s.undo(); s.goTo("A1"); const before = s.snapshot(); let navigated = false;
    const off = s.subscribe(snapshot => {if (!navigated && snapshot.workbook !== before.workbook) {navigated = true; s.goTo("G7");}});
    expect(await s.execute(command(s))).toMatchObject({status: "committed"}); off();
    expect(navigated).toBe(true); expect(s.snapshot().selection.activeCell).toEqual({row: 6, col: 6});
  } finally {s.dispose();}
});
it("does not select a rejected resize target", async () => {
  const s = await setup();
  try {
    const before = s.snapshot();
    expect(await s.execute({...command(s), end: {row: -1, col: 2}})).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().selection).toEqual(before.selection); expect(s.snapshot().history).toEqual(before.history);
  } finally {s.dispose();}
});
