import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookRemoveDuplicatesReadModel} from "../runtime";
async function setup(sort: boolean) {
  const s = createWorkbookSession({}, error => {throw error;});
  await s.pasteText(sort ? "Region\tProduct\tQty\nWest\tTea\t1\nEast\tPear\t2\nEast\tBanana\t5" : "Product\tQty\nTea\t2\nCoffee\t3\nTea\t2");
  await s.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: sort ? 2 : 1}, name: "SalesData"});
  s.goTo(sort ? "A1:C4" : "A1:B4");
  return s;
}
function sortCommand(s: ReturnType<typeof createWorkbookSession>, mode: "multiple" | "column" | "color" = "multiple") {
  const table = s.snapshot().workbook.tables["table-1"];
  if (mode === "column") return {kind: "session.sortTableColumn" as const, tableId: table.id, columnId: table.columns[0].id, order: "asc" as const};
  if (mode === "color") return {kind: "session.sortTableColumnByColor" as const, tableId: table.id, columnId: table.columns[0].id, target: "bgColor" as const};
  return {kind: "session.sortTableColumns" as const, tableId: table.id, keys: [
    {columnId: table.columns[0].id, order: "asc" as const},
    {columnId: table.columns[2].id, order: "desc" as const},
  ]};
}
it.each([false, true])("preserves original table cleanup/sort outcomes and exact history (sort=%s)", async sort => {
  const s = await setup(sort);
  try {
    s.copySelection(); const before = s.snapshot(), outlines: boolean[] = [];
    const off = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) outlines.push(snapshot.clipboardOverlayVisible);});
    const outcome = await s.execute(sort ? sortCommand(s) : getWorkbookRemoveDuplicatesReadModel(before).command!);
    off(); expect(outcome.status).toBe("committed"); const after = s.snapshot();
    if (sort) {
      expect([1, 2, 3].map(row => after.workbook.cell("sheet-1", {row, col: 1})?.input)).toEqual(["Banana", "Pear", "Tea"]);
      expect(after.workbook.tables["table-1"].filter?.sort).toEqual({kind: "value", col: 0, order: "asc"});
      expect(after.selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 3, col: 2}}]);
    } else {
      expect(outcome.duplicateRemovals?.[0]).toMatchObject({removedRowCount: 1, uniqueRowCount: 2});
      expect(after.workbook.tables["table-1"].range).toEqual({start: {row: 0, col: 0}, end: {row: 2, col: 1}});
      expect(after.workbook.cell("sheet-1", {row: 2, col: 0})?.input).toBe("Coffee");
      expect(after.workbook.cell("sheet-1", {row: 3, col: 0})).toBeUndefined();
      expect(after.selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 2, col: 1}}]);
    }
    expect(outlines).toEqual([false]); expect(after.clipboard).toBe(sort ? before.clipboard : null);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().selection).toEqual(after.selection);
  } finally {s.dispose();}
});
it.each(["multiple", "column", "color"] as const)("preserves newer copies during %s sorting and commit publication", async mode => {
  const s = await setup(true);
  try {
    s.copySelection(); const pending = s.execute(sortCommand(s, mode)); s.copySelection(); const newer = s.snapshot().clipboard;
    expect(await pending).toMatchObject({status: "committed"}); expect(s.snapshot().clipboard).toBe(newer); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
    await s.undo(); const before = s.snapshot(); let copied = false;
    const off = s.subscribe(snapshot => {if (!copied && snapshot.workbook !== before.workbook) {copied = true; s.copySelection();}});
    expect(await s.execute(sortCommand(s, mode))).toMatchObject({status: "committed"}); off();
    expect(copied).toBe(true); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  } finally {s.dispose();}
});
it("preserves clipboard and history when semantic sorting rejects or is unchanged", async () => {
  const s = await setup(true);
  try {
    await s.execute(sortCommand(s)); s.copySelection(); const before = s.snapshot();
    expect(await s.execute(sortCommand(s))).toMatchObject({status: "unchanged"});
    expect(await s.execute({kind: "session.sortTableColumns", tableId: "table-1", keys: [{columnId: "missing", order: "asc"}]})).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  } finally {s.dispose();}
});

it.each(["column", "color"] as const)("dismisses the submitted copy outline atomically during %s sort", async mode => {
  const s = await setup(true);
  try {
    s.copySelection(); const before = s.snapshot(), outlines: boolean[] = [];
    const off = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) outlines.push(snapshot.clipboardOverlayVisible);});
    expect(await s.execute(sortCommand(s, mode))).toMatchObject({status: "committed"}); off();
    expect(outlines).toEqual([false]); expect(s.snapshot().clipboard).toBe(before.clipboard);
  } finally {s.dispose();}
});
