import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookRemoveDuplicatesReadModel} from "../workbook-remove-duplicates";

const sheetId = "sheet-1";
// A1:F9: a header row and 8 records, 3 of them exact duplicates (rows 4, 7 and 9 repeat rows 2, 3 and 5).
const data = [
  "Name\tQty\tCode\tRegion\tNote\tFlag",
  "Tea\t2\tA\tWest\tx\tTRUE",
  "Coffee\t3\tB\tEast\ty\tFALSE",
  "Tea\t2\tA\tWest\tx\tTRUE",
  "Milk\t1\tA\tNorth\tz\tTRUE",
  "Juice\t4\tC\tSouth\tw\tFALSE",
  "Coffee\t3\tB\tEast\ty\tFALSE",
  "Soda\t5\tB\tWest\tv\tTRUE",
  "Milk\t1\tA\tNorth\tz\tTRUE",
].join("\n");

async function sessionWithData() {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  await session.pasteText(data);
  return session;
}
const column = (session: ReturnType<typeof createWorkbookSession>, col: number) =>
  Array.from({length: 9}, (_, row) => session.snapshot().workbook.cell(sheetId, {row, col})?.input ?? "");

it("offers expanding a narrower selection to its current region, expanded by default with columns and headers from the region", async () => {
  const session = await sessionWithData();
  try {
    session.goTo("C2:C9");
    const model = getWorkbookRemoveDuplicatesReadModel(session.snapshot());
    expect(model).toMatchObject({expandToLabel: "A1:F9", sourceRangeLabel: "A1:F9", canApply: true,
      input: {expand: true, hasHeaders: true, columnIndexes: [0, 1, 2, 3, 4, 5]}});
    expect(model.columns.map(item => item.name)).toEqual(["Name", "Qty", "Code", "Region", "Note", "Flag"]);
    expect(model.command?.operation).toEqual({kind: "range.removeDuplicates", sheetId, hasHeaders: true, columnIndexes: [0, 1, 2, 3, 4, 5],
      range: {start: {row: 0, col: 0}, end: {row: 8, col: 5}}});
  } finally {session.dispose();}
});

it("expanding C2:C9 inside A1:F9 removes the same rows as deduping A1:F9 itself", async () => {
  const expanded = await sessionWithData(), direct = await sessionWithData();
  try {
    expanded.goTo("C2:C9");
    const outcome = await expanded.execute(getWorkbookRemoveDuplicatesReadModel(expanded.snapshot()).command!);
    expect(outcome).toMatchObject({status: "committed", duplicateRemovals: [{removedRowCount: 3, uniqueRowCount: 5}]});
    direct.goTo("A1:F9");
    expect(getWorkbookRemoveDuplicatesReadModel(direct.snapshot()).expandToLabel).toBeNull();
    await direct.execute(getWorkbookRemoveDuplicatesReadModel(direct.snapshot()).command!);
    const grid = (session: ReturnType<typeof createWorkbookSession>) => [0, 1, 2, 3, 4, 5, 6].map(col => column(session, col));
    expect(grid(expanded)).toEqual(grid(direct));
    expect(column(expanded, 0)).toEqual(["Name", "Tea", "Coffee", "Milk", "Juice", "Soda", "", "", ""]);
    expect(column(expanded, 3)).toEqual(["Region", "West", "East", "North", "South", "West", "", "", ""]);
  } finally {expanded.dispose(); direct.dispose();}
});

it("continuing with the selection resets columns and headers from the selected range", async () => {
  const session = await sessionWithData();
  try {
    session.goTo("C2:C9");
    const expandedInput = getWorkbookRemoveDuplicatesReadModel(session.snapshot()).input;
    expect(expandedInput.columnIndexes).toHaveLength(6);
    const model = getWorkbookRemoveDuplicatesReadModel(session.snapshot(), {expand: false});
    // C2:C9 holds only text (A, B, C): the all-text default keeps headers on, with one comparison column.
    expect(model).toMatchObject({expandToLabel: "A1:F9", sourceRangeLabel: "C2:C9", input: {expand: false, hasHeaders: true, columnIndexes: [0]}});
    expect(model.columns).toEqual([{columnIndex: 0, columnLabel: "C", name: "A"}]);
    // Stale comparison columns from the wider range are dropped rather than applied to the narrower one.
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot(), {expand: false, hasHeaders: false, columnIndexes: [0, 3, 5]}).command?.operation)
      .toEqual({kind: "range.removeDuplicates", sheetId, hasHeaders: false, columnIndexes: [0], range: {start: {row: 1, col: 2}, end: {row: 8, col: 2}}});
    const outcome = await session.execute(getWorkbookRemoveDuplicatesReadModel(session.snapshot(), {expand: false, hasHeaders: false}).command!);
    expect(outcome).toMatchObject({status: "committed", duplicateRemovals: [{removedRowCount: 5, uniqueRowCount: 3}]});
    expect(column(session, 2)).toEqual(["Code", "A", "B", "C", "", "", "", "", ""]);
    expect(column(session, 0)[8]).toBe("Milk");
  } finally {session.dispose();}
});

it("offers no expansion for a one-cell selection, a selection equal to its region, a table, or a selection with blank surroundings", async () => {
  const session = await sessionWithData();
  try {
    session.goTo("C2");
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot())).toMatchObject({expandToLabel: null, sourceRangeLabel: "A1:F9"});
    session.goTo("H2:H5");
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot())).toMatchObject({expandToLabel: null, sourceRangeLabel: "H2:H5", input: {expand: false}});
    await session.createTableFromReference("A1:F9", true); session.goTo("C2:C9");
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot())).toMatchObject({expandToLabel: null, hasHeadersLocked: true, sourceRangeLabel: "A1:F9",
      command: {operation: {kind: "table.removeDuplicates"}}});
  } finally {session.dispose();}
});
