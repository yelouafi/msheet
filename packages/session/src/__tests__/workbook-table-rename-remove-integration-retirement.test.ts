import { expect, it, vi } from "vitest";

vi.mock("@msheet/workbook", () => { throw Error("Use current workbook"); });
vi.mock("../SpreadsheetSession", () => { throw Error("Use current session"); });

import { createWorkbookSession } from "../runtime";

it("renames and removes the original filtered table with exact history", async () => {
  const session = createWorkbookSession({}, error => { throw error; });
  try {
    const sheetId = "sheet-1";
    await session.pasteText("Status\tAmount\nOpen\t10\nClosed\t20");
    expect(await session.execute({
      kind: "table.create", sheetId,
      start: { row: 0, col: 0 }, end: { row: 2, col: 1 }, name: "SalesData",
    })).toMatchObject({ status: "committed" });
    const tableId = Object.keys(session.snapshot().workbook.tables)[0];
    const before = session.snapshot();

    expect(await session.execute({ kind: "table.rename", tableId, name: "A1" }))
      .toMatchObject({ status: "rejected" });
    expect(session.snapshot().history).toEqual(before.history);
    expect(await session.execute({ kind: "table.rename", tableId, name: "Q1Sales" }))
      .toMatchObject({ status: "committed" });
    const renamed = session.snapshot();
    expect(renamed.workbook.tables[tableId].name).toBe("Q1Sales");
    expect(renamed.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().workbook.tables[tableId].name).toBe("SalesData");
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(renamed.workbook.document());

    expect(await session.execute({
      kind: "filter.set", target: { kind: "table", sheetId, tableId },
      criteria: { 0: { type: "equals", value: "Open" } },
    })).toMatchObject({ status: "committed" });
    const filtered = session.snapshot();
    expect(filtered.workbook.document().results.filteredRows[sheetId]).toEqual({ 2: true });
    expect(await session.execute({ kind: "table.delete", tableIds: [tableId] }))
      .toMatchObject({ status: "committed" });
    const removed = session.snapshot();
    expect(removed.workbook.tables[tableId]).toBeUndefined();
    expect(removed.workbook.document().results.filteredRows[sheetId]).toEqual({});
    expect(removed.history.undoDepth).toBe(filtered.history.undoDepth + 1);
    expect(removed.workbook.cell(sheetId, { row: 1, col: 0 })?.input).toBe("Open");
    expect(removed.workbook.cell(sheetId, { row: 2, col: 0 })?.input).toBe("Closed");
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    expect(session.snapshot().workbook.tables[tableId].filter?.criteria[0])
      .toEqual({ type: "equals", value: "Open" });
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(removed.workbook.document());
  } finally {
    session.dispose();
  }
});
