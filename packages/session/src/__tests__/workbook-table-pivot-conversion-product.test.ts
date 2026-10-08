import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookToolbarTableReadModel} from "../runtime";

async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 12}, error => {throw error;});
  try {
    expect(await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]})).toMatchObject({status: "committed"});
    expect(await session.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 1, col: 0}})).toMatchObject({status: "committed"});
    expect(await session.execute({kind: "sheet.create", name: "Report"})).toMatchObject({status: "committed"});
    const table = Object.values(session.snapshot().workbook.tables)[0];
    expect(await session.execute({kind: "pivot.create", name: "Totals", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "table", tableId: table.id, refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: table.columns[0].id, summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
    expect(await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]})).toMatchObject({status: "committed"});
    session.activateSheet("sheet-1"); session.goTo("A1");
    return {session, table};
  } catch (error) {session.dispose(); throw error;}
}

it("rejects source retirement while a Pivot depends on it without changing the workbook or history", async () => {
  const {session, table} = await fixture();
  try {
    const before = session.snapshot();
    for (const command of [
      {kind: "table.delete", tableIds: [table.id]},
      {kind: "sheet.delete", sheetId: "sheet-1"},
      {kind: "pivot.deleteSources", sourceIds: Object.keys(before.workbook.document().pivotSources)},
    ] as const) {
      expect(await session.execute(command)).toMatchObject({status: "rejected"});
      expect(session.snapshot().workbook).toBe(before.workbook);
      expect(session.snapshot().history).toEqual(before.history);
    }
  } finally {session.dispose();}
});

it("converts a Pivot-backed table through the toolbar, retaining manual results and exact history", async () => {
  const {session, table} = await fixture();
  try {
    const before = session.snapshot();
    const command = getWorkbookToolbarTableReadModel(before).convertToRangeCommand;
    expect(command).not.toBeNull();
    expect(await session.execute(command!)).toMatchObject({status: "committed"});
    const after = session.snapshot(), document = after.workbook.document();
    expect(document.tables[table.id]).toBeUndefined();
    expect(Object.values(document.pivotSources)[0]).toMatchObject({kind: "region"});
    expect(after.workbook.cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
    expect(after.workbook.cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 99});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(document);
    expect(await session.execute({kind: "pivot.refresh", pivotIds: Object.keys(document.pivotTables)})).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 99});
  } finally {session.dispose();}
});
