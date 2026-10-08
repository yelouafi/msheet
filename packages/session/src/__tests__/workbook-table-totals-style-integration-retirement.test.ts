import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => { throw Error("Use current workbook"); });
vi.mock("../SpreadsheetSession", () => { throw Error("Use current session"); });
import { FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { createWorkbookSession, getWorkbookTableTotalReadModel, getWorkbookTableFilterHeadersReadModel } from "../runtime";

async function setup(text: string, endRow: number) {
  const session = createWorkbookSession({ formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS }, error => { throw error; });
  await session.pasteText(text);
  expect(await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: endRow, col: 1}, name: "SalesData"})).toMatchObject({status: "committed"});
  return session;
}

it("updates the original table totals through exact document history", async () => {
  const session = await setup("Status\tAmount\nOpen\t10\nClosed\t20", 2);
  try {
    const tableId = Object.keys(session.snapshot().workbook.tables)[0];
    const original = session.snapshot();
    expect(await session.execute({kind: "table.setTotalsVisible", tableId, visible: true})).toMatchObject({status: "committed"});
    const visible = session.snapshot();
    expect(visible.workbook.tables[tableId]).toMatchObject({showTotals: true, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}});
    expect(visible.workbook.cell("sheet-1", {row: 3, col: 0})?.input).toBe("Total");
    expect(visible.history.undoDepth).toBe(original.history.undoDepth + 1);
    await session.selectCell("sheet-1", {row: 3, col: 1});
    const command = getWorkbookTableTotalReadModel(session.snapshot())!.options.find(option => option.id === "sum")!.command;
    expect(command).toEqual({kind: "table.setColumnTotal", tableId, columnId: visible.workbook.tables[tableId].columns[1].id, total: {kind: "aggregate", function: "sum"}});
    expect(await session.execute(command)).toMatchObject({status: "committed"});
    const totaled = session.snapshot();
    expect(totaled.workbook.tables[tableId].columns[1].total).toEqual({function: "sum"});
    expect(totaled.workbook.cell("sheet-1", {row: 3, col: 1})).toMatchObject({input: "=SUBTOTAL(109,SalesData[Amount])", value: {kind: "number", value: 30}});
    expect(totaled.history.undoDepth).toBe(visible.history.undoDepth + 1);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(visible.workbook.document());
    expect(session.snapshot().workbook.tables[tableId].columns[1].total).toBeUndefined();
    expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 1})).toBeUndefined();
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(totaled.workbook.document());
    await session.undo();
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
    expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 0})).toBeUndefined();
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(visible.workbook.document());
  } finally { session.dispose(); }
});

it("updates the original table style options through exact document history", async () => {
  const session = await setup("Product\tAmount\nTea\t10", 1);
  try {
    const tableId = Object.keys(session.snapshot().workbook.tables)[0];
    const original = session.snapshot();
    const options = {showFilterButtons: false, bandedRows: false, firstColumn: true};
    expect(await session.execute({kind: "table.setStyle", tableId, options})).toMatchObject({status: "committed"});
    const styled = session.snapshot();
    expect(styled.workbook.tables[tableId].style).toMatchObject(options);
    expect(styled.history.undoDepth).toBe(original.history.undoDepth + 1);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
    expect(session.snapshot().workbook.tables[tableId].style).toMatchObject({showFilterButtons: true, bandedRows: true, firstColumn: false});
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(styled.workbook.document());
  } finally { session.dispose(); }
});

it("clears filters when hiding the original table header and restores them on undo", async () => {
  const session = await setup("Product\tAmount\nTea\t10\nCoffee\t20", 2);
  try {
    const tableId = Object.keys(session.snapshot().workbook.tables)[0];
    const target = {kind: "table" as const, sheetId: "sheet-1", tableId};
    const criteria = {0: {type: "equals" as const, value: "Tea"}};
    expect(await session.execute({kind: "filter.set", target, criteria})).toMatchObject({status: "committed"});
    const filtered = session.snapshot();
    const sortCommand = getWorkbookTableFilterHeadersReadModel(filtered)[0].sortOptions[0].command;
    expect(filtered.workbook.document().results.filteredRows["sheet-1"]).toEqual({2: true});
    expect(await session.execute({kind: "table.setStyle", tableId, options: {showHeaderRow: false, showFilterButtons: true}})).toMatchObject({status: "committed"});
    const hidden = session.snapshot();
    expect(hidden.workbook.tables[tableId].style).toMatchObject({showHeaderRow: false, showFilterButtons: false});
    expect(hidden.workbook.tables[tableId].filter).toBeUndefined();
    expect(hidden.workbook.document().results.filteredRows["sheet-1"]).toEqual({});
    expect(hidden.history.undoDepth).toBe(filtered.history.undoDepth + 1);
    expect(getWorkbookTableFilterHeadersReadModel(hidden)).toEqual([]);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    expect(session.snapshot().workbook.tables[tableId].style).toMatchObject({showHeaderRow: true, showFilterButtons: true});
    expect(session.snapshot().workbook.tables[tableId].filter?.criteria[0]).toEqual(criteria[0]);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(hidden.workbook.document());
    expect(await session.execute({kind: "filter.set", target, criteria})).toMatchObject({status: "rejected"});
    expect(session.snapshot().workbook.document()).toEqual(hidden.workbook.document());
    expect(await session.execute(sortCommand)).toMatchObject({status: "rejected"});
    expect(session.snapshot().workbook.document()).toEqual(hidden.workbook.document());
    expect(session.snapshot().history).toEqual(hidden.history);
  } finally { session.dispose(); }
});
