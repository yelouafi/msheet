import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, loadWorkbookSession} from "../runtime";

it.each(["Vault", "O'Brien Vault"])("rewrites calculated and custom-total formulas through sheet rename, history and growth: %s", async name => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const source = "sheet-1", archive = "sheet-2";
  try {
    expect((await session.createSheet("Archive")).status).toBe("committed");
    expect((await session.pasteText("10")).status).toBe("committed");
    session.activateSheet(source); session.goTo("C3");
    expect((await session.pasteText("Region\tSales\tDerived\nNorth\t10\nSouth\t20\nEast\t30")).status).toBe("committed");
    expect((await session.execute({kind: "table.create", sheetId: source, start: {row: 2, col: 2}, end: {row: 5, col: 4}, name: "SalesTable"})).status).toBe("committed");
    const table = Object.values(session.snapshot().workbook.tables)[0], columnId = table.columns[2].id;
    expect((await session.execute({kind: "table.setColumnTotal", tableId: table.id, columnId, total: {kind: "formula", formula: "=Archive!$A$1"}})).status).toBe("committed");
    session.goTo("E4"); session.beginEdit("=Archive!$A$1"); expect((await session.commitEdit())?.status).toBe("committed");
    const before = session.snapshot();
    expect(before.workbook.tables[table.id].columns[2]).toMatchObject({calculatedFormula: "=Archive!$A$1", total: {customFormula: "=Archive!$A$1"}});
    expect(before.workbook.cell(source, {row: 5, col: 4})?.input).toBe("=Archive!$A$1");
    expect((await session.execute({kind: "sheet.rename", sheetId: archive, name})).status).toBe("committed");
    const after = session.snapshot(), qualifier = name === "Vault" ? name : "'O''Brien Vault'", formula = `=${qualifier}!$A$1`;
    expect(after.workbook.tables[table.id].columns[2]).toMatchObject({id: columnId, calculatedFormula: formula, total: {customFormula: formula}});
    for (let row = 3; row <= 5; row++) expect(after.workbook.cell(source, {row, col: 4})).toMatchObject({input: formula, value: {kind: "number", value: 10}});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    session.goTo("C7"); session.beginEdit("North"); expect((await session.commitEdit())?.status).toBe("committed");
    const grown = session.snapshot();
    expect(grown.workbook.tables[table.id].range.end).toEqual({row: 6, col: 4});
    expect(grown.workbook.cell(source, {row: 6, col: 4})).toMatchObject({input: formula, value: {kind: "number", value: 10}});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(grown.workbook.document());
    const loaded = loadWorkbookSession(grown.workbook.document(), {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.session.snapshot().workbook.document()).toEqual(grown.workbook.document());
      expect(loaded.session.snapshot().workbook.cell(source, {row: 6, col: 4})?.value).toEqual({kind: "number", value: 10});
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});
