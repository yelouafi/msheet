import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  await session.pasteText("Item\tDerived\n2\t\n3\t\n4\t");
  await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  return session;
}
it("uses the last pasted formula as the column template while preserving pasted literal overrides", async () => {
  const session = await fixture();
  try {
    await session.selectCell(sheetId, {row: 1, col: 1});
    const before = session.snapshot();
    expect((await session.pasteText("=A2*2\n99\n=A4*3")).status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].columns[1]).toMatchObject({calculatedFormula: "=A2*3", calculatedFormulaOverrides: {2: true}});
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 6});
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 99});
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 12});
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
it("grows a table across all contiguous pasted rows and infers the new calculated values", async () => {
  const session = await fixture();
  try {
    await session.selectCell(sheetId, {row: 4, col: 0});
    expect((await session.pasteText("5\t=A5*2\n6\t7\n7\t=A7*3")).status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 6, col: 1});
    expect(session.snapshot().workbook.tables[tableId].columns[1]).toMatchObject({calculatedFormula: "=A2*3", calculatedFormulaOverrides: {5: true}});
    expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 1})?.value).toEqual({kind: "number", value: 15});
    expect(session.snapshot().workbook.cell(sheetId, {row: 5, col: 1})?.value).toEqual({kind: "number", value: 7});
    expect(session.snapshot().workbook.cell(sheetId, {row: 6, col: 1})?.value).toEqual({kind: "number", value: 21});
  } finally {session.dispose();}
});
it("grows rightward through contiguous pasted columns without admitting a diagonal-only paste", async () => {
  const session = await fixture();
  try {
    await session.selectCell(sheetId, {row: 1, col: 2});
    expect((await session.pasteText("=A2*2\t=A2*3")).status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 3, col: 3});
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 12});
    await session.selectCell(sheetId, {row: 4, col: 4});
    await session.pasteText("outside\toutside\nmore\tmore");
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 3, col: 3});
  } finally {session.dispose();}
});
