import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  await session.pasteText("Item\tDerived\n2\t\n3\t\n4\t");
  await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  return session;
}
it("grows through rich pasted rows with translated column formulas, metadata and exact history", async () => {
  const session = await fixture();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 3, input: "5"}, {row: 0, col: 4, input: "=D1*2"},
      {row: 1, col: 3, input: "6"}, {row: 1, col: 4, input: "=D2*2"},
    ]});
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 4, format: {bold: true}}]})).status).toBe("committed");
    session.select(sheetId, {activeCell: {row: 0, col: 3}, ranges: [{start: {row: 0, col: 3}, end: {row: 1, col: 4}}]});
    expect(session.copySelection().status).toBe("copied");
    await session.selectCell(sheetId, {row: 4, col: 0});
    const before = session.snapshot();
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 5, col: 1});
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormula).toBe("=A2*2");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 4});
    expect(session.snapshot().workbook.cell(sheetId, {row: 5, col: 1})?.value).toEqual({kind: "number", value: 12});
    expect(session.snapshot().workbook.document().sheets[sheetId].cells.find(cell => cell.row === 4 && cell.col === 1)?.data.format).toMatchObject({bold: true});
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
it("infers a multi-region paste once so an earlier pasted literal survives a later formula", async () => {
  const session = await fixture();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "99"}, {row: 2, col: 4, input: "=D3*3"}]});
    session.select(sheetId, {activeCell: {row: 0, col: 4}, ranges: [
      {start: {row: 0, col: 4}, end: {row: 0, col: 4}}, {start: {row: 2, col: 4}, end: {row: 2, col: 4}},
    ]});
    expect(session.copySelection().status).toBe("copied");
    await session.selectCell(sheetId, {row: 1, col: 1});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].columns[1]).toMatchObject({calculatedFormula: "=A2*3", calculatedFormulaOverrides: {1: true}});
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 99});
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 9});
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 12});
  } finally {session.dispose();}
});
