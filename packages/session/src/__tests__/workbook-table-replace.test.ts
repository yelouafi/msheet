import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture(formula = "=A2*2") {
  const session = createWorkbookSession({rows: 12, cols: 8}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
  ]});
  await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await session.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: formula});
  return session;
}
it("replaces one table formula as an ordinary column edit and preserves exact history", async () => {
  const session = await fixture();
  try {
    const before = session.snapshot();
    expect(await session.replaceMatch({sheetId, row: 1, col: 1}, {query: "=A2*2", replacement: "=A2*3", matchEntireCell: true}))
      .toMatchObject({ok: true, replacementCount: 1});
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormula).toBe("=A2*3");
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 9});
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    await session.selectCell(sheetId, {row: 3, col: 0}); session.beginEdit("4"); await session.commitEdit();
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 12});
  } finally {session.dispose();}
});
it("releases the calculated template when Replace All turns every body formula into a literal", async () => {
  const session = await fixture("=2");
  try {
    expect(await session.replaceAll({query: "=2", replacement: "7", matchEntireCell: true})).toEqual({ok: true, replacementCount: 2});
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormula).toBeUndefined();
    for (const row of [1, 2]) expect(session.snapshot().workbook.cell(sheetId, {row, col: 1})?.value).toEqual({kind: "number", value: 7});
  } finally {session.dispose();}
});
it("expands a table when replacement edits an adjacent worksheet cell", async () => {
  const session = await fixture();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "old"}]});
    const before = session.snapshot();
    expect(await session.replaceAll({query: "old", replacement: "4", matchEntireCell: true})).toEqual({ok: true, replacementCount: 1});
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 3, col: 1});
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 8});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  } finally {session.dispose();}
});

it.each(["Thing", "ItemItem"])("preserves header-reference rewrites for %s when another sheet also has a case-sensitive text match", async replacement => {
  const session = await fixture();
  try {
    await session.createSheet("Other");
    const other = session.snapshot().activeSheetId;
    const input = '="Item"&Sales[[#Headers],[ITEM]]';
    await session.execute({kind: "cells.write", sheetId: other, writes: [{row: 0, col: 0, input}]});
    expect(session.snapshot().workbook.cell(other, {row: 0, col: 0})?.input).toBe(input);
    const before = session.snapshot().workbook.document();
    expect(await session.replaceAll({query: "Item", replacement, matchCase: true, within: "workbook"}))
      .toEqual({ok: true, replacementCount: 2});
    expect(session.snapshot().workbook.cell(other, {row: 0, col: 0})?.input).toBe(`="${replacement}"&Sales[[#Headers],[${replacement}]]`);
    expect(session.snapshot().workbook.cell(other, {row: 0, col: 0})?.value).toBe(replacement + replacement);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
