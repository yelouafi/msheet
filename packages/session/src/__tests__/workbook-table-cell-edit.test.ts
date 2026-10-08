import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {FORMULA_FUNCTION_PACK} from "@msheet/formula-pack-aggregates";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture() {
  const session = createWorkbookSession({rows: 12, cols: 8, formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"},
    {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
  ]});
  expect((await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
  return session;
}
async function edit(session: ReturnType<typeof createWorkbookSession>, row: number, col: number, input: string) {
  await session.selectCell(sheetId, {row, col}); session.beginEdit(input);
  return session.commitEdit();
}
it("infers a relative calculated column from an ordinary edit and grows its future row in one history step", async () => {
  const session = await fixture();
  try {
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    expect((await edit(session, 2, 1, "=A3*2"))?.status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormula).toBe("=A2*2");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 4});
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 6});
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    expect((await edit(session, 3, 0, "4"))?.status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 3, col: 1});
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 8});
    expect(session.snapshot().history.undoDepth).toBe(depth + 2);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(after);
    await session.redo();
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(session.snapshot().workbook.document())), {formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect((await edit(loaded.session, 4, 0, "5"))?.status).toBe("committed");
      expect(loaded.session.snapshot().workbook.cell(sheetId, {row: 4, col: 1})?.value).toEqual({kind: "number", value: 10});
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});
it("infers a formula in a newly admitted right-hand column", async () => {
  const session = await fixture();
  try {
    expect((await edit(session, 2, 2, "=A3*3"))?.status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 2, col: 2});
    expect(session.snapshot().workbook.tables[tableId].columns[2].calculatedFormula).toBe("=A2*3");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 6});
  } finally {session.dispose();}
});
it("preserves overrides for the same template, resets them for a new template and removes a fully overridden template", async () => {
  const session = await fixture();
  try {
    await edit(session, 1, 1, "=A2*2");
    await edit(session, 1, 1, "99");
    await edit(session, 2, 1, "7");
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormula).toBeUndefined();
    await edit(session, 2, 1, "=A3*2");
    await session.execute({kind: "table.resizeRows", tableId, bodyRows: 3, newRowsPolicy: "preserve", totalsContentPolicy: "reject"});
    await edit(session, 1, 1, "99");
    // Re-entering the matching template restores only this row's override.
    await edit(session, 2, 1, "7");
    await edit(session, 2, 1, "=A3*2");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 99});
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormulaOverrides).toEqual({1: true});
    await edit(session, 2, 1, "=A3*3");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 6});
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormulaOverrides).toBeUndefined();
  } finally {session.dispose();}
});
it.each([{row: 4, col: 0, input: "gap"}, {row: 3, col: 2, input: "diagonal"}, {row: 3, col: 0, input: ""}])("does not expand for $input", async ({row, col, input}) => {
  const session = await fixture();
  try {
    await edit(session, row, col, input);
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 2, col: 1});
  } finally {session.dispose();}
});
it("canonicalizes localized formulas before inferring a column", async () => {
  const session = await fixture();
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
    expect((await edit(session, 2, 1, "=SOMME(A3;1,5)"))?.status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormula).toBe("=SUM(A2,1.5)");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 3.5});
  } finally {session.dispose();}
});
it("rejects stale editor commits without expanding or changing the table", async () => {
  const session = await fixture();
  try {
    await session.selectCell(sheetId, {row: 3, col: 0}); session.beginEdit("4");
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 8, col: 7, input: "external"}]});
    const before = session.snapshot().workbook.document(), history = session.snapshot().history;
    expect(await session.commitEdit()).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().workbook.document()).toEqual(before); expect(session.snapshot().history).toEqual(history);
  } finally {session.dispose();}
});
