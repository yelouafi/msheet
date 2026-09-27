import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, type WorkbookSession} from "../runtime";
const sheetId = "sheet-1";
function createSession() {
  return createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: [aggregates]}, error => {throw error;});
}
async function commitWithHistory(session: WorkbookSession, cell: {row: number; col: number}, input: string, value: number) {
  const before = session.snapshot();
  expect(await session.commitEdit()).toMatchObject({status: "committed"});
  const after = session.snapshot();
  expect(after.workbook.cell(sheetId, cell)).toMatchObject({input, value: {kind: "number", value}});
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it("normalizes a leading plus when committing a picked reference", async () => {
  const session = createSession();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "42"}]});
    session.beginEdit("+");
    expect(session.pickFormulaReference(sheetId, {row: 1, col: 1})).toBe(true);
    session.finishFormulaReference();
    await commitWithHistory(session, {row: 0, col: 0}, "=B2", 42);
  } finally {session.dispose();}
});
it.each([false, true])("inserts and extends keyboard references (sum=%s)", async sum => {
  const session = createSession();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "10"}, {row: 2, col: 0, input: "15"}]});
    session.goTo("A4"); session.beginEdit(sum ? "=SUM(" : "=(");
    const before = session.snapshot();
    expect(session.moveFormulaReference("up")).toBe(true);
    expect(session.snapshot().editing?.input).toBe(sum ? "=SUM(A3" : "=(A3");
    expect(session.moveFormulaReference("up", true)).toBe(true);
    expect(session.snapshot().editing?.input).toBe(sum ? "=SUM(A3:A2" : "=(A3:A2");
    expect(session.snapshot().selection).toBe(before.selection);
    expect(session.snapshot().workbook).toBe(before.workbook);
    session.finishFormulaReference();
    const input = sum ? "=SUM(A3:A2)" : "=(A3+A2)";
    session.setEditInput(input);
    await commitWithHistory(session, {row: 3, col: 0}, input, 25);
  } finally {session.dispose();}
});
it("uses localized separators for successive keyboard picks", async () => {
  const session = createSession();
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "15"}, {row: 3, col: 0, input: "20"}]});
    session.goTo("B4"); session.beginEdit("=SOMME(");
    expect(session.moveFormulaReference("up")).toBe(true);
    expect(session.snapshot().editing?.input).toBe("=SOMME(B3");
    session.insertEditText(";");
    expect(session.moveFormulaReference("left")).toBe(true);
    expect(session.snapshot().editing?.input).toBe("=SOMME(B3;A4");
    session.insertEditText(")");
    await commitWithHistory(session, {row: 3, col: 1}, "=SUM(B3,A4)", 35);
  } finally {session.dispose();}
});
it("builds a multi-reference formula through successive picks", async () => {
  const session = createSession();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "42"}, {row: 2, col: 0, input: "15"}]});
    session.beginEdit("="); session.pickFormulaReference(sheetId, {row: 1, col: 1});
    session.finishFormulaReference(); session.setEditInput("=B2+"); session.setEditSelection(4, 4);
    expect(session.pickFormulaReference(sheetId, {row: 2, col: 0})).toBe(true);
    expect(session.snapshot().editing?.input).toBe("=B2+A3");
    session.finishFormulaReference();
    await commitWithHistory(session, {row: 0, col: 0}, "=B2+A3", 57);
  } finally {session.dispose();}
});
it.each([false, true])("picks structured table references (whole column=%s)", async column => {
  const session = createSession();
  try {
    await session.pasteText("Product\tQty\tAmount\nTea\t3\t\nCoffee\t7\t");
    expect(await session.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: column ? 1 : 2}})).toMatchObject({status: "committed"});
    session.goTo(column ? "A5" : "C2"); session.beginEdit(column ? "=SUM(" : "=");
    expect(session.pickFormulaReference(sheetId, {row: 1, col: 1})).toBe(true);
    expect(session.snapshot().editing?.input).toBe(column ? "=SUM(B2" : "=[@Qty]");
    if (column) {
      expect(session.pickFormulaReference(sheetId, {row: 2, col: 1}, true)).toBe(true);
      expect(session.snapshot().editing?.input).toBe("=SUM(SalesData[Qty]");
      session.insertEditText(")");
    }
    session.finishFormulaReference();
    await commitWithHistory(session, column ? {row: 4, col: 0} : {row: 1, col: 2}, column ? "=SUM(SalesData[Qty])" : "=[@Qty]", column ? 10 : 3);
  } finally {session.dispose();}
});
