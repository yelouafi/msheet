import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";

it("inserts at the caret and replaces selected text without changing the workbook", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const before = session.snapshot();
    session.beginEdit("=SUM()");
    session.setEditSelection(5, 5);
    session.insertEditText("A1");
    expect(session.snapshot().editing).toMatchObject({input: "=SUM(A1)", selectionStart: 7, selectionEnd: 7});
    session.setEditSelection(5, 7);
    const selected = session.snapshot();
    session.insertEditText("B2:C3");
    expect(session.snapshot().editing).toMatchObject({input: "=SUM(B2:C3)", selectionStart: 10, selectionEnd: 10});
    expect(selected.editing).toMatchObject({input: "=SUM(A1)", selectionStart: 5, selectionEnd: 7});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});
it("commits multiline literal text with exact undo and redo", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const before = session.snapshot();
    session.beginEdit("hello"); session.insertEditText("\nworld");
    expect(session.snapshot().editing).toMatchObject({input: "hello\nworld", selectionStart: 11, selectionEnd: 11});
    expect(await session.commitEdit()).toMatchObject({status: "committed"});
    const after = session.snapshot();
    expect(after.workbook.cell("sheet-1", {row: 0, col: 0})).toMatchObject({input: "hello\nworld", value: "hello\nworld"});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
it("finishes reference picking before accepting subsequent typed text", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const before = session.snapshot();
    session.beginEdit("=");
    expect(session.pickFormulaReference("sheet-1", {row: 0, col: 0})).toBe(true);
    const picked = session.snapshot();
    expect(picked.editing?.reference).not.toBeNull(); expect(picked.editing?.input).toBe("=A1");
    session.insertEditText("+");
    expect(session.snapshot().editing).toMatchObject({input: "=A1+", selectionStart: 4, selectionEnd: 4, reference: null});
    expect(picked.editing?.input).toBe("=A1");
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});
it("cancels draft selection and starts a fresh caret on the next edit", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const before = session.snapshot();
    session.beginEdit("hello"); session.setEditSelection(1, 4); session.cancelEdit();
    expect(session.snapshot().editing).toBeNull(); expect(await session.commitEdit()).toBeNull();
    session.beginEdit("x");
    expect(session.snapshot().editing).toMatchObject({input: "x", selectionStart: 1, selectionEnd: 1, reference: null});
    session.insertEditText("y"); expect(session.snapshot().editing?.input).toBe("xy"); session.cancelEdit();
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});
